import os
import json
import logging
import tempfile
from typing import Dict, Any, Optional, List
import boto3
import time
import re
from docx import Document as DocxDocument
from agentic_ai.mini_utils import (
    _norm, _float2, _canon, _headers_equal, _extract_json_loose,
    _extract_tables_from_docx, _make_composition_from_grid
)
from agentic_ai.core_utils import no_ocr_text, normalize_layout_blocks
from pdf2docx import parse
# Added import for pdf2docx
import pdf2docx
# Imports for parallel processing
from concurrent.futures import ThreadPoolExecutor, as_completed

# AWS S3 Bucket for Textract temp file uploads
S3_BUCKET = 's3-textract-bucket-537209237412'
S3_REGION = "us-east-2"

# Configure logger - will inherit from parent logger when called from flask_api
logger = logging.getLogger(__name__)

# Import pandas and pdf2docx if available
try:
    import pandas as pd
    from pdf2docx import parse
    HAS_PDF_SUPPORT = True
except ImportError:
    HAS_PDF_SUPPORT = False
    pd = None
    parse = None

def docx_to_json(docx_path):
    """
    Function to convert docx file to json. Returns JSON output of entire doc.
    """
    logger.info(f"Converting docx file to json: {docx_path}")
    
    # Verify file exists before attempting to open
    if not os.path.exists(docx_path):
        raise FileNotFoundError(f"DOCX file not found: {docx_path}")
    
    # Check if file is readable
    if not os.access(docx_path, os.R_OK):
        raise PermissionError(f"Cannot read DOCX file: {docx_path}")
    
    try:
        document = DocxDocument(docx_path)
        content_list = []
    except Exception as e:
        logger.error(f"Failed to open DOCX file {docx_path}: {e}")
        raise RuntimeError(f"Failed to open DOCX file: {str(e)}")

    # Extract text
    for paragraph in document.paragraphs:
        if paragraph.style.name.startswith('Heading'):
            content_list.append({"type": "heading", "level": int(paragraph.style.name.split()[-1]), "text": paragraph.text})
        else:
            content_list.append({"type": "paragraph", "text": paragraph.text})

    # Extract tables
    for table in document.tables:
        table_data = []
        for row in table.rows:
            row_cells = [cell.text for cell in row.cells]
            table_data.append(row_cells)
        content_list.append({"type": "table", "data": table_data})

    return content_list

class TextractPDFExtractor:
    """Extract text, tables, and forms from PDFs using AWS Textract."""

    def __init__(
        self,
        region_name: str = 'us-east-2',
        aws_access_key_id: Optional[str] = None,
        aws_secret_access_key: Optional[str] = None
    ):
        """
        Initialize Textract client.

        Args:
            region_name: AWS region name
            aws_access_key_id: AWS access key (optional, for manual credential setup)
            aws_secret_access_key: AWS secret key (optional, for manual credential setup)
        """
        if aws_access_key_id and aws_secret_access_key:
            self.textract = boto3.client(
                'textract',
                region_name=region_name,
                aws_access_key_id=aws_access_key_id,
                aws_secret_access_key=aws_secret_access_key
            )
        else:
            self.textract = boto3.client('textract', region_name=region_name)

    def extract_from_s3(self, bucket: str, document: str) -> Dict:
        """
        Extract data from PDF stored in S3.

        Args:
            bucket: S3 bucket name
            document: S3 object key (file path)

        Returns:
            Dictionary containing extracted text, tables, and forms
        """
        logger.info(f"Starting extraction for s3://{bucket}/{document}")

        # Start async job
        response = self.textract.start_document_analysis(
            DocumentLocation={'S3Object': {'Bucket': bucket, 'Name': document}},
            FeatureTypes=['TABLES', 'FORMS']
        )

        job_id = response['JobId']
        logger.info(f"Job ID: {job_id}")

        # Wait for job completion
        blocks = self._wait_and_get_results(job_id)

        # Process blocks
        return self._process_blocks(blocks)

    def extract_from_local_file(
        self,
        file_path: str,
        s3_bucket: str,
        s3_key: Optional[str] = None
    ) -> Dict:
        """
        Extract data from local PDF file by uploading to S3 first.

        Args:
            file_path: Path to local PDF file
            s3_bucket: S3 bucket name to upload to
            s3_key: S3 key (path) to upload to. If None, uses filename.

        Returns:
            Dictionary containing extracted text, tables, and forms
        """
        import os

        # Create S3 client
        s3 = boto3.client(
            's3',
            region_name=self.textract.meta.region_name,
            # aws_access_key_id=self.textract._request_signer._credentials.access_key,
            # aws_secret_access_key=self.textract._request_signer._credentials.secret_key
        )

        # Determine S3 key
        if s3_key is None:
            s3_key = f"textract-temp/{os.path.basename(file_path)}"

        logger.info(f"Uploading {file_path} to s3://{s3_bucket}/{s3_key}")

        # Upload file to S3
        with open(file_path, 'rb') as f:
            s3.upload_fileobj(f, s3_bucket, s3_key)

        logger.info("Upload complete. Starting extraction...")

        # Extract from S3
        return self.extract_from_s3(s3_bucket, s3_key)

    def extract_from_bytes(self, image_bytes: bytes) -> Dict:
        """
        Extract data from IMAGE bytes (synchronous, single page).
        NOTE: This only works with images (PNG, JPEG, TIFF), NOT PDFs.
        For PDFs, use extract_from_local_file() or extract_from_s3().

        Args:
            image_bytes: Image file as bytes (PNG, JPEG, or TIFF only)

        Returns:
            Dictionary containing extracted text, tables, and forms
        """
        logger.info("Starting synchronous extraction (images only, single page)")

        response = self.textract.analyze_document(
            Document={'Bytes': image_bytes},
            FeatureTypes=['TABLES', 'FORMS']
        )

        blocks = response['Blocks']
        return self._process_blocks(blocks)

    def _wait_and_get_results(self, job_id: str) -> List[Dict]:
        """Wait for Textract job to complete and retrieve all results."""
        logger.info("Waiting for job completion...")

        while True:
            response = self.textract.get_document_analysis(JobId=job_id)
            status = response['JobStatus']

            if status == 'SUCCEEDED':
                logger.info("Job completed successfully!")
                break
            elif status == 'FAILED':
                raise Exception(f"Textract job failed: {response.get('StatusMessage')}")

            logger.info(f"Status: {status}. Waiting...")
            time.sleep(5)

        # Collect all blocks (handle pagination)
        blocks = response['Blocks']
        next_token = response.get('NextToken')

        while next_token:
            response = self.textract.get_document_analysis(
                JobId=job_id,
                NextToken=next_token
            )
            blocks.extend(response['Blocks'])
            next_token = response.get('NextToken')

        logger.info(f"Retrieved {len(blocks)} blocks")
        return blocks

    def _process_blocks(self, blocks: List[Dict]) -> Dict:
        """Process Textract blocks into structured data."""
        result = {
            'text': self._extract_text(blocks),
            'tables': self._extract_tables(blocks),
            'forms': self._extract_forms(blocks),
            'raw_blocks': blocks
        }
        return result

    def _extract_text(self, blocks: List[Dict]) -> str:
        """Extract all text in reading order."""
        text_lines = []
        for block in blocks:
            if block['BlockType'] == 'LINE':
                text_lines.append(block['Text'])
        return '\n'.join(text_lines)

    def _extract_tables(self, blocks: List[Dict]) -> List[List[List[str]]]:
        """Extract tables as 2D arrays."""
        block_map = {block['Id']: block for block in blocks}
        tables = []

        for block in blocks:
            if block['BlockType'] == 'TABLE':
                table = self._build_table(block, block_map)
                tables.append(table)

        return tables

    def _build_table(self, table_block: Dict, block_map: Dict) -> List[List[str]]:
        """Build a 2D array representation of a table."""
        relationships = table_block.get('Relationships', [])
        cells = []

        # Find all CELL blocks
        for rel in relationships:
            if rel['Type'] == 'CHILD':
                for cell_id in rel['Ids']:
                    cell_block = block_map.get(cell_id)
                    if cell_block and cell_block['BlockType'] == 'CELL':
                        cells.append(cell_block)

        # Determine table dimensions
        max_row = max((cell.get('RowIndex', 0) for cell in cells), default=0)
        max_col = max((cell.get('ColumnIndex', 0) for cell in cells), default=0)

        # Initialize table
        table = [['' for _ in range(max_col)] for _ in range(max_row)]

        # Fill table
        for cell in cells:
            row_idx = cell.get('RowIndex', 1) - 1
            col_idx = cell.get('ColumnIndex', 1) - 1
            text = self._get_cell_text(cell, block_map)

            if 0 <= row_idx < max_row and 0 <= col_idx < max_col:
                table[row_idx][col_idx] = text

        return table

    def _get_cell_text(self, cell_block: Dict, block_map: Dict) -> str:
        """Extract text from a table cell."""
        text_parts = []
        relationships = cell_block.get('Relationships', [])

        for rel in relationships:
            if rel['Type'] == 'CHILD':
                for child_id in rel['Ids']:
                    word_block = block_map.get(child_id)
                    if word_block and word_block['BlockType'] == 'WORD':
                        text_parts.append(word_block['Text'])

        return ' '.join(text_parts)

    def _extract_forms(self, blocks: List[Dict]) -> List[Dict[str, str]]:
        """Extract key-value pairs from forms."""
        block_map = {block['Id']: block for block in blocks}
        forms = []

        for block in blocks:
            if block['BlockType'] == 'KEY_VALUE_SET':
                entity_types = block.get('EntityTypes', [])
                if 'KEY' in entity_types:
                    key_text = self._get_text_from_relationships(block, block_map, 'CHILD')
                    value_text = self._get_text_from_relationships(block, block_map, 'VALUE')

                    if key_text:
                        forms.append({
                            'key': key_text,
                            'value': value_text
                        })

        return forms

    def _get_text_from_relationships(
        self,
        block: Dict,
        block_map: Dict,
        rel_type: str
    ) -> str:
        """Get text from related blocks."""
        text_parts = []
        relationships = block.get('Relationships', [])

        for rel in relationships:
            if rel['Type'] == rel_type:
                for child_id in rel['Ids']:
                    child_block = block_map.get(child_id)
                    if child_block:
                        if child_block['BlockType'] == 'WORD':
                            text_parts.append(child_block['Text'])
                        elif child_block['BlockType'] == 'SELECTION_ELEMENT':
                            status = child_block.get('SelectionStatus', 'NOT_SELECTED')
                            text_parts.append(f"[{status}]")

        return ' '.join(text_parts)


# New implementation for ingest_pdf_doc
def ingest_pdf_doc_new(file_name: str) -> Dict[str, Any]:
    """
    Convert PDF to JSON without prompt extraction.
    """
    logger.info(f"Starting PDF ingestion", extra={"function": "ingest_pdf_doc_new", "file": os.path.basename(file_name), "file_path": file_name})
    
    if not HAS_PDF_SUPPORT:
        raise RuntimeError("PDF support requires 'pandas' and 'pdf2docx' packages. Please install them.")
    
    # Define output dictionary
    tokens = {"meta": {"source": os.path.basename(file_name), "type": "pdf"}}

    # Try to extract product code from filename as fallback
    import re
    filename_base = os.path.basename(file_name).replace('.pdf', '')
    # Look for patterns like THPG001011, ABC123, etc.
    potential_code = re.search(r'([A-Z]{2,}[0-9]+)', filename_base)
    fallback_product_code = potential_code.group(1) if potential_code else ""

    # Set up temp directory
    import tempfile
    temp_dir = tempfile.gettempdir()
    
    if os.path.basename(file_name).lower().endswith('.pdf'):
        # Convert from pdf to docx
        dname = os.path.join(temp_dir, f'{os.path.basename(file_name).split(".")[0]}.docx')


        try:
            # Add more detailed logging before conversion
            logger.info(f"Starting PDF to DOCX conversion...")
            logger.info(f"Input PDF file size: {os.path.getsize(file_name)} bytes")
            logger.info(f"Target DOCX path: {dname}")

            # Verify PDF file is readable
            if not os.access(file_name, os.R_OK):
                raise RuntimeError(f"Cannot read PDF file: {file_name}")
            
            # Check if target file already exists and remove it
            if os.path.exists(dname):
                logger.warning(f"Target DOCX file already exists, removing: {dname}")
                os.remove(dname)

            parse(pdf_file=file_name, docx_file=dname)
            logger.info("pdf2docx.parse() completed without exception")

            # Immediately check if file was created
            if os.path.exists(dname):
                file_size = os.path.getsize(dname)
                logger.info(f"PDF to DOCX conversion completed successfully - output file size: {file_size} bytes")
            else:
                logger.error(f"PDF to DOCX conversion reported success but file was not created: {dname}")
                raise RuntimeError(f"PDF to DOCX conversion failed - file not created despite success report")

        except Exception as e:
            logger.error(f"PDF to DOCX conversion failed with exception: {e}")
            logger.error(f"Exception type: {type(e).__name__}")
            import traceback
            logger.error(f"Full traceback: {traceback.format_exc()}")
            raise RuntimeError(f"Failed to convert PDF to DOCX: {str(e)}")
        
    elif os.path.basename(file_name).lower().endswith('.docx'):
        dname = file_name

    # Docx to json
    logger.info(f"Converting docx file to json: {dname}")
    json_output = docx_to_json(dname)

    # Fill product code
    if not tokens.get("product_code") or tokens.get("product_code") == "":
        tokens["product_code"] = fallback_product_code

    # Normalize the source doc
    if isinstance(json_output, list):
      tokens["content"] = normalize_layout_blocks(json_output)
    else:
      tokens["content"] = json_output

    return tokens

# Functions to parallelize ingestion for report documents
# Function to individually ingest a document
def process_single_file(file_name: str) -> Dict[str, Any]:
    """
    Ingests a single PDF or DOCX file and converts it to a JSON format.
    """
    tokens = {"meta": {"source": os.path.basename(file_name)}}
    filename_base = os.path.basename(file_name).rsplit('.', 1)[0]

    # Try to extract product code from filename as fallback
    potential_code = re.search(r'([A-Z]{2,}[0-9]+)', filename_base)
    fallback_product_code = potential_code.group(1) if potential_code else ""
    tokens["product_code"] = fallback_product_code

    try:
        if file_name.lower().endswith(".pdf"):
            temp_dir = tempfile.gettempdir()
            dname = os.path.join(temp_dir, f'{filename_base}.docx')

            if os.path.exists(dname):
                os.remove(dname)

            logger.info(f"Processing {filename_base}...")

            needs_textract = no_ocr_text(file_name)

            if needs_textract:
                # Use AWS Textract for OCR
                extractor = TextractPDFExtractor(region_name=S3_REGION)
                results = extractor.extract_from_local_file(
                    file_path=file_name,
                    s3_bucket=S3_BUCKET,
                    s3_key=f'textract-temp/{os.path.basename(file_name)}'
                )
                results.pop('raw_blocks', None)
                ALLOWED_KEYS = {"text", "tables", "forms"}
                tokens["content"] = {k: v for k, v in results.items() if k in ALLOWED_KEYS}
                logger.info(f"Finished processing {filename_base} with Textract.")
                return tokens

            # Convert PDF to DOCX
            parse(pdf_file=file_name, docx_file=dname)

            if not os.path.exists(dname):
                logger.warning(f"pdf2docx failed to create {dname}. Falling back to Textract.")
                # Fallback to Textract if conversion fails
                extractor = TextractPDFExtractor(region_name=S3_REGION)
                results = extractor.extract_from_local_file(
                    file_path=file_name,
                    s3_bucket=S3_BUCKET,
                    s3_key=f'textract-temp/{os.path.basename(file_name)}'
                )
                results.pop('raw_blocks', None)
                ALLOWED_KEYS = {"text", "tables", "forms"}
                tokens["content"] = {k: v for k, v in results.items() if k in ALLOWED_KEYS}
                logger.info(f"Finished processing {filename_base} with Textract fallback.")
                return tokens

            dname_for_json = dname

        elif file_name.lower().endswith(".docx"):
            dname_for_json = file_name
        else:
            logger.warning(f"{file_name} is an invalid file type.")
            return None

        # Convert DOCX to JSON
        json_output = docx_to_json(dname_for_json)
        tokens["content"] = normalize_layout_blocks(json_output) if isinstance(json_output, list) else json_output

        logger.info(f"Finished processing {filename_base}.")
        return tokens

    except Exception as e:
        logger.error(f"Error processing {file_name}: {e}")
        import traceback
        logger.error(f"Traceback: {traceback.format_exc()}")
        return None
    
# Parallel ingestion function    
def ingest_documents_parallel(file_paths: List[str], max_workers: int = 4) -> List[Dict[str, Any]]:
    """
    Ingests a list of PDF and DOCX files in parallel.
    """
    results = []
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_file = {executor.submit(process_single_file, file_path): file_path for file_path in file_paths}
        for future in as_completed(future_to_file):
            file_path = future_to_file[future]
            try:
                result = future.result()
                if result:
                    results.append(result)

            except Exception as exc:
                logger.error(f'{file_path} generated an exception: {exc}')
    return results

# Function to sequentially ingest documents and return in format we want
def sequential_ingest_documents(file_paths) -> List[Dict[str, Any]]:
    results = []
    for path in file_paths:
        try:
            logger.info(f"Ingesting file: {path}")
            results.append(process_single_file(path))
        except Exception as e:
            logger.error(f"Error in {path} during sequential ingestion: {e}")
    return results

    