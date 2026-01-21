import re
import os
import json
import logging
import pdfplumber
from typing import Dict, Any, List, Optional
from agentic_ai.mini_utils import _norm, _float2, _canon

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s"
)

logger = logging.getLogger(__name__)

def fix_json_quotes(json_string):
    """
    Fix unescaped quotes within JSON string values.
    This handles cases where the LLM returns quotes like "Top: "THPG""
    instead of properly escaped "Top: \"THPG\"".
    
    Args:
        json_string: JSON string that may contain unescaped quotes
        
    Returns:
        Fixed JSON string with properly escaped quotes
    """
    lines = []
    for line in json_string.split('\n'):
        # Check if this line contains a key-value pair with a string value
        if '": "' in line:
            # Extract the value part (after ": ")
            parts = line.split('": "', 1)
            if len(parts) == 2:
                key_part = parts[0]
                # Find the closing quote and what comes after
                value_and_rest = parts[1]
                
                # Find the last quote that's not escaped
                # Work backwards to find the closing quote
                closing_quote_idx = -1
                i = len(value_and_rest) - 1
                while i >= 0:
                    if value_and_rest[i] == '"':
                        # Check if it's escaped
                        num_backslashes = 0
                        j = i - 1
                        while j >= 0 and value_and_rest[j] == '\\':
                            num_backslashes += 1
                            j -= 1
                        # If even number of backslashes (or zero), the quote is not escaped
                        if num_backslashes % 2 == 0:
                            closing_quote_idx = i
                            break
                    i -= 1
                
                if closing_quote_idx > 0:
                    value_part = value_and_rest[:closing_quote_idx]
                    rest_part = value_and_rest[closing_quote_idx:]
                    
                    # Escape any unescaped quotes in the value
                    fixed_value = re.sub(r'(?<!\\)"', r'\\"', value_part)
                    
                    # Reconstruct the line
                    line = f'{key_part}": "{fixed_value}{rest_part}'
        
        lines.append(line)
    
    return '\n'.join(lines)

##### INGEST CORE UTILS #### 
def build_required_rows_from_source(source_tokens) -> List[Dict[str, Any]]:
    """
    Convert composition_guess to canonical rows in the correct order.
    Supports both single source (Dict) and multiple sources (List[Dict]).
    
    Args:
        source_tokens: Either a single Dict with composition_guess, 
                      or a List of Dicts (one per source file)
    
    Returns:
        List of row dictionaries, each containing:
        - 'data': [component, quality, function, mg] as before
        - 'source_file_path': original file path for traceability
        - 'source_file_name': original file name for easy reference
    """
    # Handle both single source (backward compatibility) and multiple sources
    if isinstance(source_tokens, dict):
        # Single source - wrap in list for uniform processing
        source_list = [source_tokens]
    elif isinstance(source_tokens, list):
        # Multiple sources
        source_list = source_tokens
    else:
        return []
    
    out = []
    for source in source_list:
        comp = source.get("composition_guess", {}) or {}
        rows = comp.get("rows", []) or []
        source_path = source.get("source_file_path", "unknown")
        source_name = source.get("source_file_name", os.path.basename(source_path) if source_path != "unknown" else "unknown")
        
        # Ensure 4 columns and mg normalized
        for r in rows:
            r4 = (r + ["","", "",""])[:4]
            out.append({
                'data': [_norm(r4[0]), _norm(r4[1]), _norm(r4[2]), _float2(r4[3])],
                'source_file_path': source_path,
                'source_file_name': source_name
            })
    
    return out

def extract_strengths_from_source(source_rows) -> List[str]:
    """
    Heuristic: treat any row with function containing 'active' OR component mentioning 'API'/'Drug Substance'
    as potential strength(s); return mg values.
    
    Args:
        source_rows: Either List[List[str]] (old format) or List[Dict] (new format with traceability)
    
    Returns:
        List of strength values as strings
    """
    strengths = []
    
    for row in source_rows:
        # Support both old format (list) and new format (dict with 'data' key)
        if isinstance(row, dict):
            comp, qual, func, mg = row['data']
        elif isinstance(row, (list, tuple)):
            comp, qual, func, mg = row
        else:
            continue
            
        if "active" in _canon(func) or "api" in _canon(comp) or "drugsubstance" in _canon(comp):
            if re.match(r"^\d+(\.\d+)?$", str(mg).replace(",", "")):
                strengths.append(_float2(mg))
    
    return sorted(list(dict.fromkeys(strengths)))

def extract_template_style_cues(template_tokens: Dict[str, Any], max_chars: int = 800) -> str:
    """
    Only a light stylistic nudge; we never copy numbers from template.
    """
    snippet = ""
    paras = template_tokens.get("paragraphs", [])
    if paras:
        snippet = " ".join(paras[:6])
    return snippet[:max_chars]

def parse_expected_headers_from_prompt(prompt_text: str) -> List[str]:
    """
    Expect a line like:
      Headers: ["Component","Quality Reference","Function","Quantity / Unit (mg per tablet)"]
    Otherwise, default to standard regulatory headers.
    """
    m = re.search(r"Headers\s*:\s*\[(.*?)\]", prompt_text, flags=re.S|re.I)
    if not m:
        return ["Component","Quality Reference","Function","Quantity / Unit (mg per tablet)"]
    inner = m.group(1)
    # split by quotes
    hdrs = re.findall(r'"(.*?)"|\'(.*?)\'', inner)
    headers = []
    for a,b in hdrs:
        headers.append(a or b)
    headers = [h for h in headers if h]
    return headers or ["Component","Quality Reference","Function","Quantity / Unit (mg per tablet)"]


#### RULES CORE UTILS #### 

def load_rules_from_text(rules_text: str) -> List[Dict[str, str]]:
    """
    Parse lines like: Rule Name: Rule Description
    """
    rules = []
    for line in rules_text.splitlines():
        line = line.strip()
        if not line or ":" not in line:
            continue
        name, desc = line.split(":", 1)
        rules.append({"name": _norm(name), "description": _norm(desc)})
    return rules

def format_rules_for_prompt(rules_list: List[Dict[str, str]]) -> str:
    return "\n".join([f"- {r['name']}: {r['description']}" for r in rules_list])


#### MULTI-SOURCE UTILS ####

def normalize_source_input(source_pdf_path: str = None, 
                          source_pdf_paths: List[str] = None) -> List[str]:
    """
    Normalize source input to always return a list of paths.
    Handles backward compatibility.
    
    Args:
        source_pdf_path: Single source path (backward compatibility)
        source_pdf_paths: Multiple source paths (new format)
        
    Returns:
        List of source paths
        
    Raises:
        ValueError: If no valid source paths provided
    """
    if source_pdf_paths:
        return source_pdf_paths
    elif source_pdf_path:
        return [source_pdf_path]
    else:
        raise ValueError("At least one source PDF must be provided")


def process_multiple_sources(source_paths: List[str]) -> List[Dict[str, Any]]:
    """
    Ingest multiple source PDFs and add traceability metadata.
    
    Args:
        source_paths: List of paths to source PDF files
        
    Returns:
        List of source token dictionaries, each with added file path metadata
    """
    from agentic_ai.ingest import ingest_pdf_doc_new
    
    all_source_tokens = []
    for src_path in source_paths:
        tokens = ingest_pdf_doc_new(src_path)["content"]
        # Add traceability metadata. Commented out as new implementation requires pure JSON content.
        # tokens['source_file_path'] = src_path
        # tokens['source_file_name'] = os.path.basename(src_path)
        all_source_tokens.append(tokens)
    return all_source_tokens


# Will be deprecated in the new doc gen implementation. Keeping it in case we need it in the fututre if we revert to old doc gen.
def combine_source_data(all_source_tokens: List[Dict[str, Any]]) -> Dict[str, Any]:
    """
    Combine multiple source token dictionaries into a single merged dictionary.
    
    Args:
        all_source_tokens: List of source token dictionaries
        
    Returns:
        Single merged dictionary with combined data and traceability
    """
    if not all_source_tokens:
        return {}
    
    # If only one source, return it directly
    if len(all_source_tokens) == 1:
        return all_source_tokens[0]
    
    # Multiple sources - combine them
    # Collect all source footnotes
    source_star_footnotes = [
        tokens.get("weight_star_footnote", "") 
        for tokens in all_source_tokens 
        if tokens.get("weight_star_footnote")
    ]
    combined_footnote = " ".join(source_star_footnotes)
    
    # Aggregate description tables from all sources
    all_description_tables = []
    for tokens in all_source_tokens:
        desc_table = tokens.get('description_table', '')
        if desc_table:
            source_label = f"[From: {tokens.get('source_file_name', 'unknown')}]"
            all_description_tables.append(f"{source_label}\n{desc_table}")
    combined_description_table = "\n\n".join(all_description_tables)
    
    # Create merged dictionary
    merged = {
        'product_code': all_source_tokens[0].get('product_code', ''),
        'description_table': combined_description_table,
        'weight_star_footnote': combined_footnote,
        'source_file_path': 'multiple_sources',
        'all_sources': all_source_tokens
    }
    
    return merged

# Function to return Merged JSON of sourrce documents for new Doc Gen implementation. - Aditya
def merge_source_documents_json(all_source_jsons: List[Dict[str, Any]]):
    """
    Take in either a single or a list of source document JSONs and merge them into one singular JSON structure.
    The output JSON will contain all the JSONs under a key "documents" as a dict.
    
    Args:
        all_source_tokens: List of source token dictionaries
        
    Returns:
        Single merged dictionary with combined data and traceability.
    """

    if not all_source_jsons:
        return {}
    
    # Set up merged dict
    merged_dict = {
        "documents": {}
    }

    # Combine into a single dict
    for idx, source_json in enumerate(all_source_jsons):
        doc_key = f"document_{idx + 1}"
        merged_dict["documents"][doc_key] = source_json

    return json.dumps(merged_dict, indent=2)

# Function to structure JSON in the format that our LLM wants
def convert_document_json_to_llm_text(document_json):
    """
    Converts a list of JSON items (paragraphs + tables) into a single text block
    suitable for sending to the LLM as `{document_text_json}`.

    Expected input format:
    [
        {"type": "paragraph", "text": "..."},
        {"type": "table", "data": [ [...], [...], ... ]},
        ...
    ]

    Returns a single string ready for LLM consumption.
    """

    output_lines = []

    for item in document_json:
        item_type = item.get("type")

        # -----------------------------
        # Handle Paragraphs
        # -----------------------------
        if item_type == "paragraph":
            text = (item.get("text") or "").strip()
            if text:
                output_lines.append(text)

        # -----------------------------
        # Handle Tables
        # -----------------------------
        elif item_type == "table":
            table_data = item.get("data", [])

            if not table_data or not isinstance(table_data, list):
                continue

            # Convert table rows to readable text
            output_lines.append("\n[Table]\n")

            headers = table_data[0]
            rows = table_data[1:]

            # Add header line
            output_lines.append(" | ".join(str(h) for h in headers))

            # Add separator
            output_lines.append("-" * 80)

            # Add each row
            for row in rows:
                output_lines.append(" | ".join(str(cell) for cell in row))

            output_lines.append("\n")  # spacing after table

        # -----------------------------
        # Anything else: ignore safely
        # -----------------------------
        else:
            continue

    # Join into final combined text block
    return "\n".join(output_lines).strip()

# Extract dictionaries from the output list for DOCX to JSON
def normalize_layout_blocks(
    blocks: List[Dict[str, Any]],
    *,
    keep_raw_blocks: bool = False
) -> Dict[str, Any]:
    """
    Normalize a list of layout blocks (paragraphs + tables)
    into an LLM-friendly document structure.

    Expected block shapes:
      - {"type": "paragraph", "text": "..."}
      - {"type": "table", "data": [[...], [...]]}

    Returns:
      {
        "text": str,
        "tables": List[Dict],
        "blocks": Optional[List[Dict]]
      }
    """

    normalized: Dict[str, Any] = {
        "text": "",
        "tables": [],
    }

    # Collect paragraph text
    paragraphs: List[str] = []

    for block in blocks:
        if not isinstance(block, dict):
            continue

        if block.get("type") == "paragraph":
            text = block.get("text", "")
            text = text.strip()

            if text:
                paragraphs.append(text)

    normalized["text"] = "\n".join(paragraphs)

    # Handle tables
    table_index = 1

    for block in blocks:
        if not isinstance(block, dict):
            continue

        if block.get("type") == "table":
            data = block.get("data")

            if not isinstance(data, list) or not data:
                continue

            headers = data[0]
            rows = data[1:] if len(data) > 1 else []

            normalized["tables"].append({
                "table_id": f"table_{table_index}",
                "headers": headers,
                "rows": rows,
            })

            table_index += 1

    if keep_raw_blocks:
        normalized["blocks"] = blocks

    return normalized

# Function to determine if we need Textract
def no_ocr_text(pdf_path, min_chars=500):
    try:
        with pdfplumber.open(pdf_path) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text and len(text.strip()) >= min_chars:
                    return False
    except Exception as e:
        logger.error(f"Error in processing document. Error:{e}")
        logger.info("PDF cannot be read because of differential formatiing. Will require Textract.")
    return True
