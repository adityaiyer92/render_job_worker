import os
import re
import logging
import pandas as pd
from datetime import datetime
from flask_api import (get_egnyte_token, list_egnyte_folder_contents_path, download_egnyte_file_to_temp, 
                       cleanup_memory, cleanup_temp_files, upload_generated_files_to_egnyte)
from agentic_ai.ingest import ingest_documents_parallel, sequential_ingest_documents
from agentic_ai.agentic_report_generation import agentic_report_generation, summarize_source_documents_using_claude
from agentic_ai.export import markdown_to_docx_report, docx_to_pdf
from agentic_ai.graph_flowchart import analyst_extract_plot_data,generate_professional_plots

logger = logging.getLogger(__name__)

# Try to import credentials, fall back to environment variables if not available
try:
    try:
        from credentials import DOMAIN, CLIENT_ID, CLIENT_SECRET, USERNAME, PASSWORD, ROOT_FOLDER, OPENAI_API_KEY, AZURE_AI_API_ENDPOINT, AZURE_AI_API_KEY, PSQL_CONN_STR, AZURE_AI_API_VERSION, AZURE_AI_DEPLOYMENT_NAME
    except ImportError:
        logger.info("credentials.py not found, attempting to load from environment variables.")
    EGNYTE_AVAILABLE = True
    OPENAI_AVAILABLE = True
    AZURE_OPENAI_AVAILABLE = True
except ImportError:
    # Use environment variables for deployment
    DOMAIN = os.getenv('EGNYTE_DOMAIN')
    CLIENT_ID = os.getenv('EGNYTE_CLIENT_ID')
    CLIENT_SECRET = os.getenv('EGNYTE_CLIENT_SECRET')
    USERNAME = os.getenv('EGNYTE_USERNAME')
    PASSWORD = os.getenv('EGNYTE_PASSWORD')
    ROOT_FOLDER = os.getenv('EGNYTE_ROOT_FOLDER')
    OPENAI_API_KEY = os.getenv('OPENAI_API_KEY')
    AZURE_AI_API_KEY = os.getenv('AZURE_AI_API_KEY')
    AZURE_AI_API_ENDPOINT = os.getenv('AZURE_AI_API_ENDPOINT')
    AZURE_AI_DEPLOYMENT_NAME = os.getenv('AZURE_AI_DEPLOYMENT_NAME')
    AZURE_AI_API_VERSION = os.getenv('AZURE_AI_API_VERSION')
    PSQL_CONN_STR = os.getenv('PSQL_CONN_STR')
    EGNYTE_AVAILABLE = all([DOMAIN, CLIENT_ID, CLIENT_SECRET, USERNAME, PASSWORD, ROOT_FOLDER])
    OPENAI_AVAILABLE = bool(OPENAI_API_KEY)     # flag for determining if deployment is using azure ai
    AZURE_OPENAI_AVAILABLE = bool(AZURE_AI_API_KEY and AZURE_AI_API_ENDPOINT)

def generate_report(args, process_callback):
    """
    Function to generate a report based on source documents pulled from Egnyte. 
    The documents are chosen based on front end selections.
    
    Args:
        args: Payload received from front end containing user selections.
        process_callback: Callback function to report progress.
    Returns:
        dict: Status of the report generation process.
    """
    source_temp_paths = []
    all_generated_images = []
    doc_out = None
    pdf_out = None
    try:
            # Extract required info from args
            # base_path = args.get("egnyte_base_path")
            try:
                base_path = args.get("egnyte_base_path")
                logger.info(f"Egnyte base path from args: {base_path}")
                if not base_path:
                    raise ValueError("Egnyte base path is missing in the arguments.")
                prompt_list = args.get("prompt_text")
                if not isinstance(prompt_list, list) or not prompt_list:
                    raise ValueError("prompt_text must be a non-empty list")
                baseline_prompt = prompt_list[0]
                if not baseline_prompt:
                    raise ValueError("Baseline prompt is missing in the arguments.")
                selections = args.get("dossier_data")
                selection_df = pd.DataFrame(selections)
                if selection_df.empty:
                    raise ValueError("Dossier data is empty or missing in the arguments.")
                project_code = selection_df['project_code'].unique().item()
                logger.info(f"Molecule/Project code from selections: {project_code}")
                section = selection_df['filing_type'].unique().item()
                logger.info(f"Section/filing type from selections: {section}")
                cdmo_name = selection_df['cdmo'].unique()
                campaign_numbers = selection_df['campaign'].unique()
            except Exception as e:
                logger.error(f"Error extracting arguments: {str(e)}")
                raise RuntimeError(f"Error extracting arguments: {str(e)}")

            total_steps = 7

            # Get source documents from Egnyte

            # Create Egnyte aceess token
            access_token = get_egnyte_token()
            if not access_token:
                raise RuntimeError("Failed to get Egnyte access token due to rate limiting")
            
            # Set path values for document retrieval
            source_docs_paths = []
            full_doc_val = ['pre/mfg', 'pre/Stability', 'pre/CTM', 'pre/Analytical', 'post/mfg', 'post/Stability', 'post/CTM', 'post/Analytical']
            if base_path.strip('/').split('/')[-1] == 'Client Rapport':
                source_docs_paths = [f"{base_path}/Molecule RAP-219/Quotient Sciences/Project RAP-219 (Campaign #5)/{val}" for val in full_doc_val]
            else:
                full_doc_val = ["Pre DP MFG", "Pre Analytical", "Pre Clinical Trial Material", "Pre Stability", "Post DP MFG", "Post Analytical", "Post Clinical Trial Material", "Post Stability"]
                for cdmo in cdmo_name:
                    for campaign in campaign_numbers:
                        for val in full_doc_val:
                            source_docs_paths.append(f"{base_path}/Project or Molecule {project_code}/{cdmo} {project_code}/Campaign# {campaign}; {cdmo} {project_code}/{val}")

            process_callback(1/total_steps, msg="Created Source Path List")

            # List of exact doc types to match
            list_of_doc_types = ["AM", "COA", "COC", "EBR", "MBR", "MVP", "MVR", "R&D",
                                "RMCOA", "SP", "SP RM COA", "SPCOC", "SPEBR", "SPMBR"]
            
            matched_docs = []

            escaped_patterns = [re.escape(p) for p in list_of_doc_types]

            patterns_str = "|".join(escaped_patterns)

            regex_match = re.compile(f"^({patterns_str})\\b.*\\.(pdf|docx)$", re.IGNORECASE)

            for path in source_docs_paths:
                target_response = list_egnyte_folder_contents_path(access_token, path)
                target_file_list = target_response.get("files", []) if target_response else []
                for file in target_file_list:
                    if regex_match.match(file.get("name")):
                        matched_docs.append(file)
                        logger.info(f"Matched source document {file.get('name')} in Egnyte in path {path}")
            
            if not matched_docs:
                raise RuntimeError("No matching source documents found in Egnyte")

            process_callback(2/total_steps, msg="Matched Source Documents in Egnyte")

            # Download source documents to temp location
            source_temp_paths = []
            all_generated_images = []
            for i, source_file in enumerate(matched_docs):
                if source_file.get('name', '').lower().endswith('.pdf'):
                    source_temp_path = download_egnyte_file_to_temp(access_token, source_file['entry_id'], '.pdf', source_file.get('path'))

                elif source_file.get('name', '').lower().endswith('.docx'):
                    source_temp_path = download_egnyte_file_to_temp(access_token, source_file['entry_id'], '.docx', source_file.get('path'))
                
                else:
                    logger.error(f"FAILED: Unsupported source file format for file {source_file.get('name')}. Only PDF and DOCX are supported.")
                
                if not source_temp_path:
                    logger.error(f"FAILED: Could not download source document {i+1} to temp location")
                    continue
                    
                source_temp_paths.append(source_temp_path)
                logger.info(f"SUCCESS: Source document {i+1} downloaded to {source_temp_path}")

            # Ingest source documents
            source_tokens_list = sequential_ingest_documents(file_paths=source_temp_paths)
            source_tokens_combined = {
                "documents": {}
            }
            for num, item in enumerate(source_tokens_list):
                source_tokens_combined["documents"][f"document_{num + 1}"] = item

            process_callback(3/total_steps, msg="Ingested Source Documents")
            
            # Summarizing larger documents
            summarized_source_documents = summarize_source_documents_using_claude(source_tokens_combined)

            # Agentic report generation
            try:
                llm_response = agentic_report_generation(source_tokens=summarized_source_documents,
                                                        baseline_prompt=baseline_prompt)
            except Exception as e:
                logger.error(f"LLM failed after retries due to error: {str(e)}")
                raise RuntimeError(f"LLM failed after retries due to error: {str(e)}")
            
            process_callback(4/total_steps, msg="Generated Report Content")
            
            # Convert to docx and generate urls
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            
            plot_map = {}
            try:
                clean_data_json = analyst_extract_plot_data(llm_response)
                # Generate plots in current directory
                plot_map = generate_professional_plots(clean_data_json, ".") 
                
                # Track these images for cleanup
                for path in plot_map.values():
                    all_generated_images.append(path)
            except Exception as e:
                logger.error(f"Plot generation failed: {e}")
                
            doc_out = f"{project_code}_DR_{timestamp}.docx"
            pdf_out = f"{project_code}_DR_{timestamp}.pdf"

            markdown_to_docx_report(markdown_text=llm_response, 
                            doc_section=section,
                            project_code=project_code,
                            output_path=doc_out,
                            plot_map=plot_map,
                            image_list=all_generated_images)
            
            docx_to_pdf(doc_out, pdf_out)
            logger.info(f"Exported report to DOCX: {doc_out}")
            process_callback(5/total_steps, msg="Exported Report to DOCX")

            # Upload files to Egnyte. Waiting on Dilip for Confirmation of Upload Folder.
            required_folder_name = f"{base_path}/Project or Molecule {project_code}/Reports {project_code} (AI)"
            target_folder_response = list_egnyte_folder_contents_path(access_token, required_folder_name)
            target_folder_id = target_folder_response.get("folder_id") if target_folder_response else None

            if not target_folder_id:
                raise RuntimeError(f"Target folder does not exist: {required_folder_name}")

            logger.info(f"Target folder ID: {target_folder_id}")

            upload_result = upload_generated_files_to_egnyte(access_token, doc_out, pdf_out, target_folder_id)

            if not upload_result:
                    logger.error("FAILED: Could not upload files to Egnyte")
                    raise RuntimeError("Failed to upload files to Egnyte")
            
            logger.info(f"SUCCESS: Files uploaded to Egnyte - {upload_result}")
            logger.info("DOCUMENT GENERATION PROCESS COMPLETED SUCCESSFULLY")
            process_callback(6/total_steps, msg="Uploaded Report to Egnyte")

            # Extract file URLs for output
            docx_url = upload_result.get('docx_url', 'N/A')
            pdf_url = upload_result.get('pdf_url', 'N/A')
            
            # Extract group_id from the individual upload results
            docx_result = upload_result.get('docx_result', {})
            pdf_result = upload_result.get('pdf_result', {})
            
            # Get group_id from the upload responses
            docx_file_id = docx_result.get('group_id', 'N/A') if docx_result else 'N/A'
            pdf_file_id = pdf_result.get('group_id', 'N/A') if pdf_result else 'N/A'
            
            # Construct full Egnyte file URLs using the group_id
            docx_url = f"https://{DOMAIN}/navigate/file/{docx_file_id}" if docx_file_id and docx_file_id != 'N/A' else 'N/A'
            pdf_url = f"https://{DOMAIN}/navigate/file/{pdf_file_id}" if pdf_file_id and pdf_file_id != 'N/A' else 'N/A'
            
            logger.info(f"Generated DOCX file URL: {docx_url}")
            logger.info(f"Generated PDF file URL: {pdf_url}")
            logger.info(f"DOCX group_id: {docx_file_id}")
            logger.info(f"PDF group_id: {pdf_file_id}")

            report_gen_status = {"success": True,
            "upload_result": upload_result,
            "docx_url": docx_url,
            "pdf_url": pdf_url,
            "docx_file_id": docx_file_id,
            "pdf_file_id": pdf_file_id}

            final_match_report = {
                "report_summary":{
                    "project_code": project_code,
                    "document_count": len(matched_docs),
                },
                "report_generation_status": report_gen_status
            }
            process_callback(7/total_steps, msg="Report Generation Completed")

            return {"status": "success",
                    "message": "Report generated successfully",
                    "final_match_report": final_match_report}

    except Exception as e:
            logger.error(f"An error occurred during report generation: {str(e)}")
            raise
    
    finally:
        # --- THE CLEANUP BLOCK ALWAYS RUNS, FOR SUCCESS OR FAILURE ---
        logger.info("--- Starting cleanup process ---")

        # Clean up downloaded source temp files
        if source_temp_paths:
            logger.info("Cleaning up downloaded temp source files...")
            for temp_path in source_temp_paths:
                try:
                    if os.path.exists(temp_path):
                        os.unlink(temp_path)
                except Exception as cleanup_error:
                    logger.error(f"Failed to delete temp source file {temp_path}: {cleanup_error}")

        # Clean up generated plot images
        if all_generated_images:
            logger.info("Cleaning up generated images...")
            for path in all_generated_images:
                try:
                    if os.path.exists(path):
                        os.unlink(path)
                except Exception as e:
                    logger.error(f"Failed to delete image {path}: {e}")

        # Clean up generated report files (docx and pdf)
        logger.info("Cleaning up generated report files...")
        if doc_out and os.path.exists(doc_out):
            try:
                os.unlink(doc_out)
            except Exception as e:
                logger.error(f"Failed to delete generated docx file {doc_out}: {e}")
        
        if pdf_out and os.path.exists(pdf_out):
            try:
                os.unlink(pdf_out)
            except Exception as e:
                logger.error(f"Failed to delete generated pdf file {pdf_out}: {e}")

        # Final memory cleanup
        logger.info("Performing final memory cleanup...")
        cleanup_memory()
        cleanup_temp_files()
        
        logger.info("--- Cleanup process finished ---")