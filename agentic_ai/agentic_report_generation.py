# Agentic LLM Report Generation
from litellm import completion
import re
import json
import logging
import time
from typing import List, Dict
from tenacity import (
    retry,
    stop_after_attempt,
    wait_exponential,
    wait_random_exponential,
    retry_if_exception_type,
    before_sleep_log
)

# Setup logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s"
)

logger = logging.getLogger(__name__)

# AWS Setup for LiteLLM
model_name = "bedrock/arn:aws:bedrock:us-east-2:537209237412:inference-profile/us.anthropic.claude-3-7-sonnet-20250219-v1:0"
aws_region = "us-east-2"

@retry(
    retry=retry_if_exception_type(Exception),
    wait=wait_random_exponential(multiplier=2, max=60),
    stop=stop_after_attempt(5),
    before_sleep=before_sleep_log(logger, logging.WARNING),
    reraise=True,
)
def call_claude_agent(system_message: str, user_messages: List[Dict], thinking_budget: int = 4000):
    """Generic wrapper for Claude 3.7 Thinking calls."""
    thinking_config = {"type": "enabled", "budget_tokens": thinking_budget}

    # Using the completion logic from your original snippet
    response = completion(
        model=model_name,
        messages=[{"role": "system", "content": system_message}] + user_messages,
        temperature=1.0,
        max_tokens=20000,
        thinking=thinking_config,
        aws_region_name=aws_region,
    )
    # Check token counts
    logger.info(f"\nPrompt Tokens used: {response.usage.prompt_tokens}")
    logger.info(f"Completion Tokens used: {response.usage.completion_tokens}")
    logger.info(f"Total Tokens used: {response.usage.total_tokens}")

    return response.choices[0].message.content

def agentic_report_generation(source_tokens: Dict, baseline_prompt: str, max_revisions: int = 2):
    """
    Generator-Critic Implementation:
    1. Generator writes the draft.
    2. Critic reviews against regulatory standards and source data.
    3. Generator refines based on feedback.
    """

    # Define CMC Writer
    writer_sys = """You are an expert scientific and regulatory writing assistant specializing in analytical development,
    drug product characterization, and dissolution method comparison reporting for small-molecule, solid, oral drug product.
    Produce clear, accurate, structured development reports that mirror standard industry documentation.
    Maintain a professional, objective tone and follow the required section structure. Ensure all data from the provided
    JSON is accurately represented in the narrative.

    CRITICAL INSTRUCTIONS:
    -You MUST include the <flowchart_data> JSON block at the end of the Manufacturing section.
    - You MUST include [INSERT_DISSOLUTION_PLOT:Batch=...] tags immediately after dissolution tables.
    - These tags are mandatory for system integration; do not omit them even in revised drafts.
    - Output the report inside <report> tags.
    - DO NOT include any preamble, greetings, or conversational filler (e.g., 'Here is the report' or 'I have addressed the feedback').
    - Only output the technical content.
    - Maintain a professional, objective tone."""

    # Define Regulatory Reviewer
    critic_sys = """You are a Senior Regulatory Affairs and QA Consultant.
    Review the draft provided in <report> tags.
    CHECKLIST:
    1. Does Section 3 contain the <flowchart_data> JSON block?
    2. Does Section 6.7 contain the [INSERT_DISSOLUTION_PLOT] tags?
    Identify data errors, ICH non-compliance, or formatting issues.
    If the report does not contain any missing information, or any logical shortcomings, say 'STATUS: DEVELOPMENTAL REPORT APPROVED'.
    Otherwise, list the specific points to fix."""

    # Generate inital report using one-shot call
    logger.info("--- Beginning initial report generation. ---")
    current_response = call_claude_agent(
        writer_sys,
        [
            {"role": "user", "content": f"Task: {baseline_prompt}"},
            {"role": "user", "content": f"Source Data: {json.dumps(source_tokens)}"}
        ]
    )

    # Agentic Loop to improve report output
    for i in range(max_revisions):
        logger.info(f"--- Performing Critic Reviewing Draft (Iteration {i+1}). ---")

        # The Critic looks at the source data AND the draft
        critic_input = [
            {"role": "user", "content": f"Source Data: {json.dumps(source_tokens)}"},
            {"role": "user", "content": f"Draft to Review: {current_response}"}
        ]

        critic_feedback = call_claude_agent(critic_sys, critic_input)

        if "STATUS: DEVELOPMENTAL REPORT APPROVED" in critic_feedback:
            logger.info("--- Report Approved. Exiting critic loop. ---")
            break

        logger.info(f"--- Improve report based on Critic feedback. ---")
        # The Generator gets the original task, the data, the old draft, and the feedback
        refine_input = [
            {"role": "user", "content": f"Source Data: {json.dumps(source_tokens)}"},
            {"role": "assistant", "content": current_response},
            {"role": "user", "content": f"Critique/Feedback: {critic_feedback}\n\nPlease provide an updated version of the report addressing all feedback."}
        ]

        current_response = call_claude_agent(writer_sys, refine_input)

    # Clean up generated document
    report_match = re.search(r'<report>(.*?)</report>', current_response, re.DOTALL)

    if report_match:
        final_report = report_match.group(1).strip()
    else:
        # Fallback if the model forgot the tags
        final_report = current_response.strip()

    return final_report

# Summary LLM Call definition
@retry(
    retry=retry_if_exception_type(Exception),
    wait=wait_random_exponential(multiplier=2, max=60),
    stop=stop_after_attempt(5),
    before_sleep=before_sleep_log(logger, logging.WARNING)
)
def call_claude_with_retry_aws(system_prompt, user_prompt, model_name, aws_region):
    """Single Claude call with automatic retry"""
    # Thinking mode setup
    thinking_config = {
        "type": "enabled",
        "budget_tokens": 2000
    }
    response = completion(
        model=model_name,
        messages=[
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ],
        temperature= 1.0,
        max_tokens=4000,
        thinking= thinking_config,
        aws_region_name=aws_region,
    )
    return response.choices[0].message.content

def summarize_source_documents_using_claude(source_dict):
    """Use Claude to summarize lengthy source docs first"""

    # Process source dict
    source_dict = source_dict['documents']

    # Create empty dict for output summaries
    summaries = {
        "documents": {}
        }

    # Set system prompt
    system_prompt = """
    You are a Chemistry, Manufacturing and Control (CMC) Subject Matter Expert (SME) and pharmaceutical document writer and reviewer
    specializing in small molecule, solid, oral dosage drug products.
    """

    # Iterate through source dict
    total_docs = len(source_dict)
    for idx, (doc_name, doc_content) in enumerate(source_dict.items(), 1):
        logger.info(f"Processing {idx}/{total_docs}: {doc_name}")

        summary_prompt = f"""
Identify and extract the following CMC-specific data points from the provided document.
The goal is to provide high-density technical data for a final Developmental Report.

<target_sections>
- EXECUTIVE_SUMMARY: High-level purpose and outcome.
- OBJECTIVE: Specific goal of this document/study.
- FORMULATION: Quantitative composition, ingredients, and batch size.
- MANUFACTURING_PARAMETERS: Specific settings (e.g., blender RPM, spray rate, inlet temp).
- BLEND_CHARACTERISTICS: Density, flow, LOD, particle size distribution.
- COMPRESSION_PARAMETERS: Press type, tooling, hardness, thickness, friability, disintegration.
- ANALYTICAL_RESULTS: Assay, impurities, dissolution profiles.
- STABILITY_DATA: Pull dates, conditions (e.g., 40C/75RH), and specific results.
- CONCLUSION: Final status or recommendations.
</target_sections>

<document_instructions>
- If the document is an MBR (Master Batch Record) document, extract all relevant CMC information from it.
- Do not omit any pertinent information from MBR.
</document_instructions>

<document>
{doc_content}
</document>

<extraction_rules>
1. NUMERICAL DATA: Extract ALL Numeric data that you find in the documents. Focus primarily in the tables.
2. NUMERIC PRECISION: Never say "Results were within spec." Instead, write "Assay: 99.8% (Spec: 98.0-102.0%)."
3. TABLES: If the document contains tables (especially Dissolution or Stability), reconstruct them as Markdown tables.
4. DATA ONLY: If a section (e.g., Compression) is not mentioned in this specific document, return null for that key.
5. BATCH_IDS: Identify and explicitly list all Batch Numbers mentioned.
</extraction_rules>

RETURN ONLY VALID JSON.
Example Format:
{{
  "batch_numbers": ["B123", "B124"],
  "document_type": "Stability Report",
  "data": {{
    "EXECUTIVE_SUMMARY": "...",
    "FORMULATION": "...",
    "etc": "..."
  }}
}}
"""

        try:
            if len(json.dumps(doc_content)) > 10000:
                raw_llm_response = call_claude_with_retry_aws(
                        system_prompt, summary_prompt, model_name, aws_region
                    )

                json_match = re.search(r'(\{.*\})', raw_llm_response, re.DOTALL)
                clean_response_content = json_match.group(1) if json_match else raw_llm_response
                summaries['documents'][doc_name] = clean_response_content
                logger.info(f"✓ Successfully processed {doc_name}")

                # Fixed delay between calls
                if idx < total_docs:
                    time.sleep(5)

            else:
                summaries['documents'][doc_name] = doc_content

        except Exception as e:
            logger.error(f"Failed to process {doc_name}: {str(e)}")
            summaries['documents'][doc_name] = f"ERROR: {str(e)}"

    return summaries