import os
import subprocess
import shlex
import re
from typing import Dict, Any
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx import Document as DocxWriter
from docx.shared import Pt, RGBColor
from docx.oxml import OxmlElement
from agentic_ai.mini_utils import _norm
from docx.shared import Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import RGBColor
from docx.enum.table import WD_TABLE_ALIGNMENT
import json
from agentic_ai.graph_flowchart import create_manufacturing_flowchart

# Summary:
# - convert_to_doc(): writes a bland DOCX from final tokens.
# - docx_to_pdf(): converts DOCX → PDF via LibreOffice (headless).
# ==========================================

def convert_to_doc(llm_tokens: Dict[str, Any], template_tokens: Dict[str, Any], out_path: str) -> Dict[str, Any]:
    doc = DocxWriter()
    meta = llm_tokens.get("meta", {})
    product_code = _norm(meta.get("product_code") or llm_tokens.get("product_code") or "PRODUCT_CODE")

    # Adding the header
    section = doc.sections[0]
    header = section.header

    header_paragraph = header.paragraphs[0]
    header_paragraph.text = template_tokens['header'][0]

    # Adding the footer
    footer = section.footer

    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.text = template_tokens['footer'][0]

    run = header_paragraph.add_run()
    run.add_text("Page ")

    # Add the PAGE field
    field_code = OxmlElement('w:fldSimple')
    field_code.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instr', 'PAGE')
    run._r.append(field_code)

    # Add separator (e.g., ' of ')
    run.add_text(" of ")

    # Add the NUMPAGES field
    run = header_paragraph.add_run()
    field_code = OxmlElement('w:fldSimple')
    field_code.set('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}instr', 'PAGE')
    run._r.append(field_code)

    # Title
    h = doc.add_paragraph(f"Regulatory Document – {product_code}")
    h.runs[0].font.size = Pt(16)

    # 3.2.P.1.1
    doc.add_paragraph("3.2.P.1.1 Description of the Dosage Form").runs[0].font.size = Pt(12)
    p11 = _norm(llm_tokens.get("sections",{}).get("3.2.P.1.1",{}).get("paragraph",""))
    doc.add_paragraph(p11 if p11 else "[MISSING]")

    # 3.2.P.1.2
    doc.add_paragraph("")
    doc.add_paragraph("3.2.P.1.2 Composition").runs[0].font.size = Pt(12)
    tbl = llm_tokens.get("sections",{}).get("3.2.P.1.2",{}).get("table",{})
    headers = tbl.get("headers",[])
    rows = tbl.get("rows",[])
    total = tbl.get("total_row",["","","",""])
    foot = tbl.get("footnote","")

    if headers:
        t = doc.add_table(rows=1+len(rows)+(1 if total else 0), cols=len(headers))
        t.style = "Table Grid"
        for j, val in enumerate(headers):
            t.cell(0,j).text = str(val)
        for i, row in enumerate(rows, start=1):
            for j, val in enumerate(row):
                t.cell(i,j).text = str(val)
        if total:
            r = len(rows)+1
            for j, val in enumerate(total):
                t.cell(r,j).text = str(val)
    if foot:
        doc.add_paragraph(foot)

    doc.save(out_path)
    return {"ok": True, "path": out_path}

def docx_to_pdf(docx_path: str, pdf_path: str) -> None:
    """
    Convert DOCX to PDF using LibreOffice headless.
    """
    try:
        # Ensure output dir exists
        outdir = os.path.dirname(os.path.abspath(pdf_path)) or "."
        cmd = f'soffice --headless --convert-to pdf "{docx_path}" --outdir "{outdir}"'
        subprocess.run(shlex.split(cmd), check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        # Move/rename if needed
        produced = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
        if produced != pdf_path:
            os.replace(produced, pdf_path)
    except Exception as e:
        print("[WARN] DOCX→PDF conversion failed; please install LibreOffice or convert manually.", e)

# Convert LLM Markdown output to DOCX for doc gen functionality
def markdown_to_docx(markdown_text: str, doc_section: str, project_code: str, output_path: str):
    """
    Convert Markdown-like LLM output into a DOCX file with robust handling of:
    - Headings (# through #####)
    - Paragraphs with inline formatting
    - Bold (**text** or __text__)
    - Italic (*text* or _text_)
    - Code blocks (```code```)
    - Inline code (`code`)
    - Bullet lists (-, *, +)
    - Numbered lists (1., 2., etc.)
    - Markdown tables with proper Word borders
    """
    document = DocxWriter()

    # Normalize input
    markdown_text = markdown_text.replace('\r\n', '\n').replace('\r', '\n')
    lines = markdown_text.split('\n')

    # ------------------------------------------------------------------
    # Header & Footer
    # ------------------------------------------------------------------
    def header_footer_mapping(doc_section):
        mapping_dict = {
            "P.1": "Description and Composition of the Drug Product",
            "P.2": "Pharmaceutical Development",
            "P.3": "Manufacture",
            "P.4": "Control of Excipients",
            "P.5": "Control of Drug Product",
            "P.6": "Reference Standards or Materials",
            "P.7": "Container Closure System",
            "P.8": "Stability"
        }
        return mapping_dict.get(doc_section, "")

    section_title = header_footer_mapping(_norm(doc_section))
    project_code = _norm(project_code)

    section = document.sections[0]

    header = section.header
    header_paragraph = header.paragraphs[0]
    header_paragraph.text = (
        "Harmony Pharma Group\n"
        f"3.2.{_norm(doc_section)}. {section_title}\t\t\t{project_code}\n"
    )

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.text = (
        "VV-QUAL-0010000,v1.0\n"
        "Last Approved 05 Aug 2025\tCONFIDENTIAL\n"
    )

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------
    def add_formatted_paragraph(text, style=None):
        """Add paragraph with **bold**, *italic*, and `code` support."""
        p = document.add_paragraph()
        if style:
            p.style = style

        # Handle inline code first (so it doesn't conflict with italic)
        parts = re.split(r'(`[^`]+`)', text)

        for part in parts:
            if part.startswith('`') and part.endswith('`'):
                # Inline code
                run = p.add_run(part[1:-1])
                run.font.name = 'Courier New'
                run.font.size = Pt(9)
            else:
                # Process bold and italic
                add_formatted_text(p, part)

    def add_formatted_text(paragraph, text):
        """Process bold and italic formatting in text."""
        # Pattern matches **bold**, __bold__, *italic*, _italic_
        # Use negative lookbehind/lookahead to avoid matching within words
        pattern = r'(\*\*|__)(.*?)\1|(?<!\w)(\*|_)(?!\s)(.*?)(?<!\s)\3(?!\w)'

        cursor = 0
        for match in re.finditer(pattern, text):
            # Add text before match
            before = text[cursor:match.start()]
            if before:
                paragraph.add_run(before)

            # Determine if bold or italic
            if match.group(1):  # ** or __
                run = paragraph.add_run(match.group(2))
                run.bold = True
            elif match.group(3):  # * or _
                run = paragraph.add_run(match.group(4))
                run.italic = True

            cursor = match.end()

        # Add remaining text
        if cursor < len(text):
            paragraph.add_run(text[cursor:])

    def set_table_borders(table):
        """Apply table-level borders for proper rendering."""
        tbl = table._tbl
        tblPr = tbl.tblPr
        if tblPr is None:
            tblPr = OxmlElement("w:tblPr")
            tbl.insert(0, tblPr)

        # Remove any existing borders
        existing_borders = tblPr.find(qn('w:tblBorders'))
        if existing_borders is not None:
            tblPr.remove(existing_borders)

        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            element = OxmlElement(f"w:{edge}")
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), "6")
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), "000000")
            borders.append(element)

        tblPr.append(borders)

    def parse_markdown_table(table_lines):
        """Parse markdown table, handling edge cases."""
        if not table_lines or len(table_lines) < 2:
            return [], []

        # Parse headers
        header_line = table_lines[0].strip()
        if not header_line.startswith('|') or not header_line.endswith('|'):
            # Try to handle malformed tables
            headers = [h.strip() for h in header_line.split('|') if h.strip()]
        else:
            headers = [h.strip() for h in header_line.split('|')[1:-1]]

        # Skip separator line (index 1)
        rows = []
        for row_line in table_lines[2:]:
            row_line = row_line.strip()
            if not row_line or not '|' in row_line:
                continue

            if not row_line.startswith('|') or not row_line.endswith('|'):
                cols = [c.strip() for c in row_line.split('|') if c.strip()]
            else:
                cols = [c.strip() for c in row_line.split('|')[1:-1]]

            # Pad or truncate to match header count
            while len(cols) < len(headers):
                cols.append('')
            cols = cols[:len(headers)]

            rows.append(cols)

        return headers, rows

    def is_table_separator(line):
        """Check if line is a table separator (e.g., |---|---|)."""
        stripped = line.strip()
        if not stripped.startswith('|'):
            return False
        parts = [p.strip() for p in stripped.split('|')[1:-1]]
        return all(re.match(r'^:?-+:?$', p) for p in parts if p)

    def detect_heading_level(line):
        """Detect heading level from # symbols."""
        match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if match:
            level = len(match.group(1))
            text = match.group(2).strip()
            return level, text
        return None, None

    def is_list_item(line):
        """Check if line is a bullet or numbered list item."""
        stripped = line.lstrip()
        # Bullet: -, *, +
        if re.match(r'^[-*+]\s+', stripped):
            return 'bullet', re.sub(r'^[-*+]\s+', '', stripped)
        # Numbered: 1., 2., etc.
        if re.match(r'^\d+\.\s+', stripped):
            return 'numbered', re.sub(r'^\d+\.\s+', '', stripped)
        return None, None
    
    def add_formatted_cell(cell, text):

        """

        Add text to a table cell with **bold**, *italic*, and `code` support.

        """

        # Clear default empty paragraph

        cell.text = ''

        p = cell.add_paragraph()



        # Handle inline code first

        parts = re.split(r'(`[^`]+`)', text)



        for part in parts:

            if part.startswith('`') and part.endswith('`'):

                run = p.add_run(part[1:-1])

                run.font.name = 'Courier New'

                run.font.size = Pt(9)

            else:

                add_formatted_text(p, part)

    # ------------------------------------------------------------------
    # Main parsing loop
    # ------------------------------------------------------------------
    i = 0
    in_code_block = False
    code_buffer = []

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Handle code blocks
        if stripped.startswith('```'):
            if in_code_block:
                # End code block
                code_text = '\n'.join(code_buffer)
                p = document.add_paragraph(code_text)
                p.style = 'Normal'
                for run in p.runs:
                    run.font.name = 'Courier New'
                    run.font.size = Pt(9)
                code_buffer = []
                in_code_block = False
            else:
                # Start code block
                in_code_block = True
            i += 1
            continue

        if in_code_block:
            code_buffer.append(line)
            i += 1
            continue

        # Detect headings
        level, heading_text = detect_heading_level(stripped)
        if level:
            style_map = {
                1: 'Heading 1',
                2: 'Heading 2',
                3: 'Heading 3',
                4: 'Heading 4',
                5: 'Heading 5',
                6: 'Heading 5',
            }
            add_formatted_paragraph(heading_text, style_map[level])
            i += 1
            continue

        # Detect tables
        if stripped.startswith('|') and i + 1 < len(lines) and is_table_separator(lines[i + 1]):
            table_buffer = []
            # Collect all table lines
            while i < len(lines):
                current_line = lines[i].strip()
                if not current_line.startswith('|'):
                    break
                table_buffer.append(current_line)
                i += 1

            if len(table_buffer) >= 2:
                headers, rows = parse_markdown_table(table_buffer)

                if headers:
                    table = document.add_table(rows=1, cols=len(headers))

                    # Set header row with styling
                    for idx, header in enumerate(headers):
                        cell = table.rows[0].cells[idx]
                        cell.text = header

                        # Make headers bold
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                run.bold = True

                        # Add gray background color to header
                        shading_elm = OxmlElement('w:shd')
                        shading_elm.set(qn('w:fill'), 'D3D3D3')  # Light gray
                        cell._element.get_or_add_tcPr().append(shading_elm)

                    # Add data rows
                    for row_data in rows:
                        row_cells = table.add_row().cells
                        for idx, value in enumerate(row_data):
                            add_formatted_cell(row_cells[idx], value)

                    # Apply borders
                    set_table_borders(table)

            continue

        # Detect list items
        list_type, list_text = is_list_item(line)
        if list_type:
            if list_type == 'bullet':
                p = document.add_paragraph(style='List Bullet')
            else:
                p = document.add_paragraph(style='List Number')
            add_formatted_text(p, list_text)
            i += 1
            continue

        # Empty lines
        if stripped == '':
            document.add_paragraph()
            i += 1
            continue

        # Regular paragraph
        add_formatted_paragraph(stripped)
        i += 1

    # ------------------------------------------------------------------
    # Save output
    # ------------------------------------------------------------------
    document.save(output_path)
    return {"ok": True, "path": output_path}

def _norm(text):
    """Normalize text by stripping whitespace."""
    return text.strip() if text else ""
# Converts LLM Markdown output to DOCX for report functionlity
def markdown_to_docx_report(markdown_text: str, doc_section: str, project_code: str, output_path: str, plot_map: dict, image_list: list):
    """
    Convert Markdown-like LLM output into a DOCX file with robust handling of:
    - Headings (# through #####)
    - Paragraphs with inline formatting
    - Bold (**text** or __text__)
    - Italic (*text* or _text_)
    - Code blocks (```code```)
    - Inline code (`code`)
    - Bullet lists (-, *, +)
    - Numbered lists (1., 2., etc.)
    - Markdown tables with proper Word borders
    """
    document = DocxWriter()

    # Normalize input
    markdown_text = markdown_text.replace('\r\n', '\n').replace('\r', '\n')
    lines = markdown_text.split('\n')

    # ------------------------------------------------------------------
    # Header & Footer
    # ------------------------------------------------------------------
    def set_header_table_borders(table):
      tbl = table._tbl
      tblPr = tbl.tblPr
      borders = OxmlElement('w:tblBorders')

      for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
          element = OxmlElement(f'w:{edge}')
          element.set(qn('w:val'), 'single')
          element.set(qn('w:sz'), '12')      # thicker like reference
          element.set(qn('w:space'), '0')
          element.set(qn('w:color'), '808080')  # grey border like sample
          borders.append(element)

      tblPr.append(borders)
    def header_footer_mapping(doc_section):
        mapping_dict = {
            "P.1": "Description and Composition of the Drug Product",
            "P.2": "Pharmaceutical Development",
            "P.3": "Manufacture",
            "P.4": "Control of Excipients",
            "P.5": "Control of Drug Product",
            "P.6": "Reference Standards or Materials",
            "P.7": "Container Closure System",
            "P.8": "Stability"
        }
        return mapping_dict.get(doc_section, "")

    section_title = header_footer_mapping(_norm(doc_section))
    project_code = _norm(project_code)

    section = document.sections[0]

    grey_color = RGBColor(128, 128, 128)

    header = section.header

    # Clear header safely
    for _ in range(len(header.paragraphs)):
        p = header.paragraphs[0]
        p._element.getparent().remove(p._element)

    grey_color = RGBColor(128, 128, 128)
    HEADER_WIDTH = Inches(6.5)  # Full width to match content margins

    # Create 2×3 table WITH REQUIRED WIDTH
    hdr_table = header.add_table(rows=2, cols=3, width=HEADER_WIDTH)
    hdr_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr_table.autofit = False
    hdr_table.allow_autofit = False
    set_header_table_borders(hdr_table)

    # Set column widths
    hdr_table.columns[0].width = Inches(2.2)
    hdr_table.columns[1].width = Inches(3.6)
    hdr_table.columns[2].width = Inches(0.7)

    # -------- Row 1 --------
    c00 = hdr_table.cell(0, 0)
    run00 = c00.paragraphs[0].add_run("Harmony Pharma Group")
    run00.bold = True
    run00.font.color.rgb = grey_color
    run00.font.size = Pt(9)

    c01 = hdr_table.cell(0, 1)
    run01 = c01.paragraphs[0].add_run(f"Title: {header_footer_mapping(_norm(doc_section))}")
    run01.bold = True
    run01.font.color.rgb = grey_color
    run01.font.size = Pt(9)

    c02 = hdr_table.cell(0, 2)
    p02 = c02.paragraphs[0]
    p02.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run02 = p02.add_run("Revision:\n1.0")
    run02.bold = True
    run02.font.color.rgb = grey_color
    run02.font.size = Pt(9)

    # -------- Row 2 --------
    c10 = hdr_table.cell(1, 0)
    c10.paragraphs[0].add_run("Document Number: VV-QUAL-0010000").font.color.rgb = grey_color
    c10.paragraphs[0].runs[0].font.size = Pt(9)

    c11 = hdr_table.cell(1, 1)
    c11.paragraphs[0].add_run(
        f"3.2.{_norm(doc_section)}. {header_footer_mapping(_norm(doc_section))}"
    ).font.color.rgb = grey_color
    c11.paragraphs[0].runs[0].font.size = Pt(9)

    c12 = hdr_table.cell(1, 2)
    p12 = c12.paragraphs[0]
    p12.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run12 = p12.add_run(project_code)
    run12.font.color.rgb = grey_color
    run12.font.size = Pt(9)

    # Add line space after header table
    header_spacer = header.add_paragraph()
    header_spacer.paragraph_format.space_after = Pt(12)

    footer = section.footer
    footer_paragraph = footer.paragraphs[0]
    footer_paragraph.text = "" # Clear initial text
    footer_run = footer_paragraph.add_run(
        "VV-QUAL-0010000,v1.0\n"
        "Last Approved 05 Aug 2025\tCONFIDENTIAL\n"
    )
    footer_run.font.color.rgb = grey_color

    # ------------------------------------------------------------------
    # Helpers
    # ------------------------------------------------------------------
    def add_formatted_paragraph(text, style=None):
        """Add paragraph with **bold**, *italic*, and `code` support."""
        p = document.add_paragraph()
        if style:
            p.style = style

        # Handle inline code first (so it doesn't conflict with italic)
        parts = re.split(r'(`[^`]+`)', text)

        for part in parts:
            if part.startswith('`') and part.endswith('`'):
                # Inline code
                run = p.add_run(part[1:-1])
                run.font.name = 'Courier New'
                run.font.size = Pt(9)
            else:
                # Process bold and italic
                add_formatted_text(p, part)

    def add_formatted_text(paragraph, text):
        """Process bold and italic formatting in text."""
        # Pattern matches **bold**, __bold__, *italic*, _italic_
        # Use negative lookbehind/lookahead to avoid matching within words
        pattern = r'(\*\*|__)(.*?)\1|(?<!\w)(\*|_)(?!\s)(.*?)(?<!\s)\3(?!\w)'

        cursor = 0
        for match in re.finditer(pattern, text):
            # Add text before match
            before = text[cursor:match.start()]
            if before:
                paragraph.add_run(before)

            # Determine if bold or italic
            if match.group(1):  # ** or __
                run = paragraph.add_run(match.group(2))
                run.bold = True
            elif match.group(3):  # * or _
                run = paragraph.add_run(match.group(4))
                run.italic = True

            cursor = match.end()

        # Add remaining text
        if cursor < len(text):
            paragraph.add_run(text[cursor:])

    def set_table_borders(table):
        """Apply table-level borders for proper rendering."""
        tbl = table._tbl
        tblPr = tbl.tblPr
        if tblPr is None:
            tblPr = OxmlElement("w:tblPr")
            tbl.insert(0, tblPr)

        # Remove any existing borders
        existing_borders = tblPr.find(qn('w:tblBorders'))
        if existing_borders is not None:
            tblPr.remove(existing_borders)

        borders = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            element = OxmlElement(f"w:{edge}")
            element.set(qn("w:val"), "single")
            element.set(qn("w:sz"), "6")
            element.set(qn("w:space"), "0")
            element.set(qn("w:color"), "000000")
            borders.append(element)

        tblPr.append(borders)

    def parse_markdown_table(table_lines):
        """Parse markdown table, handling edge cases."""
        if not table_lines or len(table_lines) < 2:
            return [], []

        # Parse headers
        header_line = table_lines[0].strip()
        if not header_line.startswith('|') or not header_line.endswith('|'):
            # Try to handle malformed tables
            headers = [h.strip() for h in header_line.split('|') if h.strip()]
        else:
            headers = [h.strip() for h in header_line.split('|')[1:-1]]

        # Skip separator line (index 1)
        rows = []
        for row_line in table_lines[2:]:
            row_line = row_line.strip()
            if not row_line or not '|' in row_line:
                continue

            if not row_line.startswith('|') or not row_line.endswith('|'):
                cols = [c.strip() for c in row_line.split('|') if c.strip()]
            else:
                cols = [c.strip() for c in row_line.split('|')[1:-1]]

            # Pad or truncate to match header count
            while len(cols) < len(headers):
                cols.append('')
            cols = cols[:len(headers)]

            rows.append(cols)

        return headers, rows

    def is_table_separator(line):
        """Check if line is a table separator (e.g., |---|---|)."""
        stripped = line.strip()
        if not stripped.startswith('|'):
            return False
        parts = [p.strip() for p in stripped.split('|')[1:-1]]
        return all(re.match(r'^:?-+:?$', p) for p in parts if p)

    def detect_heading_level(line):
        """Detect heading level from # symbols."""
        match = re.match(r'^(#{1,6})\s+(.+)$', line)
        if match:
            level = len(match.group(1))
            text = match.group(2).strip()
            return level, text
        return None, None

    def is_list_item(line):
        """Check if line is a bullet or numbered list item."""
        stripped = line.lstrip()
        # Bullet: -, *, +
        if re.match(r'^[-*+]\s+', stripped):
            return 'bullet', re.sub(r'^[-*+]\s+', '', stripped)
        # Numbered: 1., 2., etc.
        if re.match(r'^\d+\.\s+', stripped):
            return 'numbered', re.sub(r'^\d+\.\s+', '', stripped)
        return None, None
    
    def add_formatted_cell(cell, text):

        """

        Add text to a table cell with **bold**, *italic*, and `code` support.

        """

        # Clear default empty paragraph

        cell.text = ''

        p = cell.add_paragraph()



        # Handle inline code first

        parts = re.split(r'(`[^`]+`)', text)



        for part in parts:

            if part.startswith('`') and part.endswith('`'):

                run = p.add_run(part[1:-1])

                run.font.name = 'Courier New'

                run.font.size = Pt(9)

            else:

                add_formatted_text(p, part)

    # ------------------------------------------------------------------
    # Main parsing loop
    # ------------------------------------------------------------------
    i = 0
    in_code_block = False
    code_buffer = []

    while i < len(lines):
        line = lines[i]
        stripped = line.strip()

        # Handle code blocks
        if stripped.startswith('```'):
            if in_code_block:
                # End code block
                code_text = '\n'.join(code_buffer)
                p = document.add_paragraph(code_text)
                p.style = 'Normal'
                for run in p.runs:
                    run.font.name = 'Courier New'
                    run.font.size = Pt(9)
                code_buffer = []
                in_code_block = False
            else:
                # Start code block
                in_code_block = True
            i += 1
            continue

        if in_code_block:
            code_buffer.append(line)
            i += 1
            continue

        # Detect headings
        level, heading_text = detect_heading_level(stripped)
        if level:
            style_map = {
                1: 'Heading 1',
                2: 'Heading 2',
                3: 'Heading 3',
                4: 'Heading 4',
                5: 'Heading 5',
                6: 'Heading 5'  # Use Heading 5 for level 6
            }
            add_formatted_paragraph(heading_text, style_map[level])
            i += 1
            continue
        
        if "<flowchart_data>" in line:
            full_text = "\n".join(lines[i:])
            match = re.search(r'<flowchart_data>(.*?)</flowchart_data>', full_text, re.DOTALL)
            if match:
                try:
                    flow_data_json = json.loads(match.group(1).strip())
                    steps = flow_data_json.get("steps", [])
                    chart_title = flow_data_json.get("title", "Process Flow")

                    # 1. Generate path (Current directory + unique index)
                    chart_path = f"temp_flowchart_{i}.png"
                    
                    # 2. Call your custom flowchart function
                    create_manufacturing_flowchart(steps, chart_path, title=chart_title)
                    
                    # 3. ADD TO TRACKING LIST for cleanup later
                    image_list.append(chart_path)

                    # 4. Insert into Word
                    p = document.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.add_run().add_picture(chart_path, width=Inches(6.5))

                    i += match.group(0).count('\n') + 1
                    continue
                except Exception as e:
                    print(f"Flowchart Error: {e}")

        # B. Handle Dynamic Dissolution Plots
        plot_match = re.search(r'\[INSERT_DISSOLUTION_PLOT:(Batch|Comparison)=(.+?)\]', line)
        if plot_match:
            # .strip() and .replace() to handle "1.25" vs "1.25mg"
            key = plot_match.group(2).strip()
            
            # Try direct match, then try adding 'mg' if it's a batch key
            image_path = plot_map.get(key) or plot_map.get(f"{key}mg")
            
            if image_path :
                p = document.add_paragraph()
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p.add_run().add_picture(image_path, width=Inches(5))
            else:
                # This prevents a crash and tells you exactly what went wrong
                print(f"⚠️ Warning: Image file not found for key '{key}'. Path: {image_path}")
            
            i += 1
            continue


        # Detect tables
        if stripped.startswith('|') and i + 1 < len(lines) and is_table_separator(lines[i + 1]):
            table_buffer = []
            # Collect all table lines
            while i < len(lines):
                current_line = lines[i].strip()
                if not current_line.startswith('|'):
                    break
                table_buffer.append(current_line)
                i += 1

            if len(table_buffer) >= 2:
                headers, rows = parse_markdown_table(table_buffer)

                if headers:
                    table = document.add_table(rows=1, cols=len(headers))

                    # Set header row with styling
                    for idx, header in enumerate(headers):
                        cell = table.rows[0].cells[idx]
                        cell.text = header

                        # Make headers bold
                        for paragraph in cell.paragraphs:
                            for run in paragraph.runs:
                                run.bold = True

                        # Add gray background color to header
                        shading_elm = OxmlElement('w:shd')
                        shading_elm.set(qn('w:fill'), 'D3D3D3')  # Light gray
                        cell._element.get_or_add_tcPr().append(shading_elm)

                    # Add data rows
                    for row_data in rows:
                        row_cells = table.add_row().cells
                        for idx, value in enumerate(row_data):
                            add_formatted_cell(row_cells[idx], value)

                    # Apply borders
                    set_table_borders(table)

            continue

        # Detect list items
        list_type, list_text = is_list_item(line)
        if list_type:
            if list_type == 'bullet':
                p = document.add_paragraph(style='List Bullet')
            else:
                p = document.add_paragraph(style='List Number')
            add_formatted_text(p, list_text)
            i += 1
            continue

        # Empty lines
        if stripped == '':
            document.add_paragraph()
            i += 1
            continue

        # Regular paragraph
        add_formatted_paragraph(stripped)
        i += 1

    # ------------------------------------------------------------------
    # Save output
    # ------------------------------------------------------------------
    document.save(output_path)
    return {"ok": True, "path": output_path}
