from docx import Document
from docx.shared import Pt, RGBColor, Inches, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import glob
import os
import logging
import time
from datetime import date

# Software requirements for each product version (year)
software_requirements = {
    "2012": {
        "RHEL": {"Certified Version": "6.5", "Certified Whole Value": "6.5"},
        "Tomcat": {"Certified Version": "7.0.42", "Certified Whole Value": "7.0.42"},
        "JBoss": {"Certified Version": "6.1.1", "Certified Whole Value": "6.1.1"},
        "IBM WebSphere MQ": {"Certified Version": "8.5.5.1", "Certified Whole Value": "8.5.5.1"},
        "OpenJDK": {"Certified Version": "1.7.0.45", "Certified Whole Value": "1.7.0.45"},
        "Oracle Server": {"Certified Version": "11.2.0.4.0", "Certified Whole Value": "112040"},
        "Oracle Client": {"Certified Version": "11.2.0.4.0", "Certified Whole Value": "112040"}
    },
    "2013": {
        "RHEL": {"Certified Version": "6.5", "Certified Whole Value": "6.5"},
        "Tomcat": {"Certified Version": "7.0.42", "Certified Whole Value": "7.0.42"},
        "JBoss": {"Certified Version": "6.1.1", "Certified Whole Value": "6.1.1"},
        "IBM WebSphere MQ": {"Certified Version": "8.5.5.1", "Certified Whole Value": "8.5.5.1"},
        "OpenJDK": {"Certified Version": "1.7.0.45", "Certified Whole Value": "1.7.0.45"},
        "Oracle Server": {"Certified Version": "11.2.0.4.0", "Certified Whole Value": "112040"},
        "Oracle Client": {"Certified Version": "11.2.0.4.0", "Certified Whole Value": "112040"}
    },
    "2014": {
        "RHEL": {"Certified Version": "6.5", "Certified Whole Value": "6.5"},
        "Tomcat": {"Certified Version": "7.0.42", "Certified Whole Value": "7.0.42"},
        "JBoss": {"Certified Version": "6.1.1", "Certified Whole Value": "6.1.1"},
        "IBM WebSphere MQ": {"Certified Version": "8.5.5.1", "Certified Whole Value": "8.5.5.1"},
        "OpenJDK": {"Certified Version": "1.7.0.45", "Certified Whole Value": "1.7.0.45"},
        "Oracle Server": {"Certified Version": "11.2.0.4.0", "Certified Whole Value": "112040"},
        "Oracle Client": {"Certified Version": "11.2.0.4.0", "Certified Whole Value": "112040"}
    },
    "2015": {
        "RHEL": {"Certified Version": "7.0", "Certified Whole Value": "7.0"},
        "Tomcat": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "JBoss": {"Certified Version": "6.3.0", "Certified Whole Value": "6.3.0"},
        "IBM WebSphere MQ": {"Certified Version": "8.5.5.4", "Certified Whole Value": "8.5.5.4"},
        "OpenJDK": {"Certified Version": "1.7.0.75", "Certified Whole Value": "1.7.0.75"},
        "Oracle Server": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"},
        "Oracle Client": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"}
    },
    "2016": {
        "RHEL": {"Certified Version": "7.1", "Certified Whole Value": "7.1"},
        "Tomcat": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "JBoss": {"Certified Version": "6.4.0", "Certified Whole Value": "6.4.0"},
        "IBM WebSphere MQ": {"Certified Version": "8.5.5.7", "Certified Whole Value": "8.5.5.7"},
        "OpenJDK": {"Certified Version": "1.8.0.51", "Certified Whole Value": "1.8.0.51"},
        "Oracle Server": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"},
        "Oracle Client": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"}
    },
    "2017": {
        "RHEL": {"Certified Version": "7.2", "Certified Whole Value": "7.2"},
        "Tomcat": {"Certified Version": "8.5.6", "Certified Whole Value": "8.5.6"},
        "JBoss": {"Certified Version": "6.2", "Certified Whole Value": "6.2"},
        "IBM WebSphere MQ": {"Certified Version": "8.0.0", "Certified Whole Value": "8.0.0"},
        "OpenJDK": {"Certified Version": "1.8.0.111", "Certified Whole Value": "1.8.0.111"},
        "Oracle Server": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"},
        "Oracle Client": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"}
    },
    "2018": {
        "RHEL": {"Certified Version": "7.4", "Certified Whole Value": "7.4"},
        "Tomcat": {"Certified Version": "8.5.24", "Certified Whole Value": "8.5.24"},
        "JBoss": {"Certified Version": "7.0.1", "Certified Whole Value": "7.0.1"},
        "IBM WebSphere MQ": {"Certified Version": "9.0.0", "Certified Whole Value": "9.0.0"},
        "OpenJDK": {"Certified Version": "1.8.0.151", "Certified Whole Value": "180151"},
        "Oracle Server": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"},
        "Oracle Client": {"Certified Version": "12.2.0.1.0", "Certified Whole Value": "122010"}
    },
    "2019": {
        "RHEL": {"Certified Version": "7.6", "Certified Whole Value": "7.6"},
        "Tomcat": {"Certified Version": "9.0.21", "Certified Whole Value": "9.0.21"},
        "JBoss": {"Certified Version": "7.4", "Certified Whole Value": "7.4"},
        "IBM WebSphere MQ": {"Certified Version": "9.0.0", "Certified Whole Value": "9.0.0"},
        "OpenJDK": {"Certified Version": "1.8.0.191", "Certified Whole Value": "180191"},
        "Oracle Server": {"Certified Version": "18.3.0.0.0", "Certified Whole Value": "183000"},
        "Oracle Client": {"Certified Version": "18.3.0.0.0", "Certified Whole Value": "183000"}
    },
    "2020": {
        "RHEL": {"Certified Version": "7.6", "Certified Whole Value": "7.6"},
        "Tomcat": {"Certified Version": "9.0.21", "Certified Whole Value": "9.0.21"},
        "JBoss": {"Certified Version": "7.4", "Certified Whole Value": "7.4"},
        "IBM WebSphere MQ": {"Certified Version": "9.1", "Certified Whole Value": "9.1"},
        "OpenJDK": {"Certified Version": "1.8.0.191", "Certified Whole Value": "180191"},
        "Oracle Server": {"Certified Version": "19.3.0.0.0", "Certified Whole Value": "193000"},
        "Oracle Client": {"Certified Version": "19.3.0.0.0", "Certified Whole Value": "193000"}
    }
}

def get_full_product_name(product_name):
    """Map product_name to its full form."""
    product_mapping = {
        "WMOS": "WareHouse Management for Open System",
        "WM": "WareHouse Management for Open System",
        "MIF": "Man Integration Framework",
        "SCI": "Supply Chain Integration",
        "CA": "Combined Applications",
        "DFIO": "Demand Forecasting Operations"
    }
    return product_mapping.get(product_name, product_name)

def get_software_requirements(product_version):
    """Fetch software requirements for a given product version."""
    return software_requirements.get(product_version[:4], {
        "RHEL": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "Tomcat": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "JBoss": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "IBM WebSphere MQ": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "OpenJDK": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "Oracle Server": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"},
        "Oracle Client": {"Certified Version": "Unknown", "Certified Whole Value": "Unknown"}
    })

def set_document_styles(doc):
    """Set custom styles for headings and normal text."""
    # Title style (used for header and TOC title)
    title_style = doc.styles['Title']
    title_style.font.name = 'Century Gothic'
    title_style.font.size = Pt(28)
    title_style.font.color.rgb = RGBColor(0, 0, 80)
    #title_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # Heading 1 style (used for main sections)
    heading1_style = doc.styles['Heading 1']
    heading1_style.font.name = 'Century Gothic'
    heading1_style.font.size = Pt(28)
    heading1_style.font.color.rgb = RGBColor(0, 0, 80)
    #heading1_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # Heading 2 style (used for subsections)
    heading2_style = doc.styles['Heading 2']
    heading2_style.font.name = 'Century Gothic'
    heading2_style.font.size = Pt(20)
    heading2_style.font.color.rgb = RGBColor(0, 0, 80)
    #heading2_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    # Heading 3 style (used for sub-subsections like table names)
    if 'Heading 3' in doc.styles:
        heading3_style = doc.styles['Heading 3']
    else:
        heading3_style = doc.styles.add_style('Heading 3', 1)
    heading3_style.base_style = doc.styles['Heading 2']
    heading3_style.font.name = 'Century Gothic'
    heading3_style.font.size = Pt(16)
    heading3_style.font.color.rgb = RGBColor(0, 0, 80)
    #heading3_style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    #rajsk
    #For title and disclaimer pages
    # Title_Heading1 style
    heading6_style = doc.styles.add_style('Title_Heading1', 1)  # 1 means Paragraph style
    heading6_style.font.name = 'Century Gothic'
    heading6_style.font.size = Pt(28)
    heading6_style.font.color.rgb = RGBColor(0, 0, 80)

    # Title_Heading2 style
    heading7_style = doc.styles.add_style('Title_Heading2', 1)
    heading7_style.font.name = 'Century Gothic'
    heading7_style.font.size = Pt(18)
    heading7_style.font.color.rgb = RGBColor(0, 0, 80)

    # Normal style (used for paragraphs and notes)
    normal_style = doc.styles['Normal']
    normal_style.font.name = 'Arial'
    normal_style.font.size = Pt(10)

    # Title_normal style
    title_style = doc.styles.add_style('Title_normal', 1)
    title_style.font.name = 'Arial'
    title_style.font.size = Pt(8)

def format_gb(mb_value):
    """Format MB value to GB, using whole numbers when possible."""
    gb_value = mb_value / 1024
    return f"{int(gb_value)} GB" if gb_value.is_integer() else f"{gb_value:.1f} GB"

def parse_version(version_str, param_name=None, release_year=None):
    """Parse and format version strings for Java and Oracle Client."""
    version_str_str = str(version_str)

    if not version_str_str.isdigit():
        return version_str_str  # Return raw if it's not a numeric version

    # Oracle Client Version Logic
    if param_name == "Oracle Client Version":
        oracle_map = {
            "11": "11G",
            "12": "12C",
            "18": "18C",
            "19": "19C"
        }
        return oracle_map.get(version_str_str[:2], version_str_str)

    # Java Version Logic
    elif param_name == "Java Version":
        try:
            # Example: "180252", "11023", "19090"
            val = int(version_str_str)
            prefix = version_str_str[:2]

            # For legacy Java versions (1.8, 1.9)
            if release_year and release_year <= 2018:
                if prefix == "18":
                    sub_version = version_str_str[2:].lstrip("0") or "0"
                    return f"1.8.0.{sub_version}"
                elif prefix == "19":
                    sub_version = version_str_str[2:].lstrip("0") or "0"
                    return f"1.9.0.{sub_version}"

            # For Java 10+ (post-2018)
            major = int(prefix)
            sub_version = version_str_str[2:].lstrip("0") or "0"
            return f"{major}.0.{sub_version}"

        except (IndexError, ValueError) as e:
            logging.warning(f"Failed to parse Java version '{version_str_str}' for {param_name}: {e}")
            return version_str_str

    # Fallback handling for other parameters
    return version_str_str

def add_table(doc, headers, rows):
    """Add a styled table with padded cells, colored header, and alternating row colors."""

    table = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    table.style = "Table Grid"

    # Increase space inside cells by setting cell margins (padding)
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._element.get_or_add_tcPr()
            # Remove existing cell margins if present (optional)
            cellMar = tcPr.find(qn('w:tcMar'))
            if cellMar is not None:
                tcPr.remove(cellMar)
            cellMar = OxmlElement('w:tcMar')
            # Set 0.15 inch margins (~3.8mm) all around
            for margin in ['top', 'start', 'bottom', 'end']:
                node = OxmlElement(f'w:{margin}')
                node.set(qn('w:w'), '240')  # 240 twips = 0.15 inch
                node.set(qn('w:type'), 'dxa')
                cellMar.append(node)
            tcPr.append(cellMar)

    # Header row formatting: dark blue background + white font
    hdr_cells = table.rows[0].cells
    dark_blue = "003366"  # dark blue
    for i, header in enumerate(headers):
        hdr_cells[i].text = header
        para = hdr_cells[i].paragraphs[0]
        run = para.runs[0] if para.runs else para.add_run()
        run.font.bold = True
        run.font.name = 'Arial'
        run.font.size = Pt(10)
        run.font.color.rgb = RGBColor(255, 255, 255)  # White font

        # Apply dark blue background shading
        tcPr = hdr_cells[i]._element.get_or_add_tcPr()
        shading_elm = OxmlElement('w:shd')
        shading_elm.set(qn('w:val'), 'clear')
        shading_elm.set(qn('w:color'), 'auto')
        shading_elm.set(qn('w:fill'), dark_blue)
        tcPr.append(shading_elm)

    # Data rows with alternating grey backgrounds
    grey1 = "D9D9D9"  # light grey
    grey2 = "F2F2F2"  # lighter grey

    for row_idx, row_data in enumerate(rows, 1):
        row_cells = table.rows[row_idx].cells
        bg_color = grey1 if row_idx % 2 == 1 else grey2

        for col_idx, cell_data in enumerate(row_data):
            cell = row_cells[col_idx]
            cell.text = str(cell_data)

            para = cell.paragraphs[0]
            run = para.runs[0] if para.runs else para.add_run()
            run.font.name = 'Arial'
            run.font.size = Pt(10)
            run.font.color.rgb = RGBColor(0, 0, 0)  # black font

            # Apply alternating background color
            tcPr = cell._element.get_or_add_tcPr()

            # Remove previous shading if any
            existing_shd = tcPr.find(qn('w:shd'))
            if existing_shd is not None:
                tcPr.remove(existing_shd)

            shading_elm = OxmlElement('w:shd')
            shading_elm.set(qn('w:val'), 'clear')
            shading_elm.set(qn('w:color'), 'auto')
            shading_elm.set(qn('w:fill'), bg_color)
            tcPr.append(shading_elm)

    return table

def add_double_line_border(paragraph):
    """Add a double-line bottom border to a paragraph."""
    pPr = paragraph._element.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'double')
    bottom.set(qn('w:sz'), '4')
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), 'auto')
    pBdr.append(bottom)
    pPr.append(pBdr)

def format_note_section(paragraph):
    """Apply formatting to note paragraphs: borders above/below and light green background."""
    if not paragraph or not paragraph.text.strip():
        return

    pPr = paragraph._element.get_or_add_pPr()

    # Remove existing borders if any to avoid duplicates (optional)
    existing_bdr = pPr.find(qn('w:pBdr'))
    if existing_bdr is not None:
        pPr.remove(existing_bdr)

    pBdr = OxmlElement('w:pBdr')

    # Top border
    top = OxmlElement('w:top')
    top.set(qn('w:val'), 'single')
    top.set(qn('w:sz'), '4')  # 0.5 pt
    top.set(qn('w:space'), '1')
    #top.set(qn('w:color'), '90EE90')  # light green border color
    pBdr.append(top)

    # Bottom border
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '4')  # 0.5 pt
    bottom.set(qn('w:space'), '1')
    #bottom.set(qn('w:color'), '90EE90')
    pBdr.append(bottom)

    pPr.append(pBdr)

    # Remove existing shading if any (optional)
    existing_shd = pPr.find(qn('w:shd'))
    if existing_shd is not None:
        pPr.remove(existing_shd)

    # Add light green background shading
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:val'), 'clear')
    shading_elm.set(qn('w:color'), 'auto')
    shading_elm.set(qn('w:fill'), '90EE90')  # light green
    pPr.append(shading_elm)

def set_update_fields_on_open(doc):
    """Set the document to update fields automatically when opened."""
    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    element = OxmlElement("w:settings")
    update_fields = OxmlElement('w:updateFields')
    update_fields.set(qn('w:val'), 'true')
    element.append(update_fields)
    doc.settings.element.append(element)

def manually_populate_toc(doc):
    """Add a Table of Contents that requires manual update via 'Update Field'."""
    heading = doc.add_heading("Table of Contents", level=1)
    heading.style = "Heading 1"
    heading.runs[0].font.color.rgb = RGBColor(0, 0, 80)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_double_line_border(heading)

    #doc.add_paragraph("Right-click below and select 'Update Field' to populate or refresh the Table of Contents.")
    doc.add_paragraph()

    paragraph = doc.add_paragraph()
    run = paragraph.add_run()
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'begin')
    run._r.append(fldChar)

    run = paragraph.add_run()
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-2" \\h \\z \\u'
    run._r.append(instrText)

    run = paragraph.add_run()
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'separate')
    run._r.append(fldChar)

    run = paragraph.add_run()
    run.text = "Table of Contents will populate here"

    run = paragraph.add_run()
    fldChar = OxmlElement('w:fldChar')
    fldChar.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar)

def parse_node_file(filepath):
    """Parse a node file into summary and grouped parameters, aligning with parse_text_file."""
    group_data = []
    current_group = {}
    summary_data = {}
    try:
        with open(filepath, 'r', encoding='utf-8') as f:
            lines = f.readlines()
    except Exception as e:
        logging.error(f"Failed to read {filepath}: {e}")
        return {"summary": {}, "groups": []}

    in_summary = False
    i = 0
    while i < len(lines):
        line = lines[i].strip()
        i += 1
        if not line or line.startswith('#'):
            continue
        if "--- OS_SUMMERY" in line:
            in_summary = True
            continue
        if in_summary:
            if line.startswith('---'):
                continue
        if in_summary:
            if '=' in line:
                try:
                    key, val = [part.strip() for part in line.split('=', 1)]
                    val = val.strip("'").strip('"')
                    if key and val:
                        summary_data[key] = val
                    else:
                        logging.warning(f"Skipping malformed summary line in {filepath}: {line}")
                except ValueError:
                    logging.warning(f"Invalid summary line format in {filepath}: {line}")
            else:
                logging.warning(f"Unexpected summary line format in {filepath}: {line}")
        else:
            if line.startswith("group_name:"):
                if current_group:
                    group_data.append(current_group)
                try:
                    current_group = {'group_name': line.split(":", 1)[1].strip().strip('"'), 'params': []}
                except IndexError:
                    logging.warning(f"Invalid group_name line in {filepath}: {line}")
                    current_group = {'group_name': 'Unknown', 'params': []}
            elif line.startswith("parameter_name:"):
                try:
                    param_name = line.split(":", 1)[1].strip().strip('"')
                except IndexError:
                    logging.warning(f"Invalid parameter_name line in {filepath}: {line}")
                    param_name = "Unknown"
                detected = ""
                expected = ""
                if i < len(lines) and lines[i].startswith("param_value_detected:"):
                    detected = lines[i].split(":", 1)[1].strip().strip('"')
                    i += 1
                if i < len(lines) and lines[i].startswith("param_value_expected:"):
                    expected = lines[i].split(":", 1)[1].strip().strip('"')
                    i += 1
                try:
                    detected = int(detected) if detected and detected.isdigit() else detected
                    expected = int(expected) if expected and expected.isdigit() else expected
                except ValueError:
                    pass
                current_group['params'].append({"parameter_name": param_name, "detected": detected, "expected": expected})
    if current_group:
        group_data.append(current_group)
    if not summary_data:
        logging.warning(f"No summary data parsed from {filepath}")
    return {"summary": summary_data, "groups": group_data}

def group_nodes_by_tier(nodes):
    """Group nodes by APP_TYPE and SP_NAME for tier-based summarization."""
    grouped = {}
    for host, data in nodes.items():
        summary = data["summary"]
        app_type = summary.get("APP_TYPE", "UNKNOWN").upper()
        sp_name = summary.get("SP_NAME", "UNKNOWN").upper()
        tier_key = f"{app_type}_{sp_name}"
        if tier_key not in grouped:
            grouped[tier_key] = []
        grouped[tier_key].append({"host": host, **summary, "groups": data["groups"]})
    return grouped

def format_hardware_current_size(servers):
    """Format current hardware size, handling heterogeneous configurations."""
    cores = set()
    ram = set()
    for s in servers:
        try:
            cores.add(int(s.get("PHYSICAL_PROC", 0)))
            ram.add(float(s.get("PHYSICAL_MEMORY", 0)))
        except (ValueError, TypeError):
            logging.warning(f"Invalid hardware data for {s.get('FULL_HOST_NAME', 'unknown')}: PHYSICAL_PROC={s.get('PHYSICAL_PROC', 'missing')}, PHYSICAL_MEMORY={s.get('PHYSICAL_MEMORY', 'missing')}")
            continue
    if not cores or not ram:
        return f"{len(servers)} Servers with unknown hardware"
    if len(cores) > 1 or len(ram) > 1:
        return f"{len(servers)} Servers with varying cores ({min(cores)}-{max(cores)}) and RAM ({min(ram)}-{max(ram)} GB)"
    return f"{len(servers)} Servers with {servers[0].get('PHYSICAL_PROC', 0)} cores and {servers[0].get('PHYSICAL_MEMORY', 0)} GB RAM in each"

def get_recommended_hardware_size(sp_name, group_data):
    """Derive recommended hardware size from group data or use defaults."""
    sp_name = sp_name.upper()
    for group in group_data.get("groups", []):
        if group["group_name"] == "Hardware Sizing":
            for param in group["params"]:
                if param["parameter_name"] == "Hardware Sizing":
                    return param["expected"] or "N/A"
    if sp_name in ("WM","WMWEB"):
        return "2 Servers with 4 cores and 32 GB RAM in each"
    elif sp_name in ("WMLM", "WMWAVE"):
        return "2 Servers with 2 cores and 32 GB RAM in each"
    elif sp_name in ("WMRF", "WMMHE"):
        return "2 Servers with 8 cores and 64 GB RAM in each"
    return "N/A"

def add_header_footer(section, idx):
    """Add header and footer with explicit XML settings."""
    header = section.header
    header_paragraph = header.paragraphs[0] if header.paragraphs else header.add_paragraph()
    header_paragraph.text = "TECHNICAL AUDIT RECOMMENDATIONS"
    header_paragraph.style = 'Normal'
    header_paragraph.runs[0].font.name = 'Arial'
    header_paragraph.runs[0].font.size = Pt(12)
    header_paragraph.runs[0].font.bold = True
    header_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT

    footer = section.footer
    footer_paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    footer_paragraph.text = "Copyright © 2025 Manhattan Associates, Inc. All rights reserved"
    footer_paragraph.style = 'Normal'
    footer_paragraph.runs[0].font.name = 'Arial'
    footer_paragraph.runs[0].font.size = Pt(10)
    footer_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER

    if idx > 0:
        section.header.is_linked_to_previous = True
        section.footer.is_linked_to_previous = True

def add_follow_up_sections(doc, app_type, client_name):
    """Add follow-up sections for a specific APP_TYPE."""
    doc.add_page_break()
    heading = doc.add_heading(f"Follow-up items for MA Services team ({app_type})", level=1)
    heading.style = "Heading 1"
    p = doc.add_paragraph("This section to be filled by MA Services Team")
    p.style = 'Normal'
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:val'), 'clear')
    shading_elm.set(qn('w:color'), 'auto')
    shading_elm.set(qn('w:fill'), 'FFFF00')
    p._element.get_or_add_pPr().append(shading_elm)
    doc.add_paragraph()

    heading = doc.add_heading("Archiving/Purging", level=2)
    heading.style = "Heading 2"
    p = doc.add_paragraph("As per hardware sizing, DB is sized for XX days. Purges need to be scheduled to run every 7 days to archive or purge data beyond the above-mentioned time period.")
    p.style = 'Normal'
    bullet_points = [
        "Purge scripts setup in production [Yes/No] :",
        "Purge scripts tested successfully [Yes/No] :",
        "Purge scripts scheduled to run every 7 days during non-peak operational hours [Yes/No] :"
    ]
    for item in bullet_points:
        p = doc.add_paragraph(item, style='List Bullet')
        p.runs[0].font.name = 'Arial'
        p.runs[0].font.size = Pt(10)
        p.runs[0].font.bold = True
    doc.add_paragraph()

    heading = doc.add_heading("General Section", level=2)
    heading.style = "Heading 2"
    p = doc.add_paragraph("It may be necessary to enable an appropriate telnet service on the Application Server or increase telnet Server limits to allow for greater than forty concurrent telnet logins. Create a telnet service by creating a file /etc/xinetd.d/telnet or increasing or adding per_source, instances, and cps parameters for the existing telnet service.")
    p.style = "Normal"
    p = doc.add_paragraph("We don't recommend soft link creation for our product installation and software installation.")
    p.style = 'Normal'
    doc.add_paragraph()

    heading = doc.add_heading("Time Sync between App and DB Servers", level=2)
    heading.style = "Heading 2"
    p = doc.add_paragraph("We would not be able to validate the time sync between app and database servers due to non available direct access.")
    p.style = 'Normal'
    p = doc.add_paragraph("As part of the production best practices, it's always recommended to have the time clock in-sync with all the servers.")
    p.style = 'Normal'
    doc.add_paragraph()

    heading = doc.add_heading("Network Subnet configuration", level=2)
    heading.style = "Heading 2"
    p = doc.add_paragraph("We would not be able to validate the network configuration of app and database servers due to non available direct access.")
    p.style = 'Normal'
    p = doc.add_paragraph("As part of the production best practices, it's always recommended to keep all the application server and DB server in same network to avoid latency.")
    p.style = 'Normal'
    doc.add_paragraph()
    #doc.add_page_break()

    heading = doc.add_heading(f"Follow-up items for {client_name} IT team ({app_type})", level=1)
    heading.style = 'Heading 1'
    p = doc.add_paragraph(f"This section to be filled by {client_name} IT Team")
    p.style = 'Normal'
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:val'), 'clear')
    shading_elm.set(qn('w:color'), 'auto')
    shading_elm.set(qn('w:fill'), 'FFFF00')
    p._element.get_or_add_pPr().append(shading_elm)
    doc.add_paragraph()

    heading = doc.add_heading("Network - Quality of Service", level=2)
    heading.style = 'Heading 2'
    p = doc.add_paragraph("If warehouse users are going to access the servers over a WAN, then the network traffic for MA product should be set with highest priority over other general traffic. Ensure network Quality of Service (QoS) is setup for the same.")
    p.style = 'Normal'
    p = doc.add_paragraph("Completed (Yes / No):")
    p.style = 'Normal'
    p.runs[0].font.bold = True
    doc.add_paragraph()

    heading = doc.add_heading("NMON tool", level=2)
    heading.style = 'Heading 2'
    p = doc.add_paragraph("NMON tool is a free open source tool created by IBM developer, which can be used to monitor CPU, Memory, Network and Disk utilization on daily basis to identify any resource bottleneck at the system level. MA recommends running this tool on all application and database servers for monitoring and troubleshooting purposes.")
    p.style = 'Normal'
    p = doc.add_paragraph("Latest version of the tool can be obtained from the following link.")
    p.style = 'Normal'
    p = doc.add_paragraph("http://nmon.sourceforge.net/pmwiki.php")
    p.style = 'Normal'
    p.runs[0].underline = True
    p = doc.add_paragraph("Setup instruction:")
    p.style = 'Normal'
    p.runs[0].font.bold = True
    p = doc.add_paragraph("Syntax: nmon -s <Sampling interval> -c <Sample count> -f -t -m <destination directory>")
    p.style = 'Normal'
    p = doc.add_paragraph("Example: nmon -s 300 -c 288 -f -t -m /apps/scope/perf_monitor/nmon")
    p.style = 'Normal'
    p = doc.add_paragraph("The above instruction can be executed using a shell script and scheduled to run every day using a cron job. The example provided will capture nmon data for 24 hours collecting a snapshot every 5 minutes and the data is stored in output files (<hostname>_<timestamp>.nmon) in the '/apps/scope/perf_monitor/nmon' directory.")
    p.style = 'Normal'
    p = doc.add_paragraph("Completed (Yes / No):")
    p.style = 'Normal'
    p.runs[0].font.bold = True
    doc.add_paragraph()

    heading = doc.add_heading("SAN setup", level=2)
    heading.style = 'Heading 2'
    p = doc.add_paragraph("This audit does not cover SAN setup. Please ensure that the SAN setup is done for DB and is configured to deliver the XXX_Client_IOPS IOPS recommended in MA sizing document.")
    p.style = 'Normal'
    p = doc.add_paragraph("Completed (Yes/No):")
    p.style = 'Normal'
    p.runs[0].font.bold = True
    #doc.add_paragraph()

def generate_summary(node_files, output_path, client_name, product_version):
    """Generate a multi-node audit summary document."""
    doc = Document()
    set_document_styles(doc)
    all_data = {}
    
    for idx, f in enumerate(node_files):
        parsed = parse_node_file(f)
        host = parsed["summary"].get("FULL_HOST_NAME", os.path.basename(f))
        key = f"{host}_{idx}_{os.path.basename(f)}"  # Unique key
        all_data[key] = parsed
        logging.debug(
            f"Parsed node file {f}: SP_NAME={parsed['summary'].get('SP_NAME', '')}, FULL_HOST_NAME={host}"
        )
    
    if not all_data:
        logging.error("No valid node data found")
        p = doc.add_paragraph("No valid node data available for audit summary.")
        p.style = 'Normal'
        doc.save(output_path)
        print(f"Audit summary saved to: {output_path}")
        return

    # Group nodes by tier after all_data is populated
    grouped_nodes = group_nodes_by_tier(all_data)

    sample = next(iter(all_data.values()))
    client_name = sample["summary"].get("CLIENT_NAME", client_name or "Unknown")
    product_name = sample["summary"].get("SP_NAME", "Unknown")
    product_version = sample["summary"].get("SP_VERSION", product_version or "Unknown")

    # ------------------ OS SECTION ------------------
    first_host = next(iter(all_data.keys()))
    first_data = all_data[first_host]

    os_detected = first_data["summary"].get("OS_VERSION", "-")
    product_version_for_os = first_data["summary"].get("SP_VERSION", "-")
    os_expected = first_data["summary"].get(
        "os_version_expected",
        get_software_requirements(product_version_for_os)["RHEL"]["Certified Version"],
    )

    if os_detected != os_expected:
        doc.add_heading("OS Technology Level and Service Pack", level=3).style = "Heading 3"
        doc.add_paragraph()
        p = doc.add_paragraph()
        p.style = 'Normal'
        p.add_run(
            f"The certified OS (RHEL) version for {product_name} is {os_expected}. "
            f"Please provide OS details to verify compatibility. MA recommends maintaining "
            f"the same certified levels in production. Refer AIM documentation for further details."
        )
        doc.add_paragraph()
        os_rows = []
        platform_name = first_data["summary"].get("PLATFORM_NAME", "")
        os_name = "RHEL" if "linux" in platform_name.lower() else (
            " ".join(os_detected.split()[:-1]) if os_detected else "Unknown OS"
        )
        if os_detected != "-":
            os_version_detected = os_detected.split()[-1] if os_detected else "-"
            os_version_expected = os_expected.split()[-1] if os_expected else "-"
            os_rows.append([platform_name, os_version_detected, os_version_expected])
        if os_rows:
            add_table(doc, ["OS Name", "Current Version", "Recommended Version"], os_rows)
            doc.add_paragraph()
            note = doc.add_paragraph(
                "Note: Any change in tech stack requires product management approval. "
                "If SCR is already approved, please ignore the recommendation"
            )
            note.style = 'Normal'
            note.runs[0].font.bold = True
            format_note_section(note)
        doc.add_paragraph()

    # ------------------ THIRD PARTY SECTION ------------------
    third_party_rows = []
    for group in first_data["groups"]:
        if group["group_name"] == "Tech Stack":
            for param in group["params"]:
                param_name = param["parameter_name"]
                if param_name in ["Java Version", "Ant Version", "Oracle Client Version"]:
                    detected = (
                        parse_version(param["detected"], param_name)
                        if param["detected"] else param["detected"] or "-"
                    )
                    expected = (
                        parse_version(param["expected"], param_name)
                        if param["expected"] else param["expected"] or "-"
                    )
                    if detected != expected:
                        third_party_rows.append([param_name, detected, expected])

    if third_party_rows:
        doc.add_heading("Third Party Software", level=3).style = "Heading 3"
        doc.add_paragraph()
        p = doc.add_paragraph("The following third-party software versions need adjustment.")
        p.style = 'Normal'

        add_table(doc, ["Software", "Detected Version", "Expected Version"], third_party_rows)
        doc.add_paragraph()
        note = doc.add_paragraph(
            "Note: A higher version of third-party software than the certified one requires extensive testing "
            "as they are not tested by MA. If SCR is already approved, please ignore the recommendation"
        )
        note.style = 'Normal'
        note.runs[0].font.bold = True
        format_note_section(note)
        doc.add_paragraph()

    release_version = sample.get("summary", {}).get("SP_VERSION", "Unknown")
    logo_path = os.path.join(os.getcwd(), 'Manh_Logo.png')
    
    # Title content
    section = doc.sections[-1]
    section.start_type = WD_SECTION_START.NEW_PAGE
    section.different_first_page_header_footer = True
    heading = doc.add_heading("PUSH POSSIBLE™", level=2)
    heading.style = "Title_Heading2"
    heading.runs[0].font.bold = True
    heading.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph()
    heading = doc.add_heading("SURECHECK PRE-GO-LIVE AUDIT", level=1)
    heading.style = "Title_Heading1"
    heading.runs[0].font.bold = True
    heading = doc.add_heading("TECHNICAL AUDIT RECOMMENDATION", level=2)
    heading.style = "Title_Heading2"
    heading.runs[0].font.bold = True
    heading = doc.add_heading(f"{release_version}", level=2)
    heading.style = "Title_Heading2"
    heading.runs[0].font.bold = True
    heading.alignment = WD_ALIGN_PARAGRAPH.LEFT

    #For displaying logo at the right bottom
    for _ in range(17):
        doc.add_paragraph()
    logo_paragraph = doc.add_paragraph()
    logo_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run_logo = logo_paragraph.add_run()
    run_logo.add_picture(logo_path, width=Inches(2.0))
    doc.add_page_break()

    # Copyright and Disclaimer content
    heading = doc.add_heading("Copyright and Disclaimer", level=2)
    heading.style = "Title_Heading2"
    heading.runs[0].font.bold = True
    p = doc.add_paragraph("Copyright © 2025 Manhattan Associates, Inc. All rights reserved.")
    p.style = 'Title_normal'
    p = doc.add_paragraph(
        "This documentation, as well as the software described in it, is furnished under license and may be used or copied only in accordance with the terms of such license. The information in this documentation is furnished for informational use only, is subject to change without notice, and should not be construed as a commitment by Manhattan Associates, Inc. (“Manhattan”). No third-party patent liability is assumed with respect to the use of the information contained herein. While every precaution has been taken in the preparation of this documentation, Manhattan assumes no responsibility for errors or omissions."
    )
    p.style = 'Title_normal'
    p = doc.add_paragraph(
        "EXCEPT WHERE EXPRESSLY PROVIDED OTHERWISE, ALL CONTENT, MATERIALS AND INFORMATION, ARE PROVIDED ON AN \"AS IS\" AND \"AS AVAILABLE\" BASIS. Manhattan EXPRESSLY DISCLAIMS ALL WARRANTIES OF ANY KIND, WHETHER EXPRESS OR IMPLIED, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED WARRANTIES OF MERCHANTABILITY, FITNESS FOR A PARTICULAR PURPOSE AND NON-INFRINGEMENT."
    )
    p.style = 'Title_normal'
    p = doc.add_paragraph(
        "Except as permitted by license, no part of this documentation may be reproduced, stored in a retrieval system, or transmitted, in any form by any means, electronic, mechanical, recording, or otherwise, without the prior written permission of Manhattan Associates."
    )
    p.style = 'Title_normal'
    p = doc.add_paragraph(
        "Manhattan Associates is a registered trademark of Manhattan Associates, Inc.\n"
        "All other brands, products, or services are trademarks, registered trademarks, or service marks of their respective companies or organizations."
    )
    p.style = 'Title_normal'

    # Contact Address
    p = doc.add_paragraph("Contact Address:")
    p.style = 'Title_normal'
    p.runs[0].font.bold = True
    p = doc.add_paragraph(
        "Manhattan Associates, Inc.\n"
        "2300 Windy Ridge Parkway,\n"
        "Atlanta, Georgia 30339"
    )
    p.style = 'Title_normal'
    p = doc.add_paragraph("http://www.manh.com/")
    p.style = 'Title_normal'
    p.runs[0].underline = True

    # Contact Table
    table_data = [
        ["Americas", "+1 877.756.7435 (U.S. and Canada only)\n+1 404.965.4025", "callcenter@manh.com"],
        ["Asia", "(00) 800.988.0885 (China only)\n+86 21 3311 3499", "asiacustomersupport@manh.com"],
        ["Europe, Middle East, and Africa","+44 (0) 1344 318400 (UK)\n+31 (0)30 214 3400 (NL)","emeacustomersupport@manh.com"],
        ["Australia","+61 1300787050","aucustomersupport2@manh.com"]
    ]
    add_table(doc, ["Region", "Telephone", "Email"], table_data)
    doc.add_paragraph()

    p = doc.add_paragraph("Unsure whom to contact? Call +1 404.965.4025 and you will be routed to the appropriate support group.")
    p.style = 'Title_normal'

    manually_populate_toc(doc)

    #Revision History (new page)
    doc.add_page_break()
    heading = doc.add_heading("Revision History", level=1)
    heading.style = "Heading 1"
    doc.add_paragraph()  # New line space
    add_table(doc, ["Version", "Date", "By", "Comments"],
              [["1.0", date.today().strftime("%m/%d/%Y"), "System", "Application Audit Report"]])
    doc.add_page_break()

    # Section 2: Introduction
    full_product_name = get_full_product_name(product_name)
    short_product_name = f"{product_name} {product_version}"

    section_2_title = f"{full_product_name} {product_version} Technical Audit Recommendations"
    heading = doc.add_heading(section_2_title, level=1)
    heading.style = "Heading 1"
    doc.add_paragraph()

    # First paragraph: Bold only full_product_name, product_name, and short_product_name
    p = doc.add_paragraph()
    p.style = 'Normal'
    parts = [
        (f"{full_product_name} product utilizes third party software such as RHEL, Tomcat, Java, and Oracle. ", False),
        (f"These components need to be configured to make sure {short_product_name}", True),
        (" can execute in its most optimum manner. ", False),
        ("These recommendations are derived after various benchmark efforts by our Technology Solutions Group (TSG) and we believe these are the best configurations required to run our system.", False)
    ]
    for text, bold in parts:
        run = p.add_run(text)
        run.bold = bold

    # Second paragraph: Bold only client_name
    p = doc.add_paragraph()
    p.style = 'Normal'
    parts = [
        ("We strongly suggest ", False),
        (client_name, True),
        (f" to follow these recommendations as early as possible. These recommendations are very specific to the third-party software version that {client_name} is using and if these versions change in the future then we recommend another system audit.", False)
    ]
    for text, bold in parts:
        run = p.add_run(text)
        run.bold = bold
    doc.add_page_break()

    doc.add_heading("Hardware Sizing Validation", level=1).style = "Heading 1"
    doc.add_paragraph()
    p = doc.add_paragraph("The primary hardware resources like CPU and memory are checked for app and database nodes against the Manhattan proposed sizing recommendation")
    p.style = 'Normal'
    hardware_rows = []
    for file in node_files:
        data = parse_node_file(file)
        summary = data.get("summary", {})
        sp_name = summary.get("SP_NAME", "").strip().upper()
        if not sp_name:
            continue
        # Map SP_NAME to Tier / Product Name
        tier_name = f"App Server ({sp_name})".replace("JBOSS", "App Server").replace("TOMCAT", "App Server")
        if sp_name == "WMWEB":
            tier_name = "App Server (WEB)"
        elif sp_name in ("WMLM", "WMWAVE"):
            tier_name = "App Server (WAVE-LM)"
        elif sp_name in ("WMRF", "WMMHE"):
            tier_name = "App Server (RF-MHE)"

        # Use single FULL_HOST_NAME for Server Name or IP
        server_name = summary.get("FULL_HOST_NAME", "Unknown")

        # Compute Current Size for this server
        current_size = format_hardware_current_size([summary])

        # Get Recommended Size based on SP_NAME
        recommended_size = get_recommended_hardware_size(sp_name, data)

        # Add row for this server
        hardware_rows.append([tier_name, server_name, recommended_size, current_size])

    if hardware_rows:
        add_table(doc, ["Tier / Product Name", "Server Name or IP", "Recommended Size", "Current Size"], hardware_rows)
    else:
        p = doc.add_paragraph("No hardware sizing data available.")
        p.style = 'Normal'
    doc.add_paragraph()
    note = doc.add_paragraph("Note: ")
    note.style = 'Normal'
    note.runs[0].font.bold = True
    format_note_section(note)
    doc.add_page_break()

    # Section 4: Application Audit (starts on a new page)
    heading = doc.add_heading("Application Audit", level=1)
    heading.style = "Heading 1"
    doc.add_paragraph()

    # Subsection 4.1: Application Audit Recommendations
    heading = doc.add_heading("Application Audit Recommendations", level=2)
    heading.style = "Heading 2"
    doc.add_paragraph()  # New line space
    p = doc.add_paragraph()
    p.style = 'Normal'
    p.add_run(f'A detailed audit of the Linux servers was performed to check whether all the configurations were optimal for {short_product_name} and found the following configuration was not set to recommended values. ')
    run = p.add_run("Please correct them as early as possible.")
    run.bold = True
    doc.add_paragraph()

    requirements = get_software_requirements(product_version)
    certified_os = requirements["RHEL"]["Certified Version"]

    # Section: JVM Tuning
    doc.add_heading("JVM Tuning", level=1).style = "Heading 1"
    doc.add_paragraph()
    p = doc.add_paragraph("The following JVM settings need adjustment to optimize performance.")
    p.style = 'Normal'
    p = doc.add_paragraph("Recommended JVM Parameter for Optimal Performance")
    p.style = 'Normal'
    p.runs[0].underline = True
    p.runs[0].font.bold = True
    p = doc.add_paragraph("Since JVM parameter violations were detected, apply the following recommendations to all the nodes:")
    p.style = 'Normal'
    p = doc.add_paragraph("Download and transfer attached init_sh.zip to below paths for all nodes:")
    p.style = 'Normal'

    has_parameters = False

    for file in node_files:
        data = parse_node_file(file)
        product_home = data["summary"].get('PRODUCT_HOME', '')

        has_parameters = True
        templates_path = f"{product_home}/distribution/DeploymentDirector/installer/templates"
        doc.add_paragraph(templates_path).style = 'Normal'

    p = doc.add_paragraph("and perform the following:")
    p.style = 'Normal'
    p = doc.add_paragraph("Stop the instance", style='List Bullet')
    p = doc.add_paragraph("Backup existing init.sh file from above location.", style='List Bullet')
    p = doc.add_paragraph("Extract zip on the above location using unzip -aa init_sh.zip", style='List Bullet')
    p = doc.add_paragraph("Then go to the path:", style='List Bullet')

    has_parameters = False
    for file in node_files:
        data = parse_node_file(file)
        product_home = data["summary"].get('PRODUCT_HOME', '')
        has_parameters = True
        installer_path = f"{product_home}/distribution/DeploymentDirector/installer"
        doc.add_paragraph(installer_path).style = 'Normal'

    p = doc.add_paragraph("Run the following ant targets:", style='List Bullet')
    p = doc.add_paragraph("“ant remove-all” & “ant install”", style='List Bullet')
    p.style = 'Normal'
    doc.add_paragraph()
    
    # Subsection: Swap Size Optimization
    swap_rows = []
    for tier_key, servers in grouped_nodes.items():
        tier_name = f"App Server ({servers[0].get('SP_NAME', '').upper()})"
        swap_sizes = []
        for server in servers:
            detected = server.get("swap_memory_detected")
            expected = server.get("swap_memory_expected")
            try:
                detected = int(detected) if detected else 0
                expected = int(expected) if expected else 0
                if detected <= expected and str(detected) != str(expected):
                    swap_sizes.append({"detected": format_gb(detected), "expected": format_gb(expected)})
            except (ValueError, TypeError):
                if str(detected) != str(expected):
                    swap_sizes.append({"detected": str(detected or "-"), "expected": str(expected or "-")})
        if swap_sizes:
            detected_vals = ", ".join(s["detected"] for s in swap_sizes)
            expected_vals = ", ".join(s["expected"] for s in swap_sizes)
            swap_rows.append([tier_name, detected_vals, expected_vals])
    
    if swap_rows:
        doc.add_heading("Swap Size Optimization", level=3).style = "Heading 3"
        doc.add_paragraph()
        p = doc.add_paragraph("The APP servers are configured to have the following swap space. It is recommended to have the swap space equal to the RAM or at least 10GB.")
        p.style = 'Normal'
        add_table(doc, ["Tier / Product Name", "Current Value", "Recommended Value"], swap_rows)
        note = doc.add_paragraph("Note: At least 10GB or equal to the RAM size.")
        note.style = 'Normal'
        note.runs[0].font.bold = True
        format_note_section(note)
    doc.add_paragraph()

    # Subsection: User Resource Limits
    ulimit_rows = []
    group_mappings = {
        "Shell limits nofile": "nofile",
        "Shell limits nproc": "nproc",
        "Shell limits Core File Size (blocks)": "Core File Size (blocks)",
        "Shell limits resident set size (kbytes)": "resident set size (kbytes)",
        "Shell limits stack size": "stack size"
    }

    for tier_key, servers in grouped_nodes.items():
        tier_name = f"App Server ({servers[0].get('SP_NAME', '').upper()})"
        app_user = servers[0].get("APP_USER", "unknown")

        for server in servers:
            for group in server["groups"]:
                if group["group_name"] in group_mappings:
                    short_name = group_mappings[group["group_name"]]
                    for param in group["params"]:
                        detected = param["detected"]
                        expected = param["expected"]
                        try:
                            detected_num = int(detected)
                            expected_num = int(expected)
                            if detected_num <= expected_num and str(detected) != str(expected):
                                ulimit_rows.append([
                                    tier_name,
                                    f"{app_user} {short_name}",
                                    str(detected),
                                    str(expected)
                                ])
                        except (ValueError, TypeError):
                            if str(detected) != str(expected):
                                ulimit_rows.append([
                                    tier_name,
                                    f"{app_user} {short_name}",
                                    str(detected),
                                    str(expected)
                                ])

    if ulimit_rows:
        doc.add_heading("User Resource Limits", level=3).style = "Heading 3"
        doc.add_paragraph()
        p = doc.add_paragraph("The following user resource limits need adjustment to meet recommended settings.")
        p.style = 'Normal'

        add_table(doc, ["Tier / Product Name", "Parameter", "Current Value", "Recommended Value"], ulimit_rows)

        p = doc.add_paragraph("Edit /etc/security/limits.conf to adjust these settings.")
        p.style = 'Normal'
        doc.add_paragraph()

    # Subsection: Memory Optimization
    swappiness_rows = []
    for tier_key, servers in grouped_nodes.items():
        tier_name = f"App Server ({servers[0].get('SP_NAME', '').upper()})"
        swappiness_vals = []
        for server in servers:
            detected = server.get("swappiness_detected")
            expected = server.get("swappiness_expected")
            try:
                detected_num = int(detected)
                expected_num = int(expected)
                if detected_num <= expected_num and str(detected) != str(expected):
                    swappiness_vals.append(f"vm.swappiness={detected} (expected: {expected})")
            except (ValueError, TypeError):
                if str(detected) != str(expected):
                    swappiness_vals.append(f"vm.swappiness={detected or '-'} (expected: {expected or '-'})")
        if swappiness_vals:
            swappiness_rows.append([tier_name, "; ".join(swappiness_vals)])
    
    if swappiness_rows:
        doc.add_heading("Memory Optimization", level=3).style = "Heading 3"
        doc.add_paragraph()
        p = doc.add_paragraph("The following memory optimization settings need adjustment.")
        p.style = 'Normal'
        add_table(doc, ["Tier / Product Name", "Swappiness Settings"], swappiness_rows)
        p = doc.add_paragraph("Add 'vm.swappiness=1' to /etc/sysctl.conf and reboot the server.")
        p.style = 'Normal'
        note = doc.add_paragraph("Note: This change requires server reboot.")
        note.style = 'Normal'
        note.runs[0].font.bold = True
        format_note_section(note)
        doc.add_paragraph()

    # Subsection: TAO Tuning
    doc.add_heading("TAO Tuning", level=1).style = "Heading 1"
    doc.add_paragraph()
    p = doc.add_paragraph("Edit below path to ensure the following value is set in all runtime.")
    p.style = 'Normal'
    has_parameters = False

    for file in node_files:
        data = parse_node_file(file)
        product_home = data["summary"].get('PRODUCT_HOME', '')
        full_hostname = data["summary"].get("FULL_HOST_NAME", '')

        if product_home != "/apps/scope/Unknown" and full_hostname != "Unknown":
            has_parameters = True
            file_path = f"{product_home}/cbs/pkms.env"
            doc.add_paragraph(file_path).style = 'Normal'
            p = doc.add_paragraph(f"export NameServiceAddr={full_hostname}")
            p.style = 'Normal'
            for run in p.runs:
                if full_hostname in run.text:
                    run.font.bold = True
        else:
            logging.warning(f"Missing PRODUCT_HOME or FULL_HOST_NAME in OS_SUMMERY.txt for {file}")

    if not has_parameters:
        p = doc.add_paragraph("No TAO tuning parameters found.")
        p.style = 'Normal'
        logging.warning(f"No valid OS_SUMMERY.txt entries found across all files: {node_files}")

    # Subsection: Connection Timeout Setting section
    first_server = next(iter(grouped_nodes.values()))[0] if grouped_nodes else {}
    app_type = first_server.get("APP_TYPE", "").upper()

    if app_type == "TOMCAT":
        heading = doc.add_heading("Connection Timeout Setting", level=2)
        heading.style = "Heading 2"
        doc.add_paragraph()

        connection_timeout_detected = None
        connection_timeout_expected = None
        first_instance_found = False

        for file in node_files:
            data = parse_node_file(file)
            for group in data.get("groups", []):
                if group.get("group_name") == "Tech Stack":
                    for param in group.get("params", []):
                        param_name = param.get("parameter_name")
                        if param_name == "http connectionTimeout":
                            detected_value = param.get("detected", None)
                            expected_value = param.get("expected", None)
                            connection_timeout_detected = str(detected_value) if detected_value is not None else "Unknown"
                            connection_timeout_expected = str(expected_value) if expected_value is not None else "Unknown"
                            first_instance_found = True
                            break
                    if first_instance_found:
                        break
            if first_instance_found:
                break

        for file in node_files:
            data = parse_node_file(file)
            product_home = data["summary"].get('PRODUCT_HOME', '')

            p = doc.add_paragraph(f"Go to the below path and update the detail as per recommended value\n{product_home}/distribution/DeploymentDirector/installer/templates/tomcat/server.xml")
            p.style = 'Normal'

        xml_config = '<Connector port="${http.port}" protocol="HTTP/1.1"\nconnectionTimeout="50000"\nURIEncoding="UTF-8" />'
        add_table(doc, ["Recommended Value"], [[xml_config]])
        doc.add_paragraph()
        p = doc.add_paragraph(f"Current connectionTimeout value is= {connection_timeout_detected}")
        p.style = 'Normal'
        doc.add_paragraph()

        #Connection Pool Parameter section
        heading = doc.add_heading("Connection Pool Parameter", level=3)
        heading.style = 'Heading 3'
        note = doc.add_paragraph("Ensure the below values and keys are verified on the DB (application configuration table)")
        note.style = 'Normal'
        value_key_rows = [
            ["value = '-1'", "key='ils.tx.datasource.maxIdle';"],
            ["value = '20'", "key = 'commonschema.db.minIdle';"],
            ["value = '300000'", "key = 'commonschema.db.minEvictableIdleTimeMillis';"]
        ]
        add_table(doc, ["Value", "Key"], value_key_rows)
        doc.add_paragraph()
        note = doc.add_paragraph("Eg: select * from application_configuration where key = 'commonschema.db.minEvictableIdleTimeMillis';")
        note.style = 'Normal'

    if app_type in ("TOMCAT","JBOSS"):
        heading = doc.add_heading(f"High Avalilability Configuration ({release_version})" , level=2)
        heading.style = "Heading 2"
        heading.runs[0].underline = True
        p = doc.add_paragraph(f"Please follow the attached {release_version} Reference architecture document.")
        p.style = 'Normal'

    # Add follow-up sections once per APP_TYPE
    valid_app_types = {"TOMCAT", "JBOSS", "WAS"}
    app_types = set()
    for tier_key, servers in grouped_nodes.items():
        app_type = servers[0].get("APP_TYPE", "").upper()
        if app_type in valid_app_types:
            app_types.add(app_type)

    for app_type in sorted(app_types):
        add_follow_up_sections(doc, app_type, client_name)

    logging.info(f"Total sections: {len(doc.sections)}")

    for idx, section in enumerate(doc.sections):
        add_header_footer(section, idx)
        logging.info(f"Section {idx}: No section properties set, using Word defaults")

    set_update_fields_on_open(doc)
    output_file_name = f"SureCheck_Multi_Node_Audit_Summary_{client_name}_{product_version}.docx" if client_name != "Unknown" and product_version != "-1" else f"Output_{int(time.time())}.docx"
    try:
        doc.save(output_file_name)
        print(f"Audit summary saved to: {output_file_name}")
    except Exception as e:
        logging.error(f"Failed to save document: {e}")
        print(f"Error saving document: {e}")

if __name__ == "__main__":
    logging.basicConfig(level=logging.WARNING, format="%(asctime)s - %(levelname)s - %(message)s")
    files = sorted(glob.glob("*_failed_parameters.txt"))
    client_name = "Unknown"
    product_version = "Unknown"
    if files:
        try:
            first_node = parse_node_file(files[0])
            client_name = first_node["summary"].get("CLIENT_NAME", "Unknown")
            product_version = first_node["summary"].get("SP_VERSION", "Unknown")
        except Exception as e:
            logging.error(f"Failed to extract metadata from {files[0]}: {e}")
    generate_summary(files, "Full_Audit_Summary.docx", client_name, product_version)
