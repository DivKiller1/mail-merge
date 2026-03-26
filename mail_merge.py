import os
import sys
import shutil
import tempfile
import subprocess
import re
from datetime import datetime
from pathlib import Path
import pandas as pd
from docx import Document
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, HRFlowable
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.colors import HexColor

# --- CONFIGURATION ---
DEFAULT_CONFIG = {
    "excel_path": "data/contacts.xlsx",
    "output_dir": "output_pdfs",
    "filename_column": "Name",
    "template_dir": "templates",
    "template_column": "Template",
    "sheet": 0,
    "required_column": "Name",
    "soffice_path": "auto",
}

TEMPLATE_EXTS = [".docx", ".txt"]

def apply_substitutions(text, row_dict):
    """Replaces {{Key}} with row_dict[Key]."""
    if not text:
        return ""
    
    def replace(match):
        key = match.group(1)
        if key in row_dict:
            val = row_dict[key]
            return str(val) if pd.notna(val) else ""
        return f"[{key}?]"

    return re.sub(r"\{\{(.*?)\}\}", replace, text)

def _fix_split_runs(paragraph):
    """
    Word XML can store {{Name}} as separate runs {{Na + me}}.
    Merges all runs in a paragraph into the first run if a placeholder is split.
    """
    full_text = paragraph.text
    if "{{" in full_text and "}}" in full_text:
        if len(paragraph.runs) > 1:
            first_run = paragraph.runs[0]
            first_run.text = full_text
            for run in paragraph.runs[1:]:
                run.text = ""

def _find_soffice(config_path="auto"):
    """Locates LibreOffice/soffice binary."""
    if config_path and config_path != "auto":
        if os.path.exists(config_path):
            return config_path
        print(f"[WARN] Configured soffice_path not found: {config_path}")

    # Common paths
    paths = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    
    for p in paths:
        if p and os.path.exists(p):
            return p
    return None

def docx_to_pdf(docx_path, output_pdf, soffice_path):
    """Converts .docx to PDF using LibreOffice."""
    if not soffice_path:
        raise RuntimeError("LibreOffice (soffice) not found. Cannot convert .docx to PDF.")

    with tempfile.TemporaryDirectory() as tmpdir:
        temp_docx = os.path.join(tmpdir, os.path.basename(docx_path))
        shutil.copy2(docx_path, temp_docx)
        
        cmd = [
            soffice_path,
            "--headless",
            "--convert-to", "pdf",
            "--outdir", tmpdir,
            temp_docx
        ]
        
        result = subprocess.run(cmd, capture_output=True, text=True)
        if result.returncode != 0:
            raise RuntimeError(f"LibreOffice conversion failed: {result.stderr}")
        
        pdf_name = os.path.splitext(os.path.basename(temp_docx))[0] + ".pdf"
        generated_pdf = os.path.join(tmpdir, pdf_name)
        
        if os.path.exists(generated_pdf):
            if os.path.exists(output_pdf):
                os.remove(output_pdf)
            shutil.move(generated_pdf, output_pdf)
        else:
            raise RuntimeError(f"LibreOffice failed to generate PDF: {generated_pdf}")

def fill_docx_template(template_path, row_dict):
    """Fills a .docx template with data from row_dict."""
    doc = Document(template_path)
    
    # Body paragraphs
    for p in doc.paragraphs:
        _fix_split_runs(p)
        for run in p.runs:
            run.text = apply_substitutions(run.text, row_dict)
            
    # Tables
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    _fix_split_runs(p)
                    for run in p.runs:
                        run.text = apply_substitutions(run.text, row_dict)
                        
    # Headers and Footers
    for section in doc.sections:
        for header in [section.header, section.first_page_header, section.even_page_header]:
            if header:
                for p in header.paragraphs:
                    _fix_split_runs(p)
                    for run in p.runs:
                        run.text = apply_substitutions(run.text, row_dict)
        for footer in [section.footer, section.first_page_footer, section.even_page_footer]:
            if footer:
                for p in footer.paragraphs:
                    _fix_split_runs(p)
                    for run in p.runs:
                        run.text = apply_substitutions(run.text, row_dict)
                        
    return doc

def build_txt_pdf(output_pdf, row_dict, sections):
    """Generates a PDF from plain text sections using ReportLab."""
    doc = SimpleDocTemplate(output_pdf, pagesize=A4)
    styles = getSampleStyleSheet()
    
    title_style = ParagraphStyle(
        "TitleStyle", parent=styles["Heading1"], fontSize=13, textColor=HexColor("#1a1a2e"), spaceAfter=10
    )
    body_style = ParagraphStyle(
        "BodyStyle", parent=styles["Normal"], fontSize=11, textColor=HexColor("#2d2d2d"), leading=14, spaceAfter=6
    )
    footer_style = ParagraphStyle(
        "FooterStyle", parent=styles["Normal"], fontSize=8, textColor=HexColor("#888888"), alignment=TA_CENTER, fontName="Helvetica-Oblique"
    )
    badge_style = ParagraphStyle(
        "BadgeStyle", parent=styles["Normal"], fontSize=9, textColor=HexColor("#ffffff"), backColor=HexColor("#1a1a2e"), alignment=TA_CENTER, borderPadding=5
    )

    story = []
    row_num = row_dict.get("_row_number", "?")
    story.append(Paragraph(f"Document #{row_num}", badge_style))
    story.append(Spacer(1, 12))

    if sections.get("title"):
        for line in sections["title"].split("\n"):
            if line.strip(): story.append(Paragraph(line, title_style))
        story.append(HRFlowable(width="100%", thickness=1, color=HexColor("#cccccc")))
        story.append(Spacer(1, 12))

    if sections.get("body"):
        for line in sections["body"].split("\n"):
            if line.strip(): story.append(Paragraph(line, body_style))
            else: story.append(Spacer(1, 10))

    if sections.get("footer"):
        story.append(Spacer(1, 24))
        story.append(HRFlowable(width="100%", thickness=0.5, color=HexColor("#eeeeee")))
        story.append(Spacer(1, 6))
        for line in sections["footer"].split("\n"):
            if line.strip(): story.append(Paragraph(line, footer_style))

    doc.build(story)

def parse_txt_template(template_path, row_dict):
    """Parses .txt template into sections."""
    with open(template_path, "r", encoding="utf-8") as f:
        content = f.read()
    content = apply_substitutions(content, row_dict)
    sections = {"title": "", "body": "", "footer": ""}
    current_section = None
    for line in content.split("\n"):
        line_upper = line.strip().upper()
        if line_upper == "[TITLE]": current_section = "title"
        elif line_upper == "[BODY]": current_section = "body"
        elif line_upper == "[FOOTER]": current_section = "footer"
        elif current_section: sections[current_section] += line + "\n"
    return sections

def prompt_template_selection(templates):
    """Interactively lets the user pick a template."""
    if not templates: return None
    if len(templates) == 1: return templates[0]
    print("\n  \u250c\u2500 Available templates \u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500")
    for i, t in enumerate(templates, 1):
        print(f"  \u2502  [{i}] [{t.suffix[1:]:4}]  {t.name}")
    print("  \u2514\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2518")
    while True:
        try:
            choice = input(f"\n  Select template [1\u2013{len(templates)}]: ").strip()
            idx = int(choice) - 1
            if 0 <= idx < len(templates): return templates[idx]
        except ValueError: pass
        print(f"  Invalid selection.")

def resolve_row_template(row_value, template_dir, fallback):
    """Resolves template file for a specific row."""
    if not row_value or pd.isna(row_value): return fallback
    base_path = Path(template_dir) / str(row_value)
    if base_path.exists() and base_path.is_file(): return base_path
    for ext in TEMPLATE_EXTS:
        p = base_path.with_suffix(ext)
        if p.exists(): return p
    return fallback

def run_mail_merge(custom_config=None):
    """Main entry point for mail merge. Accepts a config dict and returns a result dict."""
    config = DEFAULT_CONFIG.copy()
    if custom_config: config.update(custom_config)

    result = {"success": False, "success_count": 0, "errors": [], "output_dir": config["output_dir"]}

    if not os.path.exists(config["excel_path"]):
        result["error"] = f"Excel file not found: {config['excel_path']}"
        return result

    try:
        sheet = config.get("sheet", 0)
        try: sheet = int(sheet)
        except: pass
        df = pd.read_excel(config["excel_path"], sheet_name=sheet, dtype=str)
    except Exception as e:
        result["error"] = f"Could not read Excel: {e}"
        return result

    template_dir = config["template_dir"]
    if not os.path.exists(template_dir):
        result["error"] = f"Template directory not found: {template_dir}"
        return result

    all_templates = sorted([p for ext in TEMPLATE_EXTS for p in Path(template_dir).glob(f"*{ext}")])
    
    # Selection logic
    interactive_fallback = None
    if not custom_config and (not config["template_column"] or len(all_templates) > 1):
        interactive_fallback = prompt_template_selection(all_templates)
    elif all_templates:
        interactive_fallback = all_templates[0]

    output_dir = config["output_dir"]
    os.makedirs(output_dir, exist_ok=True)
    soffice_path = _find_soffice(config.get("soffice_path", "auto"))

    success_count = 0
    errors = []
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M")

    for idx, row in df.iterrows():
        req_col = config["required_column"]
        if req_col and (req_col not in row or pd.isna(row[req_col]) or not str(row[req_col]).strip()): continue
        
        row_num = idx + 1
        row_dict = row.to_dict()
        row_dict["_generated_at"] = generated_at
        row_dict["_row_number"] = str(row_num)

        try:
            t_col = config["template_column"]
            template_path = resolve_row_template(row.get(t_col) if t_col else None, template_dir, interactive_fallback)
            
            if not template_path: raise ValueError(f"No template found for row {row_num}")

            fname_col = config["filename_column"]
            base_name = str(row[fname_col]) if fname_col and fname_col in row and pd.notna(row[fname_col]) else "document"
            base_name = re.sub(r'[\\/*?:"<>|]', "_", base_name)
            output_name = f"{base_name}_{row_num:04d}.pdf"
            output_path = os.path.join(output_dir, output_name)

            if template_path.suffix == ".docx":
                filled_doc = fill_docx_template(template_path, row_dict)
                with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
                    filled_doc.save(tmp.name)
                    temp_docx = tmp.name
                try: docx_to_pdf(temp_docx, output_path, soffice_path)
                finally:
                    if os.path.exists(temp_docx): os.remove(temp_docx)
            elif template_path.suffix == ".txt":
                sections = parse_txt_template(template_path, row_dict)
                build_txt_pdf(output_path, row_dict, sections)

            success_count += 1
        except Exception as e:
            errors.append(f"Row {row_num}: {e}")

    result.update({"success": True, "success_count": success_count, "errors": errors})
    return result

def run():
    print("=" * 60 + "\n  Mail Merge \u2014 Excel \u2192 PDF\n" + "=" * 60)
    res = run_mail_merge()
    if res["success"]:
        print(f"\n  Done \u2014 {res['success_count']} PDF(s) in: {res['output_dir']}")
        if res["errors"]:
            print(f"  Errors: {len(res['errors'])}")
            for err in res["errors"]: print(f"    - {err}")
    else: print(f"\n[ERROR] {res.get('error', 'Unknown error')}")

if __name__ == "__main__":
    run()
