#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Markdown to Professional DOCX and PDF Converter
Converts any Markdown (.md) file into formal A4 DOCX and vector PDF.
Supports: Headings, Tables, Lists, Code Blocks, Blockquotes, Inlines, and Persian/Arabic RTL.
"""

import os
import sys
import re
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox

# Ensure console supports UTF-8 on Windows
if sys.platform.startswith('win'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

import docx
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

def is_rtl_text(text):
    for ch in text:
        if ('\u0600' <= ch <= '\u06FF' or 
            '\u0750' <= ch <= '\u077F' or 
            '\uFB50' <= ch <= '\uFDFF' or 
            '\uFE70' <= ch <= '\uFEFF'):
            return True
    return False

def apply_rtl_if_needed(paragraph, text):
    if is_rtl_text(text):
        pPr = paragraph._p.get_or_add_pPr()
        pPr.append(parse_xml(r'<w:bidi %s/>' % nsdecls('w')))
        paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        return True
    return False

def add_formatted_text(paragraph, text, base_font="Times New Roman", base_size=Pt(11), is_rtl=False):
    # Regex to tokenize markdown inline syntax
    pattern = re.compile(
        r'(\*\*\*.*?\*\*\*|'        # Bold Italic
        r'\*\*.*?\*\*|'            # Bold
        r'\*.*?\*|'                # Italic
        r'__.*?__|'                # Bold underscore
        r'_.*?_|'                  # Italic underscore
        r'~~.*?~~|'                # Strikethrough
        r'`.*?`|'                  # Inline code
        r'\[.*?\]\(.*?\))'         # Link [text](url)
    )
    
    tokens = pattern.split(text)
    for token in tokens:
        if not token:
            continue
            
        r = paragraph.add_run()
        r.font.name = base_font
        r.font.size = base_size
        
        # Link: [text](url)
        if token.startswith('[') and '](' in token and token.endswith(')'):
            m = re.match(r'\[(.*?)\]\((.*?)\)', token)
            if m:
                r.text = m.group(1)
                r.font.color.rgb = RGBColor(0, 102, 204)
                r.underline = True
            else:
                r.text = token
        # Bold Italic
        elif (token.startswith('***') and token.endswith('***')) or (token.startswith('___') and token.endswith('___')):
            r.text = token[3:-3]
            r.bold = True
            r.italic = True
        # Bold
        elif (token.startswith('**') and token.endswith('**')) or (token.startswith('__') and token.endswith('__')):
            r.text = token[2:-2]
            r.bold = True
        # Italic
        elif (token.startswith('*') and token.endswith('*')) or (token.startswith('_') and token.endswith('_')):
            r.text = token[1:-1]
            r.italic = True
        # Strikethrough
        elif token.startswith('~~') and token.endswith('~~'):
            r.text = token[2:-2]
            r.font.strike = True
        # Inline code
        elif token.startswith('`') and token.endswith('`'):
            r.text = token[1:-1]
            r.font.name = 'Consolas'
            r.font.size = Pt(base_size.pt * 0.92)
            r.font.color.rgb = RGBColor(180, 40, 40)
        else:
            r.text = token

def parse_markdown_to_docx(md_content, output_docx_path):
    doc = docx.Document()
    
    # Configure A4 page and standard formal margins
    for section in doc.sections:
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.2)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)
        
        # Footer with page number
        footer = section.footer
        f_p = footer.paragraphs[0]
        f_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        f_run = f_p.add_run()
        fld1 = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
        fld2 = parse_xml(r'<w:fldSimple %s w:instr="NUMPAGES"/>' % nsdecls('w'))
        f_run._r.append(fld1)
        f_p.add_run(" / ")
        f_run2 = f_p.add_run()
        f_run2._r.append(fld2)
        for r in f_p.runs:
            r.font.name = "Times New Roman"
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(128, 128, 128)
            
    lines = md_content.splitlines()
    i = 0
    n = len(lines)
    
    # State tracking
    in_code_block = False
    code_block_lines = []
    
    while i < n:
        line = lines[i]
        stripped = line.strip()
        
        # 1. Code Block Fence
        if stripped.startswith('```'):
            if in_code_block:
                # End code block -> write table cell
                in_code_block = False
                code_text = "\n".join(code_block_lines)
                code_block_lines = []
                
                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                cell = tbl.cell(0, 0)
                cell.width = Cm(17.0)
                tcPr = cell._tc.get_or_add_tcPr()
                shd = parse_xml(r'<w:shd %s w:fill="F6F8FA"/>' % nsdecls('w'))
                tcBorders = parse_xml(
                    r'<w:tcBorders %s>'
                    r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>'
                    r'  <w:left w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>'
                    r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>'
                    r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>'
                    r'</w:tcBorders>' % nsdecls('w')
                )
                tcPr.append(shd)
                tcPr.append(tcBorders)
                
                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = Pt(3)
                cp.paragraph_format.space_after = Pt(3)
                cp.paragraph_format.line_spacing = 1.1
                r_c = cp.add_run(code_text)
                r_c.font.name = "Consolas"
                r_c.font.size = Pt(9.5)
                
                # spacer
                sp = doc.add_paragraph()
                sp.paragraph_format.space_before = Pt(0)
                sp.paragraph_format.space_after = Pt(4)
            else:
                in_code_block = True
                code_block_lines = []
            i += 1
            continue
            
        if in_code_block:
            code_block_lines.append(line)
            i += 1
            continue
            
        # Skip empty lines
        if not stripped:
            i += 1
            continue
            
        # Skip YAML frontmatter if at start
        if i == 0 and stripped == '---':
            i += 1
            while i < n and lines[i].strip() != '---':
                i += 1
            if i < n:
                i += 1
            continue
            
        # 2. Horizontal Rule
        if re.match(r'^(?:---|\*\*\*|___)\s*$', stripped):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            pBdr = parse_xml(r'<w:pBdr %s><w:bottom w:val="single" w:sz="6" w:space="1" w:color="D0D7DE"/></w:pBdr>' % nsdecls('w'))
            p._p.get_or_add_pPr().append(pBdr)
            i += 1
            continue
            
        # 3. Headings (# H1 to ###### H6)
        heading_match = re.match(r'^(#{1,6})\s+(.*)$', stripped)
        if heading_match:
            level = len(heading_match.group(1))
            heading_text = heading_match.group(2).strip()
            
            p = doc.add_paragraph()
            p.paragraph_format.keep_with_next = True
            is_rtl = apply_rtl_if_needed(p, heading_text)
            
            sizes = {1: Pt(16), 2: Pt(13), 3: Pt(11.5), 4: Pt(11), 5: Pt(10.5), 6: Pt(10)}
            spaces_before = {1: Pt(16), 2: Pt(13), 3: Pt(10), 4: Pt(8), 5: Pt(6), 6: Pt(6)}
            spaces_after = {1: Pt(6), 2: Pt(4), 3: Pt(3), 4: Pt(2), 5: Pt(2), 6: Pt(2)}
            
            p.paragraph_format.space_before = spaces_before.get(level, Pt(8))
            p.paragraph_format.space_after = spaces_after.get(level, Pt(3))
            
            # Level 1 or 2 bottom border
            if level <= 2:
                pBdr = parse_xml(r'<w:pBdr %s><w:bottom w:val="single" w:sz="6" w:space="2" w:color="999999"/></w:pBdr>' % nsdecls('w'))
                p._p.get_or_add_pPr().append(pBdr)
                
            add_formatted_text(p, heading_text, base_font="Times New Roman", base_size=sizes.get(level, Pt(11)), is_rtl=is_rtl)
            for r in p.runs:
                r.bold = True
                
            i += 1
            continue
            
        # 4. Blockquotes (> ...)
        if stripped.startswith('>'):
            bq_lines = []
            while i < n and lines[i].strip().startswith('>'):
                bq_lines.append(re.sub(r'^>\s?', '', lines[i].strip()))
                i += 1
            bq_text = " ".join(bq_lines)
            
            tbl = doc.add_table(rows=1, cols=1)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            cell = tbl.cell(0, 0)
            cell.width = Cm(17.0)
            tcPr = cell._tc.get_or_add_tcPr()
            shd = parse_xml(r'<w:shd %s w:fill="F9F9F9"/>' % nsdecls('w'))
            tcBorders = parse_xml(
                r'<w:tcBorders %s>'
                r'  <w:left w:val="single" w:sz="18" w:space="0" w:color="0066CC"/>'
                r'  <w:top w:val="none"/>'
                r'  <w:bottom w:val="none"/>'
                r'  <w:right w:val="none"/>'
                r'</w:tcBorders>' % nsdecls('w')
            )
            tcPr.append(shd)
            tcPr.append(tcBorders)
            
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.15
            is_rtl = apply_rtl_if_needed(p, bq_text)
            add_formatted_text(p, bq_text, base_font="Times New Roman", base_size=Pt(10.5), is_rtl=is_rtl)
            for r in p.runs:
                r.italic = True
            continue
            
        # 5. Tables (| col 1 | col 2 |)
        if stripped.startswith('|') and stripped.endswith('|'):
            table_lines = []
            while i < n and lines[i].strip().startswith('|') and lines[i].strip().endswith('|'):
                table_lines.append(lines[i].strip())
                i += 1
                
            if len(table_lines) >= 2:
                # Filter out separator row (|---|---|)
                clean_rows = []
                for tline in table_lines:
                    if re.match(r'^\|(?:\s*:?-+:?\s*\|)+$', tline):
                        continue
                    cols = [c.strip() for c in tline.strip('|').split('|')]
                    clean_rows.append(cols)
                    
                if clean_rows:
                    num_cols = max(len(row) for row in clean_rows)
                    tbl = doc.add_table(rows=len(clean_rows), cols=num_cols)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    
                    # Set borders and cell widths
                    col_width = Cm(17.0 / num_cols)
                    for r_idx, row_data in enumerate(clean_rows):
                        row = tbl.rows[r_idx]
                        is_header = (r_idx == 0)
                        
                        for c_idx in range(num_cols):
                            val = row_data[c_idx] if c_idx < len(row_data) else ""
                            cell = row.cells[c_idx]
                            cell.width = col_width
                            
                            tcPr = cell._tc.get_or_add_tcPr()
                            shd_color = "EAEAEA" if is_header else ("FBFBFB" if r_idx % 2 == 1 else "FFFFFF")
                            shd = parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), shd_color))
                            tcBorders = parse_xml(
                                r'<w:tcBorders %s>'
                                r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
                                r'  <w:left w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
                                r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
                                r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
                                r'</w:tcBorders>' % nsdecls('w')
                            )
                            tcPr.append(shd)
                            tcPr.append(tcBorders)
                            
                            cp = cell.paragraphs[0]
                            cp.paragraph_format.space_before = Pt(3)
                            cp.paragraph_format.space_after = Pt(3)
                            cp.paragraph_format.line_spacing = 1.15
                            is_rtl = apply_rtl_if_needed(cp, val)
                            if not is_rtl:
                                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER if is_header else WD_ALIGN_PARAGRAPH.LEFT
                            add_formatted_text(cp, val, base_font="Times New Roman", base_size=Pt(10), is_rtl=is_rtl)
                            if is_header:
                                for r in cp.runs:
                                    r.bold = True
                    
                    # Space after table
                    sp = doc.add_paragraph()
                    sp.paragraph_format.space_before = Pt(0)
                    sp.paragraph_format.space_after = Pt(4)
            continue
            
        # 6. Unordered Lists (* item, - item)
        list_match = re.match(r'^([*\-–])\s+(.*)$', stripped)
        if list_match:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.7)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.15
            
            bullet_run = p.add_run("•  ")
            bullet_run.bold = True
            bullet_run.font.name = "Times New Roman"
            bullet_run.font.size = Pt(11)
            
            item_text = list_match.group(2).strip()
            is_rtl = apply_rtl_if_needed(p, item_text)
            add_formatted_text(p, item_text, base_font="Times New Roman", base_size=Pt(11), is_rtl=is_rtl)
            i += 1
            continue
            
        # 7. Ordered Lists (1. item, 2. item)
        num_match = re.match(r'^(\d+[\.\)])\s+(.*)$', stripped)
        if num_match:
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.7)
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.15
            
            num_run = p.add_run(f"{num_match.group(1)} ")
            num_run.bold = True
            num_run.font.name = "Times New Roman"
            num_run.font.size = Pt(11)
            
            item_text = num_match.group(2).strip()
            is_rtl = apply_rtl_if_needed(p, item_text)
            add_formatted_text(p, item_text, base_font="Times New Roman", base_size=Pt(11), is_rtl=is_rtl)
            i += 1
            continue
            
        # 8. Regular Paragraphs
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.15
        is_rtl = apply_rtl_if_needed(p, stripped)
        if not is_rtl:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            
        add_formatted_text(p, stripped, base_font="Times New Roman", base_size=Pt(11), is_rtl=is_rtl)
        i += 1

    doc.save(output_docx_path)
    return True

def convert_docx_to_pdf_word(docx_path, pdf_path):
    """Try converting DOCX to PDF using native Word COM automation"""
    try:
        import win32com.client
        import pythoncom
        pythoncom.CoInitialize()
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(os.path.abspath(docx_path))
        doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17) # 17 = wdFormatPDF
        doc.Close()
        word.Quit()
        pythoncom.CoUninitialize()
        return True
    except Exception as e:
        print(f"[Notice] Word COM conversion failed: {e}. Trying Edge fallback...")
        return False

def convert_md_to_pdf_edge(md_content, pdf_path):
    """Fallback: Convert markdown to styled HTML and render PDF via Edge headless"""
    try:
        edge_exe = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
        if not os.path.exists(edge_exe):
            return False
            
        # Basic markdown to HTML conversion
        html_body = []
        in_code = False
        for line in md_content.splitlines():
            s = line.strip()
            if s.startswith('```'):
                in_code = not in_code
                html_body.append("<pre><code>" if in_code else "</code></pre>")
                continue
            if in_code:
                html_body.append(line.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))
                continue
            if not s:
                continue
            if s.startswith('# '):
                html_body.append(f"<h1>{s[2:]}</h1>")
            elif s.startswith('## '):
                html_body.append(f"<h2>{s[3:]}</h2>")
            elif s.startswith('### '):
                html_body.append(f"<h3>{s[4:]}</h3>")
            elif s.startswith('- ') or s.startswith('* '):
                html_body.append(f"<li>{s[2:]}</li>")
            elif re.match(r'^\d+\.\s+', s):
                m = re.match(r'^\d+\.\s+(.*)$', s)
                html_body.append(f"<li>{m.group(1)}</li>")
            else:
                dir_attr = 'dir="rtl"' if is_rtl_text(s) else 'dir="ltr"'
                html_body.append(f"<p {dir_attr}>{s}</p>")
                
        full_html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="UTF-8">
<style>
  @page {{ size: A4 portrait; margin: 20mm; }}
  body {{ font-family: 'Times New Roman', serif; font-size: 11pt; line-height: 1.35; color: #111; }}
  h1 {{ font-size: 16pt; border-bottom: 1px solid #ccc; padding-bottom: 4px; }}
  h2 {{ font-size: 13pt; border-bottom: 1px solid #ddd; padding-bottom: 3px; margin-top: 14px; }}
  h3 {{ font-size: 11.5pt; margin-top: 10px; }}
  p {{ text-align: justify; margin: 0 0 6px 0; }}
  li {{ margin-bottom: 3px; }}
  pre {{ background: #f6f8fa; padding: 8px; border: 1px solid #d0d7de; font-family: Consolas; font-size: 9.5pt; }}
</style>
</head>
<body>
{''.join(html_body)}
</body>
</html>"""
        temp_html = pdf_path + ".temp.html"
        with open(temp_html, "w", encoding="utf-8") as f:
            f.write(full_html)
            
        cmd = [
            edge_exe,
            "--headless",
            "--disable-gpu",
            "--run-all-compositor-stages-before-draw",
            f"--print-to-pdf={pdf_path}",
            temp_html
        ]
        res = subprocess.run(cmd, capture_output=True)
        if os.path.exists(temp_html):
            os.remove(temp_html)
        return res.returncode == 0
    except Exception as e:
        print(f"Edge PDF fallback error: {e}")
        return False

def convert_markdown_file(input_file):
    input_file = os.path.abspath(input_file)
    if not os.path.exists(input_file):
        print(f"Error: File not found: {input_file}")
        return False
        
    base_name = os.path.splitext(input_file)[0]
    out_docx = base_name + ".docx"
    out_pdf = base_name + ".pdf"
    
    print(f"\n[md2doc] Processing: {os.path.basename(input_file)}")
    with open(input_file, "r", encoding="utf-8", errors="ignore") as f:
        md_text = f.read()
        
    # 1. Generate DOCX
    print(f" -> Generating DOCX: {os.path.basename(out_docx)}...")
    parse_markdown_to_docx(md_text, out_docx)
    print("    [OK] DOCX generated successfully.")
    
    # 2. Generate PDF
    print(f" -> Generating PDF: {os.path.basename(out_pdf)}...")
    pdf_ok = convert_docx_to_pdf_word(out_docx, out_pdf)
    if not pdf_ok:
        pdf_ok = convert_md_to_pdf_edge(md_text, out_pdf)
        
    if pdf_ok:
        print("    [OK] PDF generated successfully.")
    else:
        print("    [!] Could not generate PDF automatically. You can export PDF directly from Word.")
        
    return out_docx, out_pdf

def main():
    target_file = None
    is_gui = False
    
    # If file passed as CLI argument (e.g. from drag & drop or terminal)
    if len(sys.argv) > 1 and sys.argv[1].strip():
        arg_file = sys.argv[1].strip().strip('"').strip("'")
        if os.path.exists(arg_file):
            target_file = arg_file
            
    # If no argument, open file picker GUI
    if not target_file:
        is_gui = True
        root = tk.Tk()
        root.withdraw()
        root.attributes('-topmost', True)
        
        target_file = filedialog.askopenfilename(
            title="انتخاب فایل مارک‌دان / Select Markdown File",
            filetypes=[("Markdown Files", "*.md;*.markdown"), ("All Files", "*.*")]
        )
        root.destroy()
        
    if not target_file:
        print("[md2doc] No file selected. Exiting.")
        return
        
    out_docx, out_pdf = convert_markdown_file(target_file)
    
    print("\n" + "="*50)
    print("Conversion completed successfully!")
    print(f"DOCX: {out_docx}")
    print(f"PDF:  {out_pdf}")
    print("="*50 + "\n")
    
    # Show GUI completion message only when launched via GUI picker
    if is_gui:
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            msg = f"عملیات تبدیل با موفقیت انجام شد:\n\nDOCX: {os.path.basename(out_docx)}\nPDF: {os.path.basename(out_pdf)}\n\nمحل ذخیره: در همان پوشه فایل اصلی"
            messagebox.showinfo("md2doc — تبدیل موفق", msg)
            root.destroy()
        except Exception:
            pass

if __name__ == '__main__':
    main()
