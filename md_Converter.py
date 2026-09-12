#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Markdown to Professional DOCX and PDF Converter
Converts any Markdown (.md) file into formal A4 DOCX and vector PDF.
Supports: Headings, Tables, Lists, Task Lists, Images, Code Blocks, Blockquotes, Inlines, and Persian/Arabic RTL.
"""

import os
import sys
import re
import subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
from PIL import Image as PILImage, ImageChops

# Ensure console supports UTF-8 on Windows and enable Per-Monitor DPI Awareness
if sys.platform.startswith('win'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        sys.stderr.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

    try:
        import ctypes
        try:
            ctypes.windll.user32.SetProcessDpiAwarenessContext(ctypes.c_void_p(-4))
        except Exception:
            try:
                ctypes.windll.shcore.SetProcessDpiAwareness(2)
            except Exception:
                ctypes.windll.user32.SetProcessDPIAware()
    except Exception:
        pass

import docx
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml, OxmlElement
from docx.oxml.ns import nsdecls, qn

DEFAULT_LATIN_FONT = "Calibri"
DEFAULT_CS_FONT = "Dubai"

def is_rtl_char(ch):
    return (
        '\u0600' <= ch <= '\u06FF' or  # Arabic / Persian
        '\u0750' <= ch <= '\u077F' or  # Arabic Supplement
        '\u08A0' <= ch <= '\u08FF' or  # Arabic Extended-A
        '\uFB50' <= ch <= '\uFDFF' or  # Arabic Presentation Forms-A
        '\uFE70' <= ch <= '\uFEFF' or  # Arabic Presentation Forms-B
        '\u0590' <= ch <= '\u05FF' or  # Hebrew
        ch in ('\u200C', '\u200D', '\u200E', '\u200F')
    )

def is_ltr_char(ch):
    return (
        'A' <= ch <= 'Z' or 
        'a' <= ch <= 'z' or
        '\u00C0' <= ch <= '\u024F' or
        '\u0400' <= ch <= '\u04FF'
    )

def is_rtl_text(text):
    if not text:
        return False
        
    # Strip markdown syntax prefixes and common neutral characters
    clean = re.sub(r'^[#>\s*\-–\d\.\)\(\[\]\{\}\:\|\`\$]+', '', text).strip()
    if not clean:
        clean = text
        
    # First-Strong detection: find the first character with strong directionality
    rtl_count = 0
    ltr_count = 0
    first_strong = None
    
    for ch in clean:
        if is_rtl_char(ch):
            rtl_count += 1
            if first_strong is None:
                first_strong = 'rtl'
        elif is_ltr_char(ch):
            ltr_count += 1
            if first_strong is None:
                first_strong = 'ltr'
                
    if first_strong == 'rtl':
        return True
    if first_strong == 'ltr':
        # If first strong letter is LTR (e.g. "[NOTE] متن فارسی"), check letter ratio
        total_letters = rtl_count + ltr_count
        if total_letters > 0 and (rtl_count / total_letters) > 0.40:
            return True
        return False
        
    return rtl_count > 0

def set_run_fonts(run, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=None):
    run.font.name = latin_font
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is not None:
        rFonts.set(qn('w:ascii'), latin_font)
        rFonts.set(qn('w:hAnsi'), latin_font)
        rFonts.set(qn('w:cs'), cs_font)
    else:
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:ascii'), latin_font)
        rFonts.set(qn('w:hAnsi'), latin_font)
        rFonts.set(qn('w:cs'), cs_font)
        rPr.append(rFonts)
    if is_rtl:
        if rPr.find(qn('w:rtl')) is None:
            rPr.append(parse_xml(r'<w:rtl %s/>' % nsdecls('w')))

def set_paragraph_bottom_border(pPr, color="999999", sz="6", space="2"):
    # According to ECMA-376 schema, pBdr must precede shd, tabs, bidi, spacing, ind, and jc
    pBdr = parse_xml(r'<w:pBdr %s><w:bottom w:val="single" w:sz="%s" w:space="%s" w:color="%s"/></w:pBdr>' % (nsdecls('w'), sz, space, color))
    for tag in (qn('w:shd'), qn('w:tabs'), qn('w:bidi'), qn('w:spacing'), qn('w:ind'), qn('w:jc'), qn('w:rPr')):
        existing = pPr.find(tag)
        if existing is not None:
            existing.addprevious(pBdr)
            return
    pPr.append(pBdr)

def apply_rtl_if_needed(paragraph, text, align=None):
    if is_rtl_text(text):
        pPr = paragraph._p.get_or_add_pPr()
        # Ensure <w:bidi/> precedes spacing, ind, and jc for ECMA-376 schema compliance
        if pPr.find(qn('w:bidi')) is None:
            bidi_elem = parse_xml(r'<w:bidi %s/>' % nsdecls('w'))
            for tag in (qn('w:adjustRightInd'), qn('w:snapToGrid'), qn('w:spacing'), qn('w:ind'), qn('w:contextualSpacing'), qn('w:mirrorIndents'), qn('w:suppressOverlap'), qn('w:jc'), qn('w:textDirection'), qn('w:rPr'), qn('w:sectPr')):
                existing = pPr.find(tag)
                if existing is not None:
                    existing.addprevious(bidi_elem)
                    break
            else:
                pPr.append(bidi_elem)
        paragraph.alignment = align if align is not None else WD_ALIGN_PARAGRAPH.RIGHT
        paragraph.paragraph_format.line_spacing = 1.25
        return True
    return False

def add_formatted_text(paragraph, text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(11), is_rtl=False):
    pattern = re.compile(
        r'(\*\*\*.*?\*\*\*|'        # Bold Italic
        r'\*\*.*?\*\*|'            # Bold
        r'\*.*?\*|'                # Italic
        r'__.*?__|'                # Bold underscore
        r'_.*?_|'                  # Italic underscore
        r'~~.*?~~|'                # Strikethrough
        r'`.*?`|'                  # Inline code
        r'\$[^$]+?\$|'             # Inline math
        r'\[.*?\]\(.*?\)|'         # Link [text](url)
        r'\[[^\]\(\)\n]{2,30}\])'  # Pill badge [Keyword]
    )
    
    tokens = pattern.split(text)
    for token in tokens:
        if not token:
            continue
            
        r = paragraph.add_run()
        token_is_rtl = is_rtl or is_rtl_text(token)
        set_run_fonts(r, latin_font=base_font, cs_font=cs_font, is_rtl=token_is_rtl)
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
        # Automatic Pill Badges: [Keyword]
        elif token.startswith('[') and token.endswith(']') and len(token) > 2:
            tag_text = token[1:-1].strip()
            lower = tag_text.lower()
            if any(k in tag_text for k in ('اولویت اول', 'فوری', 'ضروری', 'بحرانی', 'خطر')) or any(k in lower for k in ('high', 'urgent', 'danger', 'critical', 'p0', 'p1', 'priority 1')):
                bg_hex = "FEE2E2"
                text_rgb = RGBColor(153, 27, 27)
            elif any(k in tag_text for k in ('تکمیل', 'انجام شده', 'پیشنهادی', 'موفق', 'تایید')) or any(k in lower for k in ('done', 'success', 'recommended', 'ok', 'resolved')):
                bg_hex = "DCFCE7"
                text_rgb = RGBColor(22, 101, 52)
            elif any(k in tag_text for k in ('مهم', 'هشدار', 'اولویت دوم', 'متوسط')) or any(k in lower for k in ('warning', 'medium', 'caution', 'p2')):
                bg_hex = "FEF3C7"
                text_rgb = RGBColor(146, 64, 14)
            elif any(k in tag_text for k in ('اطلاعیه', 'جدید', 'در حال انجام', 'بررسی')) or any(k in lower for k in ('info', 'new', 'in progress', 'active', 'note', 'primary')):
                bg_hex = "DBEAFE"
                text_rgb = RGBColor(30, 64, 175)
            else:
                bg_hex = "F1F5F9"
                text_rgb = RGBColor(51, 65, 85)
                
            r.text = f" {tag_text} "
            r.bold = True
            r.font.size = Pt(base_size.pt * 0.88)
            r.font.color.rgb = text_rgb
            rPr = r._r.get_or_add_rPr()
            rPr.append(parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), bg_hex)))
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
        # Inline math: $x + y = z$
        elif token.startswith('$') and token.endswith('$') and len(token) > 2:
            r.text = token[1:-1]
            r.font.name = 'Cambria Math'
            r.italic = True
            rPr = r._r.get_or_add_rPr()
            rPr.append(parse_xml(r'<w:rtl %s w:val="0"/>' % nsdecls('w')))
        # Inline code: `code`
        elif token.startswith('`') and token.endswith('`'):
            r.text = token[1:-1]
            r.font.name = 'Consolas'
            r.font.size = Pt(base_size.pt * 0.92)
            r.font.color.rgb = RGBColor(180, 40, 40)
            rPr = r._r.get_or_add_rPr()
            rPr.append(parse_xml(r'<w:rtl %s w:val="0"/>' % nsdecls('w')))
        else:
            r.text = token

def parse_table_alignments(sep_line, is_rtl=False):
    parts = [c.strip() for c in sep_line.strip('|').split('|')]
    aligns = []
    for p in parts:
        has_left = p.startswith(':')
        has_right = p.endswith(':')
        if has_left and has_right:
            aligns.append(WD_ALIGN_PARAGRAPH.CENTER)
        elif has_right:
            aligns.append(WD_ALIGN_PARAGRAPH.LEFT if is_rtl else WD_ALIGN_PARAGRAPH.RIGHT)
        elif has_left:
            aligns.append(WD_ALIGN_PARAGRAPH.RIGHT if is_rtl else WD_ALIGN_PARAGRAPH.LEFT)
        else:
            aligns.append(None)
    return aligns

def parse_markdown_to_docx(md_content, output_docx_path, target="mobile"):
    doc = docx.Document()
    base_dir = os.path.dirname(os.path.abspath(output_docx_path))
    doc_is_rtl = is_rtl_text(md_content[:2500])
    
    # Configure page dimensions and margins based on target preset
    if target == "mobile":
        page_w = 15.5
        page_h = 23.5
        m_top = 1.4
        m_bot = 1.6
        m_left = 1.2
        m_right = 1.2
    else:  # a4
        page_w = 21.0
        page_h = 29.7
        m_top = 2.2
        m_bot = 2.0
        m_left = 2.0
        m_right = 2.0
        
    usable_w = page_w - m_left - m_right
    
    if doc_is_rtl:
        try:
            normal_style = doc.styles['Normal']
            rPr = normal_style._element.get_or_add_rPr()
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is None:
                rFonts = parse_xml(r'<w:rFonts %s w:ascii="%s" w:hAnsi="%s" w:cs="%s"/>' % (nsdecls('w'), DEFAULT_LATIN_FONT, DEFAULT_LATIN_FONT, DEFAULT_CS_FONT))
                rPr.append(rFonts)
            else:
                rFonts.set(qn('w:cs'), DEFAULT_CS_FONT)
            if rPr.find(qn('w:rtl')) is None:
                rPr.append(parse_xml(r'<w:rtl %s/>' % nsdecls('w')))
        except Exception:
            pass

    for section in doc.sections:
        section.page_width = Cm(page_w)
        section.page_height = Cm(page_h)
        section.top_margin = Cm(m_top)
        section.bottom_margin = Cm(m_bot)
        section.left_margin = Cm(m_left)
        section.right_margin = Cm(m_right)
        
        if doc_is_rtl:
            sectPr = section._sectPr
            if sectPr.find(qn('w:bidi')) is None:
                bidi_sec = parse_xml(r'<w:bidi %s/>' % nsdecls('w'))
                dg = sectPr.find(qn('w:docGrid'))
                if dg is not None:
                    dg.addprevious(bidi_sec)
                else:
                    sectPr.append(bidi_sec)
        
        # Footer with page number
        footer = section.footer
        f_p = footer.paragraphs[0]
        f_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if doc_is_rtl else WD_ALIGN_PARAGRAPH.LEFT
        f_run = f_p.add_run()
        fld1 = parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls('w'))
        fld2 = parse_xml(r'<w:fldSimple %s w:instr="NUMPAGES"/>' % nsdecls('w'))
        f_run._r.append(fld1)
        f_p.add_run(" / ")
        f_run2 = f_p.add_run()
        f_run2._r.append(fld2)
        for r in f_p.runs:
            set_run_fonts(r, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=doc_is_rtl)
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(128, 128, 128)
            
    lines = md_content.splitlines()
    i = 0
    n = len(lines)
    
    in_code_block = False
    code_block_lines = []
    code_block_lang = ""
    is_first_h1 = True
    
    while i < n:
        line = lines[i]
        stripped = line.strip()
        
        # 1. Code Block Fence
        if stripped.startswith('```'):
            if in_code_block:
                in_code_block = False
                code_text = "\n".join(code_block_lines)
                code_block_lines = []
                is_mermaid = (code_block_lang == 'mermaid')
                
                if is_mermaid:
                    temp_png = os.path.join(base_dir, f"_temp_m_{i}.png")
                    png_success = render_mermaid_to_png(code_text, temp_png)
                    if png_success and os.path.isfile(temp_png):
                        try:
                            tbl = doc.add_table(rows=1, cols=1)
                            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                            cell = tbl.cell(0, 0)
                            cell.width = Cm(usable_w)
                            tcPr = cell._tc.get_or_add_tcPr()
                            shd = parse_xml(r'<w:shd %s w:fill="FFFFFF"/>' % nsdecls('w'))
                            tcBorders = parse_xml(
                                r'<w:tcBorders %s>'
                                r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'  <w:left w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'</w:tcBorders>' % nsdecls('w')
                            )
                            tcPr.append(shd)
                            tcPr.append(tcBorders)
                            
                            cp = cell.paragraphs[0]
                            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            cp.paragraph_format.space_before = Pt(6)
                            cp.paragraph_format.space_after = Pt(2)
                            
                            with PILImage.open(temp_png) as im:
                                w_px, _ = im.size
                            max_img_w = min(usable_w - 0.6, (w_px / 96.0) * 2.54)
                            max_img_w = max(min(max_img_w, usable_w - 0.6), 5.0)
                            
                            r_img = cp.add_run()
                            r_img.add_picture(temp_png, width=Cm(max_img_w))
                            
                            p_cap = cell.add_paragraph()
                            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            p_cap.paragraph_format.space_before = Pt(2)
                            p_cap.paragraph_format.space_after = Pt(6)
                            cap_text = "دیاگرام فرآیند (Mermaid Flowchart)" if doc_is_rtl else "Process Diagram (Mermaid Flowchart)"
                            r_cap = p_cap.add_run(cap_text)
                            r_cap.font.size = Pt(8.5)
                            r_cap.font.color.rgb = RGBColor(100, 116, 139)
                            r_cap.italic = True
                            set_run_fonts(r_cap, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT)
                        finally:
                            if os.path.isfile(temp_png):
                                try:
                                    os.remove(temp_png)
                                except Exception:
                                    pass
                    else:
                        tbl = doc.add_table(rows=1, cols=1)
                        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                        cell = tbl.cell(0, 0)
                        cell.width = Cm(usable_w)
                        tcPr = cell._tc.get_or_add_tcPr()
                        shd = parse_xml(r'<w:shd %s w:fill="F0F9FF"/>' % nsdecls('w'))
                        tcBorders = parse_xml(
                            r'<w:tcBorders %s>'
                            r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="BAE6FD"/>'
                            r'  <w:left w:val="single" w:sz="16" w:space="0" w:color="0284C7"/>'
                            r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="BAE6FD"/>'
                            r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="BAE6FD"/>'
                            r'</w:tcBorders>' % nsdecls('w')
                        )
                        tcPr.append(shd)
                        tcPr.append(tcBorders)
                        
                        cp = cell.paragraphs[0]
                        cp.paragraph_format.space_before = Pt(4)
                        cp.paragraph_format.space_after = Pt(4)
                        cp.paragraph_format.line_spacing = 1.1
                        
                        head_text = "[دیاگرام فرآیند]" if doc_is_rtl else "[Mermaid Diagram]"
                        r_head = cp.add_run(head_text + "\n")
                        set_run_fonts(r_head, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT)
                        r_head.bold = True
                        r_head.font.size = Pt(9.5)
                        r_head.font.color.rgb = RGBColor(2, 132, 199)
                        
                        r_c = cp.add_run(code_text)
                        r_c.font.name = "Consolas"
                        r_c.font.size = Pt(9.0)
                else:
                    tbl = doc.add_table(rows=1, cols=1)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    cell = tbl.cell(0, 0)
                    cell.width = Cm(usable_w)
                    tcPr = cell._tc.get_or_add_tcPr()
                    shd = parse_xml(r'<w:shd %s w:fill="0F172A"/>' % nsdecls('w'))
                    tcBorders = parse_xml(
                        r'<w:tcBorders %s>'
                        r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="334155"/>'
                        r'  <w:left w:val="single" w:sz="12" w:space="0" w:color="38BDF8"/>'
                        r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="334155"/>'
                        r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="334155"/>'
                        r'</w:tcBorders>' % nsdecls('w')
                    )
                    tcPr.append(shd)
                    tcPr.append(tcBorders)
                    
                    cp = cell.paragraphs[0]
                    cp.paragraph_format.space_before = Pt(4)
                    cp.paragraph_format.space_after = Pt(4)
                    cp.paragraph_format.line_spacing = 1.15
                    
                    r_c = cp.add_run(code_text)
                    r_c.font.name = "Consolas"
                    r_c.font.size = Pt(9.0)
                    r_c.font.color.rgb = RGBColor(248, 250, 252)
            else:
                in_code_block = True
                code_block_lang = stripped[3:].strip().lower()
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
            
        # 3. Images (![alt](path))
        img_match = re.match(r'^\s*!\[(.*?)\]\((.*?)\)\s*$', stripped)
        if img_match:
            alt_text = img_match.group(1).strip()
            img_path = img_match.group(2).strip()
            
            if not os.path.isabs(img_path):
                full_img_path = os.path.normpath(os.path.join(base_dir, img_path))
            else:
                full_img_path = img_path
                
            if os.path.isfile(full_img_path):
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.paragraph_format.space_before = Pt(6)
                p_img.paragraph_format.space_after = Pt(2)
                
                try:
                    with PILImage.open(full_img_path) as im:
                        w_px, _ = im.size
                        dpi = im.info.get('dpi', (96, 96))[0]
                        if not isinstance(dpi, (int, float)) or dpi <= 0:
                            dpi = 96
                        w_cm = (w_px / dpi) * 2.54
                        target_width = Cm(min(w_cm, usable_w - 0.5))
                except Exception:
                    target_width = Cm(usable_w - 0.5)
                    
                run_img = p_img.add_run()
                run_img.add_picture(full_img_path, width=target_width)
                
                if alt_text:
                    p_cap = doc.add_paragraph()
                    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_cap.paragraph_format.space_before = Pt(2)
                    p_cap.paragraph_format.space_after = Pt(6)
                    r_cap = p_cap.add_run(alt_text)
                    set_run_fonts(r_cap, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT)
                    r_cap.italic = True
                    r_cap.font.size = Pt(9.5)
                    r_cap.font.color.rgb = RGBColor(120, 120, 120)
            else:
                print(f"    [!] Warning: Image not found: {img_path}")
                p_err = doc.add_paragraph()
                p_err.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r_err = p_err.add_run(f"[Image not found: {img_path}]")
                r_err.font.color.rgb = RGBColor(200, 50, 50)
                r_err.italic = True
                
            i += 1
            continue

        # 4. Headings (# H1 to ###### H6)
        heading_match = re.match(r'^(#{1,6})\s+(.*)$', stripped)
        if heading_match:
            level = len(heading_match.group(1))
            heading_text = heading_match.group(2).strip()
            
            if level == 1 and is_first_h1:
                is_first_h1 = False
                is_h1_rtl = is_rtl_text(heading_text)
                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                if is_h1_rtl:
                    tbl._tbl.tblPr.append(OxmlElement('w:bidiVisual'))
                cell = tbl.cell(0, 0)
                cell.width = Cm(usable_w)
                tcPr = cell._tc.get_or_add_tcPr()
                shd = parse_xml(r'<w:shd %s w:fill="0F172A"/>' % nsdecls('w'))
                tcBorders = parse_xml(
                    r'<w:tcBorders %s>'
                    r'  <w:top w:val="single" w:sz="6" w:space="0" w:color="1E293B"/>'
                    r'  <w:left w:val="single" w:sz="6" w:space="0" w:color="1E293B"/>'
                    r'  <w:bottom w:val="single" w:sz="6" w:space="0" w:color="1E293B"/>'
                    r'  <w:right w:val="single" w:sz="6" w:space="0" w:color="1E293B"/>'
                    r'</w:tcBorders>' % nsdecls('w')
                )
                tcPr.append(shd)
                tcPr.append(tcBorders)
                
                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = Pt(6)
                cp.paragraph_format.space_after = Pt(6)
                cp.paragraph_format.line_spacing = 1.3
                apply_rtl_if_needed(cp, heading_text, align=WD_ALIGN_PARAGRAPH.RIGHT if is_h1_rtl else WD_ALIGN_PARAGRAPH.LEFT)
                
                badge_text = "سند اجرایی و فنی" if is_h1_rtl else "EXECUTIVE TECHNICAL REPORT"
                r_badge = cp.add_run(f"■  {badge_text}\n")
                r_badge.bold = True
                r_badge.font.size = Pt(8.5)
                r_badge.font.color.rgb = RGBColor(147, 197, 253)
                set_run_fonts(r_badge, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=is_h1_rtl)
                
                r_title = cp.add_run(heading_text)
                r_title.bold = True
                r_title.font.size = Pt(15.5)
                r_title.font.color.rgb = RGBColor(255, 255, 255)
                set_run_fonts(r_title, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=is_h1_rtl)
                
                i += 1
                continue
            
            p = doc.add_paragraph()
            p.paragraph_format.keep_with_next = True
            is_rtl = is_rtl_text(heading_text)
            
            sizes = {1: Pt(16), 2: Pt(13), 3: Pt(11.5), 4: Pt(11), 5: Pt(10.5), 6: Pt(10)}
            spaces_before = {1: Pt(16), 2: Pt(13), 3: Pt(10), 4: Pt(8), 5: Pt(6), 6: Pt(6)}
            spaces_after = {1: Pt(6), 2: Pt(4), 3: Pt(3), 4: Pt(2), 5: Pt(2), 6: Pt(2)}
            
            p.paragraph_format.space_before = spaces_before.get(level, Pt(8))
            p.paragraph_format.space_after = spaces_after.get(level, Pt(3))
            
            if level <= 2:
                set_paragraph_bottom_border(p._p.get_or_add_pPr(), color="999999", sz="6", space="2")
                
            if is_rtl:
                apply_rtl_if_needed(p, heading_text, align=WD_ALIGN_PARAGRAPH.RIGHT)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            add_formatted_text(p, heading_text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=sizes.get(level, Pt(11)), is_rtl=is_rtl)
            for r in p.runs:
                r.bold = True
                
            i += 1
            continue
            
        # 5. Blockquotes (> ...)
        if stripped.startswith('>'):
            bq_lines = []
            while i < n and lines[i].strip().startswith('>'):
                bq_lines.append(re.sub(r'^>\s?', '', lines[i].strip()))
                i += 1
                
            first_line = bq_lines[0].strip() if bq_lines else ""
            callout_match = re.match(r'^\[!(NOTE|INFO|WARNING|CAUTION|DANGER|TIP)\]\s*(.*)$', first_line, re.IGNORECASE)
            
            if callout_match:
                ctype = callout_match.group(1).upper()
                rest = callout_match.group(2).strip()
                body_lines = ([rest] if rest else []) + bq_lines[1:]
                
                callout_styles = {
                    'NOTE': {'bg': 'EFF6FF', 'bdr': '2563EB', 'title_en': 'NOTE', 'title_fa': 'یادداشت', 'rgb': RGBColor(37, 99, 235)},
                    'INFO': {'bg': 'EFF6FF', 'bdr': '2563EB', 'title_en': 'INFORMATION', 'title_fa': 'اطلاعیه', 'rgb': RGBColor(37, 99, 235)},
                    'WARNING': {'bg': 'FFFBEB', 'bdr': 'D97706', 'title_en': 'WARNING', 'title_fa': 'هشدار', 'rgb': RGBColor(217, 119, 6)},
                    'CAUTION': {'bg': 'FEF2F2', 'bdr': 'DC2626', 'title_en': 'CAUTION', 'title_fa': 'احتیاط', 'rgb': RGBColor(220, 38, 38)},
                    'DANGER': {'bg': 'FEF2F2', 'bdr': 'DC2626', 'title_en': 'DANGER', 'title_fa': 'خطر', 'rgb': RGBColor(220, 38, 38)},
                    'TIP': {'bg': 'F0FDF4', 'bdr': '16A34A', 'title_en': 'TIP', 'title_fa': 'نکته کاربردی', 'rgb': RGBColor(22, 163, 74)},
                }
                cfg = callout_styles.get(ctype, callout_styles['NOTE'])
                
                full_body = " ".join(body_lines)
                is_callout_rtl = is_rtl_text(full_body) if full_body else doc_is_rtl
                
                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                if is_callout_rtl:
                    tbl._tbl.tblPr.append(OxmlElement('w:bidiVisual'))
                cell = tbl.cell(0, 0)
                cell.width = Cm(usable_w)
                tcPr = cell._tc.get_or_add_tcPr()
                shd = parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), cfg['bg']))
                
                if is_callout_rtl:
                    tcBorders = parse_xml(
                        r'<w:tcBorders %s>'
                        r'  <w:top w:val="none"/>'
                        r'  <w:left w:val="none"/>'
                        r'  <w:bottom w:val="none"/>'
                        r'  <w:right w:val="single" w:sz="20" w:space="0" w:color="%s"/>'
                        r'</w:tcBorders>' % (nsdecls('w'), cfg['bdr'])
                    )
                else:
                    tcBorders = parse_xml(
                        r'<w:tcBorders %s>'
                        r'  <w:top w:val="none"/>'
                        r'  <w:left w:val="single" w:sz="20" w:space="0" w:color="%s"/>'
                        r'  <w:bottom w:val="none"/>'
                        r'  <w:right w:val="none"/>'
                        r'</w:tcBorders>' % (nsdecls('w'), cfg['bdr'])
                    )
                tcPr.append(shd)
                tcPr.append(tcBorders)
                
                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = Pt(4)
                cp.paragraph_format.space_after = Pt(3)
                cp.paragraph_format.line_spacing = 1.2
                apply_rtl_if_needed(cp, full_body, align=WD_ALIGN_PARAGRAPH.JUSTIFY if is_callout_rtl else None)
                
                title_lbl = cfg['title_fa'] if is_callout_rtl else cfg['title_en']
                r_title = cp.add_run(f"■  {title_lbl}\n")
                r_title.bold = True
                r_title.font.size = Pt(9.5)
                r_title.font.color.rgb = cfg['rgb']
                set_run_fonts(r_title, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=is_callout_rtl)
                
                add_formatted_text(cp, full_body, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(10.5), is_rtl=is_callout_rtl)
            else:
                bq_text = " ".join(bq_lines)
                is_bq_rtl = is_rtl_text(bq_text)
                
                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                if is_bq_rtl:
                    tbl._tbl.tblPr.append(OxmlElement('w:bidiVisual'))
                cell = tbl.cell(0, 0)
                cell.width = Cm(usable_w)
                tcPr = cell._tc.get_or_add_tcPr()
                shd = parse_xml(r'<w:shd %s w:fill="F8FAFC"/>' % nsdecls('w'))
                
                bdr_color = "0284C7"
                if is_bq_rtl:
                    tcBorders = parse_xml(
                        r'<w:tcBorders %s>'
                        r'  <w:top w:val="none"/>'
                        r'  <w:left w:val="none"/>'
                        r'  <w:bottom w:val="none"/>'
                        r'  <w:right w:val="single" w:sz="18" w:space="0" w:color="%s"/>'
                        r'</w:tcBorders>' % (nsdecls('w'), bdr_color)
                    )
                else:
                    tcBorders = parse_xml(
                        r'<w:tcBorders %s>'
                        r'  <w:top w:val="none"/>'
                        r'  <w:left w:val="single" w:sz="18" w:space="0" w:color="%s"/>'
                        r'  <w:bottom w:val="none"/>'
                        r'  <w:right w:val="none"/>'
                        r'</w:tcBorders>' % (nsdecls('w'), bdr_color)
                    )
                tcPr.append(shd)
                tcPr.append(tcBorders)
                
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.line_spacing = 1.2
                apply_rtl_if_needed(p, bq_text, align=WD_ALIGN_PARAGRAPH.JUSTIFY if is_bq_rtl else None)
                add_formatted_text(p, bq_text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(10.5), is_rtl=is_bq_rtl)
                for r in p.runs:
                    r.italic = True
            continue
            
        # 6. Tables (| col 1 | col 2 |)
        if stripped.startswith('|') and stripped.endswith('|'):
            table_lines = []
            while i < n and lines[i].strip().startswith('|') and lines[i].strip().endswith('|'):
                table_lines.append(lines[i].strip())
                i += 1
                
            if len(table_lines) >= 2:
                clean_rows = []
                col_aligns = []
                sep_raw = None
                for tline in table_lines:
                    if re.match(r'^\|(?:\s*:?-+:?\s*\|)+$', tline):
                        sep_raw = tline
                        continue
                    cols = [c.strip() for c in tline.strip('|').split('|')]
                    clean_rows.append(cols)
                    
                if clean_rows:
                    has_table_rtl = doc_is_rtl or any(is_rtl_text(c) for row in clean_rows for c in row)
                    if sep_raw:
                        col_aligns = parse_table_alignments(sep_raw, is_rtl=has_table_rtl)
                    num_cols = max(len(row) for row in clean_rows)
                    tbl = doc.add_table(rows=len(clean_rows), cols=num_cols)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    
                    if has_table_rtl:
                        tbl._tbl.tblPr.append(OxmlElement('w:bidiVisual'))
                    
                    col_width = Cm(usable_w / num_cols)
                    for r_idx, row_data in enumerate(clean_rows):
                        row = tbl.rows[r_idx]
                        is_header = (r_idx == 0)
                        
                        for c_idx in range(num_cols):
                            val = row_data[c_idx] if c_idx < len(row_data) else ""
                            cell = row.cells[c_idx]
                            cell.width = col_width
                            
                            tcPr = cell._tc.get_or_add_tcPr()
                            shd_color = "0F172A" if is_header else ("F8FAFC" if r_idx % 2 == 1 else "FFFFFF")
                            shd = parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), shd_color))
                            bdr_color = "334155" if is_header else "E2E8F0"
                            tcBorders = parse_xml(
                                r'<w:tcBorders %s>'
                                r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'  <w:left w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'</w:tcBorders>' % (nsdecls('w'), bdr_color, bdr_color, bdr_color, bdr_color)
                            )
                            tcPr.append(shd)
                            tcPr.append(tcBorders)
                            
                            cp = cell.paragraphs[0]
                            cp.paragraph_format.space_before = Pt(3)
                            cp.paragraph_format.space_after = Pt(3)
                            cp.paragraph_format.line_spacing = 1.15
                            is_cell_rtl = is_rtl_text(val) if val else has_table_rtl
                            
                            if is_header:
                                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            elif c_idx < len(col_aligns) and col_aligns[c_idx] == WD_ALIGN_PARAGRAPH.CENTER:
                                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            elif is_cell_rtl:
                                cp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                            elif c_idx < len(col_aligns) and col_aligns[c_idx] is not None:
                                cp.alignment = col_aligns[c_idx]
                            else:
                                cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
                                
                            if is_cell_rtl:
                                apply_rtl_if_needed(cp, val if val else "متن", align=cp.alignment)
                                
                            add_formatted_text(cp, val, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(9.5 if is_header else 10), is_rtl=is_cell_rtl)
                            if is_header:
                                for r in cp.runs:
                                    r.bold = True
                                    r.font.color.rgb = RGBColor(255, 255, 255)
            continue
            
        # 7. Task Lists (- [ ] or - [x])
        task_match = re.match(r'^(\s*)[*\-–]\s+\[([ xX])\]\s+(.*)$', line)
        if task_match:
            indent_spaces = len(task_match.group(1).expandtabs(4))
            indent_level = min(indent_spaces // 2, 5)
            checked = task_match.group(2).lower() == 'x'
            item_text = task_match.group(3).strip()
            
            p = doc.add_paragraph()
            is_rtl = is_rtl_text(item_text)
            if is_rtl:
                p.paragraph_format.right_indent = Cm(0.7 + 0.5 * indent_level)
                apply_rtl_if_needed(p, item_text, align=WD_ALIGN_PARAGRAPH.RIGHT)
            else:
                p.paragraph_format.left_indent = Cm(0.7 + 0.5 * indent_level)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            
            box_run = p.add_run("☑  " if checked else "☐  ")
            box_run.bold = True
            set_run_fonts(box_run, latin_font="Arial", cs_font=DEFAULT_CS_FONT, is_rtl=is_rtl)
            box_run.font.size = Pt(11)
            
            add_formatted_text(p, item_text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(11), is_rtl=is_rtl)
            i += 1
            continue

        # 8. Unordered Lists (* item, - item)
        list_match = re.match(r'^(\s*)[*\-–]\s+(.*)$', line)
        if list_match:
            indent_spaces = len(list_match.group(1).expandtabs(4))
            indent_level = min(indent_spaces // 2, 5)
            item_text = list_match.group(2).strip()
            
            p = doc.add_paragraph()
            is_rtl = is_rtl_text(item_text)
            if is_rtl:
                p.paragraph_format.right_indent = Cm(0.7 + 0.5 * indent_level)
                apply_rtl_if_needed(p, item_text, align=WD_ALIGN_PARAGRAPH.RIGHT)
            else:
                p.paragraph_format.left_indent = Cm(0.7 + 0.5 * indent_level)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            
            bullet_run = p.add_run("•  ")
            bullet_run.bold = True
            set_run_fonts(bullet_run, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=is_rtl)
            bullet_run.font.size = Pt(11)
            
            add_formatted_text(p, item_text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(11), is_rtl=is_rtl)
            i += 1
            continue
            
        # 9. Ordered Lists (1. item, 2. item)
        num_match = re.match(r'^(\s*)(\d+[\.\)])\s+(.*)$', line)
        if num_match:
            indent_spaces = len(num_match.group(1).expandtabs(4))
            indent_level = min(indent_spaces // 2, 5)
            num_str = num_match.group(2)
            item_text = num_match.group(3).strip()
            
            p = doc.add_paragraph()
            is_rtl = is_rtl_text(item_text)
            if is_rtl:
                p.paragraph_format.right_indent = Cm(0.7 + 0.5 * indent_level)
                apply_rtl_if_needed(p, item_text, align=WD_ALIGN_PARAGRAPH.RIGHT)
            else:
                p.paragraph_format.left_indent = Cm(0.7 + 0.5 * indent_level)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            
            num_run = p.add_run(f"{num_str} ")
            num_run.bold = True
            set_run_fonts(num_run, latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=is_rtl)
            num_run.font.size = Pt(11)
            
            add_formatted_text(p, item_text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(11), is_rtl=is_rtl)
            i += 1
            continue
            
        # 10. Regular Paragraphs
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.2
        is_rtl = is_rtl_text(stripped)
        if is_rtl:
            apply_rtl_if_needed(p, stripped, align=WD_ALIGN_PARAGRAPH.JUSTIFY)
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            
        add_formatted_text(p, stripped, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(11), is_rtl=is_rtl)
        i += 1

    doc.save(output_docx_path)
    return True

def convert_docx_to_pdf_word(docx_path, pdf_path):
    """Try converting DOCX to PDF using native Word COM automation with guaranteed resource cleanup."""
    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    
    # Check if target PDF is locked by another process (e.g. Acrobat/PDF reader)
    if os.path.exists(abs_pdf):
        try:
            with open(abs_pdf, "a"):
                pass
        except IOError:
            print(f"    [!] Destination PDF is locked by another program: {os.path.basename(abs_pdf)}")
            print("        Please close the open PDF file in your viewer and retry.")
            return False

    word = None
    doc = None
    co_initialized = False
    
    try:
        import win32com.client
        import pythoncom
        pythoncom.CoInitialize()
        co_initialized = True
        
        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        
        doc = word.Documents.Open(abs_docx, ReadOnly=True)
        doc.SaveAs(abs_pdf, FileFormat=17) # 17 = wdFormatPDF
        return True
    except Exception as e:
        print(f"    [Notice] Word COM conversion unavailable or failed: {e}. Trying browser fallback...")
        return False
    finally:
        if doc is not None:
            try:
                doc.Close(SaveChanges=0)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        if co_initialized:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

def find_headless_browser():
    """Detects headless Chromium browsers (Edge, Chrome, Brave) across standard 64-bit/32-bit paths and PATH."""
    candidates = [
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Edge\Application\msedge.exe"),
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
        r"C:\Program Files\BraveSoftware\Brave-Browser\Application\brave.exe",
        r"C:\Program Files (x86)\BraveSoftware\Brave-Browser\Application\brave.exe",
    ]
    for p in candidates:
        if os.path.isfile(p):
            return p
            
    import shutil
    for name in ("msedge", "chrome", "google-chrome", "chromium", "brave"):
        p = shutil.which(name)
        if p and os.path.isfile(p):
            return p
            
    return None

def render_mermaid_to_png(diagram_code, output_png_path):
    """
    Renders a Mermaid diagram to a clean, cropped PNG using headless Chromium.
    Returns True if rendering succeeded, False otherwise.
    """
    browser_exe = find_headless_browser()
    if not browser_exe:
        return False
        
    local_mermaid = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mermaid.min.js")
    if os.path.isfile(local_mermaid):
        script_src = "file:///" + local_mermaid.replace("\\", "/")
    else:
        script_src = "https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"
        
    abs_png = os.path.abspath(output_png_path)
    temp_html = abs_png + ".m_temp.html"
    raw_screenshot = abs_png + ".raw.png"
    
    html_content = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 24px;
    background: #ffffff;
    display: inline-block;
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, sans-serif;
  }}
  .mermaid {{
    display: inline-block;
    background: #ffffff;
    text-align: center;
  }}
  .mermaid svg {{
    max-width: none !important;
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, sans-serif !important;
  }}
</style>
<script src="{script_src}"></script>
<script>
  mermaid.initialize({{
    startOnLoad: true,
    theme: 'neutral',
    fontFamily: 'Vazirmatn, "Segoe UI", Tahoma, sans-serif',
    flowchart: {{ curve: 'basis', htmlLabels: true }},
    themeVariables: {{
      primaryColor: '#e0f2fe',
      primaryBorderColor: '#0284c7',
      primaryTextColor: '#0f172a',
      lineColor: '#475569',
      secondaryColor: '#f1f5f9',
      tertiaryColor: '#f8fafc'
    }}
  }});
</script>
</head>
<body>
<div class="mermaid">
{diagram_code}
</div>
</body>
</html>"""

    try:
        with open(temp_html, "w", encoding="utf-8") as f:
            f.write(html_content)
            
        cmd = [
            browser_exe,
            "--headless",
            "--disable-gpu",
            "--hide-scrollbars",
            "--window-size=1600,1200",
            "--allow-file-access-from-files",
            "--virtual-time-budget=2500",
            f"--screenshot={raw_screenshot}",
            temp_html
        ]
        res = subprocess.run(cmd, capture_output=True, timeout=20)
        if res.returncode == 0 and os.path.isfile(raw_screenshot):
            im = PILImage.open(raw_screenshot)
            bg = PILImage.new(im.mode, im.size, (255, 255, 255))
            diff = ImageChops.difference(im.convert("RGB"), bg)
            bbox = diff.getbbox()
            if bbox:
                pad = 16
                crop_box = (
                    max(0, bbox[0] - pad),
                    max(0, bbox[1] - pad),
                    min(im.size[0], bbox[2] + pad),
                    min(im.size[1], bbox[3] + pad)
                )
                cropped = im.crop(crop_box)
                cropped.save(abs_png)
            else:
                im.save(abs_png)
            return True
        return False
    except Exception as e:
        print(f"    [!] Mermaid PNG render notice: {e}")
        return False
    finally:
        for p in (temp_html, raw_screenshot):
            if os.path.isfile(p):
                try:
                    os.remove(p)
                except Exception:
                    pass


def _format_html_inlines(text):
    """Formats markdown inlines into rich HTML with strict bi-directional isolation and badge support."""
    if not text:
        return ""
        
    # 1. Protect existing HTML tags (e.g. <span class="badge..."> or <br>)
    protected_tags = []
    def _save_tag(m):
        idx = len(protected_tags)
        protected_tags.append(m.group(0))
        return f"___HTML_TAG_{idx}___"
        
    text = re.sub(r'</?[a-zA-Z][^>]*>', _save_tag, text)
    
    # 2. Escape standard HTML entities
    text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
    
    # 3. Inline code: `code` with strict isolation
    def _code_repl(m):
        code_body = m.group(1)
        return f'<code dir="ltr" class="ltr-isolate">{code_body}</code>'
    text = re.sub(r'`(.*?)`', _code_repl, text)
    
    # 4. Inline math: $x$
    text = re.sub(r'\$([^$]+)\$', r'<span class="math ltr-isolate" dir="ltr">\1</span>', text)
    
    # 5. Links: [text](url)
    text = re.sub(r'\[(.*?)\]\((.*?)\)', r'<a href="\2">\1</a>', text)
    
    # 6. Automatic Pill Badges: [Keyword] (not followed by '(')
    def _badge_repl(m):
        tag_text = m.group(1).strip()
        lower = tag_text.lower()
        if any(k in tag_text for k in ('اولویت اول', 'فوری', 'ضروری', 'بحرانی', 'خطر')) or any(k in lower for k in ('high', 'urgent', 'danger', 'critical', 'p0', 'p1')):
            bcls = "badge badge-danger"
        elif any(k in tag_text for k in ('تکمیل', 'انجام شده', 'پیشنهادی', 'موفق', 'تایید')) or any(k in lower for k in ('done', 'success', 'recommended', 'ok', 'resolved')):
            bcls = "badge badge-success"
        elif any(k in tag_text for k in ('مهم', 'هشدار', 'اولویت دوم', 'متوسط')) or any(k in lower for k in ('warning', 'medium', 'caution', 'p2')):
            bcls = "badge badge-warning"
        elif any(k in tag_text for k in ('اطلاعیه', 'جدید', 'در حال انجام', 'بررسی')) or any(k in lower for k in ('info', 'new', 'in progress', 'active', 'note', 'primary')):
            bcls = "badge badge-blue"
        else:
            bcls = "badge badge-neutral"
        tdir = 'dir="rtl"' if is_rtl_text(tag_text) else 'dir="ltr"'
        return f'<span class="{bcls}" {tdir}>{tag_text}</span>'
        
    text = re.sub(r'\[([^\]\(\)\n]{2,30})\](?!\()', _badge_repl, text)
    
    # 7. Text formatting: bold, italic, strikethrough
    text = re.sub(r'\*\*\*(.*?)\*\*\*', r'<strong><em>\1</em></strong>', text)
    text = re.sub(r'___(.*?)___', r'<strong><em>\1</em></strong>', text)
    text = re.sub(r'\*\*(.*?)\*\*', r'<strong>\1</strong>', text)
    text = re.sub(r'__(.*?)__', r'<strong>\1</strong>', text)
    text = re.sub(r'\*(.*?)\*', r'<em>\1</em>', text)
    text = re.sub(r'_(.*?)_', r'<em>\1</em>', text)
    text = re.sub(r'~~(.*?)~~', r'<del>\1</del>', text)
    
    # 8. Isolated Latin terms inside parentheses in Persian text (prevents parentheses flipping)
    text = re.sub(r'\(([A-Za-z0-9_\-\.]{2,30})\)', r'(<span class="ltr-isolate" dir="ltr">\1</span>)', text)
    
    # 9. Restore protected HTML tags
    for idx, orig_tag in enumerate(protected_tags):
        text = text.replace(f"___HTML_TAG_{idx}___", orig_tag)
        
    return text

def _render_html_table(table_lines):
    """Parses markdown table into an executive HTML table with alignment, zebra striping and dark navy header."""
    rows = []
    alignments = []
    for l in table_lines:
        if re.match(r'^\|(?:\s*:?-+:?\s*\|)+$', l):
            parts = [c.strip() for c in l.strip('|').split('|')]
            alignments = []
            for p in parts:
                has_l = p.startswith(':')
                has_r = p.endswith(':')
                if has_l and has_r:
                    alignments.append('center')
                elif has_r:
                    alignments.append('right')
                elif has_l:
                    alignments.append('left')
                else:
                    alignments.append(None)
            continue
            
        cols = [c.strip() for c in l.strip('|').split('|')]
        rows.append(cols)
        
    if not rows:
        return ""
        
    has_rtl = any(is_rtl_text(c) for r in rows for c in r)
    dir_attr = 'dir="rtl"' if has_rtl else 'dir="ltr"'
    
    html = [f'<div class="table-wrap" {dir_attr}><table {dir_attr}>']
    for idx, r in enumerate(rows):
        tag = "th" if idx == 0 else "td"
        if idx == 0:
            html.append("<thead><tr>")
        elif idx == 1:
            html.append("<tbody><tr>")
        else:
            html.append("<tr>")
            
        for c_idx, cell in enumerate(r):
            is_c_rtl = is_rtl_text(cell) if cell else has_rtl
            align = None
            if idx == 0:
                align = 'center'
            elif c_idx < len(alignments) and alignments[c_idx] == 'center':
                align = 'center'
            elif is_c_rtl:
                align = 'right'
            elif c_idx < len(alignments) and alignments[c_idx]:
                align = alignments[c_idx]
            
            style_parts = []
            if align:
                style_parts.append(f"text-align: {align};")
                
            style_attr = f' style="{" ".join(style_parts)}"' if style_parts else ""
            cell_dir = ' dir="rtl"' if is_c_rtl else ' dir="ltr"'
            html.append(f'<{tag}{style_attr}{cell_dir}>{_format_html_inlines(cell)}</{tag}>')
            
        html.append("</tr>")
        if idx == 0:
            html.append("</thead>")
            
    if len(rows) > 1:
        html.append("</tbody>")
    html.append("</table></div>")
    return "".join(html)

def _render_callout_or_blockquote(bq_lines):
    """Renders GitHub-style callout boxes or formal styled blockquotes."""
    if not bq_lines:
        return ""
    
    first_line = bq_lines[0].strip()
    callout_match = re.match(r'^\[!(NOTE|INFO|WARNING|CAUTION|DANGER|TIP)\]\s*(.*)$', first_line, re.IGNORECASE)
    
    if callout_match:
        ctype = callout_match.group(1).upper()
        rest = callout_match.group(2).strip()
        body_lines = ([rest] if rest else []) + bq_lines[1:]
        
        type_map = {
            'NOTE': ('note', 'ℹ️', 'یادداشت', 'Note'),
            'INFO': ('note', 'ℹ️', 'اطلاعیه', 'Information'),
            'WARNING': ('warning', '⚠️', 'هشدار', 'Warning'),
            'CAUTION': ('danger', '🛑', 'احتیاط', 'Caution'),
            'DANGER': ('danger', '🛑', 'خطر', 'Danger'),
            'TIP': ('tip', '💡', 'نکته کاربردی', 'Tip'),
        }
        type_class, icon, title_fa, title_en = type_map.get(ctype, ('note', 'ℹ️', 'یادداشت', 'Note'))
        
        full_body_text = " ".join(body_lines)
        is_rtl = is_rtl_text(full_body_text) if full_body_text else True
        title = title_fa if is_rtl else title_en
        dir_attr = 'dir="rtl"' if is_rtl else 'dir="ltr"'
        
        content_html = "".join(f"<p>{_format_html_inlines(l)}</p>" for l in body_lines if l.strip())
        
        return f"""<div class="callout callout-{type_class}" {dir_attr}>
  <div class="callout-header">
    <span class="callout-icon">{icon}</span>
    <strong class="callout-title">{title}</strong>
  </div>
  <div class="callout-body">
    {content_html}
  </div>
</div>"""
    else:
        full_body_text = " ".join(bq_lines)
        is_rtl = is_rtl_text(full_body_text)
        dir_attr = 'dir="rtl"' if is_rtl else 'dir="ltr"'
        content_html = "".join(f"<p>{_format_html_inlines(l)}</p>" for l in bq_lines if l.strip())
        return f'<blockquote class="formal-quote" {dir_attr}>{content_html}</blockquote>'

def _render_executive_card(h1_text):
    """Renders the primary document H1 heading as an executive card with gradient and metadata."""
    clean_h1 = re.sub(r'^[:\s\-]+', '', h1_text).strip()
    is_rtl = is_rtl_text(clean_h1)
    dir_attr = 'dir="rtl"' if is_rtl else 'dir="ltr"'
    badge_text = "گزارش و مستندات رسمی" if is_rtl else "Executive Documentation"
    engine_text = "سامانه تبدیل هوشمند اسناد" if is_rtl else "md_Converter Engine"
    sub_text = "نسخه بهینه‌شده وکتور PDF" if is_rtl else "Modern Graphic Edition"
    
    return f"""<header class="executive-card" {dir_attr}>
  <div class="executive-badge">{badge_text}</div>
  <h1 class="executive-title">{_format_html_inlines(clean_h1)}</h1>
  <div class="executive-footer">
    <span class="executive-meta">{engine_text}</span>
    <span class="executive-meta">{sub_text}</span>
  </div>
</header>"""

def convert_md_to_pdf_edge(md_content, pdf_path, base_dir=".", target_preset="mobile"):
    """
    Renders high-fidelity vector PDF from Markdown using Edge/Chrome headless.
    Includes Vazirmatn Persian typography, executive card, GitHub callouts, and device presets.
    """
    browser_exe = find_headless_browser()
    if not browser_exe:
        print("    [!] No supported Chromium browser (Edge/Chrome/Brave) found for graphic PDF rendering.")
        return False

    abs_pdf = os.path.abspath(pdf_path)
    if os.path.exists(abs_pdf):
        try:
            with open(abs_pdf, "a"):
                pass
        except IOError:
            print(f"    [!] Destination PDF is locked by another program: {os.path.basename(abs_pdf)}")
            print("        Please close the open PDF file in your viewer and retry.")
            return False

    # Configure device preset (@page and font size)
    if target_preset == "a4":
        page_css = "@page { size: A4 portrait; margin: 18mm 20mm; }"
        base_font_size = "10.5pt"
    else:  # mobile/tablet friendly (default)
        page_css = "@page { size: 155mm 235mm; margin: 10mm 11mm 11mm 11mm; }"
        base_font_size = "11pt"

    lines = md_content.splitlines()
    i = 0
    n = len(lines)
    html_body = []
    h1_encountered = False
    has_mermaid = False

    while i < n:
        line = lines[i]
        stripped = line.strip()
        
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
            
        # 1. Code block fence (supports standard code and Mermaid diagrams)
        if stripped.startswith('```'):
            fence_lang = stripped[3:].strip().lower()
            code_lines = []
            i += 1
            while i < n and not lines[i].strip().startswith('```'):
                code_lines.append(lines[i])
                i += 1
            if i < n:
                i += 1
                
            if fence_lang == 'mermaid':
                has_mermaid = True
                diagram_code = "\n".join(code_lines).strip()
                html_body.append(f'<div class="mermaid-wrap"><pre class="mermaid">\n{diagram_code}\n</pre></div>')
            else:
                code_text = "\n".join(code_lines).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                html_body.append(f"<pre><code>{code_text}</code></pre>")
            continue
            
        # 2. Horizontal rule
        if re.match(r'^(?:---|\*\*\*|___)\s*$', stripped):
            html_body.append("<hr />")
            i += 1
            continue
            
        # 3. Images (![alt](path))
        img_match = re.match(r'^\s*!\[(.*?)\]\((.*?)\)\s*$', stripped)
        if img_match:
            alt_text = img_match.group(1).strip()
            img_path = img_match.group(2).strip()
            if not os.path.isabs(img_path):
                full_img_path = os.path.normpath(os.path.join(base_dir, img_path))
            else:
                full_img_path = img_path
                
            file_url = "file:///" + full_img_path.replace("\\", "/")
            caption_html = f'<figcaption class="img-caption">{_format_html_inlines(alt_text)}</figcaption>' if alt_text else ''
            html_body.append(f'<figure class="img-container"><img src="{file_url}" alt="{alt_text}" />{caption_html}</figure>')
            i += 1
            continue
            
        # 4. Tables (| ... |)
        if stripped.startswith('|') and stripped.endswith('|'):
            table_lines = []
            while i < n and lines[i].strip().startswith('|') and lines[i].strip().endswith('|'):
                table_lines.append(lines[i].strip())
                i += 1
            html_body.append(_render_html_table(table_lines))
            continue
            
        # 5. Blockquotes and GitHub Callouts (> ...)
        if stripped.startswith('>'):
            bq_lines = []
            while i < n and lines[i].strip().startswith('>'):
                bq_lines.append(re.sub(r'^>\s?', '', lines[i].strip()))
                i += 1
            html_body.append(_render_callout_or_blockquote(bq_lines))
            continue
            
        # 6. Headings (# H1 to ###### H6)
        heading_match = re.match(r'^(#{1,6})\s+(.*)$', stripped)
        if heading_match:
            level = len(heading_match.group(1))
            heading_text = heading_match.group(2).strip()
            dir_attr = 'dir="rtl"' if is_rtl_text(heading_text) else 'dir="ltr"'
            
            if level == 1:
                if not h1_encountered:
                    html_body.append(_render_executive_card(heading_text))
                    h1_encountered = True
                else:
                    html_body.append(f'<div class="section-h1-container" {dir_attr}><h1 class="section-h1">{_format_html_inlines(heading_text)}</h1></div>')
            else:
                html_body.append(f'<h{level} {dir_attr}>{_format_html_inlines(heading_text)}</h{level}>')
            i += 1
            continue
            
        # 7. Task Lists
        task_match = re.match(r'^[*\-–]\s+\[([ xX])\]\s+(.*)$', stripped)
        if task_match:
            task_items = []
            while i < n:
                s = lines[i].strip()
                tm = re.match(r'^[*\-–]\s+\[([ xX])\]\s+(.*)$', s)
                if not tm:
                    break
                is_checked = tm.group(1).lower() == 'x'
                ttext = tm.group(2).strip()
                tdir = 'dir="rtl"' if is_rtl_text(ttext) else 'dir="ltr"'
                chk_cls = "task-checkbox checked" if is_checked else "task-checkbox"
                chk_mark = "✓" if is_checked else ""
                task_items.append(f'<div class="task-item" {tdir}><span class="{chk_cls}">{chk_mark}</span><span>{_format_html_inlines(ttext)}</span></div>')
                i += 1
            html_body.append(f'<div class="task-list">{"".join(task_items)}</div>')
            continue
            
        # 8. Lists (Unordered & Ordered)
        if stripped.startswith('- ') or stripped.startswith('* '):
            ul_items = []
            while i < n:
                s = lines[i].strip()
                if not (s.startswith('- ') or s.startswith('* ')) or re.match(r'^[*\-–]\s+\[[ xX]\]', s):
                    break
                item_text = s[2:].strip()
                ldir = 'dir="rtl"' if is_rtl_text(item_text) else 'dir="ltr"'
                ul_items.append(f'<li {ldir}>{_format_html_inlines(item_text)}</li>')
                i += 1
            html_body.append(f'<ul>{"".join(ul_items)}</ul>')
            continue
            
        if re.match(r'^\d+\.\s+', stripped):
            ol_items = []
            while i < n:
                s = lines[i].strip()
                m = re.match(r'^\d+\.\s+(.*)$', s)
                if not m:
                    break
                item_text = m.group(1).strip()
                ldir = 'dir="rtl"' if is_rtl_text(item_text) else 'dir="ltr"'
                ol_items.append(f'<li {ldir}>{_format_html_inlines(item_text)}</li>')
                i += 1
            html_body.append(f'<ol>{"".join(ol_items)}</ol>')
            continue
            
        # 9. Standard Paragraph
        dir_attr = 'dir="rtl"' if is_rtl_text(stripped) else 'dir="ltr"'
        html_body.append(f'<p {dir_attr}>{_format_html_inlines(stripped)}</p>')
        i += 1

    doc_is_rtl = is_rtl_text(md_content)
    doc_dir = "rtl" if doc_is_rtl else "ltr"
    doc_lang = "fa" if doc_is_rtl else "en"

    mermaid_script = ""
    if has_mermaid:
        local_mermaid = os.path.join(os.path.dirname(os.path.abspath(__file__)), "mermaid.min.js")
        if os.path.isfile(local_mermaid):
            script_src = "file:///" + local_mermaid.replace("\\", "/")
        else:
            script_src = "https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"
            
        mermaid_script = f"""<script src="{script_src}"></script>
<script>
  mermaid.initialize({{
    startOnLoad: true,
    theme: 'neutral',
    fontFamily: 'Vazirmatn, "Segoe UI", Tahoma, sans-serif',
    flowchart: {{ curve: 'basis', htmlLabels: true }},
    themeVariables: {{
      primaryColor: '#e0f2fe',
      primaryBorderColor: '#0284c7',
      primaryTextColor: '#0f172a',
      lineColor: '#475569',
      secondaryColor: '#f1f5f9',
      tertiaryColor: '#f8fafc'
    }}
  }});
</script>"""

    full_html = f"""<!DOCTYPE html>
<html dir="{doc_dir}" lang="{doc_lang}">
<head>
<meta charset="UTF-8">
<title>md_Converter Document</title>
<style>
  @import url('https://fonts.googleapis.com/css2?family=Vazirmatn:wght@300;400;500;600;700;800&display=swap');
  
  {page_css}
  
  :root {{
    --base-font-size: {base_font_size};
    --line-height: 1.8;
  }}
  
  * {{
    box-sizing: border-box;
    -webkit-print-color-adjust: exact !important;
    print-color-adjust: exact !important;
  }}
  
  body {{
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, Arial, sans-serif;
    font-size: var(--base-font-size);
    line-height: var(--line-height);
    color: #1e293b;
    background-color: #ffffff;
    margin: 0;
    padding: 0;
    text-rendering: optimizeLegibility;
  }}
  
  /* Executive Card */
  .executive-card {{
    background: linear-gradient(135deg, #0f172a 0%, #1e3a8a 100%);
    color: #ffffff;
    border-radius: 12px;
    padding: 22px 24px;
    margin: 0 0 22px 0;
    box-shadow: 0 4px 14px rgba(15, 23, 42, 0.15);
    page-break-inside: avoid;
  }}
  [dir="rtl"] .executive-card {{ text-align: right; }}
  [dir="ltr"] .executive-card {{ text-align: left; }}
  .executive-badge {{
    display: inline-block;
    background: rgba(255, 255, 255, 0.16);
    color: #93c5fd;
    border: 1px solid rgba(147, 197, 253, 0.35);
    padding: 3px 12px;
    border-radius: 9999px;
    font-size: 8.5pt;
    font-weight: 600;
    margin-bottom: 12px;
    letter-spacing: 0.3px;
  }}
  .executive-title {{
    color: #ffffff !important;
    font-size: 16.5pt !important;
    font-weight: 800 !important;
    margin: 0 0 14px 0 !important;
    padding: 0 !important;
    border: none !important;
    line-height: 1.45 !important;
  }}
  .executive-footer {{
    border-top: 1px solid rgba(255, 255, 255, 0.18);
    padding-top: 10px;
    margin-top: 6px;
    display: flex;
    justify-content: space-between;
    align-items: center;
    font-size: 8.5pt;
    color: #cbd5e1;
  }}
  .executive-meta {{ opacity: 0.9; }}
  
  /* Headings */
  .section-h1 {{
    font-size: 15pt;
    color: #0f172a;
    font-weight: 800;
    border-bottom: 2.5px solid #2563eb;
    padding-bottom: 6px;
    margin-top: 24px;
    margin-bottom: 12px;
    page-break-after: avoid;
  }}
  h2 {{
    background-color: #f8fafc;
    color: #0f172a;
    font-size: 12.5pt;
    font-weight: 700;
    padding: 8px 12px;
    margin-top: 20px;
    margin-bottom: 10px;
    border-radius: 4px;
    page-break-after: avoid;
    line-height: 1.5;
  }}
  [dir="rtl"] h2, h2[dir="rtl"] {{
    border-right: 4.5px solid #2563eb;
    text-align: right;
  }}
  [dir="ltr"] h2, h2[dir="ltr"] {{
    border-left: 4.5px solid #2563eb;
    text-align: left;
  }}
  h3 {{
    color: #1e3a8a;
    font-size: 11.5pt;
    font-weight: 700;
    margin-top: 16px;
    margin-bottom: 6px;
    page-break-after: avoid;
    line-height: 1.5;
  }}
  [dir="rtl"] h3, h3[dir="rtl"] {{ text-align: right; }}
  [dir="ltr"] h3, h3[dir="ltr"] {{ text-align: left; }}
  h4, h5, h6 {{
    color: #334155;
    font-size: 10.5pt;
    font-weight: 600;
    margin-top: 12px;
    margin-bottom: 4px;
    page-break-after: avoid;
  }}
  
  /* Paragraphs & Typography */
  p {{
    margin: 0 0 8px 0;
    text-align: justify;
  }}
  [dir="rtl"] p {{ text-align: justify; direction: rtl; }}
  [dir="ltr"] p {{ text-align: left; direction: ltr; }}
  
  /* Callouts & Blockquotes */
  .callout {{
    border-radius: 8px;
    margin: 16px 0;
    padding: 12px 16px;
    page-break-inside: avoid;
    box-shadow: 0 1px 3px rgba(0, 0, 0, 0.05);
  }}
  [dir="rtl"] .callout, .callout[dir="rtl"] {{
    border-right: 4.5px solid;
    text-align: right;
  }}
  [dir="ltr"] .callout, .callout[dir="ltr"] {{
    border-left: 4.5px solid;
    text-align: left;
  }}
  .callout-note {{
    background-color: #eff6ff;
    border-color: #2563eb;
    color: #1e3a8a;
  }}
  .callout-warning {{
    background-color: #fffbeb;
    border-color: #d97706;
    color: #78350f;
  }}
  .callout-danger {{
    background-color: #fef2f2;
    border-color: #dc2626;
    color: #7f1d1d;
  }}
  .callout-tip {{
    background-color: #f0fdf4;
    border-color: #16a34a;
    color: #14532d;
  }}
  .callout-header {{
    display: flex;
    align-items: center;
    gap: 8px;
    font-weight: 700;
    margin-bottom: 6px;
    font-size: 10pt;
  }}
  .callout-title {{
    font-size: 10pt;
    font-weight: 700;
  }}
  .callout-body {{
    font-size: 9.5pt;
    line-height: 1.7;
  }}
  .callout-body p {{
    margin: 4px 0;
  }}
  blockquote.formal-quote {{
    background-color: #f8fafc;
    border-radius: 6px;
    margin: 14px 0;
    padding: 10px 16px;
    color: #334155;
    page-break-inside: avoid;
  }}
  [dir="rtl"] blockquote.formal-quote {{
    border-right: 4px solid #64748b;
    text-align: right;
  }}
  [dir="ltr"] blockquote.formal-quote {{
    border-left: 4px solid #64748b;
    text-align: left;
  }}
  blockquote.formal-quote p {{
    margin: 4px 0;
    font-style: italic;
  }}
  
  /* Tables */
  .table-wrap {{
    width: 100%;
    margin: 16px 0;
    border-radius: 8px;
    overflow: hidden;
    border: 1px solid #cbd5e1;
    page-break-inside: avoid;
  }}
  table {{
    width: 100%;
    border-collapse: collapse;
    font-size: 9pt;
    background-color: #ffffff;
  }}
  th, td {{
    padding: 7px 10px;
    border-bottom: 1px solid #e2e8f0;
    border-left: 1px solid #f1f5f9;
    border-right: 1px solid #f1f5f9;
    vertical-align: middle;
    line-height: 1.5;
  }}
  th {{
    background-color: #1e293b;
    color: #ffffff;
    font-weight: 700;
    font-size: 9pt;
    border: none;
    letter-spacing: 0.2px;
  }}
  tbody tr:nth-child(even) {{
    background-color: #f8fafc;
  }}
  tbody tr:hover {{
    background-color: #f1f5f9;
  }}
  
  /* Badges & Tags */
  .badge {{
    display: inline-block;
    font-size: 8pt;
    font-weight: 600;
    padding: 2px 8px;
    border-radius: 9999px;
    margin: 0 2px;
    vertical-align: middle;
    white-space: nowrap;
    line-height: 1.4;
  }}
  .badge-blue, .badge-info {{ background-color: #dbeafe; color: #1e40af; border: 1px solid #bfdbfe; }}
  .badge-green, .badge-success {{ background-color: #dcfce7; color: #166534; border: 1px solid #bbf7d0; }}
  .badge-amber, .badge-warning {{ background-color: #fef3c7; color: #92400e; border: 1px solid #fde68a; }}
  .badge-red, .badge-danger {{ background-color: #fee2e2; color: #991b1b; border: 1px solid #fecaca; }}
  .badge-neutral {{ background-color: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }}
  
  /* Lists & Task Lists */
  ul, ol {{
    margin: 6px 0 10px 0;
    padding-right: 22px;
    padding-left: 22px;
    line-height: 1.7;
  }}
  li {{
    margin-bottom: 4px;
  }}
  .task-list {{
    margin: 10px 0;
  }}
  .task-item {{
    display: flex;
    align-items: center;
    gap: 8px;
    margin: 5px 0;
    font-size: 10pt;
  }}
  .task-checkbox {{
    display: inline-flex;
    align-items: center;
    justify-content: center;
    width: 15px;
    height: 15px;
    border: 1.5px solid #64748b;
    border-radius: 3.5px;
    font-size: 10px;
    line-height: 1;
    flex-shrink: 0;
  }}
  .task-checkbox.checked {{
    background-color: #2563eb;
    border-color: #2563eb;
    color: #ffffff;
    font-weight: bold;
  }}
  
  /* Global Scrollbar Suppression for PDF Print */
  *::-webkit-scrollbar,
  ::-webkit-scrollbar {{
    display: none !important;
    width: 0 !important;
    height: 0 !important;
    background: transparent !important;
  }}

  /* Code Blocks & Inline Code */
  pre {{
    background: #0f172a;
    color: #f8fafc;
    padding: 12px 14px;
    border-radius: 8px;
    font-family: 'Consolas', 'Cascadia Code', monospace;
    font-size: 8.5pt;
    line-height: 1.5;
    white-space: pre-wrap;
    word-break: break-word;
    word-wrap: break-word;
    overflow: hidden;
    direction: ltr !important;
    text-align: left !important;
    unicode-bidi: isolate !important;
    margin: 12px 0;
    border: 1px solid #334155;
    page-break-inside: avoid;
  }}
  pre code {{
    background: transparent !important;
    color: inherit !important;
    padding: 0 !important;
    border: none !important;
    font-size: inherit !important;
    display: block;
    white-space: pre-wrap;
    word-break: break-word;
  }}
  code {{
    font-family: 'Consolas', 'Cascadia Code', monospace;
    background-color: #f1f5f9;
    color: #b91c1c;
    padding: 1px 5px;
    border-radius: 4px;
    border: 1px solid #e2e8f0;
    font-size: 0.88em;
    direction: ltr !important;
    unicode-bidi: isolate !important;
    display: inline-block;
  }}
  .ltr-isolate {{
    direction: ltr !important;
    unicode-bidi: isolate !important;
    display: inline-block;
  }}
  .math {{
    font-family: 'Cambria Math', serif;
    font-style: italic;
    direction: ltr !important;
    unicode-bidi: isolate !important;
  }}
  
  /* Images & Rules */
  hr {{
    border: none;
    border-top: 1px solid #e2e8f0;
    margin: 18px 0;
  }}
  img {{
    max-width: 100%;
    height: auto;
    border-radius: 6px;
    display: block;
    margin: 10px auto;
  }}
  .img-container {{
    margin: 12px 0;
    text-align: center;
    page-break-inside: avoid;
  }}
  .img-caption {{
    text-align: center;
    font-size: 8.5pt;
    color: #64748b;
    font-style: italic;
    margin-top: 4px;
  }}
  a {{
    color: #2563eb;
    text-decoration: underline;
  }}
  
  /* Mermaid Diagram Container */
  .mermaid-wrap {{
    display: flex;
    justify-content: center;
    align-items: center;
    background-color: #ffffff;
    border: 1px solid #e2e8f0;
    border-radius: 10px;
    padding: 16px 14px;
    margin: 18px 0;
    page-break-inside: avoid;
    overflow: hidden;
    box-shadow: 0 1px 3px rgba(15, 23, 42, 0.05);
  }}
  .mermaid {{
    text-align: center;
    direction: ltr !important;
    unicode-bidi: isolate !important;
    margin: 0;
    padding: 0;
    background: transparent !important;
    border: none !important;
    font-family: inherit;
    width: 100%;
  }}
  .mermaid svg {{
    max-width: 100% !important;
    height: auto !important;
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, sans-serif !important;
  }}
</style>
</head>
<body>
{''.join(html_body)}
{mermaid_script}
</body>
</html>"""

    temp_html = abs_pdf + ".temp.html"
    try:
        with open(temp_html, "w", encoding="utf-8") as f:
            f.write(full_html)
            
        cmd = [
            browser_exe,
            "--headless",
            "--disable-gpu",
            "--allow-file-access-from-files",
            "--no-pdf-header-footer",
            "--run-all-compositor-stages-before-draw",
            "--virtual-time-budget=2000",
            f"--print-to-pdf={abs_pdf}",
            temp_html
        ]
        res = subprocess.run(cmd, capture_output=True, timeout=30)
        return res.returncode == 0 and os.path.exists(abs_pdf)
    except Exception as e:
        print(f"    [!] Headless browser PDF rendering error: {e}")
        return False
    finally:
        if os.path.exists(temp_html):
            try:
                os.remove(temp_html)
            except Exception:
                pass

def convert_markdown_file(input_file, engine="graphic", target="mobile", export_docx=True, export_pdf=True):
    """
    Converts a single markdown file to DOCX and/or vector PDF.
    Keeps DOCX intact and uses the specified PDF engine ('graphic' or 'word') with graceful fallback.
    """
    if not export_docx and not export_pdf:
        print(f"[md_Converter] No output formats selected for {os.path.basename(input_file)}.")
        return None, None

    input_file = os.path.abspath(input_file)
    if not os.path.exists(input_file):
        print(f"[ERROR] File not found: {input_file}")
        return None, None
        
    base_name = os.path.splitext(input_file)[0]
    out_docx = base_name + ".docx"
    out_pdf = base_name + ".pdf"
    
    print(f"\n[md_Converter] Processing: {os.path.basename(input_file)}")
    formats_str = "+".join(filter(None, ["DOCX" if export_docx else None, "PDF" if export_pdf else None]))
    print(f"               Engine: {engine.upper()} | Preset: {target.upper()} | Outputs: {formats_str}")
    
    with open(input_file, "r", encoding="utf-8", errors="ignore") as f:
        md_text = f.read()
        
    docx_generated = False
    temp_docx_created = False

    # 1. Generate DOCX if requested or if Word COM needs it
    need_docx_for_conversion = export_docx or (export_pdf and engine == "word")
    
    if need_docx_for_conversion:
        print(f" -> Generating DOCX: {os.path.basename(out_docx)}...")
        parse_markdown_to_docx(md_text, out_docx, target=target)
        docx_generated = True
        if not export_docx:
            temp_docx_created = True
        else:
            print("    [OK] DOCX generated successfully.")
            
    # 2. Generate PDF if requested
    pdf_ok = False
    if export_pdf:
        print(f" -> Generating PDF: {os.path.basename(out_pdf)}...")
        
        if engine == "graphic":
            pdf_ok = convert_md_to_pdf_edge(md_text, out_pdf, base_dir=os.path.dirname(input_file), target_preset=target)
            if not pdf_ok:
                print("    [Notice] Graphic engine unavailable or failed. Attempting Word COM fallback...")
                if not docx_generated:
                    parse_markdown_to_docx(md_text, out_docx, target=target)
                    docx_generated = True
                    if not export_docx:
                        temp_docx_created = True
                pdf_ok = convert_docx_to_pdf_word(out_docx, out_pdf)
        else:
            pdf_ok = convert_docx_to_pdf_word(out_docx, out_pdf)
            if not pdf_ok:
                print("    [Notice] Word COM unavailable or failed. Attempting Graphic engine fallback...")
                pdf_ok = convert_md_to_pdf_edge(md_text, out_pdf, base_dir=os.path.dirname(input_file), target_preset=target)
                
        if pdf_ok:
            print("    [OK] PDF generated successfully.")
        else:
            print("    [!] Could not generate PDF automatically. You can export PDF directly from Word.")

    # Cleanup temporary DOCX if user did not request DOCX output
    if temp_docx_created and os.path.exists(out_docx):
        try:
            os.remove(out_docx)
        except Exception:
            pass

    final_docx = out_docx if (export_docx and docx_generated and os.path.exists(out_docx)) else None
    final_pdf = out_pdf if (export_pdf and pdf_ok and os.path.exists(out_pdf)) else None
    return final_docx, final_pdf

def parse_cli_args(argv):
    """
    Parses CLI flags (--engine, --target, --gui, export options) and collects file paths.
    Returns: (engine, target, files, is_gui, export_docx, export_pdf) or (None, None, None, False, False, False) on help.
    """
    engine = "graphic"
    target = "mobile"
    export_docx = True
    export_pdf = True
    files = []
    is_gui = False
    
    i = 1
    while i < len(argv):
        arg = argv[i].strip().strip('"').strip("'")
        if not arg:
            i += 1
            continue
            
        if arg in ('-h', '--help', '/?'):
            return None, None, None, False, False, False
            
        if arg == '--gui':
            is_gui = True
        elif arg.startswith('--target='):
            val = arg.split('=', 1)[1].strip().lower()
            if val in ('mobile', 'a4'):
                target = val
        elif arg == '--target' and i + 1 < len(argv):
            val = argv[i + 1].strip().lower()
            if val in ('mobile', 'a4'):
                target = val
                i += 1
        elif arg.startswith('--engine='):
            val = arg.split('=', 1)[1].strip().lower()
            if val in ('graphic', 'word'):
                engine = val
        elif arg == '--engine' and i + 1 < len(argv):
            val = argv[i + 1].strip().lower()
            if val in ('graphic', 'word'):
                engine = val
                i += 1
        elif arg in ('--docx-only', '--only-docx'):
            export_docx = True
            export_pdf = False
        elif arg in ('--pdf-only', '--only-pdf'):
            export_pdf = True
            export_docx = False
        elif arg in ('--no-docx', '--without-docx'):
            export_docx = False
        elif arg in ('--no-pdf', '--without-pdf'):
            export_pdf = False
        elif os.path.isfile(arg):
            files.append(os.path.abspath(arg))
        else:
            if not arg.startswith('--'):
                print(f"[Warning] File not found or ignored: {arg}")
        i += 1
        
    return engine, target, files, is_gui, export_docx, export_pdf

def show_conversion_dialog(initial_files=None):
    """
    Interactive modal dialog.
    Allows user to select Output Formats, PDF Theme and Page Format, then start conversion.
    If initial_files is provided, displays the target file and button says 'شروع تبدیل'.
    """
    current_files = [os.path.abspath(f) for f in initial_files] if initial_files else []
    selected_options = {
        'engine': 'graphic',
        'target': 'mobile',
        'export_docx': True,
        'export_pdf': True,
        'files': []
    }
    
    root = tk.Tk()
    root.title("md_Converter — تنظیمات تبدیل مارک‌دان")
    root.resizable(False, False)
    root.attributes('-topmost', True)
    
    bg_color = "#f8fafc"
    text_color = "#0f172a"
    accent_blue = "#2563eb"
    
    root.configure(bg=bg_color)
    
    font_title = ("Segoe UI", 12, "bold")
    font_bold = ("Segoe UI", 10, "bold")
    font_normal = ("Segoe UI", 9)
    font_desc = ("Segoe UI", 8)
    
    # Header Banner
    header_frame = tk.Frame(root, bg="#0f172a", padx=16, pady=12)
    header_frame.pack(fill="x")
    
    lbl_title = tk.Label(
        header_frame,
        text="md_Converter — تبدیل مارک‌دان به Word و PDF",
        font=font_title,
        fg="#ffffff",
        bg="#0f172a"
    )
    lbl_title.pack(anchor="w")
    
    lbl_subtitle = tk.Label(
        header_frame,
        text="موتور گرافیکی مدرن، وب تایپوگرافی فارسی و بهینه‌سازی موبایل/تبلت",
        font=font_desc,
        fg="#94a3b8",
        bg="#0f172a"
    )
    lbl_subtitle.pack(anchor="w", pady=(2, 0))
    
    # Content Frame
    content_frame = tk.Frame(root, bg=bg_color, padx=16, pady=12)
    content_frame.pack(fill="both", expand=True)

    # Selected File Preview Card
    file_card = tk.Frame(content_frame, bg="#ffffff", highlightbackground="#cbd5e1", highlightthickness=1, padx=12, pady=10)
    file_card.pack(fill="x", pady=(0, 10))

    file_tag_row = tk.Frame(file_card, bg="#ffffff")
    file_tag_row.pack(fill="x")

    lbl_file_tag = tk.Label(
        file_tag_row,
        text="فایل هدف:",
        font=font_bold,
        fg="#475569",
        bg="#ffffff"
    )
    lbl_file_tag.pack(side="left")

    def format_display_name(file_list):
        if not file_list:
            return "هیچ فایلی انتخاب نشده است."
        if len(file_list) == 1:
            return os.path.basename(file_list[0])
        return f"{len(file_list)} فایل مارک‌دان انتخاب شده"

    lbl_file_name = tk.Label(
        file_card,
        text=format_display_name(current_files),
        font=("Segoe UI", 9, "bold" if current_files else "normal"),
        fg="#1e40af" if current_files else "#94a3b8",
        bg="#ffffff",
        wraplength=440,
        justify="left"
    )
    lbl_file_name.pack(anchor="w", pady=(3, 0))
    
    # 1. Engine / Theme Selection
    lbl_engine = tk.Label(
        content_frame,
        text="موتور و قالب تبدیل (Engine):",
        font=font_bold,
        fg=text_color,
        bg=bg_color
    )
    lbl_engine.pack(anchor="w", pady=(4, 2))
    
    engine_var = tk.StringVar(value="graphic")
    rb_eng1 = tk.Radiobutton(
        content_frame,
        text="Modern Graphic (مدرن و گرافیکی - پیشنهادی)",
        variable=engine_var,
        value="graphic",
        font=font_normal,
        fg="#1e40af",
        bg=bg_color,
        activebackground=bg_color,
        selectcolor=bg_color
    )
    rb_eng1.pack(anchor="w", padx=12)
    
    rb_eng2 = tk.Radiobutton(
        content_frame,
        text="Classic Office (اداری کلاسیک Word)",
        variable=engine_var,
        value="word",
        font=font_normal,
        fg="#475569",
        bg=bg_color,
        activebackground=bg_color,
        selectcolor=bg_color
    )
    rb_eng2.pack(anchor="w", padx=12)
    
    # 2. Target Page Format Selection
    lbl_target = tk.Label(
        content_frame,
        text="ابعاد و قطع صفحه (Format):",
        font=font_bold,
        fg=text_color,
        bg=bg_color
    )
    lbl_target.pack(anchor="w", pady=(10, 2))
    
    target_var = tk.StringVar(value="mobile")
    rb_tar1 = tk.Radiobutton(
        content_frame,
        text="Mobile & Tablet (۱۵۵×۲۳۵ میلی‌متر - بهینه موبایل و تبلت)",
        variable=target_var,
        value="mobile",
        font=font_normal,
        fg="#1e40af",
        bg=bg_color,
        activebackground=bg_color,
        selectcolor=bg_color
    )
    rb_tar1.pack(anchor="w", padx=12)
    
    rb_tar2 = tk.Radiobutton(
        content_frame,
        text="A4 Print (استاندارد چاپی A4)",
        variable=target_var,
        value="a4",
        font=font_normal,
        fg="#475569",
        bg=bg_color,
        activebackground=bg_color,
        selectcolor=bg_color
    )
    rb_tar2.pack(anchor="w", padx=12)

    # 3. Output Formats Selection
    lbl_outputs = tk.Label(
        content_frame,
        text="فرمت‌های خروجی مورد نظر (Outputs):",
        font=font_bold,
        fg=text_color,
        bg=bg_color
    )
    lbl_outputs.pack(anchor="w", pady=(10, 2))

    pdf_var = tk.BooleanVar(value=True)
    docx_var = tk.BooleanVar(value=True)

    cb_pdf = tk.Checkbutton(
        content_frame,
        text="خروجی PDF (.pdf)",
        variable=pdf_var,
        font=font_normal,
        fg="#0f172a",
        bg=bg_color,
        activebackground=bg_color,
        selectcolor=bg_color
    )
    cb_pdf.pack(anchor="w", padx=12)

    cb_docx = tk.Checkbutton(
        content_frame,
        text="خروجی Word (.docx)",
        variable=docx_var,
        font=font_normal,
        fg="#0f172a",
        bg=bg_color,
        activebackground=bg_color,
        selectcolor=bg_color
    )
    cb_docx.pack(anchor="w", padx=12)
    
    # Action Buttons Frame
    btn_frame = tk.Frame(root, bg=bg_color, padx=16, pady=12)
    btn_frame.pack(fill="x", side="bottom")
    
    def on_choose_different_files():
        root.withdraw()
        files = filedialog.askopenfilenames(
            title="انتخاب فایل‌های مارک‌دان جهت تبدیل",
            filetypes=[("Markdown Files", "*.md;*.markdown"), ("All Files", "*.*")]
        )
        root.deiconify()
        if files:
            current_files.clear()
            current_files.extend(files)
            lbl_file_name.config(
                text=format_display_name(current_files),
                fg="#1e40af",
                font=("Segoe UI", 9, "bold")
            )
            btn_convert.config(text="شروع تبدیل")

    def on_convert():
        if not pdf_var.get() and not docx_var.get():
            messagebox.showwarning(
                "عدم انتخاب فرمت خروجی",
                "لطفاً حداقل یکی از گزینه‌های خروجی (PDF یا Word) را انتخاب نمایید."
            )
            return

        if not current_files:
            root.withdraw()
            files = filedialog.askopenfilenames(
                title="انتخاب فایل‌های مارک‌دان جهت تبدیل",
                filetypes=[("Markdown Files", "*.md;*.markdown"), ("All Files", "*.*")]
            )
            if not files:
                root.deiconify()
                return
            current_files.extend(files)
            
        selected_options['engine'] = engine_var.get()
        selected_options['target'] = target_var.get()
        selected_options['export_docx'] = docx_var.get()
        selected_options['export_pdf'] = pdf_var.get()
        selected_options['files'] = list(current_files)
        root.destroy()
        
    def on_cancel():
        root.destroy()
        
    btn_convert = tk.Button(
        btn_frame,
        text="شروع تبدیل" if current_files else "انتخاب فایل(ها) و شروع تبدیل...",
        command=on_convert,
        bg=accent_blue,
        fg="#ffffff",
        font=font_bold,
        relief="flat",
        padx=16,
        pady=6,
        cursor="hand2"
    )
    btn_convert.pack(side="right")

    btn_change = tk.Button(
        btn_frame,
        text="انتخاب فایل دیگر...",
        command=on_choose_different_files,
        bg="#e2e8f0",
        fg="#334155",
        font=font_normal,
        relief="flat",
        padx=10,
        pady=6,
        cursor="hand2"
    )
    btn_change.pack(side="right", padx=(0, 8))
    
    btn_cancel = tk.Button(
        btn_frame,
        text="انصراف",
        command=on_cancel,
        bg="#f1f5f9",
        fg="#64748b",
        font=font_normal,
        relief="flat",
        padx=12,
        pady=6,
        cursor="hand2"
    )
    btn_cancel.pack(side="left")
    
    root.update_idletasks()
    req_w = max(root.winfo_reqwidth(), 520)
    req_h = root.winfo_reqheight()
    sw = root.winfo_screenwidth()
    sh = root.winfo_screenheight()
    x = (sw - req_w) // 2
    y = (sh - req_h) // 2
    root.geometry(f"{req_w}x{req_h}+{x}+{y}")
    
    root.mainloop()
    return (
        selected_options['engine'],
        selected_options['target'],
        selected_options['files'],
        selected_options['export_docx'],
        selected_options['export_pdf']
    )

def main():
    engine, target, target_files, is_gui_requested, export_docx, export_pdf = parse_cli_args(sys.argv)
    
    if engine is None:
        print("\nmd_Converter — Markdown to Professional DOCX & Vector PDF Converter")
        print("Usage:")
        print("    python md_Converter.py [file1.md] [file2.md] [options]")
        print("\nOptions:")
        print("    --engine=graphic     Use Modern Graphic HTML/CSS Engine via Edge/Chrome (Default)")
        print("    --engine=word        Use Classic Office Word COM Automation")
        print("    --target=mobile      Mobile & Tablet viewport optimization (155x235mm, Default)")
        print("    --target=a4          Standard Desktop A4 print format (210x297mm)")
        print("    --docx-only          Generate Word (DOCX) only")
        print("    --pdf-only           Generate Vector PDF only")
        print("    --no-docx            Do not generate Word (DOCX)")
        print("    --no-pdf             Do not generate PDF")
        print("    --gui                Open interactive GUI settings dialog")
        print("    -h, --help           Show this help message\n")
        return

    is_gui = False
    
    # If --gui requested or no files passed as arguments, open interactive GUI settings dialog
    if is_gui_requested or not target_files:
        is_gui = True
        gui_engine, gui_target, gui_files, gui_docx, gui_pdf = show_conversion_dialog(initial_files=target_files)
        if not gui_files:
            print("[md_Converter] Operation cancelled. Exiting.")
            return
        engine = gui_engine
        target = gui_target
        target_files = gui_files
        export_docx = gui_docx
        export_pdf = gui_pdf

    successful = []
    for fpath in target_files:
        out_docx, out_pdf = convert_markdown_file(
            fpath, engine=engine, target=target, export_docx=export_docx, export_pdf=export_pdf
        )
        if out_docx or out_pdf:
            successful.append((fpath, out_docx, out_pdf))
            
    print("\n" + "="*50)
    print(f"Completed! {len(successful)} of {len(target_files)} file(s) converted successfully.")
    for orig, docx_f, pdf_f in successful:
        out_parts = []
        if docx_f:
            out_parts.append(os.path.basename(docx_f))
        if pdf_f:
            out_parts.append(os.path.basename(pdf_f))
        print(f" - {os.path.basename(orig)} -> {', '.join(out_parts) if out_parts else 'None'}")
    print("="*50 + "\n")
    
    if is_gui and successful:
        try:
            root = tk.Tk()
            root.withdraw()
            root.attributes('-topmost', True)
            if len(successful) == 1:
                _, d, p = successful[0]
                lines = []
                if d:
                    lines.append(f"Word: {os.path.basename(d)}")
                if p:
                    lines.append(f"PDF:  {os.path.basename(p)}")
                out_summary = "\n".join(lines) if lines else "بدون خروجی"
                msg = f"تبدیل فایل با موفقیت انجام شد!\n\n{out_summary}\n\nفایل‌ها در پوشه اصلی ذخیره شدند."
            else:
                msg = f"تبدیل با موفقیت برای {len(successful)} فایل انجام شد!\n\nفایل‌ها در پوشه اصلی ذخیره شدند."
            messagebox.showinfo("md_Converter — Success", msg)
            root.destroy()
        except Exception:
            pass

if __name__ == '__main__':
    main()
