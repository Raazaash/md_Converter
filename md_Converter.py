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
import json
import contextlib
import subprocess
import tempfile
import html
import unicodedata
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
from docx.shared import Pt, RGBColor, Cm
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

def _is_strong_rtl_char(ch):
    """Strong right-to-left letters only (format controls are excluded)."""
    return (
        '\u0600' <= ch <= '\u06FF' or  # Arabic / Persian
        '\u0750' <= ch <= '\u077F' or  # Arabic Supplement
        '\u08A0' <= ch <= '\u08FF' or  # Arabic Extended-A
        '\uFB50' <= ch <= '\uFDFF' or  # Arabic Presentation Forms-A
        '\uFE70' <= ch <= '\uFEFF' or  # Arabic Presentation Forms-B
        '\u0590' <= ch <= '\u05FF'     # Hebrew
    )


_RTL_FENCED_CODE_RE = re.compile(r"```.*?```", re.DOTALL)
_RTL_INLINE_CODE_RE = re.compile(r"``[^`\n]*``|`[^`\n]*`")
_RTL_DISPLAY_MATH_RE = re.compile(r"\$\$.*?\$\$", re.DOTALL)
_RTL_INLINE_MATH_RE = re.compile(r"(?<!\\)\$[^$\n]+\$")
_RTL_LINK_TARGET_RE = re.compile(r"\]\([^)]*\)")
_RTL_URL_RE = re.compile(r"(?:https?://|ftp://|www\.)[^\s<>()]+", re.IGNORECASE)
_RTL_HTML_TAG_RE = re.compile(
    r"<!--.*?-->|</?[A-Za-z][A-Za-z0-9:-]*(?:\s[^<>]*)?/?>", re.DOTALL
)


def _strip_directional_noise(text):
    """Remove code, URLs, math, link targets and markup before direction voting."""
    text = _RTL_FENCED_CODE_RE.sub(" ", text)
    text = _RTL_INLINE_CODE_RE.sub(" ", text)
    text = _RTL_DISPLAY_MATH_RE.sub(" ", text)
    text = _RTL_INLINE_MATH_RE.sub(" ", text)
    text = _RTL_LINK_TARGET_RE.sub("] ", text)
    text = _RTL_URL_RE.sub(" ", text)
    text = _RTL_HTML_TAG_RE.sub(" ", text)
    return text


def is_rtl_text(text):
    """Decide paragraph direction by counting natural-language letters.

    A single Persian word (or a stray ZWNJ) inside an English paragraph must not
    flip the whole paragraph to RTL. Code spans, URLs, math and HTML are removed
    first so technical identifiers do not skew the vote.
    """
    if not text:
        return False

    cleaned = _strip_directional_noise(text)
    rtl_count = 0
    ltr_count = 0
    for ch in cleaned:
        if _is_strong_rtl_char(ch):
            rtl_count += 1
        elif is_ltr_char(ch):
            ltr_count += 1

    return rtl_count > 0 and rtl_count >= ltr_count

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

    existing_rtl = rPr.find(qn('w:rtl'))
    if is_rtl is True:
        if existing_rtl is not None:
            existing_rtl.attrib.pop(qn('w:val'), None)
        else:
            rPr.insert_element_before(parse_xml(r'<w:rtl %s/>' % nsdecls('w')), 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath')
    elif is_rtl is False:
        if existing_rtl is not None:
            existing_rtl.set(qn('w:val'), '0')
        else:
            rPr.insert_element_before(parse_xml(r'<w:rtl %s w:val="0"/>' % nsdecls('w')), 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath')

def set_paragraph_bottom_border(pPr, color="999999", sz="6", space="2"):
    # According to ECMA-376 schema, pBdr must precede shd, tabs, bidi, spacing, ind, and jc
    pBdr = parse_xml(r'<w:pBdr %s><w:bottom w:val="single" w:sz="%s" w:space="%s" w:color="%s"/></w:pBdr>' % (nsdecls('w'), sz, space, color))
    pPr.insert_element_before(
        pBdr, 'w:shd', 'w:tabs', 'w:suppressAutoHyphens', 'w:kinsoku', 'w:wordWrap',
        'w:overflowPunct', 'w:topLinePunct', 'w:autoSpaceDE', 'w:autoSpaceDN', 'w:bidi',
        'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing',
        'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection',
        'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId',
        'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange',
    )


_PPR_BIDI_SUCCESSORS = (
    'w:adjustRightInd', 'w:snapToGrid', 'w:spacing', 'w:ind', 'w:contextualSpacing',
    'w:mirrorIndents', 'w:suppressOverlap', 'w:jc', 'w:textDirection',
    'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl', 'w:divId',
    'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange',
)
_PPR_JC_SUCCESSORS = (
    'w:textDirection', 'w:textAlignment', 'w:textboxTightWrap', 'w:outlineLvl',
    'w:divId', 'w:cnfStyle', 'w:rPr', 'w:sectPr', 'w:pPrChange',
)
_RPR_SHD_SUCCESSORS = (
    'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang',
    'w:eastAsianLayout', 'w:specVanish', 'w:oMath',
)
_TC_AFTER_SHD = (
    'w:noWrap', 'w:tcMar', 'w:textDirection', 'w:tcFitText', 'w:vAlign',
    'w:hideMark', 'w:headers', 'w:cellIns', 'w:cellDel', 'w:cellMerge', 'w:tcPrChange',
)
_TC_AFTER_BORDERS = ('w:shd',) + _TC_AFTER_SHD
_TBLPR_BIDI_SUCCESSORS = (
    'w:tblStyleRowBandSize', 'w:tblStyleColBandSize', 'w:tblW', 'w:jc',
    'w:tblCellSpacing', 'w:tblInd', 'w:tblBorders', 'w:shd', 'w:tblLayout',
    'w:tblCellMar', 'w:tblLook', 'w:tblCaption', 'w:tblDescription', 'w:tblPrChange',
)


def add_table_bidi_visual(tbl):
    tblPr = tbl._tbl.tblPr
    if tblPr.find(qn('w:bidiVisual')) is None:
        tblPr.insert_element_before(OxmlElement('w:bidiVisual'), *_TBLPR_BIDI_SUCCESSORS)


def set_cell_borders_and_shading(cell, borders, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.insert_element_before(borders, *_TC_AFTER_BORDERS)
    shd = parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), fill))
    tcPr.insert_element_before(shd, *_TC_AFTER_SHD)


def add_run_shading(run, fill):
    rPr = run._r.get_or_add_rPr()
    shd = parse_xml(r'<w:shd %s w:fill="%s"/>' % (nsdecls('w'), fill))
    rPr.insert_element_before(shd, *_RPR_SHD_SUCCESSORS)


def set_paragraph_bidi(pPr):
    if pPr.find(qn('w:bidi')) is None:
        pPr.insert_element_before(parse_xml(r'<w:bidi %s/>' % nsdecls('w')), *_PPR_BIDI_SUCCESSORS)


def set_paragraph_jc(pPr, value):
    jc = pPr.find(qn('w:jc'))
    if jc is None:
        pPr.insert_element_before(
            parse_xml(r'<w:jc %s w:val="%s"/>' % (nsdecls('w'), value)),
            *_PPR_JC_SUCCESSORS,
        )
    else:
        jc.set(qn('w:val'), value)


def add_page_field(paragraph, instr, placeholder="1", latin_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, is_rtl=False):
    """Add a w:fldSimple field as a direct child of the paragraph (valid OOXML)."""
    field = parse_xml(
        r'<w:fldSimple %s w:instr="%s" w:dirty="true"><w:r><w:rPr>'
        r'<w:rFonts w:ascii="%s" w:hAnsi="%s" w:cs="%s"/>'
        r'<w:color w:val="808080"/><w:sz w:val="18"/></w:rPr>'
        r'<w:t>%s</w:t></w:r></w:fldSimple>'
        % (nsdecls('w'), instr, latin_font, latin_font, cs_font, placeholder)
    )
    if is_rtl:
        rpr = field.find(qn('w:r')).find(qn('w:rPr'))
        rpr.append(parse_xml(r'<w:rtl %s/>' % nsdecls('w')))
    paragraph._p.append(field)

def apply_rtl_if_needed(paragraph, text, align=None, line_spacing=None, force=False):
    if force or is_rtl_text(text):
        pPr = paragraph._p.get_or_add_pPr()
        # Ensure <w:bidi/> precedes spacing, ind, and jc for ECMA-376 schema compliance
        set_paragraph_bidi(pPr)

        # In ECMA-376 OpenXML with <w:bidi/>, right is the default leading alignment.
        # Adding <w:jc w:val="right"/> causes Word to invert it to LEFT!
        jc = pPr.find(qn('w:jc'))
        target_align = align if align is not None else WD_ALIGN_PARAGRAPH.RIGHT
        if target_align == WD_ALIGN_PARAGRAPH.CENTER:
            set_paragraph_jc(pPr, 'center')
        elif target_align == WD_ALIGN_PARAGRAPH.JUSTIFY:
            set_paragraph_jc(pPr, 'both')
        elif target_align == WD_ALIGN_PARAGRAPH.LEFT:
            # In a BiDi paragraph, 'right' (trailing edge) maps to LEFT in Word
            set_paragraph_jc(pPr, 'right')
        else:
            # Right alignment (default in BiDi): remove any w:jc tag so Word aligns to RIGHT
            if jc is not None:
                pPr.remove(jc)

        if line_spacing is not None:
            paragraph.paragraph_format.line_spacing = line_spacing
        elif paragraph.paragraph_format.line_spacing is None:
            paragraph.paragraph_format.line_spacing = 1.25
        return True
    return False

_cached_mml2omml_xslt = None

def _get_mml2omml_xslt():
    global _cached_mml2omml_xslt
    if _cached_mml2omml_xslt is not None:
        return _cached_mml2omml_xslt
    try:
        import lxml.etree
        base_dir = os.path.dirname(os.path.abspath(__file__))
        xslt_path = os.path.join(base_dir, "MML2OMML.XSL")
        if not os.path.isfile(xslt_path):
            candidates = [
                r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL",
                r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL",
            ]
            for cand in candidates:
                if os.path.isfile(cand):
                    xslt_path = cand
                    break
        if os.path.isfile(xslt_path):
            xslt_doc = lxml.etree.parse(xslt_path)
            _cached_mml2omml_xslt = lxml.etree.XSLT(xslt_doc)
            return _cached_mml2omml_xslt
    except Exception:
        pass
    return None

def latex_to_omml(latex_code):
    """Converts a LaTeX formula string into a Word OMML (Office Open XML Math) element."""
    if not latex_code or not latex_code.strip():
        return None
    try:
        import latex2mathml.converter
        import lxml.etree
        transform = _get_mml2omml_xslt()
        if transform is None:
            return None
        mathml_str = latex2mathml.converter.convert(latex_code.strip())
        mml_doc = lxml.etree.fromstring(mathml_str)
        omml_tree = transform(mml_doc)
        return omml_tree.getroot()
    except Exception:
        return None

def add_formatted_text(paragraph, text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(11), is_rtl=False, base_dir=None, max_image_cm=9.0):
    """Add formatted Markdown text, honouring <br> as a line break."""
    parts = re.split(r'<br\s*/?>', text, flags=re.IGNORECASE)
    for idx, part in enumerate(parts):
        if idx:
            paragraph.add_run().add_break()
        if part:
            _add_formatted_segment(paragraph, part, base_font, cs_font, base_size, is_rtl, base_dir, max_image_cm)


def _add_formatted_segment(paragraph, text, base_font=DEFAULT_LATIN_FONT, cs_font=DEFAULT_CS_FONT, base_size=Pt(11), is_rtl=False, base_dir=None, max_image_cm=9.0):
    # Protect backslash escapes (e.g. \* or \#) so round-tripped text renders literally.
    protected_escapes = []

    def _save_escape(m):
        idx = len(protected_escapes)
        protected_escapes.append(m.group(1))
        return f"{_ESC_TOKEN_START}{idx}{_ESC_TOKEN_END}"

    text = re.sub(r'\\([\\`*_{}\[\]()#+\-.!<>|~$])', _save_escape, text)

    pattern = re.compile(
        r'(!\[[^\]]*\]\([^)\n]*\)|'  # Inline image
        r'\*\*\*.*?\*\*\*|'          # Bold Italic
        r'\*\*.*?\*\*|'            # Bold
        r'\*.*?\*|'                # Italic
        r'__.*?__|'                # Bold underscore
        r'_.*?_|'                  # Italic underscore
        r'~~.*?~~|'                # Strikethrough
        r'`.*?`|'                  # Inline code
        r'(?<!\\)\$[^$\n]+?(?<!\\)\$|' # Inline math
        r'\[.*?\]\(.*?\)|'         # Link [text](url)
        r'\[[^\]\(\)\n]{2,30}\]|'  # Pill badge [Keyword]
        r'\([a-zA-Z0-9_\-\./#+ ]{1,40}\))'  # Parenthesized LTR term (e.g. (DOCX), (PDF), (v1.0))
    )
    
    tokens = pattern.split(text)
    for token in tokens:
        if not token:
            continue
            
        r = paragraph.add_run()
        
        # 0. Inline image: ![alt](path)
        if token.startswith('![') and '](' in token:
            img_m = re.match(r'!\[(.*?)\]\((.*?)\)', token)
            alt_text = (img_m.group(1).strip() if img_m else '')
            src = (img_m.group(2).strip() if img_m else '')
            full_path = src
            if base_dir and src and not os.path.isabs(src):
                full_path = os.path.normpath(os.path.join(base_dir, src))
            if src and os.path.isfile(full_path) and not re.match(r'^[a-z]+://', src, re.IGNORECASE):
                try:
                    with PILImage.open(full_path) as im:
                        w_px, _ = im.size
                        dpi = im.info.get('dpi', (96, 96))[0]
                        if not isinstance(dpi, (int, float)) or dpi <= 0:
                            dpi = 96
                        w_cm = (w_px / float(dpi)) * 2.54
                    if max_image_cm:
                        w_cm = min(w_cm, max_image_cm)
                    r.add_picture(full_path, width=Cm(w_cm))
                except Exception:
                    r.text = alt_text or src
            else:
                r.text = alt_text or src
            continue

        # 1. Inline code: `code`
        if token.startswith('`') and token.endswith('`'):
            code_text = token[1:-1]
            r.text = f"\u200E{code_text}\u200E" if is_rtl else code_text
            r.font.size = Pt(base_size.pt * 0.92)
            r.font.color.rgb = RGBColor(180, 40, 40)
            set_run_fonts(r, latin_font='Consolas', cs_font='Consolas', is_rtl=False)
            
        # 2. Inline math: $x + y = z$
        elif token.startswith('$') and token.endswith('$') and len(token) > 2:
            math_text = token[1:-1]
            omml = latex_to_omml(math_text)
            if omml is not None:
                p_elm = paragraph._p
                if r._r in p_elm:
                    p_elm.remove(r._r)
                p_elm.append(omml)
            else:
                r.text = f"\u200E{math_text}\u200E" if is_rtl else math_text
                r.font.size = base_size
                r.italic = True
                set_run_fonts(r, latin_font='Cambria Math', cs_font='Cambria Math', is_rtl=False)
            
        # 3. Link: [text](url)
        elif token.startswith('[') and '](' in token and token.endswith(')'):
            m = re.match(r'\[(.*?)\]\((.*?)\)', token)
            link_text = m.group(1) if m else token
            link_has_rtl = any(is_rtl_char(c) for c in link_text)
            link_has_ltr = any(is_ltr_char(c) for c in link_text)
            link_is_rtl = True if link_has_rtl else (False if link_has_ltr else is_rtl)
            
            r.text = f"\u200E{link_text}\u200E" if (is_rtl and not link_is_rtl) else link_text
            r.font.size = base_size
            r.font.color.rgb = RGBColor(0, 102, 204)
            r.underline = True
            set_run_fonts(r, latin_font=base_font, cs_font=cs_font, is_rtl=link_is_rtl)
            
        # 4. Automatic Pill Badges: [Keyword]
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
                
            tag_has_rtl = any(is_rtl_char(c) for c in tag_text)
            tag_has_ltr = any(is_ltr_char(c) for c in tag_text)
            tag_is_rtl = True if tag_has_rtl else (False if tag_has_ltr else is_rtl)
            
            clean_display = f"\u200E{tag_text}\u200E" if (is_rtl and not tag_is_rtl) else tag_text
            r.text = f" {clean_display} "
            r.bold = True
            r.font.size = Pt(base_size.pt * 0.88)
            r.font.color.rgb = text_rgb
            set_run_fonts(r, latin_font=base_font, cs_font=cs_font, is_rtl=tag_is_rtl)
            add_run_shading(r, bg_hex)
            
        # 5. Parenthesized LTR term: (DOCX), (PDF), (v1.0), etc.
        elif token.startswith('(') and token.endswith(')') and any(is_ltr_char(c) for c in token):
            term = token[1:-1]
            r.text = f"\u200E({term})\u200E" if is_rtl else token
            r.font.size = base_size
            set_run_fonts(r, latin_font=base_font, cs_font=cs_font, is_rtl=False)
            
        # 6. Formatted or regular text
        else:
            is_bold = False
            is_italic = False
            is_strike = False
            
            if (token.startswith('***') and token.endswith('***')) or (token.startswith('___') and token.endswith('___')):
                raw_text = token[3:-3]
                is_bold = True
                is_italic = True
            elif (token.startswith('**') and token.endswith('**')) or (token.startswith('__') and token.endswith('__')):
                raw_text = token[2:-2]
                is_bold = True
            elif (token.startswith('*') and token.endswith('*')) or (token.startswith('_') and token.endswith('_')):
                raw_text = token[1:-1]
                is_italic = True
            elif token.startswith('~~') and token.endswith('~~'):
                raw_text = token[2:-2]
                is_strike = True
            else:
                raw_text = token
                
            has_rtl = any(is_rtl_char(c) for c in raw_text)
            has_ltr = any(is_ltr_char(c) for c in raw_text)
            token_is_rtl = True if has_rtl else (False if has_ltr else is_rtl)
            
            if is_rtl and not token_is_rtl and (is_bold or is_italic or '/' in raw_text or '@' in raw_text or ':' in raw_text):
                r.text = f"\u200E{raw_text}\u200E"
            else:
                r.text = raw_text
                
            r.font.size = base_size
            if is_bold:
                r.bold = True
            if is_italic:
                r.italic = True
            if is_strike:
                r.font.strike = True
                
            set_run_fonts(r, latin_font=base_font, cs_font=cs_font, is_rtl=token_is_rtl)

    if protected_escapes:
        for run in paragraph.runs:
            if _ESC_TOKEN_START in run.text:
                restored = run.text
                for idx, char in enumerate(protected_escapes):
                    restored = restored.replace(f"{_ESC_TOKEN_START}{idx}{_ESC_TOKEN_END}", char)
                run.text = restored

def split_table_row(line):
    """Split a Markdown table row on pipes that are not backslash-escaped."""
    s = line.strip()
    if s.startswith('|'):
        s = s[1:]
    if s.endswith('|') and not s.endswith('\\|'):
        s = s[:-1]
    cells = []
    buf = []
    i = 0
    while i < len(s):
        if s[i] == '\\' and i + 1 < len(s) and s[i + 1] == '|':
            buf.append('|')
            i += 2
            continue
        if s[i] == '|':
            cells.append(''.join(buf).strip())
            buf = []
        else:
            buf.append(s[i])
        i += 1
    cells.append(''.join(buf).strip())
    return cells


def parse_table_alignments(sep_line, is_rtl=False):
    parts = split_table_row(sep_line)
    aligns = []
    for p in parts:
        has_left = p.startswith(':')
        has_right = p.endswith(':')
        if has_left and has_right:
            aligns.append(WD_ALIGN_PARAGRAPH.CENTER)
        elif has_right:
            aligns.append(WD_ALIGN_PARAGRAPH.RIGHT)
        elif has_left:
            aligns.append(WD_ALIGN_PARAGRAPH.LEFT)
        else:
            aligns.append(None)
    return aligns


def _word_lock_file_paths(output_path):
    """Return plausible sibling Word owner/lock file paths for a document.

    Word normally creates ``~$<name>``, but for longer names it may replace the
    first one or two characters of the basename with ``~$`` instead.
    """
    abs_path = os.path.abspath(output_path)
    directory = os.path.dirname(abs_path) or "."
    basename = os.path.basename(abs_path)
    names = []
    for shortened in (basename, basename[1:], basename[2:]):
        candidate = "~$" + shortened
        if shortened and candidate not in names:
            names.append(candidate)
    return [os.path.join(directory, name) for name in names]


def _docx_is_locked_by_word(output_path):
    """Detect an active Word lock by looking for its sibling owner file."""
    return any(os.path.exists(p) for p in _word_lock_file_paths(output_path))


def _numbered_docx_path(output_path, index):
    stem, ext = os.path.splitext(output_path)
    return f"{stem} ({index}){ext or '.docx'}"


def _next_available_docx_path(output_path):
    """Find the next free ``<stem> (n).docx`` path for a locked target."""
    for index in range(1, 1000):
        candidate = _numbered_docx_path(output_path, index)
        if not os.path.exists(candidate) and not _docx_is_locked_by_word(candidate):
            return candidate
    raise RuntimeError(f"Could not find a free fallback filename for: {output_path}")


def _next_numbered_docx_path_after(requested_path, current_path):
    """Advance to the next numbered name when a numbered fallback is also locked."""
    current_stem = os.path.splitext(current_path)[0]
    match = re.search(r"\((\d+)\)\s*$", current_stem)
    start_index = int(match.group(1)) + 1 if match else 1
    for index in range(start_index, start_index + 1000):
        candidate = _numbered_docx_path(requested_path, index)
        if not os.path.exists(candidate) and not _docx_is_locked_by_word(candidate):
            return candidate
    raise RuntimeError(f"Could not find a free fallback filename for: {requested_path}")


def _atomic_save_docx(doc_obj, target_path):
    """Save to a temporary file in the same directory, then atomically replace."""
    target_path = os.path.abspath(target_path)
    directory = os.path.dirname(target_path) or "."
    os.makedirs(directory, exist_ok=True)
    fd, temp_path = tempfile.mkstemp(prefix=".mdconv-", suffix=".docx", dir=directory)
    os.close(fd)
    try:
        doc_obj.save(temp_path)
        os.replace(temp_path, target_path)
    finally:
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass


def _save_docx_with_word_fallback(doc_obj, requested_path):
    """Atomically save DOCX, falling back to ``<stem> (1).docx`` if Word locks it."""
    requested_path = os.path.abspath(requested_path)
    target_path = requested_path

    if _docx_is_locked_by_word(requested_path):
        target_path = _next_available_docx_path(requested_path)
        print(
            f"    [Notice] Word has this file open: {os.path.basename(requested_path)}"
        )
        print(f"    [Notice] Saving to fallback path instead: {target_path}")

    last_error = None
    for _ in range(100):
        try:
            _atomic_save_docx(doc_obj, target_path)
            if target_path != requested_path:
                print(f"    [Notice] DOCX written to: {target_path}")
            return target_path
        except PermissionError as exc:
            last_error = exc
            fallback = _next_available_docx_path(requested_path)
            if fallback == target_path:
                # The numbered path itself is held/locked; advance to the next slot.
                fallback = _next_numbered_docx_path_after(requested_path, target_path)
            print(
                f"    [Notice] Target DOCX is locked by Word: {os.path.basename(target_path)}"
            )
            print(f"    [Notice] Trying fallback path: {fallback}")
            target_path = fallback

    raise last_error or PermissionError(f"Could not save DOCX: {requested_path}")


def parse_markdown_to_docx(md_content, output_docx_path, target="mobile", theme="graphic", mermaid_font_size=18, source_dir=None):
    doc = docx.Document()
    base_dir = source_dir or os.path.dirname(os.path.abspath(output_docx_path))
    doc_is_rtl = is_rtl_text(md_content[:2500])
    
    is_formal = str(theme).lower() in ("classic", "formal", "word")
    latin_font = "Times New Roman" if is_formal else DEFAULT_LATIN_FONT
    cs_font = "B Nazanin" if is_formal else DEFAULT_CS_FONT
    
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
                rFonts = parse_xml(r'<w:rFonts %s w:ascii="%s" w:hAnsi="%s" w:cs="%s"/>' % (nsdecls('w'), latin_font, latin_font, cs_font))
                rPr.insert_element_before(rFonts, 'w:b', 'w:bCs', 'w:i', 'w:iCs', 'w:caps', 'w:smallCaps', 'w:strike', 'w:dstrike', 'w:outline', 'w:shadow', 'w:emboss', 'w:imprint', 'w:noProof', 'w:snapToGrid', 'w:vanish', 'w:webHidden', 'w:color', 'w:spacing', 'w:w', 'w:kern', 'w:position', 'w:sz', 'w:szCs', 'w:highlight', 'w:u', 'w:effect', 'w:bdr', 'w:shd', 'w:fitText', 'w:vertAlign', 'w:rtl', 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath')
            else:
                rFonts.set(qn('w:ascii'), latin_font)
                rFonts.set(qn('w:hAnsi'), latin_font)
                rFonts.set(qn('w:cs'), cs_font)
            if rPr.find(qn('w:rtl')) is None:
                rPr.insert_element_before(parse_xml(r'<w:rtl %s/>' % nsdecls('w')), 'w:cs', 'w:em', 'w:lang', 'w:eastAsianLayout', 'w:specVanish', 'w:oMath')
            pPr = normal_style._element.get_or_add_pPr()
            set_paragraph_bidi(pPr)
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
                sectPr.insert_element_before(
                    parse_xml(r'<w:bidi %s/>' % nsdecls('w')),
                    'w:rtlGutter', 'w:docGrid', 'w:printerSettings', 'w:sectPrChange',
                )
        
        # Footer with page number
        footer = section.footer
        f_p = footer.paragraphs[0]
        if doc_is_rtl:
            apply_rtl_if_needed(f_p, "شماره", align=WD_ALIGN_PARAGRAPH.RIGHT, force=True)
        else:
            f_p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        add_page_field(f_p, "PAGE", "1", latin_font, cs_font, is_rtl=doc_is_rtl)
        sep_run = f_p.add_run(" / ")
        sep_run.font.size = Pt(9)
        sep_run.font.color.rgb = RGBColor(128, 128, 128)
        add_page_field(f_p, "NUMPAGES", "1", latin_font, cs_font, is_rtl=doc_is_rtl)
            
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
                    temp_png = os.path.join(tempfile.gettempdir(), f"_temp_m_{os.getpid()}_{i}.png")
                    png_success = render_mermaid_to_png(code_text, temp_png, font_size=mermaid_font_size)
                    if png_success and os.path.isfile(temp_png):
                        try:
                            tbl = doc.add_table(rows=1, cols=1)
                            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                            cell = tbl.cell(0, 0)
                            cell.width = Cm(usable_w)
                            tcBorders = parse_xml(
                                r'<w:tcBorders %s>'
                                r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'  <w:left w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
                                r'</w:tcBorders>' % nsdecls('w')
                            )
                            set_cell_borders_and_shading(cell, tcBorders, "FFFFFF")
                            
                            cp = cell.paragraphs[0]
                            cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                            cp.paragraph_format.space_before = Pt(6)
                            cp.paragraph_format.space_after = Pt(2)
                            
                            with PILImage.open(temp_png) as im:
                                w_px, _ = im.size
                                dpi = im.info.get('dpi', (96, 96))[0]
                                if not isinstance(dpi, (int, float)) or dpi <= 0:
                                    dpi = 96.0
                            max_img_w = min(usable_w - 0.6, (w_px / float(dpi)) * 2.54)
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
                            set_run_fonts(r_cap, latin_font=latin_font, cs_font=cs_font)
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
                        shd_bg = "F8FAFC" if is_formal else "F0F9FF"
                        bdr_color = "475569" if is_formal else "BAE6FD"
                        accent_color = "334155" if is_formal else "0284C7"
                        tcBorders = parse_xml(
                            r'<w:tcBorders %s>'
                            r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                            r'  <w:left w:val="single" w:sz="16" w:space="0" w:color="%s"/>'
                            r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                            r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                            r'</w:tcBorders>' % (nsdecls('w'), bdr_color, accent_color, bdr_color, bdr_color)
                        )
                        set_cell_borders_and_shading(cell, tcBorders, shd_bg)
                        
                        cp = cell.paragraphs[0]
                        cp.paragraph_format.space_before = Pt(4)
                        cp.paragraph_format.space_after = Pt(4)
                        cp.paragraph_format.line_spacing = 1.1
                        
                        head_text = "[دیاگرام فرآیند]" if doc_is_rtl else "[Mermaid Diagram]"
                        r_head = cp.add_run(head_text + "\n")
                        set_run_fonts(r_head, latin_font=latin_font, cs_font=cs_font)
                        r_head.bold = True
                        r_head.font.size = Pt(9.5)
                        r_head.font.color.rgb = RGBColor(51, 65, 85) if is_formal else RGBColor(2, 132, 199)
                        
                        r_c = cp.add_run(code_text)
                        r_c.font.size = Pt(9.0)
                        set_run_fonts(r_c, latin_font="Consolas", cs_font="Consolas", is_rtl=False)
                elif code_block_lang in ('math', 'latex', 'katex'):
                    omml = latex_to_omml(code_text.strip())
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p.paragraph_format.space_before = Pt(8)
                    p.paragraph_format.space_after = Pt(8)
                    if omml is not None:
                        try:
                            import lxml.etree
                            omath_para = lxml.etree.Element('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara')
                            omath_para.append(omml)
                            p._p.append(omath_para)
                        except Exception:
                            p._p.append(omml)
                    else:
                        r_math = p.add_run(code_text.strip())
                        r_math.font.size = Pt(11)
                        r_math.italic = True
                        set_run_fonts(r_math, latin_font='Cambria Math', cs_font='Cambria Math', is_rtl=False)
                else:
                    tbl = doc.add_table(rows=1, cols=1)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    cell = tbl.cell(0, 0)
                    cell.width = Cm(usable_w)
                    tcBorders = parse_xml(
                        r'<w:tcBorders %s>'
                        r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="334155"/>'
                        r'  <w:left w:val="single" w:sz="12" w:space="0" w:color="38BDF8"/>'
                        r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="334155"/>'
                        r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="334155"/>'
                        r'</w:tcBorders>' % nsdecls('w')
                    )
                    set_cell_borders_and_shading(cell, tcBorders, "0F172A")
                    
                    cp = cell.paragraphs[0]
                    cp.alignment = WD_ALIGN_PARAGRAPH.LEFT
                    cp.paragraph_format.space_before = Pt(4)
                    cp.paragraph_format.space_after = Pt(4)
                    cp.paragraph_format.line_spacing = 1.15
                    
                    r_c = cp.add_run(code_text)
                    r_c.font.size = Pt(9.0)
                    r_c.font.color.rgb = RGBColor(248, 250, 252)
                    set_run_fonts(r_c, latin_font="Consolas", cs_font="Consolas", is_rtl=False)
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
            
        # Block math: $$ ... $$
        if stripped.startswith('$$'):
            math_lines = []
            if stripped == '$$':
                i += 1
                while i < n and lines[i].strip() != '$$':
                    math_lines.append(lines[i])
                    i += 1
                if i < n and lines[i].strip() == '$$':
                    i += 1
                block_latex = "\n".join(math_lines).strip()
            elif stripped.endswith('$$') and len(stripped) > 4:
                block_latex = stripped[2:-2].strip()
                i += 1
            else:
                rest = stripped[2:].strip()
                if rest:
                    math_lines.append(rest)
                i += 1
                while i < n and not lines[i].strip().endswith('$$'):
                    math_lines.append(lines[i])
                    i += 1
                if i < n:
                    last_line = lines[i].strip()
                    end_rest = last_line[:-2].strip()
                    if end_rest:
                        math_lines.append(end_rest)
                    i += 1
                block_latex = "\n".join(math_lines).strip()

            p = doc.add_paragraph()
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(8)
            p.paragraph_format.space_after = Pt(8)
            omml = latex_to_omml(block_latex)
            if omml is not None:
                try:
                    import lxml.etree
                    omath_para = lxml.etree.Element('{http://schemas.openxmlformats.org/officeDocument/2006/math}oMathPara')
                    omath_para.append(omml)
                    p._p.append(omath_para)
                except Exception:
                    p._p.append(omml)
            else:
                r_math = p.add_run(block_latex)
                r_math.font.size = Pt(11)
                r_math.italic = True
                set_run_fonts(r_math, latin_font='Cambria Math', cs_font='Cambria Math', is_rtl=False)
            continue

        # 2. Horizontal Rule
        if re.match(r'^(?:---|\*\*\*|___)\s*$', stripped):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(6)
            p.paragraph_format.space_after = Pt(6)
            set_paragraph_bottom_border(p._p.get_or_add_pPr(), color="D0D7DE", sz="6", space="1")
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
                    set_run_fonts(r_cap, latin_font=latin_font, cs_font=cs_font)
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
            
            try:
                p = doc.add_paragraph(style=doc.styles[f'Heading {level}'])
            except KeyError:
                p = doc.add_paragraph()
            p.paragraph_format.keep_with_next = True
            is_rtl = is_rtl_text(heading_text) or doc_is_rtl
            
            sizes = {1: Pt(18), 2: Pt(13.5), 3: Pt(12), 4: Pt(11), 5: Pt(10.5), 6: Pt(10)}
            spaces_before = {1: Pt(4) if is_first_h1 else Pt(18), 2: Pt(13), 3: Pt(10), 4: Pt(8), 5: Pt(6), 6: Pt(6)}
            spaces_after = {1: Pt(8), 2: Pt(4), 3: Pt(3), 4: Pt(2), 5: Pt(2), 6: Pt(2)}
            
            p.paragraph_format.space_before = spaces_before.get(level, Pt(8))
            p.paragraph_format.space_after = spaces_after.get(level, Pt(3))
            
            h1_border = "334155" if is_formal else "2563EB"
            h2_border = "64748B" if is_formal else "94A3B8"
            if level == 1:
                set_paragraph_bottom_border(p._p.get_or_add_pPr(), color=h1_border, sz="12", space="4")
                is_first_h1 = False
            elif level == 2:
                set_paragraph_bottom_border(p._p.get_or_add_pPr(), color=h2_border, sz="6", space="2")
                
            if is_rtl:
                apply_rtl_if_needed(p, heading_text, align=WD_ALIGN_PARAGRAPH.RIGHT, force=doc_is_rtl)
            else:
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            add_formatted_text(p, heading_text, base_font=latin_font, cs_font=cs_font, base_size=sizes.get(level, Pt(11)), is_rtl=is_rtl, base_dir=base_dir)
            for r in p.runs:
                r.bold = True
                r.font.color.rgb = RGBColor(15, 23, 42)
                
            i += 1
            continue
            
        # 5. Blockquotes (> ...)
        if stripped.startswith('>'):
            bq_lines = []
            while i < n and lines[i].strip().startswith('>'):
                bq_lines.append(re.sub(r'^>\s?', '', lines[i].strip()))
                i += 1
                
            first_line = bq_lines[0].strip() if bq_lines else ""
            callout_match = re.match(r'^\[!(NOTE|INFO|WARNING|CAUTION|DANGER|TIP|IMPORTANT)\]\s*(.*)$', first_line, re.IGNORECASE)
            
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
                    'IMPORTANT': {'bg': 'F5F3FF', 'bdr': '7C3AED', 'title_en': 'IMPORTANT', 'title_fa': 'مهم', 'rgb': RGBColor(124, 58, 237)},
                }
                cfg = callout_styles.get(ctype, callout_styles['NOTE'])
                if is_formal:
                    cfg = {
                        'bg': 'F9FAFB',
                        'bdr': '374151',
                        'title_en': cfg['title_en'],
                        'title_fa': cfg['title_fa'],
                        'rgb': RGBColor(55, 65, 81)
                    }
                
                full_body = " ".join(body_lines)
                is_callout_rtl = is_rtl_text(full_body) or doc_is_rtl
                
                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                if is_callout_rtl:
                    add_table_bidi_visual(tbl)
                cell = tbl.cell(0, 0)
                cell.width = Cm(usable_w)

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
                set_cell_borders_and_shading(cell, tcBorders, cfg['bg'])
                
                cp = cell.paragraphs[0]
                cp.paragraph_format.space_before = Pt(4)
                cp.paragraph_format.space_after = Pt(3)
                cp.paragraph_format.line_spacing = 1.2
                apply_rtl_if_needed(cp, full_body, align=WD_ALIGN_PARAGRAPH.RIGHT if is_callout_rtl else None, force=is_callout_rtl)
                
                title_lbl = cfg['title_fa'] if is_callout_rtl else cfg['title_en']
                r_title = cp.add_run(f"■  {title_lbl}\n")
                r_title.bold = True
                r_title.font.size = Pt(9.5)
                r_title.font.color.rgb = cfg['rgb']
                set_run_fonts(r_title, latin_font=latin_font, cs_font=cs_font, is_rtl=is_callout_rtl)
                
                add_formatted_text(cp, full_body, base_font=latin_font, cs_font=cs_font, base_size=Pt(10.5), is_rtl=is_callout_rtl, base_dir=base_dir)
            else:
                bq_text = " ".join(bq_lines)
                is_bq_rtl = is_rtl_text(bq_text) or doc_is_rtl
                
                tbl = doc.add_table(rows=1, cols=1)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                if is_bq_rtl:
                    add_table_bidi_visual(tbl)
                cell = tbl.cell(0, 0)
                cell.width = Cm(usable_w)

                bdr_color = "475569" if is_formal else "0284C7"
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
                set_cell_borders_and_shading(cell, tcBorders, "F8FAFC")
                
                p = cell.paragraphs[0]
                p.paragraph_format.space_before = Pt(3)
                p.paragraph_format.space_after = Pt(3)
                p.paragraph_format.line_spacing = 1.2
                apply_rtl_if_needed(p, bq_text, align=WD_ALIGN_PARAGRAPH.RIGHT if is_bq_rtl else None, force=is_bq_rtl)
                add_formatted_text(p, bq_text, base_font=latin_font, cs_font=cs_font, base_size=Pt(10.5), is_rtl=is_bq_rtl, base_dir=base_dir)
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
                    cols = split_table_row(tline)
                    clean_rows.append(cols)
                    
                if clean_rows:
                    has_table_rtl = doc_is_rtl or any(is_rtl_text(c) for row in clean_rows for c in row)
                    if sep_raw:
                        col_aligns = parse_table_alignments(sep_raw, is_rtl=has_table_rtl)
                    num_cols = max(len(row) for row in clean_rows)
                    tbl = doc.add_table(rows=len(clean_rows), cols=num_cols)
                    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                    
                    if has_table_rtl:
                        add_table_bidi_visual(tbl)
                    
                    col_width = Cm(usable_w / num_cols)
                    for r_idx, row_data in enumerate(clean_rows):
                        row = tbl.rows[r_idx]
                        is_header = (r_idx == 0)
                        
                        for c_idx in range(num_cols):
                            val = row_data[c_idx] if c_idx < len(row_data) else ""
                            cell = row.cells[c_idx]
                            cell.width = col_width
                            
                            shd_color = ("374151" if is_formal else "0F172A") if is_header else ("F3F4F6" if (r_idx % 2 == 1 and is_formal) else ("F8FAFC" if r_idx % 2 == 1 else "FFFFFF"))
                            bdr_color = ("4B5563" if is_formal else "334155") if is_header else ("9CA3AF" if is_formal else "E2E8F0")
                            tcBorders = parse_xml(
                                r'<w:tcBorders %s>'
                                r'  <w:top w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'  <w:left w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'  <w:bottom w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'  <w:right w:val="single" w:sz="4" w:space="0" w:color="%s"/>'
                                r'</w:tcBorders>' % (nsdecls('w'), bdr_color, bdr_color, bdr_color, bdr_color)
                            )
                            set_cell_borders_and_shading(cell, tcBorders, shd_color)
                            
                            cp = cell.paragraphs[0]
                            cp.paragraph_format.space_before = Pt(3)
                            cp.paragraph_format.space_after = Pt(3)
                            cp.paragraph_format.line_spacing = 1.15
                            is_cell_rtl = is_rtl_text(val) if val else has_table_rtl
                            
                            if is_header:
                                cell_align = WD_ALIGN_PARAGRAPH.CENTER
                            elif c_idx < len(col_aligns) and col_aligns[c_idx] is not None:
                                cell_align = col_aligns[c_idx]
                            elif has_table_rtl or is_cell_rtl:
                                cell_align = WD_ALIGN_PARAGRAPH.RIGHT
                            else:
                                cell_align = WD_ALIGN_PARAGRAPH.LEFT
                                
                            if has_table_rtl or is_cell_rtl:
                                apply_rtl_if_needed(cp, val if is_cell_rtl else "متن", align=cell_align, line_spacing=1.15, force=has_table_rtl)
                            else:
                                cp.alignment = cell_align
                                
                            add_formatted_text(cp, val, base_font=latin_font, cs_font=cs_font, base_size=Pt(9.5 if is_header else 10), is_rtl=is_cell_rtl, base_dir=base_dir, max_image_cm=max(2.5, usable_w / max(1, num_cols) - 0.6))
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
            is_rtl = is_rtl_text(item_text) or doc_is_rtl
            if is_rtl:
                p.paragraph_format.right_indent = Cm(0.7 + 0.5 * indent_level)
                apply_rtl_if_needed(p, item_text, align=WD_ALIGN_PARAGRAPH.RIGHT, force=doc_is_rtl)
            else:
                p.paragraph_format.left_indent = Cm(0.7 + 0.5 * indent_level)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            
            box_run = p.add_run("☑  " if checked else "☐  ")
            box_run.bold = True
            set_run_fonts(box_run, latin_font="Arial", cs_font=cs_font, is_rtl=is_rtl)
            box_run.font.size = Pt(11)
            
            add_formatted_text(p, item_text, base_font=latin_font, cs_font=cs_font, base_size=Pt(11), is_rtl=is_rtl, base_dir=base_dir)
            i += 1
            continue

        # 8. Unordered Lists (* item, - item)
        list_match = re.match(r'^(\s*)[*\-–]\s+(.*)$', line)
        if list_match:
            indent_spaces = len(list_match.group(1).expandtabs(4))
            indent_level = min(indent_spaces // 2, 5)
            item_text = list_match.group(2).strip()
            
            p = doc.add_paragraph()
            is_rtl = is_rtl_text(item_text) or doc_is_rtl
            if is_rtl:
                p.paragraph_format.right_indent = Cm(0.7 + 0.5 * indent_level)
                apply_rtl_if_needed(p, item_text, align=WD_ALIGN_PARAGRAPH.RIGHT, force=doc_is_rtl)
            else:
                p.paragraph_format.left_indent = Cm(0.7 + 0.5 * indent_level)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            
            bullet_run = p.add_run("•  ")
            bullet_run.bold = True
            set_run_fonts(bullet_run, latin_font=latin_font, cs_font=cs_font, is_rtl=is_rtl)
            bullet_run.font.size = Pt(11)
            
            add_formatted_text(p, item_text, base_font=latin_font, cs_font=cs_font, base_size=Pt(11), is_rtl=is_rtl, base_dir=base_dir)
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
            is_rtl = is_rtl_text(item_text) or doc_is_rtl
            if is_rtl:
                p.paragraph_format.right_indent = Cm(0.7 + 0.5 * indent_level)
                apply_rtl_if_needed(p, item_text, align=WD_ALIGN_PARAGRAPH.RIGHT, force=doc_is_rtl)
            else:
                p.paragraph_format.left_indent = Cm(0.7 + 0.5 * indent_level)
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            
            num_run = p.add_run(f"\u200E{num_str}\u200E " if is_rtl else f"{num_str} ")
            num_run.bold = True
            set_run_fonts(num_run, latin_font=latin_font, cs_font=cs_font, is_rtl=is_rtl)
            num_run.font.size = Pt(11)
            
            add_formatted_text(p, item_text, base_font=latin_font, cs_font=cs_font, base_size=Pt(11), is_rtl=is_rtl, base_dir=base_dir)
            i += 1
            continue
            
        # 10. Regular Paragraphs
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.2
        is_rtl = is_rtl_text(stripped) or doc_is_rtl
        if is_rtl:
            apply_rtl_if_needed(p, stripped, align=WD_ALIGN_PARAGRAPH.RIGHT, force=doc_is_rtl)
        else:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            
        add_formatted_text(p, stripped, base_font=latin_font, cs_font=cs_font, base_size=Pt(11), is_rtl=is_rtl, base_dir=base_dir)
        i += 1

    # Atomic save with Word-safe fallback: a sibling "~$" owner file or a
    # PermissionError means the target is open, so write "<stem> (1).docx".
    return _save_docx_with_word_fallback(doc, output_docx_path)

def convert_docx_to_pdf_word(docx_path, pdf_path):
    """Try converting DOCX to PDF using native Word COM automation with guaranteed resource cleanup."""
    abs_docx = os.path.abspath(docx_path)
    abs_pdf = os.path.abspath(pdf_path)
    
    # Check if target PDF is locked by another process (e.g. Acrobat/PDF reader)
    if os.path.exists(abs_pdf):
        try:
            with open(abs_pdf, "r+b"):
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

def render_mermaid_to_png(diagram_code, output_png_path, font_size=18):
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
    scale_factor = 3.0
    
    html_content = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  @import url('https://fonts.googleapis.com/css2?family=Vazirmatn:wght@400;500;600;700&display=swap');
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
  .mermaid .node text,
  .mermaid .node foreignObject div,
  .mermaid .label text,
  .mermaid .label foreignObject div {{
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, sans-serif !important;
    font-size: {font_size}px !important;
    line-height: 1.5 !important;
    color: #0f172a !important;
    font-weight: 600 !important;
  }}
  .mermaid text {{
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, sans-serif !important;
    fill: #0f172a !important;
  }}
  .mermaid .edgeLabel text,
  .mermaid .edgeLabel foreignObject div {{
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, sans-serif !important;
    font-size: {max(10, int(font_size * 0.85))}px !important;
    color: #334155 !important;
    font-weight: 500 !important;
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
      fontSize: '{font_size}px',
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
{html.escape(diagram_code, quote=False)}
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
            f"--force-device-scale-factor={scale_factor}",
            "--window-size=2400,2400",
            "--virtual-time-budget=2500",
            f"--screenshot={raw_screenshot}",
            temp_html
        ]
        sub_kwargs = {"capture_output": True, "timeout": 20}
        if sys.platform.startswith('win'):
            sub_kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        res = subprocess.run(cmd, **sub_kwargs)
        if res.returncode == 0 and os.path.isfile(raw_screenshot):
            im = PILImage.open(raw_screenshot)
            bg = PILImage.new(im.mode, im.size, (255, 255, 255))
            diff = ImageChops.difference(im.convert("RGB"), bg)
            bbox = diff.getbbox()
            dpi_val = int(96 * scale_factor)
            if bbox:
                pad = int(16 * scale_factor)
                crop_box = (
                    max(0, bbox[0] - pad),
                    max(0, bbox[1] - pad),
                    min(im.size[0], bbox[2] + pad),
                    min(im.size[1], bbox[3] + pad)
                )
                cropped = im.crop(crop_box)
                cropped.save(abs_png, dpi=(dpi_val, dpi_val))
            else:
                im.save(abs_png, dpi=(dpi_val, dpi_val))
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


_SAFE_BARE_TAGS = frozenset({
    'br', 'b', 'strong', 'i', 'em', 'u', 's', 'strike', 'del',
    'sub', 'sup', 'code', 'kbd', 'mark', 'small', 'ins',
})
_ESCAPABLE_CHARS = frozenset('\\`*_{}[]()#+-.!<>|~')
_ESC_TOKEN_START = '\ue100'
_ESC_TOKEN_END = '\ue101'
_TAG_TOKEN_START = '\ue200'
_TAG_TOKEN_END = '\ue201'
_MATH_TOKEN_START = '\ue300'
_MATH_TOKEN_END = '\ue301'


def _safe_href(url):
    """Neutralise unsafe schemes and quote characters in a Markdown link target."""
    u = url.strip()
    u = re.sub(r'[\x00-\x1f\x7f]', '', u)
    u = u.replace('"', '%22').replace("'", '%27')
    probe = html.unescape(u).strip().lower()
    if probe.startswith(('javascript:', 'vbscript:', 'data:text/html', 'data:image/svg')):
        return '#'
    return u


def _is_safe_bare_tag(tag):
    m = re.fullmatch(r'</?([A-Za-z][A-Za-z0-9]*)\s*/?>', tag)
    return bool(m and m.group(1).lower() in _SAFE_BARE_TAGS)


def _format_html_inlines(text, base_dir=None):
    """Formats markdown inlines into rich HTML with strict bi-directional isolation and badge support."""
    if not text:
        return ""

    # 0. Protect backslash escapes (e.g. \* or \#) so they render literally.
    protected_escapes = []

    def _save_escape(m):
        idx = len(protected_escapes)
        protected_escapes.append(m.group(1))
        return f"{_ESC_TOKEN_START}{idx}{_ESC_TOKEN_END}"

    text = re.sub(r'\\([\\`*_{}\[\]()#+\-.!<>|~$])', _save_escape, text)

    # 1. Protect a small allow-list of bare formatting tags. Any tag with
    # attributes (and any other tag) is deliberately left in the text so the
    # HTML escaping below renders it literally instead of executing it.
    protected_tags = []

    def _save_tag(m):
        tag = m.group(0)
        if not _is_safe_bare_tag(tag):
            return tag
        idx = len(protected_tags)
        protected_tags.append(tag)
        return f"{_TAG_TOKEN_START}{idx}{_TAG_TOKEN_END}"

    text = re.sub(r'</?[a-zA-Z][^>]*>', _save_tag, text)

    # 1.5 Protect inline math ($...$) before HTML entity escaping
    protected_math = []

    def _save_math(m):
        math_content = m.group(1)
        if re.match(r'^\d+(\.\d+)?\s+and\s+', math_content):
            return m.group(0)
        if math_content.startswith(' ') or math_content.endswith(' '):
            return m.group(0)
        idx = len(protected_math)
        protected_math.append(math_content)
        return f"{_MATH_TOKEN_START}{idx}{_MATH_TOKEN_END}"

    text = re.sub(r'(?<!\\)\$((?:\\\$|[^\$\n])+?)(?<!\\)\$', _save_math, text)

    # 2. Escape standard HTML entities
    text = text.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')

    # 3. Inline code: `code` with strict isolation
    def _code_repl(m):
        code_body = m.group(1)
        return f'<code dir="ltr" class="ltr-isolate">{code_body}</code>'

    text = re.sub(r'`(.*?)`', _code_repl, text)

    # 4. Inline math: restore as KaTeX container
    for idx, math_content in enumerate(protected_math):
        esc_attr = html.escape(math_content, quote=True)
        text = text.replace(
            f"{_MATH_TOKEN_START}{idx}{_MATH_TOKEN_END}",
            f'<span class="katex-inline ltr-isolate" dir="ltr" data-math="{esc_attr}">{esc_attr}</span>',
        )

    # 5. Inline images: ![alt](path) (resolved against the source document)
    def _img_repl(m):
        alt_text = m.group(1)
        src = m.group(2).strip()
        safe_alt = alt_text.replace('"', '&quot;')
        if src.lower().startswith(('http://', 'https://', 'data:image/')):
            return f'<img src="{src.replace(chr(34), "%22")}" alt="{safe_alt}" class="inline-img" />'
        if not base_dir:
            return m.group(0)
        full_path = src if os.path.isabs(src) else os.path.normpath(os.path.join(base_dir, src))
        if not os.path.isfile(full_path):
            return m.group(0)
        try:
            from pathlib import Path as _Path
            uri = _Path(os.path.abspath(full_path)).as_uri()
        except Exception:
            uri = "file:///" + os.path.abspath(full_path).replace("\\", "/")
        return f'<img src="{uri}" alt="{safe_alt}" class="inline-img" />'

    text = re.sub(r'!\[([^\]]*)\]\(([^)\n]+)\)', _img_repl, text)

    # 6. Links: [text](url), allowing one level of balanced parentheses in the URL
    def _link_repl(m):
        link_text = m.group(1)
        href = _safe_href(m.group(2))
        return f'<a href="{href}">{link_text}</a>'

    text = re.sub(r'\[([^\]]*)\]\(((?:[^()]|\([^()]*\))*)\)', _link_repl, text)

    # 7. Automatic Pill Badges: [Keyword] (not followed by '(')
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

    # 8. Text formatting: bold, italic, strikethrough
    text = re.sub(r'\*\*\*(.*?)\*\*\*', r'<strong><em>\1</em></strong>', text)
    text = re.sub(r'___(.*?)___', r'<strong><em>\1</em></strong>', text)
    text = re.sub(r'\*\*(.*?)\*\*', r'<strong>\1</strong>', text)
    text = re.sub(r'__(.*?)__', r'<strong>\1</strong>', text)
    text = re.sub(r'\*(.*?)\*', r'<em>\1</em>', text)
    text = re.sub(r'_(.*?)_', r'<em>\1</em>', text)
    text = re.sub(r'~~(.*?)~~', r'<del>\1</del>', text)

    # 9. Isolated Latin terms inside parentheses in Persian text (prevents parentheses flipping)
    text = re.sub(r'\(([A-Za-z0-9_\-\.]{2,30})\)', r'(<span class="ltr-isolate" dir="ltr">\1</span>)', text)

    # 10. Restore allow-listed HTML tags
    for idx, orig_tag in enumerate(protected_tags):
        text = text.replace(f"{_TAG_TOKEN_START}{idx}{_TAG_TOKEN_END}", orig_tag)

    # 11. Restore backslash escapes as literal characters
    for idx, char in enumerate(protected_escapes):
        text = text.replace(
            f"{_ESC_TOKEN_START}{idx}{_ESC_TOKEN_END}",
            html.escape(char, quote=False),
        )

    return text


def _render_html_table(table_lines, base_dir=None):
    """Parses markdown table into an executive HTML table with alignment, zebra striping and dark navy header."""
    rows = []
    alignments = []
    for l in table_lines:
        if re.match(r'^\|(?:\s*:?-+:?\s*\|)+$', l):
            parts = split_table_row(l)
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
            
        cols = split_table_row(l)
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
            html.append(f'<{tag}{style_attr}{cell_dir}>{_format_html_inlines(cell, base_dir)}</{tag}>')
            
        html.append("</tr>")
        if idx == 0:
            html.append("</thead>")
            
    if len(rows) > 1:
        html.append("</tbody>")
    html.append("</table></div>")
    return "".join(html)

def _render_html_list(items):
    """Render nested HTML lists from (level, ordered, html_text, dir_attr) tuples."""
    out = []
    stack = []  # (level, tag)
    for level, ordered, text, dir_attr in items:
        tag = 'ol' if ordered else 'ul'
        while stack and level < stack[-1][0]:
            _, open_tag = stack.pop()
            out.append(f'</li></{open_tag}>')
        if stack and level == stack[-1][0]:
            if tag != stack[-1][1]:
                _, open_tag = stack.pop()
                out.append(f'</li></{open_tag}><{tag}>')
                stack.append((level, tag))
            else:
                out.append('</li>')
        else:
            out.append(f'<{tag}>')
            stack.append((level, tag))
        out.append(f'<li {dir_attr}>{text}')
    while stack:
        _, open_tag = stack.pop()
        out.append(f'</li></{open_tag}>')
    return ''.join(out)


def _render_callout_or_blockquote(bq_lines, base_dir=None):
    """Renders GitHub-style callout boxes or formal styled blockquotes."""
    if not bq_lines:
        return ""
    
    first_line = bq_lines[0].strip()
    callout_match = re.match(r'^\[!(NOTE|INFO|WARNING|CAUTION|DANGER|TIP|IMPORTANT)\]\s*(.*)$', first_line, re.IGNORECASE)
    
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
            'IMPORTANT': ('important', '🟣', 'مهم', 'Important'),
        }
        type_class, icon, title_fa, title_en = type_map.get(ctype, ('note', 'ℹ️', 'یادداشت', 'Note'))
        
        full_body_text = " ".join(body_lines)
        is_rtl = is_rtl_text(full_body_text) if full_body_text else True
        title = title_fa if is_rtl else title_en
        dir_attr = 'dir="rtl"' if is_rtl else 'dir="ltr"'
        
        content_html = "".join(f"<p>{_format_html_inlines(l, base_dir)}</p>" for l in body_lines if l.strip())
        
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
        content_html = "".join(f"<p>{_format_html_inlines(l, base_dir)}</p>" for l in bq_lines if l.strip())
        return f'<blockquote class="formal-quote" {dir_attr}>{content_html}</blockquote>'

def _render_document_title(h1_text, base_dir=None):
    """Renders the primary document H1 title cleanly without artificial badges or metadata."""
    clean_h1 = re.sub(r'^[:\s\-]+', '', h1_text).strip()
    is_rtl = is_rtl_text(clean_h1)
    dir_attr = 'dir="rtl"' if is_rtl else 'dir="ltr"'
    return f'<header class="doc-header" {dir_attr}><h1 class="document-title">{_format_html_inlines(clean_h1, base_dir)}</h1></header>'


_PDF_MARGIN_BOX_CSS = """  @bottom-center {
    content: counter(page) " / " counter(pages);
    font-family: 'Vazirmatn', 'Segoe UI', Tahoma, sans-serif;
    font-size: 8.5pt;
    color: #64748b;
  }"""


def build_pdf_page_css(target_preset="mobile"):
    """Return the Chromium ``@page`` rule for a device preset.

    Margin boxes do not inherit body fonts, so ``@bottom-center`` declares its
    own font-family explicitly.
    """
    if str(target_preset).lower() == "a4":
        margins = "18mm 20mm"
    else:  # mobile/tablet friendly (default)
        margins = "10mm 11mm 14mm 11mm"
    return "@page {\n  size: %s;\n  margin: %s;\n%s\n}" % (
        "A4 portrait" if str(target_preset).lower() == "a4" else "155mm 235mm",
        margins,
        _PDF_MARGIN_BOX_CSS,
    )


# Backwards-compatible private alias used by older integrations/tests.
_pdf_page_css = build_pdf_page_css


def _clean_heading_for_bookmark(text):
    """Reduce inline Markdown/HTML to the plain text that appears in the PDF."""
    text = re.sub(r'!\[([^\]]*)\]\([^)]*\)', r'\1', text or "")
    text = re.sub(r'\[([^\]]*)\]\([^)]*\)', r'\1', text)
    text = re.sub(r'`([^`]*)`', r'\1', text)
    text = re.sub(r'<[^>]+>', '', text)
    text = re.sub(r'[*_~]{1,3}', '', text)
    text = html.unescape(text)
    return re.sub(r'\s+', ' ', text).strip()


def _normalize_pdf_match_text(text):
    """Normalize PDF-extracted text for tolerant, Unicode-safe heading matching."""
    text = unicodedata.normalize("NFKC", text or "")
    # Drop format controls such as ZWNJ/ZWJ/bidi marks, then collapse whitespace.
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Cf")
    return re.sub(r"\s+", " ", text).strip().casefold()


def inject_pdf_bookmarks(pdf_path, headings):
    """Inject clickable H1-H3 outline bookmarks into an existing PDF.

    ``headings`` is an iterable of ``(level, title)`` pairs. Page numbers are
    resolved by matching normalized heading text against pypdf-extracted page
    text. If a heading cannot be found verbatim, it inherits the most recently
    matched page so the outline stays coherent. Returns ``True`` on success and
    ``False`` (without raising) when pypdf is unavailable or post-processing
    fails.
    """
    normalized_headings = []
    for item in headings or []:
        try:
            level, title = item
            level = int(level)
        except (TypeError, ValueError):
            continue
        title = _clean_heading_for_bookmark(str(title))
        if title and 1 <= level <= 3:
            normalized_headings.append((level, title))

    if not normalized_headings:
        return False

    try:
        from pypdf import PdfReader, PdfWriter
    except Exception:
        print("    [!] pypdf is not installed; skipping PDF outline bookmarks.")
        return False

    abs_pdf = os.path.abspath(pdf_path)
    temp_pdf = None
    try:
        reader = PdfReader(abs_pdf)
        page_count = len(reader.pages)
        if page_count == 0:
            return False

        page_texts = []
        for page in reader.pages:
            try:
                page_texts.append(_normalize_pdf_match_text(page.extract_text() or ""))
            except Exception:
                page_texts.append("")

        writer = PdfWriter()
        writer.append(reader)

        last_page = 0
        parents = {}
        for level, title in normalized_headings:
            target = _normalize_pdf_match_text(title)
            matched_page = None
            if target:
                # Search forward from the last hit; documents are consumed in order.
                for page_index in range(last_page, page_count):
                    if target in page_texts[page_index]:
                        matched_page = page_index
                        break
            if matched_page is None:
                matched_page = last_page
            else:
                last_page = matched_page

            parent = None
            for parent_level in range(level - 1, 0, -1):
                if parent_level in parents:
                    parent = parents[parent_level]
                    break

            dest = writer.add_outline_item(
                title, matched_page, parent=parent, is_open=True
            )
            parents[level] = dest
            for deeper_level in [k for k in parents if k > level]:
                del parents[deeper_level]

        fd, temp_pdf = tempfile.mkstemp(
            prefix=".mdconv-bookmarks-", suffix=".pdf", dir=os.path.dirname(abs_pdf) or "."
        )
        os.close(fd)
        with open(temp_pdf, "wb") as out_file:
            writer.write(out_file)
        writer.close()
        os.replace(temp_pdf, abs_pdf)
        temp_pdf = None
        return True
    except Exception as exc:
        print(f"    [!] Could not add PDF outline bookmarks: {exc}")
        return False
    finally:
        if temp_pdf and os.path.exists(temp_pdf):
            try:
                os.remove(temp_pdf)
            except OSError:
                pass


# Backwards-compatible private alias.
_inject_pdf_bookmarks = inject_pdf_bookmarks


def convert_md_to_pdf_edge(md_content, pdf_path, base_dir=".", target_preset="mobile", theme="graphic", mermaid_font_size=18):
    """
    Renders high-fidelity vector PDF from Markdown using Edge/Chrome headless.
    Supports 'graphic' (Modern Vazirmatn tech look) and 'classic' (Formal Times New Roman / Nazanin look).
    """
    is_formal = str(theme).lower() in ("classic", "formal", "word")
    browser_exe = find_headless_browser()
    if not browser_exe:
        print("    [!] No supported Chromium browser (Edge/Chrome/Brave) found for graphic PDF rendering.")
        return False

    abs_pdf = os.path.abspath(pdf_path)
    if os.path.exists(abs_pdf):
        try:
            with open(abs_pdf, "r+b"):
                pass
        except IOError:
            print(f"    [!] Destination PDF is locked by another program: {os.path.basename(abs_pdf)}")
            print("        Please close the open PDF file in your viewer and retry.")
            return False

    # Configure device preset (@page and font size). The @page @bottom-center
    # margin box renders "page / pages" while --no-pdf-header-footer keeps the
    # browser's default URL/date headers suppressed.
    page_css = build_pdf_page_css(target_preset)
    base_font_size = "10.5pt" if target_preset == "a4" else "11pt"

    lines = md_content.splitlines()
    i = 0
    n = len(lines)
    html_body = []
    h1_encountered = False
    has_mermaid = False
    pdf_headings = []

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
                escaped_diagram = html.escape(diagram_code, quote=False)
                html_body.append(f'<div class="mermaid-wrap"><pre class="mermaid">\n{escaped_diagram}\n</pre></div>')
            elif fence_lang in ('math', 'latex', 'katex'):
                math_code = "\n".join(code_lines).strip()
                esc_math = html.escape(math_code, quote=True)
                html_body.append(f'<div class="katex-display ltr-isolate" dir="ltr" data-math="{esc_math}"></div>')
            else:
                code_text = "\n".join(code_lines).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
                html_body.append(f"<pre><code>{code_text}</code></pre>")
            continue
            
        # Block math: $$ ... $$
        if stripped.startswith('$$'):
            math_lines = []
            if stripped == '$$':
                i += 1
                while i < n and lines[i].strip() != '$$':
                    math_lines.append(lines[i])
                    i += 1
                if i < n and lines[i].strip() == '$$':
                    i += 1
                block_latex = "\n".join(math_lines).strip()
            elif stripped.endswith('$$') and len(stripped) > 4:
                block_latex = stripped[2:-2].strip()
                i += 1
            else:
                rest = stripped[2:].strip()
                if rest:
                    math_lines.append(rest)
                i += 1
                while i < n and not lines[i].strip().endswith('$$'):
                    math_lines.append(lines[i])
                    i += 1
                if i < n:
                    last_line = lines[i].strip()
                    end_rest = last_line[:-2].strip()
                    if end_rest:
                        math_lines.append(end_rest)
                    i += 1
                block_latex = "\n".join(math_lines).strip()
            esc_latex = html.escape(block_latex, quote=True)
            html_body.append(f'<div class="katex-display ltr-isolate" dir="ltr" data-math="{esc_latex}"></div>')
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
                
            try:
                from pathlib import Path as _Path
                file_url = _Path(os.path.abspath(full_img_path)).as_uri()
            except Exception:
                file_url = "file:///" + os.path.abspath(full_img_path).replace("\\", "/")
            safe_alt = html.escape(alt_text, quote=True)
            caption_html = f'<figcaption class="img-caption">{_format_html_inlines(alt_text, base_dir)}</figcaption>' if alt_text else ''
            html_body.append(f'<figure class="img-container"><img src="{file_url}" alt="{safe_alt}" />{caption_html}</figure>')
            i += 1
            continue
            
        # 4. Tables (| ... |)
        if stripped.startswith('|') and stripped.endswith('|'):
            table_lines = []
            while i < n and lines[i].strip().startswith('|') and lines[i].strip().endswith('|'):
                table_lines.append(lines[i].strip())
                i += 1
            html_body.append(_render_html_table(table_lines, base_dir))
            continue
            
        # 5. Blockquotes and GitHub Callouts (> ...)
        if stripped.startswith('>'):
            bq_lines = []
            while i < n and lines[i].strip().startswith('>'):
                bq_lines.append(re.sub(r'^>\s?', '', lines[i].strip()))
                i += 1
            html_body.append(_render_callout_or_blockquote(bq_lines, base_dir))
            continue
            
        # 6. Headings (# H1 to ###### H6)
        heading_match = re.match(r'^(#{1,6})\s+(.*)$', stripped)
        if heading_match:
            level = len(heading_match.group(1))
            heading_text = heading_match.group(2).strip()
            pdf_headings.append((level, heading_text))
            dir_attr = 'dir="rtl"' if is_rtl_text(heading_text) else 'dir="ltr"'
            
            if level == 1:
                if not h1_encountered:
                    html_body.append(_render_document_title(heading_text, base_dir))
                    h1_encountered = True
                else:
                    html_body.append(f'<div class="section-h1-container" {dir_attr}><h1 class="section-h1">{_format_html_inlines(heading_text, base_dir)}</h1></div>')
            else:
                html_body.append(f'<h{level} {dir_attr}>{_format_html_inlines(heading_text, base_dir)}</h{level}>')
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
                task_items.append(f'<div class="task-item" {tdir}><span class="{chk_cls}">{chk_mark}</span><span>{_format_html_inlines(ttext, base_dir)}</span></div>')
                i += 1
            html_body.append(f'<div class="task-list">{"".join(task_items)}</div>')
            continue
            
        # 8. Lists (Unordered & Ordered, with nesting)
        list_start = re.match(r'^(\s*)([-*–]|\d+[.)])\s+(.*)$', line)
        if list_start and not re.match(r'^\s*[-*–]\s+\[[ xX]\]', line):
            items = []
            while i < n:
                if re.match(r'^\s*[-*–]\s+\[[ xX]\]', lines[i]):
                    break
                m = re.match(r'^(\s*)([-*–]|\d+[.)])\s+(.*)$', lines[i])
                if not m:
                    break
                indent = len(m.group(1).expandtabs(4))
                level = min(indent // 2, 5)
                ordered = m.group(2)[0].isdigit()
                item_text = m.group(3).strip()
                ldir = 'dir="rtl"' if is_rtl_text(item_text) else 'dir="ltr"'
                items.append((level, ordered, _format_html_inlines(item_text, base_dir), ldir))
                i += 1
            html_body.append(_render_html_list(items))
            continue
            
        # 9. Standard Paragraph
        dir_attr = 'dir="rtl"' if is_rtl_text(stripped) else 'dir="ltr"'
        html_body.append(f'<p {dir_attr}>{_format_html_inlines(stripped, base_dir)}</p>')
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
      fontSize: '{mermaid_font_size}px',
      primaryColor: '#e0f2fe',
      primaryBorderColor: '#0284c7',
      primaryTextColor: '#0f172a',
      lineColor: '#475569',
      secondaryColor: '#f1f5f9',
      tertiaryColor: '#f8fafc'
    }}
  }});
</script>"""

    # KaTeX Offline Math Assets
    base_app_dir = os.path.dirname(os.path.abspath(__file__))
    local_katex_js = os.path.join(base_app_dir, "katex.min.js")
    local_katex_css = os.path.join(base_app_dir, "katex.min.css")
    local_fonts = os.path.join(base_app_dir, "fonts")

    katex_head = ""
    katex_script = ""
    if os.path.isfile(local_katex_js) and os.path.isfile(local_katex_css):
        fonts_url = ("file:///" + local_fonts.replace("\\", "/") + "/").replace(" ", "%20")
        try:
            with open(local_katex_css, "r", encoding="utf-8") as f:
                css_content = f.read().replace("url(fonts/", f"url({fonts_url}")
            with open(local_katex_js, "r", encoding="utf-8") as f:
                js_content = f.read()
            katex_head = f"<style>\n{css_content}\n</style>\n<script>\n{js_content}\n</script>"
            katex_script = """<script>
document.querySelectorAll('.katex-display[data-math]').forEach(function(el) {
  try {
    katex.render(el.getAttribute('data-math'), el, { displayMode: true, throwOnError: false });
  } catch(e) {
    el.textContent = el.getAttribute('data-math');
  }
});
document.querySelectorAll('.katex-inline[data-math]').forEach(function(el) {
  try {
    katex.render(el.getAttribute('data-math'), el, { displayMode: false, throwOnError: false });
  } catch(e) {
    el.textContent = el.getAttribute('data-math');
  }
});
</script>"""
        except Exception:
            katex_head = ""
            katex_script = ""

    formal_theme_css = """
  /* Formal Classic Theme Overrides */
  body {
    font-family: 'Times New Roman', 'B Nazanin', 'Nazanin', 'Vazirmatn', 'Lotus', serif !important;
    color: #111827 !important;
  }
  .doc-header {
    margin: 0 0 24px 0 !important;
    padding-bottom: 12px !important;
    border-bottom: 2px solid #1f2937 !important;
  }
  .document-title {
    font-size: 18pt !important;
    color: #111827 !important;
    font-weight: 700 !important;
    border-bottom: none !important;
    padding-bottom: 0 !important;
    text-align: center !important;
  }
  .section-h1 {
    font-size: 15pt !important;
    color: #111827 !important;
    font-weight: 700 !important;
    border-bottom: 1.5px solid #374151 !important;
  }
  h2 {
    background-color: transparent !important;
    color: #111827 !important;
    font-size: 13pt !important;
    font-weight: 700 !important;
    border-radius: 0 !important;
  }
  [dir="rtl"] h2, h2[dir="rtl"] {
    border-right: 4px solid #1f2937 !important;
    border-left: none !important;
    padding-right: 8px !important;
  }
  [dir="ltr"] h2, h2[dir="ltr"] {
    border-left: 4px solid #1f2937 !important;
    border-right: none !important;
    padding-left: 8px !important;
  }
  h3 {
    color: #1f2937 !important;
    font-size: 12pt !important;
    font-weight: 700 !important;
  }
  .callout {
    background-color: #f9fafb !important;
    border-color: #374151 !important;
    color: #111827 !important;
    border-radius: 4px !important;
    box-shadow: none !important;
  }
  .callout-header {
    color: #111827 !important;
  }
  .callout-title {
    color: #111827 !important;
  }
  .callout-note, .callout-warning, .callout-danger, .callout-tip {
    background-color: #f9fafb !important;
    border-color: #374151 !important;
    color: #111827 !important;
  }
  .table-wrap {
    border: 1px solid #6b7280 !important;
    border-radius: 4px !important;
  }
  th {
    background-color: #374151 !important;
    color: #ffffff !important;
    border: 1px solid #4b5563 !important;
    font-size: 9.5pt !important;
  }
  th, td {
    border: 1px solid #9ca3af !important;
  }
  tbody tr:nth-child(even) {
    background-color: #f9fafb !important;
  }
  .badge {
    background-color: #f3f4f6 !important;
    color: #111827 !important;
    border: 1px solid #9ca3af !important;
    border-radius: 4px !important;
  }
  p[dir="rtl"], [dir="rtl"] p {
    text-align: right !important;
    direction: rtl !important;
  }
""" if is_formal else ""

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
  
  /* Document Title & Headings */
  .doc-header {{
    margin: 0 0 20px 0;
    page-break-inside: avoid;
  }}
  .document-title {{
    font-size: 19pt;
    color: #0f172a;
    font-weight: 800;
    margin: 0;
    padding-bottom: 8px;
    border-bottom: 2.5px solid #2563eb;
    line-height: 1.4;
    page-break-after: avoid;
  }}
  [dir="rtl"] .document-title {{ text-align: right; }}
  [dir="ltr"] .document-title {{ text-align: left; }}
  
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
    line-height: var(--line-height);
  }}
  p[dir="rtl"], [dir="rtl"] p {{
    text-align: right !important;
    direction: rtl !important;
  }}
  p[dir="ltr"], [dir="ltr"] p {{
    text-align: left !important;
    direction: ltr !important;
  }}
  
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
  .callout-important {{
    background-color: #f5f3ff;
    border-color: #7c3aed;
    color: #5b21b6;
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
  .katex, .katex-display {{
    direction: ltr !important;
    unicode-bidi: isolate !important;
  }}
  .katex-display {{
    margin: 14px 0 !important;
    text-align: center !important;
  }}
  .katex-inline {{
    display: inline-block !important;
    direction: ltr !important;
    unicode-bidi: isolate !important;
    vertical-align: middle !important;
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
  img.inline-img {{
    display: inline-block;
    margin: 2px 4px;
    max-height: 4.5em;
    vertical-align: middle;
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
  .mermaid .node text,
  .mermaid .node foreignObject div,
  .mermaid text {{
    font-size: {mermaid_font_size}px !important;
  }}
  .mermaid .edgeLabel,
  .mermaid .edgeLabel rect + g text {{
    font-size: {max(9, int(mermaid_font_size * 0.85))}px !important;
  }}
  {formal_theme_css}
</style>
{katex_head}
</head>
<body>
{''.join(html_body)}
{mermaid_script}
{katex_script}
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
            "--no-pdf-header-footer",
            "--run-all-compositor-stages-before-draw",
            "--virtual-time-budget=2000",
            f"--print-to-pdf={abs_pdf}",
            temp_html
        ]
        sub_kwargs = {"capture_output": True, "timeout": 30}
        if sys.platform.startswith('win'):
            sub_kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        res = subprocess.run(cmd, **sub_kwargs)
        pdf_ok = res.returncode == 0 and os.path.exists(abs_pdf)
        if pdf_ok and pdf_headings:
            # pypdf adds a clickable H1-H3 outline without Chromium's tagged-PDF bloat.
            inject_pdf_bookmarks(abs_pdf, pdf_headings)
        return pdf_ok
    except Exception as e:
        print(f"    [!] Headless browser PDF rendering error: {e}")
        return False
    finally:
        if os.path.exists(temp_html):
            try:
                os.remove(temp_html)
            except Exception:
                pass

def invert_mermaid_direction(text):
    """
    Replaces vertical flowchart directions (TD/TB) with Bottom-to-Top (BT).
    Leaves horizontal flowcharts (LR/RL) untouched.
    """
    def replacer(match):
        code = match.group(1)
        new_code = re.sub(r'^(graph|flowchart)\s+(TD|TB)\b', r'\1 BT', code, flags=re.MULTILINE | re.IGNORECASE)
        new_code = re.sub(r'^(graph|flowchart)\s*$', r'\1 BT', new_code, flags=re.MULTILINE | re.IGNORECASE)
        return f"```mermaid{new_code}```"
    return re.sub(r'```mermaid\b([\s\S]*?)```', replacer, text)


def convert_markdown_file(input_file, engine="graphic", target="mobile", export_docx=True, export_pdf=True, theme=None, mermaid_bt=False, mermaid_font_size=18, output_base=None):
    """
    Converts a single markdown file to DOCX and/or vector PDF.
    Supports 'graphic' (Modern Vazirmatn style) and 'classic' (Formal Times New Roman / Nazanin style).
    PDF generation uses the high-fidelity headless Chromium engine, with Word COM as fallback.
    output_base optionally overrides the output path without an extension.
    """
    if not export_docx and not export_pdf:
        print(f"[md_Converter] No output formats selected for {os.path.basename(input_file)}.")
        return None, None

    input_file = os.path.abspath(input_file)
    if not os.path.exists(input_file):
        print(f"[ERROR] File not found: {input_file}")
        return None, None

    if output_base:
        base_name = os.path.abspath(output_base)
        if base_name.lower().endswith((".docx", ".pdf")):
            base_name = os.path.splitext(base_name)[0]
    else:
        base_name = os.path.splitext(input_file)[0]
    out_docx = base_name + ".docx"
    out_pdf = base_name + ".pdf"
    out_dir = os.path.dirname(out_docx)
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    
    # Resolve theme from engine or explicit theme argument
    if theme is None:
        theme = "classic" if str(engine).lower() in ("classic", "formal", "word") else "graphic"
    is_formal = theme in ("classic", "formal")
    theme_label = "Formal Classic" if is_formal else "Modern Graphic"
    
    print(f"\n[md_Converter] Processing: {os.path.basename(input_file)}")
    formats_str = "+".join(filter(None, ["DOCX" if export_docx else None, "PDF" if export_pdf else None]))
    print(f"               Style: {theme_label} | Preset: {target.upper()} | Outputs: {formats_str}")
    
    with open(input_file, "r", encoding="utf-8-sig", errors="replace") as f:
        md_text = f.read()

    if mermaid_bt:
        md_text = invert_mermaid_direction(md_text)
        
    docx_generated = False
    temp_docx_created = False
    docx_error = None
    docx_output_path = out_docx

    # 1. Generate DOCX if requested. A DOCX failure must not block PDF generation.
    if export_docx:
        print(f" -> Generating DOCX ({theme_label}): {os.path.basename(out_docx)}...")
        try:
            written_docx = parse_markdown_to_docx(md_text, out_docx, target=target, theme=theme, mermaid_font_size=mermaid_font_size, source_dir=os.path.dirname(input_file))
            docx_output_path = os.path.abspath(os.fspath(written_docx)) if isinstance(written_docx, (str, os.PathLike)) else out_docx
            docx_generated = True
            print("    [OK] DOCX generated successfully.")
        except Exception as exc:
            docx_error = exc
            print(f"    [Error] DOCX generation failed: {exc}")
            
    # 2. Generate PDF if requested
    pdf_ok = False
    if export_pdf:
        print(f" -> Generating PDF ({theme_label}): {os.path.basename(out_pdf)}...")
        
        # Primary vector engine: Headless Edge/Chrome with modern or formal CSS theme
        pdf_ok = convert_md_to_pdf_edge(md_text, out_pdf, base_dir=os.path.dirname(input_file), target_preset=target, theme=theme, mermaid_font_size=mermaid_font_size)
        
        if not pdf_ok:
            print("    [Notice] Browser headless PDF engine unavailable or failed. Attempting Word COM fallback...")
            if not docx_generated:
                try:
                    written_docx = parse_markdown_to_docx(md_text, out_docx, target=target, theme=theme, mermaid_font_size=mermaid_font_size, source_dir=os.path.dirname(input_file))
                    docx_output_path = os.path.abspath(os.fspath(written_docx)) if isinstance(written_docx, (str, os.PathLike)) else out_docx
                    docx_generated = True
                    if not export_docx:
                        temp_docx_created = True
                except Exception as exc:
                    docx_error = exc
                    print(f"    [Error] DOCX fallback generation failed: {exc}")
            if docx_generated:
                pdf_ok = convert_docx_to_pdf_word(docx_output_path, out_pdf)
                
        if pdf_ok:
            print("    [OK] PDF generated successfully.")
        else:
            print("    [!] Could not generate PDF automatically. You can export PDF directly from Word.")

    if docx_error is not None and not docx_generated and not pdf_ok:
        raise docx_error

    # Cleanup temporary DOCX if user did not request DOCX output
    if temp_docx_created and docx_output_path and os.path.exists(docx_output_path):
        try:
            os.remove(docx_output_path)
        except Exception:
            pass

    final_docx = docx_output_path if (export_docx and docx_generated and os.path.exists(docx_output_path)) else None
    final_pdf = out_pdf if (export_pdf and pdf_ok and os.path.exists(out_pdf)) else None
    return final_docx, final_pdf

def _collect_inputs(raw_inputs, recursive=False, to_md=False, exclude_archive=False):
    """Expand file and directory paths into a deduplicated list of target files."""
    exts = (".docx",) if to_md else (".md", ".markdown")
    collected = []
    seen = set()

    def _add_file(path):
        ap = os.path.abspath(path)
        name = os.path.basename(ap)
        if name.startswith("~$"):
            return
        if ap not in seen:
            seen.add(ap)
            collected.append(ap)

    for item in raw_inputs:
        if os.path.isfile(item):
            _add_file(item)
        elif os.path.isdir(item):
            if recursive:
                for root, dirs, filenames in os.walk(item):
                    if exclude_archive:
                        dirs[:] = [d for d in dirs if d.lower() not in ("archive", "_archive")]
                    for fname in sorted(filenames):
                        if fname.lower().endswith(exts):
                            _add_file(os.path.join(root, fname))
            else:
                for fname in sorted(os.listdir(item)):
                    fpath = os.path.join(item, fname)
                    if os.path.isfile(fpath) and fname.lower().endswith(exts):
                        _add_file(fpath)
    return collected


def parse_cli_args(argv):
    """
    Parses CLI flags and collects file/directory inputs.
    Returns a dict of options, or None if --help was requested.
    """
    opts = {
        "engine": "graphic",
        "target": "mobile",
        "export_docx": True,
        "export_pdf": True,
        "inputs": [],
        "is_gui": False,
        "is_edit": False,
        "mermaid_bt": False,
        "mermaid_font_size": 18,
        "recursive": False,
        "to_md": False,
        "skip_existing": False,
        "exclude_archive": False,
        "output": None,
        "json_output": False,
    }

    i = 1
    while i < len(argv):
        arg = argv[i].strip().strip('"').strip("'")
        if not arg:
            i += 1
            continue

        if arg in ('-h', '--help', '/?'):
            return None

        if arg == '--gui':
            opts["is_gui"] = True
        elif arg in ('--edit', '-e'):
            opts["is_edit"] = True
        elif arg.startswith('--edit='):
            opts["is_edit"] = True
            val = arg.split('=', 1)[1].strip().strip('"').strip("'")
            if os.path.exists(val):
                opts["inputs"].append(os.path.abspath(val))
        elif arg in ('-r', '--recursive'):
            opts["recursive"] = True
        elif arg == '--to-md':
            opts["to_md"] = True
        elif arg in ('--skip-existing', '--if-missing'):
            opts["skip_existing"] = True
        elif arg == '--exclude-archive':
            opts["exclude_archive"] = True
        elif arg == '--json':
            opts["json_output"] = True
        elif arg.startswith(('--output=', '-o=')):
            opts["output"] = os.path.abspath(arg.split('=', 1)[1].strip().strip('"').strip("'"))
        elif arg in ('--output', '-o') and i + 1 < len(argv):
            opts["output"] = os.path.abspath(argv[i + 1].strip().strip('"').strip("'"))
            i += 1
        elif arg in ('--mermaid-bt', '--bt'):
            opts["mermaid_bt"] = True
        elif arg.startswith(('--mermaid-font-size=', '--font-size=')):
            try:
                opts["mermaid_font_size"] = int(arg.split('=', 1)[1].strip())
            except ValueError:
                pass
        elif arg in ('--mermaid-font-size', '--font-size') and i + 1 < len(argv):
            try:
                opts["mermaid_font_size"] = int(argv[i + 1].strip())
                i += 1
            except ValueError:
                pass
        elif arg.startswith('--target='):
            val = arg.split('=', 1)[1].strip().lower()
            if val in ('mobile', 'a4'):
                opts["target"] = val
        elif arg == '--target' and i + 1 < len(argv):
            val = argv[i + 1].strip().lower()
            if val in ('mobile', 'a4'):
                opts["target"] = val
                i += 1
        elif arg.startswith(('--engine=', '--theme=', '--style=')):
            val = arg.split('=', 1)[1].strip().lower()
            if val in ('graphic', 'classic', 'formal', 'word'):
                opts["engine"] = "classic" if val in ("classic", "formal", "word") else "graphic"
        elif arg in ('--engine', '--theme', '--style') and i + 1 < len(argv):
            val = argv[i + 1].strip().lower()
            if val in ('graphic', 'classic', 'formal', 'word'):
                opts["engine"] = "classic" if val in ("classic", "formal", "word") else "graphic"
                i += 1
        elif arg in ('--docx-only', '--only-docx'):
            opts["export_docx"] = True
            opts["export_pdf"] = False
        elif arg in ('--pdf-only', '--only-pdf'):
            opts["export_pdf"] = True
            opts["export_docx"] = False
        elif arg in ('--no-docx', '--without-docx'):
            opts["export_docx"] = False
        elif arg in ('--no-pdf', '--without-pdf'):
            opts["export_pdf"] = False
        elif arg == '--':
            for rest in argv[i + 1:]:
                rest = rest.strip().strip('"').strip("'")
                if os.path.exists(rest):
                    opts["inputs"].append(os.path.abspath(rest))
            break
        else:
            candidate = arg
            if candidate.endswith('\\') and not os.path.exists(candidate):
                candidate = candidate.rstrip('\\').strip(' "\'')

            if os.path.exists(candidate):
                opts["inputs"].append(os.path.abspath(candidate))
            else:
                remainder = " ".join(argv[i:]).strip().strip('"').strip("'")
                if remainder.endswith('\\') and not os.path.exists(remainder):
                    remainder = remainder.rstrip('\\').strip(' "\'')
                if os.path.exists(remainder):
                    opts["inputs"].append(os.path.abspath(remainder))
                    break
                elif not arg.startswith('-'):
                    print(f"[Warning] Path not found or ignored: {arg}", file=sys.stderr)
        i += 1

    return opts


def _resolve_output_base(input_file, output, multiple):
    """Map -o/--output to a base path: a directory, or a single .docx/.pdf file base."""
    default_base = os.path.splitext(os.path.abspath(input_file))[0]
    if not output:
        return default_base
    out = os.path.abspath(output)
    ext = os.path.splitext(out)[1].lower()
    if multiple or os.path.isdir(out) or out.endswith((os.sep, '/')) or ext not in ('.docx', '.pdf'):
        os.makedirs(out, exist_ok=True)
        return os.path.join(out, os.path.splitext(os.path.basename(default_base))[0])
    return os.path.splitext(out)[0]


def _show_gui_error(fpath, exc):
    if sys.stdout is None:
        try:
            import tkinter as tk
            from tkinter import messagebox
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror("md_Converter Error", f"Failed to convert:\n{fpath}\n\n{exc}")
            root.destroy()
        except Exception:
            pass


def main():
    if sys.stdout is not None and hasattr(sys.stdout, "reconfigure"):
        try:
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass

    opts = parse_cli_args(sys.argv)

    if opts is None:
        print("\nmd_Converter — Bidirectional Markdown <-> Word (DOCX) & Vector PDF CLI")
        print("Usage:")
        print("    python md_Converter.py <file_or_dir>... [options]")
        print("\nBatch & Agent Options:")
        print("    --to-md              Scan directories for .docx files (Word -> Markdown)")
        print("    -r, --recursive      Recursively scan directories")
        print("    --skip-existing      Skip conversion if output file already exists")
        print("    --exclude-archive    Skip Archive / _Archive folders during recursive scan")
        print("    -o, --output PATH    Output directory, or a .docx/.pdf file base for one input")
        print("    --json               Print machine-readable JSON summary to stdout")
        print("\nMarkdown -> DOCX/PDF Options:")
        print("    --engine=graphic     Modern Graphic Style (Vazirmatn / Clean Tech, Default)")
        print("    --engine=classic     Formal Classic Style (Times New Roman / B Nazanin)")
        print("    --target=mobile      Mobile & Tablet viewport (155x235mm, Default)")
        print("    --target=a4          Standard A4 print format (210x297mm)")
        print("    --mermaid-bt, --bt   Invert Mermaid flowcharts to Bottom-to-Top (BT)")
        print("    --mermaid-font-size=N Mermaid diagram text size in px (Default: 18)")
        print("    --docx-only          Generate Word (DOCX) only")
        print("    --pdf-only           Generate Vector PDF only")
        print("    --no-docx            Do not generate Word (DOCX)")
        print("    --no-pdf             Do not generate PDF")
        print("\nGUI & Editor:")
        print("    --gui                Open interactive GUI")
        print("    --edit, -e           Open Persian RTL Markdown Editor (or Convert & Edit .docx)")
        print("    -h, --help           Show this help message\n")
        return

    target_files = _collect_inputs(
        opts["inputs"],
        recursive=opts["recursive"],
        to_md=opts["to_md"],
        exclude_archive=opts["exclude_archive"],
    )

    if opts["is_edit"] and not target_files:
        from editor_gui import open_editor
        open_editor(None)
        return
    if opts["is_gui"]:
        from editor_gui import open_editor
        open_editor(target_files[0] if target_files else None)
        return
    if not target_files:
        if len(sys.argv) > 1:
            print("[ERROR] No valid input files were found.", file=sys.stderr)
            sys.exit(2)
        from editor_gui import open_editor
        open_editor(None)
        return

    docx_inputs = [f for f in target_files if f.lower().endswith('.docx')]
    md_inputs = [f for f in target_files if not f.lower().endswith('.docx')]
    report = {"converted": [], "skipped": [], "errors": []}

    if docx_inputs:
        from docx_to_md import convert_docx_to_markdown
        converted_mds = []
        out_opt = opts["output"]
        is_single = len(docx_inputs) == 1 and not md_inputs

        for fpath in docx_inputs:
            target_md = os.path.splitext(fpath)[0] + ".md"
            if out_opt:
                as_file = is_single and out_opt.lower().endswith(".md") and not os.path.isdir(out_opt)
                if as_file:
                    target_md = out_opt
                else:
                    os.makedirs(out_opt, exist_ok=True)
                    target_md = os.path.join(out_opt, os.path.basename(target_md))

            if opts["skip_existing"] and os.path.isfile(target_md):
                report["skipped"].append({"input": fpath, "output": target_md, "reason": "exists"})
                converted_mds.append(target_md)
                if not opts["json_output"]:
                    print(f" [SKIP] Already exists: {target_md}")
                continue

            try:
                out_md = convert_docx_to_markdown(fpath, output_path=target_md)
                converted_mds.append(out_md)
                report["converted"].append({"input": fpath, "outputs": [out_md]})
                if not opts["json_output"]:
                    print(f" [OK] Word -> Markdown: {fpath} -> {out_md}")
            except Exception as exc:
                report["errors"].append({"input": fpath, "error": str(exc)})
                if not opts["json_output"]:
                    print(f" [Error] Failed to convert {fpath}: {exc}")
                _show_gui_error(fpath, exc)

        if opts["is_edit"] and converted_mds:
            from editor_gui import open_editor
            open_editor(converted_mds[0])
            return
        if not md_inputs:
            if opts["json_output"]:
                print(json.dumps(report, ensure_ascii=False, indent=2))
            else:
                print(f"\nSummary: {len(report['converted'])} converted, {len(report['skipped'])} skipped, {len(report['errors'])} error(s).")
            if report["errors"]:
                sys.exit(1)
            return

    if opts["is_edit"]:
        from editor_gui import open_editor
        open_editor(md_inputs[0] if md_inputs else None)
        return

    out_opt = opts["output"]
    multiple_md = len(md_inputs) > 1
    for fpath in md_inputs:
        base = _resolve_output_base(fpath, out_opt, multiple_md)
        exp_docx = opts["export_docx"]
        exp_pdf = opts["export_pdf"]
        if opts["skip_existing"]:
            if exp_docx and os.path.isfile(base + ".docx"):
                exp_docx = False
            if exp_pdf and os.path.isfile(base + ".pdf"):
                exp_pdf = False
            if not exp_docx and not exp_pdf:
                report["skipped"].append({"input": fpath, "outputs": [base + ".docx", base + ".pdf"], "reason": "exists"})
                if not opts["json_output"]:
                    print(f" [SKIP] Outputs already exist: {fpath}")
                continue

        try:
            if opts["json_output"]:
                with contextlib.redirect_stdout(sys.stderr):
                    out_docx, out_pdf = convert_markdown_file(
                        fpath,
                        engine=opts["engine"],
                        target=opts["target"],
                        export_docx=exp_docx,
                        export_pdf=exp_pdf,
                        mermaid_bt=opts["mermaid_bt"],
                        mermaid_font_size=opts["mermaid_font_size"],
                        output_base=base,
                    )
            else:
                out_docx, out_pdf = convert_markdown_file(
                    fpath,
                    engine=opts["engine"],
                    target=opts["target"],
                    export_docx=exp_docx,
                    export_pdf=exp_pdf,
                    mermaid_bt=opts["mermaid_bt"],
                    mermaid_font_size=opts["mermaid_font_size"],
                    output_base=base,
                )
            outs = [p for p in (out_docx, out_pdf) if p]
            if outs:
                report["converted"].append({"input": fpath, "outputs": outs})
        except Exception as exc:
            report["errors"].append({"input": fpath, "error": str(exc)})
            if not opts["json_output"]:
                print(f" [Error] Failed to convert {fpath}: {exc}")
            _show_gui_error(fpath, exc)

    if opts["json_output"]:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        print("\n" + "="*50)
        print(f"Completed! {len(report['converted'])} converted, {len(report['skipped'])} skipped, {len(report['errors'])} error(s).")
        for item in report["converted"]:
            out_parts = [os.path.basename(p) for p in item["outputs"]]
            print(f" - {os.path.basename(item['input'])} -> {', '.join(out_parts)}")
        print("="*50 + "\n")

    if report["errors"]:
        sys.exit(1)
    


if __name__ == '__main__':
    main()
