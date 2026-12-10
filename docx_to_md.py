"""Convert Microsoft Word (.docx) documents to clean Markdown (.md)."""

import hashlib
import os
import re
from pathlib import Path
from docx import Document
from docx.oxml import parse_xml
from docx.oxml.ns import qn

MONOSPACE_FONTS = {
    "consolas",
    "courier new",
    "courier",
    "cascadia code",
    "cascadia mono",
    "fira code",
    "jetbrains mono",
    "source code pro",
    "monaco",
    "menlo",
    "dejavu sans mono",
    "liberation mono",
}

ORDERED_NUM_FMTS = {
    "decimal",
    "decimalZero",
    "lowerLetter",
    "upperLetter",
    "lowerRoman",
    "upperRoman",
    "arabicAlpha",
    "arabicAbjad",
    "persian",
}

_PERSIAN_DIGITS = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩", "01234567890123456789")
_CONTROL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\ufeff\ufffc]")
_MD_INLINE_ESCAPE_RE = re.compile(r"([\\`*_\[\]<>~$])")


def _escape_md_inline(text):
    """Escape Markdown control characters so Word text renders literally."""
    return _MD_INLINE_ESCAPE_RE.sub(r"\\\1", text)


def _escape_block_start(text):
    """Escape a leading block marker so a plain paragraph is not parsed as a block."""
    m = re.match(r"^(\s*)([#>+\-])(\s)", text)
    if m:
        return m.group(1) + "\\" + m.group(2) + text[m.start(3):]
    m = re.match(r"^(\s*)(\d+)([.)])(\s)", text)
    if m:
        return m.group(1) + m.group(2) + "\\" + m.group(3) + text[m.start(4):]
    return text


def _clean_text(text):
    """Strip hidden Word control characters and object anchors."""
    if not text:
        return ""
    return _CONTROL_CHARS_RE.sub("", text)


def _get_numbering_formats(doc):
    """Build a mapping of numId -> {ilvl: is_ordered} from the numbering part."""
    num_map = {}
    try:
        numbering_part = doc.part.numbering_part
    except Exception:
        return num_map
    if numbering_part is None:
        return num_map

    root = numbering_part.element
    abstract_formats = {}
    for abstract in root.findall(qn("w:abstractNum")):
        abs_id = abstract.get(qn("w:abstractNumId"))
        if abs_id is None:
            continue
        lvl_map = {}
        for lvl in abstract.findall(qn("w:lvl")):
            ilvl = lvl.get(qn("w:ilvl"), "0")
            num_fmt_el = lvl.find(qn("w:numFmt"))
            fmt = num_fmt_el.get(qn("w:val")) if num_fmt_el is not None else "bullet"
            lvl_map[ilvl] = fmt in ORDERED_NUM_FMTS
        abstract_formats[abs_id] = lvl_map

    for num in root.findall(qn("w:num")):
        num_id = num.get(qn("w:numId"))
        abs_ref = num.find(qn("w:abstractNumId"))
        if num_id is not None and abs_ref is not None:
            abs_id = abs_ref.get(qn("w:val"))
            if abs_id in abstract_formats:
                num_map[num_id] = abstract_formats[abs_id]
    return num_map


def _load_notes_map(doc, rel_suffix, item_tag):
    """Load footnotes or endnotes XML from doc.part.rels into {note_id: text}."""
    notes = {}
    target_part = None
    for rel in doc.part.rels.values():
        if rel.reltype.endswith(rel_suffix):
            target_part = rel.target_part
            break
    if target_part is None:
        return notes

    try:
        root = parse_xml(target_part.blob)
    except Exception:
        return notes

    for note_el in root.findall(qn(item_tag)):
        note_id = note_el.get(qn("w:id"))
        if note_id is None:
            continue
        try:
            if int(note_id) <= 0:
                continue
        except ValueError:
            continue
        note_type = note_el.get(qn("w:type"), "")
        if note_type in ("separator", "continuationSeparator"):
            continue

        paras = []
        for p in note_el.findall(qn("w:p")):
            t_parts = [t.text for t in p.iter(qn("w:t")) if t.text]
            p_text = _clean_text("".join(t_parts)).strip()
            if p_text:
                paras.append(p_text)
        if paras:
            notes[note_id] = " ".join(paras)
    return notes


def _wrap_inline(text, marker):
    """Wrap text with a markdown inline marker while keeping outer whitespace outside."""
    if not text or not text.strip():
        return text
    leading = len(text) - len(text.lstrip(" \t"))
    trailing = len(text) - len(text.rstrip(" \t"))
    prefix = text[:leading]
    suffix = text[len(text) - trailing :] if trailing else ""
    core = text[leading : len(text) - trailing if trailing else len(text)]
    return f"{prefix}{marker}{core}{marker}{suffix}"


def _is_run_monospace(run_el):
    rpr = run_el.find(qn("w:rPr"))
    if rpr is None:
        return False
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        return False
    for attr in (qn("w:ascii"), qn("w:hAnsi"), qn("w:cs")):
        font_name = rfonts.get(attr)
        if font_name and font_name.strip().lower() in MONOSPACE_FONTS:
            return True
    return False


def _get_run_formatting(run_el):
    """Return (bold, italic, strike, is_code) flags from a w:r element."""
    rpr = run_el.find(qn("w:rPr"))
    if rpr is None:
        return False, False, False, False

    def _flag(tag):
        el = rpr.find(qn(tag))
        if el is None:
            return False
        val = el.get(qn("w:val"))
        return val is None or val.lower() not in ("0", "false", "off")

    bold = _flag("w:b") or _flag("w:bCs")
    italic = _flag("w:i") or _flag("w:iCs")
    strike = _flag("w:strike") or _flag("w:dstrike")
    is_code = _is_run_monospace(run_el)
    return bold, italic, strike, is_code


def _render_segments(segments):
    """Merge adjacent segments with identical formatting and render to Markdown."""
    merged = []
    for text, fmt, is_raw in segments:
        if not text:
            continue
        if (
            merged
            and not is_raw
            and not merged[-1][2]
            and merged[-1][1] == fmt
        ):
            merged[-1] = (merged[-1][0] + text, fmt, False)
        else:
            merged.append((text, fmt, is_raw))

    out = []
    for text, (bold, italic, strike, is_code), is_raw in merged:
        if is_raw:
            out.append(text)
            continue
        if is_code and "`" not in text:
            out.append(_wrap_inline(text, "`"))
            continue
        text = _escape_md_inline(text)
        if bold and italic:
            text = _wrap_inline(text, "***")
        elif bold:
            text = _wrap_inline(text, "**")
        elif italic:
            text = _wrap_inline(text, "*")
        if strike:
            text = _wrap_inline(text, "~~")
        out.append(text)
    return "".join(out)


class _DocxConverter:
    def __init__(self, doc, image_dir, image_rel_prefix):
        self.doc = doc
        self.image_dir = image_dir
        self.image_rel_prefix = image_rel_prefix
        self.image_counter = 0
        self.generated_images = set()
        self.num_map = _get_numbering_formats(doc)
        self.rels = doc.part.rels
        self.style_names = {s.style_id: (s.name or s.style_id) for s in doc.styles}
        self.footnotes = _load_notes_map(doc, "/footnotes", "w:footnote")
        self.endnotes = _load_notes_map(doc, "/endnotes", "w:endnote")
        self.used_notes = []
        self.note_ref_map = {}

    def _register_note_ref(self, kind, note_id, note_map):
        if note_id not in note_map:
            return ""
        key = (kind, note_id)
        if key not in self.note_ref_map:
            idx = len(self.used_notes) + 1
            self.note_ref_map[key] = idx
            self.used_notes.append((idx, note_map[note_id]))
        return f"[^{self.note_ref_map[key]}]"

    def _save_image_rel(self, r_id, alt_text="image"):
        if not r_id or r_id not in self.rels:
            return None
        rel = self.rels[r_id]
        if getattr(rel, "is_external", False):
            return f"![{alt_text}]({rel.target_ref})"
        part = rel.target_part
        content_type = getattr(part, "content_type", "")
        if not content_type.startswith("image/"):
            return None
        ext = content_type.split("/")[-1].lower()
        if ext == "jpeg":
            ext = "jpg"
        elif ext == "svg+xml":
            ext = "svg"
        elif ext not in ("png", "jpg", "gif", "webp", "bmp", "svg"):
            ext = "png"

        blob = part.blob
        digest = hashlib.sha1(blob).hexdigest()[:10]
        filename = f"image_{digest}.{ext}"
        os.makedirs(self.image_dir, exist_ok=True)
        out_path = os.path.join(self.image_dir, filename)
        if not os.path.exists(out_path):
            with open(out_path, "wb") as f:
                f.write(blob)
        self.generated_images.add(filename)
        safe_alt = alt_text.replace("\\", "\\\\").replace("]", "\\]").replace("[", "\\[")
        return f"![{safe_alt}]({self.image_rel_prefix}/{filename})"

    def _extract_run_images(self, run_el):
        parts = []
        alt_text = "image"
        doc_pr = run_el.find(".//" + qn("wp:docPr"))
        if doc_pr is not None:
            alt_text = (doc_pr.get("descr") or doc_pr.get("title") or "image").strip() or "image"
        for blip in run_el.iter(qn("a:blip")):
            r_id = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
            md_img = self._save_image_rel(r_id, alt_text)
            if md_img:
                parts.append(md_img)
        for imagedata in run_el.iter("{urn:schemas-microsoft-com:vml}imagedata"):
            r_id = imagedata.get(qn("r:id"))
            md_img = self._save_image_rel(r_id, alt_text)
            if md_img:
                parts.append(md_img)
        return parts

    def _run_segments(self, run_el, strip_formatting=False):
        fmt = (False, False, False, False) if strip_formatting else _get_run_formatting(run_el)
        segs = []
        text_buf = []

        def _flush_text():
            if text_buf:
                segs.append(("".join(text_buf), fmt, strip_formatting))
                text_buf.clear()

        for child in run_el:
            tag = child.tag
            if tag == qn("w:t"):
                if child.text:
                    text_buf.append(_clean_text(child.text))
            elif tag == qn("w:tab"):
                text_buf.append("    ")
            elif tag in (qn("w:br"), qn("w:cr")):
                _flush_text()
                br_type = child.get(qn("w:type"))
                segs.append(("\n\n---\n\n" if br_type == "page" else "  \n", (False, False, False, False), True))
            elif tag in (qn("w:drawing"), qn("w:pict")):
                _flush_text()
                for img_md in self._extract_run_images(child):
                    segs.append((img_md, (False, False, False, False), True))
            elif tag == qn("w:footnoteReference"):
                _flush_text()
                ref = self._register_note_ref("fn", child.get(qn("w:id")), self.footnotes)
                if ref:
                    segs.append((ref, (False, False, False, False), True))
            elif tag == qn("w:endnoteReference"):
                _flush_text()
                ref = self._register_note_ref("en", child.get(qn("w:id")), self.endnotes)
                if ref:
                    segs.append((ref, (False, False, False, False), True))

        _flush_text()
        return segs

    def _collect_inline(self, parent, segments, strip_formatting=False):
        """Walk inline XML, including content controls and field wrappers."""
        for child in parent:
            tag = child.tag
            if tag == qn("w:r"):
                segments.extend(self._run_segments(child, strip_formatting=strip_formatting))
            elif tag == qn("w:hyperlink"):
                r_id = child.get(qn("r:id"))
                anchor = child.get(qn("w:anchor"))
                url = None
                if r_id and r_id in self.rels:
                    url = self.rels[r_id].target_ref
                elif anchor:
                    url = f"#{anchor}"

                link_segs = []
                self._collect_inline(child, link_segs, strip_formatting=strip_formatting)
                link_text = _render_segments(link_segs).strip()
                if url and link_text:
                    segments.append((f"[{link_text}]({url})", (False, False, False, False), True))
                elif link_text:
                    segments.append((link_text, (False, False, False, False), True))
            elif tag == qn("w:sdt"):
                content = child.find(qn("w:sdtContent"))
                if content is not None:
                    self._collect_inline(content, segments, strip_formatting=strip_formatting)
            elif tag in (qn("w:sdtContent"), qn("w:ins"), qn("w:smartTag"),
                         qn("w:fldSimple"), qn("w:customXml")):
                self._collect_inline(child, segments, strip_formatting=strip_formatting)
            # w:del and bookmarks are intentionally ignored

    def _paragraph_inline_md(self, p_el, strip_formatting=False):
        segments = []
        self._collect_inline(p_el, segments, strip_formatting=strip_formatting)
        return _render_segments(segments)

    def _has_bottom_border_hr(self, p_el):
        ppr = p_el.find(qn("w:pPr"))
        if ppr is None:
            return False
        pbdr = ppr.find(qn("w:pBdr"))
        if pbdr is None:
            return False
        bottom = pbdr.find(qn("w:bottom"))
        if bottom is None:
            return False
        val = (bottom.get(qn("w:val")) or "").lower()
        return val not in ("", "none", "nil")

    def _get_heading_level(self, p_el, style_name, style_id):
        for candidate in (style_name, style_id):
            lower = (candidate or "").strip().lower().translate(_PERSIAN_DIGITS)
            if lower in ("title", "عنوان"):
                return 1
            if lower in ("subtitle", "زیرعنوان"):
                return 2
            m = re.match(r"^(?:heading|عنوان)\s*([1-6])$", lower)
            if m:
                return int(m.group(1))
        ppr = p_el.find(qn("w:pPr"))
        if ppr is not None:
            outline = ppr.find(qn("w:outlineLvl"))
            if outline is not None:
                val = outline.get(qn("w:val"))
                if val is not None and val.isdigit():
                    lvl = int(val) + 1
                    if 1 <= lvl <= 6:
                        return lvl
        return None

    def _get_list_info(self, p_el, style_name):
        ppr = p_el.find(qn("w:pPr"))
        if ppr is not None:
            num_pr = ppr.find(qn("w:numPr"))
            if num_pr is not None:
                num_id_el = num_pr.find(qn("w:numId"))
                ilvl_el = num_pr.find(qn("w:ilvl"))
                num_id = num_id_el.get(qn("w:val")) if num_id_el is not None else None
                try:
                    ilvl = int(ilvl_el.get(qn("w:val"), "0")) if ilvl_el is not None else 0
                except (TypeError, ValueError):
                    ilvl = 0
                if num_id and num_id != "0":
                    lvl_map = self.num_map.get(num_id, {})
                    is_ordered = lvl_map.get(str(ilvl), False)
                    return is_ordered, ilvl

        lower = (style_name or "").strip().lower()
        if "list bullet" in lower:
            return False, 0
        if "list number" in lower:
            return True, 0
        return None

    def _style_info_for_p(self, p_el):
        ppr = p_el.find(qn("w:pPr"))
        if ppr is None:
            return "", ""
        pstyle = ppr.find(qn("w:pStyle"))
        if pstyle is None:
            return "", ""
        style_id = pstyle.get(qn("w:val"), "")
        return self.style_names.get(style_id, style_id), style_id

    def _paragraph_to_markdown(self, p_el, list_counters):
        style_name, style_id = self._style_info_for_p(p_el)
        lower_style = style_name.lower()

        heading_lvl = self._get_heading_level(p_el, style_name, style_id)
        if heading_lvl is not None:
            text = self._paragraph_inline_md(p_el, strip_formatting=True).strip()
            if not text:
                return None, "empty"
            return f"{'#' * heading_lvl} {text}", "heading"

        if "code" in lower_style or "macro" in lower_style:
            text = self._paragraph_inline_md(p_el, strip_formatting=True)
            return text, "code"

        task_match = re.match(r"^\*{0,2}([☑☐✓✔])\*{0,2}\s+(.*)$", self._paragraph_inline_md(p_el).strip())
        if task_match:
            checked = task_match.group(1) in "☑✓✔"
            return f"- [{'x' if checked else ' '}] {task_match.group(2).strip()}", "list"

        list_info = self._get_list_info(p_el, style_name)
        if list_info is not None:
            is_ordered, ilvl = list_info
            text = self._paragraph_inline_md(p_el).strip()
            if not text:
                return None, "empty"
            indent = "  " * ilvl
            if is_ordered:
                for lvl in list(list_counters.keys()):
                    if lvl > ilvl:
                        del list_counters[lvl]
                list_counters[ilvl] = list_counters.get(ilvl, 0) + 1
                prefix = f"{list_counters[ilvl]}. "
            else:
                list_counters.pop(ilvl, None)
                prefix = "- "
            return f"{indent}{prefix}{text}", "list"

        if "quote" in lower_style:
            text = self._paragraph_inline_md(p_el).strip()
            if not text:
                return None, "empty"
            lines = [f"> {line}" for line in text.splitlines()]
            return "\n".join(lines), "quote"

        text = self._paragraph_inline_md(p_el).strip()
        if not text:
            if self._has_bottom_border_hr(p_el):
                return "---", "hr"
            return None, "empty"
        return _escape_block_start(text), "para"

    def _table_to_markdown(self, tbl_el):
        parsed_rows = []
        for tr in tbl_el.findall(qn("w:tr")):
            row_cells = []
            tcs = tr.findall(qn("w:tc"))
            for tc in tcs:
                tc_pr = tc.find(qn("w:tcPr"))
                v_merge = tc_pr.find(qn("w:vMerge")) if tc_pr is not None else None
                if v_merge is not None and (v_merge.get(qn("w:val")) or "continue") != "restart":
                    # Continuation of a vertically merged cell: keep the column but no text.
                    row_cells.append("")
                    continue

                cell_paras = []
                for p in tc.findall(qn("w:p")):
                    p_md = self._paragraph_inline_md(p).strip()
                    if p_md:
                        cell_paras.append(p_md.replace("\n", " "))
                cell_text = "<br>".join(cell_paras).replace("|", "\\|")
                row_cells.append(cell_text)

                if tc_pr is not None:
                    grid_span = tc_pr.find(qn("w:gridSpan"))
                    if grid_span is not None:
                        span_val = grid_span.get(qn("w:val"))
                        if span_val and span_val.isdigit():
                            for _ in range(int(span_val) - 1):
                                row_cells.append("")
            if row_cells:
                parsed_rows.append((len(tcs) == 1, row_cells))

        if not parsed_rows:
            return ""

        max_cols = max(len(r[1]) for r in parsed_rows)
        blocks = []
        table_buf = []

        def _flush_table():
            if not table_buf:
                return
            col_count = max(len(r) for r in table_buf)
            normalized = [r + [""] * (col_count - len(r)) for r in table_buf]
            lines = [
                "| " + " | ".join(normalized[0]) + " |",
                "| " + " | ".join(["---"] * col_count) + " |",
            ]
            for r in normalized[1:]:
                lines.append("| " + " | ".join(r) + " |")
            blocks.append("\n".join(lines))
            table_buf.clear()

        for is_single_cell, row_cells in parsed_rows:
            if is_single_cell and max_cols > 1:
                _flush_table()
                banner = row_cells[0].replace("\\|", "|").strip()
                if banner:
                    blocks.append(f"**{banner}**" if not banner.startswith("**") else banner)
            else:
                table_buf.append(row_cells)

        _flush_table()
        return "\n\n".join(blocks)

    def convert(self):
        blocks = []
        code_buffer = []
        list_counters = {}
        prev_kind = None

        def _flush_code():
            nonlocal code_buffer
            if code_buffer:
                blocks.append("```\n" + "\n".join(code_buffer) + "\n```")
                code_buffer = []

        def _iter_body_blocks(parent):
            for child in parent:
                if child.tag == qn("w:sdt"):
                    content = child.find(qn("w:sdtContent"))
                    if content is not None:
                        yield from _iter_body_blocks(content)
                elif child.tag == qn("w:customXml"):
                    yield from _iter_body_blocks(child)
                elif child.tag in (qn("w:p"), qn("w:tbl")):
                    yield child

        for child in _iter_body_blocks(self.doc.element.body):
            tag = child.tag
            if tag == qn("w:p"):
                md_text, kind = self._paragraph_to_markdown(child, list_counters)
                if kind != "list":
                    list_counters.clear()
                if kind == "code":
                    code_buffer.append(md_text or "")
                    prev_kind = "code"
                    continue
                _flush_code()
                if kind == "empty":
                    continue
                if kind == "list" and prev_kind == "list" and blocks:
                    blocks[-1] = blocks[-1] + "\n" + md_text
                else:
                    blocks.append(md_text)
                prev_kind = kind
            elif tag == qn("w:tbl"):
                list_counters.clear()
                _flush_code()
                tbl_md = self._table_to_markdown(child)
                if tbl_md:
                    blocks.append(tbl_md)
                    prev_kind = "table"

        _flush_code()

        if self.used_notes:
            note_lines = [f"[^{idx}]: {text}" for idx, text in self.used_notes]
            blocks.append("\n".join(note_lines))

        result = "\n\n".join(blocks).strip()
        return (result + "\n") if result else ""


def convert_docx_to_markdown(docx_path, output_path=None):
    """Convert a .docx file to a .md file and return the output path."""
    docx_path = os.path.abspath(docx_path)
    if not os.path.isfile(docx_path):
        raise FileNotFoundError(f"Word file not found: {docx_path}")

    src = Path(docx_path)
    if output_path is None:
        output_path = str(src.with_suffix(".md"))
    else:
        output_path = os.path.abspath(output_path)

    out_dir = os.path.dirname(output_path)
    out_stem = Path(output_path).stem
    image_rel_prefix = f"{out_stem}_images"
    image_dir = os.path.join(out_dir, image_rel_prefix)

    doc = Document(docx_path)
    converter = _DocxConverter(doc, image_dir=image_dir, image_rel_prefix=image_rel_prefix)
    markdown_text = converter.convert()

    # Remove stale images from previous conversions of the same document.
    if os.path.isdir(image_dir):
        stale_re = re.compile(r"image_[0-9a-f]{10}\.(png|jpg|jpeg|gif|webp|bmp|svg)$", re.IGNORECASE)
        for name in os.listdir(image_dir):
            if stale_re.match(name) and name not in converter.generated_images:
                try:
                    os.remove(os.path.join(image_dir, name))
                except OSError:
                    pass

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(markdown_text)

    return output_path
