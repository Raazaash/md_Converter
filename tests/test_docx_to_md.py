from docx import Document
from docx.oxml import OxmlElement

import docx_to_md


def test_headings_lists_and_escaping(tmp_path):
    src = tmp_path / "real.docx"
    doc = Document()
    doc.add_heading("Report", level=1)
    doc.add_heading("Background", level=2)
    doc.add_paragraph("First bullet", style="List Bullet")
    doc.add_paragraph("1. Looks like a list but is a paragraph.")
    doc.add_paragraph("Text with *stars* and _underscores_.")
    doc.save(src)

    out = docx_to_md.convert_docx_to_markdown(str(src), str(tmp_path / "real.md"))
    md = open(out, encoding="utf-8").read()
    assert md.startswith("# Report")
    assert "\n## Background" in md
    assert "- First bullet" in md
    assert "1\\. Looks like a list" in md
    assert "\\*stars\\*" in md
    assert "\\_underscores\\_" in md


def test_content_control_is_not_dropped(tmp_path):
    src = tmp_path / "sdt.docx"
    doc = Document()
    doc.add_paragraph("Before")
    p = doc.add_paragraph("Inside content control")
    sdt = OxmlElement("w:sdt")
    content = OxmlElement("w:sdtContent")
    p._p.addprevious(sdt)
    sdt.append(content)
    content.append(p._p)
    doc.add_paragraph("After")
    doc.save(src)

    out = docx_to_md.convert_docx_to_markdown(str(src), str(tmp_path / "sdt.md"))
    md = open(out, encoding="utf-8").read()
    assert "Inside content control" in md
    assert "Before" in md and "After" in md


def test_vertical_merge_keeps_columns(tmp_path):
    src = tmp_path / "vmerge.docx"
    doc = Document()
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "merged"
    table.cell(0, 1).text = "top"
    table.cell(1, 0).text = ""
    table.cell(1, 1).text = "bottom"
    tcPr = table.cell(1, 0)._tc.get_or_add_tcPr()
    tcPr.append(OxmlElement("w:vMerge"))
    doc.save(src)

    out = docx_to_md.convert_docx_to_markdown(str(src), str(tmp_path / "vmerge.md"))
    md = open(out, encoding="utf-8").read()
    assert "| merged | top |" in md
    assert "|  | bottom |" in md
