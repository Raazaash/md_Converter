import json
import os
import subprocess
import sys

import pytest

import md_Converter
from docx import Document

from ooxml_order import fld_simple_inside_run, order_violations


def test_inline_html_is_escaped():
    out = md_Converter._format_html_inlines('<img src=x onerror=alert(1)>')
    assert "&lt;img" in out
    assert "<img" not in out

    out = md_Converter._format_html_inlines('<script>alert(1)</script>')
    assert "<script>" not in out


def test_safe_bare_tags_and_br():
    assert md_Converter._format_html_inlines("a<br>b") == "a<br>b"
    assert "<b>bold</b>" in md_Converter._format_html_inlines("<b>bold</b>")
    assert "&lt;span" in md_Converter._format_html_inlines('<span style="x">y</span>')


def test_link_attribute_injection_is_neutralised():
    out = md_Converter._format_html_inlines('[x](a" onmouseover="alert(1))')
    assert 'onmouseover="' not in out
    assert "href=\"a%22 onmouseover=%22alert(1)\"" in out


def test_javascript_href_is_neutralised():
    out = md_Converter._format_html_inlines("[x](javascript:alert(1))")
    assert 'href="#"' in out


def test_backslash_escapes_are_restored():
    out = md_Converter._format_html_inlines(r"a \*not italic\* and \# hash")
    assert "*not italic*" in out
    assert "<em>" not in out
    assert "# hash" in out


def test_table_split_handles_escaped_pipe():
    assert md_Converter.split_table_row("| a | 1\\|2 | c |") == ["a", "1|2", "c"]


def test_html_table_keeps_column_count():
    html = md_Converter._render_html_table(
        ["| A | B | C |", "| --- | --- | --- |", "| 1 | 2\\|3 | 4 |"]
    )
    assert html.count("<th ") == 3
    assert html.count("<td ") == 3
    assert "2|3" in html


def test_nested_html_list_structure():
    html = md_Converter._render_html_list(
        [(0, False, "one", 'dir="ltr"'), (1, False, "two", 'dir="ltr"'), (0, False, "back", 'dir="ltr"')]
    )
    assert html == (
        '<ul><li dir="ltr">one<ul><li dir="ltr">two</li></ul></li>'
        '<li dir="ltr">back</li></ul>'
    )


def test_escaped_dollar_is_not_math(tmp_path):
    out = tmp_path / "dollar.docx"
    md_Converter.parse_markdown_to_docx(r"Cost is \$5 and \$6 in total.", str(out))
    doc = Document(str(out))
    assert doc.paragraphs[0].text == "Cost is $5 and $6 in total."


def test_docx_ooxml_order_and_fields(tmp_path):
    md = (
        "# Title\n\n"
        "| A | B |\n| --- | --- |\n| 1\\|x | 2 |\n\n"
        "> [!NOTE]\n> Body\n\n"
        "**badge** [HIGH] text\n\n"
        "---\n"
    )
    out = tmp_path / "out.docx"
    md_Converter.parse_markdown_to_docx(md, str(out))
    assert order_violations(str(out)) == []
    assert not fld_simple_inside_run(str(out))


def test_docx_uses_heading_styles(tmp_path):
    out = tmp_path / "headings.docx"
    md_Converter.parse_markdown_to_docx("# One\n\n## Two\n", str(out))
    doc = Document(str(out))
    styles = [p.style.name for p in doc.paragraphs if p.text.strip()]
    assert "Heading 1" in styles
    assert "Heading 2" in styles


def test_bom_frontmatter_and_heading(tmp_path):
    md = "\ufeff---\ntitle: x\n---\n\n# Heading\n"
    src = tmp_path / "bom.md"
    src.write_text(md, encoding="utf-8")
    docx_path, _ = md_Converter.convert_markdown_file(
        str(src), export_pdf=False, export_docx=True
    )
    doc = Document(docx_path)
    assert doc.paragraphs[0].style.name == "Heading 1"
    assert doc.paragraphs[0].text == "Heading"
    assert "title: x" not in "\n".join(p.text for p in doc.paragraphs)


def test_cli_json_is_machine_readable(tmp_path):
    src = tmp_path / "cli.md"
    src.write_text("# CLI\n\nBody\n", encoding="utf-8")
    proc = subprocess.run(
        [sys.executable, "md_Converter.py", "--json", "--docx-only", str(src)],
        cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert proc.returncode == 0, proc.stderr
    payload = json.loads(proc.stdout)
    assert payload["converted"][0]["input"].endswith("cli.md")


def test_cli_output_directory(tmp_path):
    src = tmp_path / "src.md"
    src.write_text("# Out\n", encoding="utf-8")
    out_dir = tmp_path / "nested" / "out"
    proc = subprocess.run(
        [sys.executable, "md_Converter.py", "--docx-only", "-o", str(out_dir), str(src)],
        cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert proc.returncode == 0, proc.stderr
    assert (out_dir / "src.docx").is_file()


def test_cli_to_md_output_directory(tmp_path):
    docx_path = tmp_path / "src.docx"
    doc = Document()
    doc.add_paragraph("Hello")
    doc.save(docx_path)
    out_dir = tmp_path / "md_out"
    proc = subprocess.run(
        [sys.executable, "md_Converter.py", "--to-md", "-o", str(out_dir), str(docx_path)],
        cwd=os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert proc.returncode == 0, proc.stderr
    assert (out_dir / "src.md").is_file()


def test_rtl_detection_uses_content_majority():
    assert md_Converter.is_rtl_text(
        "Python یک زبان برنامه‌نویسی قدرتمند است."
    ) is True
    assert md_Converter.is_rtl_text(
        "This paragraph mentions سلام once in English."
    ) is False
    assert md_Converter.is_rtl_text(
        "این خط شامل `my_var_name` و `https://example.com` است."
    ) is True
    assert md_Converter.is_rtl_text("Pure ASCII text with a stray \u200c mark") is False


def test_rtl_detection_ignores_code_math_links_and_urls():
    assert md_Converter.is_rtl_text(
        "English only `کد` $x = y$ [link](https://example.com/سلام) <b>tag</b>"
    ) is False
    assert md_Converter.is_rtl_text(
        "متن فارسی با `code` و $x=1$ و https://example.com در میان."
    ) is True


def test_pdf_page_css_includes_page_number_margin_box():
    a4_css = md_Converter.build_pdf_page_css("a4")
    mobile_css = md_Converter.build_pdf_page_css("mobile")

    for css in (a4_css, mobile_css):
        assert "@page" in css
        assert "@bottom-center" in css
        assert 'content: counter(page) " / " counter(pages);' in css
        assert "font-family:" in css
        assert "Vazirmatn" in css

    assert "18mm 20mm" in a4_css
    assert "10mm 11mm 14mm 11mm" in mobile_css


def _write_text_pdf(path, page_texts):
    pypdf = pytest.importorskip("pypdf")
    from pypdf.generic import DecodedStreamObject, DictionaryObject, NameObject

    writer = pypdf.PdfWriter()
    for text in page_texts:
        page = writer.add_blank_page(width=612, height=792)
        stream = DecodedStreamObject()
        escaped = text.replace("\\", "\\\\").replace("(", r"\(").replace(")", r"\)")
        stream.set_data(
            f"BT /F1 14 Tf 72 720 Td ({escaped}) Tj ET".encode("latin-1")
        )
        page[NameObject("/Contents")] = writer._add_object(stream)
        resources = DictionaryObject()
        font = DictionaryObject(
            {
                NameObject("/Type"): NameObject("/Font"),
                NameObject("/Subtype"): NameObject("/Type1"),
                NameObject("/BaseFont"): NameObject("/Helvetica"),
            }
        )
        resources[NameObject("/Font")] = DictionaryObject(
            {NameObject("/F1"): writer._add_object(font)}
        )
        page[NameObject("/Resources")] = resources
    with open(path, "wb") as f:
        writer.write(f)
    writer.close()


def test_pdf_bookmark_helper_adds_hierarchical_outline(tmp_path):
    pypdf = pytest.importorskip("pypdf")
    pdf_path = tmp_path / "outline.pdf"
    _write_text_pdf(
        pdf_path,
        ["Chapter One", "Section A details", "Nothing here"],
    )

    assert md_Converter.inject_pdf_bookmarks(
        str(pdf_path),
        [
            (1, "Chapter One"),
            (2, "Section A"),
            (3, "Deep Missing"),
            (2, "Nothing here"),
        ],
    )

    reader = pypdf.PdfReader(str(pdf_path))

    def flatten(items):
        for item in items:
            if isinstance(item, list):
                yield from flatten(item)
            else:
                yield item

    entries = {
        entry.title: reader.get_destination_page_number(entry)
        for entry in flatten(reader.outline)
    }
    assert entries["Chapter One"] == 0
    assert entries["Section A"] == 1
    # Missing headings inherit the most recently matched page.
    assert entries["Deep Missing"] == 1
    assert entries["Nothing here"] == 2

    # H2 stays nested beneath H1 instead of becoming a flat list.
    assert reader.outline[0].title == "Chapter One"
    assert isinstance(reader.outline[1], list)
    assert reader.outline[1][0].title == "Section A"


def test_pdf_bookmark_helper_keeps_unicode_titles(tmp_path):
    pypdf = pytest.importorskip("pypdf")
    pdf_path = tmp_path / "persian-outline.pdf"
    _write_text_pdf(pdf_path, ["Blank page"])

    assert md_Converter.inject_pdf_bookmarks(
        str(pdf_path), [(1, "فصل اول"), (2, "زیربخش `code`")]
    )
    reader = pypdf.PdfReader(str(pdf_path))
    assert reader.outline[0].title == "فصل اول"
    assert reader.outline[1][0].title == "زیربخش code"


def test_locked_docx_permission_error_falls_back_to_numbered_file(
    tmp_path, monkeypatch
):
    out = tmp_path / "locked.docx"
    real_replace = os.replace

    def deny_locked_target(src, dst):
        if os.path.abspath(dst) == os.path.abspath(out):
            raise PermissionError("file is open in Word")
        return real_replace(src, dst)

    monkeypatch.setattr(md_Converter.os, "replace", deny_locked_target)

    written = md_Converter.parse_markdown_to_docx(
        "# Locked\n\nBody\n", str(out)
    )
    expected = tmp_path / "locked (1).docx"
    assert os.path.abspath(written) == os.path.abspath(expected)
    assert expected.is_file()
    assert not out.exists()
    assert Document(str(expected)).paragraphs[0].text == "Locked"


def test_word_lock_file_triggers_numbered_fallback(tmp_path):
    out = tmp_path / "owned.docx"
    lock_file = tmp_path / "~$owned.docx"
    lock_file.write_text("", encoding="utf-8")

    written = md_Converter.parse_markdown_to_docx("# Owned\n", str(out))
    assert os.path.basename(written) == "owned (1).docx"
    assert os.path.isfile(written)
    assert not out.exists()
