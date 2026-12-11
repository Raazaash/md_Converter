from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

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


def _add_math_paragraph(doc, math_xml):
    paragraph = parse_xml(f'<w:p {nsdecls("w", "m")}>{math_xml}</w:p>')
    body = doc.element.body
    body.insert(len(body) - 1, paragraph)


def test_inline_omml_fraction_and_scripts_convert_to_latex(tmp_path):
    src = tmp_path / "math-inline.docx"
    doc = Document()
    _add_math_paragraph(
        doc,
        """
        <m:oMath>
          <m:f>
            <m:num><m:r><m:t>1</m:t></m:r></m:num>
            <m:den><m:r><m:t>2</m:t></m:r></m:den>
          </m:f>
          <m:sSup>
            <m:e><m:r><m:t>x</m:t></m:r></m:e>
            <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
          </m:sSup>
          <m:sSub>
            <m:e><m:r><m:t>y</m:t></m:r></m:e>
            <m:sub><m:r><m:t>i</m:t></m:r></m:sub>
          </m:sSub>
        </m:oMath>
        """,
    )
    doc.save(src)

    out = docx_to_md.convert_docx_to_markdown(
        str(src), str(tmp_path / "math-inline.md")
    )
    md = open(out, encoding="utf-8").read()
    assert "$\\frac{1}{2}x^{2}y_{i}$" in md


def test_display_omml_sqrt_and_sum_convert_to_latex(tmp_path):
    src = tmp_path / "math-display.docx"
    doc = Document()
    _add_math_paragraph(
        doc,
        """
        <m:oMathPara>
          <m:oMath>
            <m:rad>
              <m:deg/>
              <m:e><m:r><m:t>2</m:t></m:r></m:e>
            </m:rad>
            <m:nary>
              <m:naryPr><m:chr m:val="∑"/></m:naryPr>
              <m:sub><m:r><m:t>i=1</m:t></m:r></m:sub>
              <m:sup><m:r><m:t>n</m:t></m:r></m:sup>
              <m:e><m:r><m:t>i</m:t></m:r></m:e>
            </m:nary>
          </m:oMath>
        </m:oMathPara>
        """,
    )
    doc.save(src)

    out = docx_to_md.convert_docx_to_markdown(
        str(src), str(tmp_path / "math-display.md")
    )
    md = open(out, encoding="utf-8").read()
    assert "$$\n\\sqrt{2}\\sum_{i=1}^{n} i\n$$" in md


def test_omml_delimiters_matrix_and_accents(tmp_path):
    src = tmp_path / "math-more.docx"
    doc = Document()
    _add_math_paragraph(
        doc,
        """
        <m:oMath>
          <m:d>
            <m:dPr><m:begChr m:val="("/><m:endChr m:val=")"/></m:dPr>
            <m:e><m:r><m:t>x+y</m:t></m:r></m:e>
          </m:d>
          <m:m>
            <m:mr>
              <m:e><m:r><m:t>a</m:t></m:r></m:e>
              <m:e><m:r><m:t>b</m:t></m:r></m:e>
            </m:mr>
            <m:mr>
              <m:e><m:r><m:t>c</m:t></m:r></m:e>
              <m:e><m:r><m:t>d</m:t></m:r></m:e>
            </m:mr>
          </m:m>
          <m:acc>
            <m:accPr><m:chr m:val="̂"/></m:accPr>
            <m:e><m:r><m:t>x</m:t></m:r></m:e>
          </m:acc>
        </m:oMath>
        """,
    )
    doc.save(src)

    out = docx_to_md.convert_docx_to_markdown(
        str(src), str(tmp_path / "math-more.md")
    )
    md = open(out, encoding="utf-8").read()
    assert "\\left(x+y\\right)" in md
    assert "\\begin{matrix}a & b \\\\ c & d\\end{matrix}" in md
    assert "\\hat{x}" in md


def test_omml_equation_failure_is_isolated(tmp_path, monkeypatch):
    src = tmp_path / "math-flaky.docx"
    doc = Document()
    _add_math_paragraph(doc, "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>")
    _add_math_paragraph(doc, "<m:oMath><m:r><m:t>BOOM</m:t></m:r></m:oMath>")
    _add_math_paragraph(
        doc,
        """
        <m:oMath>
          <m:sSup>
            <m:e><m:r><m:t>z</m:t></m:r></m:e>
            <m:sup><m:r><m:t>2</m:t></m:r></m:sup>
          </m:sSup>
        </m:oMath>
        """,
    )
    doc.save(src)

    real_convert_node = docx_to_md._omml_node_to_latex

    def flaky_convert_node(node):
        if node.tag == qn("m:r"):
            text = "".join(t.text or "" for t in node.iter(qn("m:t")))
            if text == "BOOM":
                raise ValueError("synthetic exotic equation")
        return real_convert_node(node)

    monkeypatch.setattr(docx_to_md, "_omml_node_to_latex", flaky_convert_node)

    out = docx_to_md.convert_docx_to_markdown(
        str(src), str(tmp_path / "math-flaky.md")
    )
    md = open(out, encoding="utf-8").read()
    assert "$x$" in md
    assert "BOOM" in md
    assert "$z^{2}$" in md
