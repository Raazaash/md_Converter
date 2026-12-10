import pytest

import md_Converter

pytestmark = pytest.mark.skipif(
    not md_Converter.find_headless_browser(), reason="No Chromium browser available"
)


def test_alt_text_payload_cannot_read_local_files(tmp_path):
    pymupdf = pytest.importorskip("pymupdf")
    payload = (
        '![x" onerror="fetch(\'file:///C:/Windows/win.ini\')'
        '.then(r=>r.text()).then(t=>document.body.innerText=t)](missing.png)'
    )
    md = "# Pdf PoC\n\n" + payload + "\n"
    out = tmp_path / "poc.pdf"
    assert md_Converter.convert_md_to_pdf_edge(
        md, str(out), base_dir=str(tmp_path), target_preset="a4"
    )

    doc = pymupdf.open(str(out))
    text = "\n".join(page.get_text() for page in doc)
    doc.close()
    assert "16-bit app support" not in text
    assert "[fonts]" not in text.lower()
