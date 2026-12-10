import time

from PIL import Image

import editor_gui


def test_json_payload_cannot_break_out_of_script():
    payload = editor_gui._json_for_script(
        {"content": "# X\n</script><img src=x onerror=alert(1)>\n"}
    )
    assert "</script>" not in payload
    assert "\\u003c/script\\u003e" in payload


def test_save_preserves_bom_and_crlf(tmp_path):
    path = tmp_path / "doc.md"
    path.write_bytes("\ufeff# T\r\n\r\nBody\r\n".encode("utf-8"))
    api = editor_gui.MarkdownEditorAPI(str(path))
    assert api.has_bom and api.newline == "\r\n"
    assert api.save_file("# T\n\nEdited\n")["success"]
    raw = path.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    assert b"\r\n" in raw and b"\n\n" not in raw


def test_save_detects_external_change(tmp_path):
    path = tmp_path / "doc.md"
    path.write_text("one", encoding="utf-8")
    api = editor_gui.MarkdownEditorAPI(str(path))
    time.sleep(0.1)
    path.write_text("external edit", encoding="utf-8")
    result = api.save_file("mine")
    assert result.get("conflict") is True
    assert api.save_file("mine", force=True)["success"]


def test_preview_bridge_only_reads_images(tmp_path):
    api = editor_gui.MarkdownEditorAPI(str(tmp_path / "doc.md"))
    png = tmp_path / "ok.png"
    Image.new("RGB", (4, 4), (10, 20, 30)).save(png)
    assert api.get_image_data_uri(str(png))["success"]

    secret = tmp_path / "secret.txt"
    secret.write_text("ssh-rsa AAAA", encoding="utf-8")
    assert api.get_image_data_uri(str(secret))["success"] is False

    fake = tmp_path / "fake.png"
    fake.write_text("not an image", encoding="utf-8")
    assert api.get_image_data_uri(str(fake))["success"] is False
