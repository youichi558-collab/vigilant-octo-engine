"""画面(Flask)の /process: 入力欄・自動検出候補からマスクして、検査結果が空で返ること"""
import base64
import io
import json

import pytest

from builders import make_docx, make_pdf, make_xlsx
from leak_check import ooxml_leaks, pdf_leaks


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def post(client, path, form):
    data = dict(form)
    data["file"] = (io.BytesIO(path.read_bytes()), path.name)
    return client.post("/process", data=data, content_type="multipart/form-data")


def audit_of(resp):
    return json.loads(base64.b64decode(resp.headers["X-Mask-Audit"]).decode())


@pytest.mark.parametrize("maker,name", [(make_docx, "in.docx"), (make_xlsx, "in.xlsx"), (make_pdf, "in.pdf")])
def test_values_entered_in_form(client, tmp_path, secrets, secret_map, maker, name):
    src = maker(tmp_path / name, secret_map)
    resp = post(client, src, {f"val_{i}": s for i, s in enumerate(secrets)})
    assert resp.status_code == 200, resp.get_data(as_text=True)
    out = tmp_path / ("out_" + name)
    out.write_bytes(resp.data)
    leaks = pdf_leaks(out, secrets) if name.endswith(".pdf") else ooxml_leaks(out, secrets)
    assert leaks == {}
    assert audit_of(resp) == []


@pytest.mark.parametrize("maker,name", [(make_docx, "in.docx"), (make_pdf, "in.pdf")])
def test_auto_scan_candidates(client, tmp_path, secrets, secret_map, maker, name):
    src = maker(tmp_path / name, secret_map)
    cands = [{"value": s, "label": "会社名(推定)"} for s in secrets]
    resp = post(client, src, {"auto_scan_candidates": json.dumps(cands, ensure_ascii=False)})
    assert resp.status_code == 200
    out = tmp_path / ("out_" + name)
    out.write_bytes(resp.data)
    leaks = pdf_leaks(out, secrets) if name.endswith(".pdf") else ooxml_leaks(out, secrets)
    assert leaks == {}
    if name.endswith(".docx"):
        from docx import Document
        text = "\n".join(p.text for p in Document(str(out)).paragraphs)
        assert "《会社名》" in text  # 検出方式の補足 "(推定)" はラベルに含めない


def test_rejects_when_nothing_to_mask(client, tmp_path, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    resp = post(client, src, {})
    assert resp.status_code == 400


def test_xlsx_image_part_outside_media_ignored(client, tmp_path, secrets, secret_map):
    """画像指定は xl/media/ 配下だけ受け付ける（任意パートの書き換え防止）"""
    import zipfile
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    resp = post(client, src, {"val_0": secrets[0], "img_part": "xl/workbook.xml"})
    assert resp.status_code == 200
    out = tmp_path / "out.xlsx"
    out.write_bytes(resp.data)
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/workbook.xml").startswith(b"<")


def test_pdf_selected_image(client, tmp_path, secrets, secret_map):
    """画面で選んだロゴ（img_xref）が実際に黒塗りされる"""
    import fitz
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    with fitz.open(str(src)) as doc:
        xref = doc[0].get_images()[0][0]
        before = doc[0].get_pixmap(clip=fitz.Rect(300, 60, 380, 100)).samples
    resp = post(client, src, {"val_0": secrets[0], "img_xref": str(xref)})
    assert resp.status_code == 200
    out = tmp_path / "out.pdf"
    out.write_bytes(resp.data)
    with fitz.open(str(out)) as doc:
        pm = doc[0].get_pixmap(clip=fitz.Rect(302, 62, 378, 98))
    pixels = {pm.samples[i:i + 3] for i in range(0, len(pm.samples), pm.n)}
    assert pixels == {b"\x00\x00\x00"}
