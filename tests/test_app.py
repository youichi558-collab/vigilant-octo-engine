"""画面(Flask)の /process: 入力欄・自動検出候補からマスクして、検査結果が空で返ること"""
import base64
import io
import json

import pytest

from builders import make_docx, make_pdf, make_pptx, make_xlsx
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


@pytest.mark.parametrize("maker,name", [(make_docx, "in.docx"), (make_xlsx, "in.xlsx"), (make_pptx, "in.pptx"), (make_pdf, "in.pdf")])
def test_values_entered_in_form(client, tmp_path, secrets, secret_map, maker, name):
    src = maker(tmp_path / name, secret_map)
    resp = post(client, src, {f"val_{i}": s for i, s in enumerate(secrets)})
    assert resp.status_code == 200, resp.get_data(as_text=True)
    out = tmp_path / ("out_" + name)
    out.write_bytes(resp.data)
    leaks = pdf_leaks(out, secrets) if name.endswith(".pdf") else ooxml_leaks(out, secrets)
    assert leaks == {}
    assert audit_of(resp) == []


@pytest.mark.parametrize("maker,name", [(make_docx, "in.docx"), (make_pptx, "in.pptx"), (make_pdf, "in.pdf")])
def test_auto_scan_candidates(client, tmp_path, secrets, secret_map, maker, name):
    src = maker(tmp_path / name, secret_map)
    cands = [{"value": s, "label": "会社名(推定)"} for s in secrets]
    resp = post(client, src, {"auto_scan_candidates": json.dumps(cands, ensure_ascii=False)})
    assert resp.status_code == 200
    out = tmp_path / ("out_" + name)
    out.write_bytes(resp.data)
    leaks = pdf_leaks(out, secrets) if name.endswith(".pdf") else ooxml_leaks(out, secrets)
    assert leaks == {}
    if name.endswith(".pptx"):
        from pptx import Presentation
        assert Presentation(str(out)).slides[0].shapes.title.text == "《会社名》 御中"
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


@pytest.mark.parametrize("name", ["memo.rtf", "doc.odt", "archive.zip", "slides.key"])
def test_unsupported_format_rejected(client, tmp_path, secrets, name):
    """非対応形式は原本を「マスク済み」として返さない（中身が丸ごと残るため）"""
    src = tmp_path / name
    src.write_bytes(f"{secrets[0]}".encode("utf-8"))
    resp = post(client, src, {"val_0": secrets[0]})
    assert resp.status_code == 400
    assert secrets[0].encode() not in resp.data
    assert "対応していない" in resp.get_json()["error"]


def test_warnings_returned(client, tmp_path, secrets, secret_map):
    """処理中の警告（塗れなかった画像等）を画面に返す"""
    import zipfile
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    # 塗れない形式の画像として、PNGの中身を壊す
    from builders import rewrite_zip
    with zipfile.ZipFile(src) as z:
        items = {n: z.read(n) for n in z.namelist()}
    items["xl/media/image1.png"] = b"not an image"
    with zipfile.ZipFile(src, "w") as z:
        for n, d in items.items():
            z.writestr(n, d)
    resp = post(client, src, {"val_0": secrets[0], "img_part": "xl/media/image1.png"})
    assert resp.status_code == 200
    warnings = json.loads(base64.b64decode(resp.headers["X-Mask-Warnings"]).decode())
    assert any("image1.png" in w for w in warnings)


def test_pptx_scan_and_images(client, tmp_path, secret_map):
    """候補検出と画像一覧がPPTXでも動く（画像はZIP内パスで選ぶ）"""
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    resp = client.post("/scan_candidates", data={"file": (io.BytesIO(src.read_bytes()), "in.pptx")},
                       content_type="multipart/form-data")
    values = [c["value"] for c in resp.get_json()["candidates"]]
    assert any("山田工業株式会社" in v for v in values)
    resp = client.post("/extract_images", data={"file": (io.BytesIO(src.read_bytes()), "in.pptx")},
                       content_type="multipart/form-data")
    images = resp.get_json()["images"]
    assert images and all(i["part"].startswith("ppt/media/") for i in images)
    resp = post(client, src, {"val_0": "山田工業株式会社", "img_part": images[0]["part"]})
    assert resp.status_code == 200


def test_audit_error_is_reported(tmp_path, monkeypatch):
    """マスク後検査が例外で失敗したら、そのことをヘッダーで画面に伝える（黙って「残存なし」に見せない）"""
    import app as app_module
    monkeypatch.setattr(app_module, "audit_file", lambda *a, **k: (_ for _ in ()).throw(RuntimeError("boom")))
    src = tmp_path / "a.txt"
    src.write_text("山田工業株式会社", encoding="utf-8")
    client = app_module.app.test_client()
    resp = post(client, src, {"val_0": "山田工業株式会社"})
    assert resp.status_code == 200
    assert "X-Mask-Audit" not in resp.headers
    assert "boom" in base64.b64decode(resp.headers["X-Mask-Audit-Error"]).decode()


def test_too_large_file_says_so(client, monkeypatch):
    """上限を超えるファイルは「大きすぎる」と分かる文で返す（HTMLの413だと理由が分からない）"""
    from app import app
    monkeypatch.setitem(app.config, "MAX_CONTENT_LENGTH", 1000)
    for path in ("/process", "/scan_candidates", "/extract_images", "/render_pages"):
        resp = client.post(path, data={"file": (io.BytesIO(b"x" * 5000), "a.txt")},
                           content_type="multipart/form-data")
        assert resp.status_code == 413
        assert "大きすぎ" in resp.get_json()["error"], path
