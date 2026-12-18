"""マスク後のプレビュー（/preview・/preview_page）: 保存せずに、マスク後の状態を画面に返す。

PDF・画像はマスク後のページの絵、ほか（Word・Excel・PowerPoint・テキスト）は「どこの、何が、何に変わったか」の一覧。
"""
import base64
import io
import os

import fitz
import pytest
from PIL import Image

import app as app_module
from app import app
from builders import make_docx, make_pdf, make_pptx, make_xlsx, png_bytes


@pytest.fixture
def client():
    app.config["TESTING"] = True
    return app.test_client()


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def post(client, route, path, form):
    data = dict(form)
    data["file"] = (io.BytesIO(path.read_bytes()), path.name)
    return client.post(route, data=data, content_type="multipart/form-data")


def _vals(secrets):
    return {f"val_{i}": s for i, s in enumerate(secrets)}


@pytest.mark.parametrize("maker,name", [(make_docx, "in.docx"), (make_xlsx, "in.xlsx"), (make_pptx, "in.pptx")])
def test_office_preview_lists_changes(client, tmp_path, secrets, secret_map, maker, name):
    """Office はファイルを返さず、変わった所の一覧を返す。どの値も「前」に出て、「後」には残らない"""
    src = maker(tmp_path / name, secret_map)
    resp = post(client, "/preview", src, _vals(secrets))
    assert resp.status_code == 200 and resp.is_json
    body = resp.get_json()
    assert body["kind"] == "changes" and body["total"] >= len(body["changes"]) > 0 and not body["note"]
    befores = " ".join(c["before"] for c in body["changes"])
    afters = " ".join(c["after"] for c in body["changes"])
    for s in secrets:
        assert s in befores, f"{s} が一覧の「前」に出ていない"
        assert s not in afters, f"{s} が一覧の「後」に残っている"
    assert "《" in afters
    assert all(c["where"] and c["before"] != c["after"] for c in body["changes"])
    assert body["audit"] == [] and body["audit_error"] is None


def test_xlsx_preview_names_cells_and_sheet(client, tmp_path, secrets, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    body = post(client, "/preview", src, _vals(secrets)).get_json()
    assert any("!" in c["where"] for c in body["changes"]), "セルの番地（シート!A1）が出ていない"


def test_text_preview_lists_lines(client, tmp_path, secrets):
    src = tmp_path / "memo.txt"
    src.write_text(f"件名: 打合せ\n客先: {secrets[0]}\n担当: {secrets[1]}\n以上\n", encoding="utf-8")
    body = post(client, "/preview", src, _vals(secrets)).get_json()
    assert body["kind"] == "changes"
    assert [c["where"] for c in body["changes"]] == ["2行目", "3行目"]
    assert secrets[0] in body["changes"][0]["before"] and secrets[0] not in body["changes"][0]["after"]


def _png(data_url):
    return Image.open(io.BytesIO(base64.b64decode(data_url.split(",", 1)[1]))).convert("RGB")


def test_pdf_preview_shows_masked_pages_and_pages_through(client, tmp_path, secrets, secret_map):
    """PDF はマスク後のページの絵を返す。別のページも、マスクをやり直さずに見られる"""
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    d = fitz.open(src)
    d.new_page().insert_text((72, 72), f"最後のページ {secrets[3]}", fontname="japan")
    two = tmp_path / "two.pdf"
    n = len(d)
    d.save(two)
    resp = post(client, "/preview", two, _vals(secrets))
    body = resp.get_json()
    assert body["kind"] == "pages" and body["total"] == n and body["page"] == 1 and body["token"]
    first = _png(body["image"])
    before = _png(app_module.render_pdf_pages(two.read_bytes(), max_pages=1)[0]["image"])
    assert first.size == before.size and first.tobytes() != before.tobytes(), "マスク後の絵が原本と同じ"
    # 黒塗りの分、黒い画素が増えている
    black = lambda im: sum(1 for px in im.getdata() if px == (0, 0, 0))  # noqa: E731
    assert black(first) > black(before)

    r2 = client.post("/preview_page", data={"token": body["token"], "page": str(n)})
    b2 = r2.get_json()
    assert r2.status_code == 200 and b2["page"] == n and b2["total"] == n and b2["image"] != body["image"]
    # 範囲外のページ番号は、ある範囲に寄せる
    assert client.post("/preview_page", data={"token": body["token"], "page": "99"}).get_json()["page"] == n
    assert client.post("/preview_page", data={"token": body["token"], "page": "0"}).get_json()["page"] == 1


def test_preview_page_unknown_token(client):
    r = client.post("/preview_page", data={"token": "nope", "page": "1"})
    assert r.status_code == 400 and "プレビュー" in r.get_json()["error"]


def test_previews_kept_in_memory_are_limited(client, tmp_path, secrets, secret_map):
    """メモリーに持つマスク後の PDF は直近の数件だけ"""
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    tokens = [post(client, "/preview", src, _vals(secrets)).get_json()["token"] for _ in range(5)]
    assert len(app_module._PREVIEWS) <= app_module._PREVIEWS_MAX
    assert client.post("/preview_page", data={"token": tokens[0], "page": "1"}).status_code == 400
    assert client.post("/preview_page", data={"token": tokens[-1], "page": "1"}).status_code == 200


def test_image_preview_shows_masked_image(client, tmp_path):
    src = tmp_path / "photo.png"
    src.write_bytes(png_bytes(size=(200, 100)))
    regions = '[{"page":0,"x0":10,"y0":10,"x1":100,"y1":60,"allPages":false}]'
    body = post(client, "/preview", src, {"regions": regions}).get_json()
    assert body["kind"] == "pages" and body["total"] == 1
    assert _png(body["image"]).getpixel((50, 30)) == (0, 0, 0)


def test_preview_leaves_no_temp_files(client, tmp_path, secrets, secret_map, monkeypatch):
    """プレビューも、原本の写し・マスク済みファイルを一時フォルダーに残さない"""
    root = tmp_path / "tmproot"
    root.mkdir()
    monkeypatch.setattr(app_module.tempfile, "tempdir", str(root))
    src = make_docx(tmp_path / "in.docx", secret_map)
    assert post(client, "/preview", src, _vals(secrets)).status_code == 200
    assert os.listdir(root) == []


def test_preview_reports_errors_like_process(client, tmp_path, secrets):
    bad = tmp_path / "a.docx"
    bad.write_bytes(b"garbage")
    app.config["TESTING"] = False
    try:
        r = post(client, "/preview", bad, _vals(secrets))
    finally:
        app.config["TESTING"] = True
    assert r.status_code == 400 and "読めません" in r.get_json()["error"]
