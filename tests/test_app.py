"""画面(Flask)の /process: 入力欄・自動検出候補からマスクして、検査結果が空で返ること"""
import base64
import io
import json
import re

import pytest

from builders import make_docx, make_pdf, make_pptx, make_xlsx, png_bytes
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
    resp = post(client, src, {"literal_values": "\n".join(secrets)})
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
    resp = post(client, src, {"literal_values": secrets[0], "img_part": "xl/workbook.xml"})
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
    resp = post(client, src, {"literal_values": secrets[0], "img_xref": str(xref)})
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
    resp = post(client, src, {"literal_values": secrets[0]})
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
    resp = post(client, src, {"literal_values": secrets[0], "img_part": "xl/media/image1.png"})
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
    resp = post(client, src, {"literal_values": "山田工業株式会社", "img_part": images[0]["part"]})
    assert resp.status_code == 200


def test_audit_error_is_reported(tmp_path, monkeypatch):
    """マスク後検査が例外で失敗したら、そのことをヘッダーで画面に伝える（黙って「残存なし」に見せない）"""
    import app as app_module
    monkeypatch.setattr(app_module, "audit_file", lambda *a, **k: (_ for _ in ()).throw(RuntimeError("boom")))
    src = tmp_path / "a.txt"
    src.write_text("山田工業株式会社", encoding="utf-8")
    client = app_module.app.test_client()
    resp = post(client, src, {"literal_values": "山田工業株式会社"})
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


# ---------- 13周目: ダウンロードのファイル名 ----------
# 「瑞穂野ケミカル様_納入仕様書.docx」のように客先名をファイル名に入れるのは普通。
# 中身を消しても、出力名にそのまま残ると共有した時点で漏れる。

def _download_name(resp) -> str:
    from urllib.parse import unquote
    cd = resp.headers["Content-Disposition"]
    return unquote(cd.split("filename*=UTF-8''", 1)[1]) if "filename*=" in cd else cd


@pytest.mark.parametrize("how", ["entered", "candidate", "pdf_line"])
def test_value_removed_from_download_name(client, tmp_path, secrets, secret_map, how):
    company = secrets[0]
    src = make_pdf(tmp_path / "x.pdf", secret_map)
    named = tmp_path / f"{company}様_納入仕様書(EQ-2024-0815).pdf"
    named.write_bytes(src.read_bytes())
    form = {"entered": {"literal_values": company + "\n" + secrets[3]},
            "candidate": {"auto_scan_candidates": json.dumps(
                [{"value": company, "label": "会社名"}, {"value": secrets[3], "label": "設備番号"}])},
            "pdf_line": {"candidate_texts": json.dumps([company, secrets[3]])}}[how]
    resp = post(client, named, form)
    assert resp.status_code == 200, resp.get_data(as_text=True)
    name = _download_name(resp)
    assert company not in name and "EQ-2024-0815" not in name, name
    assert re.fullmatch(r"マスク済み_\d{8}_\d{6}\.pdf", name), name


def test_download_name_never_uses_original_name(client, tmp_path, secrets, secret_map):
    """元のファイル名は使わない。入力欄に入れていない客先名・工事名・略称がファイル名に残ると、
    中身を消しても共有した時点で漏れる（《マスク》に置き換える方式は、書き方の違いが微妙に残った）"""
    src = make_docx(tmp_path / "瑞穂野ケミ_2号ライン改造_納入仕様書_改3.docx", secret_map)
    resp = post(client, src, {"literal_values": secrets[0]})
    name = _download_name(resp)
    assert re.fullmatch(r"マスク済み_\d{8}_\d{6}\.docx", name), name


def test_candidates_include_name_only_in_file_name(client, tmp_path):
    """客先名がファイル名にしか無い（本文は「貴社」等）ときも候補に出る"""
    src = tmp_path / "瑞穂野ケミカル様_打合せメモ.txt"
    src.write_text("貴社ご担当者様\n打合せ内容\n", encoding="utf-8")
    resp = client.post("/scan_candidates", data={"file": (io.BytesIO(src.read_bytes()), src.name)},
                       content_type="multipart/form-data")
    cands = resp.get_json()["candidates"]
    hit = [c for c in cands if c["value"] == "瑞穂野ケミカル"]
    assert hit and "ファイル名" in hit[0]["label"], cands


def test_browser_opens_only_after_server_accepts():
    """ブラウザは、サーバーが受け付けを始めてから開く（先に開くと「アクセスできません」と出る）"""
    import socket
    import time
    from app import open_browser_when_ready
    sock = socket.socket()
    sock.bind(("127.0.0.1", 0))
    port = sock.getsockname()[1]
    opened = []
    t = open_browser_when_ready("http://127.0.0.1:%d" % port, port, opener=opened.append)
    time.sleep(0.6)
    assert not opened, "受け付け前に開いた"
    sock.listen()
    t.join(5)
    sock.close()
    assert opened == ["http://127.0.0.1:%d" % port]


def test_browser_is_not_opened_when_server_never_starts():
    from app import open_browser_when_ready
    import socket
    sock = socket.socket()
    sock.bind(("127.0.0.1", 0))
    port = sock.getsockname()[1]
    sock.close()
    opened = []
    open_browser_when_ready("http://x", port, opener=opened.append, tries=2).join(5)
    assert not opened


def _send(client, route, name, data):
    return client.post(route, data={"file": (io.BytesIO(data), name)}, content_type="multipart/form-data")


@pytest.mark.parametrize("name", ["memo.txt", "list.csv", "page.html", "in.docx", "in.xlsx", "memo.odt", "noext"])
def test_render_pages_says_when_format_has_no_pages(client, name):
    """ページ表示は PDF と画像だけ。それ以外を送られても落ちず（HTTP 500 にせず）、表示できないと分かる文を返す"""
    resp = _send(client, "/render_pages", name, "山田工業株式会社".encode("utf-8"))
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["pages"] == [] and body["total"] == 0 and body["text_lines"] == []
    assert "PDF" in body["error"]


# 拡張子なしはテキストとして扱う対応形式
@pytest.mark.parametrize("name", ["memo.txt", "list.csv", "page.html", "photo.png", "noext"])
def test_extract_images_empty_for_formats_without_image_list(client, name):
    """画像一覧は PDF と Office だけ。テキスト・画像ファイル単体は落ちず、空の一覧を返す"""
    data = png_bytes() if name.endswith(".png") else "山田工業株式会社".encode("utf-8")
    resp = _send(client, "/extract_images", name, data)
    assert resp.status_code == 200
    assert resp.get_json() == {"images": []}


@pytest.mark.parametrize("name", ["memo.odt", "archive.zip"])
def test_extract_images_says_when_format_unsupported(client, name):
    """対応していない形式は「画像なし」に見せず、対応していないと返す"""
    resp = _send(client, "/extract_images", name, b"x")
    assert resp.status_code == 200
    body = resp.get_json()
    assert body["images"] == [] and "対応していません" in body["error"]


BROKEN = [(r, n, d) for r in ("/render_pages", "/extract_images", "/scan_candidates")
          for n, d in (("a.pdf", b"garbage"), ("a.pdf", b""), ("a.docx", b"garbage"), ("a.xlsx", b"garbage"),
                       ("a.pptx", b"garbage"), ("a.docx", b"PK\x03\x04garbage"))
          if not (r == "/render_pages" and not n.endswith(".pdf"))]  # ページ表示は PDF と画像だけ（別のテスト）


@pytest.mark.parametrize("route,name,data", BROKEN)
def test_broken_file_is_reported_not_500(route, name, data):
    """壊れたファイル（拡張子は PDF・Office だが中身が違う）は HTTP 500 にせず、読めないと分かる文を返す
    （500 だと画面はサーバーの故障として扱い「起動し直して」と出る）。「候補なし」「画像なし」にも見せない"""
    from app import app
    app.config["TESTING"] = False  # 画面と同じく、例外は HTTP 500 になる
    try:
        resp = _send(app.test_client(), route, name, data)
    finally:
        app.config["TESTING"] = True
    assert resp.status_code == 200
    assert "読めません" in resp.get_json()["error"]


@pytest.mark.parametrize("name,data", [("a.pdf", b"garbage"), ("a.pdf", b""), ("a.docx", b"garbage"),
                                       ("a.xlsx", b""), ("a.pptx", b"garbage"), ("a.docx", b"PK\x03\x04garbage")])
def test_process_broken_file_is_reported_not_500(name, data):
    """壊れたファイルで「マスク実行」を押したとき、HTTP 500 と内部のエラー文（英語・一時フォルダーの場所）ではなく、
    読めないと分かる文を返す。ファイルは返さない"""
    from app import app
    app.config["TESTING"] = False
    try:
        resp = app.test_client().post("/process", data={
            "file": (io.BytesIO(data), name), "literal_values": "山田工業株式会社",
        }, content_type="multipart/form-data")
    finally:
        app.config["TESTING"] = True
    assert resp.status_code == 400
    err = resp.get_json()["error"]
    assert "読めません" in err
    assert "tmp" not in err and "input." not in err and "output." not in err
