"""画像ファイル単体（PNG/JPEG等）: 画面で囲んだ範囲を黒塗りし、埋め込み情報（EXIF・GPS・
コメント・XMP・PNGのテキスト等）をすべて取り除く。画像内の文字は自動検出しない。"""
import base64
import io
import json

import pytest
from PIL import Image, ImageDraw

from leak_check import image_leaks, image_metadata_blocks
from mask_tool import UnsupportedFormatError, audit_file, process_file

RED = (220, 20, 20)
BG = (240, 240, 240)
BOX = (10, 5, 30, 15)  # 「文字」がある想定の範囲（表示上の座標）


def _canvas(size=(60, 30)):
    im = Image.new("RGB", size, BG)
    ImageDraw.Draw(im).rectangle(BOX, fill=RED)
    return im


def _exif(secrets, orientation=None):
    ex = Image.Exif()
    ex[0x013B] = secrets[3]                       # Artist
    ex[0x010E] = secrets[0]                       # ImageDescription
    ex[0x8298] = secrets[2]                       # Copyright
    ex[0x9C9D] = (secrets[1] + "\0").encode("utf-16-le")  # XPAuthor
    if orientation:
        ex[0x0112] = orientation
    gps = ex.get_ifd(0x8825)
    gps[1] = "N"
    gps[2] = (35.0, 41.0, 0.0)
    return ex


def _xmp(secrets):
    return ('<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
            f'<rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:creator>{secrets[0]}</dc:creator>'
            '</rdf:Description></rdf:RDF></x:xmpmeta>').encode("utf-8")


def make_jpeg(path, secrets, orientation=None):
    """orientation=6 のときは、スマホ写真と同じく画素を横倒しで保存し、表示時に回す指定を付ける"""
    im = _canvas()
    if orientation == 6:
        im = im.transpose(Image.Transpose.ROTATE_90)  # 表示時に右へ90度回すと元の向き
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=95, exif=_exif(secrets, orientation),
            comment=secrets[1].encode("utf-8"), xmp=_xmp(secrets))
    path.write_bytes(buf.getvalue() + ("TRAIL " + secrets[0]).encode("utf-8"))
    return path


def make_png(path, secrets):
    from PIL import PngImagePlugin
    info = PngImagePlugin.PngInfo()
    info.add_text("Author", secrets[3])
    info.add_itxt("Description", secrets[0])
    info.add_text("Comment", secrets[1], zip=True)
    buf = io.BytesIO()
    _canvas().save(buf, "PNG", pnginfo=info, exif=_exif(secrets))
    path.write_bytes(buf.getvalue() + secrets[2].encode())
    return path


def region(x0, y0, x1, y1):
    return {"page": 0, "x0": x0, "y0": y0, "x1": x1, "y1": y1, "allPages": True}


def _assert_boxed(out, size=(60, 30)):
    im = Image.open(out).convert("RGB")
    assert im.size == size
    x0, y0, x1, y1 = BOX
    for x in range(x0, x1 + 1):
        for y in range(y0, y1 + 1):
            assert max(im.getpixel((x, y))) < 40, (x, y, im.getpixel((x, y)))
    # 範囲外は元の色のまま（JPEGの誤差は許す）
    assert all(abs(a - b) < 25 for a, b in zip(im.getpixel((50, 25)), BG))


@pytest.mark.parametrize("maker,name", [(make_jpeg, "in.jpg"), (make_png, "in.png")])
def test_region_blackened_and_metadata_removed(tmp_path, secrets, rules, maker, name):
    src = maker(tmp_path / name, secrets)
    assert image_leaks(src, secrets) and image_metadata_blocks(src)  # 入力には入っている
    out = tmp_path / ("out" + src.suffix)
    process_file(src, out, rules, regions=[region(*BOX)])
    _assert_boxed(out)
    assert image_leaks(out, secrets) == []
    assert image_metadata_blocks(out) == []


@pytest.mark.parametrize("fmt,suffix", [("BMP", ".bmp"), ("GIF", ".gif"), ("TIFF", ".tif"), ("WEBP", ".webp")])
def test_other_formats(tmp_path, secrets, rules, fmt, suffix):
    src = tmp_path / ("in" + suffix)
    kw = {"exif": _exif(secrets)} if fmt in ("TIFF", "WEBP") else {}
    if fmt == "WEBP":
        kw["lossless"] = True
    if fmt == "TIFF":
        kw["description"] = secrets[0]
    _canvas().save(src, fmt, **kw)
    out = tmp_path / ("out" + suffix)
    process_file(src, out, rules, regions=[region(*BOX)])
    _assert_boxed(out)
    assert image_leaks(out, secrets) == []


def test_exif_orientation_matches_what_user_sees(tmp_path, secrets, rules):
    """スマホ写真は縦横を EXIF で指定している。画面に見えた向きの座標で塗り、向き情報は消す"""
    src = make_jpeg(tmp_path / "in.jpg", secrets, orientation=6)  # 表示は 60x30
    out = tmp_path / "out.jpg"
    process_file(src, out, rules, regions=[region(*BOX)])
    _assert_boxed(out)  # 表示上の向き・座標で塗られている
    assert image_metadata_blocks(out) == []


def test_no_region_still_strips_metadata_and_warns(tmp_path, secrets, rules):
    src = make_jpeg(tmp_path / "in.jpg", secrets)
    out = tmp_path / "out.jpg"
    warnings = process_file(src, out, rules, regions=[])
    assert image_leaks(out, secrets) == []
    assert any("範囲" in w for w in warnings)
    assert any("画像の中の文字" in w for w in warnings)


def test_animated_gif_refused(tmp_path, rules):
    src = tmp_path / "a.gif"
    frames = [Image.new("RGB", (10, 10), c) for c in (RED, BG)]
    frames[0].save(src, save_all=True, append_images=frames[1:])
    with pytest.raises(UnsupportedFormatError):
        process_file(src, tmp_path / "o.gif", rules, regions=[])
    assert not (tmp_path / "o.gif").exists()


def test_audit_reports_metadata_in_unmasked_image(tmp_path, secrets):
    src = make_jpeg(tmp_path / "in.jpg", secrets)
    flagged = audit_file("in.jpg", src.read_bytes(), secrets)
    assert flagged  # 未処理の画像なら埋め込み情報の残りを指摘する


# ---------- 画面 ----------

@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


def test_app_preview_and_process(client, tmp_path, secrets):
    src = make_jpeg(tmp_path / "photo.jpg", secrets, orientation=6)
    resp = client.post("/render_pages", data={"file": (io.BytesIO(src.read_bytes()), src.name), "page_num": "1"},
                       content_type="multipart/form-data")
    data = resp.get_json()
    assert data["total"] == 1
    page = data["pages"][0]
    assert (page["pdf_width"], page["pdf_height"]) == (60, 30)  # 表示上の大きさ
    assert page["image"].startswith("data:image/")

    resp = client.post("/process", data={
        "file": (io.BytesIO(src.read_bytes()), src.name),
        "regions": json.dumps([region(*BOX)]),
    }, content_type="multipart/form-data")
    assert resp.status_code == 200, resp.get_data(as_text=True)
    out = tmp_path / "out.jpg"
    out.write_bytes(resp.data)
    _assert_boxed(out)
    assert image_leaks(out, secrets) == []
    assert ".jpg" in resp.headers["Content-Disposition"] and "photo" not in resp.headers["Content-Disposition"]
    warnings = json.loads(base64.b64decode(resp.headers["X-Mask-Warnings"]).decode())
    assert any("画像の中の文字" in w for w in warnings)
    audit = json.loads(base64.b64decode(resp.headers["X-Mask-Audit"]).decode())
    assert audit == []
