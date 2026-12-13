"""PDF の JPEG 2000 画像（JPXDecode）の情報（箱の XML・uuid・符号の中のコメント）。
残っていて、マスク後検査も見ていなかった（92周目）。画素と色はそのまま残す。"""
import io

import fitz
import pytest
from PIL import Image

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import _strip_jp2_metadata, audit_pdf, process_file

VALUE = "SuzukiIchiro"
RULES = build_literal_rules([("無関係", "《マスク》")])  # 値の入力に関係なく取り除く


def _box(kind, body):
    return (8 + len(body)).to_bytes(4, "big") + kind + body


def _jp2_with_info():
    b = io.BytesIO()
    Image.new("RGB", (30, 30), (200, 10, 10)).save(b, "JPEG2000", comment=VALUE.encode())
    data = b.getvalue()
    return data + _box(b"xml ", f"<x>{VALUE}</x>".encode()) + _box(b"uuid", bytes(16) + VALUE.encode())


def _pdf(path, data):
    doc = fitz.open()
    doc.new_page().insert_image(fitz.Rect(50, 50, 150, 150), stream=data)
    doc.save(path)


@pytest.mark.parametrize("form", ["jp2", "codestream"])
def test_jpeg2000_info_removed(tmp_path, form):
    data = _jp2_with_info()
    if form == "codestream":
        b = io.BytesIO()
        Image.new("RGB", (30, 30), (200, 10, 10)).save(b, "JPEG2000", comment=VALUE.encode(), no_jp2=True)
        data = b.getvalue()
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    _pdf(src, data)
    assert pdf_leaks(src, [VALUE])
    assert audit_pdf(src, []), "検査が埋め込み情報を見つけられない"
    process_file(src, out, RULES)
    assert not pdf_leaks(out, [VALUE])
    assert not audit_pdf(out, [VALUE])
    assert fitz.open(out)[0].get_pixmap().pixel(100, 100) == (200, 10, 10), "画素が変わった"


def test_jpeg2000_tile_comment_removed():
    """タイルの見出しの中のコメントを除いたら、タイルの長さを直す（画像として読める）"""
    b = io.BytesIO()
    Image.new("RGB", (30, 30), (200, 10, 10)).save(b, "JPEG2000", no_jp2=True)
    cs = b.getvalue()
    sot = cs.index(b"\xff\x90")
    psot = int.from_bytes(cs[sot + 6:sot + 10], "big")
    com = b"\xff\x64" + (4 + len(VALUE)).to_bytes(2, "big") + b"\x00\x01" + VALUE.encode()
    tile = bytearray(cs[sot:sot + 12]) + com + cs[sot + 12:sot + psot]
    tile[6:10] = (psot + len(com)).to_bytes(4, "big")
    data = cs[:sot] + bytes(tile) + cs[sot + psot:]
    Image.open(io.BytesIO(data)).load()
    new = _strip_jp2_metadata(data)
    assert VALUE.encode() not in new
    im = Image.open(io.BytesIO(new))
    im.load()
    assert im.getpixel((5, 5)) == (200, 10, 10)
