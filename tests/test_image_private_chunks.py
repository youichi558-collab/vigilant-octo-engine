"""文書に貼った画像の独自データ（91周目まで残っていた）。
PNG の編集ソフトの独自の塊（Fireworks の mkBS は文字の層を含む編集前の元データを持つ）・名前を持つ sPLT/pCAL、
WebP の独自の塊、GIF の文字の拡張（Plain Text）。画素・色・透明・アニメーションに要る塊だけを残す。"""
import io
import zipfile
import zlib

import pytest
from PIL import Image

from builders import make_pptx, make_xlsx, put_media
from leak_check import ooxml_leaks
from mask_tool import process_file
from test_vector_image_text import RULES, SECRETS, VALUE, _docx_with_picture


def _png_chunk(kind, body):
    return len(body).to_bytes(4, "big") + kind + body + zlib.crc32(kind + body).to_bytes(4, "big")


def _png_with(kind, body):
    b = io.BytesIO()
    Image.new("RGB", (8, 8), (200, 0, 0)).save(b, "PNG")
    png = b.getvalue()
    return png[:33] + _png_chunk(kind, body) + png[33:]


def _webp_with_private():
    b = io.BytesIO()
    Image.new("RGB", (8, 8), (200, 0, 0)).save(b, "WEBP")
    w = b.getvalue()
    body = VALUE.encode("utf-16-le")
    chunk = b"PRIV" + len(body).to_bytes(4, "little") + body + (b"\0" if len(body) & 1 else b"")
    riff = w[8:] + chunk
    return b"RIFF" + len(riff).to_bytes(4, "little") + riff


def _gif_with_plain_text():
    b = io.BytesIO()
    Image.new("P", (8, 8)).save(b, "GIF")
    g = b.getvalue()
    text = VALUE.encode("utf-8")
    ext = b"\x21\x01\x0c" + bytes(12) + bytes([len(text)]) + text + b"\x00"
    return g[:-1] + ext + b"\x3b"


CASES = {
    "png_fireworks": (lambda: _png_with(b"mkBS", zlib.compress(VALUE.encode() * 10)), "png", "image/png"),
    "png_private": (lambda: _png_with(b"prVt", VALUE.encode()), "png", "image/png"),
    "png_splt": (lambda: _png_with(b"sPLT", VALUE.encode() + b"\0\x08" + bytes(6)), "png", "image/png"),
    "webp_private": (_webp_with_private, "webp", "image/webp"),
    "gif_plain_text": (_gif_with_plain_text, "gif", "image/gif"),
}


@pytest.mark.parametrize("suffix", [".docx", ".pptx"])
@pytest.mark.parametrize("case", CASES)
def test_private_image_data_removed(tmp_path, suffix, case):
    make, ext, ctype = CASES[case]
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    {".docx": _docx_with_picture, ".pptx": make_pptx}[suffix](src, SECRETS)
    put_media(src, "image1." + ext, make(), ctype)
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
    z = zipfile.ZipFile(out)
    data = z.read(next(n for n in z.namelist() if "/media/" in n))
    assert VALUE.encode() not in data and VALUE.encode("utf-16-le") not in data
    if case == "png_fireworks":
        assert b"mkBS" not in data
    Image.open(io.BytesIO(data)).load()  # 画像として開ける
