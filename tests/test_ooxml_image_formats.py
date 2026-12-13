"""文書に貼った TIFF・GIF・WebP の埋め込み情報（50周目）。

JPEG・PNG の埋め込み情報は取り除いていたが、TIFF（スキャナーの画像。作成者・文書名・説明のタグ）・
GIF（コメント）・WebP（EXIF・XMP）はそのまま残っていた。TIFF の2ページ目以降は文書に表示されないのに
残っていた（隠れたページ）。
"""
import io
import zipfile

import docx
import pytest
from docx.shared import Cm
from PIL import Image

from app import build_literal_rules
from leak_check import ooxml_leaks
from mask_tool import _strip_image_metadata, process_file

A = "SuzukiIchiro"
RULES = build_literal_rules([("無関係な値", "x")])  # 値の指定が無くても取り除く


def _tiff():
    b = io.BytesIO()
    im, im2 = Image.new("RGB", (40, 20), (200, 0, 0)), Image.new("RGB", (40, 20), (0, 0, 200))
    im.save(b, "TIFF", tiffinfo={315: A, 270: A + " desc", 269: "C:\\\\Users\\\\" + A}, save_all=True, append_images=[im2])
    return b.getvalue()


def _gif():
    b = io.BytesIO()
    frames = [Image.new("RGB", (40, 20), c).convert("P") for c in ((255, 0, 0), (0, 0, 255))]
    frames[0].save(b, "GIF", comment=A.encode(), save_all=True, append_images=frames[1:], duration=100, loop=0)
    return b.getvalue()


def _docx_with(path, data):
    d = docx.Document()
    d.add_paragraph("本文")
    d.add_picture(io.BytesIO(data), width=Cm(3))
    d.save(path)
    return path


@pytest.mark.parametrize("name,make", [("TIFF", _tiff), ("GIF", _gif)])
def test_image_metadata_removed_in_docx(tmp_path, name, make):
    src, out = _docx_with(tmp_path / "in.docx", make()), tmp_path / "out.docx"
    assert ooxml_leaks(src, [A]), "前提"
    warnings = process_file(src, out, RULES)
    assert not ooxml_leaks(out, [A])
    with zipfile.ZipFile(out) as z:
        media = [n for n in z.namelist() if "/media/" in n]
        im = Image.open(io.BytesIO(z.read(media[0])))
        if name == "TIFF":
            assert getattr(im, "n_frames", 1) == 1, "隠れた2ページ目が残っている"
            assert im.getpixel((0, 0)) == (200, 0, 0)
            assert any("2ページ目以降" in w for w in warnings), warnings
        else:
            assert getattr(im, "n_frames", 1) == 2, "アニメーションのコマは残す"
    docx.Document(out)


def test_webp_metadata_removed():
    b = io.BytesIO()
    ex = Image.Exif()
    ex[315] = A
    Image.new("RGB", (40, 20), (200, 0, 0)).save(b, "WEBP", exif=ex.tobytes(), xmp=f"<x>{A}</x>".encode(), lossless=True)
    data = b.getvalue()
    assert A.encode() in data
    new = _strip_image_metadata(data)
    assert new and A.encode() not in new
    im = Image.open(io.BytesIO(new))
    assert im.size == (40, 20) and im.convert("RGB").getpixel((0, 0)) == (200, 0, 0)
