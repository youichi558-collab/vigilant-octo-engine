"""文書に貼った写真の埋め込み情報（撮影者名等）は、部品の名前の拡張子に関係なく取り除く。
image1.bin のような名前でも Office は中身で判断して写真として表示するため、
拡張子で対象を決めていたときは埋め込み情報がそのまま残っていた（79周目）。"""
import io

import pytest
from PIL import Image

from builders import make_pptx, make_xlsx, put_media
from leak_check import ooxml_leaks
from mask_tool import process_file
from test_vector_image_text import SECRETS, RULES, VALUE, _docx_with_picture

NAME = VALUE


def _jpeg_with_author():
    ex = Image.Exif()
    ex[0x9C9D] = (NAME + "\0").encode("utf-16-le")  # XPAuthor
    b = io.BytesIO()
    Image.new("RGB", (8, 8)).save(b, "JPEG", exif=ex)
    return b.getvalue()


def _png_with_text():
    from PIL.PngImagePlugin import PngInfo
    info = PngInfo()
    info.add_itxt("Author", NAME)
    b = io.BytesIO()
    Image.new("RGB", (8, 8)).save(b, "PNG", pnginfo=info)
    return b.getvalue()


@pytest.mark.parametrize("suffix", [".docx", ".xlsx", ".pptx"])
@pytest.mark.parametrize("name,maker", [("image1.bin", _jpeg_with_author), ("image1.dat", _png_with_text)])
def test_image_metadata_removed_whatever_the_part_name(tmp_path, suffix, name, maker):
    src = tmp_path / f"in{suffix}"
    {".docx": _docx_with_picture, ".xlsx": make_xlsx, ".pptx": make_pptx}[suffix](src, SECRETS)
    put_media(src, name, maker(), "image/jpeg")
    assert ooxml_leaks(src, [NAME])
    out = tmp_path / f"out{suffix}"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [NAME])


def test_audit_reports_image_metadata_left(tmp_path):
    """マスク後検査も、拡張子に関係なく埋め込み情報が残った画像を知らせる（マスクを通さずに確かめる）"""
    from mask_tool import audit_file
    src = tmp_path / "in.docx"
    _docx_with_picture(src, SECRETS)
    put_media(src, "image1.bin", _jpeg_with_author(), "image/jpeg")
    found = audit_file(src.name, src.read_bytes(), [NAME])
    assert any(f["location"] == "画像の埋め込み情報" for f in found), found
