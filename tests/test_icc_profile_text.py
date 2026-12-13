"""文書に貼った写真の色の情報（ICC プロファイル）の文字の項目（説明・著作権等）に名前が入っていると、
色のために残している部分なので消えずに残っていた（88周目）。色の計算に使う部分は残し、文字だけを消す。"""
import io
import zipfile

import pytest
from PIL import Image, ImageCms

from builders import make_pptx, make_xlsx, put_media
from leak_check import ooxml_leaks
from mask_tool import process_file
from test_vector_image_text import RULES, SECRETS, VALUE, _docx_with_picture

BASE = ImageCms.ImageCmsProfile(ImageCms.createProfile("sRGB")).tobytes()


def _profile_with_text():
    """説明（desc）の文字を値に書き換え、末尾の隙間にも値を入れた ICC"""
    icc = bytearray(BASE)
    count = int.from_bytes(icc[128:132], "big")
    for k in range(count):
        e = 132 + 12 * k
        if icc[e:e + 4] == b"desc":
            off = int.from_bytes(icc[e + 4:e + 8], "big")
            typ = bytes(icc[off:off + 4])
            if typ == b"mluc":
                so = off + int.from_bytes(icc[off + 24:off + 28], "big")
                ln = int.from_bytes(icc[off + 20:off + 24], "big")
                text = VALUE.encode("utf-16-be")[:ln]
                icc[so:so + len(text)] = text
    return bytes(icc) + ("(c) " + VALUE).encode("utf-16-be")


@pytest.mark.parametrize("suffix", [".docx", ".xlsx", ".pptx"])
@pytest.mark.parametrize("fmt,ext,ctype", [("JPEG", "jpg", "image/jpeg"), ("PNG", "png", "image/png"),
                                           ("WEBP", "webp", "image/webp")])
def test_icc_text_removed_colour_kept(tmp_path, suffix, fmt, ext, ctype):
    b = io.BytesIO()
    Image.new("RGB", (8, 8), (200, 10, 10)).save(b, fmt, icc_profile=_profile_with_text())
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    {".docx": _docx_with_picture, ".xlsx": make_xlsx, ".pptx": make_pptx}[suffix](src, SECRETS)
    put_media(src, "image1." + ext, b.getvalue(), ctype)
    assert ooxml_leaks(src, [VALUE])
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
    z = zipfile.ZipFile(out)
    data = z.read(next(n for n in z.namelist() if "/media/" in n))
    icc = Image.open(io.BytesIO(data)).info.get("icc_profile")
    assert icc, "色の情報は残す"
    ImageCms.ImageCmsProfile(io.BytesIO(icc))  # 色の情報として読める


@pytest.mark.parametrize("fmt", ["JPEG", "PNG"])
def test_icc_text_removed_in_pdf(tmp_path, fmt):
    """PDF に貼った画像の色の情報（ICCBased の色空間・JPEG の中の ICC）"""
    import fitz
    from leak_check import pdf_leaks
    from mask_tool import audit_pdf
    b = io.BytesIO()
    Image.new("RGB", (30, 30), (200, 10, 10)).save(b, fmt, icc_profile=_profile_with_text())
    doc = fitz.open()
    doc.new_page().insert_image(fitz.Rect(50, 50, 150, 150), stream=b.getvalue())
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    doc.save(src)
    assert pdf_leaks(src, [VALUE])
    process_file(src, out, RULES)
    assert not pdf_leaks(out, [VALUE])
    assert not audit_pdf(out, [VALUE])
    assert fitz.open(out)[0].get_images(), "画像は残す"
