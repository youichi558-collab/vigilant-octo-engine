"""文書に貼った写真の埋め込み情報（15周目）。

スマホ・デジカメの写真を Word/PowerPoint/Excel/PDF に貼ると、JPEG の EXIF（撮影者・説明・著作権・
GPS）、XMP、コメントがそのまま入る。画像ファイル単体では取り除いていたが、文書の中の画像は
残っていた。画素は描き直さず（画質を落とさない）、情報の部分だけを取り除く。向きの情報は残す。
"""
import io
import zipfile

import fitz
import pytest
from PIL import Image

from leak_check import image_metadata_blocks, ooxml_leaks, pdf_leaks
from mask_tool import process_file
from test_image import make_jpeg, make_png

SEC = ["山田工業株式会社", "鈴木一郎", "03-1234-5678", "suzuki.ichiro"]


def _photo(tmp_path, kind="jpeg", orientation=None):
    if kind == "png":
        p = make_png(tmp_path / "p.png", SEC)
    else:
        p = make_jpeg(tmp_path / "p.jpg", SEC, orientation)
    raw = p.read_bytes()
    if b"TRAIL" in raw:  # 末尾の余分なデータは文書に貼ると落ちることが多いので外す
        p.write_bytes(raw[:raw.rfind(b"TRAIL")])
    return p


def _media(out, ext):
    with zipfile.ZipFile(out) as z:
        return {n: z.read(n) for n in z.namelist()
                if "/media/" in n and n.lower().endswith(ext)}


def _no_meta(tmp_path, data: bytes):
    t = tmp_path / ("t.png" if data[:4] == b"\x89PNG" else "t.jpg")
    t.write_bytes(data)
    blocks = [b for b in image_metadata_blocks(t) if b not in ("JPEG:E0", "JPEG:EE", "JPEG:E2")]
    return blocks


def _make(kind, tmp_path, photo):
    if kind == "docx":
        from docx import Document
        from docx.shared import Inches
        d = Document()
        d.add_paragraph("写真")
        d.add_picture(str(photo), width=Inches(1))
        d.save(tmp_path / "in.docx")
    elif kind == "pptx":
        from pptx import Presentation
        prs = Presentation()
        prs.slides.add_slide(prs.slide_layouts[6]).shapes.add_picture(str(photo), 0, 0)
        prs.save(tmp_path / "in.pptx")
    else:
        from openpyxl import Workbook
        from openpyxl.drawing.image import Image as XLImage
        wb = Workbook()
        wb.active.add_image(XLImage(str(photo)), "B2")
        wb.save(tmp_path / "in.xlsx")
    return tmp_path / f"in.{kind}"


@pytest.mark.parametrize("img", ["jpeg", "png"])
@pytest.mark.parametrize("kind", ["docx", "pptx", "xlsx"])
def test_office_photo_metadata_removed(tmp_path, kind, img):
    src = _make(kind, tmp_path, _photo(tmp_path, img))
    assert ooxml_leaks(src, SEC), "前提: 写真に情報が入っている"
    out = tmp_path / f"out.{kind}"
    warnings = process_file(src, out, [])
    assert ooxml_leaks(out, SEC) == {}
    media = _media(out, (".jpg", ".jpeg", ".png"))
    assert media
    for name, data in media.items():
        assert _no_meta(tmp_path, data) == [], name
        Image.open(io.BytesIO(data)).load()  # 画像として壊れていない
    assert any("写真" in w or "画像の埋め込み情報" in w for w in warnings), warnings


def test_office_photo_pixels_unchanged(tmp_path):
    """画素は描き直さない（JPEG を圧縮し直すと画質が落ちる）"""
    photo = _photo(tmp_path)
    src = _make("docx", tmp_path, photo)
    out = tmp_path / "out.docx"
    process_file(src, out, [])
    (data,) = _media(out, (".jpg", ".jpeg")).values()
    assert list(Image.open(io.BytesIO(data)).getdata()) == list(Image.open(photo).getdata())


def test_office_photo_orientation_kept(tmp_path):
    """スマホの縦写真（向きの情報で回して表示する）が横倒しにならない"""
    src = _make("docx", tmp_path, _photo(tmp_path, orientation=6))
    out = tmp_path / "out.docx"
    process_file(src, out, [])
    (data,) = _media(out, (".jpg", ".jpeg")).values()
    assert Image.open(io.BytesIO(data)).getexif().get(0x0112) == 6
    assert ooxml_leaks(out, SEC) == {}


@pytest.mark.parametrize("img", ["jpeg", "png"])
def test_pdf_photo_metadata_removed(tmp_path, img):
    photo = _photo(tmp_path, img)
    doc = fitz.open()
    doc.new_page().insert_image(fitz.Rect(50, 50, 250, 250), filename=str(photo))
    src = tmp_path / "in.pdf"
    doc.save(src)
    out = tmp_path / "out.pdf"
    process_file(src, out, [])
    doc = fitz.open(out)
    for x in range(1, doc.xref_length()):
        if doc.xref_is_stream(x):
            raw = doc.xref_stream_raw(x)
            for s in SEC:
                for form in (s.encode("utf-8"), s.encode("utf-16-le")):
                    assert form not in raw, (x, s)
            if raw[:2] == b"\xff\xd8":
                assert _no_meta(tmp_path, raw) == []
    pix = doc[0].get_pixmap(dpi=36)  # 表示できる
    assert pix.width > 0
    assert pdf_leaks(out, SEC[3:]) == {}
