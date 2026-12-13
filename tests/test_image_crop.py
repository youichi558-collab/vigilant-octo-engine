"""Office でトリミング（切り抜き）した画像（42周目）。

トリミングは表示の上で端を隠すだけで、ファイルの中の画像は元のまま丸ごと残る。
客先のロゴ・名札・写り込んだ書類をトリミングで隠したつもりでも、画像を取り出す・
トリミングを戻すだけで見えていた。切り抜いた形に画像そのものを切り詰める。
"""
import io
import re
import zipfile

import pytest
from PIL import Image

from builders import rewrite_zip
from mask_tool import process_file
from app import build_literal_rules

RULES = build_literal_rules([("無関係な値", "《マスク》")])
RED, BLUE = (220, 20, 20), (20, 20, 220)


def _half_image(fmt="PNG") -> bytes:
    """左半分が赤（隠したい部分）、右半分が青の画像"""
    im = Image.new("RGB", (200, 100), BLUE)
    im.paste(RED, (0, 0, 100, 100))
    buf = io.BytesIO()
    im.save(buf, fmt)
    return buf.getvalue()


def _media(out, prefix):
    z = zipfile.ZipFile(out)
    return [(n, z.read(n)) for n in z.namelist() if n.startswith(prefix)]


def _assert_cropped(out, prefix):
    media = _media(out, prefix)
    assert media, "画像が無くなった"
    for name, data in media:
        im = Image.open(io.BytesIO(data)).convert("RGB")
        reds = sum(1 for p in im.getdata() if p[0] > 150 and p[2] < 100)
        assert reds == 0, f"トリミングで隠した部分が画像に残っている: {name} {im.size}"
        assert im.size[0] < 200
    xml = "".join(zipfile.ZipFile(out).read(n).decode("utf-8", "ignore")
                  for n in zipfile.ZipFile(out).namelist() if n.endswith(".xml"))
    assert not re.search(r'<a:srcRect\b[^>]*\s[ltrb]="[1-9]', xml), "表示の切り抜きが残っていて二重に切れる"


@pytest.mark.parametrize("fmt", ["PNG", "JPEG"])
def test_pptx_cropped_picture(tmp_path, fmt):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    pic = s.shapes.add_picture(io.BytesIO(_half_image(fmt)), Inches(1), Inches(1))
    pic.crop_left = 0.5
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    prs.save(src)
    warnings = process_file(src, out, RULES)
    _assert_cropped(out, "ppt/media/")
    assert any("トリミング" in w for w in warnings), warnings


def test_docx_cropped_picture(tmp_path):
    import docx
    d = docx.Document()
    d.add_paragraph("hello")
    d.add_picture(io.BytesIO(_half_image()))
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    rewrite_zip(src, {"word/document.xml": lambda x: re.sub(
        r"(<a:blip [^>]*?)(/>|>.*?</a:blip>)", r'\1\2<a:srcRect l="50000"/>', x, count=1, flags=re.S)})
    assert 'srcRect l="50000"' in zipfile.ZipFile(src).read("word/document.xml").decode()
    process_file(src, out, RULES)
    _assert_cropped(out, "word/media/")


def test_same_image_used_twice_with_different_crops(tmp_path):
    """同じ画像を2か所で別々に切り抜いた場合も、どちらの切り抜きの外も残さない"""
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    data = _half_image()
    a = s.shapes.add_picture(io.BytesIO(data), Inches(1), Inches(1))
    a.crop_left = 0.5
    b = s.shapes.add_picture(io.BytesIO(data), Inches(1), Inches(3))
    b.crop_left = 0.6
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    prs.save(src)
    process_file(src, out, RULES)
    _assert_cropped(out, "ppt/media/")
    from pptx import Presentation as P
    pics = [sh for sh in P(out).slides[0].shapes if sh.shape_type == 13]
    assert len(pics) == 2 and all(p.image.blob for p in pics)


def test_uncropped_picture_untouched(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    data = _half_image()
    s.shapes.add_picture(io.BytesIO(data), Inches(1), Inches(1))
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    prs.save(src)
    warnings = process_file(src, out, RULES)
    (name, got), = _media(out, "ppt/media/")
    assert Image.open(io.BytesIO(got)).size == (200, 100)
    assert not any("トリミング" in w for w in warnings)


def test_xlsx_cropped_picture(tmp_path):
    import openpyxl
    from openpyxl.drawing.image import Image as XLImage
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    p = tmp_path / "pic.png"
    p.write_bytes(_half_image())
    ws.add_image(XLImage(str(p)), "B2")
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    drawing = next(n for n in zipfile.ZipFile(src).namelist() if n.startswith("xl/drawings/drawing"))
    rewrite_zip(src, {drawing: lambda x: re.sub(r"(<a:blip [^>]*?/>)", r'\1<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" l="50000"/>', x, count=1)})
    assert "srcRect" in zipfile.ZipFile(src).read(drawing).decode()
    process_file(src, out, RULES)
    _assert_cropped(out, "xl/media/")


def test_selected_cropped_picture_still_blackened(tmp_path):
    """画像を選んで黒塗りしたうえでトリミングもしてある場合、黒塗りが効いたまま"""
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    pic = s.shapes.add_picture(io.BytesIO(_half_image()), Inches(1), Inches(1))
    pic.crop_left = 0.5
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    prs.save(src)
    name = next(n for n in zipfile.ZipFile(src).namelist() if n.startswith("ppt/media/"))
    process_file(src, out, RULES, image_parts=[name])
    for _, data in _media(out, "ppt/media/"):
        im = Image.open(io.BytesIO(data)).convert("RGB")
        assert max(max(p) for p in im.getdata()) < 30, "選んだ画像が黒くない"


@pytest.mark.parametrize("crop", ['cropleft="32768f"', 'cropleft="0.5"'])
def test_vml_picture_crop_applied(tmp_path, crop):
    """古い形式の図（VML の v:imagedata。互換モードの文書等）のトリミングも、切り抜いた形に切り詰める（89周目）"""
    import docx
    d = docx.Document()
    d.add_picture(io.BytesIO(_half_image()))
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    rid = re.search(r'r:embed="([^"]+)"', zipfile.ZipFile(src).read("word/document.xml").decode()).group(1)
    vml = ('<w:p><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" '
           'xmlns:o="urn:schemas-microsoft-com:office:office" style="width:100pt;height:100pt">'
           f'<v:imagedata r:id="{rid}" {crop} o:title=""/></v:shape></w:pict></w:r></w:p>')

    def edit(x):
        x = re.sub(r"<w:p>(?:(?!<w:p>).)*?<w:drawing>.*?</w:drawing>.*?</w:p>", "", x, flags=re.S)
        return x.replace("<w:sectPr", vml + "<w:sectPr", 1)

    rewrite_zip(src, {"word/document.xml": edit})
    process_file(src, out, RULES)
    _assert_cropped(out, "word/media/")
    assert "cropleft" not in zipfile.ZipFile(out).read("word/document.xml").decode()
