"""代わりに表示する画像（mc:Fallback）・ズームの縮小画像（51周目）。

新しい形式（新しいグラフ・数式・インク等）は、古い Office 向けにその時点の見た目を描いた画像を
mc:Fallback に持つ。中の文字をマスクしても画像はマスク前のまま残っていた。スライドズーム等の
縮小画像も、飛び先のスライドをマスク前のまま写している。黒く塗る。
"""
import io
import re
import zipfile

import pytest
from PIL import Image
from pptx import Presentation
from pptx.util import Inches

from app import build_literal_rules
from builders import png_bytes
from mask_tool import process_file

V = "鈴木一郎"
RULES = build_literal_rules([(V, "《氏名》")])
CHOICE = ('<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">'
          '<p:sp><p:nvSpPr><p:cNvPr id="90" name="式"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/>'
          '<p:txBody><a:bodyPr/><a:p><a:r><a:t>' + V + '</a:t></a:r></a:p></p:txBody></p:sp></mc:Choice>')


def _make(path, wrap, extra_visible=False):
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_picture(io.BytesIO(png_bytes((60, 30), (200, 30, 30))), Inches(1), Inches(1))
    if extra_visible:
        s.shapes.add_picture(io.BytesIO(png_bytes((60, 30), (200, 30, 30))), Inches(3), Inches(1))
    prs.save(path)
    with zipfile.ZipFile(path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items:
            if n == "ppt/slides/slide1.xml":
                xml = d.decode("utf-8")
                m = re.search(r"<p:pic>.*?</p:pic>", xml, re.S)
                xml = xml[:m.start()] + wrap(m.group(0)) + xml[m.end():]
                if "xmlns:mc=" not in xml[:500]:
                    xml = xml.replace("<p:sld ", '<p:sld xmlns:mc="http://schemas.openxmlformats.org/'
                                      'markup-compatibility/2006" ', 1)
                d = xml.encode("utf-8")
            z.writestr(n, d)
    return path


def _fallback(pic):
    return "<mc:AlternateContent>" + CHOICE + "<mc:Fallback>" + pic + "</mc:Fallback></mc:AlternateContent>"


def _zoom(pic):
    emb = re.search(r'r:embed="([^"]+)"', pic).group(1)
    return ('<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="91" name="ズーム"/><p:cNvGraphicFramePr/><p:nvPr/>'
            '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></p:xfrm><a:graphic>'
            '<a:graphicData uri="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom">'
            '<pslz:sldZm xmlns:pslz="http://schemas.microsoft.com/office/powerpoint/2016/slidezoom">'
            '<pslz:sldZmObj sldId="256"><pslz:zmPr><p166:blipFill xmlns:p166="http://schemas.microsoft.com/office/'
            f'powerpoint/2016/6/main"><a:blip r:embed="{emb}"/></p166:blipFill></pslz:zmPr></pslz:sldZmObj>'
            '</pslz:sldZm></a:graphicData></a:graphic></p:graphicFrame>')


def _media_colors(path):
    with zipfile.ZipFile(path) as z:
        return {n: Image.open(io.BytesIO(z.read(n))).convert("RGB").getpixel((5, 5))
                for n in z.namelist() if "/media/" in n}


@pytest.mark.parametrize("wrap,word", [(_fallback, "代わりに表示する画像"), (_zoom, "ズーム")])
def test_stale_rendering_blackened(tmp_path, wrap, word):
    src, out = _make(tmp_path / "in.pptx", wrap), tmp_path / "out.pptx"
    assert set(_media_colors(src).values()) == {(200, 30, 30)}
    warnings = process_file(src, out, RULES)
    assert set(_media_colors(out).values()) == {(0, 0, 0)}, "マスク前の内容を写した画像が残っている"
    assert any(word in w and "黒塗り" in w for w in warnings), warnings
    Presentation(out)


def test_fallback_image_also_shown_elsewhere_kept(tmp_path):
    """同じ画像がほかで普通に表示されていれば塗らない（画面の黒塗りで選ぶもの）"""
    def wrap(pic):
        return _fallback(pic) + pic.replace('id="2"', 'id="77"')
    src, out = _make(tmp_path / "in.pptx", wrap), tmp_path / "out.pptx"
    process_file(src, out, RULES)
    assert (200, 30, 30) in _media_colors(out).values()
