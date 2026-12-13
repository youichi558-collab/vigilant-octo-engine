"""PowerPoint の非表示のスライド・隠した図形（オブジェクトの選択と表示で非表示）・
スライドの外に置いた図形（74周目）。

中の文字もマスクの対象だが、スライドショー・PDF・印刷に出ず（隠した図形は編集画面にも出ない）、
見て確認する人はマスクする値を入力し忘れる。どこにあるかを知らせる。
"""
from pptx import Presentation
from pptx.util import Emu, Inches

from app import build_literal_rules
from mask_tool import process_file

RULES = build_literal_rules([("unrelated", "《マスク》")])


def test_hidden_places_warned(tmp_path):
    pr = Presentation()
    s1 = pr.slides.add_slide(pr.slide_layouts[6])
    tb = s1.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1))
    tb.text_frame.text = "見える"
    hid = s1.shapes.add_textbox(Inches(1), Inches(3), Inches(3), Inches(1))
    hid.text_frame.text = "旧客先 SECRETCO"
    hid._element.nvSpPr.cNvPr.set("hidden", "1")
    off = s1.shapes.add_textbox(Emu(pr.slide_width + Inches(1)), Inches(1), Inches(3), Inches(1))
    off.text_frame.text = "メモ SECRETCO"
    s2 = pr.slides.add_slide(pr.slide_layouts[6])
    s2.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = "予備"
    s2._element.set("show", "0")
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    pr.save(src)
    warnings = process_file(src, out, RULES)
    msg = " ".join(w for w in warnings if "見えない" in w)
    assert "スライド 2" in msg, warnings
    assert "隠した図形" in msg and "スライドの外" in msg, msg


def test_nothing_hidden_no_warning(tmp_path):
    pr = Presentation()
    s = pr.slides.add_slide(pr.slide_layouts[6])
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(3), Inches(1)).text_frame.text = "x"
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    pr.save(src)
    assert not any("見えない" in w for w in process_file(src, out, RULES))


def _png():
    import io
    from PIL import Image
    b = io.BytesIO()
    Image.new("RGB", (20, 10), (200, 0, 0)).save(b, "PNG")
    b.seek(0)
    return b


def test_hidden_pictures_warned(tmp_path):
    """画像（スクリーンショット等）を隠した・スライドの外に置いた・非表示のスライドに置いた（90周目）。
    画像の中の文字は自動ではマスクされないので、文字と別に知らせる"""
    pr = Presentation()
    s1 = pr.slides.add_slide(pr.slide_layouts[6])
    s1.shapes.add_picture(_png(), Inches(1), Inches(1))
    pic = s1.shapes.add_picture(_png(), Inches(1), Inches(3))
    pic._element.nvPicPr.cNvPr.set("hidden", "1")
    s1.shapes.add_picture(_png(), Emu(pr.slide_width + Inches(1)), Inches(1))
    s2 = pr.slides.add_slide(pr.slide_layouts[6])
    s2.shapes.add_picture(_png(), Inches(1), Inches(1))
    s2._element.set("show", "0")
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    pr.save(src)
    warnings = process_file(src, out, RULES)
    msg = " ".join(w for w in warnings if "見えない所に画像" in w)
    assert "スライド 2" in msg and "隠した図形・画像" in msg and "スライドの外" in msg, warnings
    assert not any("見えない所に文字" in w for w in warnings), warnings


def test_visible_picture_not_warned(tmp_path):
    pr = Presentation()
    pr.slides.add_slide(pr.slide_layouts[6]).shapes.add_picture(_png(), Inches(1), Inches(1))
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    pr.save(src)
    assert not any("見えない所" in w for w in process_file(src, out, RULES))
