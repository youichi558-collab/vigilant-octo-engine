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
