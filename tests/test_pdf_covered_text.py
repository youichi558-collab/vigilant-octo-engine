"""PDF で、上に重ねた四角（黒・白）で隠しただけの文字（71周目）。

「黒塗り」のつもりで黒い四角を描いた・注釈を重ねた・白い四角で消したものは、見た目は隠れていても
文字はそのまま残り、選択・コピー・取り出しで読める（よくある漏洩の形）。マスクする値として
入力していない文字だと、何も知らせずに残っていた。
利用者の決定（2026-12-13）: 見えない文字は取り除かず、知らせるだけ。値に一致したものは通常どおり黒塗り。
"""
import fitz
import pytest

from app import build_literal_rules
from mask_tool import process_file

RULES = build_literal_rules([("unrelated", "《マスク》")])


def _page():
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "Customer: SECRETCO Ltd", fontname="helv", fontsize=12)
    return d, pg


def _box(pg):
    # "SECRETCO" の上だけを覆う
    words = {w[4]: fitz.Rect(w[:4]) for w in pg.get_text("words")}
    r = words["SECRETCO"]
    return fitz.Rect(r.x0 - 1, r.y0 - 1, r.x1 + 1, r.y1 + 1)


@pytest.mark.parametrize("how", ["black_rect", "white_rect", "square_annot"])
def test_text_under_opaque_box_warned(tmp_path, how):
    d, pg = _page()
    box = _box(pg)
    if how == "black_rect":
        pg.draw_rect(box, color=(0, 0, 0), fill=(0, 0, 0))
    elif how == "white_rect":
        pg.draw_rect(box, color=(1, 1, 1), fill=(1, 1, 1))
    else:
        a = pg.add_rect_annot(box)
        a.set_colors(stroke=(0, 0, 0), fill=(0, 0, 0))
        a.update()
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert "SECRETCO" in fitz.open(src)[0].get_text()
    warnings = process_file(src, out, RULES)
    text = fitz.open(out)[0].get_text()
    assert "SECRETCO" in text and "Customer:" in text, "知らせるだけのはずが文字が変わった"
    assert any("隠れている文字" in w for w in warnings), warnings
    # マスクする値に入れれば、隠れていても黒塗りで消える
    out2 = tmp_path / "out2.pdf"
    process_file(src, out2, build_literal_rules([("SECRETCO", "《マスク》")]))
    assert "SECRETCO" not in fitz.open(out2)[0].get_text()


def test_box_below_text_and_transparent_box_kept(tmp_path):
    # 文字の下に敷いた背景・半透明の四角・蛍光ペンの注釈は文字を隠していないので残す
    d = fitz.open()
    pg = d.new_page()
    pg.draw_rect(fitz.Rect(60, 55, 300, 80), color=(0, 0, 0), fill=(0, 0, 0))  # 先に描いた背景
    pg.insert_text((72, 72), "WHITE ON BLACK", fontname="helv", color=(1, 1, 1))
    pg.insert_text((72, 120), "HALF COVERED", fontname="helv")
    pg.insert_text((72, 160), "HIGHLIGHTED", fontname="helv")
    words = {w[4]: fitz.Rect(w[:4]) for w in pg.get_text("words")}
    shape = pg.new_shape()
    shape.draw_rect(words["HALF"])
    shape.finish(fill=(0, 0, 0), color=None, fill_opacity=0.3)
    shape.commit()
    pg.add_highlight_annot(words["HIGHLIGHTED"])
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, RULES)
    text = fitz.open(out)[0].get_text()
    for w in ("WHITE ON BLACK", "HALF COVERED", "HIGHLIGHTED"):
        assert w in text, text
    assert not any("隠れている文字" in w for w in warnings), warnings
