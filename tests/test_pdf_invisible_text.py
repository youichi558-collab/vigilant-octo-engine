"""PDF の画面では読めない文字（白い紙の上の白い文字・見えない描き方・透明・極めて小さい文字）を知らせる（101周目）。
利用者の決定: 見えない文字は取り除かず知らせるだけ。文字そのものはマスクの対象なので、入力した値は消える。"""
import sys
from pathlib import Path

import fitz
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from mask_tool import process_file  # noqa: E402
from app import build_literal_rules  # noqa: E402

RULES = build_literal_rules([("鈴木一郎", "《マスク》")])
FONT = "japan"


def _pdf(path, **kw):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "通常の本文です", fontname=FONT, fontsize=11)
    page.insert_text((72, 120), "担当 鈴木一郎 様", fontname=FONT, **kw)
    doc.save(path)
    return path


def _warned(tmp_path, **kw):
    src = _pdf(tmp_path / "in.pdf", **kw)
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, RULES)
    text = fitz.open(out)[0].get_text()
    assert "鈴木一郎" not in text  # 見えない文字でも入力した値は消える
    return [w for w in warnings if "画面では読めない文字" in w]


@pytest.mark.parametrize("kw", [
    {"fontsize": 11, "color": (1, 1, 1)},
    {"fontsize": 11, "render_mode": 3},
    {"fontsize": 0.5},
    {"fontsize": 11, "fill_opacity": 0},
], ids=["white", "render_mode_3", "tiny", "transparent"])
def test_invisible_pdf_text_is_warned(tmp_path, kw):
    warned = _warned(tmp_path, **kw)
    assert warned and "ページ 1" in warned[0], warned


def test_normal_text_is_not_warned(tmp_path):
    assert not _warned(tmp_path, fontsize=11)


def test_white_text_on_dark_box_is_not_warned(tmp_path):
    src = tmp_path / "in.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.draw_rect(fitz.Rect(60, 100, 300, 130), fill=(0, 0, 0.5), color=None)
    page.insert_text((72, 120), "担当 鈴木一郎 様", fontname=FONT, fontsize=11, color=(1, 1, 1))
    doc.save(src)
    warnings = process_file(src, tmp_path / "out.pdf", RULES)
    assert not [w for w in warnings if "画面では読めない文字" in w], warnings


def test_ocr_layer_of_scan_is_not_warned(tmp_path):
    src = tmp_path / "in.pdf"
    doc = fitz.open()
    page = doc.new_page()
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 60, 80), False)
    pix.clear_with(200)
    page.insert_image(page.rect, pixmap=pix)
    page.insert_text((72, 120), "スキャンの文字 鈴木一郎", fontname=FONT, fontsize=11, render_mode=3)
    doc.save(src)
    warnings = process_file(src, tmp_path / "out.pdf", RULES)
    assert not [w for w in warnings if "画面では読めない文字" in w], warnings
