"""PDF で、画面の並びと描いた順が違う値（127周目）。
「一郎」を先に描き、その左に「鈴木」を後から描くと、画面では「鈴木一郎」と読めるのに、
取り出した文字（一郎⏎鈴木）も検索もつながらず、マスクもマスク後検査も素通りしていた。
CAD・帳票ソフトの PDF は、描く順が画面の並びと一致しないことが多い。"""
import sys
from pathlib import Path

import fitz
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import pdf_leaks  # noqa: E402
from mask_tool import audit_pdf, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])


def _reverse(page):
    page.insert_text((100, 72), "一郎", fontname="japan")
    page.insert_text((72, 72), "鈴木", fontname="japan")


def _reverse_with_space(page):
    page.insert_text((106, 72), "一郎 様", fontname="japan")
    page.insert_text((50, 72), "担当 鈴木", fontname="japan")


def _per_char(page):
    for x, ch in [(114, "郎"), (72, "鈴"), (100, "一"), (86, "木")]:
        page.insert_text((x, 72), ch, fontname="japan")


@pytest.mark.parametrize("draw", [_reverse, _reverse_with_space, _per_char])
def test_value_drawn_out_of_order_is_masked(tmp_path, draw):
    doc = fitz.open()
    draw(doc.new_page())
    src = tmp_path / "in.pdf"
    doc.save(src)
    doc.close()
    assert pdf_leaks(src, [NAME])  # 独立した検査でも見つかる形になっている
    assert audit_pdf(src, [NAME])
    out = tmp_path / "out.pdf"
    process_file(src, out, RULES)
    assert not pdf_leaks(out, [NAME])
    assert audit_pdf(out, [NAME]) == []
    with fitz.open(out) as d:
        text = d[0].get_text()
    assert "鈴" not in text and "郎" not in text


def test_text_elsewhere_on_page_is_kept(tmp_path):
    doc = fitz.open()
    page = doc.new_page()
    _reverse(page)
    page.insert_text((72, 300), "仕様書 第3版", fontname="japan")
    src = tmp_path / "in.pdf"
    doc.save(src)
    doc.close()
    out = tmp_path / "out.pdf"
    process_file(src, out, RULES)
    with fitz.open(out) as d:
        assert "仕様書" in d[0].get_text()
