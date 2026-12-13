"""PDF: 字の形は描かれているのに、文字として読み取れない字体（33周目）。

字体に「字の番号 → 文字」の対応表（ToUnicode）が無いと、画面には「瑞穂野ケミカル」と見えても、
文字の取り出しは意味の無い字になる。検索・自動の黒塗り・マスク後検査のどれにもかからず、
警告も無く「残存なし」になっていた（古い作成ソフト・CADの出力などで起きる）。
自動では隠せないので、ページ番号つきで知らせる。
"""
from pathlib import Path

import fitz
import pytest

from app import build_literal_rules
from mask_tool import process_file

FONT = Path("/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf")
RULES = build_literal_rules([("瑞穂野ケミカル", "《マスク》")])


def _make(path, strip_tounicode: bool):
    d = fitz.open()
    d.new_page().insert_text((72, 72), "hello", fontname="helv")
    pg = d.new_page()
    pg.insert_font(fontname="ipag", fontfile=str(FONT))
    pg.insert_text((72, 72), "納入先 瑞穂野ケミカル 御中", fontname="ipag", fontsize=14)
    if strip_tounicode:
        for x in range(1, d.xref_length()):
            if d.xref_get_key(x, "ToUnicode")[0] != "null":
                d.xref_set_key(x, "ToUnicode", "null")
    d.save(path)
    return path


@pytest.mark.skipif(not FONT.exists(), reason="IPAゴシックが無い")
def test_unreadable_font_warned(tmp_path):
    src = _make(tmp_path / "in.pdf", True)
    assert "瑞穂野" not in fitz.open(src)[1].get_text(), "前提: 文字として読み取れない"
    warnings = process_file(src, tmp_path / "out.pdf", RULES)
    hit = [w for w in warnings if "読み取れない" in w]
    assert hit and "ページ 2" in hit[0], warnings


@pytest.mark.skipif(not FONT.exists(), reason="IPAゴシックが無い")
def test_readable_embedded_font_not_warned(tmp_path):
    src = _make(tmp_path / "in.pdf", False)
    warnings = process_file(src, tmp_path / "out.pdf", RULES)
    assert not any("読み取れない" in w for w in warnings), warnings


def test_builtin_fonts_not_warned(tmp_path):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "瑞穂野ケミカル", fontname="japan")
    pg.insert_text((72, 100), "hello", fontname="helv")
    src = tmp_path / "in.pdf"
    d.save(src)
    warnings = process_file(src, tmp_path / "out.pdf", RULES)
    assert not any("読み取れない" in w for w in warnings), warnings
