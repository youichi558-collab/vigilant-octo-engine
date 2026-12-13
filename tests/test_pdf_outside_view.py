"""PDF: ページの表示範囲の外に置かれた文字。

切り抜き範囲（CropBox）の外や用紙（MediaBox）の外に置いた文字は、ビューアに出ず、
ページの文字の取り出し・検索にもかからない。そのため黒塗りされずに残り、
マスク後検査も見逃していた（ファイルからは取り出せる）。
"""
import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import audit_pdf, process_file

VALUES = ["瑞穂野ケミカル", "MIZUHONO"]


def _make(path, where, rotate=0):
    d = fitz.open()
    pg = d.new_page(width=595, height=842)
    pg.insert_text((72, 72), "本文 hello", fontname="japan")
    if where == "crop":
        pg.insert_text((72, 800), "瑞穂野ケミカル MIZUHONO", fontname="japan")
        pg.set_cropbox(fitz.Rect(0, 0, 595, 700))
    elif where == "below":
        pg.insert_text((72, 900), "瑞穂野ケミカル MIZUHONO", fontname="japan")
    elif where == "left":
        pg.insert_text((-300, 300), "瑞穂野ケミカル MIZUHONO", fontname="japan")
    if rotate:
        pg.set_rotation(rotate)
    d.save(path)
    return path


@pytest.mark.parametrize("where,rotate", [("crop", 0), ("below", 0), ("left", 0), ("below", 90), ("crop", 270)])
def test_text_outside_view_removed(tmp_path, where, rotate):
    src = _make(tmp_path / "in.pdf", where, rotate)
    assert pdf_leaks(src, VALUES), "前提: 独立チェックが範囲外の文字を見つける"
    assert audit_pdf(src, VALUES), "マスク後検査が範囲外の文字を見逃している"
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    assert pdf_leaks(out, VALUES) == {}
    assert audit_pdf(out, VALUES) == []
    assert any("表示範囲の外" in w for w in warnings), warnings
    a, b = fitz.open(src)[0], fitz.open(out)[0]
    assert "hello" in b.get_text(), "表示範囲の中の文字が消えた"
    assert (b.rotation, b.rect, b.cropbox, b.mediabox) == (a.rotation, a.rect, a.cropbox, a.mediabox), \
        "用紙・切り抜き範囲・回転が元に戻っていない"


def test_unrelated_text_outside_also_removed(tmp_path):
    """値でなくても範囲外の文字は取り除く（画面に出ず、候補にも出ないので利用者は確かめられない）"""
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "本文 hello", fontname="japan")
    pg.insert_text((72, 1000), "secret note", fontname="helv")
    d.save(tmp_path / "in.pdf")
    out = tmp_path / "out.pdf"
    process_file(tmp_path / "in.pdf", out, build_literal_rules([("無関係", "《マスク》")]))
    assert pdf_leaks(out, ["secret note"]) == {}


def test_page_without_outside_text_untouched(tmp_path):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "本文 hello", fontname="japan")
    d.save(tmp_path / "in.pdf")
    out = tmp_path / "out.pdf"
    warnings = process_file(tmp_path / "in.pdf", out, build_literal_rules([("無関係", "《マスク》")]))
    assert not any("表示範囲の外" in w for w in warnings)
    a, b = fitz.open(tmp_path / "in.pdf")[0], fitz.open(out)[0]
    assert a.read_contents() == b.read_contents()
