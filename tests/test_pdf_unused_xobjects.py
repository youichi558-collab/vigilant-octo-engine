"""PDF で、ページの部品の一覧にあるが描かれていない図形のまとまり（Form XObject）と、
模様（タイリングパターン）の中の文字（68周目）。

編集ソフトは、消した図形・前の版の表題欄を部品の一覧に残したまま保存することがある。
描かれないので文字の取り出しにかからず、検索・黒塗り・マスク後検査のどれも見なかった。
模様の中の文字は描かれるが、文字として取り出されない。
"""
import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import audit_pdf, process_file

VALUE = "MIZUHONO"
RULES = build_literal_rules([(VALUE, "《マスク》")])
HELV = "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"


def _form(d, text: bytes) -> int:
    n = d.get_new_xref()
    d.update_object(n, f"<< /Type /XObject /Subtype /Form /BBox [0 0 300 50] /Resources << /Font << /F1 {HELV} >> >> >>")
    d.update_stream(n, b"BT /F1 12 Tf 10 10 Td (" + text + b") Tj ET")
    return n


def _shared_doc(path, draw_on_second: bool):
    d = fitz.open()
    d.new_page(), d.new_page()
    x1, x2 = d.page_xref(0), d.page_xref(1)
    keep = _form(d, b"drawn logo")
    old = _form(d, VALUE.encode() + b" old title block")
    res = d.get_new_xref()
    d.update_object(res, f"<< /Font << /F1 {HELV} >> /XObject << /Xkeep {keep} 0 R /Xold {old} 0 R >> >>")
    for px, body in ((x1, b"q 1 0 0 1 72 600 cm /Xkeep Do Q BT /F1 12 Tf 72 72 Td (page one) Tj ET"),
                     (x2, (b"q 1 0 0 1 72 600 cm /Xold Do Q " if draw_on_second else b"") + b"BT /F1 12 Tf 72 72 Td (page two) Tj ET")):
        c = d.get_new_xref()
        d.update_object(c, "<< >>")
        d.update_stream(c, body)
        d.xref_set_key(px, "Contents", f"{c} 0 R")
        d.xref_set_key(px, "Resources", f"{res} 0 R")
    d.save(path)


def test_unused_form_removed(tmp_path):
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    _shared_doc(src, draw_on_second=False)
    assert pdf_leaks(src, [VALUE])
    process_file(src, out, RULES)
    assert pdf_leaks(out, [VALUE]) == {}
    assert audit_pdf(out, [VALUE]) == []
    o = fitz.open(out)
    assert "drawn logo" in o[0].get_text() and "page two" in o[1].get_text()


def test_form_used_on_other_page_is_kept_and_masked(tmp_path):
    # 2ページ目で描いている部品は消さない（部品の一覧はページ間で共有されることがある）
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    _shared_doc(src, draw_on_second=True)
    process_file(src, out, RULES)
    o = fitz.open(out)
    assert "old title block" in o[1].get_text(), o[1].get_text()
    assert pdf_leaks(out, [VALUE]) == {}
    assert "drawn logo" in o[0].get_text()


def test_tiling_pattern_text(tmp_path):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "hello", fontname="helv")
    n = d.get_new_xref()
    d.update_object(n, "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 100 20] "
                       f"/XStep 100 /YStep 20 /Resources << /Font << /F1 {HELV} >> >> >>")
    d.update_stream(n, b"BT /F1 8 Tf 2 5 Td (" + VALUE.encode() + b") Tj ET")
    c = d.get_new_xref()
    d.update_object(c, "<< >>")
    d.update_stream(c, b"q /Pattern cs /P1 scn 72 300 300 100 re f Q")
    d.xref_set_key(pg.xref, "Contents", f"[{pg.get_contents()[0]} 0 R {c} 0 R]")
    res = d.xref_get_key(pg.xref, "Resources")
    if res[0] == "xref":
        d.xref_set_key(int(res[1].split()[0]), "Pattern", f"<< /P1 {n} 0 R >>")
    else:
        d.xref_set_key(pg.xref, "Resources/Pattern", f"<< /P1 {n} 0 R >>")
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert pdf_leaks(src, [VALUE])
    warnings = process_file(src, out, RULES)
    assert pdf_leaks(out, [VALUE]) == {}
    assert audit_pdf(out, [VALUE]) == []
    assert any("模様" in w for w in warnings), warnings
    assert "hello" in fitz.open(out)[0].get_text()
