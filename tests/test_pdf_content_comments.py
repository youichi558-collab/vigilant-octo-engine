"""PDF の描画データの中の注釈行（% から行末まで）。描画に使われず画面にも出ないが、値が残っていて
マスク後検査も見ていなかった（100周目）。値に関係なく取り除く。文字列・埋め込み画像の中の % は残す。"""
import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import _pdf_content_comments, audit_pdf, process_file

VALUE = "SuzukiIchiro"
RULES = build_literal_rules([("無関係", "《マスク》")])


def _pdf(path, extra: bytes, form=False):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((50, 100), "body 100% ok")
    xref = page.get_contents()[0]
    doc.update_stream(xref, doc.xref_stream(xref) + b"\n" + extra + b"\n")
    if form:
        src = fitz.open()
        p2 = src.new_page()
        p2.insert_text((10, 10), "form")
        x2 = p2.get_contents()[0]
        src.update_stream(x2, src.xref_stream(x2) + b"\n% " + VALUE.encode() + b"\n")
        page.show_pdf_page(fitz.Rect(0, 200, 300, 400), src, 0)
    doc.save(path)


@pytest.mark.parametrize("form", [False, True])
def test_content_comments_removed(tmp_path, form):
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    _pdf(src, b"% note " + VALUE.encode() + b"\r\n% \x8e\x9b " + VALUE.encode(), form=form)
    assert pdf_leaks(src, [VALUE])
    assert audit_pdf(src, [VALUE]), "検査が見つけられない"
    process_file(src, out, RULES)
    assert not pdf_leaks(out, [VALUE])
    assert not audit_pdf(out, [VALUE])
    assert "body 100% ok" in fitz.open(out)[0].get_text()


def test_percent_in_strings_and_inline_images_kept():
    data = (b"BT (50% off \\) %x) Tj <41254> Tj ET\n"
            b"BI /W 1 /H 1 /BPC 8 /CS /G ID %%\nEI\n% real comment\nq Q")
    spans = _pdf_content_comments(data)
    assert [data[a:b] for a, b in spans] == [b"% real comment"]
