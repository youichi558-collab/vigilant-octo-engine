"""PDF で、切り抜きの形（クリップ）の外に置かれて見えない文字（67周目）。

ページの中でも、描く範囲を絞る命令（W n）の外にある文字は画面に出ないが、ファイルには
残り、取り出せる（ソフトによっては選択・コピーもできる）。PyMuPDF の文字の取り出しは
既定でクリップの外の文字を除くので、検索・黒塗り・マスク後検査のどれにもかからなかった。
"""
import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import audit_pdf, process_file

VALUE = "MIZUHONO"
RULES = build_literal_rules([(VALUE, "《マスク》")])


def _make(path, clip_ops: bytes):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "visible hello", fontname="helv")
    x = pg.get_contents()[0]
    d.update_stream(x, d.xref_stream(x) + b"\nq " + clip_ops +
                    b" BT /helv 12 Tf 1 0 0 1 72 400 Tm (" + VALUE.encode() + b" Corp) Tj ET Q\n")
    d.save(path)


@pytest.mark.parametrize("clip", [b"0 0 1 1 re W n", b"300 300 10 10 re W n"], ids=["tiny", "elsewhere"])
def test_clipped_text_removed(tmp_path, clip):
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    _make(src, clip)
    assert pdf_leaks(src, [VALUE])
    assert audit_pdf(src, [VALUE]), "マスク後検査が見つけられない"
    process_file(src, out, RULES)
    assert pdf_leaks(out, [VALUE]) == {}
    assert audit_pdf(out, [VALUE]) == []
    o = fitz.open(out)[0]
    assert "visible hello" in o.get_text()
    # 見えていなかった所に黒い四角を描かない（見た目を変えない）
    pix = o.get_pixmap(clip=fitz.Rect(60, 380, 200, 410))
    assert all(v > 200 for v in pix.samples), "見えていなかった所に黒塗りが描かれた"
