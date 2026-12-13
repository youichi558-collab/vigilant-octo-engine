"""PDF の文字列が Shift_JIS のまま書かれている場合（121周目）。
規格では UTF-16 か PDFDocEncoding だが、古い日本のソフトはしおり・入力欄の値等を Shift_JIS で書く。
規格どおりに読むと化けるので、マスクの値と一致せず残っていた（マスク後検査も見逃していた）。"""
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


def _hex(text, enc):
    return "<" + text.encode(enc).hex() + ">"


def _bookmark(doc, h):
    doc.set_toc([[1, "x", 1]])
    for x in range(1, doc.xref_length()):
        if doc.xref_get_key(x, "Title")[0] != "null":
            doc.xref_set_key(x, "Title", h)


def _field(doc, h):
    w = fitz.Widget()
    w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
    w.field_name = "f"
    w.rect = fitz.Rect(100, 200, 300, 220)
    w.field_value = "v"
    ww = doc[0].add_widget(w)
    doc.xref_set_key(ww.xref, "V", h)
    doc.xref_set_key(ww.xref, "TU", h)


def _catalog(doc, h):
    doc.xref_set_key(doc.pdf_catalog(), "PageLabels", f"<</Nums [0 <</S /D /P {h}>>]>>")


@pytest.mark.parametrize("enc", ["cp932", "euc_jp"])
@pytest.mark.parametrize("place", [_bookmark, _field, _catalog])
def test_legacy_encoded_pdf_strings_are_masked(tmp_path, place, enc):
    doc = fitz.open()
    doc.new_page().insert_text((72, 72), "hello")
    place(doc, _hex(f"担当{NAME}", enc))
    src = tmp_path / "in.pdf"
    doc.save(src)
    doc.close()
    # マスク前のファイルなら検査で見つかる（検査が化けた文字で読んでいない）
    assert audit_pdf(src, [NAME])
    out = tmp_path / "out.pdf"
    process_file(src, out, RULES)
    assert audit_pdf(out, [NAME]) == []
    assert not pdf_leaks(out, [NAME])
