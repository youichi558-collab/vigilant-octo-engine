"""辞書の中にじかに書いた JavaScript の動作（129周目）。
/OpenAction <</S /JavaScript /JS 7 0 R>> のように、動作を別のオブジェクトにせず書くと、取り除く処理が
見ていなかった。JavaScript を UTF-16 や ASCIIHex・RunLength の圧縮で入れたものは、文字の掃除にも
かからず、中の名前がそのまま残っていた（マスク後検査は「PDF内部のデータ」として見つけていた）。"""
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
JS = f'app.alert("担当 {NAME}");'


def _stream(doc, data, filt=None):
    x = doc.get_new_xref()
    if filt:
        doc.update_object(x, f"<</Length {len(data)} /Filter {filt}>>")
        doc.update_stream(x, data, new=False, compress=False)
    else:
        doc.update_object(x, "<<>>")
        doc.update_stream(x, data)
    return x


def _utf16(doc):
    return _stream(doc, ("﻿" + JS).encode("utf-16-be"))


def _hex(doc):
    return _stream(doc, JS.encode("utf-8").hex().encode() + b">", "/ASCIIHexDecode")


def _runlength(doc):
    data = JS.encode("utf-8")
    return _stream(doc, bytes([len(data) - 1]) + data + b"\x80", "/RunLengthDecode")


@pytest.mark.parametrize("where", ["OpenAction", "annot_A", "widget_AA"])
@pytest.mark.parametrize("make", [_utf16, _hex, _runlength])
def test_inline_javascript_action_is_removed(tmp_path, where, make):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "hello")
    x = make(doc)
    action = f"<</S /JavaScript /JS {x} 0 R>>"
    if where == "OpenAction":
        doc.xref_set_key(doc.pdf_catalog(), "OpenAction", action)
    elif where == "annot_A":
        page.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 100, 200, 120), "uri": "http://x/"})
        xref = [x for x, t, _ in page.annot_xrefs() if t == fitz.PDF_ANNOT_LINK][0]
        doc.xref_set_key(xref, "A", action)
    else:
        w = fitz.Widget()
        w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
        w.field_name = "f"
        w.rect = fitz.Rect(72, 200, 200, 220)
        ww = page.add_widget(w)
        doc.xref_set_key(ww.xref, "AA", f"<</K {action}>>")
    src = tmp_path / "in.pdf"
    doc.save(src)
    doc.close()
    assert audit_pdf(src, [NAME])
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, RULES)
    assert any("JavaScript" in w for w in warnings), warnings
    assert not pdf_leaks(out, [NAME])
    assert audit_pdf(out, [NAME]) == []
