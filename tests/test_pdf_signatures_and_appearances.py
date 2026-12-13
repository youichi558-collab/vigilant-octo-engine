"""PDF の電子署名と、入力欄・署名欄の見た目（外観ストリーム）に描かれた値（114周目）。
署名の値（証明書）には署名者の名前が16進の文字列で入り、署名欄・作り直せない入力欄の見た目には名前が
字形の番号で描かれる。マスクも検査もしておらず、警告も出ていなかった。"""
import re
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


def _form_xobject(doc, page, text):
    """text を描いた図（Form XObject）を作り、その xref を返す（ページの本文からは外す）"""
    tmp = fitz.open()
    tp = tmp.new_page(width=300, height=40)
    tp.insert_text((5, 25), text, fontname="japan", fontsize=14)
    page.show_pdf_page(fitz.Rect(100, 200, 400, 240), tmp, 0)
    fx = page.get_xobjects()[0][0]
    for c in page.get_contents():
        doc.update_stream(c, re.sub(rb"/fzFrm\d+ Do", b"", doc.xref_stream(c)))
    return fx


def _pdf(path, kind):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "本文", fontname="japan")
    fx = _form_xobject(doc, page, f"署名者 {NAME}")
    a = doc.get_new_xref()
    if kind == "signature":
        der = b"\x30\x82\x01\x00\x0c\x0c" + NAME.encode("utf-8") + bytes(200)
        v = doc.get_new_xref()
        doc.update_object(v, "<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached "
                             f"/ByteRange [0 0 0 0] /Contents <{der.hex()}> /Name ({'x'}) >>")
        doc.update_object(a, f"<< /Type /Annot /Subtype /Widget /FT /Sig /T (Sig1) /V {v} 0 R "
                             f"/Rect [100 300 400 340] /F 4 /P {page.xref} 0 R /AP << /N {fx} 0 R >> >>")
        doc.xref_set_key(doc.pdf_catalog(), "AcroForm", f"<< /Fields [{a} 0 R] /SigFlags 3 >>")
    else:  # 種類の分からない（見た目だけの）入力欄
        doc.update_object(a, f"<< /Type /Annot /Subtype /Widget /Rect [100 300 400 340] /F 4 "
                             f"/P {page.xref} 0 R /AP << /N {fx} 0 R >> >>")
    doc.xref_set_key(page.xref, "Annots", f"[{a} 0 R]")
    doc.save(path)
    return path


def _shown_text(path):
    doc = fitz.open(path)
    doc.bake(annots=True, widgets=True)
    return doc[0].get_text()


@pytest.mark.parametrize("kind,warning", [("signature", "電子署名"), ("widget", "見た目にマスク対象の値が描かれた入力欄")])
def test_value_in_signature_and_widget_appearance(tmp_path, kind, warning):
    src = _pdf(tmp_path / "in.pdf", kind)
    assert NAME in _shown_text(src)
    assert any(NAME in h for e in audit_pdf(src, [NAME]) for h in e["hits"]), "元ファイルの検査で見つかる"
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, RULES)
    assert any(warning in w and "欠落" in w for w in warnings), warnings
    assert NAME not in _shown_text(out)
    assert not pdf_leaks(out, [NAME])
    assert audit_pdf(out, [NAME]) == []
    assert "本文" in fitz.open(out)[0].get_text()


def test_long_term_signature_store_is_removed(tmp_path):
    """長期署名用の証明書の保管場所（DSS）の証明書に入った名前（116周目）"""
    src = tmp_path / "in.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "本文", fontname="japan")
    cert = doc.get_new_xref()
    doc.update_object(cert, "<< >>")
    doc.update_stream(cert, b"\x30\x82\x01\x00\x0c\x0c" + NAME.encode("utf-8") + bytes(50))
    dss = doc.get_new_xref()
    doc.update_object(dss, f"<< /Type /DSS /Certs [{cert} 0 R] >>")
    doc.xref_set_key(doc.pdf_catalog(), "DSS", f"{dss} 0 R")
    doc.save(src)
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, RULES)
    assert any("電子署名" in w for w in warnings), warnings
    assert not pdf_leaks(out, [NAME])
    assert audit_pdf(out, [NAME]) == []
