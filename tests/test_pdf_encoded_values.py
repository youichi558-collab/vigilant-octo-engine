"""PDF の文書情報・注釈・フォーム・しおり・XMP に、エンコードして書いた値（Base64・16進ダンプ・\\u9234 等）。
マスク後検査は見つけていたが、マスクでは消えていなかった（85周目）。"""
import base64

import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import audit_pdf, process_file

VALUE = "鈴木一郎"
RULES = build_literal_rules([(VALUE, "《マスク》")])
FORMS = {
    "base64": "tok=" + base64.b64encode(VALUE.encode()).decode(),
    "hex": "dump " + VALUE.encode().hex(),
    "json_u": "".join("\\u%04x" % ord(c) for c in VALUE),
}


def _pdf(path, form):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((50, 100), "本文", fontname="japan")
    doc.set_metadata({"title": form, "subject": form, "keywords": form})
    a = page.add_text_annot((100, 200), form)
    a.set_info(subject="件名 " + form)  # 作成者（title）は別の処理でファイル全体から消えるので使わない
    a.update()
    w = fitz.Widget()
    w.field_name, w.field_type = "f1", fitz.PDF_WIDGET_TYPE_TEXT
    w.rect, w.field_value = fitz.Rect(50, 300, 300, 320), form
    page.add_widget(w)
    doc.set_toc([[1, form, 1]])
    doc.set_xml_metadata(f'<x:xmpmeta xmlns:x="adobe:ns:meta/"><dc:title>{form}</dc:title></x:xmpmeta>')
    doc.save(path)


@pytest.mark.parametrize("form", FORMS)
def test_encoded_values_in_pdf_hidden_places(tmp_path, form):
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    _pdf(src, FORMS[form])
    assert pdf_leaks(src, [VALUE])
    process_file(src, out, RULES)
    assert not pdf_leaks(out, [VALUE])
    assert not audit_pdf(out, [VALUE])
