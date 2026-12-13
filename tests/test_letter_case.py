"""英字の大文字/小文字が入力と本文で違っても消えること。

客先名・設備番号のローマ字は、同じ文書の中でも「Mizuho Kogyo」（本文）・
「MIZUHO KOGYO」（ロゴ・表題）・「mizuho」（メールアドレス）のように大文字/小文字が混ざる。
入力した表記だけが消えて他が残ると、全角/半角の違いと同じ種類の漏れになる。
マスク後検査（ツール自身）も同じ表記ゆれを見逃さないこと。
"""
import pytest

from builders import make_docx, make_pdf
from leak_check import find_in_text, ooxml_leaks, pdf_leaks
from mask_tool import apply_rules, audit_text_blob, mask_docx, mask_pdf

ENTERED = "Mizuho Kogyo"
WRITTEN = "MIZUHO KOGYO"
EQUIP_ENTERED = "eq-77a"
EQUIP_WRITTEN = "EQ-77A"


def _rules(values):
    from app import build_literal_rules
    return build_literal_rules([(v, "《マスク》") for v in values])


@pytest.mark.parametrize("entered,written", [
    ("Mizuho Kogyo", "MIZUHO KOGYO"),
    ("MIZUHO", "mizuho"),
    ("eq-77a", "EQ-77A"),
    ("ＭＩＺＵＨＯ", "Mizuho"),     # 全角大文字で入力、本文は半角の大小混在
])
def test_text_rules_ignore_letter_case(entered, written):
    out, _ = apply_rules(f"宛先 {written} 御中", _rules([entered]))
    assert out == "宛先 《マスク》 御中", out


def test_leak_check_sees_other_case():
    """前提: 独立した残存チェックが大文字/小文字違いを残存として拾う"""
    assert find_in_text(f"宛先 {WRITTEN} 御中", [ENTERED])


def test_audit_reports_other_case():
    hits = audit_text_blob(f"宛先 {WRITTEN} 御中", literal_texts=[ENTERED])
    assert hits, "マスク後検査が大文字/小文字違いの残存を見逃した"


def test_docx_other_case_removed(tmp_path):
    src = make_docx(tmp_path / "in.docx", {"company": WRITTEN, "person": "鈴木一郎",
                                           "phone": "03-1234-5678", "equip": EQUIP_WRITTEN})
    assert ooxml_leaks(src, [ENTERED, EQUIP_ENTERED]), "前提: 入力には値が入っている"
    out = tmp_path / "out.docx"
    mask_docx(src, out, _rules([ENTERED, EQUIP_ENTERED]))
    assert ooxml_leaks(out, [ENTERED, EQUIP_ENTERED]) == {}


def test_pdf_other_case_removed_by_rules(tmp_path):
    src = make_pdf(tmp_path / "in.pdf", {"company": WRITTEN, "person": "鈴木一郎",
                                         "phone": "03-1234-5678", "equip": EQUIP_WRITTEN})
    assert pdf_leaks(src, [ENTERED, EQUIP_ENTERED]), "前提: 入力には値が入っている"
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, _rules([ENTERED, EQUIP_ENTERED]))
    assert pdf_leaks(out, [ENTERED, EQUIP_ENTERED]) == {}


def test_pdf_other_case_removed_by_candidate(tmp_path):
    """画面で候補（文字単位照合）として渡した場合"""
    src = make_pdf(tmp_path / "in.pdf", {"company": WRITTEN, "person": "鈴木一郎",
                                         "phone": "03-1234-5678", "equip": EQUIP_WRITTEN})
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, [], line_texts=[ENTERED, EQUIP_ENTERED])
    assert pdf_leaks(out, [ENTERED, EQUIP_ENTERED]) == {}
