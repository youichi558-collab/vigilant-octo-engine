"""氏名・社名の異体字。設定に「高橋」「山崎」と入れても、文書側が正式表記の
「髙橋」「山﨑」（逆もある）だと、1件も消えずに残っていた。
異体字の選択子（字の後ろに付く見えない文字。葛󠄀）が付いた字も同じ。
"""
import fitz
import openpyxl
import pytest

from app import build_literal_rules
from builders import make_docx
from leak_check import ooxml_leaks, pdf_leaks
from mask_tool import audit_file, audit_pdf, process_file

# (設定に入れる値, 文書に書かれている表記)
PAIRS = [("高橋一郎", "髙橋一郎"), ("山崎工業", "山﨑工業"), ("斎藤", "齋藤"), ("渡辺", "渡邉"),
         ("髙島", "高嶋"), ("葛西", "葛\U000E0100西")]


def _rules():
    return build_literal_rules([(v, "《マスク》") for v, _ in PAIRS])


def _written():
    return [w for _, w in PAIRS]


def test_text_file(tmp_path):
    src = tmp_path / "in.txt"
    src.write_text("\n".join(f"担当: {w} 様" for w in _written()), encoding="utf-8")
    out = tmp_path / "out.txt"
    process_file(src, out, _rules())
    text = out.read_text(encoding="utf-8")
    for w in _written():
        assert w not in text, w
    assert text.count("《マスク》") == len(PAIRS)
    assert "\U000E0100" not in text, "選択子だけが残っている"


def test_xlsx(tmp_path):
    wb = openpyxl.Workbook()
    for i, w in enumerate(_written(), 1):
        wb.active.cell(i, 1, f"{w} 御中")
    wb.save(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    process_file(tmp_path / "in.xlsx", out, _rules())
    assert ooxml_leaks(out, _written()) == {}


def test_docx(tmp_path):
    secrets = {"company": "山﨑工業", "person": "髙橋一郎", "phone": "03-0000-0000", "equip": "EQ-1"}
    src = make_docx(tmp_path / "in.docx", secrets)
    out = tmp_path / "out.docx"
    process_file(src, out, _rules())
    assert ooxml_leaks(out, ["山﨑工業", "髙橋一郎"]) == {}


def test_pdf(tmp_path):
    d = fitz.open()
    pg = d.new_page()
    for i, w in enumerate(_written()[:5]):  # 選択子はPDFのフォントが字を持たないので除く
        pg.insert_text((72, 72 + 24 * i), f"担当 {w} 様", fontname="japan")
    d.save(tmp_path / "in.pdf")
    out = tmp_path / "out.pdf"
    process_file(tmp_path / "in.pdf", out, _rules())
    assert pdf_leaks(out, _written()[:5]) == {}


def test_audit_reports_variant_left(tmp_path):
    """マスク後検査も異体字の残りに気づく（設定の値「高橋一郎」で「髙橋一郎」を見つける）"""
    src = tmp_path / "in.txt"
    src.write_text("担当: 髙橋一郎 様", encoding="utf-8")
    assert audit_file("in.txt", src.read_bytes(), ["高橋一郎"])
    d = fitz.open()
    d.new_page().insert_text((72, 72), "山﨑工業 御中", fontname="japan")
    d.save(tmp_path / "in.pdf")
    assert audit_pdf(tmp_path / "in.pdf", ["山崎工業"])


@pytest.mark.parametrize("text", ["高田", "島根県", "国内"])
def test_unrelated_words_kept(tmp_path, text):
    src = tmp_path / "in.txt"
    src.write_text(text, encoding="utf-8")
    out = tmp_path / "out.txt"
    process_file(src, out, _rules())
    assert out.read_text(encoding="utf-8") == text
