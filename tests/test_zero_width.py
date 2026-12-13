"""名前の途中の見えない文字（ゼロ幅スペース・ソフトハイフン・結合子）。

Web・システムから写した名前には、画面に出ない幅ゼロの文字が混ざることがある。
「瑞穂野​ケミカル」は画面では「瑞穂野ケミカル」と同じに見えるが、一致せずに残り、
マスク後検査も独立チェックも見逃していた。
"""
import docx
import openpyxl
import pytest

from app import build_literal_rules
from leak_check import find_in_text, ooxml_leaks
from mask_tool import audit_file, process_file

VALUE = "瑞穂野ケミカル"
WRITTEN = ["瑞穂野​ケミカル", "瑞穂­野ケミカル", "瑞⁠穂野ケミカル", "瑞穂野‌ケミ‍カル"]


def _rules():
    return build_literal_rules([(VALUE, "《マスク》")])


def test_leak_check_sees_through_zero_width():
    for w in WRITTEN:
        assert find_in_text(w, [VALUE]), repr(w)


@pytest.mark.parametrize("w", WRITTEN)
def test_text_file(tmp_path, w):
    src = tmp_path / "in.txt"
    src.write_text(f"納入先: {w} 御中", encoding="utf-8")
    assert audit_file("in.txt", src.read_bytes(), [VALUE]), "マスク後検査が見逃している"
    out = tmp_path / "out.txt"
    process_file(src, out, _rules())
    text = out.read_text(encoding="utf-8")
    assert text == "納入先: 《マスク》 御中", repr(text)


def test_docx_and_xlsx(tmp_path):
    d = docx.Document()
    for w in WRITTEN:
        d.add_paragraph(f"{w} 御中")
    d.save(tmp_path / "in.docx")
    process_file(tmp_path / "in.docx", tmp_path / "out.docx", _rules())
    assert ooxml_leaks(tmp_path / "out.docx", [VALUE]) == {}
    wb = openpyxl.Workbook()
    for i, w in enumerate(WRITTEN, 1):
        wb.active.cell(i, 1, w)
    wb.save(tmp_path / "in.xlsx")
    process_file(tmp_path / "in.xlsx", tmp_path / "out.xlsx", _rules())
    assert ooxml_leaks(tmp_path / "out.xlsx", [VALUE]) == {}
