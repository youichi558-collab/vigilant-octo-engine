"""Excel で、数値のセルに表示形式で区切り・文字を付けたもの（70周目）。

郵便番号を 1234567 と入れて表示形式 000-0000 で「123-4567」と見せる、電話番号を数値にして
0#-####-#### で見せる、等。画面には入力した値の通りに出るが、セルの中身は区切りの無い数値なので
値に一致せず、そのまま残っていた。マスク後検査は数値のセルを見ていなかった。
"""
import openpyxl
import pytest

from app import build_literal_rules
from mask_tool import _xlsx_display_number, audit_file, process_file


@pytest.mark.parametrize("value,num,fmt", [
    ("123-4567", 1234567, "000-0000"),
    ("〒060-0001", 600001, '"〒"000-0000'),
    ("03-1234-5678", 312345678, '"0"#-####-####'),
    ("090-1234-5678", 9012345678, "000-0000-0000"),
    ("No.4500012345", 4500012345, '"No."0'),
])
def test_formatted_number_masked(tmp_path, value, num, fmt):
    assert _xlsx_display_number(num, fmt) == value
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = num, 42
    ws["A1"].number_format = fmt
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    assert audit_file(src.name, src.read_bytes(), [value]), "マスク後検査が見つけられない"
    process_file(src, out, build_literal_rules([(value, "《マスク》")]))
    w2 = openpyxl.load_workbook(out).active
    assert w2["A1"].value == "《マスク》", w2["A1"].value
    assert w2["B1"].value == 42
    assert audit_file(out.name, out.read_bytes(), [value]) == []


@pytest.mark.parametrize("num,fmt", [(1234.5, "000-0000"), (45000, "yyyy/mm/dd"), (1234567, "#,##0"), (0.25, "0%")])
def test_other_formats_not_rendered(num, fmt):
    assert _xlsx_display_number(num, fmt) == ""
