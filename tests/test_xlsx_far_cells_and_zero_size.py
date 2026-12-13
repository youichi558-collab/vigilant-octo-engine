"""Excel の遠くのセルと、高さ 0 の行・幅 0 の列（120周目）。
- 遠くのセル（XFD1048576 等）が1つあると、使われている範囲の全部の升目を作って処理が終わらなかった
- 高さ 0 の行・幅 0 の列は非表示と同じく見えないのに、知らせていなかった（利用者の決定: 見えない所は知らせる）"""
import sys
import time
import zipfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])


def test_far_cell_is_fast_and_masked(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "表"
    ws["XFD1048576"] = f"担当 {NAME}"
    src = tmp_path / "in.xlsx"
    wb.save(src)
    out = tmp_path / "out.xlsx"
    start = time.time()
    process_file(src, out, RULES)
    assert audit_file("out.xlsx", out.read_bytes(), [NAME]) == []
    assert time.time() - start < 30
    assert not ooxml_leaks(out, [NAME])


def test_zero_height_row_and_zero_width_column_are_warned(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["D1"], ws["A5"] = "表", f"列 {NAME}", f"行 {NAME}"
    src = tmp_path / "in.xlsx"
    wb.save(src)
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    xml = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
    xml = xml.replace("<sheetData>", '<cols><col min="4" max="4" width="0" customWidth="1"/></cols><sheetData>')
    xml = xml.replace('<row r="5">', '<row r="5" ht="0" customHeight="1">')
    parts["xl/worksheets/sheet1.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(src, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    out = tmp_path / "out.xlsx"
    warnings = process_file(src, out, RULES)
    hidden = [w for w in warnings if "画面に見えない所" in w]
    assert hidden and "行 5" in hidden[0] and "列 D" in hidden[0], warnings
    assert not ooxml_leaks(out, [NAME])
