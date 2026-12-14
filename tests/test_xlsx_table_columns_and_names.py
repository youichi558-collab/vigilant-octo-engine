"""Excel の表（テーブル）の列名・表示形式の書式パターンと、表の名前を作成者と取り違えていた件（132周目）。
- 表の列名（xl/tables/ の tableColumn name）に電話番号等が残っていた。見出しのセルはマスクされるので、
  列名と食い違って Excel が修復する状態にもなっていた
- 表示形式に書いた電話番号等（0" (090-…)"）が残っていた
- 表の名前（displayName="T1"）を人の名前として集め、ファイル中の「T1」が全部《作成者》になっていた"""
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.worksheet.table import Table

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE = "090-8765-4321"


def test_table_column_names_follow_header_cells(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"], ws["A2"], ws["B2"] = "名", f"TEL {PHONE}", "a", "b"
    ws["D1"] = "部品 T1 を使用"
    ws.add_table(Table(displayName="T1", ref="A1:B2"))
    src = tmp_path / "in.xlsx"
    wb.save(src)
    assert audit_file(src.name, src.read_bytes(), [], RULES)
    out = tmp_path / "out.xlsx"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [PHONE])
    assert audit_file(out.name, out.read_bytes(), [], RULES) == []
    ws2 = openpyxl.load_workbook(out).active
    assert list(ws2.tables) == ["T1"]  # 表の名前はそのまま
    assert ws2["D1"].value == "部品 T1 を使用"
    with zipfile.ZipFile(out) as z:
        table = z.read("xl/tables/table1.xml").decode("utf-8")
    assert f'name="{ws2["B1"].value}"' in table  # 列名と見出しのセルがそろう


def test_number_format_text_is_masked(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["B1"] = 5
    ws["B1"].number_format = f'0" ({PHONE})"'
    ws["B2"].number_format = f'"TEL {PHONE}"0'
    src = tmp_path / "in.xlsx"
    wb.save(src)
    out = tmp_path / "out.xlsx"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [PHONE])
    assert audit_file(out.name, out.read_bytes(), [], RULES) == []
