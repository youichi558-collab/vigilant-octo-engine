"""名前を変えたシートへの参照（107周目）。
シート名を書式パターン（電話番号の形）で変えたとき・同じ名前になるので連番を付けたときは、全パートの掃除では
参照が付け替わらず、グラフ・数式に古い名前（値）が残り、参照先も壊れていた（別のシートを指すこともあった）。
入力規則の一覧（"090-…,他"）の書式パターンも残っていた。"""
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules, build_pattern_rules, parse_config  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
PATTERNS = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE = "090-8765-4321"


def test_sheet_renamed_by_pattern_updates_chart_and_validation(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"連絡{PHONE}"
    ws["A1"], ws["A2"], ws["A3"] = "x", 1, 2
    dv = DataValidation(type="list", formula1=f'"{PHONE},他"')
    ws.add_data_validation(dv)
    dv.add("C1")
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=1, min_row=2, max_row=3))
    ws.add_chart(chart, "E5")
    src = tmp_path / "in.xlsx"
    wb.save(src)
    found = audit_file("in.xlsx", src.read_bytes(), [], PATTERNS)
    assert any(h["location"].startswith("式(") for h in found), found
    out = tmp_path / "out.xlsx"
    process_file(src, out, PATTERNS)
    assert not ooxml_leaks(out, [PHONE])
    assert audit_file("out.xlsx", out.read_bytes(), [], PATTERNS) == []
    title = openpyxl.load_workbook(out).worksheets[0].title
    with zipfile.ZipFile(out) as z:
        chart_xml = z.read("xl/charts/chart1.xml").decode("utf-8")
    assert f"'{title}'!$A$2:$A$3" in chart_xml  # 参照が新しい名前を指す


def test_sheets_that_collide_after_masking_keep_their_references(tmp_path):
    wb = openpyxl.Workbook()
    a = wb.active
    a.title = "鈴木_台帳"
    a["A1"] = "鈴木の行"
    b = wb.create_sheet("佐藤_台帳")
    b["A1"] = "佐藤の行"
    s = wb.create_sheet("集計")
    s["A1"] = "='鈴木_台帳'!A1"
    s["A2"] = "='佐藤_台帳'!A1"
    src = tmp_path / "in.xlsx"
    wb.save(src)
    out = tmp_path / "out.xlsx"
    process_file(src, out, build_literal_rules([("鈴木", "《マスク》"), ("佐藤", "《マスク》")]))
    got = openpyxl.load_workbook(out)
    t1, t2 = got.worksheets[0].title, got.worksheets[1].title
    assert t1 != t2
    f1, f2 = got["集計"]["A1"].value, got["集計"]["A2"].value
    # 数式のまま残る場合は、それぞれ元のシートを指す（連番を付けたシートを取り違えない）
    if isinstance(f1, str) and f1.startswith("="):
        assert f"'{t1}'!A1" in f1 and f"'{t2}'!A1" in f2, (f1, f2, t1, t2)
