"""条件付き書式「文字列を含む」の文字（cfRule の text 属性と式の中の文字）に入った電話番号等（書式パターン）（113周目）。"""
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Font
from openpyxl.styles.differential import DifferentialStyle

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE = "090-8765-4321"


def test_contains_text_rule_is_masked(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    rule = Rule(type="containsText", operator="containsText", text=PHONE, dxf=DifferentialStyle(font=Font(bold=True)))
    rule.formula = [f'NOT(ISERROR(SEARCH("{PHONE}",A1)))']
    ws.conditional_formatting.add("A1:A10", rule)
    src = tmp_path / "in.xlsx"
    wb.save(src)
    assert any("cfRule/text" in h["location"] for h in audit_file("in.xlsx", src.read_bytes(), [], RULES))
    out = tmp_path / "out.xlsx"
    process_file(src, out, RULES)
    with zipfile.ZipFile(out) as z:
        assert not [n for n in z.namelist() if PHONE in z.read(n).decode("utf-8", "ignore")]
    assert audit_file("out.xlsx", out.read_bytes(), [], RULES) == []
