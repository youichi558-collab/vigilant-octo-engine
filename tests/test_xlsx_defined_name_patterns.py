"""Excel の名前の定義に入れた文字列の定数（131周目）。
名前の定義（数式タブ → 名前の管理。隠した名前も）の ="090-…" のような文字列に、電話番号等の
書式パターンの値が残り、マスク後検査も見ていなかった（入力規則の式と同じ扱いにする）。"""
import sys
from pathlib import Path

import openpyxl
import pytest
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE, MAIL = "090-8765-4321", "suzuki@example.co.jp"


@pytest.mark.parametrize("hidden", [False, True])
def test_defined_name_string_constants_are_masked(tmp_path, hidden):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    for key, val in (("tel", PHONE), ("mail", f"連絡先 {MAIL}")):
        dn = DefinedName(key, attr_text=f'"{val}"')
        dn.hidden = hidden
        wb.defined_names[key] = dn
    src = tmp_path / "in.xlsx"
    wb.save(src)
    assert audit_file(src.name, src.read_bytes(), [], RULES)
    out = tmp_path / "out.xlsx"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [PHONE, MAIL])
    assert audit_file(out.name, out.read_bytes(), [], RULES) == []
    names = {k: v.attr_text for k, v in openpyxl.load_workbook(out).defined_names.items()}
    assert names["tel"] == '"《電話番号》"'
