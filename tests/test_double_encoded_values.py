"""二重に書いた値（117周目）: JSON の中に文字列として入れた JSON の \\\\u9234、二重の文字参照 &amp;#37428;、
二重の URL 変換 %25E9%2588…。一度だけ戻す処理しかなく、ツールのマスクにも検査にも、独立チェックにも掛からなかった。"""
import html
import json
import sys
import urllib.parse
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import find_in_text  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])
CASES = {
    "nested.json": json.dumps({"payload": json.dumps({"name": NAME})}),
    "double_ref.xml": "<a>" + html.escape(html.escape("<b>" + "".join(f"&#{ord(c)};" for c in NAME) + "</b>")) + "</a>",
    "double_pct.txt": "url=https://example.com/?q=" + urllib.parse.quote(urllib.parse.quote(NAME)),
    "double_ref.html": "<p>" + "".join(f"&amp;#x{ord(c):x};" for c in NAME) + "</p>",
}


@pytest.mark.parametrize("name", list(CASES))
def test_double_encoded_value(tmp_path, name):
    text = CASES[name]
    assert find_in_text(text, [NAME]), "独立チェックが元の値を読める"
    src = tmp_path / name
    src.write_text(text, encoding="utf-8")
    assert audit_file(name, src.read_bytes(), [NAME]), "元ファイルの検査で見つかる"
    out = tmp_path / ("out_" + name)
    process_file(src, out, RULES)
    masked = out.read_text(encoding="utf-8")
    assert not find_in_text(masked, [NAME]), masked
    assert audit_file(name, out.read_bytes(), [NAME]) == []


def test_nested_json_stays_valid(tmp_path):
    src = tmp_path / "nested.json"
    src.write_text(CASES["nested.json"], encoding="utf-8")
    out = tmp_path / "out.json"
    process_file(src, out, RULES)
    inner = json.loads(json.loads(out.read_text(encoding="utf-8"))["payload"])
    assert inner == {"name": "《マスク》"}
