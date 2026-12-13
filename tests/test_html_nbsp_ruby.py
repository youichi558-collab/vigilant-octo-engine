"""HTML の名前の間の空白の参照・ルビ（126周目）。
- 「鈴木&nbsp;一郎」: 参照のまま書かれた空白は一致せず残っていた（マスク後検査は見つけていた）
- 「<ruby>鈴木<rt>すずき</rt></ruby><ruby>一郎<rt>いちろう</rt></ruby>」: 読みが間に入るため一致せず残り、
  マスク後検査も見逃していた。読みも名前の一部なので一緒に消す"""
import sys
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])
CASES = {
    "nbsp": "<p>担当 鈴木&nbsp;一郎 様</p>",
    "ensp": "<p>担当 鈴木&ensp;一郎 様</p>",
    "nbsp_md": None,
    "ruby": "<p><ruby>鈴木<rt>すずき</rt></ruby><ruby>一郎<rt>いちろう</rt></ruby> 様</p>",
    "ruby_rp": "<p><ruby>鈴木<rp>(</rp><rt>すずき</rt><rp>)</rp>一郎<rp>(</rp><rt>いちろう</rt><rp>)</rp></ruby></p>",
    "ruby_upper": "<P><RUBY>鈴木一郎<RT>すずきいちろう</RT></RUBY></P>",
}


@pytest.mark.parametrize("case", list(CASES))
def test_html_gaps_are_masked(tmp_path, case):
    suffix = ".md" if case == "nbsp_md" else ".html"
    text = "担当 鈴木&nbsp;一郎 様\n" if case == "nbsp_md" else CASES[case]
    src = tmp_path / f"in{suffix}"
    src.write_text(text, encoding="utf-8")
    assert audit_file(src.name, src.read_bytes(), [NAME])
    out = tmp_path / f"out{suffix}"
    process_file(src, out, RULES)
    left = out.read_text(encoding="utf-8")
    assert "《マスク》" in left
    for part in ("鈴木", "一郎", "すずき", "いちろう"):
        assert part not in left, left
    assert audit_file(out.name, out.read_bytes(), [NAME]) == []
