"""テキスト・Markdown の中で、文字参照（&#37428; / &#x9234;）や \\u9234 で書かれた値（48周目）。

Markdown は文字参照を文字として表示する（&#x9234;&#x6728; → 鈴木）。ログ・テキストの \\u9234 も
読めばすぐ分かる。HTML・XML・JSON は以前から戻して照合していたが、それ以外の形式は戻さず残っていた。
値に当たった所だけを書き換え、ほかのエスケープはそのまま残す。
"""
import pytest

from app import build_literal_rules
from leak_check import find_in_text
from mask_tool import audit_text_file, process_file

V = "鈴木一郎"
RULES = build_literal_rules([(V, "《氏名》")])
DEC = "".join("&#%d;" % ord(c) for c in V)
HEX = "".join("&#x%X;" % ord(c) for c in V)
U = "".join("\\u%04x" % ord(c) for c in V)


@pytest.mark.parametrize("suffix", [".md", ".txt", ".log", ".csv", ".ini"])
@pytest.mark.parametrize("written", [DEC, HEX, U, "鈴木" + U[12:], "&#x9234;木一郎"])
def test_escaped_value_masked(tmp_path, suffix, written):
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    src.write_text(f"担当: {written}\n別の文字 \\u00e9 と &#169; はそのまま\n", encoding="utf-8")
    assert find_in_text(src.read_text(encoding="utf-8"), [V]), "前提"
    process_file(src, out, RULES)
    text = out.read_text(encoding="utf-8")
    assert not find_in_text(text, [V]), text
    assert "《氏名》" in text
    assert "\\u00e9" in text and "&#169;" in text, "値でないエスケープは書き換えない"


def test_audit_reads_escaped_value(tmp_path):
    raw = f"担当: {HEX}\n".encode("utf-8")
    assert audit_text_file(raw, [V], suffix=".md"), "検査が文字参照の値を見逃した"
