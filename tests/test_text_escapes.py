"""テキスト・Markdown の中で、文字参照（&#37428; / &#x9234;）や \\u9234 で書かれた値（48周目）。

Markdown は文字参照を文字として表示する（&#x9234;&#x6728; → 鈴木）。ログ・テキストの \\u9234 も
読めばすぐ分かる。HTML・XML・JSON は以前から戻して照合していたが、それ以外の形式は戻さず残っていた。
値に当たった所だけを書き換え、ほかのエスケープはそのまま残す。
"""
import pytest

from app import build_literal_rules
from leak_check import find_in_text
from mask_tool import audit_file, audit_text_file, process_file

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


@pytest.mark.parametrize("written", ["鈴木**一郎**", "鈴木<span>一郎</span>", "鈴木<!-- x -->一郎", "鈴*木*一郎",
                                     "鈴木~~一~~郎", "鈴木`一郎`", "鈴木\\一郎", "__鈴木__一郎"])
def test_markdown_marks_inside_value(tmp_path, written):
    """Markdown の強調・タグ・注釈は表示では消え、文字がつながる（49周目）"""
    import re
    src, out = tmp_path / "in.md", tmp_path / "out.md"
    src.write_text(f"担当: {written} 様\n", encoding="utf-8")
    process_file(src, out, RULES)
    text = out.read_text(encoding="utf-8")
    shown = re.sub(r"<!--.*?-->|<[^<>]*>|[*_~`\\]", "", text)
    assert V not in shown, text
    assert "《氏名》" in text and "担当:" in text and "様" in text


def test_audit_reads_markdown_shown_text():
    assert audit_text_file("担当: 鈴木**一郎**\n".encode("utf-8"), [V], suffix=".md")


# HTML のスクリプトの中の 鈴（保存した Web ページのデータ）・スタイルの \9234 （69周目）
@pytest.mark.parametrize("body", [
    '<script>window.DATA = {"name": "\\u9234\\u6728\\u4e00\\u90ce"};</script><p>本文</p>',
    '<style>.who::after { content: "\\9234 \\6728 \\4e00 \\90ce"; }</style><p>本文</p>',
], ids=["script", "css"])
def test_html_script_and_css_escapes(tmp_path, body):
    from leak_check import find_in_text
    name = "鈴木一郎"
    rules = build_literal_rules([(name, "《氏名》")])
    src, out = tmp_path / "in.html", tmp_path / "out.html"
    src.write_text(body, encoding="utf-8")
    assert audit_file(src.name, src.read_bytes(), [name]), "マスク後検査が見つけられない"
    process_file(src, out, rules)
    text = out.read_text(encoding="utf-8")
    import re
    css = re.sub(r"\\([0-9a-fA-F]{4,6}) ?", lambda m: chr(int(m.group(1), 16)), text)
    assert not find_in_text(text, [name]) and name not in css, text
    assert "<p>本文</p>" in text
    assert audit_file(out.name, out.read_bytes(), [name]) == []
