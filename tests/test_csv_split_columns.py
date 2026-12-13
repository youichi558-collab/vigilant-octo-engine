"""CSV で、姓と名を別の列に入れたもの（鈴木,一郎）（63周目）。

Excel の隣り合うセル（61周目）と同じ表を CSV で書き出すと、値が , で分かれる。
空白で分けたもの（タブ区切り）は一致していたが、, は一致せず、マスク後検査も見逃していた。
"""
import csv
import io

import pytest

from app import build_literal_rules
from mask_tool import audit_file, process_file

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《氏名》")])


@pytest.mark.parametrize("row", ["1,鈴木,一郎,営業", '1,"鈴木","一郎",営業', "1, 鈴木 , 一郎 ,営業"])
def test_csv_columns(tmp_path, row):
    src, out = tmp_path / "in.csv", tmp_path / "out.csv"
    src.write_text(f"No,姓,名,部署\n{row}\n2,佐藤,花子,総務\n", encoding="utf-8")
    assert audit_file(src.name, src.read_bytes(), [NAME]), "マスク後検査が見つけられない"
    process_file(src, out, RULES)
    rows = list(csv.reader(io.StringIO(out.read_text(encoding="utf-8"))))
    assert all(len(r) == 4 for r in rows), rows  # 列がずれない
    assert rows[1][0] == "1" and rows[1][3] == "営業" and rows[2] == ["2", "佐藤", "花子", "総務"], rows
    joined = "".join(c.strip() for c in rows[1])
    assert NAME not in joined and "鈴木" not in joined and "一郎" not in joined, rows
    assert audit_file(out.name, out.read_bytes(), [NAME]) == []


def test_csv_unrelated_columns_untouched(tmp_path):
    src, out = tmp_path / "in.csv", tmp_path / "out.csv"
    body = "鈴木,工業\n一郎,太郎\n"
    src.write_text(body, encoding="utf-8")
    process_file(src, out, RULES)
    assert out.read_text(encoding="utf-8") == body


# Markdown の表（| 鈴木 | 一郎 |）も同じ（64周目）
def test_markdown_table_columns(tmp_path):
    src, out = tmp_path / "in.md", tmp_path / "out.md"
    src.write_text("| No | 姓 | 名 |\n|---|---|---|\n| 1 | 鈴木 | 一郎 |\n| 2 | 佐藤 | 花子 |\n", encoding="utf-8")
    assert audit_file(src.name, src.read_bytes(), [NAME])
    process_file(src, out, RULES)
    lines = out.read_text(encoding="utf-8").splitlines()
    assert [ln.count("|") for ln in lines] == [4, 4, 4, 4], lines  # 列がずれない
    assert "鈴木" not in lines[2] and "一郎" not in lines[2] and "《氏名》" in lines[2], lines
    assert lines[3] == "| 2 | 佐藤 | 花子 |"
    assert audit_file(out.name, out.read_bytes(), [NAME]) == []
