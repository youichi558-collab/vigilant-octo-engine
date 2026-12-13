"""康熙部首（⼀ U+2F00）・CJK互換漢字で書かれた値（119周目）。Word から作った PDF の文字の対応表や、その文字を
コピーした文書で「一」が「⼀」になる。見た目は同じで、検査では同じ文字として見つかるのに、マスクでは素通りしていた。"""
import sys
from pathlib import Path

import docx
import openpyxl
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import find_in_text, ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])
# 康熙部首の「一」・郎 の互換漢字（U+F92C）・異体字の選択子つき
FORMS = {"kangxi": "鈴木\u2f00郎", "compat": "鈴木一\uf92c", "ivs": "鈴\U000e0100木一郎"}


@pytest.mark.parametrize("form", list(FORMS))
def test_text_file(tmp_path, form):
    src = tmp_path / "in.txt"
    src.write_text(f"担当 {FORMS[form]} 様", encoding="utf-8")
    assert find_in_text(src.read_text(encoding="utf-8"), [NAME])
    out = tmp_path / "out.txt"
    process_file(src, out, RULES)
    assert not find_in_text(out.read_text(encoding="utf-8"), [NAME])
    assert audit_file("out.txt", out.read_bytes(), [NAME]) == []


@pytest.mark.parametrize("form", ["kangxi", "compat"])
def test_office_files(tmp_path, form):
    d = docx.Document()
    d.add_paragraph(f"担当 {FORMS[form]} 様")
    d.save(tmp_path / "in.docx")
    wb = openpyxl.Workbook()
    wb.active["A1"] = f"担当 {FORMS[form]} 様"
    wb.save(tmp_path / "in.xlsx")
    for ext in ("docx", "xlsx"):
        out = tmp_path / f"out.{ext}"
        process_file(tmp_path / f"in.{ext}", out, RULES)
        assert not ooxml_leaks(out, [NAME]), ext
