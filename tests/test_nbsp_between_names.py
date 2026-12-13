"""姓と名の間の「改行しない空白」等（124周目）。
Word の Ctrl+Shift+Space・Web から写した &nbsp;（U+00A0）、幅の決まった空白（U+2000〜200A）、
文字の途中の U+FEFF が入ると、普通の空白と違って一致せず、名前がそのまま残っていた（マスク後検査も見逃した）。"""
import sys
from pathlib import Path

import docx
import fitz
import openpyxl
import pytest
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import ooxml_leaks, pdf_leaks  # noqa: E402
from mask_tool import audit_file, audit_pdf, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])
GAPS = [" ", " ", " ", " ", "﻿"]


def _make(kind, path, text):
    if kind == "txt":
        path.write_text(text, encoding="utf-8")
    elif kind == "docx":
        d = docx.Document()
        d.add_paragraph(text)
        d.save(path)
    elif kind == "xlsx":
        wb = openpyxl.Workbook()
        wb.active["A1"] = text
        wb.save(path)
    elif kind == "pptx":
        pr = Presentation()
        pr.slides.add_slide(pr.slide_layouts[1]).shapes.title.text = text
        pr.save(path)
    else:
        doc = fitz.open()
        doc.new_page().insert_text((72, 72), text, fontname="japan")
        doc.save(path)


@pytest.mark.parametrize("gap", GAPS, ids=[f"U+{ord(g):04X}" for g in GAPS])
@pytest.mark.parametrize("kind", ["txt", "docx", "xlsx", "pptx", "pdf"])
def test_name_with_special_space_is_masked(tmp_path, kind, gap):
    text = f"担当 鈴木{gap}一郎 様"
    src = tmp_path / f"in.{kind}"
    _make(kind, src, text)
    out = tmp_path / f"out.{kind}"
    if kind == "pdf":
        assert audit_pdf(src, [NAME])
        process_file(src, out, RULES)
        assert audit_pdf(out, [NAME]) == []
        assert not pdf_leaks(out, [NAME])
        return
    assert audit_file(src.name, src.read_bytes(), [NAME])
    process_file(src, out, RULES)
    assert audit_file(out.name, out.read_bytes(), [NAME]) == []
    if kind == "txt":
        left = out.read_text(encoding="utf-8")
        assert "鈴木" not in left and "一郎" not in left
    else:
        assert not ooxml_leaks(out, [NAME])
