"""半角カナで書かれた値（125周目）。
マスクは「ﾐｽﾞﾎﾉｹﾐｶﾙ」も消していたが、マスク後検査は1文字ずつ全角にしていたため「ｽﾞ」が「ス」と濁点に分かれ、
全角で入力した値（ミズホノケミカル）と一致しなかった。検査が見えていないと、マスクの取りこぼしも見逃す。"""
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

VALUE = "ミズホノケミカル"
HALF = "ﾐｽﾞﾎﾉｹﾐｶﾙ"
RULES = build_literal_rules([(VALUE, "《マスク》")])


@pytest.mark.parametrize("entered,written", [(VALUE, HALF), (HALF, VALUE), (VALUE, "ﾐｽﾞﾎﾉ ｹﾐｶﾙ")])
def test_audit_sees_halfwidth_kana(entered, written):
    assert audit_file("a.txt", f"宛先 {written} 御中".encode("utf-8"), [entered])


@pytest.mark.parametrize("kind", ["txt", "docx", "xlsx", "pptx", "pdf"])
def test_halfwidth_kana_is_masked(tmp_path, kind):
    text = f"宛先 {HALF} 御中"
    src = tmp_path / f"in.{kind}"
    if kind == "txt":
        src.write_text(text, encoding="utf-8")
    elif kind == "docx":
        d = docx.Document()
        d.add_paragraph(text)
        d.save(src)
    elif kind == "xlsx":
        wb = openpyxl.Workbook()
        wb.active["A1"] = text
        wb.save(src)
    elif kind == "pptx":
        pr = Presentation()
        pr.slides.add_slide(pr.slide_layouts[1]).shapes.title.text = text
        pr.save(src)
    else:
        doc = fitz.open()
        doc.new_page().insert_text((72, 72), text, fontname="japan")
        doc.save(src)
    out = tmp_path / f"out.{kind}"
    process_file(src, out, RULES)
    if kind == "pdf":
        assert audit_pdf(src, [VALUE])
        assert audit_pdf(out, [VALUE]) == []
        assert not pdf_leaks(out, [VALUE])
        return
    assert audit_file(src.name, src.read_bytes(), [VALUE])
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []
    if kind != "txt":
        assert not ooxml_leaks(out, [VALUE])
