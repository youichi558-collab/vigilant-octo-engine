"""Word・PowerPoint の 1pt 以下の極めて小さい文字を知らせる（105周目。利用者の決定: 見えない文字は知らせるだけ）。
画面では点や線にしか見えず、見て確認する人が気づかない。中の文字はマスクの対象"""
import sys
from pathlib import Path

import docx
from docx.shared import Pt
from pptx import Presentation
from pptx.util import Inches, Pt as PPt

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])


def _docx(path, size):
    d = docx.Document()
    d.add_paragraph("本文です")
    d.add_paragraph().add_run(f"担当 {NAME}").font.size = size
    d.save(path)
    return path


def _pptx(path, size):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1))
    run = tb.text_frame.paragraphs[0].add_run()
    run.text = f"担当 {NAME}"
    run.font.size = size
    prs.save(path)
    return path


def test_tiny_word_text_is_warned(tmp_path):
    out = tmp_path / "out.docx"
    warnings = process_file(_docx(tmp_path / "in.docx", Pt(1)), out, RULES)
    assert any("極めて小さい文字" in w for w in warnings), warnings
    assert not ooxml_leaks(out, [NAME])


def test_normal_word_text_is_not_warned(tmp_path):
    warnings = process_file(_docx(tmp_path / "in.docx", Pt(10.5)), tmp_path / "out.docx", RULES)
    assert not any("極めて小さい文字" in w for w in warnings), warnings


def test_tiny_slide_text_is_warned(tmp_path):
    out = tmp_path / "out.pptx"
    warnings = process_file(_pptx(tmp_path / "in.pptx", PPt(1)), out, RULES)
    assert any("極めて小さい文字（スライド 1）" in w for w in warnings), warnings
    assert not ooxml_leaks(out, [NAME])


def test_normal_slide_text_is_not_warned(tmp_path):
    warnings = process_file(_pptx(tmp_path / "in.pptx", PPt(18)), tmp_path / "out.pptx", RULES)
    assert not any("極めて小さい文字" in w for w in warnings), warnings
