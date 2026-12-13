"""値が書式の切れ目（太字・色・校正記号等）で分かれて保存されている場合。
Word・PowerPoint は1語の途中で書式を変えると、文字が別々の要素に分かれる。
画面では1つの語に見えるので、分かれていても消えなければならない。"""
import pytest

from leak_check import ooxml_leaks
from mask_tool import MaskRule, mask_docx, mask_pptx, mask_xlsx
import re

SECRET = "瑞穂野ケミカル"
RULES = [MaskRule(pattern=re.compile(re.escape(SECRET)), label="《マスク》", literal=True)]


def _split_docx(path):
    import docx
    from docx.shared import Pt
    d = docx.Document()
    p = d.add_paragraph("宛先: ")
    p.add_run("瑞穂野").bold = True
    p.add_run("ケミ").italic = True
    p.add_run("カル 御中")
    # ヘッダー・フッター・表のセルでも分ける
    for para in (d.sections[0].header.paragraphs[0], d.sections[0].footer.paragraphs[0],
                 d.add_table(rows=1, cols=1).cell(0, 0).paragraphs[0]):
        para.add_run("瑞穂").font.size = Pt(14)
        para.add_run("野ケミカル")
    d.save(path)
    return path


def _with_proof_marks(path):
    """校正記号・ブックマークが語の途中に挟まる（スペルチェック・相互参照で付く）"""
    from builders import rewrite_zip
    rewrite_zip(path, {"word/document.xml": lambda xml: xml.replace("<w:body>", '<w:body><w:p><w:r><w:t>件名 瑞穂</w:t></w:r><w:proofErr w:type="spellStart"/>'
                      '<w:bookmarkStart w:id="9" w:name="_Ref1"/><w:r><w:t>野ケ</w:t></w:r><w:bookmarkEnd w:id="9"/>'
                      '<w:proofErr w:type="spellEnd"/><w:r><w:t>ミカル</w:t></w:r></w:p>', 1)})
    return path


def test_docx_split_runs(tmp_path):
    src = _with_proof_marks(_split_docx(tmp_path / "a.docx"))
    out = tmp_path / "out.docx"
    mask_docx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])


def test_pptx_split_runs(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    tf = s.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1)).text_frame
    para = tf.paragraphs[0]
    for t, b in [("瑞穂野", True), ("ケミ", False), ("カル様", True)]:
        r = para.add_run(); r.text = t; r.font.bold = b
    cell = s.shapes.add_table(1, 1, Inches(1), Inches(3), Inches(4), Inches(1)).table.cell(0, 0)
    p2 = cell.text_frame.paragraphs[0]
    for t in ("瑞", "穂野ケミカル"):
        r = p2.add_run(); r.text = t
    src = tmp_path / "a.pptx"
    prs.save(src)
    out = tmp_path / "out.pptx"
    mask_pptx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])


def test_xlsx_rich_text_cell(tmp_path):
    """セルの中で文字ごとに色・太字を変えた（リッチテキスト）値"""
    import openpyxl
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = CellRichText([TextBlock(InlineFont(b=True), "瑞穂野"), "ケミ", TextBlock(InlineFont(i=True), "カル")])
    ws.oddHeader.center.text = "瑞穂野ケミカル 様"
    src = tmp_path / "a.xlsx"
    wb.save(src)
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])
