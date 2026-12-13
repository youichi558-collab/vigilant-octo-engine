"""値が改行（Enter）で2つの段落に分かれている場合（61周目）。

長い会社名は、表のセル・図形・ヘッダーの中で Enter を押して2行に分けることがよくある
（「株式会社瑞穂野」「ケミカル 御中」）。見た目は1つの名前だが、段落ごとに照合していたので
どちらの段落にも値が無く、そのまま残っていた（PDF の折り返しは対応済み）。
マスク後検査・独立チェックはパート全体をつないで見るので見つけていた。
"""
import zipfile

import pytest

from app import build_literal_rules
from leak_check import ooxml_leaks
from mask_tool import audit_file, process_file

VALUE = "瑞穂野ケミカル"
RULES = build_literal_rules([(VALUE, "《マスク》")])


def _check(src, out, keep: list[str]):
    process_file(src, out, RULES)
    assert ooxml_leaks(out, [VALUE]) == {}
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []
    with zipfile.ZipFile(out) as z:
        xml = "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
    for k in keep:
        assert k in xml, f"値でない部分「{k}」まで消えた"


def test_docx_body_paragraphs(tmp_path):
    from docx import Document
    d = Document()
    d.add_paragraph("納入先 株式会社瑞穂野")
    d.add_paragraph("ケミカル 御中")
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    _check(src, out, ["納入先 株式会社", " 御中"])


def test_docx_table_cell_and_header(tmp_path):
    from docx import Document
    d = Document()
    c = d.add_table(rows=1, cols=1).cell(0, 0)
    c.text = "株式会社瑞穂"
    c.add_paragraph("野ケミカル")
    h = d.sections[0].header
    h.paragraphs[0].text = "瑞穂野ケ"
    h.add_paragraph("ミカル 社外秘")
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    _check(src, out, ["株式会社", "社外秘"])


def test_docx_unrelated_paragraphs_untouched(tmp_path):
    from docx import Document
    d = Document()
    d.add_paragraph("瑞穂野")
    d.add_paragraph("工場")
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    process_file(src, out, RULES)
    assert [p.text for p in Document(out).paragraphs] == ["瑞穂野", "工場"]


def test_pptx_shape_paragraphs(tmp_path):
    from pptx import Presentation
    pr = Presentation()
    s = pr.slides.add_slide(pr.slide_layouts[5])
    tf = s.shapes.title.text_frame
    tf.text = "納入先 株式会社瑞穂野"
    tf.add_paragraph().text = "ケミカル 御中"
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    pr.save(src)
    _check(src, out, ["納入先 株式会社", " 御中"])


def test_xlsx_shape_paragraphs(tmp_path):
    from builders import make_xlsx, rewrite_zip
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    make_xlsx(src, {"company": "X社", "person": "Y", "phone": "0", "equip": "E"})
    with zipfile.ZipFile(src) as z:
        drawing = next(n for n in z.namelist() if n.startswith("xl/drawings/drawing") and n.endswith(".xml"))
    A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    two = f'<a:p {A}><a:r><a:t>株式会社瑞穂野</a:t></a:r></a:p><a:p {A}><a:r><a:t>ケミカル 御中</a:t></a:r></a:p>'
    rewrite_zip(src, {drawing: lambda x: x.replace("</txBody>", two + "</txBody>", 1)})
    assert "株式会社瑞穂野" in zipfile.ZipFile(src).read(drawing).decode()
    _check(src, out, ["株式会社", " 御中"])


# 姓と名を別の列に入れる表（「鈴木」「一郎」）・長い名前を下のセルに続けた表（61周目）
@pytest.mark.parametrize("cells", [("B2", "C2"), ("B2", "B3")])
def test_xlsx_value_split_over_adjacent_cells(tmp_path, cells):
    import openpyxl
    name = "鈴木一郎"
    rules = build_literal_rules([(name, "《氏名》")])
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"], ws["C1"] = "No", "姓", "名"
    ws[cells[0]], ws[cells[1]] = "鈴木", "一郎"
    ws["E2"], ws["A5"] = "一郎", "鈴木"  # 隣り合っていない同じ文字は残す
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    process_file(src, out, rules)
    w2 = openpyxl.load_workbook(out).active
    assert w2[cells[0]].value == "《氏名》" and not w2[cells[1]].value, (w2[cells[0]].value, w2[cells[1]].value)
    assert w2["E2"].value == "一郎" and w2["A5"].value == "鈴木"
    assert w2["B1"].value == "姓"


# Word・PowerPoint の表で、姓と名を別の列に入れたもの・下のセルに続けたもの（62周目）
@pytest.mark.parametrize("pos", [((1, 0), (1, 1)), ((1, 1), (2, 1))])
def test_docx_table_adjacent_cells(tmp_path, pos):
    from docx import Document
    rules = build_literal_rules([("鈴木一郎", "《氏名》")])
    d = Document()
    t = d.add_table(rows=3, cols=3)
    t.cell(0, 0).text, t.cell(0, 1).text = "姓", "名"
    t.cell(*pos[0]).text, t.cell(*pos[1]).text = "鈴木", "一郎"
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    process_file(src, out, rules)
    assert ooxml_leaks(out, ["鈴木一郎"]) == {}
    assert audit_file(out.name, out.read_bytes(), ["鈴木一郎"]) == []
    t2 = Document(out).tables[0]
    assert t2.cell(*pos[0]).text == "《氏名》" and t2.cell(*pos[1]).text == ""
    assert t2.cell(0, 0).text == "姓" and t2.cell(0, 1).text == "名"


@pytest.mark.parametrize("pos", [((1, 0), (1, 1)), ((1, 1), (2, 1))])
def test_pptx_table_adjacent_cells(tmp_path, pos):
    from pptx import Presentation
    from pptx.util import Inches
    rules = build_literal_rules([("鈴木一郎", "《氏名》")])
    pr = Presentation()
    s = pr.slides.add_slide(pr.slide_layouts[6])
    t = s.shapes.add_table(3, 3, Inches(1), Inches(1), Inches(6), Inches(2)).table
    t.cell(0, 0).text, t.cell(0, 1).text = "姓", "名"
    t.cell(*pos[0]).text, t.cell(*pos[1]).text = "鈴木", "一郎"
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    pr.save(src)
    process_file(src, out, rules)
    assert ooxml_leaks(out, ["鈴木一郎"]) == {}
    t2 = Presentation(out).slides[0].shapes[0].table
    assert t2.cell(*pos[0]).text == "《氏名》" and t2.cell(*pos[1]).text == ""
    assert t2.cell(0, 0).text == "姓"
