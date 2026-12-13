"""並べた2つのテキストボックス・図形に分けて入れた値（128周目）。
「鈴木」「一郎」を別々のテキストボックスにして並べると、画面では「鈴木一郎」と読めるのに残っていた。
PowerPoint はマスク後検査が見つけていたが、Word・Excel は検査も独立検査も見逃していた
（図形の位置の数字が間に入って文字がつながらない）。利用者の決定: 分けて入れた値も両方消す。"""
import zipfile
import sys
from pathlib import Path

import docx
import openpyxl
import pytest
from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])


def _texts(path):
    return [sh.text_frame.text for s in Presentation(path).slides for sh in s.shapes if sh.has_text_frame]


@pytest.mark.parametrize("layout", ["side_by_side", "added_in_reverse", "stacked", "in_group"])
def test_value_split_over_text_boxes_is_masked(tmp_path, layout):
    pr = Presentation()
    slide = pr.slides.add_slide(pr.slide_layouts[6])
    target = slide.shapes.add_group_shape().shapes if layout == "in_group" else slide.shapes
    boxes = {"side_by_side": [(1, 1, "鈴木"), (1.6, 1, "一郎")],
             "added_in_reverse": [(1.6, 1, "一郎"), (1, 1, "鈴木")],
             "stacked": [(1, 1, "鈴木"), (1, 1.4, "一郎")],
             "in_group": [(1, 1, "鈴木"), (1.6, 1, "一郎")]}[layout]
    for x, y, t in boxes:
        target.add_textbox(Inches(x), Inches(y), Inches(0.6), Inches(0.4)).text_frame.text = t
    other = slide.shapes.add_textbox(Inches(1), Inches(3), Inches(3), Inches(0.4))
    other.text_frame.text = "仕様書 第3版"
    src = tmp_path / "in.pptx"
    pr.save(src)
    out = tmp_path / "out.pptx"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [NAME])
    assert audit_file(out.name, out.read_bytes(), [NAME]) == []
    texts = "".join(_texts(out))
    assert "鈴木" not in texts and "一郎" not in texts and "仕様書 第3版" in texts


WPS = 'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
def _tbox(i, x, t):
    return (f'<w:r><w:drawing><wp:anchor {WPS} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
            f'<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>{x}</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>'
            f'<wp:extent cx="500000" cy="300000"/><wp:wrapNone/><wp:docPr id="{i}" name="tb{i}"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            f'<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500000" cy="300000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>'
            f'<wps:txbx><w:txbxContent><w:p><w:r><w:t>{t}</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>')


@pytest.mark.parametrize("order", [("鈴木", "一郎"), ("一郎", "鈴木")])
def test_value_split_over_word_text_boxes_is_masked(tmp_path, order):
    d = docx.Document()
    d.add_paragraph("担当")
    b = tmp_path / "b.docx"
    d.save(b)
    with zipfile.ZipFile(b) as z:
        p = {n: z.read(n) for n in z.namelist()}
    x0, x1 = (0, 500000) if order[0] == "鈴木" else (500000, 0)
    p["word/document.xml"] = p["word/document.xml"].decode().replace(
        "<w:r><w:t>担当</w:t></w:r>", "<w:r><w:t>担当</w:t></w:r>" + _tbox(10, x0, order[0]) + _tbox(11, x1, order[1]),
        1).encode()
    src = tmp_path / "in.docx"
    with zipfile.ZipFile(src, "w") as z:
        for n, data in p.items():
            z.writestr(n, data)
    if order[0] == "鈴木":  # 独立検査は位置を見ないので、ファイルの中の順が逆のものは見つけられない
        assert ooxml_leaks(src, [NAME])
    assert audit_file(src.name, src.read_bytes(), [NAME])
    out = tmp_path / "out.docx"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [NAME])
    assert audit_file(out.name, out.read_bytes(), [NAME]) == []
    with zipfile.ZipFile(out) as z:
        body = z.read("word/document.xml").decode()
    assert "鈴木" not in body and "一郎" not in body


def _xsp(i, col, t):
    return (f'<xdr:twoCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{col+1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>'
            f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{i}" name="tb{i}"/><xdr:cNvSpPr txBox="1"/></xdr:nvSpPr><xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>'
            f'<xdr:txBody><a:bodyPr/><a:p><a:r><a:t>{t}</a:t></a:r></a:p></xdr:txBody></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>')


def test_value_split_over_excel_shapes_is_masked(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    b = tmp_path / "b.xlsx"
    wb.save(b)
    with zipfile.ZipFile(b) as z:
        p = {n: z.read(n) for n in z.namelist()}
    p["xl/drawings/drawing1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><xdr:wsDr '
        'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        + _xsp(2, 1, "鈴木") + _xsp(3, 2, "一郎") + '</xdr:wsDr>').encode()
    p["xl/worksheets/_rels/sheet1.xml.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships '
        b'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdD" '
        b'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
        b'Target="../drawings/drawing1.xml"/></Relationships>')
    p["xl/worksheets/sheet1.xml"] = p["xl/worksheets/sheet1.xml"].replace(b"</worksheet>", (
        b'<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdD"/>'
        b'</worksheet>'))
    p["[Content_Types].xml"] = p["[Content_Types].xml"].replace(b"</Types>", (
        b'<Override PartName="/xl/drawings/drawing1.xml" '
        b'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>'))
    src = tmp_path / "in.xlsx"
    with zipfile.ZipFile(src, "w") as z:
        for n, data in p.items():
            z.writestr(n, data)
    assert ooxml_leaks(src, [NAME])
    assert audit_file(src.name, src.read_bytes(), [NAME])
    out = tmp_path / "out.xlsx"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [NAME])
    assert audit_file(out.name, out.read_bytes(), [NAME]) == []
