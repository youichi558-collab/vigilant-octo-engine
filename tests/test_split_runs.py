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


# ---------- 29周目: 段落ごと囲むコンテンツコントロール・数式・用語集 ----------
# 段落を丸ごと囲むコンテンツコントロール（申請書・帳票のひな形の入力欄でよく使う）と数式の中で
# 値が書式の切れ目で分かれていると残った（python-docx の段落一覧に出てこないため）

def _r(t):
    return f'<w:r><w:t xml:space="preserve">{t}</w:t></w:r>'


_MATH = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'
_DOCX_CASES = {
    "段落を囲むコンテンツコントロール":
        f'<w:sdt><w:sdtPr/><w:sdtContent><w:p>{_r("瑞穂")}{_r("野ケミカル")}</w:p></w:sdtContent></w:sdt>',
    "表を囲むコンテンツコントロール":
        f'<w:sdt><w:sdtPr/><w:sdtContent><w:tbl><w:tr><w:tc><w:p>{_r("瑞穂")}{_r("野ケミカル")}</w:p>'
        '</w:tc></w:tr></w:tbl></w:sdtContent></w:sdt>',
    "数式": f'<w:p><m:oMath {_MATH}><m:r><m:t>瑞穂</m:t></m:r><m:r><m:t>野ケミカル</m:t></m:r></m:oMath></w:p>',
    "数式と本文": f'<w:p>{_r("瑞穂")}<m:oMath {_MATH}><m:r><m:t>野ケミカル</m:t></m:r></m:oMath></w:p>',
}


@pytest.mark.parametrize("case", list(_DOCX_CASES))
def test_docx_split_in_block_containers(tmp_path, case):
    import docx
    from builders import rewrite_zip
    from mask_tool import audit_file
    src = tmp_path / "a.docx"
    d = docx.Document()
    d.add_paragraph("hello")
    d.save(src)
    rewrite_zip(src, {"word/document.xml": lambda x: x.replace("<w:body>", "<w:body>" + _DOCX_CASES[case], 1)})
    assert ooxml_leaks(src, [SECRET])
    out = tmp_path / "out.docx"
    mask_docx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])
    assert audit_file("out.docx", out.read_bytes(), [SECRET]) == []
    assert "hello" in [p.text for p in docx.Document(out).paragraphs]


def test_docx_split_in_glossary(tmp_path):
    """用語集（定型句・クイックパーツ。word/glossary/document.xml）の中で分かれた値"""
    import docx
    from builders import rewrite_zip
    src = tmp_path / "a.docx"
    d = docx.Document()
    d.add_paragraph("hello")
    d.save(src)
    glossary = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<w:glossaryDocument xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
                f'<w:docParts><w:docPart><w:docPartPr><w:name w:val="x"/></w:docPartPr><w:docPartBody><w:p>{_r("瑞穂")}{_r("野ケミカル")}</w:p>'
                '</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>')
    rel = ('<Relationship Id="rIdG" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument" '
           'Target="glossary/document.xml"/></Relationships>')
    ct = ('<Override PartName="/word/glossary/document.xml" '
          'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.glossary+xml"/></Types>')
    rewrite_zip(src, {"word/_rels/document.xml.rels": lambda x: x.replace("</Relationships>", rel),
                      "[Content_Types].xml": lambda x: x.replace("</Types>", ct)},
                add={"word/glossary/document.xml": glossary})
    assert ooxml_leaks(src, [SECRET])
    out = tmp_path / "out.docx"
    mask_docx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])


# ---------- 30周目: Excel・Word のグラフ・図形の文字 ----------
# グラフの見出し・図形（テキストボックス）の文字は DrawingML の段落（a:p）にあり、PowerPoint と
# 同じように書式の切れ目で分かれる。Excel・Word では段落として照合しておらず、分かれた値が残った

_A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
_SPLIT_A = '<a:r><a:t>瑞穂</a:t></a:r><a:r><a:rPr b="1"/><a:t>野ケミカル</a:t></a:r>'


def _xlsx_with_chart(path):
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in [["a", 1], ["b", 2]]:
        ws.append(r)
    ch = BarChart()
    ch.title = "TITLEX"
    ch.add_data(Reference(ws, min_col=2, min_row=1, max_row=2))
    ws.add_chart(ch, "D2")
    wb.save(path)
    return path


def test_xlsx_chart_title_split(tmp_path):
    import zipfile
    from builders import rewrite_zip
    src = _xlsx_with_chart(tmp_path / "a.xlsx")
    chart = [n for n in zipfile.ZipFile(src).namelist() if "charts/chart" in n][0]
    rewrite_zip(src, {chart: lambda x: re.sub(r"<a:r>(<a:rPr[^>]*/>)?<a:t>TITLEX</a:t></a:r>", _SPLIT_A, x)})
    assert ooxml_leaks(src, [SECRET])
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])


def test_xlsx_textbox_split(tmp_path):
    import zipfile
    from builders import rewrite_zip
    src = _xlsx_with_chart(tmp_path / "a.xlsx")
    drawing = [n for n in zipfile.ZipFile(src).namelist() if n.startswith("xl/drawings/drawing")][0]
    sp = ('<twoCellAnchor><from><col>1</col><colOff>0</colOff><row>10</row><rowOff>0</rowOff></from>'
          '<to><col>4</col><colOff>0</colOff><row>13</row><rowOff>0</rowOff></to>'
          '<sp macro="" textlink=""><nvSpPr><cNvPr id="9" name="TB"/><cNvSpPr txBox="1"/></nvSpPr><spPr/>'
          f'<txBody><a:bodyPr {_A}/><a:p {_A}>{_SPLIT_A}</a:p></txBody></sp><clientData/></twoCellAnchor>')
    rewrite_zip(src, {drawing: lambda x: x.replace("</wsDr>", sp + "</wsDr>")})
    assert ooxml_leaks(src, [SECRET])
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])


def test_docx_chart_title_split(tmp_path):
    """Word に入れたグラフ（word/charts/）の見出し"""
    import docx
    from builders import rewrite_zip
    src = tmp_path / "a.docx"
    d = docx.Document()
    d.add_paragraph("hello")
    d.save(src)
    chart = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
             f'{_A}><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p>{_SPLIT_A}</a:p></c:rich></c:tx></c:title>'
             '<c:plotArea><c:layout/></c:plotArea></c:chart></c:chartSpace>')
    rel = ('<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" '
           'Target="charts/chart1.xml"/></Relationships>')
    ct = ('<Override PartName="/word/charts/chart1.xml" '
          'ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>')
    rewrite_zip(src, {"word/_rels/document.xml.rels": lambda x: x.replace("</Relationships>", rel),
                      "[Content_Types].xml": lambda x: x.replace("</Types>", ct)},
                add={"word/charts/chart1.xml": chart})
    assert ooxml_leaks(src, [SECRET])
    out = tmp_path / "out.docx"
    mask_docx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])


def test_pptx_math_split(tmp_path):
    """PowerPoint の数式（a14:m の中の m:t）で分かれた値（31周目）"""
    from pptx import Presentation
    from pptx.util import Inches
    from builders import rewrite_zip
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_textbox(Inches(1), Inches(1), Inches(4), Inches(1)).text_frame.text = "MATHHERE"
    src = tmp_path / "a.pptx"
    prs.save(src)
    m = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
         '<mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14"><a14:m>'
         '<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:oMath>'
         '<m:r><m:t>瑞穂</m:t></m:r><m:r><m:t>野ケミカル</m:t></m:r></m:oMath></m:oMathPara></a14:m></mc:Choice>'
         '<mc:Fallback><a:r><a:t>x</a:t></a:r></mc:Fallback></mc:AlternateContent>')
    rewrite_zip(src, {"ppt/slides/slide1.xml":
                      lambda x: re.sub(r"<a:r>(?:<a:rPr[^>]*/>)?<a:t>MATHHERE</a:t></a:r>", m, x)})
    assert ooxml_leaks(src, [SECRET])
    out = tmp_path / "out.pptx"
    mask_pptx(src, out, RULES)
    assert not ooxml_leaks(out, [SECRET])
