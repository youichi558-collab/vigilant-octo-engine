"""Word の隠し文字（書式の「隠し文字」）と、黒い蛍光ペン・黒い網掛けで塗っただけの文字（72周目）。

隠し文字は画面・印刷に出ないので、見て確認する人は気づかず、マスクする値として入力しない。
黒い蛍光ペンで「黒塗り」したつもりの文字は、見た目は黒い帯でも文字は残り、コピーで読める。
利用者の決定（2026-12-13）: どちらも取り除かず、知らせるだけ。値に一致したものは通常どおりマスク。
"""
import zipfile

import pytest

from app import build_literal_rules
from builders import rewrite_zip
from mask_tool import process_file

RULES = build_literal_rules([("unrelated", "《マスク》")])
W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def _doc(tmp_path, runs: str, styles: str = ""):
    from docx import Document
    d = Document()
    d.add_paragraph("PLACE")
    src = tmp_path / "in.docx"
    d.save(src)
    edits = {"word/document.xml": lambda x: x.replace("<w:r><w:t>PLACE</w:t></w:r>", runs)}
    if styles:
        edits["word/styles.xml"] = lambda x: x.replace("</w:styles>", styles + "</w:styles>")
    rewrite_zip(src, edits)
    return src


def _body(out):
    import re
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    return "".join(re.findall(r"<w:t(?: [^>]*)?>([^<]*)</w:t>", xml))


@pytest.mark.parametrize("runs,styles", [
    ('<w:r><w:t xml:space="preserve">見える </w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:t>旧客先 SECRETCO</w:t></w:r>', ""),
    ('<w:r><w:t xml:space="preserve">見える </w:t></w:r><w:r><w:rPr><w:rStyle w:val="Hid"/></w:rPr><w:t>旧客先 SECRETCO</w:t></w:r>',
     '<w:style w:type="character" w:customStyle="1" w:styleId="Hid"><w:name w:val="Hid"/><w:rPr><w:vanish/></w:rPr></w:style>'),
], ids=["direct", "style"])
def test_hidden_text_warned(tmp_path, runs, styles):
    src = _doc(tmp_path, runs, styles)
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, RULES)
    body = _body(out)
    assert "SECRETCO" in body and "見える" in body, body
    assert any("隠し文字" in w for w in warnings), warnings
    out2 = tmp_path / "out2.docx"
    process_file(src, out2, build_literal_rules([("SECRETCO", "《マスク》")]))
    assert "SECRETCO" not in _body(out2)


@pytest.mark.parametrize("rpr", [
    '<w:color w:val="000000"/><w:highlight w:val="black"/>',
    '<w:color w:val="000000"/><w:shd w:val="clear" w:color="auto" w:fill="000000"/>',
])
def test_black_bar_text_warned(tmp_path, rpr):
    src = _doc(tmp_path, f'<w:r><w:t xml:space="preserve">客先: </w:t></w:r><w:r><w:rPr>{rpr}</w:rPr><w:t>SECRETCO 様</w:t></w:r>')
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, RULES)
    body = _body(out)
    assert "SECRETCO 様" in body and "客先: " in body, body
    assert any("黒い蛍光ペン" in w for w in warnings), warnings


def test_visible_highlight_kept(tmp_path):
    # 黄色の蛍光ペン・黒の網掛けに白い文字（読める）はそのまま
    src = _doc(tmp_path, '<w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>注意事項</w:t></w:r>'
                         '<w:r><w:rPr><w:color w:val="FFFFFF"/><w:shd w:val="clear" w:fill="000000"/></w:rPr><w:t>見出し</w:t></w:r>'
                         '<w:r><w:rPr><w:highlight w:val="black"/></w:rPr><w:t>自動の色</w:t></w:r>')
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, RULES)
    assert _body(out) == "注意事項見出し自動の色"
    assert not any("黒い蛍光ペン" in w or "隠し文字" in w for w in warnings), warnings


def test_white_text_warned(tmp_path):
    # 白い文字（白い紙の上で見えない）は知らせる。網掛けの上・表の塗ったセルの白い文字は見えるので知らせない（75周目）
    src = _doc(tmp_path, '<w:r><w:t xml:space="preserve">見える </w:t></w:r>'
                         '<w:r><w:rPr><w:color w:val="FFFFFF"/></w:rPr><w:t>旧客先 SECRETCO</w:t></w:r>')
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, RULES)
    assert any("白い文字" in w for w in warnings), warnings
    src2 = _doc(tmp_path, '<w:r><w:rPr><w:color w:val="FFFFFF"/><w:shd w:val="clear" w:fill="1F4E79"/></w:rPr><w:t>見出し</w:t></w:r>')
    assert not any("白い文字" in w for w in process_file(src2, tmp_path / "o2.docx", RULES))


def test_hidden_picture_warned(tmp_path):
    """隠し文字にした画像（画面・印刷に出ない。画像の中の文字は自動ではマスクされない。90周目）"""
    import re
    import docx
    from PIL import Image
    png = tmp_path / "r.png"
    Image.new("RGB", (20, 10), (200, 0, 0)).save(png)
    d = docx.Document()
    d.add_paragraph("本文")
    d.add_picture(str(png))
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    rewrite_zip(src, {"word/document.xml": lambda x: re.sub(r"<w:r>(<w:drawing>)",
                                                          r"<w:r><w:rPr><w:vanish/></w:rPr>\1", x, count=1)})
    warnings = process_file(src, out, RULES)
    assert any("隠し文字にした画像" in w and "1枚" in w for w in warnings), warnings


def test_visible_picture_not_warned(tmp_path):
    import docx
    from PIL import Image
    png = tmp_path / "r.png"
    Image.new("RGB", (20, 10), (200, 0, 0)).save(png)
    d = docx.Document()
    d.add_picture(str(png))
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    assert not any("隠し文字にした画像" in w for w in process_file(src, out, RULES))
