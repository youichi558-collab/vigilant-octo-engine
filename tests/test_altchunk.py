"""Word: 別形式の取り込み（altChunk）。

システムが出力した文書などは、HTML・RTF をそのまま文書の部品として持ち、Wordで開くと
本文として表示される。XMLではないので、全パートの掃除・マスク後検査にかからず残っていた。
"""
import zipfile

import docx
import pytest

from app import build_literal_rules
from builders import rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import audit_file, process_file

VALUE = "瑞穂野ケミカル"


def _make(path, part, body, ctype):
    d = docx.Document()
    d.add_paragraph("本文")
    d.save(path)
    ext = part.rsplit(".", 1)[-1]
    rewrite_zip(path, {
        "[Content_Types].xml": lambda x: x.replace(
            "</Types>", f'<Default Extension="{ext}" ContentType="{ctype}"/></Types>'),
        "word/_rels/document.xml.rels": lambda x: x.replace(
            "</Relationships>", '<Relationship Id="rIdA" Type="http://schemas.openxmlformats.org/'
            f'officeDocument/2006/relationships/aFChunk" Target="{part}"/></Relationships>'),
        "word/document.xml": lambda x: x.replace(
            "<w:sectPr", '<w:altChunk xmlns:r="http://schemas.openxmlformats.org/officeDocument/'
            '2006/relationships" r:id="rIdA"/><w:sectPr', 1)},
        add={f"word/{part}": body})
    return path


@pytest.mark.parametrize("body", [
    '<html><body><p>納入先: 瑞穂野ケミカル 御中</p></body></html>',
    '<html><body><p>納入先: 瑞穂野<b>ケミカル</b> 御中</p></body></html>',
    '<html><body><p>納入先: &#29790;&#31298;&#37326;ケミカル 御中</p></body></html>',
])
def test_html_import_masked(tmp_path, body):
    src = _make(tmp_path / "in.docx", "afchunk.html", body, "text/html")
    assert audit_file("in.docx", src.read_bytes(), [VALUE]), "マスク後検査が取り込み部分を読んでいない"
    out = tmp_path / "out.docx"
    process_file(src, out, build_literal_rules([(VALUE, "《マスク》")]))
    assert ooxml_leaks(out, [VALUE]) == {}
    assert audit_file("out.docx", out.read_bytes(), [VALUE]) == []
    html = zipfile.ZipFile(out).read("word/afchunk.html").decode("utf-8")
    assert "《マスク》" in html and "御中" in html
    docx.Document(out)


def test_rtf_import_removed_with_warning(tmp_path):
    body = r"{\rtf1\ansi {\f0 MIZUHONO KAGAKU ⥹0?ㄩ8?}}"
    src = _make(tmp_path / "in.docx", "afchunk.rtf", body, "application/rtf")
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, build_literal_rules([("MIZUHONO", "《マスク》")]))
    assert ooxml_leaks(out, ["MIZUHONO", "29790"]) == {}
    assert any("RTF" in w and "取り除きました" in w for w in warnings), warnings
    docx.Document(out)
