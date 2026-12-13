"""Officeファイルの中に Base64 の形で入った値（文書プロパティの vt:blob、図形の予備データ o:gfxdata 等）。
文字の掃除・検査にかからず残っていた（80周目）。"""
import base64
import io
import zipfile

import docx
import pytest

from app import build_literal_rules
from builders import rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import audit_file, process_file

VALUE = "鈴木一郎"
RULES = build_literal_rules([(VALUE, "《マスク》")])
CT = ('<Override PartName="/docProps/custom.xml" '
      'ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>')
REL = ('<Relationship Id="rIdC" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
       'custom-properties" Target="docProps/custom.xml"/>')


def _custom(inner):
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="2" name="x">{inner}</property>'
            '</Properties>')


def _b64(data: bytes, wrap=False):
    t = base64.b64encode(data).decode()
    return "\n".join(t[i:i + 16] for i in range(0, len(t), 16)) if wrap else t


def _doc_with_custom(path, inner):
    d = docx.Document()
    d.add_paragraph("本文")
    d.save(path)
    rewrite_zip(path, {"[Content_Types].xml": lambda x: x.replace("</Types>", CT + "</Types>"),
                       "_rels/.rels": lambda x: x.replace("</Relationships>", REL + "</Relationships>")},
                add={"docProps/custom.xml": _custom(inner)})


def _zip_with(text, compress=zipfile.ZIP_STORED):
    b = io.BytesIO()
    with zipfile.ZipFile(b, "w", compress) as z:
        z.writestr("drs/shapexml.xml", f"<a:t xmlns:a='x'>{text}</a:t>")
    return b.getvalue()


CASES = {
    "utf16": lambda: "<vt:blob>" + _b64(VALUE.encode("utf-16-le") + bytes(2)) + "</vt:blob>",
    "utf8_wrapped": lambda: f"<vt:blob>{_b64(('担当: ' + VALUE).encode(), wrap=True)}</vt:blob>",
    "cp932": lambda: f"<vt:oblob>{_b64(('担当' + VALUE).encode('cp932'))}</vt:oblob>",
    "zip": lambda: f"<vt:blob>{_b64(_zip_with(VALUE))}</vt:blob>",
}


@pytest.mark.parametrize("case", CASES)
def test_base64_value_masked(tmp_path, case):
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    _doc_with_custom(src, CASES[case]())
    assert audit_file(src.name, src.read_bytes(), [VALUE]), "検査が残りを見つけられない"
    process_file(src, out, RULES)
    custom = zipfile.ZipFile(out).read("docProps/custom.xml").decode()
    for m in __import__("re").findall(r"<vt:o?blob>([^<]*)<", custom):
        raw = base64.b64decode(m.replace("\n", "")) if m.strip() else b""
        for form in (VALUE.encode(), VALUE.encode("utf-16-le"), VALUE.encode("cp932")):
            assert form not in raw
    assert not ooxml_leaks(out, [VALUE])
    assert not audit_file(out.name, out.read_bytes(), [VALUE])


def test_text_blob_rewritten_not_removed(tmp_path):
    """文字として読める値は、取り除かずにマスクした文字で書き直す"""
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    _doc_with_custom(src, CASES["utf16"]())
    process_file(src, out, RULES)
    custom = zipfile.ZipFile(out).read("docProps/custom.xml").decode()
    blob = __import__("re").search(r"<vt:blob>([^<]+)<", custom).group(1)
    assert base64.b64decode(blob).decode("utf-16-le").rstrip("\0") == "《マスク》"


def test_vml_gfxdata_with_value_removed(tmp_path):
    """図形の予備データ（o:gfxdata。DrawingML の図形を ZIP にして Base64 で持つ）"""
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d = docx.Document()
    d.add_paragraph("本文")
    d.save(src)
    gfx = _b64(_zip_with(VALUE), wrap=True).replace("\n", "&#xA;")
    shape = ('<w:p><w:r><w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" '
             'xmlns:o="urn:schemas-microsoft-com:office:office" style="width:10pt;height:10pt" '
             f'o:gfxdata="{gfx}"/></w:pict></w:r></w:p>')
    rewrite_zip(src, {"word/document.xml": lambda x: x.replace("<w:sectPr", shape + "<w:sectPr", 1)})
    assert audit_file(src.name, src.read_bytes(), [VALUE])
    process_file(src, out, RULES)
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    assert 'gfxdata=""' in xml
    assert not audit_file(out.name, out.read_bytes(), [VALUE])


@pytest.mark.parametrize("case", CASES)
def test_leak_check_sees_base64_values(tmp_path, case):
    """独立した残存チェックも Base64 の値を見つけられる（マスクを通さずに確かめる）"""
    src = tmp_path / "in.docx"
    _doc_with_custom(src, CASES[case]())
    assert ooxml_leaks(src, [VALUE])


def test_base64_zip_after_header(tmp_path):
    """前に見出しの付いた ZIP（Power Query の DataMashup と同じ作り: 版4バイト＋長さ4バイト＋ZIP＋後ろの情報）"""
    import struct
    pkg = _zip_with(VALUE * 20, zipfile.ZIP_DEFLATED)  # 圧縮されていて、そのままでは読めない
    blob = struct.pack("<II", 0, len(pkg)) + pkg + bytes(12)
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    _doc_with_custom(src, f"<vt:blob>{_b64(blob)}</vt:blob>")
    assert ooxml_leaks(src, [VALUE]) and audit_file(src.name, src.read_bytes(), [VALUE])
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
    assert not audit_file(out.name, out.read_bytes(), [VALUE])
