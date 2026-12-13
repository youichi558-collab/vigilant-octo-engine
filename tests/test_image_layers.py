"""画像に付いた「編集前の元画像」（47周目）。

Office で画像にアート効果・背景の削除・色の変更などをかけると、表示用の画像（効果をかけた結果）とは別に、
やり直し用の元画像を HD Photo（*.wdp）で持つ（a14:imgProps / a14:imgLayer）。背景の削除で消したつもりの
部分や、黒塗りする前の画像がそのまま入っている。表示は表示用の画像なので、元画像と参照を取り除く
（見た目は変わらない。効果の編集はやり直せなくなる）。
"""
import io
import zipfile

import docx
import pytest
from docx.shared import Cm

from app import build_literal_rules
from builders import png_bytes
from conftest import COMPANY, PERSON, SECRETS
from leak_check import ooxml_leaks
from mask_tool import process_file

RULES = build_literal_rules([(s, "《マスク》") for s in SECRETS])
WDP = b"II\xbc\x01" + b"\x00" * 28 + (PERSON + COMPANY).encode("utf-16-le")
EXT = ('<a:extLst><a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps '
       'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><a14:imgLayer r:embed="rIdWdp1">'
       '<a14:imgEffect><a14:artisticBlur/></a14:imgEffect></a14:imgLayer></a14:imgProps></a:ext></a:extLst>')


def _make(path):
    d = docx.Document()
    d.add_paragraph("本文")
    d.add_picture(io.BytesIO(png_bytes()), width=Cm(4))
    d.save(path)
    with zipfile.ZipFile(path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in items:
            if n == "word/document.xml":
                text = data.decode("utf-8")
                i = text.index("<a:blip ")
                j = text.index("/>", i)
                text = text[:j] + ">" + EXT + "</a:blip>" + text[j + 2:]
                data = text.encode("utf-8")
            elif n == "word/_rels/document.xml.rels":
                data = data.replace(b"</Relationships>", b'<Relationship Id="rIdWdp1" Type="http://schemas.microsoft.com/'
                                    b'office/2007/relationships/hdphoto" Target="media/hdphoto1.wdp"/></Relationships>')
            elif n == "[Content_Types].xml":
                data = data.replace(b"</Types>", b'<Default Extension="wdp" ContentType="image/vnd.ms-photo"/></Types>')
            z.writestr(n, data)
        z.writestr("word/media/hdphoto1.wdp", WDP)
    return path


def test_original_image_layer_removed(tmp_path):
    src, out = _make(tmp_path / "in.docx"), tmp_path / "out.docx"
    assert ooxml_leaks(src, [PERSON]), "前提: 元画像に値が入っている"
    warnings = process_file(src, out, RULES)
    assert not ooxml_leaks(out, [PERSON])
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        assert not any(n.endswith(".wdp") for n in names), names
        doc_xml = z.read("word/document.xml").decode("utf-8")
        assert "imgLayer" not in doc_xml and "<a:blip" in doc_xml
        assert b"hdphoto" not in z.read("word/_rels/document.xml.rels")
        assert any(n.endswith(".png") for n in names), "表示用の画像は残す"
    assert any("編集前の元画像" in w and "取り除きました" in w for w in warnings), warnings
    docx.Document(out)
