"""中身を調べられない部品（46周目）。

ActiveX コントロール（Word のフォームの入力欄等。既定の文字が入る）・マクロ（ソースは圧縮されている）・
種類の分からないバイナリは、XML でも画像でもないので掃除にも検査にもかからず、そのまま残っていた。
中身を空にして知らせる（埋め込みオブジェクトと同じ扱い）。画像・フォント・動画は対象外。
"""
import zipfile

import pytest

from app import build_literal_rules
from builders import make_docx, make_pptx, png_bytes
from conftest import COMPANY, PERSON, SECRETS
from leak_check import ooxml_leaks
from mask_tool import process_file

SEC = {"company": COMPANY, "person": PERSON, "phone": SECRETS[2], "equip": SECRETS[3]}
RULES = build_literal_rules([(s, "《マスク》") for s in SECRETS])
PAY = (PERSON + " " + COMPANY).encode("utf-16-le")
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"


def _add(path, owner_rels, target, part, rtype, ctype, data=PAY):
    with zipfile.ZipFile(path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items:
            if n == "[Content_Types].xml":
                d = d.replace(b"</Types>", f'<Override PartName="/{part}" ContentType="{ctype}"/></Types>'.encode())
            if n == owner_rels:
                d = d.replace(b"</Relationships>",
                              f'<Relationship Id="rIdX9" Type="{rtype}" Target="{target}"/></Relationships>'.encode())
            z.writestr(n, d)
        z.writestr(part, data)


CASES = [
    ("docx", make_docx, "word/_rels/document.xml.rels", "activeX/activeX1.bin", "word/activeX/activeX1.bin",
     R + "control", "application/vnd.ms-office.activeX", "ActiveX"),
    ("pptx", make_pptx, "ppt/slides/_rels/slide1.xml.rels", "../activeX/activeX1.bin", "ppt/activeX/activeX1.bin",
     R + "control", "application/vnd.ms-office.activeX", "ActiveX"),
    ("docx", make_docx, "word/_rels/document.xml.rels", "vbaProject.bin", "word/vbaProject.bin",
     "http://schemas.microsoft.com/office/2006/relationships/vbaProject", "application/vnd.ms-office.vbaProject", "マクロ"),
    ("docx", make_docx, "_rels/.rels", "custom/x.bin", "custom/x.bin", "http://example.com/rel",
     "application/octet-stream", "種類の分からない"),
]


@pytest.mark.parametrize("kind,make,rels,target,part,rtype,ctype,label", CASES)
def test_opaque_part_emptied(tmp_path, kind, make, rels, target, part, rtype, ctype, label):
    src, out = tmp_path / f"in.{kind}", tmp_path / f"out.{kind}"
    make(src, SEC)
    _add(src, rels, target, part, rtype, ctype)
    assert any(part in k for k in ooxml_leaks(src, SECRETS)), "前提: 部品に値が入っている"
    warnings = process_file(src, out, RULES)
    assert not ooxml_leaks(out, SECRETS)
    assert any("空にしました" in w and part in w and label in w for w in warnings), warnings


def test_images_not_emptied(tmp_path):
    """画像（種類の分かるもの）は空にしない"""
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    make_docx(src, SEC)
    _add(src, "word/_rels/document.xml.rels", "media/extra.png", "word/media/extra.png", R + "image",
         "image/png", png_bytes())
    warnings = process_file(src, out, RULES)
    assert not any("空にしました" in w and "extra.png" in w for w in warnings), warnings
    with zipfile.ZipFile(out) as z:
        assert z.read("word/media/extra.png")[:4] == b"\x89PNG"
