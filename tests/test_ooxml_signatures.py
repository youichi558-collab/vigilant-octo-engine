"""Word・Excel・PowerPoint のデジタル署名（_xmlsignatures/。署名者の証明書に名前・会社名・メールアドレス）（115周目）。
証明書の名前は Base64 の中にさまざまな文字コード（UTF-8・UTF-16 等）で入る。マスクで署名はどのみち無効になるので
取り除いて欠落を知らせる（Excel は保存し直しで黙って消え、Word・PowerPoint は壊れた署名が残っていた）。"""
import base64
import sys
import zipfile
from pathlib import Path

import docx
import openpyxl
import pytest
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])
CERT = base64.b64encode(b"\x30\x82\x02\x00\x1e\x08" + NAME.encode("utf-16-be") + bytes(100)).decode()  # BMPString
SIG = ('<?xml version="1.0" encoding="UTF-8"?><Signature xmlns="http://www.w3.org/2000/09/xmldsig#" '
       'Id="idPackageSignature"><SignedInfo/><SignatureValue>AAAA</SignatureValue><KeyInfo><X509Data>'
       f'<X509Certificate>{CERT}</X509Certificate></X509Data></KeyInfo></Signature>')


def _sign(path):
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["_xmlsignatures/sig1.xml"] = SIG.encode()
    parts["_xmlsignatures/origin.sigs"] = b""
    parts["_xmlsignatures/_rels/origin.sigs.rels"] = (
        b'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/'
        b'2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/package/2006/'
        b'relationships/digital-signature/signature" Target="sig1.xml"/></Relationships>')
    parts["_rels/.rels"] = parts["_rels/.rels"].replace(
        b"</Relationships>", b'<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/package/2006/'
        b'relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>')
    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace(
        b"</Types>", b'<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-'
        b'signature-origin"/><Override PartName="/_xmlsignatures/sig1.xml" ContentType="application/'
        b'vnd.openxmlformats-package.digital-signature-xmlsignature+xml"/></Types>')
    with zipfile.ZipFile(path, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    return path


def _docx(path):
    d = docx.Document()
    d.add_paragraph("本文")
    d.save(path)
    return _sign(path)


def _xlsx(path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "本文"
    wb.save(path)
    return _sign(path)


def _pptx(path):
    Presentation().save(path)
    return _sign(path)


@pytest.mark.parametrize("make,ext", [(_docx, "docx"), (_xlsx, "xlsx"), (_pptx, "pptx")])
def test_digital_signature_is_removed_and_reported(tmp_path, make, ext):
    src = make(tmp_path / f"in.{ext}")
    out = tmp_path / f"out.{ext}"
    warnings = process_file(src, out, RULES)
    assert any("デジタル署名" in w and "欠落" in w for w in warnings), warnings
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        assert not [n for n in names if "_xmlsignatures" in n]
        assert b"digital-signature" not in z.read("_rels/.rels")
        assert b"_xmlsignatures" not in z.read("[Content_Types].xml")
    assert not ooxml_leaks(out, [NAME])
    assert audit_file(f"out.{ext}", out.read_bytes(), [NAME]) == []
