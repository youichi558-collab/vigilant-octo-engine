"""プリンターの設定（printerSettings*.bin）に入った値（45周目）。

PowerPoint・Word は印刷の設定（DEVMODE）をそのまま保存することがあり、プリンター名
（\\\\サーバー名\\部署・人の名前のプリンター 等）が UTF-16 で入る。中身はバイナリで、
XML の掃除にはかからず残っていた。中身はマスクできないので部品ごと取り除く
（印刷の設定が既定に戻るだけで、本文には影響しない）。
"""
import zipfile

import pytest

from builders import make_docx, make_pptx
from conftest import COMPANY, PERSON, SECRETS
from leak_check import ooxml_leaks
from app import build_literal_rules
from mask_tool import process_file

SEC = {"company": COMPANY, "person": PERSON, "phone": SECRETS[2], "equip": SECRETS[3]}
RULES = build_literal_rules([(s, "《マスク》") for s in SECRETS])
PAYLOAD = ("\\\\SRV01\\" + PERSON + "のプリンタ").encode("utf-16-le") + b"\0" * 64


def _put_printer_settings(path, root, owner_rels):
    """printerSettings1.bin を入れ、owner_rels から関連付ける（無ければ足す）"""
    name = f"{root}/printerSettings/printerSettings1.bin"
    with zipfile.ZipFile(path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    names = [n for n, _ in items]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items:
            if n == name:
                d = PAYLOAD
            elif n == "[Content_Types].xml" and b'Extension="bin"' not in d:
                d = d.replace(b"<Default ", b'<Default Extension="bin" ContentType='
                              b'"application/vnd.openxmlformats-officedocument.wordprocessingml.printerSettings"/><Default ', 1)
            elif n == owner_rels and name not in names:
                d = d.replace(b"</Relationships>", b'<Relationship Id="rIdPrn1" Type="http://schemas.openxmlformats.org/'
                              b'officeDocument/2006/relationships/printerSettings" Target="printerSettings/'
                              b'printerSettings1.bin"/></Relationships>')
            z.writestr(n, d)
        if name not in names:
            z.writestr(name, PAYLOAD)


@pytest.mark.parametrize("kind,make,root,rels", [
    ("pptx", make_pptx, "ppt", "ppt/_rels/presentation.xml.rels"),
    ("docx", make_docx, "word", "word/_rels/document.xml.rels"),
])
def test_printer_settings_removed(tmp_path, kind, make, root, rels):
    src, out = tmp_path / f"in.{kind}", tmp_path / f"out.{kind}"
    make(src, SEC)
    _put_printer_settings(src, root, rels)
    assert ooxml_leaks(src, [PERSON]), "前提: プリンターの設定に値が入っている"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [PERSON])
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        assert not any("printerSettings" in n for n in names), names
        # 関連付けも残っていない（無い部品を指すとファイルが壊れる）
        for n in names:
            if n.endswith(".rels"):
                assert b"printerSettings" not in z.read(n), n
