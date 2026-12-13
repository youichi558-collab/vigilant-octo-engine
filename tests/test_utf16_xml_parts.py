"""UTF-16 で保存された XML の部品（Power Query・アドインが書くユーザー定義の XML 等）。
UTF-8 として読めないので、全パートの掃除もマスク後検査も飛ばしていた（97周目）。"""
import zipfile

import pytest

from builders import make_pptx, make_xlsx
from leak_check import ooxml_leaks
from mask_tool import audit_file, process_file
from test_vector_image_text import RULES, SECRETS, VALUE, _docx_with_picture


def _xml(enc):
    text = f'<?xml version="1.0" encoding="utf-16"?><root a="{VALUE}"><n>{VALUE}</n></root>'
    return {"utf-16": text.encode("utf-16"), "utf-16-le": text.encode("utf-16-le"),
            "utf-16-be": text.encode("utf-16-be")}[enc]


@pytest.mark.parametrize("enc", ["utf-16", "utf-16-le", "utf-16-be"])
@pytest.mark.parametrize("suffix", [".pptx", ".docx"])
def test_utf16_xml_part_masked(tmp_path, suffix, enc):
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    {".docx": _docx_with_picture, ".pptx": make_pptx}[suffix](src, SECRETS)
    with zipfile.ZipFile(src, "a") as z:
        z.writestr("customXml/item7.xml", _xml(enc))
    assert ooxml_leaks(src, [VALUE]) and audit_file(src.name, src.read_bytes(), [VALUE])
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
    assert not audit_file(out.name, out.read_bytes(), [VALUE])
    z = zipfile.ZipFile(out)
    if "customXml/item7.xml" in z.namelist():  # 残すなら、同じ文字コードの XML として読める
        data = z.read("customXml/item7.xml")
        assert data.decode("utf-16" if enc == "utf-16" else enc).lstrip("﻿").startswith("<?xml")


def test_utf16_xml_part_paths_removed(tmp_path):
    """UTF-16 の部品の中のフルパス（ユーザー名）も、値に関係なく取り除く"""
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    make_pptx(src, SECRETS)
    text = '<?xml version="1.0" encoding="utf-16"?><root src="C:\\Users\\suzuki.ichiro\\Desktop\\a.xlsx"/>'
    with zipfile.ZipFile(src, "a") as z:
        z.writestr("customXml/item7.xml", text.encode("utf-16"))
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, ["suzuki.ichiro"])


@pytest.mark.parametrize("enc", ["Shift_JIS", "EUC-JP"])
def test_declared_encoding_xml_part_masked(tmp_path, enc):
    """宣言で別の文字コードを指定した XML の部品（98周目）"""
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    make_pptx(src, SECRETS)
    text = f'<?xml version="1.0" encoding="{enc}"?><root a="{VALUE}"><n>{VALUE}</n></root>'
    with zipfile.ZipFile(src, "a") as z:
        z.writestr("customXml/item7.xml", text.encode("cp932" if enc == "Shift_JIS" else "euc_jp"))
    assert ooxml_leaks(src, [VALUE]) and audit_file(src.name, src.read_bytes(), [VALUE])
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
    assert not audit_file(out.name, out.read_bytes(), [VALUE])
