"""ユーザー定義のデータ（customXml/item1.xml。SharePoint の列の値＝担当者のメールアドレス、
コンテンツコントロールの連動先の値）に入った電話番号・メールアドレス（書式パターン）（111周目）。
全パートの掃除は値そのものしか消さないため残り、マスク後検査も見ていなかった。"""
import sys
import zipfile
from pathlib import Path

import docx
import pytest
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
MAIL, PHONE = "suzuki@example.co.jp", "090-8765-4321"
ITEM = ('<?xml version="1.0" encoding="utf-8"?><p:properties '
        'xmlns:p="http://schemas.microsoft.com/office/2006/metadata/properties"><documentManagement><Owner><UserInfo>'
        f'<DisplayName>担当</DisplayName><AccountId>i:0#.f|membership|{MAIL}</AccountId></UserInfo></Owner>'
        f'<Contact tel="{PHONE}"/></documentManagement></p:properties>')


def _add_item(path):
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    parts["customXml/item1.xml"] = ITEM.encode("utf-8")
    with zipfile.ZipFile(path, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    return path


def _docx(path):
    d = docx.Document()
    d.add_paragraph("本文")
    d.save(path)
    return _add_item(path)


def _pptx(path):
    Presentation().save(path)
    return _add_item(path)


@pytest.mark.parametrize("make,ext", [(_docx, "docx"), (_pptx, "pptx")])
def test_patterns_in_custom_data_are_masked(tmp_path, make, ext):
    src = make(tmp_path / f"in.{ext}")
    found = [h["location"] for h in audit_file(f"in.{ext}", src.read_bytes(), [], RULES)]
    assert any(f.startswith("ユーザー定義のデータ") for f in found), found
    out = tmp_path / f"out.{ext}"
    process_file(src, out, RULES)
    with zipfile.ZipFile(out) as z:
        left = [n for n in z.namelist() for v in (MAIL, PHONE) if v in z.read(n).decode("utf-8", "ignore")]
    assert not left
    assert audit_file(f"out.{ext}", out.read_bytes(), [], RULES) == []
