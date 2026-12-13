"""人が書く文字を持つ属性のうち、106周目の対象から漏れていたもの（122周目）。
電話番号・メールアドレス（書式パターン）が残り、マスク後検査も見ていなかった:
Word のスマートタグの属性値・差し込み印刷の接続先/抽出条件/件名・編集を許可した人、
Excel のシナリオ（名前・作成者・説明・値）、PowerPoint のセクション名・目的別スライドショーの名前。"""
import re
import sys
import zipfile
from pathlib import Path

import docx
import openpyxl
import pytest
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE, MAIL = "090-8765-4321", "suzuki@example.co.jp"
V = f"連絡先 {PHONE} {MAIL}"


def _rewrite(src, dst, part, fn):
    with zipfile.ZipFile(src) as z:
        items = {n: z.read(n) for n in z.namelist()}
    new = fn(items[part].decode("utf-8"))
    assert new != items[part].decode("utf-8")
    items[part] = new.encode("utf-8")
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items.items():
            z.writestr(n, d)


def _docx(tmp_path):
    d = docx.Document()
    d.add_paragraph("担当")
    p = tmp_path / "b.docx"
    d.save(p)
    return p


def _xlsx(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active["B2"] = 5
    p = tmp_path / "b.xlsx"
    wb.save(p)
    return p


def _pptx(tmp_path):
    pr = Presentation()
    pr.slides.add_slide(pr.slide_layouts[1]).shapes.title.text = "x"
    p = tmp_path / "b.pptx"
    pr.save(p)
    return p


def _smarttag(s):
    return s.replace("<w:r><w:t>担当</w:t></w:r>",
                     '<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="PersonName">'
                     f'<w:smartTagPr><w:attr w:name="ProductID" w:val="{V}"/></w:smartTagPr>'
                     '<w:r><w:t>担当</w:t></w:r></w:smartTag>', 1)


def _perm(s):
    return s.replace("<w:r><w:t>担当</w:t></w:r>",
                     f'<w:permStart w:id="1" w:ed="{MAIL}"/><w:r><w:t>担当</w:t></w:r><w:permEnd w:id="1"/>', 1)


def _mailmerge(s):
    return re.sub(r"(<w:settings[^>]*>)", r"\1" + (
        '<w:mailMerge><w:mainDocumentType w:val="email"/><w:dataType w:val="native"/>'
        f'<w:connectString w:val="Provider=x;Data Source=名簿.xlsx;User ID={MAIL}"/>'
        f'<w:query w:val="SELECT * FROM `名簿$` WHERE `電話` = \'{PHONE}\'"/>'
        f'<w:mailSubject w:val="{V}"/></w:mailMerge>'), s, count=1)


def _scenario(s):
    return s.replace("</sheetData>", f'</sheetData><scenarios><scenario name="{PHONE}" count="1" user="{MAIL}" '
                                     f'comment="{V}"><inputCells r="B2" val="{PHONE}"/></scenario></scenarios>')


def _section(s):
    sid = re.search(r'<p:sldId id="(\d+)"', s).group(1)
    return s.replace("</p:presentation>", (
        '<p:extLst><p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}">'
        '<p14:sectionLst xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main">'
        f'<p14:section name="{V}" id="{{00000000-0000-0000-0000-000000000001}}">'
        f'<p14:sldIdLst><p14:sldId id="{sid}"/></p14:sldIdLst></p14:section></p14:sectionLst>'
        '</p:ext></p:extLst></p:presentation>'))


def _custshow(s):
    rid = re.search(r'<p:sldId id="\d+" r:id="(rId\d+)"', s).group(1)
    return s.replace("<p:defaultTextStyle", f'<p:custShowLst><p:custShow name="{V}" id="0"><p:sldLst>'
                                            f'<p:sld r:id="{rid}"/></p:sldLst></p:custShow></p:custShowLst>'
                                            '<p:defaultTextStyle', 1)


CASES = [
    ("smarttag", _docx, "word/document.xml", _smarttag),
    ("permstart", _docx, "word/document.xml", _perm),
    ("mailmerge", _docx, "word/settings.xml", _mailmerge),
    ("scenario", _xlsx, "xl/worksheets/sheet1.xml", _scenario),
    ("section", _pptx, "ppt/presentation.xml", _section),
    ("custshow", _pptx, "ppt/presentation.xml", _custshow),
]


@pytest.mark.parametrize("label,base,part,fn", CASES, ids=[c[0] for c in CASES])
def test_pattern_values_in_attrs_are_masked(tmp_path, label, base, part, fn):
    b = base(tmp_path)
    src = tmp_path / f"in{b.suffix}"
    _rewrite(b, src, part, fn)
    out = tmp_path / f"out{b.suffix}"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [PHONE, MAIL])
    assert audit_file(out.name, out.read_bytes(), [], RULES) == []


@pytest.mark.parametrize("label,base,part,fn", CASES, ids=[c[0] for c in CASES])
def test_audit_finds_pattern_values_in_attrs(tmp_path, label, base, part, fn):
    b = base(tmp_path)
    src = tmp_path / f"in{b.suffix}"
    _rewrite(b, src, part, fn)
    flagged = audit_file(src.name, src.read_bytes(), [], RULES)
    assert any(PHONE in h or MAIL in h for f in flagged for h in f["hits"]), flagged
