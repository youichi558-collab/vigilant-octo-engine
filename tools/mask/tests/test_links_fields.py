"""リンク先・フィールドコード・PowerPointのコメント本文と、書式パターン（電話番号・メール等）。

値として入力した文字は最後の全パート掃除で消えるが、書式パターンはその掃除には使わない
（日付・IDに誤一致して壊すため）。そのため「場所を知っている所」で個別にパターンを
適用しないと、自動パターンONでもリンク先の mailto: や HYPERLINK フィールドのメールアドレス、
コメントの電話番号が残る（実ファイル風サンプル samples/ で見つかった）。
"""
import zipfile

import pytest

from builders import make_docx, make_pptx, make_xlsx, rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import audit_file, process_file

MAIL = "kirishima@mizuhono.example"
TEL = "0299-12-3456"
HYPERLINK_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
SECRET_MAP = {"company": "瑞穂野ケミカル株式会社", "person": "霧島遥人", "phone": "06-0000-0000",
              "equip": "MZ-L3-0425"}


@pytest.fixture
def pattern_rules():
    """画面で自動パターンを全部ONにしたときのルール（値の入力なし）"""
    from app import CONFIG_PATH, build_pattern_rules, parse_config
    config = parse_config(CONFIG_PATH)
    form = {f"pat_{i}": "on" for i in range(len(config["pattern_rules"]))}
    return build_pattern_rules(form, config["pattern_rules"])


def _docx_with_links(tmp_path):
    path = make_docx(tmp_path / "in.docx", SECRET_MAP)
    body = (
        '<w:p xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<w:hyperlink r:id="rIdMail"><w:r><w:t>メールで連絡</w:t></w:r></w:hyperlink>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        # フィールドコードが複数のrunに分かれている（Wordでよく起きる）
        '<w:r><w:instrText xml:space="preserve"> HYPERLINK "mailto:kirishima@</w:instrText></w:r>'
        '<w:r><w:instrText xml:space="preserve">mizuhono.example" </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>窓口</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        f'<w:fldSimple w:instr=" HYPERLINK &quot;tel:{TEL}&quot; "><w:r><w:t>電話</w:t></w:r></w:fldSimple></w:p>')
    rewrite_zip(path, {
        "word/document.xml": lambda x: x.replace("<w:sectPr", body + "<w:sectPr", 1),
        "word/_rels/document.xml.rels": lambda x: x.replace(
            "</Relationships>",
            f'<Relationship Id="rIdMail" Type="{HYPERLINK_REL}" Target="mailto:{MAIL}?subject=x" '
            'TargetMode="External"/></Relationships>'),
    })
    return path


def test_docx_link_target_and_field_code_patterns(tmp_path, pattern_rules):
    src = _docx_with_links(tmp_path)
    assert ooxml_leaks(src, [MAIL, TEL])  # 前提
    out = tmp_path / "out.docx"
    process_file(src, out, pattern_rules)
    assert ooxml_leaks(out, [MAIL, TEL]) == {}
    # 表示される文字・リンクそのものは残す
    with zipfile.ZipFile(out) as z:
        doc = z.read("word/document.xml").decode()
    assert "メールで連絡" in doc and "窓口" in doc and "HYPERLINK" in doc


def test_docx_audit_sees_link_target_and_field_code(tmp_path, pattern_rules):
    """マスク後検査が、リンク先とフィールドコードに残った書式パターンを指摘する"""
    src = _docx_with_links(tmp_path)
    flagged = audit_file("in.docx", src.read_bytes(), [], pattern_rules)
    where = " ".join(f["location"] for f in flagged)
    assert "リンク先" in where and "フィールドコード" in where


def test_pptx_comment_and_link_patterns(tmp_path, pattern_rules):
    src = make_pptx(tmp_path / "in.pptx", SECRET_MAP, with_comment=False)
    rewrite_zip(src, {
        "ppt/slides/_rels/slide1.xml.rels": lambda x: x.replace(
            "</Relationships>",
            '<Relationship Id="rIdCm" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments/comment1.xml"/>'
            f'<Relationship Id="rIdMail" Type="{HYPERLINK_REL}" Target="mailto:{MAIL}" TargetMode="External"/>'
            '</Relationships>'),
        "[Content_Types].xml": lambda x: x.replace(
            "</Types>",
            '<Override PartName="/ppt/comments/comment1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.comments+xml"/></Types>'),
    }, add={"ppt/comments/comment1.xml": (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
        '<p:cm authorId="0" dt="2026-01-01T00:00:00.000" idx="1"><p:pos x="10" y="10"/>'
        f'<p:text>数値は確認済み（{TEL}）</p:text></p:cm></p:cmLst>')})
    assert ooxml_leaks(src, [MAIL, TEL])  # 前提
    out = tmp_path / "out.pptx"
    process_file(src, out, pattern_rules)
    assert ooxml_leaks(out, [MAIL, TEL]) == {}
    with zipfile.ZipFile(out) as z:
        assert "数値は確認済み" in z.read("ppt/comments/comment1.xml").decode()


def test_pptx_audit_sees_link_target(tmp_path, pattern_rules):
    src = make_pptx(tmp_path / "in.pptx", SECRET_MAP, with_comment=False)
    rewrite_zip(src, {"ppt/slides/_rels/slide1.xml.rels": lambda x: x.replace(
        "</Relationships>",
        f'<Relationship Id="rIdMail" Type="{HYPERLINK_REL}" Target="mailto:{MAIL}" TargetMode="External"/></Relationships>')})
    flagged = audit_file("in.pptx", src.read_bytes(), [], pattern_rules)
    assert any("リンク先" in f["location"] for f in flagged)


def test_xlsx_hyperlink_target_pattern(tmp_path, pattern_rules):
    import openpyxl
    src = make_xlsx(tmp_path / "in.xlsx", SECRET_MAP, with_image=False)
    wb = openpyxl.load_workbook(src)
    wb.active["F1"] = "メール"
    wb.active["F1"].hyperlink = f"mailto:{MAIL}"
    wb.save(src)
    assert ooxml_leaks(src, [MAIL])  # 前提
    out = tmp_path / "out.xlsx"
    process_file(src, out, pattern_rules)
    assert ooxml_leaks(out, [MAIL]) == {}
    flagged = audit_file("in.xlsx", src.read_bytes(), [], pattern_rules)
    assert any("リンク先" in f["location"] for f in flagged)
