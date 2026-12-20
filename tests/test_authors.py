"""作成者名（14周目）。

Office の作成者・最終更新者・コメントや変更履歴の作成者、PDF の作成者には Windows のユーザー名や
ローマ字の氏名（suzuki.ichiro / Ichiro Suzuki）が自動で入る。自動検出の候補に出ず、値として
入力しない限り残っていた。作成者欄から名前を集め、ファイル全体で消す。
"""
import base64
import io
import json

import fitz
import pytest
from docx import Document
from openpyxl import Workbook
from openpyxl.comments import Comment

from builders import rewrite_zip
from leak_check import ooxml_leaks, pdf_leaks
from mask_tool import process_file

NAMES = ["suzuki.ichiro", "Ichiro Suzuki"]


def _rules(values=("本文に無い値",)):
    from app import build_literal_rules
    return build_literal_rules([(v, "《マスク》") for v in values])


def test_docx_authors(tmp_path):
    doc = Document()
    doc.add_paragraph("本文です。user 向けの説明。")
    doc.core_properties.author = NAMES[0]
    doc.core_properties.last_modified_by = NAMES[1]
    src = tmp_path / "in.docx"
    doc.save(src)
    # 変更履歴の作成者
    rewrite_zip(src, {"word/document.xml": lambda x: x.replace(
        "<w:body>", f'<w:body><w:p><w:ins w:id="9" w:author="{NAMES[1]}" w:date="2026-01-01T00:00:00Z">'
                    '<w:r><w:t>追記</w:t></w:r></w:ins></w:p>', 1)})
    assert ooxml_leaks(src, NAMES)
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, _rules())
    assert ooxml_leaks(out, NAMES) == {}
    assert "user 向けの説明" in Document(str(out)).paragraphs[-1].text or any(
        "user 向けの説明" in p.text for p in Document(str(out)).paragraphs), "関係ない単語まで消した"
    assert any("作成者" in w for w in warnings), warnings


def test_xlsx_comment_author_and_prefix(tmp_path):
    """Excel のメモは本文の先頭に「作成者名:」が入る"""
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "台帳"
    ws["A1"].comment = Comment(f"{NAMES[1]}:\n確認済み", NAMES[1])
    wb.properties.creator = NAMES[0]
    src = tmp_path / "in.xlsx"
    wb.save(src)
    out = tmp_path / "out.xlsx"
    process_file(src, out, _rules())
    assert ooxml_leaks(out, NAMES) == {}


def test_generic_author_names_not_spread(tmp_path):
    """「User」「Administrator」等の既定値は名前ではないので、本文の単語は消さない"""
    doc = Document()
    doc.add_paragraph("User manual for Administrator")
    doc.core_properties.author = "User"
    doc.core_properties.last_modified_by = "Administrator"
    src = tmp_path / "in.docx"
    doc.save(src)
    out = tmp_path / "out.docx"
    process_file(src, out, _rules())
    assert Document(str(out)).paragraphs[0].text == "User manual for Administrator"


def test_pdf_author_and_creator(tmp_path):
    doc = fitz.open()
    doc.new_page().insert_text((50, 50), "Checked by Ichiro Suzuki")
    doc.set_metadata({"author": NAMES[0], "creator": "Microsoft Word - 瑞穂野ケミカル様_仕様書.docx",
                      "title": "仕様書"})
    src = tmp_path / "in.pdf"
    doc.save(src)
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, _rules())
    assert pdf_leaks(out, NAMES[:1] + ["瑞穂野ケミカル様"]) == {}
    assert any("作成者" in w for w in warnings), warnings


def test_screen_flow_removes_authors(tmp_path):
    from app import app
    doc = Document()
    doc.add_paragraph("本文")
    doc.core_properties.author = NAMES[0]
    src = tmp_path / "in.docx"
    doc.save(src)
    r = app.test_client().post("/process", data={"file": (io.BytesIO(src.read_bytes()), "in.docx"),
                                                 "literal_values": "本文"}, content_type="multipart/form-data")
    assert r.status_code == 200
    assert ooxml_leaks(r.data, NAMES) == {}
    audit = json.loads(base64.b64decode(r.headers["X-Mask-Audit"]).decode())
    assert audit == []


def test_embedded_workbook_author(tmp_path, secrets, rules):
    """Word に埋め込んだ Excel の作成者名も消える（埋め込みは別の経路で処理される）"""
    from builders import make_docx
    from test_embeddings import WORD_OBJECT, add_object, make_emf
    inner = Workbook()
    inner.active["A1"] = "表"
    inner.properties.creator = NAMES[0]
    inner.properties.lastModifiedBy = NAMES[1]
    buf = io.BytesIO()
    inner.save(buf)
    src = make_docx(tmp_path / "in.docx", dict(zip(("company", "person", "phone", "equip"), secrets)))
    add_object(src, "word/document.xml", "word/embeddings/Microsoft_Excel_Worksheet.xlsx", buf.getvalue(),
               "word/media/image90.emf", make_emf("表"), insert=("<w:body>", WORD_OBJECT))
    assert ooxml_leaks(src, NAMES)
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    assert ooxml_leaks(out, NAMES) == {}


# ---------- 35周目: PowerPoint の共同編集の変更履歴 ----------
# Microsoft 365 で共同編集した PowerPoint は、変更履歴（ppt/changesInfos/）に編集者の名前と
# メールアドレスを持つ（pc:chgData name="Ichiro Suzuki" userId="S::suzuki.ichiro@…"）。名前が残っていた

def test_pptx_changes_info_editor_name(tmp_path):
    from pptx import Presentation
    from builders import rewrite_zip
    from mask_tool import process_file
    from app import build_literal_rules
    prs = Presentation()
    prs.slides.add_slide(prs.slide_layouts[6])
    src = tmp_path / "in.pptx"
    prs.save(src)
    ci = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pc:chgInfo '
          'xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docChgLst>'
          '<pc:chgData name="Ichiro Suzuki" userId="S::suzuki.ichiro@contoso.co.jp::1234" providerId="AD"/>'
          '<pc:docChg chg="modSld"><pc:chgData name="Taro Yamada" userId="yamada@contoso.co.jp"/></pc:docChg>'
          '</pc:docChgLst></pc:chgInfo>')
    rewrite_zip(src, {}, add={"ppt/changesInfos/changesInfo1.xml": ci})
    out = tmp_path / "out.pptx"
    process_file(src, out, build_literal_rules([("無関係な値", "《マスク》")]))
    assert ooxml_leaks(out, ["Ichiro Suzuki", "suzuki.ichiro", "Taro Yamada", "yamada@"]) == {}


# ---------- 36周目: SharePoint・Outlook 経由で付く担当者情報 ----------
# Outlook で添付して送ると、送った人のメールアドレスと表示名がユーザー設定のプロパティに付く
# （_AuthorEmail・_AuthorEmailDisplayName）。SharePoint から落とした文書は、ライブラリの「人」の列の
# 値（UserInfo の DisplayName）を customXml に持つ。どちらも値として入れない限り残っていた

_CUSTOM = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
           'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
           '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="_AuthorEmail">'
           '<vt:lpwstr>suzuki.ichiro@contoso.co.jp</vt:lpwstr></property>'
           '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="_AuthorEmailDisplayName">'
           '<vt:lpwstr>佐藤 花子</vt:lpwstr></property></Properties>')
_SP_ITEM = ('<?xml version="1.0" encoding="UTF-8"?><p:properties xmlns:p="http://schemas.microsoft.com/office/2006/metadata/properties">'
            '<documentManagement><Owner xmlns="abc"><UserInfo><DisplayName>Taro Yamada</DisplayName>'
            '<AccountId>12</AccountId><AccountType/></UserInfo></Owner></documentManagement></p:properties>')


@pytest.mark.parametrize("kind", ["docx", "xlsx", "pptx"])
def test_sharepoint_outlook_person_fields(tmp_path, kind, secrets):
    from builders import make_docx, make_xlsx, make_pptx
    secret_map = dict(zip(("company", "person", "phone", "equip"), secrets))
    from mask_tool import process_file
    from app import build_literal_rules
    src = tmp_path / f"in.{kind}"
    {"docx": make_docx, "xlsx": make_xlsx, "pptx": make_pptx}[kind](src, secret_map)
    rewrite_zip(src, {
        "_rels/.rels": lambda x: x.replace("</Relationships>",
            '<Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'custom-properties" Target="docProps/custom.xml"/></Relationships>'),
        "[Content_Types].xml": lambda x: x.replace("</Types>",
            '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.'
            'custom-properties+xml"/></Types>')},
        add={"docProps/custom.xml": _CUSTOM, "customXml/item1.xml": _SP_ITEM})
    out = tmp_path / f"out.{kind}"
    process_file(src, out, build_literal_rules([("無関係な値", "《マスク》")]))
    assert ooxml_leaks(out, ["suzuki.ichiro@", "佐藤 花子", "佐藤花子", "Taro Yamada"]) == {}


# ---------- 41周目: ユーザー設定のプロパティのメールアドレス・パス ----------
# 秘密度ラベルを付けた人（MSIP_Label_…_Owner / _SetBy）や文書管理システムが入れる項目に、
# メールアドレス・フォルダーのパスが入る。値として入れない限り残っていた

def test_custom_props_emails_and_paths(tmp_path, secrets):
    from builders import make_docx
    from mask_tool import process_file
    from app import build_literal_rules
    secret_map = dict(zip(("company", "person", "phone", "equip"), secrets))
    custom = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
              'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
              '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" '
              'name="MSIP_Label_0d3f_Owner"><vt:lpwstr>hanako.sato@contoso.co.jp</vt:lpwstr></property>'
              '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" '
              'name="SourcePath"><vt:lpwstr>\\\\fileserver\\share\\Yamada_case\\spec.docx</vt:lpwstr></property>'
              '<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="4" '
              'name="MSIP_Label_0d3f_Enabled"><vt:lpwstr>true</vt:lpwstr></property></Properties>')
    src = make_docx(tmp_path / "in.docx", secret_map)
    rewrite_zip(src, {
        "_rels/.rels": lambda x: x.replace("</Relationships>",
            '<Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
            'custom-properties" Target="docProps/custom.xml"/></Relationships>'),
        "[Content_Types].xml": lambda x: x.replace("</Types>",
            '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.'
            'custom-properties+xml"/></Types>')},
        add={"docProps/custom.xml": custom})
    out = tmp_path / "out.docx"
    process_file(src, out, build_literal_rules([("無関係な値", "《マスク》")]))
    assert ooxml_leaks(out, ["hanako.sato", "fileserver", "Yamada_case"]) == {}
    import zipfile
    assert "spec.docx" in zipfile.ZipFile(out).read("docProps/custom.xml").decode()
