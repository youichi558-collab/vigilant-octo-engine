"""DOCX: 本文以外（表・ヘッダー・テキストボックス・文書プロパティ）も含めて残らないこと"""
import io
import zipfile

import pytest
from docx import Document

from builders import make_docx, png_bytes, rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import mask_docx


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def test_no_leak_anywhere(tmp_path, rules, secrets, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    assert ooxml_leaks(src, secrets), "前提: 入力には機密値が入っている"
    out = tmp_path / "out.docx"
    mask_docx(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}


def test_output_opens_and_keeps_other_text(tmp_path, rules, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    out = tmp_path / "out.docx"
    mask_docx(src, out, rules)
    doc = Document(str(out))
    body = "\n".join(p.text for p in doc.paragraphs)
    assert "納入先: 《マスク》 御中" in body
    assert "担当: 《マスク》 様" in body  # run分割された値も1つのラベルになる


def test_hyperlink_text(tmp_path, rules, secrets):
    """ハイパーリンク内の文字（runがw:hyperlinkの子になる）"""
    doc = Document()
    doc.add_paragraph("dummy")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    link = (
        '<w:p><w:r><w:t xml:space="preserve">連絡先 </w:t></w:r>'
        f'<w:hyperlink w:anchor="x"><w:r><w:t>{secrets[0]}</w:t></w:r></w:hyperlink>'
        '<w:r><w:t xml:space="preserve"> まで</w:t></w:r></w:p>'
    )
    rewrite_zip(path, {"word/document.xml": lambda x: x.replace("<w:sectPr", link + "<w:sectPr", 1)})
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    text = "\n".join(p.text for p in Document(str(out)).paragraphs)
    assert "連絡先 《マスク》 まで" in text, f"文字順が崩れている: {text!r}"


def test_comments(tmp_path, rules, secrets):
    """校閲コメント（word/comments.xml）"""
    doc = Document()
    para = doc.add_paragraph("確認事項")
    doc.add_comment(para.runs, text=f"{secrets[1]} さんに確認", author=secrets[1], initials="SI")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    comment = list(Document(str(out)).comments)[0]
    assert comment.author == "《マスク》"
    assert [p.text for p in comment.paragraphs] == ["《マスク》 さんに確認"]


PEOPLE_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
    '<w15:person w15:author="{name}"><w15:presenceInfo w15:providerId="None" w15:userId="{name}"/>'
    '</w15:person></w15:people>'
)


def test_author_names_everywhere(tmp_path, rules, secrets):
    """作成者名: コメント・変更履歴の w:author と、共同編集者一覧 word/people.xml"""
    doc = Document()
    para = doc.add_paragraph("確認事項")
    doc.add_comment(para.runs, text="要確認", author=secrets[1], initials="SI")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    ins = (f'<w:p><w:ins w:id="9" w:author="{secrets[1]}" w:date="2026-01-01T00:00:00Z">'
           '<w:r><w:t>追記</w:t></w:r></w:ins></w:p>')
    rewrite_zip(path, {"word/document.xml": lambda x: x.replace("<w:sectPr", ins + "<w:sectPr", 1)},
                add={"word/people.xml": PEOPLE_XML.format(name=secrets[1])})
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    with zipfile.ZipFile(out) as z:
        assert z.read("word/document.xml").decode().count('w:author="《マスク》"') == 1


def test_no_comments_part_added(tmp_path, rules, secret_map):
    """コメントの無い文書にコメント用パートを作らない"""
    src = make_docx(tmp_path / "in.docx", secret_map)
    out = tmp_path / "out.docx"
    mask_docx(src, out, rules)
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        assert ("word/comments.xml" in a.namelist()) == ("word/comments.xml" in b.namelist())


def test_audit_sees_comments_and_authors(tmp_path, secrets):
    from mask_tool import audit_docx, extract_docx_text
    doc = Document()
    para = doc.add_paragraph("確認事項")
    doc.add_comment(para.runs, text=f"{secrets[0]} に確認", author=secrets[1], initials="SI")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    flagged = audit_docx(str(path), secrets)
    found = " ".join(h for f in flagged for h in f["hits"])
    assert secrets[0] in found and secrets[1] in found
    assert any("コメント" in f["location"] for f in flagged)
    # 自動検出候補の元になる抽出テキストにも入る
    text = extract_docx_text(str(path))
    assert secrets[0] in text and secrets[1] in text


NOTE_PARTS = {
    "footnotes": ("footnote", "footnotes"),
    "endnotes": ("endnote", "endnotes"),
}


def _docx_with_note(tmp_path, kind: str, text: str):
    """脚注(footnotes)・文末脚注(endnotes)のパートを持つDOCXを作る"""
    tag, rel = NOTE_PARTS[kind]
    doc = Document()
    doc.add_paragraph("本文")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    xml = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:{kind} {ns}>'
           f'<w:{tag} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:{tag}>'
           f'<w:{tag} w:id="1"><w:p><w:r><w:t xml:space="preserve">出典 </w:t></w:r>'
           f'<w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r></w:p></w:{tag}></w:{kind}>')
    rewrite_zip(
        path,
        {
            "word/_rels/document.xml.rels": lambda x: x.replace(
                "</Relationships>",
                f'<Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{rel}" Target="{kind}.xml"/></Relationships>'),
            "[Content_Types].xml": lambda x: x.replace(
                "</Types>",
                f'<Override PartName="/word/{kind}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/></Types>'),
        },
        add={f"word/{kind}.xml": xml},
    )
    return path


@pytest.mark.parametrize("kind", ["footnotes", "endnotes"])
def test_footnotes(tmp_path, rules, secrets, kind):
    """脚注（word/footnotes.xml）・文末脚注（word/endnotes.xml）"""
    path = _docx_with_note(tmp_path, kind, secrets[0])
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    with zipfile.ZipFile(out) as z:
        xml = z.read(f"word/{kind}.xml").decode()
    assert "出典 </w:t>" in xml and "<w:b/></w:rPr><w:t" in xml  # 前の文字・書式は残る
    assert "《マスク》" in xml
    assert "<w:separator/>" in xml  # 区切り線の定義は残る


@pytest.mark.parametrize("kind", ["footnotes", "endnotes"])
def test_audit_sees_footnotes(tmp_path, secrets, kind):
    from mask_tool import audit_docx, extract_docx_text
    path = _docx_with_note(tmp_path, kind, secrets[0])
    flagged = audit_docx(str(path), secrets)
    assert any("脚注" in f["location"] and secrets[0] in " ".join(f["hits"]) for f in flagged)
    assert secrets[0] in extract_docx_text(str(path))


def test_inline_image_kept_in_masked_paragraph(tmp_path, rules, secrets):
    doc = Document()
    para = doc.add_paragraph(f"納入先 {secrets[0]} ")
    para.add_run().add_picture(io.BytesIO(png_bytes()))
    path = tmp_path / "in.docx"
    doc.save(str(path))
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    assert len(Document(str(out)).inline_shapes) == 1


def _docx_with_body_xml(tmp_path, body_xml: str):
    """本文の末尾に任意の段落XMLを差し込んだDOCXを作る"""
    doc = Document()
    doc.add_paragraph("dummy")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    rewrite_zip(path, {"word/document.xml": lambda x: x.replace("<w:sectPr", body_xml + "<w:sectPr", 1)})
    return path


def test_run_formatting_kept(tmp_path, rules, secrets):
    """値を含まないrunの書式は変えない（従来は段落全体が先頭runの書式になっていた）"""
    doc = Document()
    para = doc.add_paragraph("通常 ")
    para.add_run("強調").bold = True
    para.add_run(f" {secrets[0]} です")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    runs = Document(str(out)).paragraphs[0].runs
    assert [(r.text, bool(r.bold)) for r in runs] == [("通常 ", False), ("強調", True), (" 《マスク》 です", False)]


def test_value_split_across_formats_gets_first_runs_format(tmp_path, rules, secrets):
    """書式の切れ目をまたぐ値は、値の先頭があるrunに1つのラベルとして入る"""
    doc = Document()
    para = doc.add_paragraph("担当 ")
    para.add_run(secrets[1][:2]).bold = True
    para.add_run(secrets[1][2:] + " 様")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    runs = Document(str(out)).paragraphs[0].runs
    assert [(r.text, bool(r.bold)) for r in runs] == [("担当 ", False), ("《マスク》", True), (" 様", False)]


def test_tracked_changes(tmp_path, rules, secrets):
    """変更履歴の挿入(w:ins)・削除(w:delText)。削除した文字もファイルには残っている"""
    path = _docx_with_body_xml(tmp_path, (
        '<w:p><w:r><w:t xml:space="preserve">宛先 </w:t></w:r>'
        f'<w:ins w:id="1" w:author="x" w:date="2026-01-01T00:00:00Z"><w:r><w:t>{secrets[0]}</w:t></w:r></w:ins>'
        f'<w:del w:id="2" w:author="x" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>{secrets[1]}</w:delText></w:r></w:del>'
        '</w:p>'))
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}


def test_content_control(tmp_path, rules, secrets):
    """コンテンツコントロール(w:sdt)内の文字（様式の入力欄でよく使われる）"""
    path = _docx_with_body_xml(tmp_path, (
        '<w:p><w:r><w:t xml:space="preserve">客先 </w:t></w:r>'
        f'<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>{secrets[0]}</w:t></w:r></w:sdtContent></w:sdt></w:p>'))
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}


def test_audit_sees_hyperlink_and_inserted_text(tmp_path, secrets):
    """マスク後検査もリンク内・変更履歴内の文字を見ている"""
    from mask_tool import audit_docx
    path = _docx_with_body_xml(tmp_path, (
        f'<w:p><w:hyperlink w:anchor="x"><w:r><w:t>{secrets[0]}</w:t></w:r></w:hyperlink>'
        f'<w:ins w:id="1" w:author="x" w:date="2026-01-01T00:00:00Z"><w:r><w:t>{secrets[1]}</w:t></w:r></w:ins></w:p>'))
    found = " ".join(h for f in audit_docx(str(path), secrets) for h in f["hits"])
    assert secrets[0] in found and secrets[1] in found


def test_custom_properties(tmp_path, rules, secrets):
    """ユーザー設定の文書プロパティ（docProps/custom.xml）"""
    from builders import add_custom_props
    doc = Document()
    doc.add_paragraph("本文")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    add_custom_props(path, secrets[0])
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}


def test_hyperlink_target_and_field_code(tmp_path, rules):
    """リンク先（mailto）とフィールドコード（w:instrText / w:fldSimple）"""
    from app import build_literal_rules
    mail = "suzuki@yamada-kogyo.example"
    rules = build_literal_rules([(mail, "《マスク》")])
    doc = Document()
    para = doc.add_paragraph("連絡 ")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    body = (
        '<w:p><w:hyperlink r:id="rIdMail" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<w:r><w:t>メール</w:t></w:r></w:hyperlink>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> HYPERLINK "mailto:{mail}" </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>問合せ</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        f'<w:fldSimple w:instr=" HYPERLINK &quot;mailto:{mail}&quot; "><w:r><w:t>窓口</w:t></w:r></w:fldSimple></w:p>'
    )
    rewrite_zip(path, {
        "word/document.xml": lambda x: x.replace("<w:sectPr", body + "<w:sectPr", 1),
        "word/_rels/document.xml.rels": lambda x: x.replace(
            "</Relationships>",
            f'<Relationship Id="rIdMail" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="mailto:{mail}" TargetMode="External"/></Relationships>'),
    })
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, [mail]) == {}
    Document(str(out))  # 開けること
