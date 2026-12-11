"""DOCX: 本文以外（表・ヘッダー・テキストボックス・文書プロパティ）も含めて残らないこと"""
import io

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


@pytest.mark.xfail(strict=True, reason="未対応: 校閲コメント word/comments.xml をマスクしない")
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


@pytest.mark.xfail(strict=True, reason="未対応: 脚注・文末脚注 word/footnotes.xml 等をマスクしない")
def test_footnotes(tmp_path, rules, secrets):
    """脚注（word/footnotes.xml）"""
    doc = Document()
    doc.add_paragraph("本文")
    path = tmp_path / "in.docx"
    doc.save(str(path))
    ns = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    footnotes = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {ns}>'
                 f'<w:footnote w:id="1"><w:p><w:r><w:t>出典 {secrets[0]}</w:t></w:r></w:p></w:footnote></w:footnotes>')
    rewrite_zip(
        path,
        {
            "word/_rels/document.xml.rels": lambda x: x.replace(
                "</Relationships>",
                '<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>'),
            "[Content_Types].xml": lambda x: x.replace(
                "</Types>",
                '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'),
        },
        add={"word/footnotes.xml": footnotes},
    )
    out = tmp_path / "out.docx"
    mask_docx(path, out, rules)
    assert ooxml_leaks(out, secrets) == {}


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
