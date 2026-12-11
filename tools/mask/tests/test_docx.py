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


@pytest.mark.xfail(strict=True, reason="不具合: 段落の置換が w:hyperlink 内のrunを扱わない。"
                   "リンク内の値が残り、段落の文字順も崩れる（_process_paragraphs）")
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
    assert text.count("《マスク》") == 1, f"ラベルが重複・欠落している: {text!r}"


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


@pytest.mark.xfail(strict=True, reason="不具合: 値を置換した段落の画像・図形が消える。段落の全runの"
                                       "中身を消して先頭runに文字を詰め直すため（_process_paragraphs）")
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
