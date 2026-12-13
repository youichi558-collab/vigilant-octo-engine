"""リンク先URLの中で、値が %E7%91%9E… のようにURLエンコードされている場合（34周目）。

SharePoint・Teams・ファイルサーバーのWeb画面のリンクは、フォルダー名（客先名）を
エンコードした形で持つ（https://…/sites/eigyo/Shared%20Documents/%E7%91%9E…/spec.docx）。
見た目は記号の並びなので値に一致せず、マスク後検査も独立チェックも見逃していた。
"""
from urllib.parse import quote, unquote
import zipfile

import fitz
import pytest

from app import build_literal_rules
from builders import rewrite_zip
from leak_check import find_in_text, ooxml_leaks, pdf_leaks
from mask_tool import audit_file, audit_pdf, process_file

VALUE = "瑞穂野ケミカル"
RULES = build_literal_rules([(VALUE, "《マスク》")])
URL = "https://contoso.sharepoint.com/sites/eigyo/Shared%20Documents/" + quote(VALUE) + "/spec.docx"


def test_leak_check_sees_encoded():
    assert find_in_text(URL, [VALUE]), "独立チェックがエンコードされた値を見つけられない"


def test_docx_hyperlink_target(tmp_path):
    import docx
    src = tmp_path / "in.docx"
    d = docx.Document()
    d.add_paragraph("hello")
    d.save(src)
    rel = (f'<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
           f'Target="{URL}" TargetMode="External"/></Relationships>')
    frag = '<w:p><w:hyperlink r:id="rIdX"><w:r><w:t>資料</w:t></w:r></w:hyperlink></w:p>'
    rewrite_zip(src, {"word/_rels/document.xml.rels": lambda x: x.replace("</Relationships>", rel),
                      "word/document.xml": lambda x: x.replace("<w:body>", "<w:body>" + frag, 1)})
    assert audit_file("in.docx", src.read_bytes(), [VALUE]), "マスク後検査が見つけられない"
    out = tmp_path / "out.docx"
    process_file(src, out, RULES)
    assert ooxml_leaks(out, [VALUE]) == {}
    assert audit_file("out.docx", out.read_bytes(), [VALUE]) == []
    rels = zipfile.ZipFile(out).read("word/_rels/document.xml.rels").decode()
    assert "contoso.sharepoint.com/sites/eigyo/Shared%20Documents/" in rels and "/spec.docx" in rels, rels


@pytest.mark.parametrize("suffix", [".html", ".md", ".txt", ".json"])
def test_text_files(tmp_path, suffix):
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    src.write_text(f'link: {URL} ok', encoding="utf-8")
    assert audit_file(src.name, src.read_bytes(), [VALUE])
    process_file(src, out, RULES)
    text = out.read_text(encoding="utf-8")
    assert not find_in_text(text, [VALUE]), text
    assert "Shared%20Documents/" in text and "/spec.docx ok" in text, text
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []


def test_pdf_link_uri(tmp_path):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "hello", fontname="helv")
    pg.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 60, 120, 80), "uri": URL})
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert pdf_leaks(src, [VALUE])
    assert audit_pdf(src, [VALUE])
    process_file(src, out, RULES)
    assert pdf_leaks(out, [VALUE]) == {}
    assert audit_pdf(out, [VALUE]) == []
    assert "contoso.sharepoint.com" in fitz.open(out)[0].get_links()[0]["uri"]


# 古い社内システム・日本のサイトは Shift_JIS（EUC-JP）でエンコードしたURLを使う（59周目）
# （?q=%90%A3%95%E4%96%EC… ）。UTF-8 として戻せないため、元の文字に戻さずに見逃していた
@pytest.mark.parametrize("enc", ["cp932", "euc_jp"])
def test_legacy_encoded_leak_check(enc):
    url = "http://intra.example/search.cgi?q=" + quote(VALUE.encode(enc)) + "&n=1"
    assert find_in_text(url, [VALUE]), "独立チェックが Shift_JIS 等でエンコードされた値を見つけられない"


@pytest.mark.parametrize("enc", ["cp932", "euc_jp"])
@pytest.mark.parametrize("suffix", [".html", ".txt", ".json"])
def test_legacy_encoded_text_files(tmp_path, suffix, enc):
    url = "http://intra.example/search.cgi?q=" + quote(VALUE.encode(enc)) + "&n=1"
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    src.write_text(f"link: {url} ok", encoding="utf-8")
    assert audit_file(src.name, src.read_bytes(), [VALUE]), "マスク後検査が見つけられない"
    process_file(src, out, RULES)
    text = out.read_text(encoding="utf-8")
    assert not find_in_text(text, [VALUE]), text
    assert "http://intra.example/search.cgi?q=" in text and "&n=1 ok" in text, text
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []


@pytest.mark.parametrize("enc", ["cp932", "euc_jp"])
def test_legacy_encoded_pdf_link(tmp_path, enc):
    url = "http://intra.example/search.cgi?q=" + quote(VALUE.encode(enc))
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "hello", fontname="helv")
    pg.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 60, 120, 80), "uri": url})
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert pdf_leaks(src, [VALUE])
    assert audit_pdf(src, [VALUE])
    process_file(src, out, RULES)
    assert pdf_leaks(out, [VALUE]) == {}
    assert audit_pdf(out, [VALUE]) == []
    assert "intra.example/search.cgi" in fitz.open(out)[0].get_links()[0]["uri"]


def test_legacy_encoded_docx_link(tmp_path):
    import docx
    url = "http://intra.example/search.cgi?q=" + quote(VALUE.encode("cp932"))
    src = tmp_path / "in.docx"
    d = docx.Document()
    d.add_paragraph("hello")
    d.save(src)
    rel = (f'<Relationship Id="rIdX" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
           f'Target="{url}" TargetMode="External"/></Relationships>')
    frag = '<w:p><w:hyperlink r:id="rIdX"><w:r><w:t>資料</w:t></w:r></w:hyperlink></w:p>'
    rewrite_zip(src, {"word/_rels/document.xml.rels": lambda x: x.replace("</Relationships>", rel),
                      "word/document.xml": lambda x: x.replace("<w:body>", "<w:body>" + frag, 1)})
    assert audit_file("in.docx", src.read_bytes(), [VALUE])
    out = tmp_path / "out.docx"
    process_file(src, out, RULES)
    assert ooxml_leaks(out, [VALUE]) == {}
    assert audit_file("out.docx", out.read_bytes(), [VALUE]) == []
