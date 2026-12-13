"""ふりがな（Wordのルビ）: 名前にルビを振ると、読みの文字が名前の間に挟まる。

「鈴木」の上に「すずき」、「一郎」の上に「いちろう」を振った段落は、XMLでは
鈴木→すずき→一郎→いちろう の順に文字が並ぶため、そのままつなぐと「鈴木一郎」に一致しない。
名前が消えず、読み（＝名前そのもの）も残っていた。
"""
import re
import zipfile

import docx

from builders import rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import audit_file, mask_docx


def _ruby(base, reading):
    return ('<w:r><w:ruby><w:rubyPr><w:hps w:val="10"/><w:hpsRaise w:val="18"/>'
            '<w:hpsBaseText w:val="21"/><w:lid w:val="ja-JP"/></w:rubyPr>'
            f'<w:rt><w:r><w:t>{reading}</w:t></w:r></w:rt>'
            f'<w:rubyBase><w:r><w:t>{base}</w:t></w:r></w:rubyBase></w:ruby></w:r>')


def _make(path, body_runs):
    d = docx.Document()
    d.add_paragraph("PLACEHOLDER")
    d.save(path)
    rewrite_zip(path, {"word/document.xml": lambda x: re.sub(
        r"<w:r><w:t[^>]*>PLACEHOLDER</w:t></w:r>", body_runs, x)})
    return path


def _plain(t):
    return f'<w:r><w:t xml:space="preserve">{t}</w:t></w:r>'


def test_name_with_ruby_is_masked_and_reading_removed(tmp_path, rules):
    from app import build_literal_rules
    rules = build_literal_rules([("鈴木一郎", "《氏名》")])
    src = _make(tmp_path / "in.docx",
                _plain("担当: ") + _ruby("鈴木", "すずき") + _ruby("一郎", "いちろう") + _plain(" 様"))
    assert ooxml_leaks(src, ["鈴木一郎"]), "前提: 独立チェックがルビ付きの名前を見つける"
    out = tmp_path / "out.docx"
    assert mask_docx(src, out, rules) >= 1
    assert ooxml_leaks(out, ["鈴木一郎"]) == {}
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    for reading in ("すずき", "いちろう"):
        assert reading not in xml, f"読み「{reading}」が残っている"
    assert "《氏名》" in xml
    assert "担当: " in xml and " 様" in xml
    # 開けること、本文が「担当: 《氏名》 様」になること（読みは除く）
    text = "".join(t.text or "" for t in docx.Document(out).element.body.iter(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t"))
    assert text == "担当: 《氏名》 様"


def test_audit_finds_name_split_by_ruby(tmp_path):
    src = _make(tmp_path / "in.docx", _ruby("鈴木", "すずき") + _ruby("一郎", "いちろう"))
    hits = audit_file("in.docx", src.read_bytes(), ["鈴木一郎"])
    assert hits, "マスク後検査がルビ付きの名前を見逃している"


def test_ruby_of_unmasked_word_is_kept(tmp_path):
    from app import build_literal_rules
    rules = build_literal_rules([("鈴木一郎", "《氏名》")])
    src = _make(tmp_path / "in.docx", _ruby("鈴木", "すずき") + _ruby("一郎", "いちろう")
                + _plain("と") + _ruby("漢字", "かんじ"))
    out = tmp_path / "out.docx"
    mask_docx(src, out, rules)
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    assert "かんじ" in xml and "漢字" in xml, "マスクしない語のルビまで消している"
