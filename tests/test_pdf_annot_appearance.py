"""PDF: 注釈の見た目（外観ストリーム）だけに描かれた文字。

スタンプ注釈などは本文欄が空でも、絵の中に客先名が描かれていることがある。
本文欄だけを書き換えていたので、見た目の文字が残っていた。
"""
import fitz

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import process_file

VALUES = ["MIZUHONO", "瑞穂野ケミカル"]


def _make(path, text, subtype="/Stamp", contents="()"):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "本文 hello", fontname="japan")
    a = pg.add_freetext_annot(fitz.Rect(72, 200, 400, 240), text, fontname="japan")
    d.xref_set_key(a.xref, "Contents", contents)
    d.xref_set_key(a.xref, "Subtype", subtype)
    d.save(path)
    return path


def _baked_text(path):
    d = fitz.open(path)
    d.bake()
    return "".join(p.get_text() for p in d)


def test_stamp_with_value_in_appearance_removed(tmp_path):
    src = _make(tmp_path / "in.pdf", "MIZUHONO 瑞穂野ケミカル 様")
    assert "MIZUHONO" in _baked_text(src)
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    assert pdf_leaks(out, VALUES) == {}
    baked = _baked_text(out)
    assert "MIZUHONO" not in baked and "瑞穂野ケミカル" not in baked
    assert any("注釈" in w for w in warnings), warnings
    assert "hello" in fitz.open(out)[0].get_text()


def test_freetext_whose_appearance_differs_from_contents(tmp_path):
    src = _make(tmp_path / "in.pdf", "MIZUHONO 瑞穂野ケミカル", subtype="/FreeText", contents="(memo)")
    out = tmp_path / "out.pdf"
    process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    assert pdf_leaks(out, VALUES) == {}
    baked = _baked_text(out)
    assert "MIZUHONO" not in baked and "瑞穂野ケミカル" not in baked


def test_unrelated_stamp_kept(tmp_path):
    src = _make(tmp_path / "in.pdf", "承認済")
    out = tmp_path / "out.pdf"
    process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    assert [a.type[1] for a in fitz.open(out)[0].annots()] == ["Stamp"]
