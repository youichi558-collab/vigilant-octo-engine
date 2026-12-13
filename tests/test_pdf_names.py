"""PDF: 名前（/名前）に入った値（44周目）。

PDF の「名前」は文字列とは別の種類の値で、辞書のキー（名前付きのリンク先 /Dests の見出し、
リソースの呼び名）・描画の命令のタグ名・構造の種類などに使われる。日本語は /#E9#88#B4… と
UTF-8 を #xx で書く。Word のしおり名・InDesign のタグ名などがここに入り、文字列の掃除では
かからずに残っていた。
"""
import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import audit_pdf, process_file

V, A = "鈴木一郎", "SuzukiIchiro"
RULES = build_literal_rules([(V, "《氏名》"), (A, "《氏名》")])


def _nm(s: str) -> str:
    return "/" + "".join(ch if ch.isascii() and ch.isalnum() else "".join("#%02X" % b for b in ch.encode()) for ch in s)


def _base():
    d = fitz.open()
    p = d.new_page()
    p.insert_text((72, 72), "hello", fontname="helv")
    return d, p


def _named_dest(d, p):
    cat = d.pdf_catalog()
    x = d.get_new_xref()
    d.update_object(x, "<< %s [%d 0 R /Fit] >>" % (_nm(V + "邸"), p.xref))
    d.xref_set_key(cat, "Dests", "%d 0 R" % x)
    # しおりからその名前で飛ぶ
    o = d.get_new_xref()
    d.update_object(o, "<< /Title (Top) /Dest %s >>" % _nm(V + "邸"))
    ol = d.get_new_xref()
    d.update_object(ol, "<< /Type /Outlines /First %d 0 R /Last %d 0 R /Count 1 >>" % (o, o))
    d.xref_set_key(o, "Parent", "%d 0 R" % ol)
    d.xref_set_key(cat, "Outlines", "%d 0 R" % ol)


def _name_value(d, p):
    d.xref_set_key(d.pdf_catalog(), "Foo", "/" + A)


def _tag_in_content(d, p):
    x = p.get_contents()[0]
    d.update_stream(x, d.xref_stream(x) + ("\n%s BMC EMC\n" % _nm(V)).encode())


@pytest.mark.parametrize("name,fn", [("名前付きのリンク先", _named_dest), ("名前の値", _name_value),
                                     ("描画のタグ名", _tag_in_content)])
def test_value_in_pdf_name_masked(tmp_path, name, fn):
    d, p = _base()
    fn(d, p)
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert pdf_leaks(src, [V, A]), "前提: 名前に値が入っている"
    process_file(src, out, RULES)
    assert not pdf_leaks(out, [V, A])
    assert not out.read_bytes().count(A.encode())
    o = fitz.open(out)
    assert "hello" in o[0].get_text()


def test_named_dest_still_works_after_rename(tmp_path):
    d, p = _base()
    _named_dest(d, p)
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    process_file(src, out, RULES)
    o = fitz.open(out)
    dests = o.resolve_names()
    assert len(dests) == 1 and list(dests.values())[0]["page"] == 0, dests
    # しおりが指す名前と、リンク先の一覧の名前が同じに付け替わっている（しおりは今も1ページ目へ飛ぶ）
    toc = o.get_toc(simple=False)
    dest_name = toc[0][3]["nameddest"].encode("latin-1").decode("utf-8")
    assert dest_name == list(dests)[0], (dest_name, dests)


def test_audit_reports_value_in_name(tmp_path):
    d, p = _base()
    _name_value(d, p)
    src = tmp_path / "in.pdf"
    d.save(src)
    hits = audit_pdf(src, [V, A])
    assert hits, "検査が名前の中の値を見逃した"
