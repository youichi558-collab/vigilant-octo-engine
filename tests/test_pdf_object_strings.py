"""PDF: ページ・しおり・注釈・フォームの値以外のオブジェクトに入った文字列。

レイヤー名・ページ番号の表示名（「鈴木一郎-1」）・名前付きの飛び先・開いたときに動く
JavaScript・フォーム欄の名前と説明（マウスを乗せると出る）に値が入っていると、
消えずに残り、マスク後検査も「残存なし」としていた。
"""
import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import audit_pdf, process_file

VALUES = ["瑞穂野ケミカル", "鈴木一郎", "MIZUHONO"]


def _ocg(d, pg):
    d.add_ocg("瑞穂野ケミカル層")


def _page_label(d, pg):
    d.set_page_labels([{"startpage": 0, "prefix": "鈴木一郎-", "style": "D", "firstpagenum": 1}])


def _javascript(d, pg):
    n = d.get_new_xref()
    d.update_object(n, "<< /S /JavaScript /JS (app.alert\\('MIZUHONO'\\)) >>")
    d.xref_set_key(d.pdf_catalog(), "OpenAction", f"{n} 0 R")


def _named_dest(d, pg):
    n = d.get_new_xref()
    d.update_object(n, f"<< /Names [(MIZUHONO_top) [{pg.xref} 0 R /XYZ 0 0 0]] >>")
    m = d.get_new_xref()
    d.update_object(m, f"<< /Dests {n} 0 R >>")
    d.xref_set_key(d.pdf_catalog(), "Names", f"{m} 0 R")


def _field_name(d, pg):
    w = fitz.Widget()
    w.field_name = "MIZUHONO_name"
    w.field_label = "鈴木一郎の欄"
    w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
    w.rect = fitz.Rect(72, 100, 200, 120)
    w.field_value = "ok"
    pg.add_widget(w)


CASES = {"レイヤー名": _ocg, "ページ番号の表示名": _page_label, "JavaScript": _javascript,
         "名前付きの飛び先": _named_dest, "フォーム欄の名前と説明": _field_name}


def _make(path, fn):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "本文 hello", fontsize=12, fontname="japan")
    fn(d, pg)
    d.save(path)
    return path


@pytest.mark.parametrize("case", list(CASES))
def test_object_strings_masked(tmp_path, case):
    src = _make(tmp_path / "in.pdf", CASES[case])
    assert pdf_leaks(src, VALUES), "前提: 入力には値が入っている"
    assert audit_pdf(src, VALUES), "マスク後検査が、この場所の値を見つけられない"
    out = tmp_path / "out.pdf"
    process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    assert pdf_leaks(out, VALUES) == {}
    assert audit_pdf(out, VALUES) == []
    d = fitz.open(out)
    assert "hello" in d[0].get_text(), "本文が壊れた"


def test_javascript_removed_with_warning(tmp_path, capsys):
    src = _make(tmp_path / "in.pdf", _javascript)
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, build_literal_rules([("無関係な値", "《マスク》")]))
    assert any("JavaScript" in w for w in warnings), warnings
    raw = out.read_bytes()
    d = fitz.open(out)
    for x in range(1, d.xref_length()):
        assert "/JavaScript" not in d.xref_object(x), d.xref_object(x)
    assert b"app.alert" not in raw


def test_page_label_and_layer_keep_working(tmp_path):
    def both(d, pg):
        _ocg(d, pg)
        _page_label(d, pg)
    src = _make(tmp_path / "in.pdf", both)
    out = tmp_path / "out.pdf"
    process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    d = fitz.open(out)
    assert d[0].get_label() == "《マスク》-1"
    assert [o["name"] for o in d.get_ocgs().values()] == ["《マスク》層"]


# ---------- 28周目: ページの描画の命令の中の文字列（ActualText 等） ----------
# 読み上げ・コピー用の「実際の文字」（/ActualText）・代替テキスト（/Alt）・略語の展開（/E）は、
# ページの描画の命令の中に (MIZUHONO) と書かれることがある。黒塗りは字形だけを消すので残り、
# 検査も見逃していた

@pytest.mark.parametrize("key", ["ActualText", "Alt", "E"])
@pytest.mark.parametrize("value", ["MIZUHONO", "鈴木一郎"])
def test_marked_content_strings_masked(tmp_path, key, value):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "hello", fontname="helv")
    x = pg.get_contents()[0]
    lit = fitz.get_pdf_str(value).encode("latin-1")
    d.update_stream(x, b"/Span <</" + key.encode() + b" " + lit + b">> BDC\n" + d.xref_stream(x) + b"\nEMC\n")
    src = tmp_path / "in.pdf"
    d.save(src)
    assert pdf_leaks(src, VALUES), "前提: 独立チェックが入力の値を見つけられる"
    assert audit_pdf(src, VALUES), "マスク後検査が、この場所の値を見つけられない"
    out = tmp_path / "out.pdf"
    process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    assert pdf_leaks(out, VALUES) == {}
    assert audit_pdf(out, VALUES) == []
    if key != "ActualText":  # ActualText は文字の取り出しで字形の代わりに使われるので、字形ごと塗られる
        assert "hello" in fitz.open(out)[0].get_text(), "本文が壊れた"
