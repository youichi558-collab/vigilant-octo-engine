"""添付の一覧・添付の注釈の外から指した添付ファイルの中身（130周目）。
PDF/A-3・電子帳票の「関連ファイル」（文書・ページの /AF）、別の文書を開く動作（/GoToE）の中にじかに書いた
ファイル、ほかのオブジェクトから指したファイルの説明（Filespec）は、添付を取り除く処理が見ておらず、
中身がそのまま残っていた（マスク後検査は「PDF内部のデータ」として見つけていた）。"""
import sys
from pathlib import Path

import fitz
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import pdf_leaks  # noqa: E402
from mask_tool import audit_pdf, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])


def _content(doc, typed=True):
    x = doc.get_new_xref()
    doc.update_object(x, "<</Type /EmbeddedFile>>" if typed else "<<>>")
    doc.update_stream(x, f"memo {NAME}".encode("utf-8"))
    return x


def _af(doc, page, x):
    doc.xref_set_key(doc.pdf_catalog(), "AF", f"[<</Type /Filespec /F (a.txt) /AFRelationship /Data /EF <</F {x} 0 R>>>>]")


def _page_af(doc, page, x):
    doc.xref_set_key(page.xref, "AF", f"[<</Type /Filespec /F (a.txt) /EF <</F {x} 0 R>>>>]")


def _gotoe(doc, page, x):
    doc.xref_set_key(doc.pdf_catalog(), "OpenAction",
                     f"<</S /GoToE /T <</R /C /N (a.txt)>> /F <</Type /Filespec /F (a.txt) /EF <</F {x} 0 R>>>>>>")


def _filespec_object(doc, page, x):
    y = doc.get_new_xref()
    doc.update_object(y, f"<</Type /Filespec /F (a.txt) /EF <</F {x} 0 R /UF {x} 0 R>>>>")
    doc.xref_set_key(doc.pdf_catalog(), "AF", f"[{y} 0 R]")


@pytest.mark.parametrize("typed", [True, False], ids=["typed", "untyped"])
@pytest.mark.parametrize("place", [_af, _page_af, _gotoe, _filespec_object])
def test_attachment_outside_the_list_is_removed(tmp_path, place, typed):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "hello")
    place(doc, page, _content(doc, typed))
    src = tmp_path / "in.pdf"
    doc.save(src)
    doc.close()
    assert pdf_leaks(src, [NAME])
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, RULES)
    assert [w for w in warnings if "添付ファイル 1 件" in w], warnings
    assert not pdf_leaks(out, [NAME])
    assert audit_pdf(out, [NAME]) == []
