"""PDF の非表示レイヤーの文字を知らせる（104周目。利用者の決定: 見えない文字は知らせるだけ）。
文字は前からマスクの対象（tests にある非表示レイヤーのテスト）だが、見えない所にあることを知らせていなかった。"""
import sys
from pathlib import Path

import fitz

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import build_literal_rules  # noqa: E402
from mask_tool import process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])


def _pdf(path, on):
    doc = fitz.open()
    page = doc.new_page()
    layer = doc.add_ocg("裏レイヤー", on=on)
    page.insert_text((72, 72), "本文です", fontname="japan")
    page.insert_text((72, 120), "担当 " + NAME, fontname="japan", oc=layer)
    doc.save(path)
    return path


def test_text_on_hidden_layer_is_warned(tmp_path):
    out = tmp_path / "out.pdf"
    warnings = process_file(_pdf(tmp_path / "in.pdf", on=False), out, RULES)
    assert any("表示されないレイヤー" in w and "ページ 1" in w for w in warnings), warnings
    doc = fitz.open(out)
    doc.xref_set_key(doc.pdf_catalog(), "OCProperties", "null")
    assert NAME not in doc[0].get_text()


def test_visible_layer_is_not_warned(tmp_path):
    warnings = process_file(_pdf(tmp_path / "in.pdf", on=True), tmp_path / "out.pdf", RULES)
    assert not any("表示されないレイヤー" in w for w in warnings), warnings
