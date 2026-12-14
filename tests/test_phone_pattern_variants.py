"""電話番号・郵便番号の形式ルールの、全角の数字とハイフンの字種（133周目）。
「０９０－８７６５－４３２１」は先頭の 0 が半角だけだったため電話番号として一致せず、途中までが郵便番号として
置き換わって下4桁（－４３２１）が残っていた。「090‐8765‐4321」「03−1234−5678」「090ー8765ー4321」のように
ハイフンの字種が違うと一致しなかった（マスク後検査も同じルールなので見逃していた）。"""
import sys
from pathlib import Path

import docx
import fitz
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from mask_tool import apply_rules, audit_file, audit_pdf, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
VARIANTS = ["０９０－８７６５－４３２１", "０３－１２３４－５６７８", "090‐8765‐4321", "03−1234−5678", "090ー8765ー4321",
            "090–8765–4321", "ＦＡＸ：０３－１２３４－５６７９", "〒１２３－４５６７", "〒123−4567"]


@pytest.mark.parametrize("value", VARIANTS)
def test_variant_is_masked_whole(value):
    new, n = apply_rules(f"連絡先 {value} まで", RULES)
    assert n, new
    digits = [c for c in new if c.isdigit()]
    assert not digits, new


def test_variants_in_files(tmp_path):
    text = " / ".join(VARIANTS)
    d = docx.Document()
    d.add_paragraph(text)
    src = tmp_path / "in.docx"
    d.save(src)
    out = tmp_path / "out.docx"
    process_file(src, out, RULES)
    left = docx.Document(out).paragraphs[0].text
    assert not any(c.isdigit() for c in left), left
    assert audit_file(out.name, out.read_bytes(), [], RULES) == []
    doc = fitz.open()
    page = doc.new_page()
    for i, v in enumerate(VARIANTS):
        page.insert_text((40, 72 + 16 * i), v, fontname="japan")
    src = tmp_path / "in.pdf"
    doc.save(src)
    doc.close()
    out = tmp_path / "out.pdf"
    process_file(src, out, RULES)
    with fitz.open(out) as d2:
        left = d2[0].get_text()
    assert not any(c.isdigit() for c in left), left
    assert audit_pdf(out, [], RULES) == []


def test_ordinary_numbers_are_kept():
    for text in ("品番 123456789", "2024-12-14", "寸法 1200×800", "第3版"):
        assert apply_rules(text, RULES)[1] == 0, text
