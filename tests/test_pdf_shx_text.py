"""AutoCAD の SHX 文字（57周目）。

AutoCAD は SHX 文字（線のフォント）を PDF では線の集まりで描き、その上に同じ文字を本文に持つ
見えない注釈（件名 AutoCAD SHX Text）を重ねる（PDFSHX の既定）。注釈の本文は消していたが、
下の線（見えている文字）はそのまま残っていた。本文に値があれば、その範囲の線を塗る。
"""
import fitz

from app import build_literal_rules
from mask_tool import process_file

V = "MZ-L3-0425"
RULES = build_literal_rules([(V, "《設備番号》")])
BOX = fitz.Rect(100, 100, 220, 115)


def _make(path):
    d = fitz.open()
    p = d.new_page()
    p.insert_text((72, 60), "TITLE")
    shape = p.new_shape()
    for k in range(10):  # 線で描いた文字
        x = BOX.x0 + 2 + k * 11
        shape.draw_line((x, BOX.y0 + 2), (x + 8, BOX.y1 - 2))
        shape.draw_line((x + 8, BOX.y0 + 2), (x, BOX.y1 - 2))
    shape.finish(color=(0, 0, 0), width=0.8)
    shape.commit()
    a = p.add_rect_annot(BOX)
    a.set_info(content=V, subject="AutoCAD SHX Text", title="AutoCAD SHX Text")
    a.set_opacity(0)
    a.update()
    d.save(path)
    return path


def _ink_in(page, rect):
    pix = page.get_pixmap(clip=rect, annots=False)
    return sum(1 for v in pix.samples if v < 128)


def test_shx_strokes_redacted(tmp_path):
    src, out = _make(tmp_path / "in.pdf"), tmp_path / "out.pdf"
    assert _ink_in(fitz.open(src)[0], BOX) > 0
    warnings = process_file(src, out, RULES)
    o = fitz.open(out)[0]
    pix = o.get_pixmap(clip=BOX, annots=False)
    # 塗った後は真っ黒（線の形が残っていない）
    assert set(pix.samples) == {0}, "SHX 文字の線が残っている"
    assert not o.get_cdrawings() or all(not BOX.contains(fitz.Rect(d["rect"])) or d.get("fill") for d in o.get_cdrawings())
    assert any("SHX" in w for w in warnings), warnings
    assert "TITLE" in o.get_text()


def test_shx_without_value_untouched(tmp_path):
    src, out = _make(tmp_path / "in.pdf"), tmp_path / "out.pdf"
    warnings = process_file(src, out, build_literal_rules([("無関係な値", "x")]))
    assert _ink_in(fitz.open(out)[0], BOX) > 0
    assert not any("SHX" in w for w in warnings), warnings
