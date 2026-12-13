"""黒塗りした範囲に重なる注釈（53周目）。

スタンプ（電子印鑑）・手書き（インク）・入力欄などの注釈は、ページの中身の上に重ねて表示される。
範囲を指定して黒塗りしても、ページの中身だけが塗られ、注釈は黒塗りの上に残って見えていた。
重なる注釈を取り除く。重ならない手書き・スタンプは、中身を検査できないことを知らせる。
"""
import fitz

from mask_tool import process_file


def _make(path):
    d = fitz.open()
    p = d.new_page()
    p.insert_text((72, 72), "hello")
    p.add_stamp_annot(fitz.Rect(100, 100, 200, 150), stamp=0)
    p.add_ink_annot([[(100, 300), (150, 350), (200, 300)]])
    w = fitz.Widget()
    w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
    w.field_name = "f1"
    w.field_value = "SuzukiIchiro"
    w.rect = fitz.Rect(100, 400, 250, 420)
    p.add_widget(w)
    p.add_stamp_annot(fitz.Rect(400, 600, 500, 650), stamp=0)  # 範囲の外
    d.save(path)
    return path


def test_annots_over_region_removed(tmp_path):
    src, out = _make(tmp_path / "in.pdf"), tmp_path / "out.pdf"
    page = fitz.open(src)[0]
    regions = [{"page": 0, "x0": 90, "y0": 90, "x1": 260, "y1": 430,
                "pdfW": page.rect.width, "pdfH": page.rect.height}]
    warnings = process_file(src, out, [], regions=regions)
    o = fitz.open(out)[0]
    left = [(a.type[1], a.rect) for a in o.annots()]
    assert len(left) == 1 and left[0][1].x0 >= 399, left  # 範囲の外のスタンプだけ残る
    assert not list(o.widgets())
    assert any("重なっていた注釈" in w and "3件" in w for w in warnings), warnings
    assert any("手書き（インク）・スタンプの注釈が残っています" in w for w in warnings), warnings
    # 黒塗りした所に何も見えない（注釈も描いた状態で調べる）
    pix = o.get_pixmap(clip=fitz.Rect(100, 100, 250, 420), annots=True)
    assert set(pix.samples) <= {0}, "黒塗りの上に何か見えている"


def test_no_warning_without_picture_annots(tmp_path):
    d = fitz.open()
    d.new_page().insert_text((72, 72), "hello")
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, [])
    assert not any("注釈" in w for w in warnings), warnings
