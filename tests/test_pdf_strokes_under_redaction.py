"""黒塗りした範囲の中の細い線（57周目）。

MuPDF は線（ストローク）を、線の太さの約10倍の余白を含めて「範囲に覆われたか」を判定する。
そのため範囲にすっぽり入った細い線（線で描いた文字・線のロゴ・手書き風の署名）が消えず、
黒い四角の下に残っていた（四角を外す・中身を取り出すと見える）。範囲に入った線は消し、
範囲をまたぐ線（表の罫線等）と範囲の外の線は残す。
"""
import fitz

from mask_tool import process_file

R = fitz.Rect(100, 100, 220, 120)


def _make(path):
    d = fitz.open()
    p = d.new_page()
    p.insert_text((72, 60), "TITLE")
    p.draw_line((105, 105), (200, 115), width=0.8)       # 範囲の中（消す）
    p.draw_line((50, 110), (500, 110), width=0.5)        # 範囲をまたぐ罫線（残す）
    p.draw_line((240, 105), (300, 115), width=0.8)       # 範囲のすぐ外（残す）
    d.save(path)
    return path


def _lines(page):
    return [tuple(round(v) for v in d["rect"]) for d in page.get_cdrawings() if d.get("type") == "s"]


def test_strokes_inside_region_removed(tmp_path):
    src, out = _make(tmp_path / "in.pdf"), tmp_path / "out.pdf"
    page = fitz.open(src)[0]
    regions = [{"page": 0, "x0": R.x0, "y0": R.y0, "x1": R.x1, "y1": R.y1,
                "pdfW": page.rect.width, "pdfH": page.rect.height}]
    process_file(src, out, [], regions=regions)
    lines = _lines(fitz.open(out)[0])
    assert (105, 105, 200, 115) not in lines, "範囲の中の線が黒い四角の下に残っている"
    assert (50, 110, 500, 110) in lines, "範囲をまたぐ罫線まで消えた"
    assert (240, 105, 300, 115) in lines, "範囲の外の線まで消えた"
    assert "TITLE" in fitz.open(out)[0].get_text()
