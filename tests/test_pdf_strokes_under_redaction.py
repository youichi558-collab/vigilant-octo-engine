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


def _region(page, rect):
    return [{"page": 0, "x0": rect.x0, "y0": rect.y0, "x1": rect.x1, "y1": rect.y1,
             "pdfW": page.rect.width, "pdfH": page.rect.height}]


def test_outlined_text_partly_covered_removed(tmp_path):
    """アウトライン化した文字の1語（塗りの図形1つ）が範囲から少しはみ出していても、範囲の中の文字は残さない"""
    d = fitz.open()
    p = d.new_page()
    shape = p.new_shape()
    for k in range(8):  # 1つの図形に8文字ぶんの塗りの形
        x = 100 + k * 12
        shape.draw_polyline([(x, 100), (x + 8, 100), (x + 4, 112), (x, 100)])
    shape.finish(fill=(0, 0, 0), color=None)
    shape.commit()
    p.draw_rect(fitz.Rect(20, 20, 575, 820), color=(0, 0, 0), width=0.5)  # ページの枠（残す）
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    box = fitz.Rect(98, 98, 180, 114)  # 最後の1文字は範囲の外
    warnings = process_file(src, out, [], regions=_region(fitz.open(src)[0], box))
    o = fitz.open(out)[0]
    rects = [tuple(round(v) for v in dr["rect"]) for dr in o.get_cdrawings() if dr.get("type") == "f"]
    assert not any(r[0] < 180 and r[2] > 100 and r[1] < 114 for r in rects if r != (98, 98, 180, 114)), rects  # 範囲の中の文字は消えた
    assert any(r[0] >= 180 and r[2] <= 193 for r in rects), "範囲の外の文字まで消えた"
    assert (20, 20, 575, 820) in [tuple(round(v) for v in dr["rect"]) for dr in o.get_cdrawings()], "ページの枠まで消えた"
    assert not any("はみ出す線" in w for w in warnings), warnings


def test_large_path_kept_and_warned(tmp_path):
    """ページ全体にわたる図形（中身を持つもの）は残し、四角の下に残ることを知らせる"""
    d = fitz.open()
    p = d.new_page()
    p.draw_polyline([(30, 30), (560, 40), (40, 800), (550, 790)], color=(0, 0, 0), width=0.5)
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, [], regions=_region(fitz.open(src)[0], fitz.Rect(200, 300, 260, 330)))
    assert fitz.open(out)[0].get_cdrawings(), "大きな図形まで消えた"
    assert any("はみ出す線" in w for w in warnings), warnings


def test_background_box_not_warned(tmp_path):
    """背景・表の枠の四角（範囲を含む四角1つ）は、塗る部分が一様な色なので残して知らせない"""
    d = fitz.open()
    p = d.new_page()
    p.draw_rect(p.rect, fill=(0.9, 0.9, 1), color=None)
    p.insert_text((100, 100), "hello")
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, [], regions=_region(fitz.open(src)[0], fitz.Rect(90, 85, 160, 105)))
    assert not any("はみ出す線" in w for w in warnings), warnings
    assert fitz.open(out)[0].get_cdrawings()


def test_stroked_letters_partly_covered(tmp_path):
    """線で描いた文字の1行（線の図形1つ）を一部だけ囲んだら、囲んだ文字の線は消え、外の文字は残る"""
    d = fitz.open()
    p = d.new_page()
    shape = p.new_shape()
    for k in range(12):
        x = 100 + k * 12
        shape.draw_line((x, 100), (x + 8, 112))
        shape.draw_line((x + 8, 100), (x, 112))
    shape.finish(color=(0, 0, 0), width=0.6)
    shape.commit()
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    box = fitz.Rect(98, 98, 160, 114)
    process_file(src, out, [], regions=_region(fitz.open(src)[0], box))
    o = fitz.open(out)[0]
    strokes = [fitz.Rect(dr["rect"]) for dr in o.get_cdrawings() if dr.get("type") == "s"]
    assert strokes, "範囲の外の文字まで消えた"
    assert all(r.x0 >= 160 for r in strokes), [tuple(r) for r in strokes]
