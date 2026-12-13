"""線で描いた文字（56周目）。

CAD の図面を PDF にすると、SHX 文字（AutoCAD の線のフォント）は文字ではなく線の集まりになる。
アウトライン化した文字も同じ。文字として読めないので、値が入っていても検出も検査もできず、
黙って通っていた。ありそうなページを知らせる。
"""
import fitz

from mask_tool import process_file


def _stroke_letters(page, n=150):
    """1文字を数本の短い線で描く（SHX 文字のような線の文字）"""
    shape = page.new_shape()
    for k in range(n):
        x, y = 50 + (k % 40) * 12, 100 + (k // 40) * 20
        for dx0, dy0, dx1, dy1 in ((0, 0, 4, 0), (4, 0, 4, 5), (4, 5, 0, 5), (0, 5, 0, 0), (0, 2, 4, 2), (2, 0, 2, 5)):
            shape.draw_line((x + dx0, y + dy0), (x + dx1, y + dy1))
    shape.finish(color=(0, 0, 0), width=0.5)
    shape.commit()


def test_stroked_text_warned(tmp_path):
    d = fitz.open()
    p = d.new_page()
    p.insert_text((72, 60), "TITLE")
    _stroke_letters(p)
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, [])
    assert any("線で描いた文字" in w and "ページ 1" in w for w in warnings), warnings


def test_ordinary_drawing_not_warned(tmp_path):
    d = fitz.open()
    p = d.new_page()
    p.insert_text((72, 60), "TITLE")
    for k in range(40):  # 長い線の図（枠・配管）
        p.draw_line((50, 100 + k * 10), (500, 100 + k * 10))
    p.draw_rect(fitz.Rect(40, 90, 520, 520))
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, [])
    assert not any("線で描いた文字" in w for w in warnings), warnings
