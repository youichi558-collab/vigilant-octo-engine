"""PDF: 画像のうち、画面に見えていない部分（43周目）。

切り抜き（クリップ）・ページの外へのはみ出し・上に重ねた白い四角で隠れた画像の部分は、
画面に出ないが画像のデータには丸ごと残っていて、画像を取り出せば見えた
（Word でトリミングした画像を PDF にしたもの、ロゴを白い四角で隠したもの等）。
見えていない部分の画素を画像から消す（見た目は変わらない）。
"""
import io

import fitz
import pytest
from PIL import Image

from app import build_literal_rules
from mask_tool import process_file

RULES = build_literal_rules([("無関係な値", "《マスク》")])
RED, BLUE = (220, 20, 20), (20, 20, 220)


def _half_png() -> bytes:
    im = Image.new("RGB", (200, 100), BLUE)
    im.paste(RED, (0, 0, 100, 100))  # 左半分が隠したい部分
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue()


def _reds_in_images(path) -> int:
    d = fitz.open(path)
    total = 0
    for page in d:
        for img in page.get_images(full=True):
            pix = fitz.Pixmap(d, img[0])
            if pix.n - pix.alpha != 3:
                pix = fitz.Pixmap(fitz.csRGB, pix)
            s, n = pix.samples, pix.n
            total += sum(1 for i in range(0, len(s), n) if s[i] > 150 and s[i + 2] < 100)
    return total


def _render(path):
    return fitz.open(path)[0].get_pixmap(dpi=72).samples


def _with_content(make_content):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 60), "hello", fontname="helv")
    pg.insert_image(fitz.Rect(100, 100, 300, 200), stream=_half_png())
    c = pg.get_contents()[-1]
    d.update_stream(c, make_content(d.xref_stream(c)))
    return d


def _clip_right_half(data):
    # 画像を描く前に、右半分（x 200〜300）だけを見せる切り抜きを入れる
    return data.replace(b"q\n", b"q\n200 642 100 100 re W n\n", 1)


def _white_box_over_left(data):
    return data + b"\nq 1 1 1 rg 100 642 100 100 re f Q\n"


@pytest.mark.parametrize("name,fn", [("切り抜き", _clip_right_half), ("白い四角で隠す", _white_box_over_left)])
def test_hidden_part_of_image_removed(tmp_path, name, fn):
    d = _with_content(fn)
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert _reds_in_images(src) > 0, "前提: 隠れた部分が画像のデータに残っている"
    before = _render(src)
    warnings = process_file(src, out, RULES)
    assert _reds_in_images(out) == 0, "見えていない部分が画像に残っている"
    assert _render(out) == before, "見た目が変わった"
    assert any("見えていない部分" in w for w in warnings), warnings
    assert "hello" in fitz.open(out)[0].get_text()


def test_image_partly_outside_page(tmp_path):
    d = fitz.open()
    pg = d.new_page(width=300, height=300)
    pg.insert_image(fitz.Rect(-100, 50, 100, 150), stream=_half_png())  # 左半分が用紙の外
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert _reds_in_images(src) > 0
    before = _render(src)
    process_file(src, out, RULES)
    assert _reds_in_images(out) == 0
    assert _render(out) == before


def test_fully_visible_image_untouched(tmp_path):
    d = fitz.open()
    pg = d.new_page()
    xref = pg.insert_image(fitz.Rect(100, 100, 300, 200), stream=_half_png())
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, RULES)
    assert _reds_in_images(out) == _reds_in_images(src)
    assert not any("見えていない部分" in w for w in warnings), warnings


def test_same_image_twice_keeps_both_visible_parts(tmp_path):
    """同じ画像を2か所に置き、片方は左半分・片方は右半分だけ見せている場合、どちらも消さない"""
    d = fitz.open()
    pg = d.new_page()
    xref = pg.insert_image(fitz.Rect(100, 100, 300, 200), stream=_half_png())
    pg.insert_image(fitz.Rect(100, 300, 300, 400), xref=xref)
    contents = pg.get_contents()
    # 1つ目は右半分だけ、2つ目は左半分だけ見せる
    s0 = d.xref_stream(contents[-2]).replace(b"q\n", b"q\n200 642 100 100 re W n\n", 1)
    s1 = d.xref_stream(contents[-1]).replace(b"q\n", b"q\n100 442 100 100 re W n\n", 1)
    d.update_stream(contents[-2], s0)
    d.update_stream(contents[-1], s1)
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    before = _render(src)
    process_file(src, out, RULES)
    assert _render(out) == before, "見えていた部分が消えた"


def test_scan_page_and_clipped_page_mixed(tmp_path):
    """スキャンのような単純なページ（描かずに済ませる）と、切り抜いたページが混ざっていても隠れた所を消す"""
    d = fitz.open()
    p1 = d.new_page()
    full = Image.new("RGB", (100, 100), BLUE)
    buf = io.BytesIO()
    full.save(buf, "PNG")
    p1.insert_image(p1.rect, stream=buf.getvalue())
    d2 = _with_content(_clip_right_half)
    d.insert_pdf(d2)
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert _reds_in_images(src) > 0
    process_file(src, out, RULES)
    assert _reds_in_images(out) == 0


def test_clip_inside_form_xobject(tmp_path):
    """別の PDF のページを部分だけ貼り込んだ（フォームの中で切り抜かれた）画像も消す"""
    inner = fitz.open()
    ip = inner.new_page(width=200, height=100)
    ip.insert_image(ip.rect, stream=_half_png())
    d = fitz.open()
    pg = d.new_page()
    pg.show_pdf_page(fitz.Rect(100, 100, 200, 200), inner, 0, clip=fitz.Rect(100, 0, 200, 100))
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    assert _reds_in_images(src) > 0
    before = _render(src)
    process_file(src, out, RULES)
    assert _reds_in_images(out) == 0
    assert _render(out) == before
