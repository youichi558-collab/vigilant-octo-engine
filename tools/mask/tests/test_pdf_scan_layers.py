"""スキャンPDF（画像＋透明な文字の層）と、非表示レイヤー（オプションコンテンツ）"""
import io

import fitz
import pytest
from PIL import Image, ImageDraw, ImageFont

from leak_check import pdf_leaks
from builders import png_bytes
from mask_tool import audit_pdf, process_file, scan_pdf_candidates

FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
# スキャン画像に日本語を描くためのフォント。無い環境（Windows等）ではスキャンPDFのテストを飛ばす
needs_font = pytest.mark.skipif(not __import__("os").path.exists(FONT), reason="日本語フォント(wqy)が無い")
LINES = [(72, 100), (72, 160)]  # 各行の左下（PDFの座標、pt）
SIZE = 16


def make_scanned_pdf(path, secrets, text_under_image=False):
    """紙をスキャンしてOCRをかけたPDFと同じ形: ページ全体の画像の上に、透明な文字を重ねる。
    text_under_image=True は、文字の層を画像の下に置く形（スキャナによってはこちら）"""
    scale = 2  # 144dpi 相当
    w, h = 595, 842
    im = Image.new("RGB", (w * scale, h * scale), "white")
    draw = ImageDraw.Draw(im)
    font = ImageFont.truetype(FONT, SIZE * scale)
    texts = [f"{secrets[0]} 御中", f"TEL {secrets[2]}"]
    for (x, y), t in zip(LINES, texts):
        draw.text((x * scale, (y - SIZE) * scale), t, fill="black", font=font)
    buf = io.BytesIO()
    im.save(buf, "PNG")
    doc = fitz.open()
    page = doc.new_page(width=w, height=h)
    if not text_under_image:
        page.insert_image(page.rect, stream=buf.getvalue())
    for (x, y), t in zip(LINES, texts):
        page.insert_text((x, y - 2), t, fontname="japan", fontsize=SIZE,
                         render_mode=0 if text_under_image else 3)  # 透明な文字
    if text_under_image:
        page.insert_image(page.rect, stream=buf.getvalue())  # 文字の層を覆い隠す
    doc.save(str(path))
    return path, texts


def printed_rect(text, secret, line):
    """画像に印字した文字のうち、値の部分が実際に写っている範囲（PDFの座標）"""
    scale = 2
    font = ImageFont.truetype(FONT, SIZE * scale)
    x, y = LINES[line]
    start = text.index(secret)
    left = font.getlength(text[:start]) / scale
    right = font.getlength(text[:start + len(secret)]) / scale
    return fitz.Rect(x + left, y - SIZE + 2, x + right, y - 2)


def _dark_ratio(pdf, rect):
    doc = fitz.open(str(pdf))
    pix = doc[0].get_pixmap(dpi=72, clip=rect)
    im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
    doc.close()
    hist = im.histogram()
    return sum(hist[:60]) / max(1, sum(hist))


@needs_font
@pytest.mark.parametrize("under", [False, True], ids=["text-over-image", "text-under-image"])
def test_scanned_pdf_text_layer_and_pixels(tmp_path, secrets, rules, under):
    src, texts = make_scanned_pdf(tmp_path / "scan.pdf", secrets, text_under_image=under)
    assert pdf_leaks(src, secrets)  # 前提: 透明な文字の層から値が読める
    out = tmp_path / "out.pdf"
    process_file(src, out, rules)
    assert pdf_leaks(out, secrets) == {}
    # 画像の該当箇所も塗られている（文字の層だけ消して画像の字が見えたままにしない）。
    # OCRの文字の層は画像の字と位置が少しずれるのが普通なので、印字された位置で確かめる
    assert _dark_ratio(out, printed_rect(texts[0], secrets[0], 0)) > 0.9
    assert _dark_ratio(out, printed_rect(texts[1], secrets[2], 1)) > 0.9
    # 関係ない所（ページ下半分）は白いまま
    assert _dark_ratio(out, fitz.Rect(72, 500, 400, 700)) < 0.05


@needs_font
def test_scanned_pdf_found_by_candidate_scan(tmp_path, secrets):
    src, _ = make_scanned_pdf(tmp_path / "scan.pdf", secrets)
    values = [c["value"] for c in scan_pdf_candidates(src.read_bytes())]
    assert any(secrets[0] in v for v in values)


def make_layered_pdf(path, secrets, visible: bool):
    """図面でよく使う「表示を切り替えられる層」に値を置く"""
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "図面 表題欄", fontname="japan", fontsize=11)
    ocg = doc.add_ocg("客先情報", on=visible)
    page.insert_text((72, 120), f"{secrets[0]} {secrets[3]}", fontname="japan", fontsize=11, oc=ocg)
    doc.save(str(path))
    return path


@pytest.mark.parametrize("visible", [True, False], ids=["shown-layer", "hidden-layer"])
def test_layer_text_masked(tmp_path, secrets, rules, visible):
    src = make_layered_pdf(tmp_path / "layer.pdf", secrets, visible)
    assert pdf_leaks(src, secrets)  # 前提
    out = tmp_path / "out.pdf"
    process_file(src, out, rules)
    assert pdf_leaks(out, secrets) == {}


def test_hidden_layer_found_by_scan_and_audit(tmp_path, secrets, rules):
    src = make_layered_pdf(tmp_path / "layer.pdf", secrets, visible=False)
    values = [c["value"] for c in scan_pdf_candidates(src.read_bytes())]
    assert any(secrets[0] in v for v in values)
    flagged = audit_pdf(src, [secrets[0]], rules)
    assert flagged  # 未処理なら検査が指摘する


def test_layer_on_off_state_kept(tmp_path, secrets, rules):
    """マスクのために一時的に全部表示にしても、保存するファイルの表示状態は元のまま"""
    src = make_layered_pdf(tmp_path / "layer.pdf", secrets, visible=False)
    out = tmp_path / "out.pdf"
    process_file(src, out, rules)
    doc = fitz.open(str(out))
    assert [v["on"] for v in doc.get_ocgs().values()] == [False]
    assert "図面 表題欄" in doc[0].get_text()


def _rewrite_layers(path, ocprops, usage=None):
    doc = fitz.open(str(path))
    doc.xref_set_key(doc.pdf_catalog(), "OCProperties", ocprops)
    if usage:
        ocg = list(doc.get_ocgs())[0]
        doc.xref_set_key(ocg, "Usage", usage)
    out = path.with_name(path.stem + "_2.pdf")
    doc.save(str(out))
    return out


@pytest.mark.parametrize("kind", ["unlisted", "print-only"])
def test_unusual_hidden_layers(tmp_path, secrets, rules, kind):
    """層の一覧に載っていない非表示レイヤー・印刷したときだけ出るレイヤー"""
    src = make_layered_pdf(tmp_path / "layer.pdf", secrets, visible=False)
    ocg = list(fitz.open(str(src)).get_ocgs())[0]
    if kind == "unlisted":
        src = _rewrite_layers(src, f"<</OCGs[{ocg} 0 R]/D<</ON[]/OFF[{ocg} 0 R]/Order[]/RBGroups[]>>>>")
    else:
        src = _rewrite_layers(
            src, f"<</OCGs[{ocg} 0 R]/D<</ON[]/OFF[{ocg} 0 R]/Order[{ocg} 0 R]"
                 f"/AS[<</Event/Print/OCGs[{ocg} 0 R]/Category[/Print]>>]>>>>",
            "<</Print<</PrintState/ON>>/View<</ViewState/OFF>>>>")
    assert pdf_leaks(src, secrets)  # 前提
    out = tmp_path / "out.pdf"
    process_file(src, out, rules)
    assert pdf_leaks(out, secrets) == {}


@needs_font
def test_scanned_pages_warned(tmp_path, secrets, rules):
    """画像だけのページ（OCR無し）は自動で隠せない。OCRありでも画像の字は検査できない。黙って通さない"""
    src, _ = make_scanned_pdf(tmp_path / "scan.pdf", secrets)
    doc = fitz.open(str(src))
    blank = doc.new_page()  # 2ページ目: 文字の層の無いスキャン画像だけのページ
    blank.insert_image(blank.rect, stream=png_bytes((200, 280), (250, 250, 250)))
    plain = doc.new_page()  # 3ページ目: 普通の文字だけのページ
    plain.insert_text((72, 72), "仕様", fontname="japan", fontsize=11)
    doc.save(str(tmp_path / "scan2.pdf"))
    warnings = process_file(tmp_path / "scan2.pdf", tmp_path / "out.pdf", rules)
    no_text = [w for w in warnings if "文字の層が無い" in w]
    ocr = [w for w in warnings if "画像に写った文字" in w]
    assert len(no_text) == 1 and "（ページ 2）" in no_text[0]
    assert len(ocr) == 1 and "（ページ 1）" in ocr[0]  # 普通の文字だけの3ページ目は含まない
