"""EMF/WMF（Officeに貼ったExcelの表・Visio図などのベクタ画像）の黒塗り。
中身（文字・図形・説明文）を一切引き継がない、同じ大きさの黒い四角だけの画像に差し替える。"""
import gzip
import io
import re
import shutil
import struct
import subprocess
import zipfile

import pytest

from builders import make_docx, png_bytes, rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import _blacken_image_bytes, extract_xlsx_images, process_file


def make_emf(text: str, bounds=(0, 0, 199, 99)) -> bytes:
    """文字を1つ描くEMF。説明文（ファイルの見出し部分）にも同じ文字を入れる"""
    desc = (text + "\0\0").encode("utf-16-le")
    l, t, r, b = bounds
    s = text.encode("utf-16-le")
    s += b"\0" * (-len(s) % 4)
    # EMR_EXTTEXTOUTW
    body = struct.pack("<4iIff", l, t, r, b, 1, 1.0, 1.0)
    emrtext = struct.pack("<iiIIIiiiiI", l + 5, t + 5, len(text), 8 + len(body) + 40, 0, l, t, r, b, 0)
    rec = body + emrtext + s
    text_rec = struct.pack("<II", 84, 8 + len(rec)) + rec
    eof = struct.pack("<IIIII", 14, 20, 0, 16, 20)
    header_size = 108
    desc_pad = desc + b"\0" * (-len(desc) % 4)
    total = header_size + len(desc_pad) + len(text_rec) + len(eof)
    header = struct.pack("<II4i4iIIIIHHIIIiiii", 1, header_size + len(desc_pad),
                         l, t, r, b, 0, 0, (r - l) * 26, (b - t) * 26,
                         0x464D4520, 0x10000, total, 3, 1, 0,
                         len(desc) // 2, header_size, 0, 1920, 1080, 508, 286)
    header += b"\0" * (header_size - len(header))
    return header + desc_pad + text_rec + eof


def make_wmf(text: str) -> bytes:
    """文字を1つ描く placeable WMF（文字は Shift_JIS）"""
    s = text.encode("cp932")
    s_pad = s + b"\0" * (len(s) % 2)
    words = [0x9AC6, 0xCDD7]  # 実際は little-endian の DWORD
    apm = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, 2000, 1000, 1440, 0)
    chk = 0
    for (w,) in struct.iter_unpack("<H", apm[:20]):
        chk ^= w
    apm += struct.pack("<H", chk)
    textout = struct.pack("<IHH", (8 + len(s_pad) + 4) // 2, 0x0521, len(s)) + s_pad + struct.pack("<hh", 100, 100)
    eof = struct.pack("<IH", 3, 0)
    total_words = 9 + (len(textout) + len(eof)) // 2
    header = struct.pack("<HHHIHIH", 1, 9, 0x0300, total_words, 0, len(textout) // 2, 0)
    return apm + header + textout + eof


VECTORS = {
    "emf": lambda s: make_emf(s),
    "wmf": lambda s: make_wmf(s),
    "emz": lambda s: gzip.compress(make_emf(s)),
}


@pytest.mark.parametrize("kind", list(VECTORS))
def test_vector_blackened_without_content(kind, secrets):
    raw = VECTORS[kind](secrets[0])
    out = _blacken_image_bytes(raw)
    assert out is not None
    data = gzip.decompress(out) if kind == "emz" else out
    for enc in ("utf-16-le", "cp932", "utf-8"):
        assert secrets[0].encode(enc) not in data
    if kind in ("emf", "emz"):
        assert data[40:44] == b" EMF"
        # 大きさ（bounds/frame）は元のまま
        assert struct.unpack("<4i", data[8:24]) == (0, 0, 199, 99)
    else:
        assert struct.unpack("<I", data[:4])[0] == 0x9AC6CDD7
        assert struct.unpack("<4h", data[6:14]) == (0, 0, 2000, 1000)


@pytest.mark.skipif(not shutil.which("soffice"), reason="LibreOffice が無い")
@pytest.mark.parametrize("kind", ["emf", "wmf"])
def test_vector_renders_black(tmp_path, kind, secrets):
    """差し替えた画像が実際に黒い四角として描かれること（LibreOfficeで描画して確かめる）"""
    from PIL import Image
    src = tmp_path / f"x.{kind}"
    src.write_bytes(_blacken_image_bytes(VECTORS[kind](secrets[0])))
    subprocess.run(["soffice", "--headless", "--convert-to", "png", "--outdir", str(tmp_path), str(src)],
                   check=True, capture_output=True, timeout=120)
    # LibreOffice は用紙の中央に実寸で描く。黒い部分が、元と同じ縦横比（2:1）の
    # 隙間のない四角になっていることを確かめる
    im = Image.open(tmp_path / "x.png").convert("L")
    mask = im.point(lambda v: 255 if v < 40 else 0)
    box = mask.getbbox()
    assert box, "黒い部分が描かれていない"
    bw, bh = box[2] - box[0], box[3] - box[1]
    assert bw > 50 and 1.8 < bw / bh < 2.2
    filled = mask.crop(box).histogram()[255]
    assert filled > 0.95 * bw * bh


def _docx_with_vector(path, secrets, kind):
    make_docx(path, dict(zip(("company", "person", "phone", "equip"), secrets)))
    from docx import Document
    doc = Document(str(path))
    doc.add_paragraph().add_run().add_picture(io.BytesIO(png_bytes()))
    doc.save(str(path))
    with zipfile.ZipFile(path) as z:
        png_name = next(n for n in z.namelist() if n.startswith("word/media/") and n.endswith(".png")
                        and z.read(n) == png_bytes())
    new_name = png_name[:-4] + "." + kind
    rewrite_zip(path, {
        "word/_rels/document.xml.rels": lambda x: x.replace(png_name[len("word/"):], new_name[len("word/"):]),
        "[Content_Types].xml": lambda x: x.replace(
            "</Types>", f'<Default Extension="{kind}" ContentType="image/x-{kind}"/></Types>'),
    }, add=None)
    with zipfile.ZipFile(path) as z:
        items = [(n, z.read(n)) for n in z.namelist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items:
            if n == png_name:
                z.writestr(new_name, VECTORS[kind](secrets[3]))
            else:
                z.writestr(n, d)
    return new_name


@pytest.mark.parametrize("kind", ["emf", "wmf"])
def test_docx_vector_image_selectable_and_blackened(tmp_path, secrets, rules, kind):
    src = tmp_path / "in.docx"
    part = _docx_with_vector(src, secrets, kind)
    images = {i["part"]: i for i in extract_xlsx_images(io.BytesIO(src.read_bytes()))}
    assert images[part]["maskable"]  # 選べる
    assert images[part]["format"] == kind.upper()
    out = tmp_path / "out.docx"
    process_file(src, out, rules, image_parts=[part])
    assert ooxml_leaks(out, secrets) == {}  # 画像の中の文字も消えている


def test_emf_thumbnail_blackened(tmp_path, secrets, rules):
    """Word がファイル一覧用に作るプレビュー（docProps/thumbnail.emf）も黒くする"""
    src = tmp_path / "in.docx"
    make_docx(src, dict(zip(("company", "person", "phone", "equip"), secrets)))
    with zipfile.ZipFile(src, "a") as z:
        z.writestr("docProps/thumbnail.emf", make_emf(secrets[1]))
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}
