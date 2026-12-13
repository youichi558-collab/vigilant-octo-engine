"""Word・Excel・PowerPoint に貼った図（EMF・WMF・SVG）の中の文字（65周目）。

図面（CAD）・Visio・Excel の表を「図として貼り付け」ると EMF になり、表題欄の客先名・
担当者名が文字のまま入る（UTF-16 / Shift_JIS）。埋め込んだ Excel の表示用の図も EMF。
SVG（Office のアイコン・ロゴ）は XML の文字。どれも画像として素通りし、マスク後検査も見ていなかった。
"""
import struct
import zipfile

import pytest

from app import build_literal_rules
from builders import make_docx, make_emf, make_wmf, put_media
from leak_check import ooxml_leaks
from mask_tool import _vector_text, audit_file, process_file

VALUE = "瑞穂野ケミカル"
RULES = build_literal_rules([(VALUE, "《マスク》")])
SECRETS = {"company": "X社", "person": "Y", "phone": "0", "equip": "E"}


def _emf_texts(data: bytes) -> str:
    """独立した確認: EMF の文字の記録（EXTTEXTOUTW/A と EMF+ DrawString）の文字をつなぐ"""
    out, pos = [], 0
    while pos + 8 <= len(data):
        typ, size = struct.unpack("<II", data[pos:pos + 8])
        if size < 8:
            break
        rec = data[pos:pos + size]
        if typ in (83, 84):
            n, off = struct.unpack("<II", rec[44:52])
            raw = rec[off:off + (2 * n if typ == 84 else n)]
            out.append(raw.decode("utf-16-le" if typ == 84 else "cp932", "ignore"))
        elif typ == 70 and rec[12:16] == b"EMF+":
            n = struct.unpack("<I", rec[16 + 12 + 8:16 + 12 + 12])[0]
            out.append(rec[16 + 12 + 28:16 + 12 + 28 + 2 * n].decode("utf-16-le", "ignore"))
        pos += size
    return "".join(out)


def _wmf_texts(data: bytes) -> str:
    out, pos = [], 22 + 18
    while pos + 6 <= len(data):
        size, fn = struct.unpack("<IH", data[pos:pos + 6])
        if size < 3:
            break
        rec = data[pos:pos + 2 * size]
        if fn == 0x0521:
            n = struct.unpack("<H", rec[6:8])[0]
            out.append(rec[8:8 + n].decode("cp932", "ignore"))
        elif fn == 0x0A32:
            n = struct.unpack("<H", rec[10:12])[0]
            out.append(rec[14:14 + n].decode("cp932", "ignore"))
        pos += 2 * size
    return "|".join(out)


def _docx_with_picture(path, secrets):
    import io
    from docx import Document
    from builders import png_bytes
    make_docx(path, secrets)
    d = Document(str(path))
    d.add_picture(io.BytesIO(png_bytes()))
    d.save(str(path))


def _doc_with(tmp_path, suffix, name, data, ctype):
    from builders import make_pptx, make_xlsx
    src = tmp_path / f"in{suffix}"
    {".docx": _docx_with_picture, ".xlsx": make_xlsx, ".pptx": make_pptx}[suffix](src, SECRETS)
    part = put_media(src, name, data, ctype)
    return src, part


@pytest.mark.parametrize("texts", [
    [("w", f"納入先 {VALUE} 御中")],
    [("a", f"納入先 {VALUE} 御中")],
    [("w", "納入先 "), ("g", VALUE), ("w", " 御中")],
    [("p", f"{VALUE} 様")],
], ids=["utf16", "sjis", "glyphs", "emfplus"])
@pytest.mark.parametrize("suffix", [".docx", ".pptx", ".xlsx"])
def test_emf_text_masked(tmp_path, texts, suffix):
    emf = make_emf(texts + [("w", "図番 A-100")])
    assert VALUE in _emf_texts(emf)
    src, part = _doc_with(tmp_path, suffix, "image9.emf", emf, "image/x-emf")
    assert audit_file(src.name, src.read_bytes(), [VALUE]), "マスク後検査が見つけられない"
    out = tmp_path / f"out{suffix}"
    warnings = process_file(src, out, RULES)
    data = zipfile.ZipFile(out).read(part)
    assert VALUE not in _emf_texts(data)
    assert "図番 A-100" in _emf_texts(data), "値でない文字まで消えた"
    assert data[:4] == b"\x01\x00\x00\x00" and len(data) == len(emf), "図の形が変わった"
    assert ooxml_leaks(out, [VALUE]) == {}
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []
    assert any("図（EMF・WMF" in w for w in warnings), warnings


def test_wmf_text_masked(tmp_path):
    wmf = make_wmf(f"{VALUE} 御中")
    assert VALUE in _wmf_texts(wmf)
    src, part = _doc_with(tmp_path, ".docx", "image9.wmf", wmf, "image/x-wmf")
    assert audit_file(src.name, src.read_bytes(), [VALUE])
    out = tmp_path / "out.docx"
    process_file(src, out, RULES)
    data = zipfile.ZipFile(out).read(part)
    assert VALUE not in _wmf_texts(data) and "御中" in _wmf_texts(data), _wmf_texts(data)
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []


@pytest.mark.parametrize("suffix", [".docx", ".pptx"])
def test_svg_text_masked(tmp_path, suffix):
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="200" height="40"><title>{VALUE} ロゴ</title>'
           f'<text x="0" y="20">株式会社<tspan>瑞穂野</tspan>ケミカル</text>'
           f'<g aria-label="{VALUE}"><path d="M0 0h10"/></g></svg>').encode()
    src, part = _doc_with(tmp_path, suffix, "image9.svg", svg, "image/svg+xml")
    assert audit_file(src.name, src.read_bytes(), [VALUE])
    out = tmp_path / f"out{suffix}"
    process_file(src, out, RULES)
    text = zipfile.ZipFile(out).read(part).decode()
    import re
    assert VALUE not in re.sub(r"<[^>]*>", "", text) and VALUE not in text, text
    assert text.startswith("<svg") and "<path" in text
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []


def test_emf_value_in_unknown_record_blackens_figure(tmp_path):
    # 文字の記録として読めない所（知らない形の記録・コメント）にある値は、図ごと黒塗りにする
    emf = make_emf([("w", "図番 A-100")])
    junk = b"\0\0\0\0" + VALUE.encode("utf-16-le")
    junk += b"\0" * (-len(junk) % 4)
    rec = struct.pack("<II", 70, 8 + len(junk)) + junk  # 中身の分からないコメント
    emf = emf[:88] + rec + emf[88:]
    emf = emf[:48] + struct.pack("<I", len(emf)) + emf[52:]
    src, part = _doc_with(tmp_path, ".pptx", "image9.emf", emf, "image/x-emf")
    assert audit_file(src.name, src.read_bytes(), [VALUE])
    out = tmp_path / "out.pptx"
    warnings = process_file(src, out, RULES)
    assert ooxml_leaks(out, [VALUE]) == {}
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []
    assert any("図全体を黒塗り" in w for w in warnings), warnings


@pytest.mark.parametrize("kind", ["emz", "wmz"])
def test_compressed_figure_masked_not_emptied(tmp_path, kind):
    # 古い Office・Excel から貼った図は圧縮した形（.emz・.wmz）。空にせず、中の文字をマスクする（66周目）
    import gzip
    plain = make_emf([("w", f"{VALUE} 御中")]) if kind == "emz" else make_wmf(f"{VALUE} 御中")
    src, part = _doc_with(tmp_path, ".pptx", f"image9.{kind}", gzip.compress(plain), f"image/x-{kind}")
    assert audit_file(src.name, src.read_bytes(), [VALUE]), "マスク後検査が見つけられない"
    out = tmp_path / "out.pptx"
    warnings = process_file(src, out, RULES)
    data = gzip.decompress(zipfile.ZipFile(out).read(part))
    texts = _emf_texts(data) if kind == "emz" else _wmf_texts(data)
    assert VALUE not in texts and "御中" in texts, texts
    assert len(data) == len(plain)
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []
    assert not any("空にしました" in w for w in warnings), warnings


def test_emf_glyph_index_text_warned(tmp_path):
    # 文字でなく字形の番号で書いた文字（ETO_GLYPH_INDEX）は読めないので、黙って通さず知らせる（78周目）
    emf = bytearray(make_emf([("w", "ABCD")]))
    opts_at = 88 + 52  # 最初の EXTTEXTOUTW の EMRTEXT.fOptions
    emf[opts_at:opts_at + 4] = struct.pack("<I", 0x0010)
    src, part = _doc_with(tmp_path, ".pptx", "image9.emf", bytes(emf), "image/x-emf")
    warnings = process_file(src, tmp_path / "out.pptx", RULES)
    assert any("字形の番号" in w for w in warnings), warnings


def test_emf_plain_text_no_glyph_warning(tmp_path):
    src, part = _doc_with(tmp_path, ".pptx", "image9.emf", make_emf([("w", "図番 A-100")]), "image/x-emf")
    warnings = process_file(src, tmp_path / "out.pptx", RULES)
    assert not any("字形の番号" in w for w in warnings), warnings


def _emf_with_description(desc: str) -> bytes:
    import struct
    base = make_emf([("w", "図面")])
    hdr = bytearray(base[:88])
    d = (desc + "\0\0").encode("utf-16-le")
    d += b"\0" * (-len(d) % 4)
    struct.pack_into("<I", hdr, 4, 88 + len(d))
    struct.pack_into("<II", hdr, 60, len(d) // 2, 88)
    struct.pack_into("<I", hdr, 48, len(base) + len(d))
    return bytes(hdr) + d + base[88:]


@pytest.mark.parametrize("compressed", [False, True])
def test_emf_description_path_removed(tmp_path, compressed):
    """EMF の見出しの説明（作ったソフトと元のファイルのフルパス。ユーザー名が入る）は、値に関係なく消す（94周目）"""
    import gzip
    emf = _emf_with_description("AutoCAD\0C:\\Users\\yamada\\Desktop\\図面.dwg")
    data, name, ctype = ((gzip.compress(emf), "image1.emz", "image/x-emz") if compressed
                         else (emf, "image1.emf", "image/x-emf"))
    src, part = _doc_with(tmp_path, ".docx", name, data, ctype)
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, build_literal_rules([("無関係", "《マスク》")]))
    got = zipfile.ZipFile(out).read(part)
    got = gzip.decompress(got) if compressed else got
    assert "yamada".encode("utf-16-le") not in got
    assert _vector_text(got).find("図面") >= 0, "図の文字は残す"
    assert not any("■ で塗りつぶしました" in w for w in warnings), warnings
