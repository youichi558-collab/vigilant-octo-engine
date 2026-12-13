"""PDF: ページの描画にも文字列にも出てこない「データの入れ物」に残る値。

- ページの縮小画像（/Thumb）: マスク前のページの絵がそのまま残る（ビューアのサムネイル欄に出る）
- アプリの非公開データ（/PieceInfo。Illustrator の AIPrivateData 等）: 編集用に元の図を丸ごと持つ
- ページ・画像ごとのXMP（/Metadata。文書全体のXMPとは別）
- XFAフォーム（/AcroForm/XFA。フォームの中身をXMLで持つ）
これらはストリーム（圧縮されたデータ）なので、全オブジェクトの文字列の掃除にかからず、
マスク後検査も独立チェックも見ていなかった（26周目で発見）。
"""
import fitz
import pytest

from app import build_literal_rules
from leak_check import pdf_leaks
from mask_tool import audit_pdf, process_file

VALUES = ["瑞穂野ケミカル", "鈴木一郎", "MIZUHONO"]
BODY = "MIZUHONO 瑞穂野ケミカル 鈴木一郎"


def _stream(d, data: bytes, extra: str = "") -> int:
    n = d.get_new_xref()
    d.update_object(n, f"<< {extra} >>")
    d.update_stream(n, data)
    return n


def _thumb(d, pg):
    # 縮小画像に写っているのは絵なので文字では見つからない。キーが無くなったかで判定する
    pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 8, 8), False)
    n = _stream(d, pix.samples, "/Width 8 /Height 8 /ColorSpace /DeviceRGB /BitsPerComponent 8")
    d.xref_set_key(pg.xref, "Thumb", f"{n} 0 R")


def _pieceinfo_page(d, pg):
    n = _stream(d, BODY.encode("utf-8"))
    d.xref_set_key(pg.xref, "PieceInfo",
                   f"<< /Illustrator << /LastModified (D:20240101) /Private << /AIPrivateData1 {n} 0 R >> >> >>")


def _pieceinfo_catalog(d, pg):
    n = _stream(d, BODY.encode("utf-16-be"))
    d.xref_set_key(d.pdf_catalog(), "PieceInfo", f"<< /App << /LastModified (D:2024) /Private {n} 0 R >> >>")


def _page_xmp(d, pg):
    xmp = f'<x:xmpmeta xmlns:x="adobe:ns:meta/"><dc:creator>{BODY}</dc:creator></x:xmpmeta>'
    n = _stream(d, xmp.encode("utf-8"), "/Type /Metadata /Subtype /XML")
    d.xref_set_key(pg.xref, "Metadata", f"{n} 0 R")


def _image_xmp(d, pg):
    from builders import png_bytes
    xref = pg.insert_image(fitz.Rect(300, 60, 380, 100), stream=png_bytes())
    xmp = f'<x:xmpmeta xmlns:x="adobe:ns:meta/"><dc:title>{BODY}</dc:title></x:xmpmeta>'
    n = _stream(d, xmp.encode("utf-8"), "/Type /Metadata /Subtype /XML")
    d.xref_set_key(xref, "Metadata", f"{n} 0 R")


def _xfa(d, pg):
    w = fitz.Widget()
    w.field_name = "f1"
    w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
    w.rect = fitz.Rect(72, 100, 200, 120)
    w.field_value = "ok"
    pg.add_widget(w)
    n = _stream(d, f"<xdp:xdp><field name='f1'><value>{BODY}</value></field></xdp:xdp>".encode("utf-8"))
    d.xref_set_key(d.pdf_catalog(), "AcroForm/XFA", f"{n} 0 R")


CASES = {"ページの非公開データ": _pieceinfo_page, "文書の非公開データ(UTF-16)": _pieceinfo_catalog,
         "ページのXMP": _page_xmp, "画像のXMP": _image_xmp, "XFAフォーム": _xfa}


def _make(path, fn):
    d = fitz.open()
    pg = d.new_page()
    pg.insert_text((72, 72), "本文 hello", fontsize=12, fontname="japan")
    fn(d, pg)
    d.save(path)
    d.close()
    return path


def _mask(src, out):
    return process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))


@pytest.mark.parametrize("case", list(CASES))
def test_private_data_removed(tmp_path, case):
    src = _make(tmp_path / "in.pdf", CASES[case])
    assert pdf_leaks(src, VALUES), "前提: 独立チェックが入力の値を見つけられる"
    assert audit_pdf(src, VALUES), "マスク後検査が、この場所の値を見つけられない"
    out = tmp_path / "out.pdf"
    warnings = _mask(src, out)
    assert pdf_leaks(out, VALUES) == {}
    assert audit_pdf(out, VALUES) == []
    assert any("取り除きました" in w for w in warnings), warnings
    d = fitz.open(out)
    assert "hello" in d[0].get_text(), "本文が壊れた"


def test_page_thumbnail_removed(tmp_path):
    src = _make(tmp_path / "in.pdf", _thumb)
    out = tmp_path / "out.pdf"
    warnings = _mask(src, out)
    d = fitz.open(out)
    assert all(d.xref_get_key(p.xref, "Thumb")[0] == "null" for p in d), "ページの縮小画像が残っている"
    assert any("縮小画像" in w for w in warnings), warnings


def test_no_warning_without_private_data(tmp_path):
    src = _make(tmp_path / "in.pdf", lambda d, pg: None)
    warnings = _mask(src, tmp_path / "out.pdf")
    assert not any("縮小画像" in w or "非公開データ" in w for w in warnings), warnings


def test_unknown_data_stream_reported_by_audit(tmp_path):
    """個別に扱っていない入れ物（未知の拡張のキー）に残った値は、少なくともマスク後検査で知らせる"""
    def fn(d, pg):
        n = _stream(d, BODY.encode("utf-8"))
        d.xref_set_key(pg.xref, "XYZ_AppData", f"{n} 0 R")
    src = _make(tmp_path / "in.pdf", fn)
    out = tmp_path / "out.pdf"
    _mask(src, out)
    if pdf_leaks(out, VALUES):
        assert audit_pdf(out, VALUES), "残っているのにマスク後検査が「残存なし」としている"


def test_old_revision_not_kept(tmp_path):
    """上書き保存（増分保存）で残った古い版の値が、出力に持ち越されない"""
    src = tmp_path / "in.pdf"
    d = fitz.open()
    d.new_page().insert_text((72, 72), "hello", fontsize=12)
    d.set_metadata({"title": "MIZUHONO report"})
    d.save(src)
    d.close()
    d = fitz.open(src)
    d.set_metadata({"title": "report"})
    d.saveIncr()
    d.close()
    assert b"MIZUHONO" in src.read_bytes(), "前提: 古い版がファイルに残っている"
    out = tmp_path / "out.pdf"
    _mask(src, out)
    assert b"MIZUHONO" not in out.read_bytes()
    assert pdf_leaks(out, VALUES) == {}


def test_custom_info_keys_removed(tmp_path):
    """文書情報に作成ソフトが独自に足す項目（元ファイルの場所 /SourceFile・更新者名 等。40周目）。
    Acrobat のプロパティの「カスタム」に出るだけで、中身が決まっていないので値に関係なく取り除く"""
    d = fitz.open()
    d.new_page().insert_text((72, 72), "hello", fontname="helv")
    d.set_metadata({"title": "report", "producer": "x"})
    ix = int(d.xref_get_key(-1, "Info")[1].split()[0])
    d.xref_set_key(ix, "SourceFile", fitz.get_pdf_str(r"C:\Users\suzuki.ichiro\Desktop\Yamada_case\spec.docx"))
    d.xref_set_key(ix, "LastModifiedBy", fitz.get_pdf_str("Hanako Sato"))
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = _mask(src, out)
    assert pdf_leaks(out, ["suzuki.ichiro", "Yamada_case", "Hanako Sato"]) == {}
    o = fitz.open(out)
    assert o.metadata["title"] == "report", "標準の項目は残す"
    assert any("SourceFile" in w and "取り除きました" in w for w in warnings), warnings
