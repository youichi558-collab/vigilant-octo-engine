"""PDF の文書情報・XMP・動作に入った手元・共有フォルダーの場所（52周目）。

リンクの注釈のパスは以前から取り除いていたが、文書情報のタイトルに文書の場所を入れるソフト
（C:\\Users\\<ユーザー名>\\Desktop\\見積.docx）・XMP・しおりから別ファイルを開く動作などは残っていた。
値に関係なく、フォルダー部分を取り除いてファイル名だけ残す（Office と同じ扱い）。
"""
import fitz

from app import build_literal_rules
from mask_tool import audit_pdf, process_file

RULES = build_literal_rules([("無関係な値", "x")])
USER = "suzuki"


def _make(path):
    d = fitz.open()
    p = d.new_page()
    p.insert_text((72, 72), "hello")
    d.set_metadata({"title": f"C:\\Users\\{USER}\\Desktop\\見積.docx", "subject": f"\\\\fs01\\営業\\{USER}\\x.pdf"})
    d.set_xml_metadata(f'<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
                       f'<rdf:Description xmlns:pdf="http://ns.adobe.com/pdf/1.3/"><pdf:Keywords>file:///C:/Users/{USER}/a.docx'
                       '</pdf:Keywords></rdf:Description></rdf:RDF></x:xmpmeta>')
    # しおりから別ファイルを開く（注釈ではないのでリンクの処理にかからない）
    cat = d.pdf_catalog()
    act = d.get_new_xref()
    d.update_object(act, "<< /S /Launch /F << /Type /Filespec /F (C:\\\\Users\\\\%s\\\\Documents\\\\a.xlsx) >> >>" % USER)
    o = d.get_new_xref()
    ol = d.get_new_xref()
    d.update_object(o, "<< /Title (open) /A %d 0 R /Parent %d 0 R >>" % (act, ol))
    d.update_object(ol, "<< /Type /Outlines /First %d 0 R /Last %d 0 R /Count 1 >>" % (o, o))
    d.xref_set_key(cat, "Outlines", "%d 0 R" % ol)
    d.save(path)
    return path


def test_local_paths_removed(tmp_path):
    src, out = _make(tmp_path / "in.pdf"), tmp_path / "out.pdf"
    raw = fitz.open(src).tobytes(garbage=0, deflate=False)
    assert USER.encode() in raw, "前提"
    warnings = process_file(src, out, RULES)
    o = fitz.open(out)
    assert o.metadata["title"] == "見積.docx", o.metadata
    assert USER not in (o.get_xml_metadata() or "")
    for x in range(1, o.xref_length()):
        assert USER not in (o.xref_object(x) or ""), (x, o.xref_object(x))
        if o.xref_is_stream(x):
            assert USER.encode() not in (o.xref_stream(x) or b""), x
    assert any("フォルダーの場所" in w for w in warnings), warnings
    assert "hello" in o[0].get_text()


def test_web_addresses_untouched(tmp_path):
    """https:// や XMP の名前空間（http://www.w3.org/…）はフォルダーの場所ではない"""
    d = fitz.open()
    d.new_page().insert_text((72, 72), "hello")
    d.set_metadata({"subject": "https://www.example.com/a/b.html"})
    src, out = tmp_path / "in.pdf", tmp_path / "out.pdf"
    d.save(src)
    warnings = process_file(src, out, RULES)
    o = fitz.open(out)
    assert o.metadata["subject"] == "https://www.example.com/a/b.html"
    assert not any("フォルダーの場所" in w for w in warnings), warnings
