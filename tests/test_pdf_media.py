"""PDF の音声・動画・3Dモデル（Sound・Screen・3D 等の注釈）（103周目）。
中身（曲名のタグ・3Dの部品名）に値が文字のまま残り、マスクでも警告でも触れていなかった。
添付ファイルと同じく取り除き、欠落を知らせる。マスク後検査も見つける。"""
import sys
from pathlib import Path

import fitz
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import pdf_leaks  # noqa: E402
from mask_tool import audit_pdf, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])


def _pdf(path, kind):
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "本文", fontname="japan")
    x = doc.get_new_xref()
    if kind == "sound":  # MP3 の曲名タグ（UTF-16、奇数番目のバイトから始まる）
        data = b"ID3\x03\x00\x00\x00\x00\x00\x20TIT2\x00\x00\x00\x0b\x00\x00\x01\xff\xfe" + NAME.encode("utf-16-le") + bytes(300)
        doc.update_object(x, "<< /Type /Sound /R 8000 >>")
        annot = "<< /Type /Annot /Subtype /Sound /Rect [100 100 120 120] /Sound {x} 0 R >>"
    elif kind == "3d":  # 3Dモデルの部品名
        data = b"U3D\x00" + bytes(20) + NAME.encode("utf-8") + bytes(100)
        doc.update_object(x, "<< /Type /3D /Subtype /U3D >>")
        annot = "<< /Type /Annot /Subtype /3D /Rect [100 100 300 300] /3DD {x} 0 R >>"
    else:  # 画面に貼った動画（MP4 のタグ）
        data = b"\x00\x00\x00\x18ftypisom" + bytes(12) + b"\x00\x00\x00\x20udta" + NAME.encode("utf-8") + bytes(12)
        doc.update_object(x, "<< /Type /EmbeddedFile /Subtype /video#2Fmp4 >>")
        annot = ("<< /Type /Annot /Subtype /Screen /Rect [100 100 300 300] /A << /S /Rendition /R << /S /MR /C << "
                 "/S /MCD /D << /Type /Filespec /F (a.mp4) /EF << /F {x} 0 R >> >> /CT (video/mp4) >> >> >> >>")
    doc.update_stream(x, data)
    a = doc.get_new_xref()
    doc.update_object(a, annot.format(x=x))
    doc.xref_set_key(page.xref, "Annots", f"[{a} 0 R]")
    doc.save(path)
    return path


@pytest.mark.parametrize("kind", ["sound", "3d", "screen"])
def test_pdf_media_is_removed_and_reported(tmp_path, kind):
    src = _pdf(tmp_path / "in.pdf", kind)
    found = [h for e in audit_pdf(src, [NAME]) for h in e["hits"]]
    assert any("中身を検査できません" in h for h in found), found
    assert any(NAME in h for h in found), found
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, RULES)
    assert any("音声・動画・3Dモデル" in w and "欠落" in w for w in warnings), warnings
    assert not pdf_leaks(out, [NAME])
    assert audit_pdf(out, [NAME]) == []
    assert fitz.open(out)[0].get_text().strip() == "本文"
