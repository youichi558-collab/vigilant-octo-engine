"""代替テキスト（画像・図形の説明）等の属性に入った電話番号・メールアドレス（書式パターン）（106周目）。
全パートの掃除は値そのものしか消さないため、PowerPoint の代替テキストに書式パターンの値が残り、
マスク後検査も見ていなかった。"""
import io
import re
import sys
import zipfile
from pathlib import Path

import docx
import openpyxl
import pytest
from openpyxl.drawing.image import Image as XlImage
from pptx import Presentation
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from builders import png_bytes  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE, MAIL = "090-8765-4321", "suzuki@example.co.jp"
ALT = f"連絡先 {PHONE} {MAIL}"


def _with_alt(path):
    """最初の画像の代替テキスト（説明 descr・タイトル title）に値を入れる"""
    with zipfile.ZipFile(path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    done = False
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items:
            if n.endswith(".xml") and not done and (b"cNvPr" in d or b"docPr" in d):
                t = d.decode("utf-8")
                t = re.sub(r'(<(?:\w+:)?(?:cNvPr|docPr) [^>]*?)\sdescr="[^"]*"', r"\1", t)  # 既にある説明は外す
                t2 = re.sub(r'(<(?:\w+:)?(?:cNvPr|docPr) )', rf'\1descr="{ALT}" title="{ALT}" ', t, count=1)
                if t2 != t:
                    d, done = t2.encode("utf-8"), True
            z.writestr(n, d)
    assert done
    return path


def _docx(path):
    d = docx.Document()
    d.add_paragraph("本文")
    d.add_picture(io.BytesIO(png_bytes()), width=docx.shared.Inches(1))
    d.save(path)
    return path


def _xlsx(path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "本文"
    wb.active.add_image(XlImage(io.BytesIO(png_bytes())), "B2")
    wb.save(path)
    return path


def _pptx(path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.shapes.add_picture(io.BytesIO(png_bytes()), Inches(1), Inches(1))
    prs.save(path)
    return path


@pytest.mark.parametrize("make,ext", [(_docx, "docx"), (_xlsx, "xlsx"), (_pptx, "pptx")])
def test_patterns_in_alt_text_are_masked(tmp_path, make, ext):
    src = _with_alt(make(tmp_path / f"in.{ext}"))
    assert any(h["location"].startswith("代替テキスト") or PHONE in str(h)
               for h in audit_file(f"in.{ext}", src.read_bytes(), [], RULES)), "元ファイルの検査で見つかる"
    out = tmp_path / f"out.{ext}"
    process_file(src, out, RULES)
    with zipfile.ZipFile(out) as z:
        left = [n for n in z.namelist() if PHONE in z.read(n).decode("utf-8", "ignore")
                or MAIL in z.read(n).decode("utf-8", "ignore")]
    assert not left
    assert audit_file(f"out.{ext}", out.read_bytes(), [], RULES) == []
