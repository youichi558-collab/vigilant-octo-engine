"""テキストの中で、バイトや文字の番号を並べて書いた値（81周目まで残っていた）。
ログ・プログラムの出力・メールの本文によく出る形:
\\xe9\\x88\\xb4（Python のバイト列の表示）、\\351\\210（8進数）、=E9=88=B4（quoted-printable）、
E988B4…（16進数のダンプ）、%u9234（古い JavaScript）、U+9234（文字の番号）"""
import base64
from urllib.parse import quote

import pytest

from app import build_literal_rules
from leak_check import find_in_text
from mask_tool import audit_file, process_file

VALUE = "鈴木一郎"
RULES = build_literal_rules([(VALUE, "《マスク》")])


def _pyrepr(b):
    return repr(b)[2:-1]


CASES = {
    "python_utf8": "name=b'" + _pyrepr(VALUE.encode()) + "'",
    "python_sjis": "name=b'" + _pyrepr(VALUE.encode("cp932")) + "'",  # 「郎」の2バイト目は Y と表示される
    "hex_upper": "dump: " + VALUE.encode().hex().upper(),
    "hex_sjis": "dump: " + VALUE.encode("cp932").hex(),
    "octal": "name=" + "".join(f"\\{b:03o}" for b in VALUE.encode()),
    "quoted_printable": "Subject: x\n\n=E6=8B=85=E5=BD=93: " + "".join(f"={b:02X}" for b in VALUE.encode()),
    "qp_soft_break": "=E6=8B=85=E5=BD=93: " + "".join(f"={b:02X}" for b in VALUE.encode()[:6]) + "=\n"
                     + "".join(f"={b:02X}" for b in VALUE.encode()[6:]),
    "js_escape": "v=" + "".join(f"%u{ord(c):04X}" for c in VALUE),
    "codepoints": "chars: " + " ".join(f"U+{ord(c):04X}" for c in VALUE),
    # Base64 の語・メールの件名の形（テキストでは60周目から。Office・PDF の中は83周目）
    "base64_token": "token=" + base64.b64encode(VALUE.encode()).decode() + " end",
    "mime_subject": "Subject: =?UTF-8?B?" + base64.b64encode(VALUE.encode()).decode() + "?=",
    # URL の %XX・\uXXXX・文字参照を文字のまま書いたもの（テキストでは59・69周目から。Office・PDF の中は84周目）
    "pct_url": "https://x.example/?q=" + quote(VALUE),
    "json_u": '{"n": "' + "".join("\\u%04x" % ord(c) for c in VALUE) + '"}',
    "char_ref": "n=" + "".join("&#%d;" % ord(c) for c in VALUE),
}


@pytest.mark.parametrize("case", CASES)
def test_byte_forms_masked(tmp_path, case):
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text(CASES[case] + "\n", encoding="utf-8")
    assert find_in_text(src.read_text(encoding="utf-8"), [VALUE]), "独立チェックが元の値を見つけられない"
    assert audit_file(src.name, src.read_bytes(), [VALUE]), "検査が元の値を見つけられない"
    process_file(src, out, RULES)
    text = out.read_text(encoding="utf-8")
    assert not find_in_text(text, [VALUE]), text
    assert not audit_file(out.name, out.read_bytes(), [VALUE])


def test_rewritten_in_same_form(tmp_path):
    """置き換えた結果も同じ形で書き直す（読んだ人に《マスク》と分かる）"""
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text(CASES["hex_upper"], encoding="utf-8")
    process_file(src, out, RULES)
    assert out.read_text(encoding="utf-8") == "dump: " + "《マスク》".encode().hex().upper()


def test_unrelated_hex_kept(tmp_path):
    """値と関係ない16進数（ハッシュ・ID）や英数字の並びは変えない"""
    body = "sha=9f86d081884c7d65 id=DEADBEEF00 a\\x41\\x42 =3D=3D\n"
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text(body, encoding="utf-8")
    process_file(src, out, RULES)
    assert out.read_text(encoding="utf-8") == body


# ---- 同じ書き方が Office・PDF の中にある場合（セルに貼ったログ・印刷したダンプ。82周目） ----

def _make(kind, path, text):
    if kind == "xlsx":
        import openpyxl
        wb = openpyxl.Workbook()
        wb.active["A1"] = text
        wb.save(path)
    elif kind == "docx":
        import docx
        d = docx.Document()
        d.add_paragraph(text)
        d.save(path)
    elif kind == "pptx":
        from pptx import Presentation
        pr = Presentation()
        pr.slides.add_slide(pr.slide_layouts[5]).shapes.title.text = text
        pr.save(path)
    else:
        import fitz
        doc = fitz.open()
        doc.new_page().insert_text((50, 100), text, fontsize=9)
        doc.save(path)


@pytest.mark.parametrize("kind", ["xlsx", "docx", "pptx", "pdf"])
@pytest.mark.parametrize("case", ["hex_upper", "python_utf8", "js_escape", "base64_token", "mime_subject",
                                  "pct_url", "json_u", "char_ref"])
def test_byte_forms_in_documents(tmp_path, kind, case):
    from leak_check import ooxml_leaks, pdf_leaks
    from mask_tool import audit_pdf
    src, out = tmp_path / f"in.{kind}", tmp_path / f"out.{kind}"
    _make(kind, src, CASES[case])
    leaks = (lambda p: pdf_leaks(p, [VALUE])) if kind == "pdf" else (lambda p: ooxml_leaks(p, [VALUE]))
    audit = ((lambda p: audit_pdf(p, [VALUE])) if kind == "pdf"
             else (lambda p: audit_file(p.name, p.read_bytes(), [VALUE])))
    assert leaks(src) and audit(src)
    process_file(src, out, RULES)
    assert not leaks(out)
    assert not audit(out)
