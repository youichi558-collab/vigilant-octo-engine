"""日本語のドメイン名（瑞穂野ケミカル.jp）は、URL・メールアドレスでは xn--lckl2lybv868csnhv36b.jp の形になり、
値として見つからず残っていた（86周目）。"""
import pytest

from app import build_literal_rules
from leak_check import find_in_text, ooxml_leaks, pdf_leaks
from mask_tool import audit_file, audit_pdf, process_file
from test_text_byte_forms import _make

VALUE = "瑞穂野ケミカル"
RULES = build_literal_rules([(VALUE, "《マスク》")])
DOMAIN = (VALUE + ".jp").encode("idna").decode()
TEXT = f"https://www.{DOMAIN}/order mail: info@{DOMAIN.upper()}"


def test_punycode_in_text(tmp_path):
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text(TEXT + "\n", encoding="utf-8")
    assert find_in_text(TEXT, [VALUE]) and audit_file(src.name, src.read_bytes(), [VALUE])
    process_file(src, out, RULES)
    text = out.read_text(encoding="utf-8")
    assert not find_in_text(text, [VALUE]), text
    assert not audit_file(out.name, out.read_bytes(), [VALUE])
    assert "https://www.xn--" in text and ".jp/order" in text  # URL の形は保つ


@pytest.mark.parametrize("kind", ["xlsx", "docx", "pptx", "pdf"])
def test_punycode_in_documents(tmp_path, kind):
    src, out = tmp_path / f"in.{kind}", tmp_path / f"out.{kind}"
    _make(kind, src, TEXT)
    leaks = (lambda p: pdf_leaks(p, [VALUE])) if kind == "pdf" else (lambda p: ooxml_leaks(p, [VALUE]))
    audit = ((lambda p: audit_pdf(p, [VALUE])) if kind == "pdf"
             else (lambda p: audit_file(p.name, p.read_bytes(), [VALUE])))
    assert leaks(src) and audit(src)
    process_file(src, out, RULES)
    assert not leaks(out)
    assert not audit(out)
