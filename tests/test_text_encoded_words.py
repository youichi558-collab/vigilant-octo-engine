"""テキスト・ログに、メールの件名・差出人の形（=?UTF-8?B?…?= / =?ISO-2022-JP?B?…?=）や
Base64 で書かれた値が入る場合（60周目）。

メールサーバー・業務システムのログは件名や差出人名をこの形のまま残す。見た目は英数字の
並びなので値に一致せず、マスク後検査も独立チェックも見逃していた。
"""
import base64
from email.header import Header, decode_header, make_header

import pytest

from app import build_literal_rules
from mask_tool import audit_file, process_file

VALUE = "瑞穂野ケミカル"
RULES = build_literal_rules([(VALUE, "《マスク》")])


def _decoded(text: str) -> str:
    """独立した確認: 行ごとにメールの形を Python 標準の方法で戻し、Base64 らしい語も戻す"""
    import re
    out = []
    for line in text.splitlines():
        try:
            out.append(str(make_header(decode_header(line))))
        except Exception:
            out.append(line)
        for tok in re.findall(r"[A-Za-z0-9+/_-]{12,}={0,2}", line):
            t = tok.replace("-", "+").replace("_", "/")
            try:
                out.append(base64.b64decode(t + "=" * (-len(t) % 4)).decode("utf-8", "ignore"))
            except Exception:
                pass
    return "\n".join(out)


CASES = {
    "mime_b_utf8": lambda: "Subject: " + Header(f"見積 {VALUE} 様", "utf-8").encode(),
    "mime_b_jis": lambda: "Subject: " + Header(f"見積 {VALUE} 様", "iso-2022-jp").encode(),
    "mime_q": lambda: "From: =?utf-8?q?" + "".join("=%02X" % b for b in VALUE.encode()) + "?= <a@example.com>",
    "mime_split": lambda: "Subject: " + Header(f"御見積書送付の件（{VALUE}向け 設備更新工事 第二期分）" * 2, "utf-8",
                                               maxlinelen=40).encode().replace("\n", ""),
    "base64": lambda: "token=" + base64.b64encode(f"customer={VALUE}".encode()).decode() + " end",
    "base64_url": lambda: "t=" + base64.urlsafe_b64encode(f"{VALUE}??>>".encode()).decode().rstrip("=") + " end",
}


@pytest.mark.parametrize("case", list(CASES))
def test_encoded_value_in_log(tmp_path, case):
    line = CASES[case]()
    assert VALUE in _decoded(line), "テストの作り方の誤り"
    src, out = tmp_path / "in.log", tmp_path / "out.log"
    src.write_text(f"2024-01-01 10:00 {line}\nok\n", encoding="utf-8")
    assert audit_file(src.name, src.read_bytes(), [VALUE]), "マスク後検査が見つけられない"
    process_file(src, out, RULES)
    text = out.read_text(encoding="utf-8")
    assert VALUE not in _decoded(text), text
    assert text.startswith("2024-01-01 10:00 ") and text.endswith("\nok\n"), text
    assert audit_file(out.name, out.read_bytes(), [VALUE]) == []


def test_mime_replacement_stays_decodable(tmp_path):
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text("Subject: " + Header(f"見積 {VALUE} 様", "iso-2022-jp").encode() + "\n", encoding="utf-8")
    process_file(src, out, RULES)
    line = out.read_text(encoding="utf-8").splitlines()[0]
    assert str(make_header(decode_header(line))) == "Subject: 見積 《マスク》 様"


def test_plain_base64_like_words_untouched(tmp_path):
    # 値の入っていない Base64・長い英単語は書き換えない
    other = base64.b64encode("関係のない文字列です".encode()).decode()
    body = f"id={other} Internationalization ABCDEFGHIJKLMNOP\n"
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text(body, encoding="utf-8")
    process_file(src, out, RULES)
    assert out.read_text(encoding="utf-8") == body
