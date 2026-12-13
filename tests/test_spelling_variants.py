"""入力した値と文書の書き方の違い（54周目）。

- 会社の種類: 株式会社 ⇔ (株) ⇔ ㈱（有限会社・合同会社 等も）。正式名で入れると略した書き方が残っていた
- 「ヶ」と「ケ」（霞ヶ関 ⇔ 霞ケ関）
- 漢数字と数字（第一工場 ⇔ 第1工場、一号機 ⇔ 1号機）
- 濁点を別の文字で後ろに付けた書き方（Mac で作ったファイル名等。ス＋゛）
"""
import unicodedata

import pytest

from app import build_literal_rules
from mask_tool import audit_text_file, process_file

CASES = [
    ("株式会社瑞穂野ケミカル", "(株)瑞穂野ケミカル"), ("株式会社瑞穂野ケミカル", "㈱瑞穂野ケミカル"),
    ("(株)瑞穂野ケミカル", "株式会社瑞穂野ケミカル"), ("瑞穂野ケミカル株式会社", "瑞穂野ケミカル（株）"),
    ("有限会社山田工務店", "㈲山田工務店"), ("霞ヶ関工業", "霞ケ関工業"), ("霞ケ関工業", "霞ヶ関工業"),
    ("第一工場", "第1工場"), ("1号機", "一号機"), ("第3充填ライン", "第三充填ライン"),
    ("スズキ電機", unicodedata.normalize("NFD", "スズキ電機")),
    (unicodedata.normalize("NFD", "スズキ電機"), "スズキ電機"),
]


@pytest.mark.parametrize("value,written", CASES)
def test_variant_masked(tmp_path, value, written):
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text(f"納入先: {written} 様\n", encoding="utf-8")
    process_file(src, out, build_literal_rules([(value, "《マスク》")]))
    assert out.read_text(encoding="utf-8") == "納入先: 《マスク》 様\n"
    assert audit_text_file(src.read_bytes(), [value]), "検査が別の書き方を見逃した"
    assert not audit_text_file(out.read_bytes(), [value])


def test_other_words_untouched(tmp_path):
    """会社の種類だけ・数字だけの所は消さない"""
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text("株式会社ほか 1号 ケース\n", encoding="utf-8")
    process_file(src, out, build_literal_rules([("株式会社瑞穂野", "《マスク》"), ("1号機", "《マスク》")]))
    assert out.read_text(encoding="utf-8") == "株式会社ほか 1号 ケース\n"
