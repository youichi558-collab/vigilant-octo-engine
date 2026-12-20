"""番号・連絡先の書き方の違い（普段の使い方での素通り）

- 設備番号・図番・注文番号: 入れた文字のまま消す（全角・ハイフンの字種の違いは同じ文字）。区切りの省略・下線・空白
  （MZL30425・MZ_L3_0425・MZ L3 0425）や番号だけの記載（注文No.08812）は、その書き方も入れる（利用者の決定 2026-12-20）
- 電話番号: かっこ書き・空白区切り・国番号付き・全角
- メールアドレス: 全角
画面と同じ /process に送り、マスク後の文字を調べる。
"""
import io

import pytest

from form_helpers import typed


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


def post_text(client, text, fields):
    import app
    cfg = app.parse_config(app.CONFIG_PATH)
    form = typed(fields)
    for i, _ in enumerate(cfg["pattern_rules"]):
        form[f"pat_{i}"] = "on"
    form["file"] = (io.BytesIO(text.encode()), "a.txt")
    resp = client.post("/process", data=form, content_type="multipart/form-data")
    assert resp.status_code == 200
    return resp.data.decode()


CODE_LINES = ["MZ-L3-0425", "MZL30425", "MZ_L3_0425", "MZ L3 0425", "ＭＺ－Ｌ３－０４２５",
              "DWG2025-0012", "DWG-2025-0012 Rev.B", "PO-2025-08812", "注文No.08812"]


def test_code_is_removed_as_entered(client):
    """番号は入れた文字のまま消す。同じ文字の全角・ハイフンの字種の違いは消え、区切りを変えた書き方は残る"""
    out = post_text(client, "\n".join(CODE_LINES),
                    {"equipment_no": "MZ-L3-0425", "drawing_no": "DWG-2025-0012", "order_no": "PO-2025-08812"})
    lines = out.splitlines()
    assert lines[0] == "《マスク》" and lines[4] == "《マスク》", out          # そのまま・全角
    assert lines[1:4] == ["MZL30425", "MZ_L3_0425", "MZ L3 0425"], out      # 区切りを変えた書き方は入れていない
    assert lines[5] == "DWG2025-0012" and lines[6] == "《マスク》 Rev.B", out
    assert lines[7] == "《マスク》" and lines[8] == "注文No.08812", out


def test_code_variants_are_removed_when_entered(client):
    """区切りを変えた書き方も、入れれば消える"""
    out = post_text(client, "\n".join(CODE_LINES),
                    {"a": "MZ-L3-0425", "b": "MZL30425", "c": "MZ_L3_0425", "d": "MZ L3 0425", "e": "DWG2025-0012",
                     "f": "DWG-2025-0012", "g": "PO-2025-08812", "h": "08812"})
    for secret in ["MZ", "L3", "0425", "０４２５", "DWG", "0012", "08812"]:
        assert secret not in out, out


def test_code_does_not_erase_other_numbers(client):
    """入れた文字を含まない番号（型式・数量）は消さない。入れた文字を含む、もっと長い番号は、その部分が消える
    （入れた文字をそのまま消す決まり。消しすぎの側で、残る側ではない）"""
    text = "MZ-L3-04250\n型式 FX5U-32MR/ES\n数量 088120"
    out = post_text(client, text, {"equipment_no": "MZ-L3-0425", "order_no": "PO-2025-08812"})
    assert out == "《マスク》0\n型式 FX5U-32MR/ES\n数量 088120", out


PHONE_LINES = ["03(1234)5678", "(03)1234-5678", "０３（１２３４）５６７８", "090 8765 4321",
               "+81-90-8765-4321", "+81 3 1234 5678", "ｓｕｚｕｋｉ＠ｍｉｚｕｈｏ．ｃｏ．ｊｐ"]


def test_phone_and_email_formats(client):
    out = post_text(client, "\n".join(PHONE_LINES), {})
    assert all(not any(ch.isdigit() for ch in line) for line in out.splitlines() if "電話" in line), out
    for secret in ["1234", "１２３４", "8765", "5678", "ｓｕｚｕｋｉ"]:
        assert secret not in out, out


def test_phone_formats_keep_other_numbers(client):
    text = "2025 1234 5678\n型式 FX5U-32MR/ES\nPO-2025-08812"
    assert post_text(client, text, {}) == text
