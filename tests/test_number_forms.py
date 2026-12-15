"""番号・連絡先の書き方の違い（普段の使い方での素通り）

- 設備番号・図番・注文番号: 区切りの省略・下線・空白（MZ-L3-0425 ⇔ MZL30425・MZ_L3_0425・MZ L3 0425）、
  注文番号の番号だけの記載（注文No.08812）
- 電話番号: かっこ書き・空白区切り・国番号付き・全角
- メールアドレス: 全角
画面と同じ /process に送り、マスク後の文字を調べる。
"""
import io

import pytest


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


def post_text(client, text, fields):
    import app
    cfg = app.parse_config(app.CONFIG_PATH)
    keys = [r["key"] for r in cfg["value_rules"]]
    form = {f"val_{keys.index(k)}": v for k, v in fields.items()}
    for i, _ in enumerate(cfg["pattern_rules"]):
        form[f"pat_{i}"] = "on"
    form["file"] = (io.BytesIO(text.encode()), "a.txt")
    resp = client.post("/process", data=form, content_type="multipart/form-data")
    assert resp.status_code == 200
    return resp.data.decode()


CODE_LINES = ["MZ-L3-0425", "MZL30425", "MZ_L3_0425", "MZ L3 0425", "ＭＺ－Ｌ３－０４２５",
              "DWG2025-0012", "DWG-2025-0012 Rev.B", "PO-2025-08812", "注文No.08812"]


def test_code_separator_variants(client):
    out = post_text(client, "\n".join(CODE_LINES),
                    {"equipment_no": "MZ-L3-0425", "drawing_no": "DWG-2025-0012", "order_no": "PO-2025-08812"})
    for secret in ["MZ", "L3", "0425", "０４２５", "DWG", "0012", "08812"]:
        assert secret not in out, out


def test_code_variants_do_not_erase_other_numbers(client):
    """違う番号（末尾が長い・型式・数量）は消さない"""
    text = "MZ-L3-04250\n型式 FX5U-32MR/ES\n数量 088120"
    out = post_text(client, text, {"equipment_no": "MZ-L3-0425", "order_no": "PO-2025-08812"})
    assert out == text, out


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
