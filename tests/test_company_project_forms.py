"""社名・工事名・氏名の頭文字・連絡先の書き方の違い（普段の使い方での素通り）

- 社名: 正式名（瑞穂野ケミカル株式会社）を入れても、文書には ㈱瑞穂野ケミカル・株式会社瑞穂野ケミカル（前後の取り違え）・
  瑞穂野ケミカルさん のように、会社の種類の位置や有無を変えて書かれる
- 工事名: 「2号ライン更新工事」⇔「2号ライン更新」「第2ライン更新工事」「No.2ライン更新工事」「2号ラインの更新工事」
- 氏名: 同じ姓の人を区別する「鈴木(一)」、ローマ字の頭文字「I.Suzuki」「S. Ichiro」
- 連絡先: ハイフンなしの電話番号・フリーダイヤル・〒1000005・インボイスの登録番号・法人番号・口座番号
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


COMPANY_LINES = ["㈱瑞穂野ケミカル", "(株)瑞穂野ケミカル", "（株）瑞穂野ケミカル", "株式会社瑞穂野ケミカル",
                 "株式会社 瑞穂野ケミカル", "瑞穂野ケミカルさん向け", "瑞穂野ｹﾐｶﾙ", "瑞穂野ケミカル社", "(有)瑞穂野ケミカル",
                 "瑞穂野ケミカルＫＫ", "瑞穂野ケミカル株式會社", "瑞穂野ケミカル㈱ 大宮工場"]


@pytest.mark.parametrize("entered", ["瑞穂野ケミカル株式会社", "瑞穂野ケミカル", "(株)瑞穂野ケミカル"])
def test_company_name_without_or_with_moved_corp_form(client, entered):
    out = post_text(client, "\n".join(COMPANY_LINES), {"customer_full": entered})
    for secret in ["瑞穂野", "ケミカル", "ｹﾐｶﾙ", "㈱", "株", "ＫＫ", "(有)"]:
        assert secret not in out, out
    assert "大宮工場" in out and "さん向け" in out, out


def test_company_core_does_not_erase_general_words(client):
    """頭の語が一般の語・地名の会社（東京株式会社）は、種類を除いた名前だけの所は消さず、知らせる"""
    import base64, json
    import app
    cfg = app.parse_config(app.CONFIG_PATH)
    keys = [r["key"] for r in cfg["value_rules"]]
    text = "東京都の東京駅\n東京株式会社 御中"
    resp = client.post("/process", data={f"val_{keys.index('customer_full')}": "東京株式会社",
                                         "file": (io.BytesIO(text.encode()), "a.txt")},
                       content_type="multipart/form-data")
    out = resp.data.decode()
    assert out.startswith("東京都の東京駅\n") and "東京株式会社" not in out, out
    warnings = json.loads(base64.b64decode(resp.headers["X-Mask-Warnings"]))
    assert any("東京" in w and "種類" in w for w in warnings), warnings


PROJECT_LINES = ["2号ライン更新工事", "2号ライン更新", "第2ライン更新工事", "２号ライン更新工事", "二号ライン更新工事",
                 "No.2ライン更新工事", "#2ライン更新工事", "2号ラインの更新工事", "№2ライン更新", "第二ライン更新工事"]


def test_project_name_paraphrases(client):
    out = post_text(client, "\n".join(PROJECT_LINES), {"project_name": "2号ライン更新工事"})
    for secret in ["ライン", "更新", "2", "２", "二"]:
        assert secret not in out, out


def test_project_name_variants_do_not_erase_other_lines(client):
    """違う番号のライン・短すぎる工事名は言い換えを推測しない"""
    text = "12号ライン更新\n3号ライン更新工事\n20号ライン更新\n制御盤の更新"
    out = post_text(client, text, {"project_name": "2号ライン更新工事"})
    assert out == text, out
    text = "更新の予定\n盤の更新"
    out = post_text(client, text, {"project_name": "更新工事"})
    assert out == text, out


NAME_LINES = ["鈴木(一)", "鈴木（一）", "I.Suzuki", "I. Suzuki", "Ｉ．Ｓｕｚｕｋｉ", "S.Ichiro", "S. Ichiro",
              "Suzuki I.", "SUZUKI, I.", "Ichiro S."]


def test_given_name_initial_with_surname(client):
    out = post_text(client, "\n".join(NAME_LINES), {"customer_person1": "鈴木一郎"})
    for line in out.splitlines():
        assert line.replace("《マスク》", "").strip(" ,") == "", out


def test_initial_patterns_do_not_erase_other_text(client):
    text = "鈴木(二)\nA.Suzuki\nI.Sato\n(一)の項を参照\nI. 概要"
    out = post_text(client, text, {"customer_person1": "鈴木一郎"})
    assert out.splitlines()[2:] == text.splitlines()[2:], out
    assert "(二)" in out and "A." in out, out


CONTACT_LINES = ["Tel:0312345678", "TEL 0312345678", "電話：０３１２３４５６７８", "携帯:09087654321", "09087654321",
                 "フリーダイヤル 0120-123-456", "0120-12-3456", "〒1000005", "〒 100-0005",
                 "登録番号 T1234567890123", "登録番号：Ｔ１２３４５６７８９０１２３", "法人番号 1234567890123",
                 "普通 1234567", "当座預金 No.0123456", "口座番号：1234567"]


def test_contact_and_registration_numbers(client):
    out = post_text(client, "\n".join(CONTACT_LINES), {})
    assert not any(ch.isdigit() for ch in out), out


def test_new_patterns_do_not_erase_other_numbers(client):
    text = "型式 0312345678\n数量 1234567\nT12345\n部品番号 09087654321A\n注文 1234567890123"
    out = post_text(client, text, {})
    assert out == text, out


def test_new_pattern_rules_are_appended():
    """形式ルールは設定の保存・読込で並び順で対応付くので、既存の並びを変えない"""
    import app
    labels = [r["label"] for r in app.parse_config(app.CONFIG_PATH)["pattern_rules"]]
    assert labels[:12] == ["《電話番号》", "《携帯番号》", "FAX：《FAX番号》", "《メールアドレス》", "《郵便番号》",
                           "〒《郵便番号》", "《IPアドレス》", "《MACアドレス》", "《電話番号》", "《電話番号》",
                           "《電話番号》", "《電話番号》"], labels


# ---- Word・Excel・PDF でも同じ（マスク後のファイルを独立した方法で調べる） ----
from test_name_address_forms import SUFFIXES, field_index, leaks, make, run  # noqa: E402

FILE_LINES = ["㈱瑞穂野ケミカル 御中", "株式会社瑞穂野ケミカル 大宮工場", "瑞穂野ケミカルさん向け", "件名: 第2ライン更新工事",
              "No.2ライン更新の見積", "担当: 鈴木(一)", "I.Suzuki", "Tel:0312345678", "登録番号 T1234567890123",
              "振込先 普通 7654321"]


@pytest.mark.parametrize("name", SUFFIXES)
def test_forms_in_office_and_pdf_files(client, tmp_path, name):
    import app
    form = {f"val_{field_index('customer_full')}": "瑞穂野ケミカル株式会社",
            f"val_{field_index('project_name')}": "2号ライン更新工事",
            f"val_{field_index('customer_person1')}": "鈴木一郎"}
    for i, _ in enumerate(app.parse_config(app.CONFIG_PATH)["pattern_rules"]):
        form[f"pat_{i}"] = "on"
    out = run(client, tmp_path, name, FILE_LINES, form)
    # PDF は字体の対応表に「㈱」の1字が残る（本文からは消えている）ので、1字だけの値は調べない
    secrets = ["瑞穂野", "ケミカル", "ライン更新", "鈴木", "(一)", "Suzuki", "0312345678", "T1234567890123", "7654321"]
    found = leaks(out, secrets + ([] if name.endswith(".pdf") else ["㈱"]))
    assert not found, found


# ---- 候補（入力欄を使わない場合） ----
def test_url_is_a_candidate():
    """会社のホームページ・社内サーバーの URL は会社名が分かる。メールアドレスと違い形式ルールに無いので候補に出す"""
    from mask_tool import scan_text_candidates
    text = "URL: https://www.toho-eng.example.co.jp/company/\n詳細は www.mizuhono.example.com を参照。\nhttp://intra.example.local/doc?id=3"
    got = {c["value"]: c["label"] for c in scan_text_candidates(text)}
    assert got.get("https://www.toho-eng.example.co.jp/company/") == "URL", got
    assert got.get("www.mizuhono.example.com") == "URL", got
    assert got.get("http://intra.example.local/doc?id=3") == "URL", got


def test_project_candidate_is_expanded_like_the_field(client):
    """候補の工事名（件名: …）を選んだ場合も、入力欄と同じく言い換えを消す"""
    import json
    text = "件名: 2号ライン更新工事\n第2ライン更新の見積\nNo.2ライン更新工事の工程"
    form = {"auto_scan_candidates": json.dumps([{"value": "2号ライン更新工事", "label": "プロジェクト名(ラベル)"}]),
            "file": (io.BytesIO(text.encode()), "a.txt")}
    out = client.post("/process", data=form, content_type="multipart/form-data").data.decode()
    assert "ライン" not in out and "更新" not in out, out
