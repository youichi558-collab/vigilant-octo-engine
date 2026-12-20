"""「消したい文字」の欄: 入れた文字をそのまま消す（利用者の決定 2026-12-20）。

以前は入力欄が種類（客先名・担当者・番号…）ごとに分かれ、氏名なら姓だけ・名だけ・読み、会社名なら会社の種類の
有無、番号なら区切りの違い、のように別の書き方も消していた。欄を1つにして、入れた文字だけを消す形にした。
- 同じ文字の見た目の違い（全角と半角・空白の有無・ハイフンの字種・㈱と株式会社）は、同じ文字として消える
- 別の書き方（姓だけ・名だけ・読み・会社の種類を外した名前・区切りを変えた番号）は、入れなければ残り、入れれば消える
- チェックした検出候補は、今までどおり別の書き方も消す（test_name_address_forms.py・test_company_project_forms.py）
"""
import io

import pytest

from form_helpers import literal


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


def run(client, text, *values, path="/process"):
    resp = client.post(path, data={**literal(*values), "file": (io.BytesIO(text.encode()), "a.txt")},
                       content_type="multipart/form-data")
    assert resp.status_code == 200, resp.get_data(as_text=True)
    return resp


TEXT = "\n".join([
    "担当: 霧島 遥人 様",       # 0 入れた文字そのまま
    "担当: 霧島遥人",           # 1 空白なし
    "霧島課長に送付。",          # 2 姓だけ
    "遥人さんに確認。",          # 3 名だけ
    "きりしま はると",          # 4 読み
    "KIRISHIMA Haruto",        # 5 ローマ字
])


def test_only_entered_text_is_removed(client):
    out = run(client, TEXT, "霧島 遥人").data.decode().splitlines()
    assert out[0] == "担当: 《マスク》 様" and out[1] == "担当: 《マスク》"
    # 姓だけ・名だけ・読みは、入れていないので残る
    assert out[2:] == TEXT.splitlines()[2:]


def test_other_forms_are_removed_when_entered(client):
    out = run(client, TEXT, "霧島 遥人", "霧島", "遥人", "きりしま はると", "KIRISHIMA Haruto").data.decode()
    for secret in ["霧島", "遥人", "きりしま", "はると", "KIRISHIMA", "Haruto"]:
        assert secret not in out, out


def test_no_guessed_forms_and_no_warning_about_them(client):
    """推測した読み・略し方を足さないので、その知らせも出ない"""
    import base64, json
    resp = run(client, TEXT + "\n瑞穂野ケミカル株式会社", "霧島 遥人", "瑞穂野ケミカル株式会社")
    warnings = json.loads(base64.b64decode(resp.headers.get("X-Mask-Warnings", "W10=")).decode())
    assert not [w for w in warnings if "推測" in w or "分けられません" in w], warnings


@pytest.mark.parametrize("entered,written", [
    ("瑞穂野ケミカル株式会社", "瑞穂野ｹﾐｶﾙ株式会社"),      # 半角カナ
    ("瑞穂野ケミカル株式会社", "瑞穂野ケミカル㈱"),          # ㈱
    ("瑞穂野ケミカル株式会社", "瑞穂野ケミカル（株）"),
    ("瑞穂野ケミカル株式会社", "瑞穂野ケミカル 株式会社"),   # 空白
    ("MZ-L3-0425", "ＭＺ－Ｌ３－０４２５"),                 # 全角
    ("MZ-L3-0425", "MZ‐L3‐0425"),                         # ハイフンの字種
    ("霧島 遥人", "霧島　遥人"),                             # 全角の空白
])
def test_same_text_in_another_notation_is_removed(client, entered, written):
    out = run(client, f"前 {written} 後", entered).data.decode()
    assert out == "前 《マスク》 後", out


@pytest.mark.parametrize("entered,written", [
    ("瑞穂野ケミカル株式会社", "瑞穂野ケミカル"),            # 会社の種類なし
    ("瑞穂野ケミカル株式会社", "㈱瑞穂野ケミカル"),          # 種類の位置が違う
    ("MZ-L3-0425", "MZL30425"),                             # 区切りなし
    ("2号ライン更新工事", "第2ライン更新工事"),              # 言い換え
    ("東京都千代田区丸の内1丁目2番3号", "丸の内1-2-3"),      # 住所の別の書き方
])
def test_different_wording_stays_unless_entered(client, entered, written):
    assert written in run(client, f"前 {written} 後", entered).data.decode()
    assert run(client, f"前 {written} 後", entered, written).data.decode() == "前 《マスク》 後"


def test_one_value_per_line_and_blank_lines(client):
    resp = client.post("/process", data={"literal_values": "\r\n霧島 遥人\r\n\r\n  綾瀬 真琴  \r\n",
                                          "file": (io.BytesIO("霧島 遥人と綾瀬 真琴".encode()), "a.txt")},
                       content_type="multipart/form-data")
    assert resp.data.decode() == "《マスク》と《マスク》"


@pytest.mark.parametrize("path", ["/process", "/preview"])
def test_old_page_inputs_are_refused_not_ignored(client, path):
    """更新前の画面（値を val_0… で送る）からの実行は、黙って通さず止める。通すと入れた値が残ったファイルができる"""
    resp = client.post(path, data={"val_0": "霧島 遥人", "file": (io.BytesIO("霧島 遥人".encode()), "a.txt")},
                       content_type="multipart/form-data")
    assert resp.status_code == 400 and "読み込み直して" in resp.get_json()["error"]


def test_preview_uses_the_same_input(client):
    data = run(client, TEXT, "霧島 遥人", path="/preview").get_json()
    assert data["kind"] == "changes" and data["total"] == 2
