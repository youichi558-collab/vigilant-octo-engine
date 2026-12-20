"""AI候補（試作）: 公開モデルで氏名・会社名らしい語を「自動検出した候補」に足す（ner_candidates.py）。

- 候補を足すだけで、何も消さない。未導入・失敗・途中までのときは、その旨を画面に返す（黙って通さない）
- モデルが出した語にも「候補にしない語」（部品メーカー名など）を通す
- モデルそのものを使う確認は、部品とモデルが入っている環境でだけ動く（無ければ skip）
"""
import io

import pytest

import ner_candidates as nc

pytestmark = pytest.mark.ai_candidates


class FakePipe:
    """行ごとに、決めた語をその種類で返すモデルの代わり"""

    def __init__(self, table, offsets=True):
        self.table, self.offsets = table, offsets

    def __call__(self, batch, batch_size=None):
        out = []
        for text in batch:
            ents = []
            for word, group, score in self.table:
                i = text.find(word)
                if i < 0:
                    continue
                e = {"entity_group": group, "score": score, "word": " ".join(word)}
                if self.offsets:
                    e.update(start=i, end=i + len(word))
                ents.append(e)
            out.append(ents)
        return out


@pytest.fixture
def fake(monkeypatch):
    def use(table, offsets=True):
        monkeypatch.setattr(nc, "status", lambda: {"state": "ready", "message": ""})
        monkeypatch.setattr(nc, "_load", lambda: [(FakePipe(table, offsets), {"PER": nc.PERSON_LABEL, "ORG": nc.COMPANY_LABEL})])
    return use


def _vals(r):
    return {c["value"]: c["label"] for c in r["candidates"]}


def test_adds_person_and_company(fake):
    fake([("羽柴電装", "ORG", 0.99), ("綾瀬 真琴", "PER", 0.99)])
    r = nc.find(["担当は羽柴電装の綾瀬 真琴です。"])
    assert r["state"] == "ready" and "2件" in r["message"]
    assert _vals(r) == {"羽柴電装": nc.COMPANY_LABEL, "綾瀬 真琴": nc.PERSON_LABEL}


def test_model_without_offsets_is_located_in_text(fake):
    """位置を返さないモデル（語を空白で区切って返す）でも、元の文の書き方のまま候補にする"""
    fake([("綾瀬 真琴", "PER", 0.99), ("北斗制御サービス", "ORG", 0.99)], offsets=False)
    assert set(_vals(nc.find(["北斗制御サービスの綾瀬 真琴が対応"]))) == {"綾瀬 真琴", "北斗制御サービス"}


@pytest.mark.parametrize("word", ["キーエンス", "三菱電機", "担当者", "東京都", "名古屋市", "MZ-L3-0425", "森"])
def test_unwanted_words_are_not_candidates(fake, word):
    """部品メーカー名・一般の語・地名だけ・型番・1文字は、モデルが出しても候補にしない"""
    fake([(word, "ORG", 0.99), (word, "PER", 0.99)])
    assert nc.find([f"今回は {word} の件。"])["candidates"] == []


def test_low_score_is_dropped(fake):
    fake([("羽柴電装", "ORG", 0.3)])
    assert nc.find(["羽柴電装に依頼"])["candidates"] == []


@pytest.mark.parametrize("raw,label,want", [
    ("霧島 遥人様", nc.PERSON_LABEL, "霧島 遥人"),
    ("瑞穂野ケミカル株式会社 御中", nc.COMPANY_LABEL, "瑞穂野ケミカル株式会社"),
    ("瑞穂野ケミカル殿", nc.COMPANY_LABEL, "瑞穂野ケミカル"),
    ("瑞穂野ケミカル 目標", nc.COMPANY_LABEL, "瑞穂野ケミカル"),
    ("サンプル技研株式会社　作成", nc.COMPANY_LABEL, "サンプル技研株式会社"),
    ("株式会社 羽柴電装", nc.COMPANY_LABEL, "株式会社羽柴電装"),
    ("株式会社 御中", nc.COMPANY_LABEL, ""),
    ("技術部", nc.COMPANY_LABEL, ""),
    ("（伊吹 拓真）", nc.PERSON_LABEL, "伊吹 拓真"),
])
def test_clean(raw, label, want):
    assert nc.clean(raw, label) == want


def test_known_values_and_fragments_are_not_repeated(fake):
    """ルールの候補にすでにある値（空白の有無だけの違いも）と、その切れ端は足さない"""
    fake([("霧島遥人", "PER", 0.99), ("瑞穂", "ORG", 0.99), ("野ケミカル", "ORG", 0.99), ("北斗制御サービス", "ORG", 0.99)])
    r = nc.find(["霧島遥人 瑞穂 野ケミカル 北斗制御サービス"], known={"霧島 遥人", "瑞穂野ケミカル株式会社"})
    assert set(_vals(r)) == {"北斗制御サービス"}


def test_same_name_with_and_without_space_is_listed_once(fake):
    fake([("霧島 遥人", "PER", 0.99), ("霧島遥人", "PER", 0.99)])
    assert list(_vals(nc.find(["担当 霧島 遥人", "承認 霧島遥人"]))) == ["霧島 遥人"]


def test_time_limit_is_reported(fake):
    """時間の上限で途中までになったら、途中までと分かる文を返す"""
    fake([("羽柴電装", "ORG", 0.99)])
    r = nc.find([f"{i}行目 羽柴電装" for i in range(100)], max_seconds=-1)
    assert r["state"] == "partial" and "先頭0行" in r["message"] and "100行" in r["message"]


def test_off_when_parts_missing(monkeypatch):
    monkeypatch.setattr(nc, "_load_error", "")
    monkeypatch.setattr(nc, "_missing_parts", lambda: "torch")
    r = nc.find(["羽柴電装の森さん"])
    assert r["state"] == "off" and r["candidates"] == [] and "未導入" in r["message"]


def test_failure_is_reported_not_raised(monkeypatch):
    def boom(batch, batch_size=None):
        raise RuntimeError("x")
    monkeypatch.setattr(nc, "status", lambda: {"state": "ready", "message": ""})
    monkeypatch.setattr(nc, "_load", lambda: [(boom, {})])
    r = nc.find(["羽柴電装の森さん"])
    assert r["state"] == "error" and r["candidates"] == [] and "失敗" in r["message"]


# ---------- 画面の入口（/scan_candidates） ----------

@pytest.fixture
def client():
    from app import app
    return app.test_client()


def _scan(client, text, name="memo.txt"):
    return client.post("/scan_candidates", data={"file": (io.BytesIO(text.encode("utf-8")), name)},
                       content_type="multipart/form-data").get_json()


def test_scan_route_adds_ai_candidates(client, fake):
    fake([("北斗制御サービス", "ORG", 0.99)])
    data = _scan(client, "保守は北斗制御サービスに依頼する。\n")
    assert {"value": "北斗制御サービス", "label": nc.COMPANY_LABEL} in data["candidates"]
    assert data["ai"]["state"] == "ready"


def test_scan_route_reads_every_place_the_rules_read(client, fake, tmp_path):
    """本文だけでなく、ルールの候補検出が読む場所（Excel のセル・シート名・コメント等）もモデルに渡る"""
    import openpyxl
    from openpyxl.comments import Comment
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "台帳"
    ws["A1"] = "保守先"
    ws["B2"] = "北斗制御サービス"
    ws["C3"].comment = Comment("羽柴電装に確認", "x")
    p = tmp_path / "a.xlsx"
    wb.save(p)
    fake([("北斗制御サービス", "ORG", 0.99), ("羽柴電装", "ORG", 0.99)])
    data = client.post("/scan_candidates", data={"file": (io.BytesIO(p.read_bytes()), "a.xlsx")},
                       content_type="multipart/form-data").get_json()
    got = {c["value"] for c in data["candidates"] if c["label"] == nc.COMPANY_LABEL}
    assert got == {"北斗制御サービス", "羽柴電装"}


def test_scan_route_when_off_keeps_rule_candidates(client, monkeypatch):
    monkeypatch.setattr(nc, "status", lambda: {"state": "off", "message": "AI候補は未導入です"})
    data = _scan(client, "担当: 霧島課長\n瑞穂野ケミカル株式会社 御中\n")
    assert data["ai"]["state"] == "off"
    assert "瑞穂野ケミカル株式会社" in {c["value"] for c in data["candidates"]}
    assert not [c for c in data["candidates"] if "AI候補" in c["label"]]


def test_ai_candidate_is_masked_when_checked(client, fake, tmp_path):
    """AI候補にチェックを付けてマスク実行すると、その語が消える（種類は 個人名／会社名 として扱う）"""
    import json
    text = "保守は北斗制御サービスの綾瀬 真琴に依頼する。\n"
    cands = [{"value": "北斗制御サービス", "label": nc.COMPANY_LABEL}, {"value": "綾瀬 真琴", "label": nc.PERSON_LABEL}]
    resp = client.post("/process", data={"file": (io.BytesIO(text.encode("utf-8")), "memo.txt"),
                                          "auto_scan_candidates": json.dumps(cands, ensure_ascii=False)},
                       content_type="multipart/form-data")
    assert resp.status_code == 200
    out = resp.data.decode("utf-8")
    assert "北斗制御サービス" not in out and "綾瀬" not in out and "真琴" not in out
    assert "《会社名》" in out and "《個人名》" in out


# ---------- 実際のモデル（入っている環境だけ） ----------

def _real_ready():
    try:
        return nc.status()["state"] == "ready"
    except Exception:  # noqa: BLE001
        return False


@pytest.mark.skipif(not _real_ready(), reason="AI候補の部品・モデルが入っていない")
def test_real_models_find_what_rules_miss():
    r = nc.find(["保守は北斗制御サービスに依頼する。担当は綾瀬 真琴。", "センサはキーエンス製を使う。"])
    assert r["state"] == "ready"
    vals = _vals(r)
    assert vals.get("北斗制御サービス") == nc.COMPANY_LABEL
    assert vals.get("綾瀬 真琴") == nc.PERSON_LABEL
    assert "キーエンス" not in vals
