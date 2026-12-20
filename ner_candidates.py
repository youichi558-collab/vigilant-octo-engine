"""AI候補（試作）: 公開されている日本語の固有表現モデルで、氏名・会社名らしい語を「自動検出した候補」に足す。

- 候補を足すだけ。消すかどうかは、ほかの候補と同じく画面のチェックで決まる（ここでは何も消さない）
- 文書の中身は外に送らない。モデルは手元のPCで動かし、実行中はネットワークに出ない
  （モデルの入手は `python ner_candidates.py --download` のときだけ。Windows は `AI候補を入れる.bat`）
- 部品（requirements-ner.txt）やモデルが入っていなければ、何もせず「未導入」と返す。画面にもそう出す
- モデルが出した語にも、ルールの候補と同じ「候補にしない語」（部品メーカー名・一般の語）を通す

使うモデル（測定の経緯は HANDOVER.md）:
- 氏名: shibuya03/ja-pii-masker-30m（MIT、約150MB）
- 会社名: jurabi/bert-ner-japanese（CC BY-SA 3.0、約440MB）
"""
from __future__ import annotations

import os
import re
import sys
import threading
import time

# 実行中はネットワークに出ない。モデル置き場の部品（huggingface_hub）を読み込む前に決めておく必要がある
# （入手のとき＝ `python ner_candidates.py --download` だけ外す）
if not (__name__ == "__main__" and "--download" in sys.argv):
    os.environ["HF_HUB_OFFLINE"] = "1"

PERSON_LABEL = "個人名(AI候補)"
COMPANY_LABEL = "会社名(AI候補)"

# revision を固定する（置き場の中身が後から差し替わっても、確かめた版だけを使う）
MODELS = [
    {"repo": "shibuya03/ja-pii-masker-30m", "revision": "39544c4071307f6374d1930c464e2b33c58f45a9",
     "labels": {"PERSON": PERSON_LABEL},
     "files": ["config.json", "model.safetensors", "tokenizer.json", "tokenizer_config.json"]},
    {"repo": "jurabi/bert-ner-japanese", "revision": "cb88bdb615bdd81d724331bb7935f5f17657059d",
     "labels": {"人名": PERSON_LABEL, "法人名": COMPANY_LABEL},
     "files": ["config.json", "pytorch_model.bin", "special_tokens_map.json", "tokenizer_config.json", "vocab.txt"]},
]

MAX_SECONDS = 60       # 1ファイルにかける時間の上限。超えたら、そこまでの分を返し、画面に途中までと出す
MAX_LINE_CHARS = 300   # 長い行はこの長さで区切って渡す（モデルが一度に読める長さに限りがある）
MIN_SCORE = 0.5
BATCH = 16

_lock = threading.Lock()
# モデルは一度に1つの要求だけが使う（同時に走らせるとCPUの取り合いで、1つずつより何倍も遅くなる）
_infer_lock = threading.Lock()
_pipes: list | None = None
_load_error = ""

_JA_OR_WORD = re.compile(r"[一-龥々ぁ-んァ-ヶA-Za-zＡ-Ｚａ-ｚ]{2}")
_PLACE_ONLY = re.compile(r"^(?:.{2,3}[都道府県]|.{1,6}[市区町村郡])$")
_CODE_ONLY = re.compile(r"^[A-Za-z0-9０-９/\-_.\s]+$")
_STRIP = " 　\t、。，．・:：;；()（）「」『』[]［］<>＜＞\"'"


def _missing_parts() -> str:
    """動かすのに足りない部品の名前（無ければ空）。重い import はしない"""
    import importlib.util
    need = ["torch", "transformers", "fugashi", "unidic_lite", "huggingface_hub"]
    return "・".join(n for n in need if importlib.util.find_spec(n) is None)


def _models_cached() -> bool:
    from huggingface_hub import try_to_load_from_cache
    for m in MODELS:
        for f in m["files"]:
            if not isinstance(try_to_load_from_cache(m["repo"], f, revision=m["revision"]), str):
                return False
    return True


def status() -> dict:
    """{"state": "off"|"ready"|"error", "message": 画面に出す説明}。モデルは読み込まない"""
    if _load_error:
        return {"state": "error", "message": f"AI候補を使えません（読み込みに失敗: {_load_error}）。ルールで見つけた候補だけを出しています"}
    try:
        missing = _missing_parts()
        if missing or not _models_cached():
            return {"state": "off", "message": "AI候補は未導入です（ルールで見つけた候補だけを出しています）"}
    except Exception as e:  # noqa: BLE001
        return {"state": "error", "message": f"AI候補を使えません（{type(e).__name__}）。ルールで見つけた候補だけを出しています"}
    return {"state": "ready", "message": ""}


def _load():
    """モデルを読み込む（初回だけ数秒〜十数秒）。実行中はネットワークに出ない"""
    global _pipes, _load_error
    with _lock:
        if _pipes is not None:
            return _pipes
        os.environ.setdefault("TOKENIZERS_PARALLELISM", "false")
        try:
            import warnings
            warnings.filterwarnings("ignore")
            from transformers import pipeline
            from transformers.utils import logging as hf_logging
            hf_logging.set_verbosity_error()
            hf_logging.disable_progress_bar()
            pipes = []
            for m in MODELS:
                # trust_remote_code は使わない（置き場のプログラムを実行しない）
                p = pipeline("token-classification", model=m["repo"], revision=m["revision"],
                             aggregation_strategy="simple", device=-1)
                pipes.append((p, m["labels"]))
            _pipes = pipes
        except Exception as e:  # noqa: BLE001
            _load_error = type(e).__name__
            raise
        return _pipes


def _lines(texts: list[str]) -> list[str]:
    """モデルに渡す行（重複を除く。記号・数字だけの行は渡さない）"""
    out, seen = [], set()
    for t in texts:
        for line in str(t).splitlines():
            line = line.strip()
            for i in range(0, len(line), MAX_LINE_CHARS):
                part = line[i:i + MAX_LINE_CHARS]
                if part not in seen and _JA_OR_WORD.search(part):
                    seen.add(part)
                    out.append(part)
    return out


def _span_text(text: str, ent: dict) -> str:
    """モデルが出した範囲の、元の文での文字列。位置が付かないモデルは、語から元の文を探す"""
    s, e = ent.get("start"), ent.get("end")
    if s is not None and e is not None and e > s:
        return text[s:e]
    word = re.sub(r"\s+|##", "", str(ent.get("word", "")))
    if not word or "[UNK]" in word:
        return ""
    m = re.search(r"[ 　]?".join(map(re.escape, word)), text)
    return m.group(0) if m else ""


_HONORIFIC_TAIL = re.compile(r"[ 　]*(?:様|殿|御中|さん|さま|氏|各位)$")
_DEPT_TAIL = "部課係室"


def clean(value: str, label: str) -> str:
    """モデルが出した範囲から、名前でない部分（敬称・後ろに続いた別の語）を落とす。名前が残らなければ空"""
    from mask_tool import _CORP_TOKEN
    v = value.strip(_STRIP)
    while _HONORIFIC_TAIL.search(v):
        v = _HONORIFIC_TAIL.sub("", v).strip(_STRIP)
    if label == COMPANY_LABEL:
        # 「瑞穂野ケミカル 目標」「サンプル技研株式会社　作成」: 空白の後ろは別の語。会社の種類だけの語は次とつなぐ
        parts = re.split(r"[ 　]+", v)
        v = parts[0]
        if len(parts) > 1 and not _CORP_TOKEN.sub("", parts[0]).strip():
            v = parts[0] + parts[1]
        if not _CORP_TOKEN.sub("", v).strip():
            return ""  # 「株式会社」だけ
    if v and v[-1] in _DEPT_TAIL:
        return ""  # 「技術部」「総務課」は部署名
    return v


def _norm(v: str) -> str:
    return re.sub(r"[ 　]+", "", v)


def _covered(value: str, known_norm: set[str], known_cores: list[str]) -> bool:
    """すでに出ている候補と同じ（空白の有無だけの違い）か、その一部分だけの切れ端か"""
    n = _norm(value)
    return n in known_norm or any(n != c and n in c for c in known_cores)


def keep(value: str) -> bool:
    """候補に出してよい語か。ルールの候補と同じ「候補にしない語」を、モデルの結果にも通す"""
    from mask_tool import _GENERIC_COMPANY_HEADS, _MAKER_NAMES, _NOT_PERSON_WORDS
    v = value
    if not (2 <= len(v) <= 40) or "《" in v or "》" in v or "\n" in v:
        return False
    if v in _MAKER_NAMES or v in _NOT_PERSON_WORDS or v in _GENERIC_COMPANY_HEADS:
        return False
    if _PLACE_ONLY.match(v) or _CODE_ONLY.match(v):
        return False
    return True


def find(texts: list[str], known: set[str] | None = None, max_seconds: float = MAX_SECONDS) -> dict:
    """文書の文字（行の一覧）から、氏名・会社名らしい語を候補として返す。

    戻り値: {"state", "message", "candidates": [{"value", "label"}]}
    known（すでに候補に出ている値）と同じものは返さない。
    """
    st = status()
    if st["state"] != "ready":
        return {**st, "candidates": []}
    try:
        pipes = _load()
    except Exception:  # noqa: BLE001
        return {**status(), "candidates": []}

    lines = _lines(texts)
    from mask_tool import _CORP_TOKEN
    known_norm = {_norm(k) for k in (known or ())}
    known_cores = [_norm(_CORP_TOKEN.sub("", k)) for k in (known or ())]
    found: dict[str, str] = {}
    t0 = time.monotonic()
    done = 0
    try:
        for i in range(0, len(lines), BATCH):
            if time.monotonic() - t0 > max_seconds:
                break
            batch = lines[i:i + BATCH]
            for pipe, labels in pipes:
                with _infer_lock:
                    results = pipe(batch, batch_size=BATCH)
                for text, ents in zip(batch, results):
                    for ent in ents:
                        label = labels.get(ent.get("entity_group"))
                        if not label or float(ent.get("score", 0)) < MIN_SCORE:
                            continue
                        val = clean(_span_text(text, ent), label)
                        if val and keep(val) and not _covered(val, known_norm, known_cores):
                            found[val] = label
                            known_norm.add(_norm(val))  # 「霧島 遥人」の後の「霧島遥人」は同じ候補
            done += len(batch)
    except Exception as e:  # noqa: BLE001
        return {"state": "error", "candidates": [],
                "message": f"AI候補の検出に失敗しました（{type(e).__name__}）。ルールで見つけた候補だけを出しています"}

    cands = [{"value": v, "label": lab} for v, lab in found.items()]
    if done < len(lines):
        msg = (f"AI候補: {len(cands)}件を追加（時間がかかるため、{len(lines)}行のうち先頭{done}行だけを調べました。"
               "残りの行の氏名・会社名は、AI候補には出ていません）")
        return {"state": "partial", "message": msg, "candidates": cands}
    return {"state": "ready", "message": f"AI候補: {len(cands)}件を追加", "candidates": cands}


def download() -> None:
    """モデルを手元に入れる（このときだけネットワークに出る）"""
    from huggingface_hub import hf_hub_download
    for m in MODELS:
        print(f"{m['repo']} を入れています...")
        for f in m["files"]:
            hf_hub_download(m["repo"], f, revision=m["revision"])
    print("モデルを入れました。")


if __name__ == "__main__":
    if "--download" in sys.argv:
        missing = _missing_parts()
        if missing:
            sys.exit(f"部品が足りません: {missing}（先に pip install -r requirements-ner.txt）")
        download()
        r = find(["打合せには瑞穂野ケミカルの霧島課長が出席した。"])
        print("動作確認:", r["state"], [c["value"] for c in r["candidates"]])
    else:
        print(status())
