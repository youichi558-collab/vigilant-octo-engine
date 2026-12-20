"""テストから /process・/preview に値を送るときの形。

画面の「消したい文字」の欄（literal_values。1行に1つ）は、入れた文字をそのまま消す。
別の書き方（姓だけ・名だけ・読み・会社の種類の有無・住所の書き方・工事名の言い換え）も消すのは、
チェックした検出候補（auto_scan_candidates）で、種類は候補のラベルで決まる。
"""
import json

# 候補のラベル（種類）。以前は入力欄が種類ごとに分かれていて、その欄の名前で種類を決めていた
KIND_LABELS = {"customer_person": "個人名", "own_person": "個人名",
               "customer_full": "会社名", "customer_short": "会社名", "customer_abbrev": "会社名",
               "own_company": "会社名", "vendor": "会社名",
               "customer_address": "住所", "project_name": "プロジェクト名"}


def literal(*values) -> dict:
    """「消したい文字」に values を1行ずつ入れた形"""
    return {"literal_values": "\n".join(values)}


def typed(fields: dict, extra_candidates=()) -> dict:
    """{種類の名前: 値} を、その種類の検出候補にチェックを付けた形にする。種類の無い名前（番号等）は「消したい文字」に入れる"""
    cands, lines = list(extra_candidates), []
    for key, val in fields.items():
        label = next((lab for pre, lab in KIND_LABELS.items() if key.startswith(pre)), None)
        if label:
            cands.append({"value": val, "label": label})
        else:
            lines.append(val)
    form = {}
    if cands:
        form["auto_scan_candidates"] = json.dumps(cands, ensure_ascii=False)
    if lines:
        form["literal_values"] = "\n".join(lines)
    return form
