"""マスクツールの自動テスト共通設定。

テストは「マスク後のファイルのどこにも機密値が残っていないこと」を、
マスクツール自身の検査機能(audit_*)とは独立した方法で確かめる（leak_check.py）。
ツールの検査は自分が知っている場所しか見ないため、それだけで合否を決めると
ツールと同じ見落としをテストも共有してしまう。
"""
import sys
from pathlib import Path

import pytest

MASK_DIR = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(MASK_DIR))
sys.path.insert(0, str(Path(__file__).resolve().parent))

# テスト用の架空の機密値（実在の客先・人物とは無関係）
COMPANY = "山田工業株式会社"
PERSON = "鈴木一郎"
PHONE = "03-1234-5678"
EQUIP = "EQ-2024-0815"
SECRETS = [COMPANY, PERSON, PHONE, EQUIP]


@pytest.fixture
def secrets():
    return list(SECRETS)


@pytest.fixture
def rules():
    """画面で値を入力したときと同じ作り方のルール（長い値から適用）"""
    from app import build_literal_rules
    return build_literal_rules([(s, "《マスク》") for s in SECRETS])


@pytest.fixture(autouse=True)
def _no_ai_candidates(request, monkeypatch):
    """AI候補（ner_candidates.py）は、モデルが入っている環境でも既定では切る。

    入っているかどうかで候補の一覧が変わると、ほかのテストの結果が環境で変わってしまうため。
    AI候補そのものを確かめるテストは @pytest.mark.ai_candidates を付けて、この切り替えを外す。
    """
    if request.node.get_closest_marker("ai_candidates"):
        return
    import ner_candidates
    monkeypatch.setattr(ner_candidates, "status", lambda: {
        "state": "off", "message": "AI候補は未導入です（ルールで見つけた候補だけを出しています）"})
