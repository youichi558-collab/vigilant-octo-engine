"""テキストファイル: ラベル置換と表記ゆれ"""
from mask_tool import mask_text_file

from leak_check import find_in_text


def mask(tmp_path, content: str, rules, encoding="utf-8") -> str:
    src = tmp_path / "in.txt"
    dst = tmp_path / "out.txt"
    src.write_bytes(content.encode(encoding))
    mask_text_file(src, dst, rules)
    return dst.read_text(encoding="utf-8")


def test_all_values_removed(tmp_path, rules, secrets):
    out = mask(tmp_path, "\n".join(f"項目: {s}" for s in secrets), rules)
    assert find_in_text(out, secrets) == []
    assert out.count("《マスク》") == len(secrets)
    assert "項目:" in out  # 機密以外は残る


def test_fullwidth_digits_and_hyphen_variants(tmp_path, rules):
    # 同じ電話番号の全角・長音記号・全角ハイフン表記
    out = mask(tmp_path, "０３－１２３４－５６７８ / 03ー1234ー5678 / 03−1234−5678", rules)
    assert "1234" not in out and "１２３４" not in out


def test_spaced_characters(tmp_path, rules):
    # 均等割り付けの手打ち（文字の間に全角/半角スペース）
    out = mask(tmp_path, "担当 鈴　木　一　郎 / 鈴 木 一 郎", rules)
    assert "鈴" not in out


def test_longer_value_applied_first(tmp_path):
    from app import build_literal_rules
    rules = build_literal_rules([("山田", "《A》"), ("山田工業株式会社", "《B》")])
    out = mask(tmp_path, "山田工業株式会社 の 山田", rules)
    assert out == "《B》 の 《A》"


def test_cp932_input(tmp_path, rules, secrets):
    out = mask(tmp_path, f"納入先 {secrets[0]}", rules, encoding="cp932")
    assert find_in_text(out, secrets) == []


def test_process_file_refuses_unsupported(tmp_path, rules):
    """非対応形式はコピーせず、例外で知らせる（コピーすると未マスクのファイルが出力に混ざる）"""
    import pytest
    from mask_tool import UnsupportedFormatError, process_file
    src = tmp_path / "a.pptx"
    src.write_bytes(b"dummy")
    with pytest.raises(UnsupportedFormatError):
        process_file(src, tmp_path / "b.pptx", rules)
    assert not (tmp_path / "b.pptx").exists()
