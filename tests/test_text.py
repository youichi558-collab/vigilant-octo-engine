"""テキストファイル: ラベル置換と表記ゆれ"""
import pytest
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
    src = tmp_path / "a.odp"
    src.write_bytes(b"dummy")
    with pytest.raises(UnsupportedFormatError):
        process_file(src, tmp_path / "b.odp", rules)
    assert not (tmp_path / "b.odp").exists()


def test_number_candidates_not_cut_from_longer_codes():
    """注文番号・図番の一部（PO-2025-08812 の 025-0881）を郵便番号・電話番号として拾わない。
    検出候補は最初からチェックされるため、誤検出は他の番号の一部を塗りつぶしてしまう"""
    from mask_tool import scan_text_candidates
    text = "注文番号 PO-2025-08812\n図番 A0312-34-56789\n〒999-0123\nTEL 0299-12-3456"
    found = {(c["label"], c["value"]) for c in scan_text_candidates(text)}
    values = {v for _, v in found}
    assert "025-0881" not in values
    assert not any(v.startswith("0312-34-5678") for v in values)
    # 本物は拾う
    assert any("999-0123" in v for v in values)
    assert "0299-12-3456" in values


@pytest.mark.parametrize("entered,written", [
    ("ＭＺ－Ｌ３－０４２５", "MZ-L3-0425"),     # 全角で入力、本文は半角
    ("MZ-L3-0425", "ＭＺ－Ｌ３－０４２５"),     # 半角で入力、本文は全角
    ("（株）瑞穂野", "(株)瑞穂野"),             # 括弧の全角・半角
    ("ミズホノケミカル", "ﾐｽﾞﾎﾉｹﾐｶﾙ"),          # 本文が半角カナ（濁点は別の文字）
    ("ﾐｽﾞﾎﾉｹﾐｶﾙ", "ミズホノケミカル"),          # 半角カナで入力
    ("MIZUHONO", "ＭＩＺＵＨＯＮＯ"),
])
def test_full_and_half_width_variants(entered, written):
    """入力した値と本文で、全角・半角（英字・記号・カナ）が違っても消える"""
    from app import build_literal_rules
    from mask_tool import apply_rules
    rules = build_literal_rules([(entered, "《マスク》")])
    out, n = apply_rules(f"宛先 {written} 御中", rules)
    assert out == "宛先 《マスク》 御中", out
