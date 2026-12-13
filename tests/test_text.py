"""テキストファイル: ラベル置換と表記ゆれ"""
import pytest
from mask_tool import mask_text_file

from leak_check import find_in_text


def mask(tmp_path, content: str, rules, encoding="utf-8") -> str:
    src = tmp_path / "in.txt"
    dst = tmp_path / "out.txt"
    src.write_bytes(content.encode(encoding))
    mask_text_file(src, dst, rules)
    return dst.read_bytes().decode(encoding)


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


@pytest.mark.parametrize("entered,written", [
    ("霧島 遥人", "霧島遥人"),      # 入力は姓名の間に空白、本文は詰めて書く
    ("霧島　遥人", "霧島遥人"),
    ("霧島遥人", "霧島　遥人"),     # 逆（従来から対応）
])
def test_space_in_value_is_optional(entered, written):
    """氏名の間の空白は、入力・本文のどちらにあっても無くても消える"""
    from app import build_literal_rules
    from mask_tool import apply_rules
    out, _ = apply_rules(f"担当 {written} 様", build_literal_rules([(entered, "《マスク》")]))
    assert out == "担当 《マスク》 様", out


@pytest.mark.parametrize("entered", ["霧島 遥人、綾瀬 真琴", "霧島 遥人,綾瀬 真琴", "霧島 遥人／綾瀬 真琴"])
def test_several_values_in_one_field(entered):
    """1つの欄に複数の名前を区切って入れても、それぞれが消える（欄の数が足りないとこうする）"""
    from app import build_literal_rules, collect_entered_values
    from mask_tool import apply_rules
    entries = collect_entered_values({"val_0": entered}, [{"label": "《マスク》"}])
    out, _ = apply_rules("担当: 霧島 遥人 様\n副担当: 綾瀬 真琴 様", build_literal_rules(entries))
    assert "霧島" not in out and "綾瀬" not in out, out


def test_separator_inside_number_does_not_split_off_digits():
    """「PO-1,234」のような値は、区切った後の数字だけ（234）を対象にしない"""
    from app import collect_entered_values
    values = [v for v, _ in collect_entered_values({"val_0": "PO-1,234"}, [{"label": "x"}])]
    assert "234" not in values and "PO-1,234" in values


# ---------- 12周目: 文字コード ----------
# Windowsのメモ帳で「Unicode」を選ぶと UTF-16、古いUNIX系・メールの書き出しは EUC-JP / ISO-2022-JP。
# Shift_JIS として読み違えると値が見つからず、文字化けした出力に元の文字の一部が残ったまま
# 「完了」になっていた。読めない文字コードは黙って通さず止める。

ENCODINGS = ["utf-8", "utf-8-sig", "utf-16", "utf-16-le", "utf-16-be", "utf-32",
             "cp932", "euc_jp", "iso2022_jp"]
MEMO = ("打合せメモ\r\n宛先: {company} 御中\r\n担当: {person} 様\r\n"
        "設備番号 {equip}・電話 {phone}\r\nカタカナ ケミカル アイウエオ ガギグゲゴ\r\n")


def _all_forms_left(raw: bytes, secrets) -> list[str]:
    """出力のバイト列を、ありうる文字コードすべてで読んで値を探す（ツールの読み方に頼らない）"""
    left = set()
    for enc in ("utf-8", "utf-16-le", "utf-16-be", "utf-32-le", "cp932", "euc_jp", "iso2022_jp"):
        for off in (0, 1, 2, 3):
            text = raw[off:].decode(enc, errors="ignore")
            left.update(find_in_text(text, secrets))
    return sorted(left)


@pytest.mark.parametrize("encoding", ENCODINGS)
def test_text_encodings_are_read_correctly(tmp_path, rules, secrets, encoding):
    from conftest import COMPANY, EQUIP, PERSON, PHONE
    content = MEMO.format(company=COMPANY, person=PERSON, equip=EQUIP, phone=PHONE)
    src = tmp_path / "in.txt"
    src.write_bytes(content.encode(encoding))
    assert _all_forms_left(src.read_bytes(), secrets), "前提: 入力には値が入っている"
    dst = tmp_path / "out.txt"
    n = mask_text_file(src, dst, rules)
    assert n == len(secrets), f"{encoding}: 置換 {n} 件"
    assert _all_forms_left(dst.read_bytes(), secrets) == []
    out_raw = dst.read_bytes()
    # 入力と同じ文字コードで書き戻す（Excel・メモ帳で開いたときに文字化けしない）
    out = out_raw.decode(encoding)
    assert "カタカナ ケミカル アイウエオ ガギグゲゴ" in out, "文字化けしている"
    if encoding in ("utf-8-sig", "utf-16", "utf-32"):
        assert out_raw[:2] == src.read_bytes()[:2], "BOMが無くなった"
    if encoding == "utf-8":
        assert not out_raw.startswith(b"\xef\xbb\xbf"), "BOMを足した"


@pytest.mark.parametrize("encoding", ["utf-16", "euc_jp", "iso2022_jp"])
def test_text_candidates_and_audit_other_encodings(encoding):
    from mask_tool import audit_file, scan_file_candidates
    from conftest import COMPANY, EQUIP, PERSON, PHONE
    raw = MEMO.format(company=COMPANY, person=PERSON, equip=EQUIP, phone=PHONE).encode(encoding)
    assert any(c["value"] == PHONE for c in scan_file_candidates("m.txt", raw)), "候補に出ない"
    assert audit_file("m.txt", raw, literal_texts=[COMPANY]), "マスク後検査が残存を見逃す"


def test_unreadable_text_is_refused(tmp_path, rules):
    """どの文字コードでも読めないテキストは、文字化けしたまま出力せず止める"""
    from mask_tool import UnsupportedFormatError, process_file
    src = tmp_path / "in.txt"
    src.write_bytes(bytes(range(0x80, 0x100)) * 4)
    with pytest.raises(UnsupportedFormatError):
        process_file(src, tmp_path / "out.txt", rules)
    assert not (tmp_path / "out.txt").exists()


# ---------- 12周目: HTML・XML・JSON の別の書き方 ----------
# 同じ文字を数値文字参照（&#23665;）・\u エスケープで書ける。Word/Excel が書き出したHTMLは
# 語の途中にタグが入る（山田<span>工業</span>）。どれも値が残り、マスク後検査も見逃していた。

V = "山田工業株式会社"


def _independent_view(raw: str, suffix: str) -> str:
    """ツールの処理を使わず、標準ライブラリで「読んだときの文字」にする"""
    import html as _html
    import json as _json
    import re as _re
    if suffix == ".json":
        def walk(o):
            if isinstance(o, dict):
                return " ".join(f"{k} {walk(v)}" for k, v in o.items())
            if isinstance(o, list):
                return " ".join(walk(v) for v in o)
            return str(o)
        return walk(_json.loads(raw))
    return _html.unescape(_re.sub(r"<[^>]*>", "", raw)) + _html.unescape(raw)


STRUCTURED = {
    "dec.html": "<p>宛先 " + "".join(f"&#{ord(c)};" for c in V) + " 御中</p>",
    "hex.xml": "<a>" + "".join(f"&#x{ord(c):x};" for c in V) + "</a>",
    "mixed.htm": "<p>宛先 山田&#24037;業株式会社 御中</p>",
    "span.html": "<p>宛先 山田<span lang=EN-US>工業</span>株式会社 御中</p>",
    "span2.html": "<td><b>山田</b><span style='x'>工業</span>株式<br>会社</td>",
    "u.json": '{"customer": "' + "".join(f"\\u{ord(c):04x}" for c in V) + '", "note": "\\u5fa1\\u4e2d"}',
    "u_upper.json": '{"c": "' + "".join(f"\\u{ord(c):04X}" for c in V) + '"}',
}


@pytest.mark.parametrize("name", STRUCTURED)
def test_structured_text_other_spellings_removed(tmp_path, name):
    from pathlib import Path as _P
    from app import build_literal_rules
    from mask_tool import process_file
    suffix = _P(name).suffix
    content = STRUCTURED[name]
    assert V in _independent_view(content, suffix), "前提: 読むと値が出る"
    src = tmp_path / name
    src.write_text(content, encoding="utf-8")
    out = tmp_path / ("out" + suffix)
    process_file(src, out, build_literal_rules([(V, "《マスク》")]))
    masked = out.read_text(encoding="utf-8")
    assert V not in _independent_view(masked, suffix), masked
    if suffix == ".json":
        import json as _json
        _json.loads(masked)  # 壊さない
    else:
        assert masked.count("<") == content.count("<"), "タグを消した"


@pytest.mark.parametrize("name", STRUCTURED)
def test_structured_text_audit_sees_other_spellings(name):
    from mask_tool import audit_file
    assert audit_file(name, STRUCTURED[name].encode("utf-8"), literal_texts=[V]), "マスク後検査が見逃す"


@pytest.mark.parametrize("written", ["A&amp;B工業", "A&#38;B工業", "A&#x26;B工業", "A＆B工業"])
def test_ampersand_in_value_html(tmp_path, written):
    """社名の「&」はHTMLでは &amp; 等と書かれる"""
    from app import build_literal_rules
    from mask_tool import audit_file, process_file
    src = tmp_path / "a.html"
    src.write_text(f"<p>宛先 {written} 御中</p>", encoding="utf-8")
    out = tmp_path / "out.html"
    process_file(src, out, build_literal_rules([("A&B工業", "《マスク》")]))
    masked = out.read_text(encoding="utf-8")
    assert "B工業" not in masked and "<p>" in masked, masked
    assert audit_file("a.html", src.read_bytes(), literal_texts=["A&B工業"]), "検査が見逃す"


def test_shift_jis_csv_stays_shift_jis(tmp_path, rules, secrets):
    """Shift_JIS のCSVは Shift_JIS のまま出す。UTF-8（BOMなし）で出すと日本語版 Excel で文字化けし、
    マスク後に目で確かめられない"""
    src = tmp_path / "list.csv"
    src.write_bytes(f"設備番号,客先\r\n{secrets[3]},{secrets[0]}\r\n".encode("cp932"))
    dst = tmp_path / "out.csv"
    mask_text_file(src, dst, rules)
    text = dst.read_bytes().decode("cp932")  # Shift_JIS として読める
    assert text.startswith("設備番号,客先\r\n") and "《マスク》,《マスク》" in text


# ---------- 13周目: 数字は同じ数字にだけ一致させる ----------
# 値の数字が「どの数字でも」一致していたため、製造番号 20240815 を入れると日付・金額など
# 同じ桁数の数字が全部消え、Officeの全パートの掃除では色の定義（00000000）まで書き換えて
# Excel が開けなくなっていた。許すのは全角/半角の違いだけ。

@pytest.mark.parametrize("entered,other", [
    ("20240815", "20261201"),
    ("03-1234-5678", "09-9999-9999"),
    ("EQ-2024-0815", "EQ-1999-0000"),
    ("4500012345", "1234567890"),
])
def test_digits_match_only_same_digits(entered, other):
    from app import build_literal_rules
    from mask_tool import apply_rules
    rules = build_literal_rules([(entered, "《マスク》")])
    assert apply_rules(f"対象 {other} 以上", rules)[0] == f"対象 {other} 以上"
    wide = entered.translate(str.maketrans("0123456789-", "０１２３４５６７８９－"))
    assert apply_rules(f"対象 {wide} 以上", rules)[0] == "対象 《マスク》 以上"


def test_numeric_value_does_not_break_xlsx(tmp_path):
    """数字だけの値を入れても、Excel の色・書式などの定義を書き換えず、開けるまま"""
    import openpyxl
    from openpyxl import Workbook
    from app import build_literal_rules
    from leak_check import ooxml_leaks
    from mask_tool import process_file
    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = "発注番号", "4500012345"
    ws["A2"], ws["B2"] = "製造番号", 20240815          # 数値として入ったセル
    ws["A3"], ws["B3"] = "日付", 20261201
    src = tmp_path / "n.xlsx"
    wb.save(src)
    out = tmp_path / "o.xlsx"
    process_file(src, out, build_literal_rules([("4500012345", "《マスク》"), ("20240815", "《マスク》")]))
    assert ooxml_leaks(out, ["4500012345", "20240815"]) == {}
    wb2 = openpyxl.load_workbook(out)   # 開ける
    assert wb2.active["B3"].value == 20261201  # 関係ない数字は残る


# ---------- 31周目: Word が書き出した HTML の作成者・手元のフォルダー・埋め込み画像 ----------
# Office の文書では作成者名・手元のフォルダーのパスを値に関係なく消しているが、Word が「Webページ」
# として書き出した HTML（.htm）では残っていた。HTML に直接埋め込んだ画像（data:）は黙って通っていた

_WORD_HTML = '''<html xmlns:o="urn:schemas-microsoft-com:office:office"><head>
<meta name="author" content="Ichiro Suzuki">
<!--[if gte mso 9]><xml><o:DocumentProperties><o:Author>suzuki.ichiro</o:Author>
<o:LastAuthor>Taro Yamada</o:LastAuthor></o:DocumentProperties></xml><![endif]-->
</head><body><p>本文 hello suzuki.ichiro</p>
<a href="file:///C:/Users/suzuki.ichiro/Desktop/case/mitsumori.xlsx">見積</a>
<a href="\\\\fileserver\\share\\Yamada\\a.docx">共有</a>
<img src="C:\\Users\\suzuki.ichiro\\Pictures\\logo.png">
<img src="spec.files/image001.png"><a href="https://example.com/a/b">web</a>
</body></html>'''


def test_word_html_authors_and_local_paths_removed(tmp_path):
    from mask_tool import process_file
    from app import build_literal_rules
    src, out = tmp_path / "spec.htm", tmp_path / "out.htm"
    src.write_text(_WORD_HTML, encoding="utf-8")
    warnings = process_file(src, out, build_literal_rules([("無関係な値", "《マスク》")]))
    text = out.read_text(encoding="utf-8")
    assert not find_in_text(text, ["suzuki.ichiro", "Ichiro Suzuki", "Taro Yamada", "fileserver", "Yamada"]), text
    assert "mitsumori.xlsx" in text and "logo.png" in text, "ファイル名は残す"
    assert "spec.files/image001.png" in text and "https://example.com/a/b" in text, "相対パス・Webのリンクは変えない"
    assert any("作成者" in w for w in warnings) and any("フォルダー" in w for w in warnings), warnings


def test_html_data_uri_image_warned(tmp_path):
    from mask_tool import process_file
    from app import build_literal_rules
    src, out = tmp_path / "a.html", tmp_path / "out.html"
    src.write_text('<p>x</p><img src="data:image/png;base64,iVBORw0KGgo="><div style="background:url(data:image/jpeg;base64,/9j/)">',
                   encoding="utf-8")
    warnings = process_file(src, out, build_literal_rules([("無関係な値", "《マスク》")]))
    assert any("埋め込まれた画像" in w and "2" in w for w in warnings), warnings
