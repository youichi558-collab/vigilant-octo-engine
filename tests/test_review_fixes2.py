"""全体レビュー（2026-12-21）の続き: 値が残る側の指摘（HANDOVER §5 の 0d）。

a. Word の「改行なしハイフン」（w:noBreakHyphen）で区切った番号が残る
b. Excel の印刷ヘッダー/フッターで「&」を含む値が残る（Excel は && と保存する）
c. 合字（ﬁ）・Ⅲ・№・① で書かれた字が、入力欄の値では消えない
d. PDF: 同じページに普通の書き方があると、描いた順が逆の値が入力欄では塗られない
e. PDF: 英語の行末ハイフネーションで分かれた値が残る
f. 1行に区切って入れた値のうち、数字だけ・1文字の部分が黙って捨てられる
g. 「霧島 遥人 様」の姓、本文の「氏名：」「名前：」が候補に出ない
h. 「客先：瑞穂野（担当：真壁）」「客先:トーワ,担当:霧島」「客先：ﾄｰﾜ」で客先の名前が候補に出ない
"""
import html
import io
import zipfile
from pathlib import Path

import pytest

import mask_tool as m
from test_review_fixes import FONT, client, docx_with_body, pdf_text, post, r  # noqa: F401


def values(text):
    return [c["value"] for c in m.scan_text_candidates(text)]


# ---- a. Word: 改行なしハイフン ----

NBH = "<w:r><w:noBreakHyphen/></w:r>"


@pytest.mark.parametrize("body", [
    r("番号 EQ") + NBH + r("2024") + NBH + r("0815 です"),
    '<w:r><w:t xml:space="preserve">番号 EQ</w:t><w:noBreakHyphen/><w:t>2024</w:t><w:noBreakHyphen/><w:t>0815 です</w:t></w:r>',
])
def test_docx_no_break_hyphen(client, body):
    raw = docx_with_body(f"<w:p>{body}</w:p>")
    assert m.audit_docx(io.BytesIO(raw), ["EQ-2024-0815"], [], False)   # 検査も見つける
    out, _, audit = post(client, "a.docx", raw, "EQ-2024-0815")
    xml = zipfile.ZipFile(io.BytesIO(out)).read("word/document.xml").decode()
    assert "2024" not in xml and "0815" not in xml and "《マスク》" in xml and "です" in xml
    assert audit == []


def test_docx_no_break_hyphen_kept_when_not_masked(client):
    """消さない文字のハイフンは、見た目が同じ字（U+2011）として残る"""
    raw = docx_with_body("<w:p>" + r("型式 FR") + NBH + r("A840 と 鈴木一郎") + "</w:p>")
    out, _, _ = post(client, "a.docx", raw, "鈴木一郎")
    from docx import Document
    assert Document(io.BytesIO(out)).paragraphs[0].text == "型式 FR\u2011A840 と 《マスク》"


# ---- b. Excel: 印刷ヘッダーの「&」 ----

def xlsx_with_header(header, footer, stored=False):
    """Excel が保存する形（文字の & は && ）で印刷ヘッダー/フッターを入れる。openpyxl は & を重ねずに書くので書き換える"""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "本文"
    ws.oddHeader.center.text = "ZZHEAD"
    ws.oddFooter.left.text = "ZZFOOT"
    buf = io.BytesIO()
    wb.save(buf)
    src = zipfile.ZipFile(io.BytesIO(buf.getvalue()))
    out = io.BytesIO()
    # stored=True: Excel が保存する形そのまま（記号は &P、文字の & は &&）で渡す
    esc = (lambda t: t.replace("&", "&amp;")) if stored else (lambda t: t.replace("&", "&amp;&amp;"))
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                data = data.decode().replace("ZZHEAD", esc(header)).replace("ZZFOOT", esc(footer)).encode()
            z.writestr(info, data)
    return out.getvalue()


@pytest.mark.parametrize("value", ["J&J商事", "R&Dセンター瑞穂野", "A&Co商会"])
def test_xlsx_header_with_ampersand(client, value):
    import openpyxl
    raw = xlsx_with_header(value, "担当 " + value + " 御中")
    assert "&amp;&amp;" in zipfile.ZipFile(io.BytesIO(raw)).read("xl/worksheets/sheet1.xml").decode()
    assert m.audit_xlsx(io.BytesIO(raw), [value], [], False)
    out, _, audit = post(client, "a.xlsx", raw, value)
    xml = html.unescape(zipfile.ZipFile(io.BytesIO(out)).read("xl/worksheets/sheet1.xml").decode())
    assert "商事" not in xml and "瑞穂野" not in xml and "商会" not in xml and "御中" in xml
    assert audit == []
    openpyxl.load_workbook(io.BytesIO(out))


def test_xlsx_header_ampersand_and_codes_kept_when_other_value_masked(client):
    raw = xlsx_with_header("A&&B 鈴木一郎", "&P / &N 鈴木&B一郎 R&&D", stored=True)
    out, _, _ = post(client, "a.xlsx", raw, "鈴木一郎")
    xml = html.unescape(zipfile.ZipFile(io.BytesIO(out)).read("xl/worksheets/sheet1.xml").decode())
    assert "A&&B 《マスク》" in xml                 # 文字の & は && のまま
    assert "&P / &N 《マスク》 R&&D" in xml         # ページ番号の記号はそのまま、文字の & は && のまま


# ---- c. 合字・ローマ数字・囲み数字 ----

@pytest.mark.parametrize("value,body", [
    ("Fujifilm", "Supplier Fuji\ufb01lm Co."), ("Office", "O\ufb03ce 宛"), ("III号機", "\u2162号機の改造"),
    ("No2ライン", "\u21162ライン"), ("1号機", "\u2460号機"), ("TEL窓口", "\u2121窓口"), ("100kg", "100\u338f"),
    ("Fuji\ufb01lm", "Supplier Fujifilm Co."), ("\u2162号機", "III号機の改造"), ("\u2460号機", "1号機の点検"),
])
def test_compatibility_characters_match(client, value, body):
    out, _, audit = post(client, "a.txt", body.encode(), value)
    assert "《マスク》" in out.decode(), out.decode()
    assert audit == []


def test_compatibility_characters_in_pdf(client):
    import fitz
    doc = fitz.open()
    page = doc.new_page()
    font = "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"
    if not Path(font).exists():
        pytest.skip("合字のある字体が無い")
    page.insert_font(fontname="dj", fontfile=font)
    page.insert_text((60, 100), "Supplier Fuji\ufb01lm O\ufb03ce", fontname="dj", fontsize=11)
    raw = doc.tobytes()
    assert "\ufb01" in fitz.open(stream=raw, filetype="pdf")[0].get_text()
    out, _, audit = post(client, "a.pdf", raw, "Fujifilm", "Office")
    text = pdf_text(out)
    assert "Fuji" not in text and "lm" not in text and "ce" not in text and "Supplier" in text
    assert audit == []


def test_compatibility_alternatives_do_not_widen_matches(client):
    out, _, _ = post(client, "a.txt", "II号機 と IV号機 と 2号機".encode(), "III号機", "1号機")
    assert out.decode() == "II号機 と IV号機 と 2号機"


# ---- d. PDF: 描いた順が逆の値 ----

def test_pdf_reversed_draw_order_with_normal_occurrence(client):
    import fitz
    doc = fitz.open()
    page = doc.new_page()
    try:
        page.insert_font(fontname="jp", fontfile=FONT)
    except Exception:
        pytest.skip("日本語フォントが無い")
    page.insert_text((60, 100), "担当: 鈴木一郎 様", fontname="jp", fontsize=11)
    page.insert_text((322, 300), "一郎", fontname="jp", fontsize=11)   # 表題欄: 「一郎」を先に、左に「鈴木」を後から
    page.insert_text((300, 300), "鈴木", fontname="jp", fontsize=11)
    page.insert_text((60, 400), "以上", fontname="jp", fontsize=11)
    out, _, audit = post(client, "a.pdf", doc.tobytes(), "鈴木一郎")
    text = pdf_text(out)
    assert "鈴木" not in text and "一郎" not in text and "担当" in text and "様" in text and "以上" in text
    assert audit == []


# ---- e. PDF: 英語の行末ハイフネーション ----

def hyphenated_pdf():
    import fitz
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((60, 100), "The supplier named in this contract is Mizuhono Chemi-", fontname="helv", fontsize=11)
    page.insert_text((60, 114), "cal Co., Ltd. is the customer.", fontname="helv", fontsize=11)
    page.insert_text((60, 150), "Model FR-A840-", fontname="helv", fontsize=11)
    page.insert_text((60, 164), "0.4K is used.", fontname="helv", fontsize=11)
    return doc.tobytes()


def test_pdf_value_hyphenated_at_line_end(client):
    out, _, audit = post(client, "a.pdf", hyphenated_pdf(), "Mizuhono Chemical")
    text = pdf_text(out)
    assert "Mizuhono" not in text and "Chemi" not in text and "cal Co" not in text
    assert "supplier named" in text and "Ltd" in text and "FR-A840" in text
    assert audit == []


def test_pdf_audit_and_candidate_paths_see_hyphenated_value(client):
    import json
    raw = hyphenated_pdf()
    cand = json.dumps([{"value": "Mizuhono Chemical", "label": "会社名"}])
    out, _, audit = post(client, "a.pdf", raw, extra={"auto_scan_candidates": cand})
    text = pdf_text(out)
    assert "Mizuhono" not in text and "Chemi" not in text and "cal Co" not in text and "supplier named" in text
    assert audit == []


def test_text_value_hyphenated_at_line_end(client):
    out, _, _ = post(client, "a.txt", "Supplier: Mizuhono Chemi-\ncal Co., Ltd.".encode(), "Mizuhono Chemical")
    assert "Chemi" not in out.decode() and "Supplier" in out.decode()
    # 行末でないハイフンは、値に無ければ一致しない
    out, _, _ = post(client, "a.txt", "Mizuhono Chemi-cal".encode(), "Mizuhono Chemical")
    assert out.decode() == "Mizuhono Chemi-cal"


# ---- f. 区切って捨てた部分を知らせる ----

def test_dropped_parts_are_reported(client):
    out, warnings, _ = post(client, "a.txt", "担当 鈴木一郎 TEL 090-1234-5678 番号 67890".encode(),
                            "鈴木一郎、090-1234-5678", "設備X、67890")
    text = out.decode()
    assert "鈴木一郎" not in text and "090-1234-5678" in text and "67890" in text
    hit = [w for w in warnings if "別の行" in w]
    assert len(hit) == 1 and "090-1234-5678" in hit[0] and "67890" in hit[0], warnings


def test_number_with_comma_is_not_reported_as_dropped(client):
    _, warnings, _ = post(client, "a.txt", "金額 1,234 円 と 鈴木一郎、綾瀬真琴".encode(), "1,234", "鈴木一郎、綾瀬真琴")
    assert not [w for w in warnings if "別の行" in w], warnings


# ---- g. 候補: 「姓 名 様」・「氏名：」 ----

def test_surname_before_given_name_with_honorific():
    got = values("生産技術部　霧島 遥人 様\n以上")
    assert "霧島 遥人" in got, got
    got = values("品質保証部 綾瀬　真琴 殿")
    assert "綾瀬　真琴" in got or "綾瀬 真琴" in got, got


def test_full_name_candidate_masks_surname_too(client):
    import json
    text = "生産技術部　霧島 遥人 様\n霧島さんに確認。"
    cands = [c for c in m.scan_text_candidates(text)]
    out, _, _ = post(client, "a.txt", text.encode(), extra={"auto_scan_candidates": json.dumps(cands, ensure_ascii=False)})
    assert "霧島" not in out.decode() and "遥人" not in out.decode(), out.decode()


@pytest.mark.parametrize("text,name", [("氏名：綾瀬 真琴", "綾瀬 真琴"), ("氏名: 綾瀬真琴", "綾瀬真琴"), ("お名前：真壁 涼", "真壁 涼"),
                                       ("名前：早乙女", "早乙女")])
def test_name_label_in_body(text, name):
    assert name in values(text), values(text)


def test_department_words_are_not_a_full_name():
    """「設計課 様」の『設計課』は以前からの敬称の決まりで候補になる（消しすぎの側の指摘。ここでは扱わない）。
    新しい「姓 名 様」の決まりが、部と課をつないだ候補を足さないことだけを見る"""
    assert not [v for v in values("技術部 設計課 様") if " " in v]


@pytest.mark.parametrize("text", ["氏名：変更", "名前：未定", "ファイル名前：設定", "品質 管理 様", "関係 各位 様",
                                  "仕様 変更 様式", "氏名：担当者"])
def test_general_words_are_not_person_candidates(text):
    assert values(text) == [], values(text)


# ---- h. 客先の見出しの後ろ: かっこ・カンマで続く別の見出し、半角カナ ----

@pytest.mark.parametrize("text,name", [
    ("客先：瑞穂野（担当：真壁）", "瑞穂野"), ("客先:トーワ,担当:霧島", "トーワ"), ("客先：トーワ／納期：3月", "トーワ"),
    ("客先：ﾄｰﾜ", "ﾄｰﾜ"), ("客先 ﾄｰﾜ", "ﾄｰﾜ"), ("客先：トーワ(担当:霧島)", "トーワ"), ("■客先　トーワ", "トーワ"),
    ("・納入先 瑞穂野", "瑞穂野"),
])
def test_customer_label_followed_by_another_label(text, name):
    assert name in values(text), values(text)


# ---- 独立した残存チェック（tests/leak_check.py）も、同じ見落としをしないこと ----

def test_leak_check_sees_no_break_hyphen_and_line_end_hyphenation(client, tmp_path):
    from leak_check import ooxml_leaks, pdf_leaks
    raw = docx_with_body("<w:p>" + r("番号 EQ") + NBH + r("2024") + NBH + r("0815 です") + "</w:p>")
    src = tmp_path / "in.docx"
    src.write_bytes(raw)
    assert ooxml_leaks(src, ["EQ-2024-0815"])
    out, _, _ = post(client, "a.docx", raw, "EQ-2024-0815")
    dst = tmp_path / "out.docx"
    dst.write_bytes(out)
    assert ooxml_leaks(dst, ["EQ-2024-0815", "2024", "0815"]) == {}

    raw = hyphenated_pdf()
    src = tmp_path / "in.pdf"
    src.write_bytes(raw)
    assert pdf_leaks(src, ["Mizuhono Chemical"])
    out, _, _ = post(client, "a.pdf", raw, "Mizuhono Chemical")
    dst = tmp_path / "out.pdf"
    dst.write_bytes(out)
    assert pdf_leaks(dst, ["Mizuhono Chemical", "Mizuhono", "Chemi"]) == {}


def test_tool_audit_sees_values_the_mask_would_have_missed(tmp_path):
    """ツール自身のマスク後検査も、合字・行末のハイフネーションで書かれた値を見つける"""
    import app
    import fitz
    rules = app.build_literal_rules([("Mizuhono Chemical", "《マスク》"), ("Fujifilm", "《マスク》")])
    src = tmp_path / "in.pdf"
    src.write_bytes(hyphenated_pdf())
    assert m.audit_pdf(src, [], rules, False)
    assert m.audit_text_file("Supplier Fuji\ufb01lm".encode(), [], rules, False, suffix=".txt")
