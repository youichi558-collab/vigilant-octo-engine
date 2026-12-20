"""「客先」「納入先」等の見出しの隣に書いた会社名を候補に出す。

利用者の指摘（2026-12-20）: 「客先という文字は検出できてるのに客先の名前は検出できてない」。
会社の種類（株式会社）も業種の語尾（〜ケミカル）も付かない名前（トーワ・瑞穂野）は、
「客先名：」と「名」とコロンの両方がある書き方でしか候補に出なかった。
見出しの語（客先）そのものは会社の名前ではないので候補にしない。
"""
import io

import pytest

import mask_tool as m


def values(text):
    return [c["value"] for c in m.scan_text_candidates(text)]


@pytest.mark.parametrize("name", ["トーワ", "瑞穂野", "TOWA", "あけぼの食品"])
@pytest.mark.parametrize("form", [
    "客先：{}", "客先: {}", "客先 {}", "客先　{}", "客先\t{}", "客先名 {}", "【客先】{}", "客先\n{}", "客先名\n{}",
    "納入先：{}", "納入先 {}", "お客様：{}", "得意先　{}", "顧客名：{}", "発注元 {}", "施主：{}",
    "件名 改造工事　　客先 {}", "客先：{}　　担当：霧島", "客先 {} 殿", "客先：{}様",
])
def test_name_next_to_customer_label_is_a_candidate(form, name):
    assert name in values("打合せ記録\n" + form.format(name) + "\n以上")


@pytest.mark.parametrize("text", [
    "客先 御中", "客先　御中", "客先様", "客先殿", "客先：未定", "客先 支給品", "客先\n品名\n数量",
    "打合せは客先にて実施", "客先 承認図", "客先名\n案件名\n納期", "客先：同上", "納入先 現場", "客先 仕様書",
    "客先 立会検査", "客先 2025年4月1日", "客先 都合により延期", "客先 No.",
    # 見出しの後ろに一般の語が続く書き方（議事録の項目名・文の途中）
    "客先 工程会議", "客先 所掌範囲", "客先 コメント反映", "客先 最終承認", "客先 検収条件", "顧客 満足度",
    "客先 標準仕様に準拠", "客先  既設設備との取り合い", "客先 側で手配", "客先 システム仕様", "客先 PLC は別途",
    "客先 要求事項の確認を行った。", "客先　立会いのもと試運転を実施。", "お客様 各位", "客先 ３社",
])
def test_general_words_after_the_label_are_not_candidates(text):
    assert values(text) == []


def test_name_mixed_with_a_general_word_is_still_a_candidate():
    # 一般の語（設備）が入っていても、名前の語（東和）があれば会社の名前
    assert "東和設備" in values("客先：東和設備")
    assert "トーワ" in values("客先：トーワ 担当：霧島")  # 1つの空白で次の見出しが続く


def test_label_word_itself_is_not_a_candidate():
    for text in ("客先 御中", "顧客　御中", "取引先 御中"):
        assert values(text) == []


def test_xlsx_name_in_the_cell_right_of_the_label():
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = "客先", "トーワ"
    ws["A2"], ws["C2"] = "納入先", "瑞穂野"          # 結合セルで1つ空く
    ws["A4"], ws["B4"], ws["C4"] = "客先", "品名", "数量"  # 見出しの行: 右隣は名前ではない
    ws["A5"], ws["B5"], ws["C5"] = "あけぼの食品", "制御盤", "1"
    buf = io.BytesIO()
    wb.save(buf)
    got = [c["value"] for c in m.scan_xlsx_candidates(io.BytesIO(buf.getvalue()))]
    assert "トーワ" in got and "瑞穂野" in got and "あけぼの食品" in got
    assert "品名" not in got and "数量" not in got and "制御盤" not in got


def test_docx_table_name_in_the_cell_right_of_the_label():
    from docx import Document
    d = Document()
    t = d.add_table(rows=2, cols=2)
    t.cell(0, 0).text, t.cell(0, 1).text = "客先", "トーワ"
    t.cell(1, 0).text, t.cell(1, 1).text = "件名", "改造"
    buf = io.BytesIO()
    d.save(buf)
    got = [c["value"] for c in m.scan_docx_candidates(io.BytesIO(buf.getvalue()))]
    assert "トーワ" in got and "改造" not in got


def test_pdf_title_block_name_next_to_the_label():
    import fitz
    doc = fitz.open()
    page = doc.new_page()
    font = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"
    try:
        page.insert_font(fontname="jp", fontfile=font)
    except Exception:
        pytest.skip("日本語フォントが無い")
    page.insert_text((60, 100), "客先", fontname="jp", fontsize=11)
    page.insert_text((140, 100), "瑞穂野", fontname="jp", fontsize=11)
    page.insert_text((60, 130), "件名", fontname="jp", fontsize=11)
    page.insert_text((140, 130), "改造", fontname="jp", fontsize=11)
    got = [c["value"] for c in m.scan_pdf_candidates(doc.tobytes())]
    assert "瑞穂野" in got and "客先" not in got


# ---- PDF: 文字は位置ごとにばらばらに入っている。「隣」は文字の並びではなく位置（右・下）で見る ----
# 利用者の指摘（2026-12-20 の2回目）: 「テキスト一覧には出てくるが自動候補に出てこない。客先の隣はほぼ確定で消す候補」

FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"


def pdf_with(items):
    """items: (x, y, 文字) を置いた1ページの PDF。置く順＝ファイルの中の並び"""
    import fitz
    doc = fitz.open()
    page = doc.new_page()
    try:
        page.insert_font(fontname="jp", fontfile=FONT)
    except Exception:
        pytest.skip("日本語フォントが無い")
    for x, y, s in items:
        page.insert_text((x, y), s, fontname="jp", fontsize=11)
    return doc.tobytes()


def pdf_values(items):
    return [c["value"] for c in m.scan_pdf_candidates(pdf_with(items))]


def test_pdf_labels_written_first_then_values():
    # 見出しの列を先に、値の列を後に書いた PDF（文字の並びでは「客先」の次は「件名」）
    got = pdf_values([(60, 100, "客先"), (60, 130, "件名"), (60, 160, "納期"),
                      (200, 100, "瑞穂野"), (200, 130, "改造"), (200, 160, "2025年4月")])
    assert "瑞穂野" in got and "改造" not in got and "件名" not in got


def test_pdf_name_below_the_label_in_a_header_row():
    got = pdf_values([(60, 100, "客先"), (200, 100, "品名"), (340, 100, "数量"),
                      (340, 125, "1"), (200, 125, "制御盤"), (60, 125, "トーワ")])
    assert "トーワ" in got and "制御盤" not in got and "品名" not in got


@pytest.mark.parametrize("label", ["客　先", "客 先", "客  先", "客先名", "御客先", "客先名称", "納 入 先", "お客様名", "ご注文主", "注文主"])
def test_pdf_spaced_or_decorated_label(label):
    assert "瑞穂野" in pdf_values([(60, 100, label), (220, 100, "瑞穂野"), (60, 130, "件　名"), (220, 130, "改造")])


def test_pdf_label_with_each_letter_placed_apart():
    got = pdf_values([(60, 100, "客"), (100, 100, "先"), (220, 100, "瑞穂野"), (60, 130, "件名"), (220, 130, "改造")])
    assert "瑞穂野" in got


def test_pdf_name_with_honorific_placed_apart():
    got = pdf_values([(60, 100, "客先"), (200, 100, "トーワ"), (400, 100, "御中")])
    assert "トーワ" in got and "御中" not in got


@pytest.mark.parametrize("name", ["田中", "松前", "トーワ日用", "あけぼの食品", "東和設備"])
def test_names_that_end_like_general_words(name):
    assert name in values(f"客先：{name}")
    assert name in pdf_values([(60, 100, "客先"), (200, 100, name)])


@pytest.mark.parametrize("form", ["客　先：{}", "客　先　　{}", "客 先 {}", "御客先：{}", "客先名称：{}", "客　先\n{}"])
def test_spaced_label_in_text(form):
    assert "瑞穂野" in values(form.format("瑞穂野"))


def test_xlsx_spaced_label():
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = "客　先", "トーワ"
    ws["A3"], ws["B3"] = "客 先 名", "数量"
    ws["A4"] = "瑞穂野"
    buf = io.BytesIO()
    wb.save(buf)
    got = [c["value"] for c in m.scan_xlsx_candidates(io.BytesIO(buf.getvalue()))]
    assert "トーワ" in got and "瑞穂野" in got and "数量" not in got


def test_pdf_far_away_text_is_not_a_neighbour():
    # 同じ行でも、間に別の文字がある所・離れた下の行は隣ではない
    got = pdf_values([(60, 100, "客先"), (200, 100, "瑞穂野"), (400, 100, "改造一式"), (60, 400, "保守点検")])
    assert "瑞穂野" in got and "改造一式" not in got and "保守点検" not in got


# ---- Excel（利用者が見ていたのは Excel。2026-12-20 の3回目）----

def xlsx_values(cells):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    for ref, v in cells.items():
        ws[ref] = v
    buf = io.BytesIO()
    wb.save(buf)
    return [c["value"] for c in m.scan_xlsx_candidates(io.BytesIO(buf.getvalue()))]


@pytest.mark.parametrize("label", ["客先", "客先：", "客先:", "客先名：", "【客先】", "■客先", "・客先名", "客　先", "客 先 ：",
                                   "御客先", "客先名称", "(客先)", "１．客先", "1.客先", "客先\n(納入先)", "客先（社名）", "注文主"])
def test_xlsx_label_cell_variants_right(label):
    got = xlsx_values({"B40": label, "D40": "トーワ", "B41": "件名", "D41": "改造"})
    assert "トーワ" in got and "改造" not in got


@pytest.mark.parametrize("label", ["客先", "客先：", "【客先】", "客　先", "客先名"])
def test_xlsx_name_in_the_cell_below_the_label(label):
    # 見出しが表の下の方（31行目より下）にあり、名前はそのすぐ下のセル
    got = xlsx_values({"C50": label, "E50": "納期", "C51": "瑞穂野", "E51": "4月末"})
    assert "瑞穂野" in got and "4月末" not in got and "納期" not in got


def test_xlsx_label_and_name_in_one_cell():
    assert "トーワ" in xlsx_values({"A1": "客先\nトーワ"})
    assert "トーワ" in xlsx_values({"A1": "客先　トーワ"})
    assert "トーワ" in xlsx_values({"A1": "客　先：トーワ 御中"})


def test_xlsx_general_cells_next_to_the_label_are_not_candidates():
    got = xlsx_values({"A1": "客先", "B1": "支給品", "A2": "検収条件", "A5": "客先：", "B5": "未定",
                       "A8": "客先", "B8": 12345, "A9": "2025/4/1"})
    assert got == []
