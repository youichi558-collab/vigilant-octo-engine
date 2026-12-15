"""氏名・住所が、入れた値と違う書き方で文書にあっても消えること（普段の使い方での素通り）

- 氏名: 「鈴木一郎」を入れても、文書には「鈴木様」「一郎さん」のように姓だけ・名だけで書かれる
- 住所: 「1丁目2番3号」と「1-2-3」、都道府県・市の省略、全角・漢数字、ビル名だけの記載
- 検出候補: 都道府県を書かない住所、前に語が付いた「先日鈴木様」の姓
画面と同じ /process に送り、マスク後のファイルを独立した方法（leak_check）で調べる。
"""
import io
import json

import pytest
from docx import Document
from openpyxl import Workbook

from leak_check import ooxml_leaks, pdf_leaks

LINES = [
    "瑞穂野ケミカル株式会社 御中",
    "生産技術部 鈴木一郎様",
    "〒100-0005 東京都千代田区丸の内1丁目2番3号 丸の内ビル5F",
    "先日鈴木様よりご依頼の件、一郎さんにも確認済みです。",
    "担当: 鈴木 一郎",
    "納入場所: 千代田区丸の内1-2-3",
    "送付先: 丸の内一丁目2番3号",
    "別紙: 丸の内１－２－３",
    "会議室: 丸の内ビル5F",
]

# 候補だけで使う文書（入力欄を使わない）
CAND_LINES = [
    "工場: 神奈川県横浜市港北区新横浜2-5-10",
    "倉庫: 川崎市中原区小杉町3丁目264番地",
    "大阪支店: 大阪市北区梅田3-1-1 グランフロント",
    "本社: 架空県みずほ野市北町3丁目7番地",
    "打合せ: 先日佐藤様より連絡あり。佐藤課長、山本部長が出席。",
]


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


def field_index(key):
    import app
    keys = [r["key"] for r in app.parse_config(app.CONFIG_PATH)["value_rules"]]
    return keys.index(key)


def make(path, lines):
    if path.suffix == ".docx":
        d = Document()
        for t in lines:
            d.add_paragraph(t)
        d.save(path)
    elif path.suffix == ".xlsx":
        wb = Workbook()
        for i, t in enumerate(lines, 1):
            wb.active.cell(i, 1, t)
        wb.save(path)
    elif path.suffix == ".pdf":
        import fitz
        doc = fitz.open()
        page = doc.new_page()
        for i, t in enumerate(lines):
            page.insert_text((40, 60 + 24 * i), t, fontname="japan", fontsize=11)
        doc.save(path)
    else:
        path.write_text("\n".join(lines), encoding="utf-8")
    return path


def leaks(path, secrets):
    if path.suffix == ".pdf":
        return pdf_leaks(path, secrets)
    if path.suffix == ".txt":
        text = path.read_text(encoding="utf-8")
        return [s for s in secrets if s in text]
    return ooxml_leaks(path, secrets)


def run(client, tmp_path, name, lines, form):
    src = make(tmp_path / name, lines)
    data = dict(form)
    data["file"] = (io.BytesIO(src.read_bytes()), name)
    resp = client.post("/process", data=data, content_type="multipart/form-data")
    assert resp.status_code == 200, resp.get_data(as_text=True)
    out = tmp_path / ("out_" + name)
    out.write_bytes(resp.data)
    return out


SUFFIXES = ["in.docx", "in.xlsx", "in.pdf", "in.txt"]


@pytest.mark.parametrize("name", SUFFIXES)
def test_entered_name_and_address_other_forms(client, tmp_path, name):
    form = {f"val_{field_index('customer_person1')}": "鈴木一郎",
            f"val_{field_index('customer_address')}": "東京都千代田区丸の内1丁目2番3号 丸の内ビル5F"}
    out = run(client, tmp_path, name, LINES, form)
    found = leaks(out, ["鈴木", "一郎", "丸の内", "千代田区"])
    assert not found, found


@pytest.mark.parametrize("name", SUFFIXES)
def test_candidates_cover_addresses_and_surnames(client, tmp_path, name):
    from mask_tool import scan_text_candidates
    cands = scan_text_candidates("\n".join(LINES + CAND_LINES))
    out = run(client, tmp_path, name, LINES + CAND_LINES,
              {"auto_scan_candidates": json.dumps(cands, ensure_ascii=False)})
    found = leaks(out, ["鈴木", "一郎", "丸の内", "千代田区", "港北区", "新横浜", "中原区", "小杉町",
                        "梅田", "グランフロント", "みずほ野市", "北町", "佐藤", "山本"])
    assert not found, found


def test_company_name_after_surname_is_not_split():
    """「山田工業」の『工業』を名とみなして、文書中の『工業』を全部消さない"""
    from mask_tool import person_name_parts
    assert person_name_parts("山田工業") == []
    assert person_name_parts("鈴木建設") == []
    assert person_name_parts("鈴木一郎") == ["鈴木", "一郎"]
    assert person_name_parts("中村 さくら") == ["中村", "さくら"]


def test_address_numbers_do_not_match_longer_numbers():
    """番地 1-2-3 が 11-2-3 や 1-2-35 の一部にだけ一致して、違う住所を消さない"""
    import re
    from mask_tool import address_pattern
    p = address_pattern("東京都千代田区丸の内1丁目2番3号")
    assert re.search(p, "丸の内1-2-3")
    assert not re.search(p, "丸の内11-2-3")
    # 1-2-35 は別の住所。同じ「1-2」までは消えてよいが、35 まで消さない
    assert re.search(p, "丸の内1-2-35").group(0) == "丸の内1-2"


# 姓・名の両方が、それぞれ単独で書かれた所でも消えること（1文字の姓・名、辞書に無い姓も）
BOTH_CASES = [
    ("林 太郎", ["林様よりご連絡。", "太郎さんに確認。", "担当: 林"], ["林", "太郎"]),
    ("長谷川 誠", ["長谷川課長に送付。", "誠さんへ。", "誠様"], ["長谷川", "誠"]),
    ("霧島遥人", ["霧島様へ送付。", "遥人さんに確認。"], ["霧島", "遥人"]),
    ("東山紀之", ["東山様へ。", "紀之さんに確認。"], ["東山", "紀之"]),
]


@pytest.mark.parametrize("name", SUFFIXES)
@pytest.mark.parametrize("full,lines,secrets", BOTH_CASES, ids=[c[0] for c in BOTH_CASES])
def test_surname_and_given_name_both_masked(client, tmp_path, name, full, lines, secrets):
    form = {f"val_{field_index('customer_person1')}": full}
    out = run(client, tmp_path, name, lines, form)
    found = leaks(out, secrets + [full.replace(" ", "")])
    assert not found, found


@pytest.mark.parametrize("full", ["林 太郎", "長谷川 誠"])
def test_single_char_name_does_not_erase_common_words(client, tmp_path, full):
    """1文字の姓・名を消すとき、一般の語（「誠に」「竹林」）まで消さない"""
    form = {f"val_{field_index('customer_person1')}": full}
    out = run(client, tmp_path, "in.txt", ["誠にありがとうございます。竹林の整備。"], form)
    text = out.read_text(encoding="utf-8")
    assert "誠にありがとうございます。竹林の整備。" in text, text


def test_name_that_cannot_be_split_is_reported(client, tmp_path):
    """姓と名に分けられない氏名は、黙って通さず画面に知らせる"""
    import base64
    form = {f"val_{field_index('customer_person1')}": "霧島遥"}
    src = make(tmp_path / "in.txt", ["霧島遥様"])
    data = dict(form)
    data["file"] = (io.BytesIO(src.read_bytes()), "in.txt")
    resp = client.post("/process", data=data, content_type="multipart/form-data")
    warnings = json.loads(base64.b64decode(resp.headers["X-Mask-Warnings"]).decode())
    assert any("姓と名に分けられませんでした" in w for w in warnings), warnings


MORE_LINES = [
    "東京都千代田区丸の内",
    "1-2-3",
    "最寄り: 丸の内一丁目",
    "会場: 丸の内1-2-3丸の内ビル5階",
    "受付: 丸の内ビル",
]


@pytest.mark.parametrize("name", SUFFIXES)
def test_address_split_over_lines_partial_and_floor(client, tmp_path, name):
    """改行で分かれた番地、途中までの住所（〇丁目）、階の書き方の違い（5F⇔5階）"""
    form = {f"val_{field_index('customer_address')}": "東京都千代田区丸の内1丁目2番3号 丸の内ビル5F"}
    out = run(client, tmp_path, name, MORE_LINES, form)
    found = leaks(out, ["丸の内", "1-2-3", "千代田区"])
    assert not found, found


@pytest.mark.parametrize("name", SUFFIXES)
def test_furigana_and_split_from_other_candidates(client, tmp_path, name):
    """かっこのふりがな、辞書に無い姓（文書に「霧島様」があればそれで分ける）"""
    from mask_tool import scan_text_candidates
    lines = ["申込者: 鈴木 一郎 (スズキ イチロウ)", "イチロウさんへ", "霧島遥人様", "霧島様へ送付。", "遥人さんに確認。"]
    cands = scan_text_candidates("\n".join(lines))
    out = run(client, tmp_path, name, lines, {"auto_scan_candidates": json.dumps(cands, ensure_ascii=False)})
    found = leaks(out, ["鈴木", "一郎", "スズキ", "イチロウ", "霧島", "遥人"])
    assert not found, found


def test_ate_is_not_part_of_name(client, tmp_path):
    """「鈴木宛て」の『宛』まで名前として消さない"""
    from mask_tool import scan_text_candidates
    lines = ["鈴木宛て", "鈴木宛"]
    cands = scan_text_candidates("\n".join(lines))
    out = run(client, tmp_path, "in.txt", lines, {"auto_scan_candidates": json.dumps(cands, ensure_ascii=False)})
    text = out.read_text(encoding="utf-8")
    assert "鈴木" not in text and "宛て" in text, text


LEDGER = [["都道府県", "市区町村", "町名", "番地", "建物"],
          ["東京都", "千代田区", "丸の内", "1-2-3", "丸の内ビル5F"]]


@pytest.mark.parametrize("name", ["in.xlsx", "in.docx", "in.pdf"])
def test_address_split_into_ledger_columns(client, tmp_path, name):
    """台帳で住所を欄ごとに分けて書いても、市区・町名・ビル名が残らない"""
    src = tmp_path / name
    if name == "in.xlsx":
        wb = Workbook()
        for r in LEDGER:
            wb.active.append(r)
        wb.save(src)
    elif name == "in.docx":
        d = Document()
        t = d.add_table(rows=2, cols=5)
        for i, r in enumerate(LEDGER):
            for j, v in enumerate(r):
                t.cell(i, j).text = v
        d.save(src)
    else:
        import fitz
        doc = fitz.open()
        page = doc.new_page()
        for i, r in enumerate(LEDGER):
            for j, v in enumerate(r):
                page.insert_text((30 + 100 * j, 60 + 24 * i), v, fontname="japan", fontsize=10)
        doc.save(src)
    data = {f"val_{field_index('customer_address')}": "東京都千代田区丸の内1丁目2番3号 丸の内ビル5F",
            "file": (io.BytesIO(src.read_bytes()), name)}
    resp = client.post("/process", data=data, content_type="multipart/form-data")
    out = tmp_path / ("out_" + name)
    out.write_bytes(resp.data)
    found = leaks(out, ["千代田区", "丸の内"])
    assert not found, found


def test_short_ward_and_town_names_are_not_erased_everywhere(client, tmp_path):
    """2文字の区・町名（北区・本町）は一般の語（東北区域・本町通り以外の語）まで消さない"""
    form = {f"val_{field_index('customer_address')}": "大阪府大阪市北区本町1-2-3"}
    out = run(client, tmp_path, "in.txt", ["東北区域の本町通り"], form)
    assert out.read_text(encoding="utf-8") == "東北区域の本町通り"


READING_LINES = ["すずき様へ", "SUZUKI Ichiro", "Ichiro Suzuki", "スズキ イチロウ", "すずきいちろう",
                 "マコトさん", "Makoto Hasegawa", "瑞穂野の設備", "ミズホノケミカル", "mizuhono-chem.co.jp"]


@pytest.mark.parametrize("name", SUFFIXES)
def test_readings_and_company_short_forms_are_guessed(client, tmp_path, name):
    """入れた漢字の氏名・会社名から、読み（かな・ローマ字）と略し方を推測して消す"""
    form = {f"val_{field_index('customer_person1')}": "鈴木一郎",
            f"val_{field_index('customer_person2')}": "長谷川 誠",
            f"val_{field_index('customer_full')}": "瑞穂野ケミカル株式会社"}
    out = run(client, tmp_path, name, READING_LINES, form)
    found = leaks(out, ["すずき", "スズキ", "SUZUKI", "Ichiro", "イチロウ", "いちろう", "マコト", "Makoto",
                        "Hasegawa", "瑞穂野", "ミズホノ", "mizuhono"])
    assert not found, found


def test_guessed_forms_are_shown_and_common_words_kept(client, tmp_path):
    """推測した書き方は画面に出す。読みが一般の語（まことに）や、地名・大きな企業名の頭（日本・三菱）は消さない"""
    import base64
    form = {f"val_{field_index('customer_person1')}": "長谷川 誠",
            f"val_{field_index('customer_full')}": "日本ケミカル株式会社",
            f"val_{field_index('customer_short')}": "三菱ケミカル"}
    src = make(tmp_path / "in.txt", ["まことにありがとうございます。日本の工場で三菱電機の盤を使用。"])
    resp = client.post("/process", data={**form, "file": (io.BytesIO(src.read_bytes()), "in.txt")},
                       content_type="multipart/form-data")
    assert resp.data.decode() == "まことにありがとうございます。日本の工場で三菱電機の盤を使用。"
    warnings = json.loads(base64.b64decode(resp.headers["X-Mask-Warnings"]).decode())
    assert any("推測した読み" in w and "マコト" in w for w in warnings), warnings


MINUTES = """議事録
場所: 瑞穂野ケミカル 大宮工場 会議室
出席者: 瑞穂野ケミカル 生産技術課 霧島課長、綾瀬主任、真壁
        当社 高橋、伊藤、森
・霧島課長より、来年3月の停止期間で更新したいとの要望。
・綾瀬さんから既設PLCの図面を受領（担当 真壁）。
・高橋が見積を提出。森は現地調査を担当。
・次回は、さいたま市大宮区桜木町1-7-5 ソニックシティ12Fにて。
連絡先: 綾瀬 真琴
cc: 東邦エンジニアリング 小田切様、北斗電設 早乙女さん""".split("\n")


@pytest.mark.parametrize("name", SUFFIXES)
def test_minutes_with_candidates_only(client, tmp_path, name):
    """入力欄を使わず候補だけでも、法人格の無い社名・工場名・役職付きの姓・出席者欄の名前・
    ひらがなの市の住所が残らない"""
    from mask_tool import scan_text_candidates
    cands = scan_text_candidates("\n".join(MINUTES))
    out = run(client, tmp_path, name, MINUTES, {"auto_scan_candidates": json.dumps(cands, ensure_ascii=False)})
    found = leaks(out, ["瑞穂野", "大宮", "霧島", "綾瀬", "真壁", "高橋", "伊藤", "真琴", "さいたま", "桜木町",
                        "ソニックシティ", "東邦", "小田切", "北斗", "早乙女"])
    assert not found, found
    if name == "in.txt":
        text = out.read_text(encoding="utf-8")
        assert "森" not in text and "にて" in text and "生産技術課" in text, text


def test_common_words_are_not_candidates():
    """一般の語・部署名・部品メーカー名を、人・会社・拠点の名前の候補にしない"""
    from mask_tool import scan_text_candidates
    t = ("制御システムの更新。監視システムとPLC。生産技術課長の承認。担当者様へ確認依頼。業者さんの作業日程。"
         "本社工場と第二工場。水処理プラントの改修。当社エンジニアリング部門。設計担当 承認済み。"
         "三菱電機の盤。安全課長が確認。新工場の建設。仕様書のとおり。同様に。誠にありがとう。森林の整備。")
    assert scan_text_candidates(t) == []


def _post_candidates(client, path):
    from mask_tool import scan_file_candidates
    cands = scan_file_candidates(path.name, path.read_bytes())
    resp = client.post("/process", data={"auto_scan_candidates": json.dumps(cands, ensure_ascii=False),
                                         "file": (io.BytesIO(path.read_bytes()), path.name)},
                       content_type="multipart/form-data")
    out = path.with_name("out_" + path.name)
    out.write_bytes(resp.data)
    return cands, out


def test_ledger_columns_named_by_header(client, tmp_path):
    """台帳の見出しが「客先担当」「当社担当」「客先」の列の値（敬称なし・辞書に無い姓・略した社名）"""
    wb = Workbook()
    for r in [["No", "設備名", "客先", "客先担当", "当社担当"],
              [1, "充填機", "瑞穂野ケミカル", "霧島", "伊吹"],
              [2, "コンベヤ", "東邦エンジ", "綾瀬", "真壁"]]:
        wb.active.append(r)
    src = tmp_path / "ledger.xlsx"
    wb.save(src)
    _, out = _post_candidates(client, src)
    found = ooxml_leaks(out, ["霧島", "伊吹", "綾瀬", "真壁", "瑞穂野", "東邦"])
    assert not found, found


def test_word_table_columns_named_by_header(client, tmp_path):
    d = Document()
    t = d.add_table(rows=3, cols=3)
    for i, r in enumerate([["項目", "担当者", "客先"], ["配線", "霧島", "東邦エンジ"], ["試運転", "綾瀬、真壁", ""]]):
        for j, v in enumerate(r):
            t.cell(i, j).text = v
    src = tmp_path / "t.docx"
    d.save(src)
    _, out = _post_candidates(client, src)
    found = ooxml_leaks(out, ["霧島", "綾瀬", "真壁", "東邦"])
    assert not found, found


def test_drawing_title_block_names(client, tmp_path):
    """図面の表題欄: 「設計」「検図」「承認」の欄の隣に名前だけ（敬称・コロンなし、別の文字のまとまり）"""
    import fitz
    doc = fitz.open()
    pg = doc.new_page()
    for x, y, t in [(300, 700, "設計"), (340, 700, "霧島"), (300, 720, "検図"), (340, 720, "綾瀬"),
                    (300, 740, "承認"), (340, 740, "真壁"), (400, 700, "作成"), (440, 700, "年月日")]:
        pg.insert_text((x, y), t, fontname="japan", fontsize=9)
    src = tmp_path / "dwg.pdf"
    doc.save(src)
    cands, out = _post_candidates(client, src)
    assert "年月日" not in [c["value"] for c in cands]
    found = pdf_leaks(out, ["霧島", "綾瀬", "真壁"])
    assert not found, found


def test_email_header_and_self_introduction(client, tmp_path):
    src = tmp_path / "mail.txt"
    src.write_text("From: 霧島 遥人 <kirishima@example.co.jp>\nCc: 綾瀬; 真壁\n\n"
                   "瑞穂野ケミカルの早乙女です。\n霧島さんにもお伝えください。", encoding="utf-8")
    _, out = _post_candidates(client, src)
    text = out.read_text(encoding="utf-8")
    assert not [s for s in ["霧島", "遥人", "綾瀬", "真壁", "早乙女"] if s in text], text


def test_csv_columns_named_by_header(client, tmp_path):
    src = tmp_path / "ledger.csv"
    src.write_text("No,設備名,客先,客先担当\n1,充填機,東邦エンジ,霧島\n2,コンベヤ,瑞穂野ケミカル,綾瀬\n", encoding="utf-8")
    _, out = _post_candidates(client, src)
    text = out.read_text(encoding="utf-8")
    assert not [s for s in ["霧島", "綾瀬", "東邦", "瑞穂野"] if s in text], text


def test_pptx_and_pdf_table_columns(client, tmp_path):
    """PowerPoint の表、罫線のある PDF の表でも、見出しが「担当」「客先」の列の値を候補にする"""
    from pptx import Presentation
    from pptx.util import Inches
    import fitz
    rows = [["工程", "担当", "客先"], ["配線", "霧島", "東邦エンジ"], ["試運転", "綾瀬", "北斗電設"]]
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    tbl = slide.shapes.add_table(3, 3, Inches(1), Inches(2), Inches(6), Inches(2)).table
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            tbl.cell(i, j).text = v
    src = tmp_path / "t.pptx"
    prs.save(src)
    _, out = _post_candidates(client, src)
    assert not ooxml_leaks(out, ["霧島", "綾瀬", "東邦", "北斗"])

    doc = fitz.open()
    pg = doc.new_page()
    for i, r in enumerate(rows):
        for j, v in enumerate(r):
            rect = fitz.Rect(50 + 120 * j, 100 + 24 * i, 170 + 120 * j, 124 + 24 * i)
            pg.draw_rect(rect, color=(0, 0, 0), width=0.8)
            pg.insert_text((rect.x0 + 4, rect.y1 - 7), v, fontname="japan", fontsize=10)
    src = tmp_path / "t.pdf"
    doc.save(src)
    _, out = _post_candidates(client, src)
    assert not pdf_leaks(out, ["霧島", "綾瀬", "東邦", "北斗"])


def test_address_kyoto_street_and_building():
    from mask_tool import scan_text_candidates
    got = [c["value"] for c in scan_text_candidates("京都市中京区烏丸通御池下る虎屋町566-1\n港区六本木6-10-1 六本木ヒルズ森タワー")
           if c["label"] == "住所"]
    assert got == ["京都市中京区烏丸通御池下る虎屋町566-1", "港区六本木6-10-1 六本木ヒルズ森タワー"]
