"""全体レビュー（2026-12-21）で見つかった重大な問題の確認。

1. 短い値・数字を入れると Excel・Word の出力が開けなくなる（全パートの掃除がセル番地・色・寸法まで書き換える）
2. Excel の表示形式つきの日付・数値（1985/4/12・1,234,567）が素通りし「残存なし」になる
3. PDF: 行末が半角「-」の行があると、黒塗りが数文字ずれて値の一部が見える
4. 値の「ー」が半角カナの「ｰ」に一致しない
5. 1文字も消えていないのに、何も知らせず「完了・残存なし」になる
6. Word: 変更履歴（挿入・削除）が名前の途中にあると残る
7. 候補検出が、空白の長い並びで極端に遅くなる（2026-12-20 に入れた客先の決まり）
8. 表の見出しの行で、隣の見出しの語（機種）が客先名の候補になる（同上）
"""
import base64
import datetime
import io
import json
import time

import pytest

import mask_tool as m
from form_helpers import literal

FONT = "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc"


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


def post(client, name, raw, *values, extra=None):
    resp = client.post("/process", data={**literal(*values), **(extra or {}), "file": (io.BytesIO(raw), name)},
                       content_type="multipart/form-data")
    assert resp.status_code == 200, resp.get_data(as_text=True)
    warnings = json.loads(base64.b64decode(resp.headers.get("X-Mask-Warnings", "W10=")).decode())
    audit = resp.headers.get("X-Mask-Audit")
    assert audit is not None, "マスク後検査が実行できていない（出力が壊れている）"
    return resp.data, warnings, json.loads(base64.b64decode(audit).decode())


# ---- 1. 短い値・数字で出力が壊れない ----

def workbook_bytes():
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    from openpyxl.styles import Font
    from openpyxl.worksheet.table import Table
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["品名", "数量", "単価"])
    for i in range(6):
        ws.append([f"部品{i}", 11 + i, 100 * (i + 1)])
    ws["E1"] = "設備 A1 と B2 と 11 と 100 と 240 と FF0000 と Sheet"
    ws["E2"] = "=B2+B3"
    ws["E1"].font = Font(color="FF0000")
    ws.add_table(Table(displayName="T1", ref="A1:C7"))
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=7), titles_from_data=True)
    ws.add_chart(chart, "G2")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.mark.parametrize("value", ["A1", "B2", "FF0000", "11", "100", "240", "12", "Sheet", "rId1", "1200000"])
def test_xlsx_short_value_keeps_file_readable(client, value):
    import openpyxl
    out, _, audit = post(client, "a.xlsx", workbook_bytes(), value)
    wb = openpyxl.load_workbook(io.BytesIO(out))          # 開けること
    ws = wb.worksheets[0]
    assert value not in ws["E1"].value                      # セルの文字からは消える
    assert ws["E2"].value == "=B2+B3"                       # 数式のセル番地は壊さない
    assert ws["A2"].value == "部品0" and ws["E1"].font.color.rgb.endswith("FF0000")
    assert len(ws.tables) == 1 and ws.tables["T1"].ref == "A1:C7"
    assert audit == [], audit                               # 構造の値を「残存」と言わない


@pytest.mark.parametrize("value", ["240", "12", "11", "100", "rId1", "FF0000", "auto"])
def test_docx_short_value_keeps_file_readable(client, value):
    from docx import Document
    from docx.shared import Pt, RGBColor
    d = Document()
    p = d.add_paragraph("設備 240 と 12 と 11 と 100 と rId1 と FF0000 と auto の確認")
    p.paragraph_format.line_spacing = Pt(12)
    p.runs[0].font.color.rgb = RGBColor(0xFF, 0x00, 0x00)
    d.add_table(rows=2, cols=2).cell(0, 0).text = "表"
    buf = io.BytesIO()
    d.save(buf)
    before = Document(io.BytesIO(buf.getvalue()))
    out, _, audit = post(client, "a.docx", buf.getvalue(), value)
    after = Document(io.BytesIO(out))                      # 開けること
    assert value not in after.paragraphs[0].text
    assert after.paragraphs[0].runs[0].font.color.rgb == before.paragraphs[0].runs[0].font.color.rgb
    assert after.paragraphs[0].paragraph_format.line_spacing == before.paragraphs[0].paragraph_format.line_spacing
    assert len(after.tables) == 1
    assert audit == [], audit


def test_sweep_still_masks_free_text_attributes(client):
    """構造の値を避けても、名前・説明の属性（図の代替テキスト等）に入った値は消す"""
    import zipfile
    from docx import Document
    from builders import png_bytes, rewrite_zip
    d = Document()
    d.add_paragraph("本文")
    d.add_picture(io.BytesIO(png_bytes()))
    buf = io.BytesIO()
    d.save(buf)
    import tempfile, pathlib
    with tempfile.TemporaryDirectory() as td:
        p = pathlib.Path(td) / "a.docx"
        p.write_bytes(buf.getvalue())
        xml = zipfile.ZipFile(p).read("word/document.xml").decode()
        assert 'descr=""' in xml or "descr=" in xml or 'name="Picture 1"' in xml
        xml = xml.replace('name="Picture 1"', 'name="20240815" descr="mizuho" title="MZ-L3-0425"', 1)
        rewrite_zip(p, {"word/document.xml": lambda _: xml})
        raw = p.read_bytes()
    out, _, audit = post(client, "a.docx", raw, "20240815", "mizuho", "MZ-L3-0425")
    xml = zipfile.ZipFile(io.BytesIO(out)).read("word/document.xml").decode()
    assert "20240815" not in xml and "mizuho" not in xml and "MZ-L3-0425" not in xml
    assert audit == []


# ---- 2. Excel の表示形式つきの日付・数値 ----

def formatted_workbook(cells):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    for ref, (val, fmt) in cells.items():
        ws[ref] = val
        ws[ref].number_format = fmt
    ws["Z1"] = "残す文字"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


@pytest.mark.parametrize("val,fmt,shown", [
    (datetime.date(1985, 4, 12), "yyyy/m/d", "1985/4/12"),
    (datetime.date(1985, 4, 12), 'yyyy"年"m"月"d"日"', "1985年4月12日"),
    (datetime.date(1985, 4, 12), "yyyy/mm/dd", "1985/04/12"),
    (datetime.date(1985, 4, 12), "mm-dd-yy", "1985/4/12"),      # 既定の日付の形式（日本語の Excel では yyyy/m/d と出る）
    (datetime.date(1985, 4, 12), "yyyy-mm-dd", "1985-04-12"),
    (datetime.date(2025, 4, 12), '[$-411]ggge"年"m"月"d"日"', "令和7年4月12日"),
    (datetime.datetime(2025, 4, 12, 14, 30), "yyyy/m/d h:mm", "2025/4/12 14:30"),
    (1234567, "#,##0", "1,234,567"),
    (1234567, '"¥"#,##0', "¥1,234,567"),
    (1234567, '#,##0"円"', "1,234,567円"),
    (1234567, "#,##0", "1234567"),
    (1234.5, "#,##0.00", "1,234.50"),
    (0.125, "0.0%", "12.5%"),
    (-1234567, "#,##0", "-1,234,567"),
])
def test_xlsx_formatted_date_and_number_are_masked(client, val, fmt, shown):
    import openpyxl
    out, _, audit = post(client, "a.xlsx", formatted_workbook({"A1": (val, fmt), "A2": (datetime.date(2000, 1, 1), "yyyy/m/d"),
                                                               "A3": (7654321, "#,##0")}), shown)
    ws = openpyxl.load_workbook(io.BytesIO(out)).active
    assert ws["A1"].value == "《マスク》", ws["A1"].value
    # 別の日付・数値は消さない
    assert ws["A2"].value == datetime.datetime(2000, 1, 1) and ws["A3"].value == 7654321
    assert audit == []


def test_xlsx_audit_reports_a_formatted_date_left_in_a_cell():
    """ツールの検査も、日付・桁区切りの表示で残りを見つける（消す側と別の入口）"""
    raw = formatted_workbook({"A1": (datetime.date(1985, 4, 12), "yyyy/m/d"), "A2": (1234567, "#,##0")})
    flagged = m.audit_xlsx(io.BytesIO(raw), ["1985/4/12", "1,234,567"], [], False)
    assert len(flagged) == 2, flagged


# ---- 3. PDF: 行末が「-」の行があっても黒塗りがずれない ----

def pdf_lines(lines):
    import fitz
    doc = fitz.open()
    page = doc.new_page()
    try:
        page.insert_font(fontname="jp", fontfile=FONT)
    except Exception:
        pytest.skip("日本語フォントが無い")
    for i, s in enumerate(lines):
        page.insert_text((60, 100 + 30 * i), s, fontname="jp", fontsize=11)
    return doc.tobytes()


def pdf_text(out):
    import fitz
    return "".join(p.get_text() for p in fitz.open(stream=out, filetype="pdf"))


@pytest.mark.parametrize("dashes", [["-"], ["-", "-", "-"], ["FR-A840-"], ["型式 -", "数量 -"]])
def test_pdf_line_end_hyphen_does_not_shift_redaction(client, dashes):
    raw = pdf_lines(dashes + ["納入先 瑞穂野ケミカル 御中", "担当 鈴木一郎 様", "TEL 03-1234-5678"])
    out, _, audit = post(client, "a.pdf", raw, "瑞穂野ケミカル", "鈴木一郎", "03-1234-5678")
    text = pdf_text(out)
    for piece in ["瑞", "穂", "野", "ケミ", "カル", "鈴", "木", "一", "郎", "1234", "5678"]:
        assert piece not in text, (piece, text)
    # 隣の字は消さない
    assert "納入先" in text and "御中" in text and "担当" in text and "様" in text and "TEL" in text
    assert audit == []


def test_pdf_line_end_hyphen_with_pattern_rule(client):
    raw = pdf_lines(["-", "-", "TEL 03-1234-5678 まで"])
    from app import parse_config, CONFIG_PATH
    pats = parse_config(CONFIG_PATH)["pattern_rules"]
    on = {f"pat_{i}": "on" for i in range(len(pats))}
    out, _, _ = post(client, "a.pdf", raw, extra=on)
    text = pdf_text(out)
    assert "03" not in text and "1234" not in text and "5678" not in text and "TEL" in text and "まで" in text


# ---- 4. 値の見た目の違い: 半角カナの長音・タブ・異体字の選択子 ----

@pytest.mark.parametrize("value,body", [
    ("トーワ", "客先 ﾄｰﾜ 向け"), ("サーバー室", "ｻｰﾊﾞｰ室の鍵"), ("ﾄｰﾜ", "客先 トーワ 向け"),
    ("鈴木\t一郎", "担当 鈴木 一郎 様"), ("鈴木\t一郎", "担当 鈴木一郎 様"),
    ("葛\U000E0100城", "担当 葛城 様"),
])
def test_same_looking_value_matches(client, value, body):
    out, _, audit = post(client, "a.txt", body.encode(), value)
    text = out.decode()
    assert "《マスク》" in text and text.count("《マスク》") == 1, text
    assert audit == []


def test_long_vowel_mark_does_not_match_unrelated_hyphen_more_than_before(client):
    # 「ー」はもともとハイフン類と同じ扱い。半角の「ｰ」を足しても、別の語は消えない
    out, _, _ = post(client, "a.txt", "ﾄﾜ と トワ と ﾄｰﾅ".encode(), "トーワ")
    assert out.decode() == "ﾄﾜ と トワ と ﾄｰﾅ"


# ---- 5. 見つからなかった値を知らせる ----

def test_value_not_found_is_reported(client):
    out, warnings, _ = post(client, "a.txt", "担当: 鈴木一郎".encode(), "鈴本一郎")
    assert out.decode() == "担当: 鈴木一郎"
    assert any("鈴本一郎" in w and "見つかりません" in w for w in warnings), warnings


def test_only_missing_values_are_reported(client):
    _, warnings, _ = post(client, "a.txt", "担当: 鈴木一郎 / 瑞穂野".encode(), "鈴木一郎", "鈴本一郎", "瑞穂野、トーワ")
    hit = [w for w in warnings if "見つかりません" in w]
    assert len(hit) == 1 and "鈴本一郎" in hit[0], warnings
    # 見つかった値・1行に区切って入れたうち片方が見つかった行は知らせない
    assert "鈴木一郎" not in hit[0] and "瑞穂野" not in hit[0]


def test_found_values_are_not_reported(client):
    for name, raw in [("a.txt", "担当: 鈴木一郎".encode()), ("a.pdf", pdf_lines(["担当 鈴木一郎 様"]))]:
        _, warnings, _ = post(client, name, raw, "鈴木一郎")
        assert not [w for w in warnings if "見つかりません" in w], warnings


@pytest.mark.parametrize("kind", ["xlsx", "docx", "pdf"])
def test_value_not_found_is_reported_in_each_format(client, kind):
    if kind == "xlsx":
        raw = formatted_workbook({"A1": (1, "0")})
    elif kind == "docx":
        from docx import Document
        d = Document()
        d.add_paragraph("担当 鈴木一郎")
        b = io.BytesIO()
        d.save(b)
        raw = b.getvalue()
    else:
        raw = pdf_lines(["担当 鈴木一郎 様"])
    _, warnings, _ = post(client, f"a.{kind}", raw, "鈴本一郎")
    assert any("鈴本一郎" in w and "見つかりません" in w for w in warnings), warnings


def test_selection_for_another_format_does_not_count_as_a_rule(client):
    """PDF で選んだ画像が、テキストに選び直した後も送られる。それだけでは「ルールあり」にしない"""
    resp = client.post("/process", data={"img_xref": "5", "file": (io.BytesIO("客先 瑞穂野".encode()), "a.txt")},
                       content_type="multipart/form-data")
    assert resp.status_code == 400


# ---- 6. Word: 変更履歴が名前の途中にある ----

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def docx_with_body(body_xml):
    import pathlib
    import tempfile
    import zipfile
    from docx import Document
    from builders import rewrite_zip
    d = Document()
    d.add_paragraph("PLACEHOLDER")
    with tempfile.TemporaryDirectory() as td:
        p = pathlib.Path(td) / "a.docx"
        d.save(p)
        xml = zipfile.ZipFile(p).read("word/document.xml").decode()
        start = xml.index("<w:p>") if "<w:p>" in xml else xml.index("<w:p ")
        end = xml.index("</w:p>", start) + len("</w:p>")
        rewrite_zip(p, {"word/document.xml": lambda _: xml[:start] + body_xml + xml[end:]})
        return p.read_bytes()


def r(t):
    return f'<w:r><w:t xml:space="preserve">{t}</w:t></w:r>'


def ins(t):
    return f'<w:ins w:id="1" w:author="x" w:date="2025-01-01T00:00:00Z">{r(t)}</w:ins>'


def dele(t):
    return (f'<w:del w:id="2" w:author="x" w:date="2025-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve">{t}'
            f'</w:delText></w:r></w:del>')


@pytest.mark.parametrize("body,values,secrets", [
    # 誤字を履歴つきで直した社名: 最終版は「霧島工業株式会社」、元の版は「霧島興業株式会社」
    (r("客先 霧島") + dele("興") + ins("工") + r("業株式会社 御中"), ["霧島工業株式会社"], ["霧島工業", "工業株式会社"]),
    (r("客先 霧島") + dele("興") + ins("工") + r("業株式会社 御中"), ["霧島興業株式会社"], ["霧島興"]),
    (r("番号 EQ-2024") + dele("-A") + r("-0815 です"), ["EQ-2024-0815"], ["EQ-2024", "0815"]),
    (r("担当 鈴木") + ins("（旧姓 佐藤）") + r("一郎 様"), ["鈴木一郎"], ["鈴木", "一郎"]),
])
def test_docx_tracked_change_inside_a_value(client, body, values, secrets):
    import sys, pathlib, tempfile
    from leak_check import ooxml_leaks
    raw = docx_with_body(f"<w:p>{body}</w:p>")
    out, _, audit = post(client, "a.docx", raw, *values)
    import zipfile
    import re
    xml = zipfile.ZipFile(io.BytesIO(out)).read("word/document.xml").decode()
    final = "".join(re.findall(r"<w:t[ >][^<]*", re.sub(r"<w:del .*?</w:del>", "", xml)))
    final = re.sub(r"<w:t[^>]*>", "", final)
    orig = "".join(re.findall(r"<w:(?:t|delText)[ >][^<]*", re.sub(r"<w:ins .*?</w:ins>", "", xml)))
    orig = re.sub(r"<w:(?:t|delText)[^>]*>", "", orig)
    for v in values:
        assert v not in final and v not in orig, (final, orig)
    assert "《マスク》" in final or "《マスク》" in orig
    assert audit == []
    assert "御中" in final or "です" in final or "様" in final   # 周りの字は残す


def test_docx_audit_sees_final_and_original_versions():
    raw = docx_with_body("<w:p>" + r("客先 霧島") + dele("興") + ins("工") + r("業株式会社") + "</w:p>")
    for value in ("霧島工業株式会社", "霧島興業株式会社"):
        assert m.audit_docx(io.BytesIO(raw), [value], [], False), value


# ---- 7. 候補検出の速さ ----

@pytest.mark.parametrize("text", [
    " " * 3000, "　" * 3000, ("品名" + " " * 80 + "数量\n") * 1000, ("客先" + " " * 200 + "\n") * 300,
    ("品名" + " " * 200 + "数量" + " " * 200 + "備考\n") * 500, "\t" * 3000, ("客先 " * 2000),
])
def test_candidate_scan_is_fast_on_runs_of_spaces(text):
    t = time.time()
    m._customer_label_candidates(text)
    assert time.time() - t < 1.0


def test_customer_label_after_spaces_still_found():
    for text in ["件名 改造工事　　客先 トーワ", "件名 改造工事      客先 トーワ", "    客先 トーワ", "件名\t客先 トーワ",
                 "件名 | 客先 トーワ", "客先 トーワ"]:
        assert "トーワ" in m._customer_label_candidates(text), text
    assert m._customer_label_candidates("打合せは 客先 トーワ にて") == []   # 文の途中（空白1つ）は見ない


# ---- 8. 見出しの行で、隣の見出しを客先名にしない ----

def test_header_row_neighbour_is_not_the_customer():
    rows = [["客先", "機種", "台数", "納期"], ["トーワ", "A-100", "2", "3月"], ["瑞穂野", "B-200", "1", "4月"]]
    got = [c["value"] for c in m.table_column_candidates(rows)]
    assert "トーワ" in got and "瑞穂野" in got and "機種" not in got


@pytest.mark.parametrize("right", ["機種", "機番", "製番", "工番", "型番", "用途", "地区", "台数", "単位", "材質", "価格",
                                   "合計", "小計", "年度", "種類", "メール", "URL", "見積有効期限"])
def test_header_row_when_cells_below_have_values(right):
    rows = [["No", "客先", right], ["1", "トーワ", "あれこれ"]]
    got = [c["value"] for c in m.table_column_candidates(rows)]
    assert got == ["トーワ"], got


def test_label_left_value_right_still_works():
    rows = [["客先", "トーワ"], ["件名", "改造"], ["納期", "3月"]]
    assert [c["value"] for c in m.table_column_candidates(rows)] == ["トーワ"]
    rows = [["客先", "トーワ", "担当", "霧島"], ["件名", "改造", "納期", "3月"]]
    assert "トーワ" in [c["value"] for c in m.table_column_candidates(rows)]


def test_pdf_header_row_without_ruled_lines():
    import fitz
    doc = fitz.open()
    page = doc.new_page()
    try:
        page.insert_font(fontname="jp", fontfile=FONT)
    except Exception:
        pytest.skip("日本語フォントが無い")
    for x, y, s in [(60, 100, "客先"), (200, 100, "機種"), (340, 100, "台数"),
                    (60, 125, "トーワ"), (200, 125, "A-100"), (340, 125, "2"),
                    (60, 300, "客先"), (500, 300, "見積有効期限")]:
        page.insert_text((x, y), s, fontname="jp", fontsize=11)
    got = [c["value"] for c in m.scan_pdf_candidates(doc.tobytes())]
    assert "トーワ" in got and "機種" not in got and "見積有効期限" not in got
