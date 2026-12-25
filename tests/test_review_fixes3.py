"""全体レビュー（2026-12-21）の続き: 消しすぎ・欠落の側の指摘（HANDOVER §5 の 0d）。

a. 「ユーザー様」「メーカー様」「お世話様」「製造部御中」から一般の語が候補になり、文書中のその語が全部消える
b. 「千葉センター」「小林モーター」「山田運送」が個人名の候補になり、「センター」「モーター」「運送」が全部消える
c. 切り抜きの原点が (0,0) でない PDF（トリミングした PDF）で、見えている文字が黒い四角なしに消える
d. （PDF の行をチェックした経路で上下の行が消える件は tests/test_pdf_tight_lines.py の page_line）
e. 別々の名前が同じ《マスク》になり、Excel の表の列名・名前の定義が重複する
f. Excel の一部だけ書式を付けたセルが平文になる・シートの拡張部分（extLst）が、知らせずに落ちる
"""
import io
import json
import zipfile

import pytest

import mask_tool as m
from test_review_fixes import FONT, client, pdf_text, post  # noqa: F401


def cands(text):
    return {c["value"]: c["label"] for c in m.scan_text_candidates(text)}


# ---- a. 敬称の前の一般の語 ----

@pytest.mark.parametrize("text", [
    "ユーザー様のご要望", "メーカー様に確認", "お世話様です", "製造部御中", "製造部 御中", "設計課 様", "品質保証部御中",
    "ベンダー様", "オペレーター様", "施工業者様", "営業部様", "エンドユーザー様", "お取引先様各位", "生産技術課御中",
    "クライアント様", "オーナー様", "ご利用者様", "総務部 人事課 御中",
])
def test_general_words_before_honorific_are_not_candidates(text):
    assert cands(text) == {}, cands(text)


@pytest.mark.parametrize("text,name", [
    ("霧島様", "霧島"), ("瑞穂野ケミカル 御中", "瑞穂野ケミカル"), ("トーワ御中", "トーワ"), ("早乙女 様", "早乙女"),
    ("瑞穂野ケミカル 製造部 御中", "瑞穂野ケミカル"), ("ハルカ様", "ハルカ"),
])
def test_names_before_honorific_are_still_candidates(text, name):
    assert name in cands(text), cands(text)


# ---- b. 姓の後ろの一般の語 ----

@pytest.mark.parametrize("text", ["千葉センターへ送付", "小林モーターの交換", "石川サービスに依頼", "森田ポンプ"])
def test_surname_plus_katakana_word_is_not_a_person(text):
    got = cands(text)
    assert not [v for v, lab in got.items() if lab.startswith("個人名")], got


@pytest.mark.parametrize("text,name", [("山田運送に依頼", "山田運送"), ("鈴木塗装へ発注", "鈴木塗装"), ("佐藤商店の請求", "佐藤商店")])
def test_surname_plus_trade_is_a_company_not_a_person(client, text, name):
    got = cands(text)
    assert got.get(name, "").startswith("会社名"), got
    # 選んで実行しても、業種の語（運送・塗装）だけの所は消えない
    trade = name[2:]
    body = f"{text}。{trade}の手配は別途。"
    form = {"auto_scan_candidates": json.dumps([{"value": name, "label": got[name]}], ensure_ascii=False)}
    out, _, _ = post(client, "a.txt", body.encode(), extra=form)
    assert name not in out.decode() and f"{trade}の手配" in out.decode(), out.decode()


@pytest.mark.parametrize("text,name", [("担当は山田太郎です", "山田太郎"), ("鈴木ユキが対応", "鈴木ユキ"), ("佐藤 一郎 課長", "佐藤 一郎")])
def test_real_person_names_are_still_candidates(text, name):
    got = cands(text)
    assert got.get(name, "").startswith("個人名"), got


# ---- c. 切り抜き・用紙の原点がずれた PDF ----

def boxed_pdf(crop=None, mediabox=None, rot=0):
    import fitz
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    try:
        page.insert_font(fontname="jp", fontfile=FONT)
    except Exception:
        pytest.skip("日本語フォントが無い")
    words = []
    for k, y in enumerate(range(100, 800, 60)):
        for j, x in enumerate((60, 220, 400)):
            w = f"語{k:02d}{j}甲乙"
            page.insert_text((x, y), w, fontname="jp", fontsize=12)
            words.append((w, x, y))
    if mediabox:
        doc.xref_set_key(page.xref, "MediaBox", "[%g %g %g %g]" % mediabox)
    if crop:
        doc.xref_set_key(page.xref, "CropBox", "[%g %g %g %g]" % crop)
    if rot:
        page.set_rotation(rot)
    return doc.tobytes(), words


@pytest.mark.parametrize("kw", [dict(crop=(50, 142, 500, 762)), dict(crop=(50, 142, 500, 762), rot=90),
                                dict(mediabox=(-100, -50, 495, 792)), dict(mediabox=(-100, -50, 495, 792), rot=270),
                                dict(crop=(150, 200, 595, 842))],
                         ids=["crop", "crop_rot90", "mediabox_shift", "mediabox_shift_rot270", "crop_corner"])
def test_visible_text_is_kept_on_cropped_pdf(client, kw):
    import fitz
    raw, words = boxed_pdf(**kw)
    page = fitz.open(stream=raw, filetype="pdf")[0]
    # 全体が表示範囲の中にある語（切り抜きの縁にまたがる字は、縁の外の部分ごと取り除く決まりなので数えない）
    visible = []
    for w, _, _ in words:
        hit = page.search_for(w)
        if hit and page.rect.contains(((hit[0] * page.rotation_matrix).normalize()) + (-1, -1, 1, 1)):
            visible.append(w)
    assert len(visible) >= 10
    target = visible[len(visible) // 2]
    out, _, audit = post(client, "a.pdf", raw, target)
    after = pdf_text(out)
    assert target not in after
    assert [w for w in visible if w != target and w not in after] == []   # 見えている字は、消した値のほかは全部残る
    assert audit == []


def test_text_outside_the_crop_is_still_removed(client, tmp_path):
    """切り抜きの外（画面に出ない）の字は、値に関係なく取り除く動きは変えない"""
    import fitz
    raw, words = boxed_pdf(crop=(150, 200, 595, 742))
    before = fitz.open(stream=raw, filetype="pdf")[0].get_text()
    hidden = [w for w, _, _ in words if w not in before]
    assert hidden
    out, _, _ = post(client, "a.pdf", raw, "存在しない値")
    doc = fitz.open(stream=out, filetype="pdf")
    page = doc[0]
    doc.xref_set_key(page.xref, "CropBox", "null")
    wide = fitz.open(stream=doc.tobytes(), filetype="pdf")[0].get_text()
    assert [w for w in hidden if w in wide] == []


# ---- e. 別々の名前が同じ《マスク》になって重複する ----

A, B = "早乙女遥人", "霧島太郎"


def xlsx_bytes(build):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    build(wb, ws)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_xlsx_table_columns_stay_unique(client):
    import openpyxl
    from openpyxl.worksheet.table import Table

    def build(wb, ws):
        ws.append(["工程", A, B, "合計"])
        ws.append(["a", 1, 2, f"=SUM(T1[[#This Row],[{A}]:[{B}]])"])
        ws.append(["b", 3, 4, 7])
        ws.add_table(Table(displayName="T1", ref="A1:D3"))
        ws["F1"] = f"=SUM(T1[{A}])"
        ws["F2"] = f"=SUM(T1[{B}])"
    out, _, audit = post(client, "a.xlsx", xlsx_bytes(build), A, B)
    assert audit == []
    wb = openpyxl.load_workbook(io.BytesIO(out))
    ws = wb.active
    names = [c.name for c in ws.tables["T1"].tableColumns]
    assert len(set(names)) == 4 and A not in names and B not in names, names
    assert [ws.cell(1, i).value for i in range(1, 5)] == names           # 見出しのセルと列の名前は同じ
    assert ws["F1"].value == f"=SUM(T1[{names[1]}])" and ws["F2"].value == f"=SUM(T1[{names[2]}])"
    assert ws["D2"].value == f"=SUM(T1[[#This Row],[{names[1]}]:[{names[2]}]])"
    raw = b"".join(zipfile.ZipFile(io.BytesIO(out)).read(n) for n in zipfile.ZipFile(io.BytesIO(out)).namelist())
    assert A.encode() not in raw and B.encode() not in raw


def test_xlsx_defined_names_stay_unique(client):
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName

    def build(wb, ws):
        ws["A1"], ws["A2"], ws["A3"], ws["A4"] = 1, 2, 3, 4
        for i, n in enumerate([f"{A}_単価", f"{B}_単価", A, B], 1):
            wb.defined_names[n] = DefinedName(n, attr_text=f"Sheet!$A${i}")
        ws["B1"] = f"={A}_単価+{B}_単価+{A}+{B}"
    out, _, audit = post(client, "a.xlsx", xlsx_bytes(build), A, B)
    assert audit == []
    wb = openpyxl.load_workbook(io.BytesIO(out))
    names = {n: d.attr_text for n, d in wb.defined_names.items()}
    assert sorted(names.values()) == ["Sheet!$A$1", "Sheet!$A$2", "Sheet!$A$3", "Sheet!$A$4"], names
    assert not [n for n in names if "早乙女" in n or "霧島" in n or "《" in n]
    by_ref = {v: k for k, v in names.items()}
    assert wb.active["B1"].value == "=" + "+".join(by_ref[f"Sheet!$A${i}"] for i in range(1, 5))


# ---- f. 保存し直しで落ちるものを知らせる ----

def test_xlsx_warns_when_partial_cell_formatting_is_lost(client):
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont

    def build(wb, ws):
        ws["A1"] = "担当 鈴木一郎"
        ws["A3"] = CellRichText("面積 100m", TextBlock(InlineFont(vertAlign="superscript"), "2"), " 注")
    _, warnings, _ = post(client, "a.xlsx", xlsx_bytes(build), "鈴木一郎")
    assert [w for w in warnings if "一部だけ" in w and "書式" in w], warnings


def test_xlsx_warns_when_sheet_extensions_are_lost(client):
    ext = ('<extLst><ext xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
           'uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations '
           'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main" count="1"><x14:dataValidation type="list">'
           '<x14:formula1><xm:f>Sheet!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>D1</xm:sqref></x14:dataValidation>'
           '</x14:dataValidations></ext></extLst>')
    raw = xlsx_bytes(lambda wb, ws: ws.__setitem__("A1", "担当 鈴木一郎"))
    src = zipfile.ZipFile(io.BytesIO(raw))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                data = data.decode().replace("</worksheet>", ext + "</worksheet>").encode()
            z.writestr(info, data)
    _, warnings, _ = post(client, "a.xlsx", buf.getvalue(), "鈴木一郎")
    assert [w for w in warnings if "拡張" in w], warnings


def test_xlsx_plain_file_has_no_loss_warning(client):
    _, warnings, _ = post(client, "a.xlsx", xlsx_bytes(lambda wb, ws: ws.__setitem__("A1", "担当 鈴木一郎")), "鈴木一郎")
    assert not [w for w in warnings if "一部だけ" in w or "拡張" in w], warnings
