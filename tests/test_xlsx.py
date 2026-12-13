"""XLSX: セル以外（メモ・印刷ヘッダー・シート名・数式・図形・プロパティ・画像）も含めて残らないこと"""
import io
import re
import zipfile

import openpyxl
import pytest
from PIL import Image

from builders import make_xlsx, rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import mask_xlsx


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def test_no_leak_anywhere(tmp_path, rules, secrets, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    assert ooxml_leaks(src, secrets), "前提: 入力には機密値が入っている"
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}


def test_output_opens_and_keeps_structure(tmp_path, rules, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    wb = openpyxl.load_workbook(str(out))
    ws = wb.worksheets[0]
    assert ws["A1"].value == "納入先"
    assert ws["B1"].value == "《マスク》"
    assert ws["B2"].value == "《マスク》 様"
    assert len(wb.worksheets) == 2
    # openpyxl は保存時に図形を落とすが、ツールが原本から戻している
    with zipfile.ZipFile(out) as z:
        drawing = z.read("xl/drawings/drawing1.xml").decode()
    assert "注記 《マスク》" in drawing


def test_sheet_name_masked(tmp_path, rules):
    wb = openpyxl.Workbook()
    wb.active.title = "山田工業株式会社_台帳"
    wb.create_sheet("山田工業株式会社_台帳2")
    src = tmp_path / "in.xlsx"
    wb.save(str(src))
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    names = openpyxl.load_workbook(str(out)).sheetnames
    assert all("山田" not in n for n in names)
    assert len(set(names)) == 2


def test_selected_image_blackened(tmp_path, rules, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules, image_parts=["xl/media/image1.png"])
    with zipfile.ZipFile(src) as z:
        before = Image.open(io.BytesIO(z.read("xl/media/image1.png")))
        before_size = before.size
    with zipfile.ZipFile(out) as z:
        after = Image.open(io.BytesIO(z.read("xl/media/image1.png"))).convert("RGB")
    assert after.size == before_size
    assert after.getcolors() == [(after.width * after.height, (0, 0, 0))]


def test_unselected_image_kept(tmp_path, rules, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        assert a.read("xl/media/image1.png") == b.read("xl/media/image1.png")


def test_formula_without_cached_value(tmp_path, rules, secrets, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map, with_image=False, cached_formula=False)
    wb = openpyxl.load_workbook(str(src))
    wb.worksheets[0]["B1"] = None  # B1 の値を消し、数式 D1 だけが会社名を作る状態にする
    for ws in wb.worksheets[1:]:
        wb.remove(ws)
    wb.save(str(src))
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    formula = openpyxl.load_workbook(str(out)).worksheets[0]["D1"].value
    # 数式は "山田"&"工業株式会社" のように分割されているが、文字列定数を連結して照合する
    assert formula == "《マスク》"
    assert ooxml_leaks(out, secrets) == {}


def test_formula_text_with_literal(tmp_path, rules, secrets):
    """数式の中に値がそのまま書かれている（計算結果には出ない）"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws["B1"] = f'=IF(A1="{secrets[0]}","○","×")'
    src = tmp_path / "in.xlsx"
    wb.save(str(src))
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    assert openpyxl.load_workbook(str(out)).active["B1"].value == '=IF(A1="《マスク》","○","×")'


def test_defined_names_and_validation(tmp_path, rules, secrets):
    """名前の定義・入力規則のリスト"""
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = openpyxl.Workbook()
    ws = wb.active
    wb.defined_names["客先"] = DefinedName("客先", attr_text=f'"{secrets[0]}"')
    dv = DataValidation(type="list", formula1=f'"{secrets[1]},その他"')
    ws.add_data_validation(dv)
    dv.add("A1")
    src = tmp_path / "in.xlsx"
    wb.save(str(src))
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    openpyxl.load_workbook(str(out))


def test_hyperlink_target(tmp_path):
    """セルのリンク先（mailto・URL）"""
    from app import build_literal_rules
    mail = "suzuki@yamada-kogyo.example"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "担当へメール"
    ws["A1"].hyperlink = f"mailto:{mail}"
    src = tmp_path / "in.xlsx"
    wb.save(str(src))
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, build_literal_rules([(mail, "《マスク》")]))
    assert ooxml_leaks(out, [mail]) == {}


def test_custom_properties(tmp_path, rules, secrets):
    from builders import add_custom_props
    wb = openpyxl.Workbook()
    src = tmp_path / "in.xlsx"
    wb.save(str(src))
    add_custom_props(src, secrets[0])
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}


def test_chart_cache_and_title(tmp_path, rules, secrets):
    """グラフのタイトルと、系列名のキャッシュ（セルを消してもグラフ内に値が残る）"""
    from openpyxl.chart import BarChart, Reference, Series
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = secrets[0]
    ws["A2"] = 10
    ws["A3"] = 20
    chart = BarChart()
    chart.title = f"{secrets[0]} 実績"
    series = Series(Reference(ws, min_col=1, min_row=2, max_row=3), title_from_data=False)
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.chart.data_source import StrRef
    series.tx = SeriesLabel(strRef=StrRef("'Sheet'!$A$1"))
    chart.series.append(series)
    ws.add_chart(chart, "C1")
    src = tmp_path / "in.xlsx"
    wb.save(str(src))
    cache = (f'<c:strCache><c:ptCount val="1"/><c:pt idx="0"><c:v>{secrets[0]}</c:v></c:pt></c:strCache>')
    rewrite_zip(src, {"xl/charts/chart1.xml": lambda x: re.sub(
        r"(<c:tx><c:strRef><c:f>[^<]*</c:f>)", lambda m: m.group(1) + cache, x, count=1)})
    with zipfile.ZipFile(src) as z:
        assert secrets[0] in z.read("xl/charts/chart1.xml").decode()
    out = tmp_path / "out.xlsx"
    mask_xlsx(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    with zipfile.ZipFile(out) as z:
        assert "xl/charts/chart1.xml" in z.namelist()  # グラフ自体は残る


# ---------- 13周目: シート名を置き換えたときの参照 ----------
# シート名の客先名を《マスク》にすると、他のシートを参照する数式が =《マスク》_台帳!A1 と
# 引用符なしになり、記号を含むシート名は引用符が要るため数式エラー（Err:501 / #NAME?）になっていた。

def _sheet_ref_book(path):
    from openpyxl import Workbook
    from openpyxl.chart import BarChart, Reference
    from openpyxl.workbook.defined_name import DefinedName
    wb = Workbook()
    ws = wb.active
    ws.title = "山田工業_台帳"
    ws["A1"], ws["A2"] = 41, 7
    ws2 = wb.create_sheet("集計")
    ws2["A1"] = "=山田工業_台帳!A1+山田工業_台帳!A2"
    ws2["A2"] = "=SUM(山田工業_台帳!A1:A2)"
    wb.defined_names["件数"] = DefinedName("件数", attr_text="山田工業_台帳!$A$1")
    ch = BarChart()
    ch.add_data(Reference(ws, min_col=1, min_row=1, max_row=2))
    ws2.add_chart(ch, "C1")
    wb.save(path)
    return path


def test_sheet_reference_quoted_after_rename(tmp_path):
    import re
    import zipfile
    from app import build_literal_rules
    src = _sheet_ref_book(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    from mask_tool import process_file
    process_file(src, out, build_literal_rules([("山田工業", "《マスク》")]))
    assert ooxml_leaks(out, ["山田工業"]) == {}
    with zipfile.ZipFile(out) as z:
        texts = []
        for n in z.namelist():
            if n.endswith(".xml"):
                x = __import__("html").unescape(z.read(n).decode("utf-8"))
                texts += re.findall(r"<(?:\w+:)?(?:f|definedName)\b[^>]*>([^<]*)<", x)
    refs = [t for t in texts if "!" in t]
    assert refs, "前提: 参照がある"
    for t in refs:
        assert "'《マスク》_台帳'!" in t, f"引用符なし: {t}"


@pytest.mark.skipif(not __import__("shutil").which("soffice"), reason="LibreOffice が無い")
def test_sheet_reference_still_computes(tmp_path):
    import re
    import subprocess
    import zipfile
    from app import build_literal_rules
    from mask_tool import process_file
    src = _sheet_ref_book(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    process_file(src, out, build_literal_rules([("山田工業", "《マスク》")]))
    subprocess.run(["soffice", "--headless", "--convert-to", "ods", "--outdir", str(tmp_path), str(out)],
                   capture_output=True, timeout=180, check=True)
    x = zipfile.ZipFile(tmp_path / "out.ods").read("content.xml").decode()
    cells = re.findall(r'table:formula="[^"]*"[^>]*?office:value="([^"]*)"', x)
    assert "Err:" not in x and cells.count("48") == 2, cells


# ---------- 17周目: 名前の定義に値が入っている ----------
# 「鈴木一郎_単価」のような名前の定義を =鈴木一郎_単価*2 と参照する数式は、
# マスクすると =《マスク》_単価*2 になる。《》は名前に使えない文字なので数式エラーになっていた。

def _defined_name_book(path):
    from openpyxl.workbook.defined_name import DefinedName
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet"
    ws["A1"] = 48
    wb.defined_names["鈴木一郎_単価"] = DefinedName("鈴木一郎_単価", attr_text="Sheet!$A$1")
    wb.defined_names["単価_鈴木一郎"] = DefinedName("単価_鈴木一郎", attr_text="Sheet!$A$1")
    ws["B1"] = "=鈴木一郎_単価*2"
    ws["B2"] = "=単価_鈴木一郎+鈴木一郎_単価"
    wb.save(path)
    return path


def _is_valid_excel_name(name):
    import unicodedata
    if not name or not (unicodedata.category(name[0])[0] == "L" or name[0] in "_\\"):
        return False
    return all(unicodedata.category(ch)[0] in "LN" or ch in "_.\\" for ch in name)


def test_defined_name_stays_valid_after_mask(tmp_path):
    from app import build_literal_rules
    from mask_tool import process_file
    src = _defined_name_book(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    process_file(src, out, build_literal_rules([("鈴木一郎", "《マスク》")]))
    assert ooxml_leaks(out, ["鈴木一郎"]) == {}
    wb = openpyxl.load_workbook(out)
    names = list(wb.defined_names.keys())
    assert len(names) == 2 and len(set(names)) == 2, names
    for n in names:
        assert _is_valid_excel_name(n), f"名前に使えない文字: {n}"
    ws = wb.active
    used = re.findall(r"[^=*+]+", ws["B1"].value + "+" + ws["B2"].value)
    for u in used:
        assert u in names or u.replace(".", "").isdigit(), f"数式が存在しない名前を参照: {u} / {names}"


@pytest.mark.skipif(not __import__("shutil").which("soffice"), reason="LibreOffice が無い")
def test_defined_name_still_computes(tmp_path):
    import subprocess
    from app import build_literal_rules
    from mask_tool import process_file
    src = _defined_name_book(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    process_file(src, out, build_literal_rules([("鈴木一郎", "《マスク》")]))
    subprocess.run(["soffice", "--headless", "--convert-to", "ods", "--outdir", str(tmp_path), str(out)],
                   capture_output=True, timeout=180, check=True)
    x = zipfile.ZipFile(tmp_path / "out.ods").read("content.xml").decode()
    cells = re.findall(r'table:formula="[^"]*"[^>]*?office:value="([^"]*)"', x)
    assert "Err:" not in x and sorted(cells) == ["96", "96"], cells


# ---------- 21周目: 保存し直すときに落ちる部品 ----------
# Excelは openpyxl で読み込んで保存し直すため、扱えない部品（スレッド形式のコメント等）は
# 黙って出力から無くなっていた。マスクではなく欠落なので、そう分かるように警告する。

def _threaded_comment_book(path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.save(path)
    tc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments '
          'xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">'
          '<threadedComment ref="A1" dT="2024-01-01T00:00:00.00" personId="{AAAAAAAA-0000-0000-0000-000000000001}" '
          'id="{BBBBBBBB-0000-0000-0000-000000000001}"><text>山田工業に確認</text></threadedComment></ThreadedComments>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships '
            'xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdT" '
            'Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" '
            'Target="../threadedComments/threadedComment1.xml"/></Relationships>')
    rewrite_zip(path, {"[Content_Types].xml": lambda x: x.replace(
        "</Types>", '<Override PartName="/xl/threadedComments/threadedComment1.xml" '
        'ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>')},
        add={"xl/threadedComments/threadedComment1.xml": tc, "xl/worksheets/_rels/sheet1.xml.rels": rels})
    return path


def test_dropped_threaded_comments_are_reported(tmp_path):
    from app import build_literal_rules
    from mask_tool import process_file
    src = _threaded_comment_book(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    warnings = process_file(src, out, build_literal_rules([("山田工業", "《マスク》")]))
    assert ooxml_leaks(out, ["山田工業"]) == {}
    assert any("欠落" in w and "スレッド形式のコメント" in w for w in warnings), warnings


def test_no_dropped_warning_for_plain_book(tmp_path, secret_map):
    from app import build_literal_rules
    from mask_tool import process_file
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    out = tmp_path / "out.xlsx"
    warnings = process_file(src, out, build_literal_rules([(secret_map["company"], "《マスク》")]))
    assert not any("欠落" in w for w in warnings), warnings


# ---------- 27周目: テーブル（リスト）の名前 ----------
# テーブル名に値が入っていると（瑞穂野ケミカル_台帳）、マスク後に《マスク》_台帳 となり、
# 《》は名前に使えない文字なので、テーブルを参照する数式（=SUM(…[数量])）がエラーになっていた
# （LibreOffice で Err:501。Excel ではファイルの修復扱いになる）

def _table_book(path):
    from openpyxl.worksheet.table import Table
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["鈴木一郎_品名", "数量"])
    ws.append(["a", 1])
    ws.append(["b", 2])
    ws.add_table(Table(displayName="鈴木一郎_台帳", ref="A1:B3"))
    ws["D1"] = "=SUM(鈴木一郎_台帳[数量])"
    wb.save(path)
    return path


def test_table_name_stays_valid_after_mask(tmp_path):
    from app import build_literal_rules
    from mask_tool import process_file
    src = _table_book(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    process_file(src, out, build_literal_rules([("鈴木一郎", "《マスク》")]))
    assert ooxml_leaks(out, ["鈴木一郎"]) == {}
    ws = openpyxl.load_workbook(out).active
    names = list(ws.tables.keys())
    assert len(names) == 1 and _is_valid_excel_name(names[0]), names
    t = ws.tables[names[0]]
    assert t.name == t.displayName == names[0]
    assert ws["D1"].value == f"=SUM({names[0]}[数量])", ws["D1"].value
    assert ws["A1"].value == t.tableColumns[0].name, "見出しのセルと列名がずれた"


@pytest.mark.skipif(not __import__("shutil").which("soffice"), reason="LibreOffice が無い")
def test_table_formula_still_computes(tmp_path):
    import subprocess
    from app import build_literal_rules
    from mask_tool import process_file
    src = _table_book(tmp_path / "in.xlsx")
    out = tmp_path / "out.xlsx"
    process_file(src, out, build_literal_rules([("鈴木一郎", "《マスク》")]))
    subprocess.run(["soffice", "--headless", "--convert-to", "ods", "--outdir", str(tmp_path), str(out)],
                   capture_output=True, timeout=180, check=True)
    x = zipfile.ZipFile(tmp_path / "out.ods").read("content.xml").decode()
    cells = re.findall(r'table:formula="[^"]*"[^>]*?office:value="([^"]*)"', x)
    assert "Err:" not in x and cells == ["3"], cells


# ---------- 28周目: セル内の改行・ヘッダーの書式記号 ----------

def test_value_broken_by_newline_in_cell(tmp_path):
    """セル内で Alt+Enter で改行した値（瑞穂野⏎ケミカル）が残っていた"""
    from app import build_literal_rules
    from mask_tool import process_file
    wb = openpyxl.Workbook()
    wb.active["A1"] = "瑞穂野\nケミカル 御中"
    wb.active["A2"] = "瑞穂野\r\nケミカル"
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    process_file(src, out, build_literal_rules([("瑞穂野ケミカル", "《マスク》")]))
    assert ooxml_leaks(out, ["瑞穂野ケミカル"]) == {}
    assert openpyxl.load_workbook(out).active["A1"].value == "《マスク》 御中"


@pytest.mark.parametrize("code", ["&B", "&I", "&U", "&S", "&X", "&Y", "&E", "&KFF0000"])
def test_header_value_split_by_style_code(tmp_path, code):
    """印刷ヘッダーで値の途中に書式の記号（&B=太字の切り替え 等）が入ると、値が残り、検査も見逃していた"""
    from app import build_literal_rules
    from mask_tool import audit_file, process_file
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "x"
    ws.oddHeader.center.text = f"瑞穂{code}野ケミカル &P"
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    assert ooxml_leaks(src, ["瑞穂野ケミカル"]), "前提: 独立チェックが入力の値を見つけられる"
    assert audit_file("in.xlsx", src.read_bytes(), ["瑞穂野ケミカル"]), "マスク後検査が見つけられない"
    process_file(src, out, build_literal_rules([("瑞穂野ケミカル", "《マスク》")]))
    assert ooxml_leaks(out, ["瑞穂野ケミカル"]) == {}
    assert audit_file("out.xlsx", out.read_bytes(), ["瑞穂野ケミカル"]) == []
    text = openpyxl.load_workbook(out).active.oddHeader.center.text
    assert "《マスク》" in text and "&P" in text, text
