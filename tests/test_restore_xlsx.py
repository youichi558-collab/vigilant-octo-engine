"""マスクした Excel を、編集された後で元の値に戻す（シート名・数式・数値の差し戻し）"""
import re
import zipfile

import openpyxl
import pytest

from app import build_literal_rules
from builders import make_xlsx, rewrite_zip
from conftest import COMPANY, EQUIP, PERSON, PHONE, SECRETS
from restore_helpers import TOKEN, all_text, mask, roundtrip
from restore_tool import restore_file

SEC = {"company": COMPANY, "person": PERSON, "phone": PHONE, "equip": EQUIP}
NAME = "瑞穂野ケミカル"


def lit(*values):
    return build_literal_rules([(v, "《マスク》") for v in values])


def set_cached(path, cached: dict, sheet="xl/worksheets/sheet1.xml"):
    """数式セルに、Excel で保存したときと同じ計算結果を書き込む（openpyxl は計算しない）"""
    def fix(xml):
        for ref, val in cached.items():
            xml, n = re.subn(rf'<c r="{ref}"([^>]*?)><f>(.*?)</f><v\s*/?>(?:</v>)?',
                             lambda m: f'<c r="{ref}" t="str"><f>{m.group(2)}</f><v>{val}</v>', xml)
            assert n == 1, ref
        return xml
    rewrite_zip(path, {sheet: fix})


def ledger(tmp_path, rows=4):
    """同じ社名の数式が縦に並ぶ台帳"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "瑞穂野_台帳"
    ws["A1"], ws["B1"], ws["C1"], ws["D1"] = "客先", "客先（数式）", "注文番号", "金額"
    cached = {}
    for r in range(2, rows + 2):
        ws[f"A{r}"] = NAME
        ws[f"B{r}"] = f'=A{r}&""'
        ws[f"C{r}"] = 4500012340 + r
        ws[f"D{r}"] = 1000 * r
        cached[f"B{r}"] = NAME
    ws[f"D{rows + 2}"] = f"=SUM(D2:D{rows + 1})"
    ws2 = wb.create_sheet("集計")
    ws2["A1"] = "='瑞穂野_台帳'!A2"
    ws2["A2"] = "メモ"
    src = tmp_path / "in.xlsx"
    wb.save(src)
    set_cached(src, cached)
    set_cached(src, {"A1": NAME}, "xl/worksheets/sheet2.xml")
    return src


LEDGER_RULES = lambda: lit(NAME, "瑞穂野", *[str(4500012340 + r) for r in range(2, 6)])  # noqa: E731


def values(path, formulas=True):
    wb = openpyxl.load_workbook(path, data_only=not formulas)
    return {ws.title: {c.coordinate: c.value for row in ws.iter_rows() for c in row if c.value is not None}
            for ws in wb.worksheets}


def test_roundtrip_unedited(tmp_path):
    src = ledger(tmp_path)
    restored, report, masked = roundtrip(src, LEDGER_RULES(), tmp_path)
    m = values(masked)
    assert TOKEN.search(list(m)[0]) and m[list(m)[0]]["B2"].startswith("《マスク")
    assert report["problems"] == [], report["problems"]
    assert values(restored) == values(src)
    assert report["cells_restored"] == 4 + 4 + 1   # 数式4・数値4・別シートの数式1
    assert isinstance(values(restored)["瑞穂野_台帳"]["C2"], int)
    assert not re.search(r"《[^《》]*》", all_text(restored))
    assert 'fullCalcOnLoad="1"' in zipfile.ZipFile(restored).read("xl/workbook.xml").decode()


def test_roundtrip_builder_workbook(tmp_path, rules):
    """シート名・コメント・ヘッダー/フッター・図形・文書プロパティ"""
    src = make_xlsx(tmp_path / "in.xlsx", SEC)
    restored, report, masked = roundtrip(src, rules, tmp_path)
    assert report["problems"] == [], report["problems"]
    a, b = openpyxl.load_workbook(src), openpyxl.load_workbook(restored)
    assert a.sheetnames == b.sheetnames
    wa, wb_ = a.worksheets[0], b.worksheets[0]
    for ref in ("B1", "B2", "B3", "B4", "D1"):
        assert wa[ref].value == wb_[ref].value, ref
    assert wb_["C1"].comment.text == wa["C1"].comment.text
    assert wb_.oddHeader.center.text == wa.oddHeader.center.text
    assert wb_.oddFooter.right.text == wa.oddFooter.right.text
    assert b.properties.title == a.properties.title and b.properties.keywords == a.properties.keywords
    text = all_text(restored)
    assert f"注記 {EQUIP}" in text, re.findall(r"注記[^<]*", text)
    # 会社名のプロパティ（app.xml の Company）は、マスクのときの保存し直しで無くなるので戻らない
    assert not re.search(r"《[^《》]*》", text)


def test_edits_kept(tmp_path):
    src = ledger(tmp_path)

    def edit(path):
        wb = openpyxl.load_workbook(path)
        ws = wb.worksheets[0]
        ws["A1"] = "お客様"
        ws["D3"] = 9999
        wb.worksheets[1]["A2"] = "メモを書き換え"
        wb.save(path)
    restored, report, _ = roundtrip(src, LEDGER_RULES(), tmp_path, edit)
    v = values(restored)
    assert v["瑞穂野_台帳"]["A1"] == "お客様" and v["瑞穂野_台帳"]["D3"] == 9999
    assert v["集計"]["A2"] == "メモを書き換え"
    assert v["瑞穂野_台帳"]["B2"] == '=A2&""' and v["瑞穂野_台帳"]["C2"] == 4500012342
    assert report["problems"] == []


def test_row_inserted_same_values_column(tmp_path):
    """同じ社名が縦に並ぶ列で行を入れる: 1行ずれても同じ目印に見えるので、そのシートは数式を戻さない"""
    src = ledger(tmp_path)

    def edit(path):
        wb = openpyxl.load_workbook(path)
        wb.worksheets[0].insert_rows(3)
        wb.save(path)
    restored, report, _ = roundtrip(src, LEDGER_RULES(), tmp_path, edit)
    v = values(restored)["瑞穂野_台帳"]
    assert not any(isinstance(x, str) and x.startswith("=A") for x in v.values())
    assert v["B2"] == NAME and v["B4"] == NAME and v["C2"] == "4500012342"   # 文字としては戻る
    assert sum("瑞穂野_台帳" in p or "《マスク" in p for p in report["problems"]) == 1
    p = next(p for p in report["problems"] if "数式・数値には戻せませんでした" in p)
    assert "8個" in p and "行・列が増減" in p
    assert values(restored)["集計"]["A1"] == "='瑞穂野_台帳'!A2"   # ほかのシートは戻る
    assert report["cells_restored"] == 1


def test_row_inserted_and_another_deleted(tmp_path):
    """行を入れて別の行を消す（範囲は同じ）: 記録したセルが動いているので戻さない"""
    src = ledger(tmp_path)

    def edit(path):
        wb = openpyxl.load_workbook(path)
        ws = wb.worksheets[0]
        ws.insert_rows(2)
        ws.delete_rows(4)
        wb.save(path)
    restored, report, _ = roundtrip(src, LEDGER_RULES(), tmp_path, edit)
    v = values(restored)["瑞穂野_台帳"]
    assert not any(isinstance(x, str) and x.startswith("=A") for x in v.values())
    assert any("数式・数値には戻せませんでした" in p for p in report["problems"])


def test_recorded_cell_overwritten(tmp_path):
    src = ledger(tmp_path)

    def edit(path):
        wb = openpyxl.load_workbook(path)
        wb.worksheets[0]["B3"] = "手で書いた"
        wb.save(path)
    restored, report, _ = roundtrip(src, LEDGER_RULES(), tmp_path, edit)
    v = values(restored)["瑞穂野_台帳"]
    assert v["B3"] == "手で書いた" and v["B2"] == NAME
    assert any("編集されているか" in p for p in report["problems"])


@pytest.mark.parametrize("how", ["rename", "delete"])
def test_sheet_renamed_or_deleted(tmp_path, how):
    src = ledger(tmp_path)

    def edit(path):
        wb = openpyxl.load_workbook(path)
        if how == "rename":
            wb.worksheets[0].title = "名前を変えた"
        else:
            del wb[wb.sheetnames[0]]
        wb.save(path)
    restored, report, _ = roundtrip(src, LEDGER_RULES(), tmp_path, edit)
    assert any("この名前のシートがありません" in p for p in report["problems"])
    v = values(restored)
    if how == "rename":
        assert v["名前を変えた"]["B2"] == NAME
    openpyxl.load_workbook(restored)


def test_sheet_name_and_formula_quotes(tmp_path):
    """シート名の ' と、数式の文字列の中の " を重ねて戻す"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "瑞穂野's台帳"
    ws["A1"] = "瑞穂野\"ケミ"
    ws["B1"] = '=IF(A1="瑞穂野""ケミ",1,2)'
    ws["C1"] = "=COUNTA('瑞穂野''s台帳'!A1:A1)"
    ws2 = wb.create_sheet("集計")
    ws2["A1"] = "='瑞穂野''s台帳'!A1&\"x\""
    src = tmp_path / "in.xlsx"
    wb.save(src)
    restored, report, masked = roundtrip(src, lit("瑞穂野\"ケミ", "瑞穂野's台帳"), tmp_path)
    assert "瑞穂野" not in all_text(masked)
    assert values(restored) == values(src)
    assert report["problems"] == [], report["problems"]


def test_formatted_number_stays_text(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = 1234567
    ws["A1"].number_format = "000-0000"
    ws["A2"] = 42
    src = tmp_path / "in.xlsx"
    wb.save(src)
    restored, report, _ = roundtrip(src, lit("123-4567"), tmp_path)
    assert values(restored)["Sheet"]["A1"] == "123-4567"
    assert any("文字として戻しました" in n for n in report["notes"])
    assert report["problems"] == []


def test_wrong_or_missing_original(tmp_path):
    src = ledger(tmp_path)
    masked, table = mask(src, LEDGER_RULES(), tmp_path)
    other = tmp_path / "other.xlsx"
    wb = openpyxl.Workbook()
    wb.active["A1"] = "別のブック"
    wb.save(other)
    for original, word in ((other, "原本にこのシートがありません"), (None, "原本のファイルが無い")):
        out = tmp_path / "r.xlsx"
        report = restore_file(original, masked, table, out)
        assert report["cells_restored"] == 0
        assert any(word in p for p in report["problems"]), report["problems"]
        assert values(out)["瑞穂野_台帳"]["B2"] == NAME   # 文字は戻る
    # 原本の同じ番地が数式でない
    wb = openpyxl.load_workbook(src)
    wb.worksheets[0]["B2"] = "数式でない"
    wb.save(other)
    report = restore_file(other, masked, table, tmp_path / "r2.xlsx")
    assert any("数式・数値ではありません" in p for p in report["problems"])


def test_defined_name_left_is_noted(tmp_path):
    from openpyxl.workbook.defined_name import DefinedName
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = NAME
    wb.defined_names["瑞穂野ケミカル_単価"] = DefinedName("瑞穂野ケミカル_単価", attr_text="Sheet!$A$1")
    src = tmp_path / "in.xlsx"
    wb.save(src)
    restored, report, masked = roundtrip(src, lit(NAME), tmp_path)
    assert NAME not in all_text(masked)
    assert values(restored)["Sheet"]["A1"] == NAME
    assert any("名前の定義" in n for n in report["notes"]), report
    assert report["problems"] == []
    openpyxl.load_workbook(restored)


def test_rich_text_cell_split_token(tmp_path):
    """セルの中で部分的に書式を変えると、目印が分かれて保存される"""
    wb = openpyxl.Workbook()
    wb.active["A1"] = f"客先 {NAME} 御中"
    src = tmp_path / "in.xlsx"
    wb.save(src)

    def edit(path):
        with zipfile.ZipFile(path) as z:
            name = "xl/sharedStrings.xml" if "xl/sharedStrings.xml" in z.namelist() else "xl/worksheets/sheet1.xml"
            xml = z.read(name).decode("utf-8")
        import html
        tok = re.search(r"《マスク\d+》", html.unescape(xml)).group(0)
        raw = re.search(r"<t[^>]*>([^<]*)</t>", xml)
        rich = (f"<r><t xml:space=\"preserve\">客先 {tok[:3]}</t></r><r><rPr><b/></rPr><t>{tok[3:]}</t></r>"
                "<r><t xml:space=\"preserve\"> 御中</t></r>")
        rewrite_zip(path, {name: lambda x: x.replace(raw.group(0), rich, 1)})
    restored, report, _ = roundtrip(src, lit(NAME), tmp_path, edit)
    cell = openpyxl.load_workbook(restored).active["A1"].value
    assert cell == f"客先 {NAME} 御中", cell
    assert report["problems"] == []


def test_leftover_location_is_cell(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["B3"] = f"客先 {NAME}"
    src = tmp_path / "in.xlsx"
    wb.save(src)

    def edit(path):
        w = openpyxl.load_workbook(path)
        w.active["B3"] = w.active["B3"].value.replace("《マスク", "《会社")
        w.save(path)
    restored, report, _ = roundtrip(src, lit(NAME), tmp_path, edit)
    assert len(report["problems"]) == 1 and "Sheet!B3" in report["problems"][0]


def test_special_characters_in_cell(tmp_path):
    value = "A&B<C>株式会社"
    wb = openpyxl.Workbook()
    wb.active["A1"] = value
    wb.active["B1"] = f'=A1&"{value}"'
    src = tmp_path / "in.xlsx"
    wb.save(src)
    restored, report, _ = roundtrip(src, lit(value), tmp_path)
    assert values(restored) == values(src) and report["problems"] == []
