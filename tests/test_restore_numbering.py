"""「あとで元に戻せるようにする」を選んだときの、番号付きの目印と対応表（マスクする側）。

選ばないときは今までと同じ出力で、番号も対応表も作らない。選んだときも、漏れは今までどおり無いこと
（独立チェック）、対応表の中身がマスク済みファイルに入らないことを確かめる。
"""
import html
import re
import zipfile

import openpyxl
import pytest

from app import build_literal_rules
from builders import make_docx, make_pdf, make_pptx, make_xlsx, rewrite_zip
from conftest import COMPANY, EQUIP, PERSON, PHONE, SECRETS
from leak_check import ooxml_leaks
from mask_tool import MaskRule, last_restore_table, process_file

SEC = {"company": COMPANY, "person": PERSON, "phone": PHONE, "equip": EQUIP}
TOKEN = re.compile(r"《[^《》]*?[0-9]+》")


def all_text(path) -> str:
    with zipfile.ZipFile(path) as z:
        # Excel は文字を &#12298; の形（文字参照）で持つことがあるので、文字に戻して調べる
        return "\n".join(html.unescape(z.read(n).decode("utf-8", "ignore")) for n in z.namelist()
                         if n.endswith((".xml", ".rels", ".vml")))


def lit(*values, label="《マスク》"):
    return build_literal_rules([(v, label) for v in values])


@pytest.mark.parametrize("make,ext", [(make_docx, ".docx"), (make_xlsx, ".xlsx")])
def test_default_output_has_no_numbers(tmp_path, rules, make, ext):
    src = make(tmp_path / ("in" + ext), SEC)
    out = tmp_path / ("out" + ext)
    process_file(src, out, rules)
    assert not TOKEN.search(all_text(out))
    assert last_restore_table() is None


def test_numbers_per_original_string(tmp_path):
    import docx
    d = docx.Document()
    for line in ("㈱瑞穂野ケミカル", "瑞穂野ケミカル株式会社 御中", "担当 鈴木 一郎", "担当 鈴木　一郎", "再掲 ㈱瑞穂野ケミカル"):
        d.add_paragraph(line)
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    process_file(src, out, lit("㈱瑞穂野ケミカル", "瑞穂野ケミカル株式会社", "鈴木 一郎"), restorable=True)
    table = last_restore_table()
    originals = {e["original"]: n for n, e in table["entries"].items() if e["kind"] == "マスク"}
    assert set(originals) == {"㈱瑞穂野ケミカル", "瑞穂野ケミカル株式会社", "鈴木 一郎", "鈴木　一郎"}
    paras = [p.text for p in docx.Document(out).paragraphs]
    assert paras[0] == f"《マスク{originals['㈱瑞穂野ケミカル']}》"
    assert paras[4] == f"再掲 《マスク{originals['㈱瑞穂野ケミカル']}》"
    assert paras[2] != paras[3]
    assert sorted(int(n) for n in table["entries"]) == list(range(1, len(table["entries"]) + 1))


def test_pattern_rules_numbered(tmp_path):
    import docx
    d = docx.Document()
    d.add_paragraph("電話 03-1234-5678 / 〒100-0005 / 電話 03-1234-5678")
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    rules = [MaskRule(re.compile(r"\d{2}-\d{4}-\d{4}"), "《電話番号》"),
             MaskRule(re.compile(r"〒\d{3}-\d{4}"), "〒《郵便番号》")]
    process_file(src, out, rules, restorable=True)
    text = docx.Document(out).paragraphs[0].text
    assert text == "電話 《電話番号1》 / 〒《郵便番号2》 / 電話 《電話番号1》"
    e = last_restore_table()["entries"]
    assert e["1"] == {"original": "03-1234-5678", "kind": "電話番号", "prefix": "", "suffix": ""}
    assert e["2"] == {"original": "〒100-0005", "kind": "郵便番号", "prefix": "〒", "suffix": ""}


@pytest.mark.parametrize("make,ext", [(make_docx, ".docx"), (make_xlsx, ".xlsx")])
def test_numbered_output_passes_independent_leak_check(tmp_path, rules, make, ext):
    src = make(tmp_path / ("in" + ext), SEC)
    out = tmp_path / ("out" + ext)
    process_file(src, out, rules, restorable=True)
    assert not ooxml_leaks(out, SECRETS)
    table = last_restore_table()
    assert table["entries"]
    text = all_text(out)
    for n, e in table["entries"].items():
        assert e["original"] not in text
    # 対応表の番号の目印は、出力のどこかにある（少なくとも1つ）
    assert any(f"《{e['kind']}{n}》" in text for n, e in table["entries"].items())
    assert table["format"] == "mask-restore-table" and table["version"] == 1


def test_split_runs_numbered(tmp_path):
    import docx
    d = docx.Document()
    p = d.add_paragraph("宛先: ")
    p.add_run("瑞穂野").bold = True
    p.add_run("ケミ").italic = True
    p.add_run("カル 御中")
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    process_file(src, out, lit("瑞穂野ケミカル"), restorable=True)
    assert docx.Document(out).paragraphs[0].text == "宛先: 《マスク1》 御中"
    assert last_restore_table()["entries"]["1"]["original"] == "瑞穂野ケミカル"


def test_token_not_rematched(tmp_path):
    """形式ルールが目印の中の番号に一致しても、目印を壊さない"""
    import docx
    d = docx.Document()
    d.add_paragraph("瑞穂野ケミカル 注文 4500012345 担当 鈴木一郎")
    wb = openpyxl.Workbook()
    wb.active["A1"] = "瑞穂野ケミカル 注文 4500012345 担当 鈴木一郎"
    for src, save in ((tmp_path / "in.docx", d.save), (tmp_path / "in.xlsx", wb.save)):
        save(src)
        out = tmp_path / ("out" + src.suffix)
        rules = lit("瑞穂野ケミカル", "鈴木一郎") + [MaskRule(re.compile(r"\d+"), "《番号》")]
        process_file(src, out, rules, restorable=True)
        text = all_text(out)
        table = last_restore_table()
        assert "《マスク《" not in text and "4500012345" not in text
        # 対応表の番号は全部、目印の形のまま出力にある（番号の所だけ別の目印に置き換わっていない）
        for n, e in table["entries"].items():
            if e["kind"] == "マスク":
                assert f"《マスク{n}》" in text, (n, src.suffix)
        assert not re.search(r"《[^《》]*《", text)
        assert {"瑞穂野ケミカル", "鈴木一郎", "4500012345"} <= {e["original"] for e in table["entries"].values()}


def test_existing_brackets_in_document_still_masked(tmp_path):
    """文書にもとからある《…》の中の値は、番号付きでも消える（目印を守る仕組みで素通りさせない）"""
    import docx
    d = docx.Document()
    d.add_paragraph("《山田工業株式会社1》 と 《注1》鈴木一郎")
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    process_file(src, out, lit(COMPANY, PERSON), restorable=True)
    assert not ooxml_leaks(out, [COMPANY, PERSON])


def test_unnumbered_counted_and_warned(tmp_path):
    """埋め込まれた文書の中は番号なしのまま。件数を警告する"""
    import docx
    inner = tmp_path / "inner.docx"
    d = docx.Document()
    d.add_paragraph(f"埋め込み {COMPANY}")
    d.save(inner)
    outer = tmp_path / "in.docx"
    d2 = docx.Document()
    d2.add_paragraph(f"本文 {COMPANY}")
    d2.save(outer)
    rewrite_zip(outer, {
        "[Content_Types].xml": lambda x: x.replace("</Types>", '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/></Types>') if 'Extension="docx"' not in x else x,
        "word/_rels/document.xml.rels": lambda x: x.replace("</Relationships>", '<Relationship Id="rIdEmb1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/package" Target="embeddings/inner.docx"/></Relationships>'),
    })
    with zipfile.ZipFile(outer, "a") as z:
        z.write(inner, "word/embeddings/inner.docx")
    out = tmp_path / "out.docx"
    warnings = process_file(outer, out, lit(COMPANY), restorable=True)
    assert not ooxml_leaks(out, [COMPANY])
    with zipfile.ZipFile(out) as z:
        emb = [n for n in z.namelist() if n.startswith("word/embeddings/")]
        assert emb, "埋め込みが残っていない（テストの前提）"
        (tmp_path / "emb.docx").write_bytes(z.read(emb[0]))
    assert "《マスク》" in all_text(tmp_path / "emb.docx")
    assert not TOKEN.search(all_text(tmp_path / "emb.docx"))
    assert "《マスク1》" in all_text(out)
    assert any("埋め込" in w and "番号" in w for w in warnings), warnings


def test_plain_label_in_output_counted(tmp_path):
    """番号なしの目印が出力に残ったら、件数を対応表と警告に出す"""
    import docx
    d = docx.Document()
    d.add_paragraph(f"本文 {COMPANY} 既にある《マスク》")
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    d.save(src)
    warnings = process_file(src, out, lit(COMPANY), restorable=True)
    assert last_restore_table()["unnumbered"] == 1
    assert any("番号を付けられなかった" in w and "1" in w for w in warnings)


def test_xlsx_cells_recorded(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "瑞穂野_台帳"
    ws["A1"] = "瑞穂野ケミカル"
    ws["B1"] = "=A1"
    ws["C1"] = 4500012345
    ws["D1"] = 1234567
    ws["D1"].number_format = "000-0000"
    ws["E1"] = 42
    ws["A3"] = "末尾"
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    rewrite_zip(src, {"xl/worksheets/sheet1.xml": lambda x: re.sub(
        r'<c r="B1"([^>]*)><f>A1</f><v\s*/?>(?:</v>)?', '<c r="B1" t="str"><f>A1</f><v>瑞穂野ケミカル</v>', x)})
    process_file(src, out, lit("瑞穂野ケミカル", "瑞穂野", "4500012345", "123-4567"), restorable=True)
    table = last_restore_table()
    w = openpyxl.load_workbook(out).active
    cells = {c["cell"]: c for c in table["cells"]}
    assert set(cells) == {"B1", "C1", "D1"}
    assert cells["B1"]["kind"] == "formula" and cells["B1"]["text"] == w["B1"].value
    assert cells["C1"]["kind"] == "number" and "formatted" not in cells["C1"]
    assert cells["D1"]["kind"] == "number" and cells["D1"]["formatted"] is True
    assert all(c["original_sheet"] == "瑞穂野_台帳" and c["sheet"] == w.title for c in cells.values())
    assert TOKEN.search(w.title)
    assert table["sheets"][w.title] == {"rows": 3, "cols": 5}
    assert w["E1"].value == 42


@pytest.mark.parametrize("make,ext", [(make_pdf, ".pdf"), (make_pptx, ".pptx")])
def test_not_for_other_formats(tmp_path, rules, make, ext):
    src = make(tmp_path / ("in" + ext), SEC)
    out = tmp_path / ("out" + ext)
    warnings = process_file(src, out, rules, restorable=True)
    assert last_restore_table() is None
    assert any("元に戻せません" in w for w in warnings)
    if ext == ".pptx":
        assert not TOKEN.search(all_text(out))


def test_text_file_not_numbered(tmp_path):
    src, out = tmp_path / "in.txt", tmp_path / "out.txt"
    src.write_text(f"納入先 {COMPANY}", encoding="utf-8")
    warnings = process_file(src, out, lit(COMPANY), restorable=True)
    assert out.read_text(encoding="utf-8") == "納入先 《マスク》"
    assert last_restore_table() is None and any("元に戻せません" in w for w in warnings)


def test_table_cleared_by_next_run(tmp_path, rules):
    src = make_docx(tmp_path / "in.docx", SEC)
    process_file(src, tmp_path / "a.docx", rules, restorable=True)
    assert last_restore_table()
    process_file(src, tmp_path / "b.docx", rules)
    assert last_restore_table() is None
