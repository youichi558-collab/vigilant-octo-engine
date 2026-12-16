"""「元に戻す」機能の、見直しで見つかった不具合（2026-12-16）。どれも、戻したつもりで戻っていない・
知らされない、または止まる、というもの"""
import io
import json
import re
import time
import zipfile

import docx
import openpyxl
import pytest

from app import build_literal_rules
from builders import rewrite_zip
from mask_tool import MaskRule, last_restore_table, process_file
from restore_helpers import all_text, mask, roundtrip
from restore_tool import load_table, restore_file

NAME = "山田工業"


def lit(*values, label="《マスク》"):
    return build_literal_rules([(v, label) for v in values])


def simple(tmp_path, *lines, name="in.docx"):
    d = docx.Document()
    for line in lines:
        d.add_paragraph(line)
    src = tmp_path / name
    d.save(src)
    return src


def test_far_cell_does_not_hang(tmp_path):
    """遠くのセル（XFD1048576）が1つあっても、番号付きのマスクと戻す処理が終わる"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = NAME
    ws["B1"] = 4500012345
    ws["XFD1048576"] = "端"
    src = tmp_path / "in.xlsx"
    wb.save(src)
    start = time.time()
    restored, report, _ = roundtrip(src, lit(NAME, "4500012345"), tmp_path)
    assert time.time() - start < 30
    w = openpyxl.load_workbook(restored).active
    assert w["A1"].value == NAME and w["B1"].value == 4500012345
    assert report["problems"] == []


def test_remasking_numbered_file_does_not_reuse_numbers(tmp_path):
    """番号付きでマスクしたファイルを、もう一度番号付きでマスクする: 前の番号と重ならない"""
    src = simple(tmp_path, f"客先: {NAME} 担当: 鈴木一郎")
    first, _ = mask(src, lit(NAME), tmp_path)
    second_dir = tmp_path / "second"
    second_dir.mkdir()
    again = second_dir / "again.docx"
    again.write_bytes(first.read_bytes())
    out = second_dir / "out.docx"
    warnings = process_file(again, out, lit("鈴木一郎"), restorable=True)
    table2 = last_restore_table()
    text = docx.Document(out).paragraphs[0].text
    m = re.fullmatch(r"客先: 《マスク1》 担当: 《マスク(\d+)》", text)
    assert m and int(m.group(1)) > 1, text   # 前のファイルの番号（《マスク1》・《作成者2》）の続きから
    assert "1" not in table2["entries"] and table2["entries"][m.group(1)]["original"] == "鈴木一郎"
    assert any("既に番号の付いた目印" in w for w in warnings)
    report = restore_file(again, out, load_table(json.dumps(table2).encode()), second_dir / "r.docx")
    assert docx.Document(second_dir / "r.docx").paragraphs[0].text == "客先: 《マスク1》 担当: 鈴木一郎"
    assert any("《マスク1》" in p and "対応表にありません" in p for p in report["problems"])


def test_formula_using_renamed_defined_name_is_not_restored(tmp_path):
    """名前の定義は戻さないので、その名前を使う数式を原本から戻すと #NAME? になる。戻さずに知らせる"""
    from openpyxl.workbook.defined_name import DefinedName
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A2"] = NAME
    ws["B2"] = 100
    wb.defined_names[f"{NAME}_単価"] = DefinedName(f"{NAME}_単価", attr_text="Sheet!$B$2")
    ws["E2"] = f'=IF(A2="{NAME}",{NAME}_単価,0)&A2'
    ws["F2"] = '=A2&""'
    src = tmp_path / "in.xlsx"
    wb.save(src)
    rewrite_zip(src, {"xl/worksheets/sheet1.xml": lambda x: re.sub(
        r'<c r="(E2|F2)"([^>]*?)><f>(.*?)</f><v\s*/?>(?:</v>)?',
        lambda m: f'<c r="{m.group(1)}" t="str"><f>{m.group(3)}</f><v>{"100" + NAME if m.group(1) == "E2" else NAME}</v>', x)})
    restored, report, masked = roundtrip(src, lit(NAME), tmp_path)
    w = openpyxl.load_workbook(restored).active
    assert w["F2"].value == '=A2&""'
    assert not (isinstance(w["E2"].value, str) and w["E2"].value.startswith("=")), w["E2"].value
    assert any("E2" in p and "名前" in p for p in report["problems"]), report["problems"]


def test_altchunk_html_counted_and_reported(tmp_path):
    """取り込んだ別形式（altChunk の HTML）は番号なしのまま。マスクのときに件数を、戻すときに場所を知らせる"""
    src = simple(tmp_path, f"本文 {NAME}")
    rewrite_zip(src, {
        "[Content_Types].xml": lambda x: x.replace("</Types>", '<Default Extension="html" ContentType="text/html"/></Types>'),
        "word/_rels/document.xml.rels": lambda x: x.replace("</Relationships>", '<Relationship Id="rIdAf1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk" Target="afchunk.html"/></Relationships>'),
        "word/document.xml": lambda x: x.replace("<w:sectPr", '<w:altChunk xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rIdAf1"/><w:sectPr', 1),
    }, add={"word/afchunk.html": f"<html><body><p>取り込み {NAME}</p></body></html>"})
    masked, table = mask(src, lit(NAME), tmp_path)
    with zipfile.ZipFile(masked) as z:
        chunk = z.read("word/afchunk.html").decode("utf-8")
    assert NAME not in chunk and "《マスク》" in chunk
    assert table["unnumbered"] >= 1
    out = tmp_path / "r.docx"
    report = restore_file(src, masked, table, out)
    assert any("番号の無い目印" in p and "取り込" in p for p in report["problems"]), report


@pytest.mark.parametrize("form", ["電話番号1", "≪電話番号1≫", "〈電話番号1〉", "<<電話番号1>>"])
def test_bracketless_token_of_any_kind_is_reported(tmp_path, form):
    src = simple(tmp_path, "電話 03-1234-5678 まで")
    rules = [MaskRule(re.compile(r"\d{2}-\d{4}-\d{4}"), "《電話番号》")]

    def edit(path):
        rewrite_zip(path, {"word/document.xml": lambda x: x.replace("《電話番号1》", form.replace("<", "&lt;").replace(">", "&gt;"))})
    restored, report, _ = roundtrip(src, rules, tmp_path, edit)
    assert docx.Document(restored).paragraphs[0].text == f"電話 {form} まで"
    assert any("かっこ" in p and "電話番号1" in p for p in report["problems"]), report


def test_natural_text_like_bare_token_is_not_reported(tmp_path):
    """目印がちゃんと戻った文書にある「電話番号1」のような普通の字は、戻せなかった所に数えない"""
    src = simple(tmp_path, "電話番号1: 03-1234-5678", "電話番号1 は代表です")
    rules = [MaskRule(re.compile(r"\d{2}-\d{4}-\d{4}"), "《電話番号》")]
    restored, report, _ = roundtrip(src, rules, tmp_path)
    assert docx.Document(restored).paragraphs[0].text == "電話番号1: 03-1234-5678"
    assert report["problems"] == []


def test_truncated_sheet_name_is_reported(tmp_path):
    """シート名は31文字まで。番号を足して切れた分は戻らないので、元の名前と一緒に知らせる"""
    title = "山田_" + "あ" * 25 + "台帳"
    assert len(title) == 30
    wb = openpyxl.Workbook()
    wb.active.title = title
    wb.active["A1"] = "x"
    src = tmp_path / "in.xlsx"
    wb.save(src)
    restored, report, masked = roundtrip(src, lit("山田"), tmp_path)
    got = openpyxl.load_workbook(restored).sheetnames[0]
    if got != title:
        assert any("シート名" in p and title in p for p in report["problems"]), report["problems"]


@pytest.mark.parametrize("patch", [{"cells": 5}, {"sheets": {"Sheet": [1, 2]}}, {"cells": [{"sheet": 1}]},
                                   {"sheets": {"Sheet": {"rows": "x"}}}, {"entries": {"1": {"original": 3}}}])
def test_hand_edited_table_does_not_crash(tmp_path, patch):
    wb = openpyxl.Workbook()
    wb.active["A1"] = NAME
    wb.active["B1"] = 4500012345
    src = tmp_path / "in.xlsx"
    wb.save(src)
    masked, table = mask(src, lit(NAME, "4500012345"), tmp_path)
    raw = json.loads(json.dumps(table))
    raw.update(patch)
    try:
        t = load_table(json.dumps(raw).encode())
    except ValueError:
        return
    report = restore_file(src, masked, t, tmp_path / "r.xlsx")
    assert openpyxl.load_workbook(tmp_path / "r.xlsx").active["A1"].value == NAME
    assert isinstance(report["problems"], list)


def test_label_ending_in_digit_is_left_unnumbered(tmp_path):
    """目印の名前が数字で終わる（《会社1》）と番号と区別できない。番号を付けずに件数を知らせる"""
    src = simple(tmp_path, f"客先 {NAME}")
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, lit(NAME, label="《会社1》"), restorable=True)
    assert docx.Document(out).paragraphs[0].text == "客先 《会社1》"
    assert last_restore_table()["unnumbered"] == 1
    assert any("番号を付けられなかった" in w for w in warnings)


def test_restore_route_leaves_no_temp_files(tmp_path, monkeypatch):
    """/restore は、原本・戻したファイル（元の値が入っている）を一時フォルダーに残さない"""
    import tempfile
    from app import app
    made = []
    real = tempfile.mkdtemp
    monkeypatch.setattr(tempfile, "mkdtemp", lambda *a, **k: made.append(real(*a, **k)) or made[-1])
    src = simple(tmp_path, f"客先 {NAME}")
    masked, table = mask(src, lit(NAME), tmp_path)
    made.clear()
    c = app.test_client()
    r = c.post("/restore", data={"original": (io.BytesIO(src.read_bytes()), "a.docx"),
                                 "edited": (io.BytesIO(masked.read_bytes()), "b.docx"),
                                 "table": (io.BytesIO(json.dumps(table).encode()), "t.json")},
               content_type="multipart/form-data")
    assert r.status_code == 200 and len(r.data) > 1000
    import os
    assert made and not any(os.path.exists(d) for d in made)
