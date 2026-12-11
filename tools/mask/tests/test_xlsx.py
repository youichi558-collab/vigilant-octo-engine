"""XLSX: セル以外（メモ・印刷ヘッダー・シート名・数式・図形・プロパティ・画像）も含めて残らないこと"""
import io
import zipfile

import openpyxl
import pytest
from PIL import Image

from builders import make_xlsx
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


@pytest.mark.xfail(strict=True, reason="既知の制約: 一度も計算・保存されていない数式はキャッシュ値が無く、"
                                       "結果の文字列を検出できない（HANDOVER.md §3）")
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
    # 数式自体は "山田"&"工業株式会社" のように分割されているため文字列一致では見つからない
    assert "山田" not in str(formula)
