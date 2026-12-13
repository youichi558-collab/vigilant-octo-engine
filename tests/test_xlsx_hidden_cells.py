"""Excel の非表示のシート（再表示できない veryHidden も）・非表示の行と列・表示形式 ;;; で
見えなくしたセル（73周目）。

中の値もマスクの対象だが、画面で見えないので、見て確認する人はマスクする値を入力し忘れる。
シートや行を消すと数式が壊れるので消さず、どこにあるかを知らせる。
"""
import openpyxl

from app import build_literal_rules
from mask_tool import process_file

RULES = build_literal_rules([("unrelated", "《マスク》")])


def test_hidden_places_warned(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "一覧"
    ws["A1"] = "見える"
    ws["A5"] = "旧客先"
    ws.row_dimensions[5].hidden = True
    ws["D1"] = "単価"
    ws.column_dimensions["D"].hidden = True
    ws["B2"] = "SECRETCO"
    ws["B2"].number_format = ";;;"
    h = wb.create_sheet("作業用")
    h["A1"] = "x"
    h.sheet_state = "veryHidden"
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    warnings = process_file(src, out, RULES)
    msg = " ".join(w for w in warnings if "見えない" in w)
    assert "作業用" in msg and "一覧" in msg, warnings
    assert "行 5" in msg and "列 D" in msg and "B2" in msg, msg
    w2 = openpyxl.load_workbook(out)
    assert w2["作業用"].sheet_state == "veryHidden" and w2["一覧"]["B2"].value == "SECRETCO"


def test_nothing_hidden_no_warning(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "x"
    wb.active.row_dimensions[3].hidden = True  # 空の行を隠しただけなら知らせない
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    assert not any("見えない" in w for w in process_file(src, out, RULES))


def test_same_color_text_warned(tmp_path):
    # 白い文字（塗りなし）・塗りと同じ色の文字は画面に見えない（75周目）
    from openpyxl.styles import Font, PatternFill
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "見える"
    ws["C3"] = "SECRETCO"
    ws["C3"].font = Font(color="FFFFFFFF")
    ws["D4"] = "旧単価"
    ws["D4"].font = Font(color="FF336699")
    ws["D4"].fill = PatternFill("solid", fgColor="FF336699")
    ws["E5"] = "白地に黒"
    ws["E5"].font = Font(color="FFFFFFFF")
    ws["E5"].fill = PatternFill("solid", fgColor="FF000000")  # 黒地に白い文字は見える
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    msg = " ".join(w for w in process_file(src, out, RULES) if "見えない" in w)
    assert "C3" in msg and "D4" in msg and "E5" not in msg, msg


def test_hidden_sheet_with_only_picture_warned(tmp_path):
    """値の無い非表示のシートに画像だけがある（画像の中の文字は自動ではマスクされない。90周目）"""
    from openpyxl.drawing.image import Image as XLImage
    from PIL import Image
    png = tmp_path / "r.png"
    Image.new("RGB", (20, 10), (200, 0, 0)).save(png)
    wb = openpyxl.Workbook()
    wb.active["A1"] = "見える"
    ws = wb.create_sheet("控え")
    ws.add_image(XLImage(str(png)), "B2")
    ws.sheet_state = "hidden"
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    msg = " ".join(w for w in process_file(src, out, RULES) if "見えない" in w)
    assert "控え" in msg and "画像" in msg, msg
