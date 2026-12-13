"""グラフが持つ値の写し（項目名・系列名の c:v）に入った電話番号等（書式パターン）（110周目）。
全パートの掃除は値そのものしか消さないため、Excel・PowerPoint のグラフに残っていた（Excel はマスク後検査も見ていなかった）。"""
import re
import sys
import zipfile
from pathlib import Path

import openpyxl
from openpyxl.chart import BarChart, Reference
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.util import Inches

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE = "090-8765-4321"


def _xlsx(path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["tel", "n"])
    ws.append([PHONE, 1])
    ws.append(["他", 2])
    chart = BarChart()
    chart.add_data(Reference(ws, min_col=2, min_row=1, max_row=3), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=2, max_row=3))
    ws.add_chart(chart, "D2")
    wb.save(path)
    with zipfile.ZipFile(path) as z:  # Excel が保存するときのように、項目名の写しを付ける
        parts = {n: z.read(n) for n in z.namelist()}
    xml = parts["xl/charts/chart1.xml"].decode("utf-8")
    xml = re.sub(r"<cat><numRef><f>([^<]*)</f></numRef></cat>",
                 lambda m: (f'<cat><strRef><f>{m.group(1)}</f><strCache><ptCount val="2"/><pt idx="0"><v>{PHONE}</v>'
                            '</pt><pt idx="1"><v>他</v></pt></strCache></strRef></cat>'), xml)
    assert PHONE in xml
    parts["xl/charts/chart1.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    return path


def _pptx(path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    data = CategoryChartData()
    data.categories = [PHONE, "他"]
    data.add_series("n", (1, 2))
    slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(5), Inches(3), data)
    prs.save(path)
    return path


def _check(tmp_path, src, ext):
    assert audit_file(f"in.{ext}", src.read_bytes(), [], RULES), "元ファイルの検査で見つかる"
    out = tmp_path / f"out.{ext}"
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [PHONE])
    assert audit_file(f"out.{ext}", out.read_bytes(), [], RULES) == []


def test_excel_chart_cache(tmp_path):
    src = _xlsx(tmp_path / "in.xlsx")
    assert any(h["location"].startswith("グラフの値の写し") for h in audit_file("in.xlsx", src.read_bytes(), [], RULES))
    _check(tmp_path, src, "xlsx")


def test_powerpoint_chart_cache(tmp_path):
    _check(tmp_path, _pptx(tmp_path / "in.pptx"), "pptx")
