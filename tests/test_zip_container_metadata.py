"""Office ファイル（ZIP）そのものの注釈（全体・部品ごと）と付加情報（extra）。
文字を自由に入れられ、PowerPoint は元の ZIP の情報を引き継いで書き直すので残っていた（99周目）。
部品の中身だけで ZIP を作り直す（中の ZIP＝埋め込んだ Office 文書も）。"""
import io
import zipfile

import pytest

from builders import make_pptx, make_xlsx
from leak_check import ooxml_leaks
from mask_tool import process_file
from test_vector_image_text import RULES, SECRETS, VALUE, _docx_with_picture


def _tag(data: bytes) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.comment = ("archive " + VALUE).encode()
        for info, body in items:
            info.comment = ("entry " + VALUE).encode()
            info.extra = b"\x99\x99" + len(VALUE.encode()).to_bytes(2, "little") + VALUE.encode()
            z.writestr(info, body)
    return buf.getvalue()


@pytest.mark.parametrize("suffix", [".docx", ".xlsx", ".pptx"])
def test_zip_comments_and_extra_removed(tmp_path, suffix):
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    {".docx": _docx_with_picture, ".xlsx": make_xlsx, ".pptx": make_pptx}[suffix](src, SECRETS)
    src.write_bytes(_tag(src.read_bytes()))
    assert ooxml_leaks(src, [VALUE])
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
    assert VALUE.encode() not in out.read_bytes()


def test_nested_zip_comments_removed(tmp_path):
    """埋め込んだ Office 文書（ZIP の中の ZIP）の注釈も"""
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
    from pptx.util import Inches
    pr = Presentation()
    s = pr.slides.add_slide(pr.slide_layouts[6])
    cd = CategoryChartData()
    cd.categories = ["a"]
    cd.add_series("s", (1,))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1), Inches(4), Inches(3), cd)
    src, out = tmp_path / "in.pptx", tmp_path / "out.pptx"
    pr.save(src)
    with zipfile.ZipFile(src) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(src, "w", zipfile.ZIP_DEFLATED) as z:
        for info, body in items:
            z.writestr(info, _tag(body) if info.filename.endswith(".xlsx") else body)
    assert ooxml_leaks(src, [VALUE])
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
