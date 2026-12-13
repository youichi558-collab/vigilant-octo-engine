"""文書に貼った SVG の中の、文字参照（&#37428;）・Base64 の埋め込み（data:）で書いた値と、
作ったソフトが書く保存場所（inkscape:export-filename="C:\\Users\\<ユーザー名>\\…"）。残っていた（93周目）。"""
import base64
import zipfile

import pytest

from builders import make_pptx, put_media
from leak_check import ooxml_leaks
from mask_tool import audit_file, process_file
from test_vector_image_text import RULES, SECRETS, VALUE, _docx_with_picture

SVG = '<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="10" height="10">{}</svg>'
CASES = {
    "char_ref": "<text>" + "".join(f"&#{ord(c)};" for c in VALUE) + "</text>",
    "data_uri": f'<image xlink:href="data:text/plain;base64,{base64.b64encode(VALUE.encode()).decode()}"/>',
    "comment": f"<!-- 作成 {VALUE} --><rect width='10' height='10'/>",
    "title": f"<title>{VALUE}</title><rect width='10' height='10'/>",
}


@pytest.mark.parametrize("suffix", [".docx", ".pptx"])
@pytest.mark.parametrize("case", CASES)
def test_svg_values_masked(tmp_path, suffix, case):
    src, out = tmp_path / f"in{suffix}", tmp_path / f"out{suffix}"
    {".docx": _docx_with_picture, ".pptx": make_pptx}[suffix](src, SECRETS)
    put_media(src, "image1.svg", SVG.format(CASES[case]).encode(), "image/svg+xml")
    assert ooxml_leaks(src, [VALUE])
    process_file(src, out, RULES)
    assert not ooxml_leaks(out, [VALUE])
    assert not audit_file(out.name, out.read_bytes(), [VALUE])


def test_svg_saved_location_removed(tmp_path):
    src, out = tmp_path / "in.docx", tmp_path / "out.docx"
    _docx_with_picture(src, SECRETS)
    svg = ('<svg xmlns="http://www.w3.org/2000/svg" xmlns:inkscape="http://www.inkscape.org/namespaces/inkscape" '
           'inkscape:export-filename="C:\\Users\\yamada\\Desktop\\logo.png" width="10" height="10">'
           '<rect width="10" height="10"/></svg>')
    put_media(src, "image1.svg", svg.encode(), "image/svg+xml")
    warnings = process_file(src, out, RULES)
    z = zipfile.ZipFile(out)
    data = z.read(next(n for n in z.namelist() if n.endswith(".svg"))).decode()
    assert "yamada" not in data and 'export-filename="logo.png"' in data, data
    assert any("保存場所" in w for w in warnings), warnings
