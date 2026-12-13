"""PPTX: スライド以外（ノート・マスター・表・グループ・グラフと元データ・コメント・プロパティ）も含めて残らないこと"""
import io
import zipfile

import pytest
from PIL import Image
from pptx import Presentation

from builders import make_pptx, png_bytes, rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import mask_pptx


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def test_no_leak_anywhere(tmp_path, rules, secrets, secret_map):
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    leaks = ooxml_leaks(src, secrets)
    assert any("embeddings" in k for k in leaks), "前提: グラフの元データ(Excel)にも値が入っている"
    out = tmp_path / "out.pptx"
    mask_pptx(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}


def test_output_opens_and_keeps_structure(tmp_path, rules, secret_map):
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    out = tmp_path / "out.pptx"
    mask_pptx(src, out, rules)
    prs = Presentation(str(out))
    assert len(prs.slides) == 2
    s1 = prs.slides[0]
    assert s1.shapes.title.text == "《マスク》 御中"
    runs = s1.placeholders[1].text_frame.paragraphs[0].runs
    assert [(r.text, bool(r.font.bold)) for r in runs] == [("担当 ", False), ("《マスク》", True), (" 様", False)]
    assert s1.notes_slide.notes_text_frame.text == "《マスク》 の 《マスク》 さんに説明する"
    chart = [sh for sh in prs.slides[1].shapes if sh.has_chart][0].chart
    assert list(chart.plots[0].categories) == ["《マスク》", "他社"]
    pictures = [sh for sh in prs.slides[1].shapes if sh.shape_type == 13]
    assert len(pictures) == 1


def test_selected_image_blackened(tmp_path, rules, secret_map):
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    with zipfile.ZipFile(src) as z:
        media = [n for n in z.namelist() if n.startswith("ppt/media/")]
    assert media
    out = tmp_path / "out.pptx"
    mask_pptx(src, out, rules, image_parts=media)
    with zipfile.ZipFile(out) as z:
        for part in media:
            im = Image.open(io.BytesIO(z.read(part))).convert("RGB")
            assert im.getcolors() == [(im.width * im.height, (0, 0, 0))]


def test_thumbnail_blackened(tmp_path, rules, secret_map):
    """ファイル一覧のプレビュー画像（1枚目を描いたもの）は中身がそのまま写るので塗る"""
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    out = tmp_path / "out.pptx"
    mask_pptx(src, out, rules)
    with zipfile.ZipFile(out) as z:
        im = Image.open(io.BytesIO(z.read("docProps/thumbnail.jpeg"))).convert("RGB")
    colors = im.getcolors(1 << 20)
    assert max(rgb for _, rgb in colors) <= (8, 8, 8)  # JPEGの誤差を許して黒一色


def test_unknown_embedding_emptied_with_warning(tmp_path, rules, secret_map):
    """Office文書以外の埋め込みオブジェクトは中身をマスクできないので空にして知らせる"""
    from mask_tool import collected_warnings, process_file
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    rewrite_zip(src, {}, add={"ppt/embeddings/oleObject1.bin": "山田工業株式会社 OLE"})
    out = tmp_path / "out.pptx"
    warnings = process_file(src, out, rules)
    assert any("埋め込み" in w for w in warnings)
    with zipfile.ZipFile(out) as z:
        assert z.read("ppt/embeddings/oleObject1.bin") == b""


def test_audit_locations(tmp_path, secrets, secret_map):
    from mask_tool import audit_file
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    flagged = audit_file("in.pptx", src.read_bytes(), literal_texts=secrets)
    locations = " ".join(f["location"] for f in flagged)
    for expected in ("スライド1", "スライド2", "ノート1", "コメント", "文書プロパティ", "埋め込み"):
        assert expected in locations, expected


def test_candidates_include_notes_and_chart(tmp_path, secret_map):
    from mask_tool import extract_pptx_text
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    text = extract_pptx_text(str(src))
    assert "さんに説明する" in text  # ノート
    assert "実績" in text  # グラフ


def test_docx_thumbnail_blackened(tmp_path, rules, secret_map):
    """DOCX/XLSXのプレビュー画像も同じ扱い"""
    from builders import make_docx
    from mask_tool import mask_docx
    src = make_docx(tmp_path / "in.docx", secret_map)
    with zipfile.ZipFile(src) as z:
        assert "docProps/thumbnail.jpeg" in z.namelist()
    out = tmp_path / "out.docx"
    mask_docx(src, out, rules)
    with zipfile.ZipFile(out) as z:
        im = Image.open(io.BytesIO(z.read("docProps/thumbnail.jpeg"))).convert("RGB")
    assert max(rgb for _, rgb in im.getcolors(1 << 20)) <= (8, 8, 8)


def test_video_audio_warned(tmp_path, rules, secret_map):
    """動画・音声は中身を扱えないので、残っていることを警告で知らせる"""
    from mask_tool import process_file
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    rewrite_zip(src, {}, add={"ppt/media/media1.mp4": "dummy"})
    warnings = process_file(src, tmp_path / "out.pptx", rules)
    assert any("media1.mp4" in w for w in warnings)


def test_chart_sheet_reference_quoted_after_rename(tmp_path):
    """グラフが参照する埋め込みExcelのシート名を置き換えても、参照に引用符が付く（データの編集で壊れない）"""
    import html
    import re
    import zipfile
    from mask_tool import _quote_masked_sheet_refs
    p = tmp_path / "x.pptx"
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("ppt/charts/chart1.xml",
                   "<c:chartSpace xmlns:c='c'><c:f>《マスク》_台帳!$A$1:$A$2</c:f>"
                   "<c:f>'既に'!$B$1</c:f></c:chartSpace>")
    _quote_masked_sheet_refs(p)
    x = html.unescape(zipfile.ZipFile(p).read("ppt/charts/chart1.xml").decode())
    assert re.findall(r"<c:f>([^<]*)</c:f>", x) == ["'《マスク》_台帳'!$A$1:$A$2", "'既に'!$B$1"]
