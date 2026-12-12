"""Word・Excel・PowerPoint に埋め込んだ別ファイル（Word に貼った Excel 表など）。

- 中身: Office文書は中までマスクする。それ以外（古い形式のOLE等）は空にして警告
- 表示用の画像: 中身と同じ内容（表の文字等）が写っているので、自動で黒塗りする
- Excel: 保存時に埋め込みが消える（欠落）。黙って消さず警告する
"""
import posixpath
import zipfile

import pytest

from builders import make_docx, make_pptx, make_xlsx
from leak_check import ooxml_leaks
from mask_tool import process_file
from test_vector_images import make_emf

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = R_NS + "/package"
OLE = R_NS + "/oleObject"
IMG = R_NS + "/image"
CTYPES = {"xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
          "bin": "application/vnd.openxmlformats-officedocument.oleObject"}
EMPTY_RELS = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>')

WORD_OBJECT = (
    '<w:p><w:r><w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
    'w:dxaOrig="2000" w:dyaOrig="1000">'
    '<v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:100pt;height:50pt" o:ole="">'
    '<v:imagedata r:id="rIdPrev1" o:title=""/></v:shape>'
    '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Content" '
    'ObjectID="_1" r:id="rIdEmb1"/></w:object></w:r></w:p>')

PPT_OBJECT = (
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Object 1"/><p:cNvGraphicFramePr/><p:nvPr/>'
    '</p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/></p:xfrm>'
    '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
    '<p:oleObj name="Worksheet" r:id="rIdEmb1" progId="Excel.Sheet.12"><p:embed/>'
    '<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
    '<p:blipFill><a:blip r:embed="rIdPrev1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>'
    '</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>')


def add_object(path, owner, embed_part, embed_bytes, preview_part=None, preview_bytes=None,
               insert=None, rel_type=PKG):
    """owner パートから埋め込み（と表示用画像）を参照させ、本文に表示用の要素を入れる"""
    owner_rels = posixpath.join(posixpath.dirname(owner), "_rels", posixpath.basename(owner) + ".rels")
    with zipfile.ZipFile(path) as z:
        items = {n: z.read(n) for n in z.namelist()}
    rels = items.get(owner_rels, EMPTY_RELS.encode()).decode()
    rel = f'<Relationship Id="rIdEmb1" Type="{rel_type}" Target="{posixpath.relpath(embed_part, posixpath.dirname(owner))}"/>'
    if preview_part:
        rel += f'<Relationship Id="rIdPrev1" Type="{IMG}" Target="{posixpath.relpath(preview_part, posixpath.dirname(owner))}"/>'
        items[preview_part] = preview_bytes
    items[owner_rels] = rels.replace("</Relationships>", rel + "</Relationships>").encode()
    ct = items["[Content_Types].xml"].decode()
    ext = embed_part.rsplit(".", 1)[1]
    ct = ct.replace("</Types>", f'<Override PartName="/{embed_part}" ContentType="{CTYPES[ext]}"/></Types>')
    if preview_part and 'Extension="emf"' not in ct:
        ct = ct.replace("</Types>", '<Default Extension="emf" ContentType="image/x-emf"/></Types>')
    items["[Content_Types].xml"] = ct.encode()
    items[embed_part] = embed_bytes
    if insert:
        where, xml = insert
        doc = items[owner].decode()
        assert where in doc
        items[owner] = doc.replace(where, where + xml, 1).encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items.items():
            z.writestr(n, d)


def _parts(path, prefix):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist() if n.startswith(prefix)}


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def _inner(tmp_path, maker, ext, secret_map):
    return maker(tmp_path / f"inner.{ext}", secret_map).read_bytes()


def test_docx_embedded_xlsx_masked_and_preview_blackened(tmp_path, secrets, rules, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    add_object(src, "word/document.xml", "word/embeddings/Microsoft_Excel_Worksheet.xlsx",
               _inner(tmp_path, make_xlsx, "xlsx", secret_map),
               "word/media/image90.emf", make_emf(secrets[0]), insert=("<w:body>", WORD_OBJECT))
    assert ooxml_leaks(src, secrets)  # 前提: 中身にも表示用画像にも値がある
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, rules)
    emb = _parts(out, "word/embeddings/")
    assert list(emb) == ["word/embeddings/Microsoft_Excel_Worksheet.xlsx"]  # 消さずに中をマスク
    import io
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(emb["word/embeddings/Microsoft_Excel_Worksheet.xlsx"]))
    assert any("《マスク》" in str(c.value) for ws in wb for row in ws.iter_rows() for c in row if c.value)
    assert ooxml_leaks(out, secrets) == {}  # 表示用画像（EMF）の文字も消えている
    assert any("表示用の画像" in w for w in warnings)
    from docx import Document
    Document(str(out))


def test_docx_unknown_embedding_emptied_with_warning(tmp_path, secrets, rules, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    add_object(src, "word/document.xml", "word/embeddings/oleObject1.bin",
               ("OLE " + secrets[0]).encode("utf-16-le"),
               "word/media/image90.emf", make_emf(secrets[0]), insert=("<w:body>", WORD_OBJECT), rel_type=OLE)
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, rules)
    assert _parts(out, "word/embeddings/") == {"word/embeddings/oleObject1.bin": b""}
    assert ooxml_leaks(out, secrets) == {}
    assert any("oleObject1.bin" in w for w in warnings)


def test_pptx_ole_preview_blackened(tmp_path, secrets, rules, secret_map):
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    add_object(src, "ppt/slides/slide1.xml", "ppt/embeddings/Microsoft_Excel_Worksheet9.xlsx",
               _inner(tmp_path, make_xlsx, "xlsx", secret_map),
               "ppt/media/image90.emf", make_emf(secrets[0]), insert=("<p:grpSpPr/>", PPT_OBJECT))
    out = tmp_path / "out.pptx"
    process_file(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    from pptx import Presentation
    Presentation(str(out))


def test_chart_data_is_not_treated_as_ole_preview(tmp_path, rules, secret_map):
    """グラフの元データ（埋め込みExcel）は表示用画像を持たない。画像を巻き込んで塗らない"""
    src = make_pptx(tmp_path / "in.pptx", secret_map)
    before = _parts(src, "ppt/media/")
    out = tmp_path / "out.pptx"
    process_file(src, out, rules)
    assert _parts(out, "ppt/media/").keys() == before.keys()
    import io
    from PIL import Image
    for name, data in _parts(out, "ppt/media/").items():
        if name.endswith(".png"):
            assert Image.open(io.BytesIO(data)).convert("RGB").getextrema() != ((0, 0), (0, 0), (0, 0))


def test_xlsx_embedded_dropped_with_warning(tmp_path, secrets, rules, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    add_object(src, "xl/worksheets/sheet1.xml", "xl/embeddings/Microsoft_Word_Document.docx",
               _inner(tmp_path, make_docx, "docx", secret_map))
    out = tmp_path / "out.xlsx"
    warnings = process_file(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}
    left = _parts(out, "xl/embeddings/")
    assert left or any("埋め込" in w and "Microsoft_Word_Document.docx" in w for w in warnings)
