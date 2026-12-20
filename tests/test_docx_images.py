"""Word(DOCX)に貼った画像（ロゴ・写真）: 画面で選んだものを黒塗りする。
Office 365 は SVG を貼ると「SVG本体＋PNGの代替画像」の2つを持つ。片方だけ塗ると
新しい Word では残った方が表示されるので、選んだ方の相方も塗る。"""
import io
import re
import zipfile

import pytest
from docx import Document
from PIL import Image

from builders import png_bytes, rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import extract_xlsx_images, process_file

SVG_NS = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"


def make_docx_with_images(path, secrets, header_image=True):
    doc = Document()
    doc.add_paragraph(f"{secrets[0]} 御中")
    doc.add_paragraph().add_run().add_picture(io.BytesIO(png_bytes((40, 20), (200, 30, 30))))
    if header_image:
        doc.sections[0].header.paragraphs[0].add_run().add_picture(io.BytesIO(png_bytes((30, 10), (30, 30, 200))))
    doc.save(path)
    # 代替テキスト（画面に出ないが、読み上げ・プロパティで見える）に社名を入れる
    rewrite_zip(path, {"word/document.xml": lambda x: x.replace('descr=""', f'descr="{secrets[0]} ロゴ"', 1)
                       if 'descr=""' in x else re.sub(r'(<wp:docPr [^>]*?)(/?>)', rf'\1 descr="{secrets[0]} ロゴ"\2', x, count=1)})
    return path


def _media(path):
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist() if n.startswith("word/media/")}


def _is_black(data):
    im = Image.open(io.BytesIO(data)).convert("RGB")
    return im.getextrema() == ((0, 0), (0, 0), (0, 0))


def test_docx_images_listed(tmp_path, secrets):
    src = make_docx_with_images(tmp_path / "in.docx", secrets)
    images = extract_xlsx_images(io.BytesIO(src.read_bytes()))
    parts = sorted(i["part"] for i in images)
    assert len(parts) == 2 and all(p.startswith("word/media/") for p in parts)
    assert all(i["maskable"] and i["thumbnail"] for i in images)


def test_selected_docx_image_blackened(tmp_path, secrets, rules):
    src = make_docx_with_images(tmp_path / "in.docx", secrets)
    media = _media(src)
    target = next(n for n, d in media.items() if Image.open(io.BytesIO(d)).size == (40, 20))
    out = tmp_path / "out.docx"
    process_file(src, out, rules, image_parts=[target])
    after = _media(out)
    assert _is_black(after[target])
    assert Image.open(io.BytesIO(after[target])).size == (40, 20)  # 配置が崩れないよう寸法は保つ
    others = [n for n in after if n != target]
    assert others and not any(_is_black(after[n]) for n in others)  # 選んでいない画像はそのまま
    assert ooxml_leaks(out, secrets) == {}  # 代替テキストの社名も消える
    Document(str(out))  # 壊れていない


def test_header_image_blackened(tmp_path, secrets, rules):
    src = make_docx_with_images(tmp_path / "in.docx", secrets)
    media = _media(src)
    target = next(n for n, d in media.items() if Image.open(io.BytesIO(d)).size == (30, 10))
    out = tmp_path / "out.docx"
    process_file(src, out, rules, image_parts=[target])
    assert _is_black(_media(out)[target])


def _add_svg_pair(path, secret):
    """1枚目の画像に SVG 本体を付ける（Office 365 が SVG を貼ったときと同じ形）"""
    svg = (f'<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20" viewBox="0 0 40 20">'
           f'<text x="0" y="15">{secret}</text></svg>')
    with zipfile.ZipFile(path) as z:
        doc_xml = z.read("word/document.xml").decode()
    first_rid = re.search(r'<a:blip r:embed="(rId\d+)"', doc_xml).group(1)
    ext = (f'<a:extLst><a:ext uri="{{96DAC541-7B7A-43D3-8B79-37D633B846F1}}">'
           f'<asvg:svgBlip xmlns:asvg="{SVG_NS}" r:embed="rIdSvg1"/></a:ext></a:extLst>')
    rewrite_zip(path, {
        "word/document.xml": lambda x: x.replace(f'<a:blip r:embed="{first_rid}"/>', f'<a:blip r:embed="{first_rid}">{ext}</a:blip>', 1),
        "word/_rels/document.xml.rels": lambda x: x.replace(
            "</Relationships>",
            '<Relationship Id="rIdSvg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
            'Target="media/logo.svg"/></Relationships>'),
        "[Content_Types].xml": lambda x: x.replace(
            "</Types>", '<Default Extension="svg" ContentType="image/svg+xml"/></Types>'),
    }, add={"word/media/logo.svg": svg})
    with zipfile.ZipFile(path) as z:
        rels = z.read("word/_rels/document.xml.rels").decode()
    png = re.search(rf'Id="{first_rid}"[^>]*Target="([^"]+)"', rels) or re.search(rf'Target="([^"]+)"[^>]*Id="{first_rid}"', rels)
    return "word/" + png.group(1)


@pytest.mark.parametrize("pick", ["png", "svg"])
def test_svg_and_png_fallback_blackened_together(tmp_path, secrets, rules, pick):
    src = make_docx_with_images(tmp_path / "in.docx", secrets, header_image=False)
    png_part = _add_svg_pair(src, secrets[3])
    assert png_part in _media(src)
    images = {i["part"]: i for i in extract_xlsx_images(io.BytesIO(src.read_bytes()))}
    assert images["word/media/logo.svg"]["maskable"]  # SVG も選べる
    out = tmp_path / "out.docx"
    process_file(src, out, rules, image_parts=[png_part if pick == "png" else "word/media/logo.svg"])
    after = _media(out)
    assert _is_black(after[png_part])
    svg = after["word/media/logo.svg"].decode()
    assert "<text" not in svg and 'fill="#000000"' in svg and 'viewBox="0 0 40 20"' in svg
    assert ooxml_leaks(out, secrets) == {}


def test_app_docx_images(tmp_path, secrets):
    import base64
    import json
    from app import app
    app.config["TESTING"] = True
    client = app.test_client()
    src = make_docx_with_images(tmp_path / "in.docx", secrets)
    resp = client.post("/extract_images", data={"file": (io.BytesIO(src.read_bytes()), "in.docx")},
                       content_type="multipart/form-data")
    parts = [i["part"] for i in resp.get_json()["images"]]
    assert len(parts) == 2
    resp = client.post("/process", data={"file": (io.BytesIO(src.read_bytes()), "in.docx"),
                                         "img_part": parts, "literal_values": secrets[0]},
                       content_type="multipart/form-data")
    assert resp.status_code == 200, resp.get_data(as_text=True)
    out = tmp_path / "out.docx"
    out.write_bytes(resp.data)
    assert all(_is_black(d) for d in _media(out).values())
    assert json.loads(base64.b64decode(resp.headers["X-Mask-Audit"]).decode()) == []
