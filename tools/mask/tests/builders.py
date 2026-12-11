"""テスト用の入力ファイルを作る。各形式の「見えない場所」にも機密値を入れる。"""
import io
import re
import zipfile
from pathlib import Path


def rewrite_zip(path: Path, edits: dict, add: dict | None = None):
    """ZIP内パートを書き換える。edits: {パート名: 関数(str)->str}、add: {パート名: str}"""
    with zipfile.ZipFile(path) as z:
        items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in items:
            if name in edits:
                data = edits[name](data.decode("utf-8")).encode("utf-8")
            z.writestr(name, data)
        for name, text in (add or {}).items():
            z.writestr(name, text.encode("utf-8"))


def png_bytes(size=(40, 20), color=(200, 30, 30)) -> bytes:
    from PIL import Image
    buf = io.BytesIO()
    Image.new("RGB", size, color).save(buf, format="PNG")
    return buf.getvalue()


# ---------- DOCX ----------

TEXTBOX_XML = (
    '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
    'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
    'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
    'xmlns:v="urn:schemas-microsoft-com:vml">'
    '<w:pict><v:shape><v:textbox><w:txbxContent>'
    '<w:p><w:r><w:t>表題欄 {text}</w:t></w:r></w:p>'
    '</w:txbxContent></v:textbox></v:shape></w:pict></w:r>'
)


def make_docx(path: Path, secrets: dict) -> Path:
    """secrets: company/person/phone/equip"""
    from docx import Document
    from docx.oxml import parse_xml

    c, p, t, e = secrets["company"], secrets["person"], secrets["phone"], secrets["equip"]
    doc = Document()
    doc.add_paragraph(f"納入先: {c} 御中")
    # 1つの値が複数のrunに分割されている（書式の切れ目・入力履歴でよく起きる）
    para = doc.add_paragraph("担当: ")
    para.add_run(p[:1]).bold = True
    para.add_run(p[1:])
    para.add_run(" 様")

    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = "電話"
    table.cell(0, 1).text = t
    nested = table.cell(1, 1).add_table(rows=1, cols=1)
    nested.cell(0, 0).text = f"設備番号 {e}"

    section = doc.sections[0]
    section.header.paragraphs[0].text = f"{c} 社外秘"
    section.footer.paragraphs[0].text = f"作成 {p}"
    section.different_first_page_header_footer = True
    section.first_page_header.paragraphs[0].text = f"表紙 {c}"

    doc.add_paragraph().paragraphs if False else None
    textbox_para = doc.add_paragraph()
    textbox_para._p.append(parse_xml(TEXTBOX_XML.format(text=e)))

    cp = doc.core_properties
    cp.author = p
    cp.last_modified_by = p
    cp.title = f"{c} 取扱説明書"
    cp.subject = e
    cp.keywords = c
    cp.comments = f"{p} 作成"
    cp.category = c
    doc.save(str(path))

    # 会社名・管理者名は python-docx では書けないため app.xml に直接入れる
    def app_xml(xml):
        return xml.replace("</Properties>", f"<Company>{c}</Company><Manager>{p}</Manager></Properties>")
    with zipfile.ZipFile(path) as z:
        has_app = "docProps/app.xml" in z.namelist()
    if has_app:
        rewrite_zip(path, {"docProps/app.xml": app_xml})
    return path


# ---------- XLSX ----------

SHAPE_XML = (
    # openpyxl は描画パートを既定名前空間(接頭辞なし)で書くため、それに合わせる
    '<twoCellAnchor><from><col>5</col><colOff>0</colOff><row>5</row><rowOff>0</rowOff></from>'
    '<to><col>8</col><colOff>0</colOff><row>8</row><rowOff>0</rowOff></to>'
    '<sp macro="" textlink=""><nvSpPr><cNvPr id="99" name="TextBox 1"/><cNvSpPr txBox="1"/></nvSpPr>'
    '<spPr><a:xfrm xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm></spPr>'
    '<txBody><a:bodyPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'
    '<a:p xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:r><a:t>注記 {text}</a:t></a:r></a:p></txBody></sp>'
    '<clientData/></twoCellAnchor>'
)


def make_xlsx(path: Path, secrets: dict, with_image: bool = True, cached_formula: bool = True) -> Path:
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.drawing.image import Image as XLImage

    c, p, t, e = secrets["company"], secrets["person"], secrets["phone"], secrets["equip"]
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{c[:4]}_台帳"
    ws["A1"] = "納入先"
    ws["B1"] = c
    ws["A2"] = "担当"
    ws["B2"] = f"{p} 様"
    ws["A3"] = "電話"
    ws["B3"] = t
    ws["A4"] = "設備"
    ws["B4"] = e
    ws["C1"] = "確認"
    ws["C1"].comment = Comment(f"{p} 確認済み", "author")
    # 数式セル: 画面に出るのは計算結果（キャッシュ値）
    ws["D1"] = '="' + c[:2] + '"&"' + c[2:] + '"'
    ws.oddHeader.center.text = f"{c} 社外秘"
    ws.oddFooter.right.text = f"担当 {p}"
    ws2 = wb.create_sheet("一覧")
    ws2["A1"] = f"{c} / {e}"
    if with_image:
        img = XLImage(io.BytesIO(png_bytes()))
        img.anchor = "E1"
        ws.add_image(img)
    wb.properties.creator = p
    wb.properties.lastModifiedBy = p
    wb.properties.title = f"{c} 設備台帳"
    wb.properties.keywords = e
    wb.save(str(path))

    edits = {}
    if cached_formula:
        # openpyxl は計算しないので、Excelで保存したときと同じくキャッシュ値を書き込む
        def add_cache(xml):
            return re.sub(r'<c r="D1"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?',
                          lambda m: f'<c r="D1" t="str"><f>{m.group(2)}</f><v>{c}</v>', xml)
        edits["xl/worksheets/sheet1.xml"] = add_cache
    if with_image:
        # 図形（テキストボックス）を画像と同じ描画パートに追加する
        edits["xl/drawings/drawing1.xml"] = lambda xml: xml.replace(
            "</wsDr>", SHAPE_XML.format(text=e) + "</wsDr>")
    edits["docProps/app.xml"] = lambda xml: xml.replace(
        "</Properties>", f"<Company>{c}</Company><Manager>{p}</Manager></Properties>")
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
    rewrite_zip(path, {k: v for k, v in edits.items() if k in names})
    return path


# ---------- PDF ----------

def make_pdf(path: Path, secrets: dict, with_image: bool = True) -> Path:
    import fitz
    c, p, t, e = secrets["company"], secrets["person"], secrets["phone"], secrets["equip"]
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), f"納入先: {c} 御中", fontname="japan", fontsize=11)
    page.insert_text((72, 100), f"担当: {p} 様", fontname="japan", fontsize=11)
    page.insert_text((72, 128), f"TEL {t}", fontname="helv", fontsize=11)
    page.insert_text((72, 156), f"No. {e}", fontname="helv", fontsize=11)
    if with_image:
        page.insert_image(fitz.Rect(300, 60, 380, 100), stream=png_bytes())
    page2 = doc.new_page()
    page2.insert_text((72, 72), f"{c} / {e}", fontname="japan", fontsize=11)
    doc.set_metadata({"title": f"{c} 取扱説明書", "author": p, "subject": e,
                      "keywords": c, "creator": p, "producer": "test"})
    doc.save(str(path))
    doc.close()
    return path


CUSTOM_PROPS_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
    '<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="2" name="客先">'
    '<vt:lpwstr>{text}</vt:lpwstr></property></Properties>'
)


def add_custom_props(path: Path, text: str):
    """ユーザー設定の文書プロパティ（docProps/custom.xml）を追加する"""
    rewrite_zip(
        path,
        {
            "_rels/.rels": lambda x: x.replace(
                "</Relationships>",
                '<Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties" Target="docProps/custom.xml"/></Relationships>'),
            "[Content_Types].xml": lambda x: x.replace(
                "</Types>",
                '<Override PartName="/docProps/custom.xml" ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/></Types>'),
        },
        add={"docProps/custom.xml": CUSTOM_PROPS_XML.format(text=text)},
    )
