#!/usr/bin/env python3
"""マスクツールを試すための「実ファイル風」サンプルを作る。

社外に出す前の文書でよくある形（ロゴ入りの仕様書、Excel表を貼ったWord、グラフ入りの提案書、
複合機でスキャンしたPDF、レイヤー入りの図面、スマホで撮った現場写真 等）を、
画面に出ない場所（プロパティ・コメント・変更履歴・非表示シート/スライド/レイヤー・EXIF 等）にも
値を入れて作る。どこに何を入れたかは 確認表.md を参照。

客先名・人名・番号はすべて架空（SAMPLE_VALUES）。実在の客先・人物とは無関係。

使い方:
  （リポジトリの直下で）
  python samples/make_samples.py            # samples/files/ に出力
  python samples/make_samples.py --legacy   # LibreOffice があれば .doc/.xls/.ppt も作る
"""
import argparse
import io
import json
import posixpath
import shutil
import struct
import subprocess
import sys
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
OUT = HERE / "files"

# 架空の値。key は画面の入力欄（mask_config.yaml の key）に対応する
SAMPLE_VALUES = {
    "customer_full": "瑞穂野ケミカル株式会社",
    "customer_short": "瑞穂野ケミカル",
    "customer_abbrev": "MIZUHONO CHEMICAL",
    "customer_address": "架空県みずほ野市北町3丁目7番地",
    "project_name": "第3充填ライン更新工事",
    "equipment_no": "MZ-L3-0425",
    "drawing_no": "DWG-MZ25-0117",
    "order_no": "PO-2025-08812",
    "customer_person1": "霧島 遥人",
    "customer_person2": "綾瀬 真琴",
    "own_person1": "伊吹 拓真",
    "own_company": "サンプル技研株式会社",
    "vendor1": "北斗制御サービス",
}
V = SAMPLE_VALUES
CUST, SHORT, ABBR, ADDR = V["customer_full"], V["customer_short"], V["customer_abbrev"], V["customer_address"]
PROJ, EQ, DWG, PO = V["project_name"], V["equipment_no"], V["drawing_no"], V["order_no"]
P1, P2, OWN_P, OWN_C, VENDOR = (V["customer_person1"], V["customer_person2"], V["own_person1"],
                                 V["own_company"], V["vendor1"])
P1_FAMILY = P1.split()[0]          # 「霧島様」のように姓だけで書かれる
P1_NOSPACE = P1.replace(" ", "")   # 空白なしの表記ゆれ
# 書式パターン（自動パターン）で消えるべき値
TEL = "0299-12-3456"
FAX = "0299-12-3457"
MAIL = "kirishima@mizuhono.example"
ZIP = "〒999-0123"

FONT_CANDIDATES = [
    "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf",
    "/usr/share/fonts/truetype/fonts-japanese-gothic.ttf",
    "/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc",
    "C:/Windows/Fonts/msgothic.ttc",
    "C:/Windows/Fonts/meiryo.ttc",
    "C:/Windows/Fonts/YuGothM.ttc",
]

R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


# ---------------------------------------------------------------- 共通

def font(size):
    from PIL import ImageFont
    for f in FONT_CANDIDATES:
        if Path(f).exists():
            return ImageFont.truetype(f, size)
    sys.exit("日本語フォントが見つかりません（FONT_CANDIDATES を確認）")


def png(im) -> bytes:
    buf = io.BytesIO()
    im.save(buf, "PNG")
    return buf.getvalue()


def logo_png() -> bytes:
    """客先ロゴ: 画像の中の文字（自動では見つからない。画像を選んで塗る）"""
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (520, 120), (255, 255, 255))
    d = ImageDraw.Draw(im)
    d.ellipse((10, 10, 110, 110), fill=(0, 90, 160))
    d.text((38, 30), "M", fill="white", font=font(56))
    d.text((130, 18), ABBR, fill=(0, 90, 160), font=font(34))
    d.text((132, 66), CUST, fill=(60, 60, 60), font=font(30))
    return png(im)


def own_logo_png() -> bytes:
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (360, 80), (255, 255, 255))
    d = ImageDraw.Draw(im)
    d.rectangle((5, 5, 70, 75), fill=(200, 60, 20))
    d.text((90, 20), OWN_C, fill=(40, 40, 40), font=font(28))
    return png(im)


def screenshot_png() -> bytes:
    """監視画面のスクリーンショット（画像の中に設備番号・客先名）"""
    from PIL import Image, ImageDraw
    im = Image.new("RGB", (800, 450), (30, 34, 40))
    d = ImageDraw.Draw(im)
    d.rectangle((0, 0, 800, 40), fill=(0, 70, 130))
    d.text((12, 6), f"{SHORT}  {EQ}  運転監視", fill="white", font=font(24))
    for i, (name, val) in enumerate([("充填量", "500.2 mL"), ("速度", "120 本/分"), ("温度", "24.8 ℃")]):
        y = 80 + i * 90
        d.rectangle((40, y, 380, y + 70), outline=(120, 200, 120), width=2)
        d.text((60, y + 18), f"{name}  {val}", fill=(180, 255, 180), font=font(26))
    d.text((420, 400), "PLC 192.168.10.21", fill=(200, 200, 200), font=font(20))
    return png(im)


def make_emf(text: str, bounds=(0, 0, 399, 149)) -> bytes:
    """文字を描くEMF（Officeに貼ったExcel表の表示用画像と同じ種類）。説明文にも同じ文字を入れる"""
    desc = (text + "\0\0").encode("utf-16-le")
    l, t, r, b = bounds
    s = text.encode("utf-16-le")
    s += b"\0" * (-len(s) % 4)
    body = struct.pack("<4iIff", l, t, r, b, 1, 1.0, 1.0)
    emrtext = struct.pack("<iiIIIiiiiI", l + 5, t + 5, len(text), 8 + len(body) + 40, 0, l, t, r, b, 0)
    rec = body + emrtext + s
    text_rec = struct.pack("<II", 84, 8 + len(rec)) + rec
    eof = struct.pack("<IIIII", 14, 20, 0, 16, 20)
    header_size = 108
    desc_pad = desc + b"\0" * (-len(desc) % 4)
    total = header_size + len(desc_pad) + len(text_rec) + len(eof)
    header = struct.pack("<II4i4iIIIIHHIIIiiii", 1, header_size + len(desc_pad),
                         l, t, r, b, 0, 0, (r - l) * 26, (b - t) * 26,
                         0x464D4520, 0x10000, total, 3, 1, 0,
                         len(desc) // 2, header_size, 0, 1920, 1080, 508, 286)
    header += b"\0" * (header_size - len(header))
    return header + desc_pad + text_rec + eof


class Zip:
    """OOXMLのパートを直接足す・書き換えるための小さな道具"""

    def __init__(self, path: Path):
        self.path = path
        with zipfile.ZipFile(path) as z:
            self.items = {n: z.read(n) for n in z.namelist()}

    def text(self, name):
        return self.items[name].decode("utf-8")

    def set(self, name, data):
        self.items[name] = data.encode("utf-8") if isinstance(data, str) else data

    def replace(self, name, old, new, count=1):
        xml = self.text(name)
        assert old in xml, (name, old)
        self.set(name, xml.replace(old, new, count))

    def content_type(self, part=None, ext=None, ctype=""):
        ct = self.text("[Content_Types].xml")
        if part:
            entry = f'<Override PartName="/{part}" ContentType="{ctype}"/>'
        else:
            if f'Extension="{ext}"' in ct:
                return
            entry = f'<Default Extension="{ext}" ContentType="{ctype}"/>'
        self.set("[Content_Types].xml", ct.replace("</Types>", entry + "</Types>"))

    def rel(self, owner, rid, rtype, target, external=False):
        rels = posixpath.join(posixpath.dirname(owner), "_rels", posixpath.basename(owner) + ".rels")
        xml = self.items.get(rels, (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '</Relationships>').encode()).decode()
        mode = ' TargetMode="External"' if external else ""
        self.set(rels, xml.replace(
            "</Relationships>", f'<Relationship Id="{rid}" Type="{rtype}" Target="{target}"{mode}/></Relationships>'))

    def save(self):
        with zipfile.ZipFile(self.path, "w", zipfile.ZIP_DEFLATED) as z:
            for n, d in self.items.items():
                z.writestr(n, d)


def add_props(z: Zip, company, manager, custom: dict):
    """会社名・管理者（app.xml）とユーザー設定プロパティ（custom.xml）"""
    if "docProps/app.xml" in z.items:
        z.replace("docProps/app.xml", "</Properties>",
                  f"<Manager>{manager}</Manager><Company>{company}</Company></Properties>")
    props = "".join(
        f'<property fmtid="{{D5CDD505-2E9C-101B-9397-08002B2CF9AE}}" pid="{i + 2}" name="{k}">'
        f'<vt:lpwstr>{v}</vt:lpwstr></property>' for i, (k, v) in enumerate(custom.items()))
    z.set("docProps/custom.xml",
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" '
          f'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">{props}</Properties>')
    z.content_type("docProps/custom.xml", ctype="application/vnd.openxmlformats-officedocument.custom-properties+xml")
    z.rel("", "rIdCustomProps", R_NS + "/custom-properties", "docProps/custom.xml")


def add_thumbnail(z: Zip, image_png: bytes):
    """Officeが保存時に作るプレビュー画像（docProps/thumbnail）。1ページ目がそのまま写る"""
    z.set("docProps/thumbnail.png", image_png)
    z.content_type(ext="png", ctype="image/png")
    z.rel("", "rIdThumb", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail",
          "docProps/thumbnail.png")


def page_image(lines, size=(420, 594)) -> bytes:
    """文書の1ページ目の縮小画像（プレビュー画像用）"""
    from PIL import Image, ImageDraw
    im = Image.new("RGB", size, "white")
    d = ImageDraw.Draw(im)
    for i, t in enumerate(lines):
        d.text((24, 24 + i * 28), t, fill="black", font=font(16))
    return png(im)


# ---------------------------------------------------------------- 埋め込み用のExcel

def embedded_xlsx() -> bytes:
    """Wordに貼る見積明細のExcel（中身にも客先名・担当者）"""
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "見積明細"
    rows = [("品名", "数量", "単価", "金額"),
            ("充填ノズルユニット", 4, 380000, "=B2*C2"),
            ("制御盤改造", 1, 1250000, "=B3*C3"),
            ("現地調整", 1, 420000, "=B4*C4")]
    for r in rows:
        ws.append(r)
    ws["A6"] = f"宛先: {CUST} {P1} 様"
    ws["A7"] = f"見積担当: {OWN_P}（{OWN_C}）"
    wb.properties.creator = OWN_P
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------- Word

def make_docx(path: Path):
    from docx import Document
    from docx.oxml import parse_xml
    from docx.shared import Mm, Pt

    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = "MS Mincho"
    st.font.size = Pt(10.5)
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.different_first_page_header_footer = True

    # ヘッダー: 客先ロゴ（画像の中の文字）と社外秘
    hp = sec.first_page_header.paragraphs[0]
    hp.add_run().add_picture(io.BytesIO(logo_png()), width=Mm(55))
    hp.add_run(f"\t\t{CUST} 殿 提出用")
    sec.header.paragraphs[0].text = f"{SHORT} 社外秘　{DWG}"
    sec.footer.paragraphs[0].text = f"{OWN_C}　作成 {OWN_P}"
    sec.first_page_footer.paragraphs[0].text = f"{OWN_C}　{TEL}"

    doc.add_heading("納入仕様書", 0)
    doc.add_paragraph(f"件名: {PROJ}")
    p = doc.add_paragraph("納入先: ")
    # 値が書式の切れ目で分かれている（入力し直し・一部だけ太字 等で実際によく起きる）
    p.add_run(CUST[:3]).bold = True
    p.add_run(CUST[3:])
    p.add_run(" 御中")
    doc.add_paragraph(f"所在地: {ZIP} {ADDR}")
    doc.add_paragraph(f"ご担当: 生産技術部 {P1} 様（TEL {TEL} / FAX {FAX}）")
    doc.add_paragraph(f"注文番号: {PO}")

    doc.add_heading("1. 適用範囲", 1)
    doc.add_paragraph(
        f"本仕様書は、{SHORT}殿 第3工場に納入する充填設備（設備番号 {EQ}）の改造について定める。"
        f"打合せは{P1_FAMILY}様・{P2}様と行い、議事録は別紙とする。")

    doc.add_heading("2. 主要仕様", 1)
    t = doc.add_table(rows=5, cols=2)
    t.style = "Table Grid"
    for i, (k, v) in enumerate([("設備番号", EQ), ("図面番号", DWG), ("充填量", "500 mL ±1%"),
                                ("能力", "120 本/分"), ("制御盤", f"既設流用（{VENDOR} 製）")]):
        t.cell(i, 0).text, t.cell(i, 1).text = k, v

    doc.add_heading("3. 見積明細", 1)
    doc.add_paragraph("下表（Excelから貼り付け）のとおり。")
    doc.add_paragraph("@@EXCEL_OBJECT@@")

    doc.add_heading("4. 現場写真", 1)
    doc.add_paragraph().add_run().add_picture(io.BytesIO(screenshot_png()), width=Mm(120))
    doc.add_paragraph("図1 既設の運転監視画面")

    doc.add_heading("5. 連絡先", 1)
    doc.add_paragraph("@@LINKS@@")
    doc.add_paragraph("@@TEXTBOX@@")
    doc.add_paragraph("@@TRACKED@@")
    doc.add_paragraph("@@FOOTNOTE@@")

    cp = doc.core_properties
    cp.author = OWN_P
    cp.last_modified_by = P1_NOSPACE
    cp.title = f"{SHORT}殿 納入仕様書"
    cp.subject = PROJ
    cp.keywords = f"{SHORT};{EQ}"
    cp.comments = f"{P1_FAMILY}様確認待ち"
    cp.category = CUST
    doc.save(str(path))

    z = Zip(path)
    body = z.text("word/document.xml")

    def para_of(marker):
        start = body.rfind("<w:p>", 0, body.index(marker))
        if start < 0:
            start = body.rfind("<w:p ", 0, body.index(marker))
        end = body.index("</w:p>", body.index(marker)) + len("</w:p>")
        return body[start:end]

    # Excel表の貼り付け（OLE埋め込み）。表示用画像はEMFで、中身と同じ文字が描かれている
    obj = (
        f'<w:p><w:r><w:object xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
        f'xmlns:r="{R_NS}" w:dxaOrig="6000" w:dyaOrig="2250">'
        '<v:shape id="_x0000_i1025" type="#_x0000_t75" style="width:300pt;height:112pt" o:ole="">'
        '<v:imagedata r:id="rIdXlPrev" o:title=""/></v:shape>'
        '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Content" '
        'ObjectID="_1700000001" r:id="rIdXlEmb"/></w:object></w:r></w:p>')
    body = body.replace(para_of("@@EXCEL_OBJECT@@"), obj)
    z.set("word/embeddings/Microsoft_Excel_Worksheet.xlsx", embedded_xlsx())
    z.set("word/media/image_excel.emf", make_emf(f"見積明細 {CUST} {P1} 様"))
    z.rel("word/document.xml", "rIdXlEmb", R_NS + "/package", "embeddings/Microsoft_Excel_Worksheet.xlsx")
    z.rel("word/document.xml", "rIdXlPrev", R_NS + "/image", "media/image_excel.emf")
    z.content_type("word/embeddings/Microsoft_Excel_Worksheet.xlsx",
                   ctype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    z.content_type(ext="emf", ctype="image/x-emf")

    # ハイパーリンク（表示は「メール」、リンク先に宛先）とフィールドコード
    links = (
        f'<w:p xmlns:r="{R_NS}"><w:r><w:t xml:space="preserve">お問い合わせ: </w:t></w:r>'
        '<w:hyperlink r:id="rIdMail"><w:r><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr>'
        '<w:t>メールで連絡</w:t></w:r></w:hyperlink>'
        '<w:r><w:t xml:space="preserve">　/　</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> HYPERLINK "mailto:{MAIL}" </w:instrText></w:r>'
        '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>窓口</w:t></w:r>'
        '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
    body = body.replace(para_of("@@LINKS@@"), links)
    z.rel("word/document.xml", "rIdMail", R_NS + "/hyperlink", f"mailto:{MAIL}?subject={PROJ}", external=True)

    # テキストボックス（図形の中の文字）
    textbox = (
        '<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">'
        '<v:shape style="width:200pt;height:40pt"><v:textbox><w:txbxContent>'
        f'<w:p><w:r><w:t>承認: {P2}（{SHORT}）</w:t></w:r></w:p>'
        '</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>')
    body = body.replace(para_of("@@TEXTBOX@@"), textbox)

    # 変更履歴: 挿入と削除（削除した文字も画面に出ないだけでファイルに残る）。コメントの参照
    tracked = (
        '<w:p><w:commentRangeStart w:id="1"/>'
        '<w:r><w:t xml:space="preserve">立会い: </w:t></w:r>'
        f'<w:ins w:id="11" w:author="{P1_NOSPACE}" w:date="2025-08-20T10:00:00Z"><w:r><w:t>{P2}様</w:t></w:r></w:ins>'
        f'<w:del w:id="12" w:author="{OWN_P}" w:date="2025-08-21T09:00:00Z"><w:r><w:delText>{P1}様（{TEL}）</w:delText></w:r></w:del>'
        '<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>')
    body = body.replace(para_of("@@TRACKED@@"), tracked)

    footnote_ref = ('<w:p><w:r><w:t xml:space="preserve">仕様は既設図面による</w:t></w:r>'
                    '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r></w:p>')
    body = body.replace(para_of("@@FOOTNOTE@@"), footnote_ref)
    z.set("word/document.xml", body)

    # 校閲コメント（本文・作成者名）と共同編集者一覧
    z.set("word/comments.xml",
          f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="{W_NS}">'
          f'<w:comment w:id="1" w:author="{P1_NOSPACE}" w:initials="HK" w:date="2025-08-20T10:00:00Z">'
          f'<w:p><w:r><w:t>{P2}さんの立会いは{SHORT}側で調整します（内線 2231）</w:t></w:r></w:p>'
          '</w:comment></w:comments>')
    z.rel("word/document.xml", "rIdComments", R_NS + "/comments", "comments.xml")
    z.content_type("word/comments.xml",
                   ctype="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")
    z.set("word/people.xml",
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<w15:people xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">'
          f'<w15:person w15:author="{P1_NOSPACE}"><w15:presenceInfo w15:providerId="None" w15:userId="{P1_NOSPACE}"/></w15:person>'
          '</w15:people>')
    z.rel("word/document.xml", "rIdPeople", "http://schemas.microsoft.com/office/2011/relationships/people", "people.xml")
    z.content_type("word/people.xml", ctype="application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml")

    # 脚注
    z.set("word/footnotes.xml",
          f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="{W_NS}">'
          '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
          '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
          f'<w:footnote w:id="1"><w:p><w:r><w:t>{SHORT}殿 既設図 {DWG}（{VENDOR} 2019年作成）</w:t></w:r></w:p></w:footnote>'
          '</w:footnotes>')
    z.rel("word/document.xml", "rIdFootnotes", R_NS + "/footnotes", "footnotes.xml")
    z.content_type("word/footnotes.xml",
                   ctype="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml")

    # 代替テキスト（画像の説明文。読み上げ用で画面には出ない）
    doc_xml = z.text("word/document.xml")
    doc_xml = doc_xml.replace('descr=""', f'descr="{SHORT} {EQ} 監視画面"', 1)
    z.set("word/document.xml", doc_xml)

    add_props(z, OWN_C, OWN_P, {"客先": CUST, "案件番号": PO})
    add_thumbnail(z, page_image(["納入仕様書", f"件名: {PROJ}", f"納入先: {CUST} 御中", f"ご担当: {P1} 様"]))
    z.save()


# ---------------------------------------------------------------- Excel

def make_xlsx(path: Path):
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    from openpyxl.comments import Comment
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.styles import Font, PatternFill
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{SHORT}_設備台帳"
    ws["A1"] = f"{CUST} 第3工場 設備台帳"
    ws["A1"].font = Font(size=14, bold=True)
    head = ["設備番号", "名称", "設置場所", "導入年", "保守担当", "連絡先", "備考"]
    ws.append([])
    ws.append(head)
    for c in ws[3]:
        c.fill = PatternFill("solid", fgColor="DDEBF7")
        c.font = Font(bold=True)
    rows = [
        (EQ, "充填機", "第3充填ライン", 2012, P1, TEL, "更新対象"),
        ("MZ-L3-0426", "キャッパー", "第3充填ライン", 2012, P1_FAMILY, TEL, ""),
        ("MZ-L3-0427", "ラベラー", "第3充填ライン", 2015, P2, FAX, f"{VENDOR} 保守契約"),
        ("MZ-L2-0311", "検査機", "第2充填ライン", 2018, P2, MAIL, ""),
    ]
    for r in rows:
        ws.append(r)
    ws["G4"].comment = Comment(f"{P1}様より: 停止は8月第2週で調整（{PO}）", P1_NOSPACE)
    # 数式（画面に出るのは結果）: 文字列の連結で客先名を作っている
    ws["A10"] = "宛先"
    ws["B10"] = '="' + SHORT + '"&"株式会社 御中"'
    ws["A11"] = "台帳管理"
    ws["B11"] = '=E4&" 様"'
    # 非表示の列（画面では見えない）
    ws["I3"] = "社内メモ"
    ws["I4"] = f"{P1}様は月曜不在。至急は{P2}様へ"
    ws.column_dimensions["I"].hidden = True
    ws.oddHeader.center.text = f"{SHORT} 社外秘"
    ws.oddFooter.left.text = f"{OWN_C} {OWN_P}"
    ws.add_image(XLImage(io.BytesIO(logo_png())), "I1")
    # 入力規則（プルダウンの選択肢に担当者名）
    dv = DataValidation(type="list", formula1=f'"{P1_FAMILY},{P2.split()[0]},{OWN_P.split()[0]}"')
    ws.add_data_validation(dv)
    dv.add("E4:E20")
    # 名前の定義
    wb.defined_names["客先名"] = DefinedName("客先名", attr_text=f'"{CUST}"')

    # 2枚目: 稼働実績とグラフ（グラフのタイトル・系列名にも値）
    ws2 = wb.create_sheet("稼働実績")
    ws2.append(["月", EQ, "MZ-L3-0426"])
    for m, a, b in [("4月", 96.1, 97.3), ("5月", 94.8, 96.0), ("6月", 91.2, 95.5), ("7月", 88.7, 95.1)]:
        ws2.append([m, a, b])
    ch = BarChart()
    ch.title = f"{SHORT} 第3ライン 稼働率"
    ch.add_data(Reference(ws2, min_col=2, min_row=1, max_col=3, max_row=5), titles_from_data=True)
    ch.set_categories(Reference(ws2, min_col=1, min_row=2, max_row=5))
    ws2.add_chart(ch, "E2")

    # 3枚目: 非表示シート（シート見出しに出ない）
    ws3 = wb.create_sheet("連絡先_非表示")
    ws3.append(["氏名", "所属", "電話", "メール"])
    ws3.append([P1, f"{CUST} 生産技術部", TEL, MAIL])
    ws3.append([P2, f"{CUST} 品質保証部", FAX, ""])
    ws3.append([OWN_P, OWN_C, "", ""])
    ws3.sheet_state = "hidden"

    wb.properties.creator = OWN_P
    wb.properties.lastModifiedBy = P1_NOSPACE
    wb.properties.title = f"{SHORT} 設備台帳"
    wb.properties.subject = PROJ
    wb.properties.keywords = EQ
    wb.save(str(path))

    z = Zip(path)
    # openpyxl は計算しないので、Excelで保存したときと同じく数式の結果（キャッシュ値）を入れる
    sheet = z.text("xl/worksheets/sheet1.xml")
    import re
    sheet = re.sub(r'<c r="B10"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?',
                   lambda m: f'<c r="B10" t="str"><f>{m.group(2)}</f><v>{CUST} 御中</v>', sheet)
    sheet = re.sub(r'<c r="B11"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?',
                   lambda m: f'<c r="B11" t="str"><f>{m.group(2)}</f><v>{P1} 様</v>', sheet)
    z.set("xl/worksheets/sheet1.xml", sheet)
    add_props(z, OWN_C, OWN_P, {"客先": CUST})
    add_thumbnail(z, page_image([f"{CUST} 第3工場 設備台帳", f"{EQ} 充填機 {P1}"], size=(400, 260)))
    z.save()


# ---------------------------------------------------------------- PowerPoint

def make_pptx(path: Path):
    from pptx import Presentation
    from pptx.chart.data import CategoryChartData
    from pptx.dml.color import RGBColor
    from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.util import Inches, Pt

    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    prs.core_properties.author = OWN_P
    prs.core_properties.last_modified_by = P1_NOSPACE
    prs.core_properties.title = f"{SHORT}殿 {PROJ} ご提案"
    prs.core_properties.subject = EQ

    # マスターのフッター（全スライドに出る）
    footer = [ph for ph in prs.slide_master.placeholders
              if ph.placeholder_format.type == PP_PLACEHOLDER.FOOTER][0]
    footer.text_frame.text = f"{SHORT} 社外秘 / {OWN_C}"

    # 1枚目: 表紙
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    s1.shapes.title.text = f"{PROJ}\nご提案書"
    tf = s1.placeholders[1].text_frame
    para = tf.paragraphs[0]
    r = para.add_run()
    r.text = CUST[:5]
    r.font.bold = True
    r2 = para.add_run()
    r2.text = CUST[5:] + " 御中"
    p2 = tf.add_paragraph()
    p2.text = f"{OWN_C}　{OWN_P}"
    pic = s1.shapes.add_picture(io.BytesIO(logo_png()), Inches(0.4), Inches(0.3), width=Inches(3))
    pic._element.nvPicPr.cNvPr.set("descr", f"{CUST} ロゴ")
    s1.notes_slide.notes_text_frame.text = (
        f"冒頭で{P1_FAMILY}様にお礼。{P2}様は途中退席予定。予算は{PO}の枠内と聞いている。")

    # 2枚目: 現状の課題（表・グラフ）
    s2 = prs.slides.add_slide(prs.slide_layouts[5])
    s2.shapes.title.text = f"現状の課題（{EQ}）"
    rows = [("項目", "現状", "目標"), ("稼働率", "88.7%", "95%以上"), ("段取り時間", "45分", "15分"),
            ("保守窓口", f"{VENDOR}", OWN_C)]
    tbl = s2.shapes.add_table(len(rows), 3, Inches(0.5), Inches(1.6), Inches(6), Inches(2)).table
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            tbl.cell(i, j).text = v
    data = CategoryChartData()
    data.categories = ["4月", "5月", "6月", "7月"]
    data.add_series(f"{EQ} 稼働率", (96.1, 94.8, 91.2, 88.7))
    data.add_series(f"{SHORT} 目標", (95, 95, 95, 95))
    gf = s2.shapes.add_chart(XL_CHART_TYPE.LINE_MARKERS, Inches(7), Inches(1.6), Inches(5.8), Inches(4), data)
    gf.chart.has_title = True
    gf.chart.chart_title.text_frame.text = f"{SHORT} 第3ライン 稼働率推移"
    gf.chart.has_legend = True
    gf.chart.legend.position = XL_LEGEND_POSITION.BOTTOM
    box = s2.shapes.add_textbox(Inches(0.5), Inches(4.2), Inches(6), Inches(1))
    box.text_frame.text = f"データ提供: {P2}様（{CUST} 品質保証部）"

    # 3枚目: 監視画面のスクリーンショットと、Excel表の貼り付け（OLE）
    s3 = prs.slides.add_slide(prs.slide_layouts[5])
    s3.shapes.title.text = "既設設備の状況"
    s3.shapes.add_picture(io.BytesIO(screenshot_png()), Inches(0.5), Inches(1.6), width=Inches(6))
    s3.shapes.add_textbox(Inches(7), Inches(1.4), Inches(5), Inches(0.5)).text_frame.text = "見積明細（Excel貼付）"

    # 4枚目: 非表示スライド（スライドショーでは出ない）
    s4 = prs.slides.add_slide(prs.slide_layouts[1])
    s4.shapes.title.text = "【社内用】価格の考え方"
    s4.placeholders[1].text_frame.text = (
        f"{P1_FAMILY}様は値引き要望あり。{VENDOR}の見積と比較される見込み。決裁者は{P2}様")
    s4._element.set("show", "0")

    prs.save(str(path))

    z = Zip(path)
    # 3枚目に Excel の埋め込み（表示用画像はEMF）
    slide3 = "ppt/slides/slide3.xml"
    ole = (
        '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="90" name="Object 1"/><p:cNvGraphicFramePr/><p:nvPr/>'
        '</p:nvGraphicFramePr><p:xfrm><a:off x="6400800" y="1828800"/><a:ext cx="5029200" cy="1885950"/></p:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole">'
        '<p:oleObj name="Worksheet" r:id="rIdXlEmb" progId="Excel.Sheet.12"><p:embed/>'
        '<p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>'
        '<p:blipFill><a:blip r:embed="rIdXlPrev"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>'
        '</p:oleObj></a:graphicData></a:graphic></p:graphicFrame>')
    z.replace(slide3, "</p:spTree>", ole + "</p:spTree>")
    z.set("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", embedded_xlsx())
    z.set("ppt/media/image_excel.emf", make_emf(f"見積明細 {CUST} {P1} 様"))
    z.rel(slide3, "rIdXlEmb", R_NS + "/package", "../embeddings/Microsoft_Excel_Worksheet1.xlsx")
    z.rel(slide3, "rIdXlPrev", R_NS + "/image", "../media/image_excel.emf")
    z.content_type("ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx",
                   ctype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    z.content_type(ext="emf", ctype="image/x-emf")

    # 2枚目にコメント（旧形式のコメント＋作成者一覧）
    z.set("ppt/comments/comment1.xml",
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<p:cmLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
          '<p:cm authorId="0" dt="2025-08-20T10:00:00.000" idx="1"><p:pos x="10" y="10"/>'
          f'<p:text>{P2}さんに数値を確認済み（{TEL}）</p:text></p:cm></p:cmLst>')
    z.set("ppt/commentAuthors.xml",
          '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<p:cmAuthorLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">'
          f'<p:cmAuthor id="0" name="{OWN_P}" initials="TI" lastIdx="1" clrIdx="0"/></p:cmAuthorLst>')
    z.rel("ppt/slides/slide2.xml", "rIdCm", R_NS + "/comments", "../comments/comment1.xml")
    z.rel("ppt/presentation.xml", "rIdCa", R_NS + "/commentAuthors", "commentAuthors.xml")
    z.content_type("ppt/comments/comment1.xml",
                   ctype="application/vnd.openxmlformats-officedocument.presentationml.comments+xml")
    z.content_type("ppt/commentAuthors.xml",
                   ctype="application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml")
    add_props(z, OWN_C, OWN_P, {"客先": CUST})
    add_thumbnail(z, page_image([PROJ, "ご提案書", f"{CUST} 御中"], size=(400, 225)))
    z.save()


# ---------------------------------------------------------------- PDF（図面）

def make_drawing_pdf(path: Path):
    """CADから出力した図面PDFの形: 外枠・表題欄・表示切替できる層・注釈・しおり・添付ファイル"""
    import fitz
    doc = fitz.open()
    W, H = 1191, 842  # A3横
    page = doc.new_page(width=W, height=H)
    page.draw_rect(fitz.Rect(20, 20, W - 20, H - 20), width=1.5)
    # 図（簡単な機械の外形）
    page.draw_rect(fitz.Rect(150, 200, 650, 520), width=1)
    page.draw_circle(fitz.Point(300, 360), 60, width=1)
    page.draw_circle(fitz.Point(500, 360), 60, width=1)
    page.draw_line(fitz.Point(120, 560), fitz.Point(680, 560), width=0.5, dashes="[6 3] 0")
    page.insert_text((300, 600), "充填ノズルユニット 組立図", fontname="japan", fontsize=14)
    # 表題欄
    tb = fitz.Rect(W - 420, H - 180, W - 20, H - 20)
    page.draw_rect(tb, width=1)
    for i in range(1, 5):
        y = tb.y0 + i * 32
        page.draw_line(fitz.Point(tb.x0, y), fitz.Point(tb.x1, y), width=0.5)
    texts = [f"図番 {DWG}", f"客先 {CUST}", f"件名 {PROJ}", f"設備 {EQ}", f"設計 {OWN_P}　{OWN_C}"]
    for i, t in enumerate(texts):
        page.insert_text((tb.x0 + 8, tb.y0 + 22 + i * 32), t, fontname="japan", fontsize=11)
    # 表示切替できる層: 「客先情報」は表示、「社内メモ」は非表示（Acrobatで層を切り替えれば見える）
    ocg_on = doc.add_ocg("客先情報", on=True)
    ocg_off = doc.add_ocg("社内メモ", on=False)
    page.insert_text((40, 60), f"{SHORT} 殿 承認用", fontname="japan", fontsize=12, oc=ocg_on)
    page.insert_text((40, 90), f"社内メモ: {P1}様の指摘でノズル径変更。{VENDOR}へ配線依頼 {TEL}",
                     fontname="japan", fontsize=10, color=(1, 0, 0), oc=ocg_off)
    # 注釈: 付箋（作成者名つき）とテキストボックス
    a = page.add_text_annot(fitz.Point(680, 220), f"{P2}様より: 寸法要再確認")
    a.set_info(title=P1_NOSPACE, subject=EQ)
    a.update()
    ft = page.add_freetext_annot(fitz.Rect(700, 260, 1000, 300), f"{SHORT}殿指示により変更",
                                 fontsize=10, fontname="helv", text_color=(0, 0, 1))
    ft.set_info(title=OWN_P)
    ft.update()
    # リンク（mailto）
    page.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(40, 780, 300, 800), "uri": f"mailto:{MAIL}"})
    page.insert_text((40, 795), "問合せ先はこちら", fontname="japan", fontsize=10)

    # 2ページ目: 部品表
    p2 = doc.new_page(width=W, height=H)
    p2.insert_text((60, 80), f"部品表（{DWG}）", fontname="japan", fontsize=16)
    for i, (no, name, maker) in enumerate([("1", "ノズル本体", OWN_C), ("2", "エアシリンダ", "SMC相当"),
                                          ("3", "近接センサ", "キーエンス相当"), ("4", "制御盤改造", VENDOR)]):
        p2.insert_text((60, 130 + i * 28), f"{no}  {name}  {maker}", fontname="japan", fontsize=12)
    p2.insert_text((60, 300), f"納入先 {ZIP} {ADDR}", fontname="japan", fontsize=11)

    # フォーム（承認者欄）
    w = fitz.Widget()
    w.field_name = "承認者"
    w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
    w.field_value = P2
    w.rect = fitz.Rect(60, 340, 300, 362)
    p2.add_widget(w)

    # しおり・文書情報・XMP・添付ファイル
    doc.set_toc([[1, f"組立図 {DWG}", 1], [2, f"{SHORT} 承認用", 1], [1, "部品表", 2]])
    doc.set_metadata({"title": f"{SHORT}殿 {DWG}", "author": OWN_P, "subject": PROJ,
                      "keywords": f"{EQ}, {SHORT}", "creator": "CAD出力", "producer": "sample"})
    doc.set_xml_metadata(
        '<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?><x:xmpmeta xmlns:x="adobe:ns:meta/">'
        '<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
        '<rdf:Description rdf:about="" xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f'<dc:creator><rdf:Seq><rdf:li>{OWN_P}</rdf:li></rdf:Seq></dc:creator>'
        f'<dc:description><rdf:Alt><rdf:li xml:lang="x-default">{CUST} 向け</rdf:li></rdf:Alt></dc:description>'
        '</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>')
    csv = f"部品,数量,手配先\nノズル本体,4,{OWN_C}\n制御盤改造,1,{VENDOR}\n客先担当,,{P1}\n".encode("cp932")
    doc.embfile_add("手配リスト.csv", csv, filename="手配リスト.csv", desc=f"{SHORT} 手配")
    doc.save(str(path))


# ---------------------------------------------------------------- PDF（スキャン）

def make_scan_pdf(path: Path):
    """複合機でスキャンしてOCRをかけた注文書: ページ全体の画像＋透明な文字の層。
    1ページ目はOCRあり、2ページ目はOCRなし（画像だけ。名刺のコピー）"""
    import fitz
    from PIL import Image, ImageDraw, ImageFilter

    scale = 2
    w, h = 595, 842
    lines = [(60, 90, 22, "注 文 書"), (60, 150, 14, f"{CUST} 御中"),
             (60, 180, 12, f"{ZIP} {ADDR}"), (60, 205, 12, f"ご担当 {P1} 様"),
             (60, 260, 12, f"注文番号 {PO}"), (60, 285, 12, f"件名 {PROJ}"),
             (60, 310, 12, f"設備番号 {EQ}"), (330, 400, 12, OWN_C),
             (330, 422, 12, f"担当 {OWN_P}"), (330, 444, 12, f"TEL {TEL}")]
    im = Image.new("L", (w * scale, h * scale), 248)
    d = ImageDraw.Draw(im)
    for x, y, size, t in lines:
        d.text((x * scale, (y - size) * scale), t, fill=20, font=font(size * scale))
    d.rectangle((50 * scale, 480 * scale, 545 * scale, 700 * scale), outline=40, width=2)
    d.text((60 * scale, 495 * scale), "品名　　　　　数量　　単価　　　金額", fill=20, font=font(11 * scale))
    d.text((60 * scale, 520 * scale), "充填ノズルユニット　4　380,000　1,520,000", fill=20, font=font(11 * scale))
    # 押印風の赤丸（グレースケールなので濃い灰色）
    d.ellipse((480 * scale, 395 * scale, 540 * scale, 455 * scale), outline=90, width=4)
    im = im.rotate(0.4, fillcolor=248, resample=Image.Resampling.BICUBIC)  # 少し傾いた原稿
    im = im.filter(ImageFilter.GaussianBlur(0.6))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=70)

    doc = fitz.open()
    page = doc.new_page(width=w, height=h)
    page.insert_image(page.rect, stream=buf.getvalue())
    for x, y, size, t in lines:
        # OCRの文字の層: 透明（render_mode=3）で、画像の字と位置・字幅は少しずれる
        page.insert_text((x + 1, y - 1), t, fontname="japan", fontsize=size, render_mode=3)

    # 2ページ目: 名刺のコピー（OCRなし＝文字の層が無い）
    card = Image.new("L", (w * scale, h * scale), 250)
    d = ImageDraw.Draw(card)
    d.rectangle((80 * scale, 100 * scale, 380 * scale, 280 * scale), outline=60, width=3)
    d.text((100 * scale, 120 * scale), CUST, fill=20, font=font(12 * scale))
    d.text((100 * scale, 160 * scale), "生産技術部 課長", fill=20, font=font(10 * scale))
    d.text((100 * scale, 185 * scale), P1, fill=10, font=font(20 * scale))
    d.text((100 * scale, 240 * scale), f"TEL {TEL}", fill=20, font=font(10 * scale))
    d.text((100 * scale, 258 * scale), MAIL, fill=20, font=font(10 * scale))
    buf2 = io.BytesIO()
    card.save(buf2, "JPEG", quality=70)
    p2 = doc.new_page(width=w, height=h)
    p2.insert_image(p2.rect, stream=buf2.getvalue())
    doc.set_metadata({"title": "SCAN_20250820", "author": "MFP-3F", "producer": "sample scanner"})
    doc.save(str(path))


# ---------------------------------------------------------------- 画像

def make_photo_jpg(path: Path):
    """スマホで縦に撮った現場写真: 画素は横倒しで保存され、表示時に回す指定（Orientation=6）がある。
    銘板に設備番号・客先名。EXIFに撮影日時・GPS・機種・作成者、JPEGコメント、XMP"""
    from PIL import Image, ImageDraw
    W, H = 900, 1200  # 表示上（縦長）
    im = Image.new("RGB", (W, H), (150, 160, 150))
    d = ImageDraw.Draw(im)
    for i in range(0, H, 40):
        d.line((0, i, W, i + 80), fill=(140, 150, 140), width=3)
    d.rectangle((120, 260, 780, 1050), fill=(190, 195, 200), outline=(80, 80, 80), width=6)  # 機械
    d.rectangle((250, 420, 650, 640), fill=(235, 235, 225), outline=(40, 40, 40), width=4)  # 銘板
    d.text((275, 440), f"{SHORT}", fill=(20, 20, 20), font=font(40))
    d.text((275, 500), f"設備番号 {EQ}", fill=(20, 20, 20), font=font(36))
    d.text((275, 560), "製造 2012年", fill=(20, 20, 20), font=font(30))
    stored = im.transpose(Image.Transpose.ROTATE_90)  # 表示時に右へ90度回すと縦長に戻る

    ex = Image.Exif()
    ex[0x010F] = "SampleMaker"      # Make
    ex[0x0110] = "Phone X"          # Model
    ex[0x0132] = "2025:08:20 10:15:00"
    ex[0x013B] = OWN_P              # Artist
    ex[0x010E] = f"{SHORT} {EQ}"    # ImageDescription
    ex[0x8298] = OWN_C              # Copyright
    ex[0x9C9D] = (OWN_P + "\0").encode("utf-16-le")   # XPAuthor
    ex[0x9C9F] = (f"{CUST} 第3工場" + "\0").encode("utf-16-le")  # XPSubject
    ex[0x0112] = 6
    gps = ex.get_ifd(0x8825)
    gps[1], gps[2], gps[3], gps[4] = "N", (36.0, 22.0, 11.5), "E", (140.0, 28.0, 3.2)
    xmp = ('<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
           '<rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/">'
           f'<dc:creator>{OWN_P}</dc:creator><dc:title>{CUST} 現場調査</dc:title>'
           '</rdf:Description></rdf:RDF></x:xmpmeta>').encode("utf-8")
    stored.save(str(path), "JPEG", quality=88, exif=ex, comment=f"{P1}様立会い".encode("utf-8"), xmp=xmp)


def make_screenshot_png(path: Path):
    from PIL import Image, PngImagePlugin
    info = PngImagePlugin.PngInfo()
    info.add_text("Author", OWN_P)
    info.add_itxt("Description", f"{CUST} {EQ} 監視画面")
    info.add_text("Comment", f"{P1}様より受領")
    Image.open(io.BytesIO(screenshot_png())).save(str(path), "PNG", pnginfo=info)


# ---------------------------------------------------------------- テキスト

def make_texts(folder: Path):
    memo = f"""打合せメモ（{PROJ}）
日時: 2025年8月20日 10:00〜11:30
場所: {CUST} 第3工場 会議室
出席: {P1}様、{P2}様（{SHORT}）／{OWN_P}（{OWN_C}）

1. 現状
   - {EQ} の稼働率が7月に88.7%まで低下
   - 既設盤は{VENDOR}製。改造時は同社に配線を依頼する
2. 決定事項
   - 注文番号 {PO} で発注済み
   - 図面 {DWG} を 9/5 までに提出
3. 連絡先
   {P1_NOSPACE}様 TEL {TEL} FAX {FAX} mail {MAIL}
   送付先 {ZIP} {ADDR}
   PLC: 192.168.10.21 / MAC 00:1A:2B:3C:4D:5E
"""
    (folder / "07_打合せメモ.txt").write_text(memo, encoding="utf-8")
    csv = (
        "設備番号,名称,担当,電話\r\n"
        f"{EQ},充填機,{P1},{TEL}\r\n"
        f"MZ-L3-0427,ラベラー,{P2},{FAX}\r\n"
        f"# 作成 {OWN_P} ({OWN_C})\r\n")
    # Excelで「CSV」保存したときと同じ Shift_JIS
    (folder / "08_設備一覧_ShiftJIS.csv").write_bytes(csv.encode("cp932"))


# ---------------------------------------------------------------- 旧形式

def make_legacy(folder: Path, sources: dict):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        print("  LibreOffice が無いため旧形式は作りません")
        return
    filters = {"doc": "doc:MS Word 97", "xls": "xls:MS Excel 97", "ppt": "ppt:MS PowerPoint 97"}
    tmp = folder / "_legacy_tmp"
    tmp.mkdir(exist_ok=True)
    for ext, src in sources.items():
        subprocess.run([soffice, "--headless", "--convert-to", filters[ext], "--outdir", str(tmp), str(src)],
                       check=True, capture_output=True, timeout=180)
        made = tmp / (src.stem + "." + ext)
        made.replace(folder / f"09_旧形式_{src.stem.split('_', 1)[1]}.{ext}")
    shutil.rmtree(tmp)


def write_settings(folder: Path):
    """画面の「設定の読込」で読み込める形（version 3）。「消したい文字」に架空の値が1行ずつ入る"""
    data = {"version": 3, "literal": list(SAMPLE_VALUES.values()), "patterns": {}, "candidates": [
        {"value": P1_FAMILY, "label": "検出候補"}]}
    (folder.parent / "サンプル値.json").write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--legacy", action="store_true", help="LibreOffice で .doc/.xls/.ppt も作る")
    ap.add_argument("--out", default=str(OUT))
    args = ap.parse_args()
    out = Path(args.out)
    if out.exists():
        shutil.rmtree(out)
    out.mkdir(parents=True)
    files = {
        "01_納入仕様書.docx": make_docx,
        "02_設備台帳.xlsx": make_xlsx,
        "03_提案書.pptx": make_pptx,
        "04_図面_レイヤー入り.pdf": make_drawing_pdf,
        "05_スキャン_注文書.pdf": make_scan_pdf,
        "06_現場写真_スマホ縦.jpg": make_photo_jpg,
        "06_監視画面.png": make_screenshot_png,
    }
    for name, fn in files.items():
        fn(out / name)
        print(f"  作成 {name}")
    make_texts(out)
    print("  作成 07_打合せメモ.txt / 08_設備一覧_ShiftJIS.csv")
    if args.legacy:
        make_legacy(out, {"doc": out / "01_納入仕様書.docx", "xls": out / "02_設備台帳.xlsx",
                          "ppt": out / "03_提案書.pptx"})
        print("  作成 09_旧形式_*.doc/.xls/.ppt")
    write_settings(out)
    print(f"出力先: {out}")


if __name__ == "__main__":
    main()
