"""Office が自動で書き込む「手元のフォルダーの場所」を消すこと（14周目）。

Excel は保存した場所を xl/workbook.xml の x15ac:absPath に書き込む
（C:\\Users\\<Windowsのユーザー名>\\Documents\\<客先名>様\\…）。Word はテンプレートの場所、
どの形式も別ファイルへのリンク先をフルパスで持つ。画面には出ず、入力した値とも関係なく、
利用者名・客先名のフォルダー構成がそのまま社外に出る。
"""
import base64
import io
import json

import pytest

from builders import make_docx, make_pptx, make_xlsx, rewrite_zip
from leak_check import ooxml_leaks
from mask_tool import process_file

USER = "suzuki.ichiro"
FOLDER = "瑞穂野ケミカル様"
PATH = f"C:\\Users\\{USER}\\Documents\\{FOLDER}\\2026"
LEAKS = [USER, FOLDER]

ABS_PATH = ('<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
            '<mc:Choice Requires="x15"><x15ac:absPath url="' + PATH + '\\" '
            'xmlns:x15ac="http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"/>'
            '</mc:Choice></mc:AlternateContent>')


def _external_rel(rid: str, target: str) -> str:
    return (f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
            f'relationships/hyperlink" Target="{target}" TargetMode="External"/>')


def _add_rel(rels_name: str, rel: str):
    return {rels_name: lambda x: x.replace("</Relationships>", rel + "</Relationships>")}


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def test_xlsx_abs_path_removed(tmp_path, rules, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map, with_image=False)
    rewrite_zip(src, {"xl/workbook.xml": lambda x: x.replace("<sheets>", ABS_PATH + "<sheets>", 1)})
    assert ooxml_leaks(src, LEAKS), "前提: 保存場所が入っている"
    out = tmp_path / "out.xlsx"
    warnings = process_file(src, out, rules)
    assert ooxml_leaks(out, LEAKS) == {}
    import openpyxl
    openpyxl.load_workbook(out)  # 開ける（Excel は保存し直すときに absPath を捨てるので警告は出ない）


@pytest.mark.parametrize("target", [
    f"file:///{PATH.replace(chr(92), '/')}/見積.xlsx",
    f"{PATH}\\見積.xlsx",
    f"\\\\fileserver\\{USER}\\{FOLDER}\\見積.xlsx",
    f"../../{USER}/{FOLDER}/見積.xlsx",
])
@pytest.mark.parametrize("maker,rels", [
    (make_docx, "word/_rels/document.xml.rels"),
    (make_pptx, "ppt/slides/_rels/slide1.xml.rels"),
])
def test_link_to_local_file_keeps_only_file_name(tmp_path, rules, secret_map, maker, rels, target):
    """別ファイルへのリンク先（手元・共有フォルダーのパス）は、ファイル名だけを残す"""
    name = {"make_docx": "in.docx", "make_xlsx": "in.xlsx", "make_pptx": "in.pptx"}[maker.__name__]
    src = maker(tmp_path / name, secret_map)
    rewrite_zip(src, _add_rel(rels, _external_rel("rIdLocal1", target)))
    assert ooxml_leaks(src, LEAKS), "前提: リンク先にフォルダーが入っている"
    out = tmp_path / ("out_" + name)
    process_file(src, out, rules)
    assert ooxml_leaks(out, LEAKS) == {}
    import zipfile
    assert "見積.xlsx" in zipfile.ZipFile(out).read(rels).decode()


@pytest.mark.parametrize("target", [
    f"file:///{PATH.replace(chr(92), '/')}/見積.xlsx",
    f"\\\\fileserver\\{USER}\\{FOLDER}\\見積.xlsx",
])
def test_xlsx_cell_link_to_local_file(tmp_path, rules, target):
    import zipfile
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active["A1"] = "見積はこちら"
    wb.active["A1"].hyperlink = target
    src = tmp_path / "in.xlsx"
    wb.save(src)
    assert ooxml_leaks(src, LEAKS), "前提: リンク先にフォルダーが入っている"
    out = tmp_path / "out.xlsx"
    warnings = process_file(src, out, rules)
    assert ooxml_leaks(out, LEAKS) == {}
    rels = zipfile.ZipFile(out).read("xl/worksheets/_rels/sheet1.xml.rels").decode()
    assert "見積.xlsx" in rels
    assert any("フォルダー" in w for w in warnings), warnings


def test_web_link_is_kept(tmp_path, rules, secret_map):
    """社外のWebページへのリンクはそのまま（パスではない）"""
    src = make_docx(tmp_path / "in.docx", secret_map)
    url = "https://www.example.com/catalog/a/b.pdf"
    rewrite_zip(src, _add_rel("word/_rels/document.xml.rels", _external_rel("rIdWeb1", url)))
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    import zipfile
    assert url in zipfile.ZipFile(out).read("word/_rels/document.xml.rels").decode()


def test_word_template_path_removed(tmp_path, rules, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    tpl = f"file:///{PATH.replace(chr(92), '/')}/社内書式.dotm"
    rel = ('<Relationship Id="rIdTpl" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
           f'relationships/attachedTemplate" Target="{tpl}" TargetMode="External"/>')
    rewrite_zip(src, {"word/_rels/document.xml.rels":
                      lambda x: x.replace("</Relationships>", rel + "</Relationships>")})
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    assert ooxml_leaks(out, LEAKS) == {}


def test_screen_reports_removed_paths(tmp_path, secrets, secret_map):
    from app import app
    src = make_docx(tmp_path / "in.docx", secret_map)
    rewrite_zip(src, _add_rel("word/_rels/document.xml.rels",
                              _external_rel("rIdLocal1", f"{PATH}\\見積.xlsx")))
    c = app.test_client()
    r = c.post("/process", data={"file": (io.BytesIO(src.read_bytes()), "in.docx"), "literal_values": secrets[0]},
               content_type="multipart/form-data")
    assert r.status_code == 200
    assert ooxml_leaks(r.data, LEAKS) == {}
    warnings = json.loads(base64.b64decode(r.headers["X-Mask-Warnings"]).decode())
    assert any("フォルダー" in w for w in warnings), warnings


def test_pdf_links_to_local_files(tmp_path):
    """PDFの「別ファイルを開く」「別PDFへ」「file: のリンク」も、フォルダーを消してファイル名だけ残す"""
    import fitz
    from leak_check import pdf_leaks
    doc = fitz.open()
    p = doc.new_page()
    p.insert_text((50, 80), "see drawing")
    p.insert_link({"kind": fitz.LINK_LAUNCH, "from": fitz.Rect(50, 60, 200, 90),
                   "file": f"C:/Users/{USER}/Documents/{FOLDER}/dwg.pdf"})
    p.insert_link({"kind": fitz.LINK_GOTOR, "from": fitz.Rect(50, 100, 200, 120),
                   "file": f"//fileserver/{USER}/{FOLDER}/a.pdf", "page": 0})
    p.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(50, 130, 200, 150),
                   "uri": f"file:///C:/Users/{USER}/{FOLDER}/b.xlsx"})
    p.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(50, 160, 200, 180),
                   "uri": "https://www.example.com/x/y.html"})
    src = tmp_path / "in.pdf"
    doc.save(src)
    assert pdf_leaks(src, LEAKS)
    out = tmp_path / "out.pdf"
    warnings = process_file(src, out, [])
    assert pdf_leaks(out, LEAKS) == {}
    links = fitz.open(out)[0].get_links()
    files = sorted(str(l.get("file") or l.get("uri")) for l in links)
    assert any(f.endswith("dwg.pdf") for f in files) and any(f.endswith("b.xlsx") for f in files), files
    assert "https://www.example.com/x/y.html" in files
    assert any("フォルダー" in w for w in warnings), warnings


# ---------- 32周目: Word の差し込み印刷のデータの場所 ----------
# 差し込み印刷の文書は、宛先一覧のファイルの場所を接続文字列・問い合わせ文（settings.xml）に
# フルパスで持つ（C:\Users\<ユーザー名>\Desktop\顧客.xlsx）。リンク先（.rels）ではないので残っていた

def test_docx_mail_merge_source_path_removed(tmp_path, rules, secret_map):
    import re
    import zipfile
    path = r"C:\Users\suzuki.ichiro\Desktop\Yamada_case\list.xlsx"
    mm = ('<w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:linkToQuery/><w:dataType w:val="native"/>'
          f'<w:connectString w:val="Provider=Microsoft.ACE.OLEDB.12.0;User ID=Admin;Data Source={path};Mode=Read"/>'
          f'<w:query w:val="SELECT * FROM `{path}`.`Sheet1$`"/>'
          f'<w:odso><w:udl w:val="Provider=Microsoft.ACE.OLEDB.12.0;Data Source={path}"/>'
          f'<w:src w:val="\\\\fileserver\\share\\list.xlsx"/><w:table w:val="Sheet1$"/></w:odso></w:mailMerge>')
    src = make_docx(tmp_path / "in.docx", secret_map)
    rewrite_zip(src, {"word/settings.xml": lambda x: re.sub(r"(<w:settings[^>]*>)", lambda m: m.group(1) + mm, x, count=1)})
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, rules)
    xml = zipfile.ZipFile(out).read("word/settings.xml").decode()
    for s in ("suzuki.ichiro", "Yamada_case", "fileserver", "Desktop"):
        assert s not in xml, s
    assert "list.xlsx" in xml and "Sheet1$" in xml, "ファイル名・シート名は残す"
    assert any("フォルダー" in w for w in warnings), warnings


# ---------- 37周目: 文書プロパティの「ハイパーリンクの基点」と「管理者」 ----------
# ファイル→情報→プロパティの詳細で入れる「ハイパーリンクの基点」（docProps/app.xml の HyperlinkBase）は
# フォルダーのフルパス、「管理者」（Manager）は人の名前で、どちらも残っていた（Excel は保存し直すときに落ちる）

@pytest.mark.parametrize("kind", ["docx", "pptx", "xlsx"])
def test_hyperlink_base_and_manager_removed(tmp_path, rules, secret_map, kind):
    import re
    import zipfile
    src = tmp_path / f"in.{kind}"
    {"docx": make_docx, "xlsx": make_xlsx, "pptx": make_pptx}[kind](src, secret_map)

    def ed(x):
        x = re.sub(r"<(HyperlinkBase|Manager)>.*?</\1>|<(HyperlinkBase|Manager)/>", "", x)
        return x.replace("</Properties>", r"<HyperlinkBase>\\fileserver\share\Yamada_case\</HyperlinkBase>"
                                          "<Manager>Hanako Sato</Manager></Properties>")
    rewrite_zip(src, {"docProps/app.xml": ed})
    out = tmp_path / f"out.{kind}"
    process_file(src, out, rules)
    assert ooxml_leaks(out, ["fileserver", "Yamada_case", "Hanako Sato"]) == {}
    assert ooxml_leaks(out, list(secret_map.values())) == {}


@pytest.mark.parametrize("kind", ["docx", "pptx"])
def test_template_full_path_removed(tmp_path, rules, secret_map, kind):
    """文書プロパティの「テンプレート」（docProps/app.xml の Template）がフルパスで入っていた（95周目）"""
    import re
    import zipfile
    src = tmp_path / f"in.{kind}"
    {"docx": make_docx, "pptx": make_pptx}[kind](src, secret_map)

    def ed(x):
        x = re.sub(r"<Template>.*?</Template>|<Template/>", "", x)
        return x.replace("</Properties>", r"<Template>C:\Users\suzuki.ichiro\AppData\Roaming\Microsoft"
                                          r"\Templates\Yamada_case.dotm</Template></Properties>")
    rewrite_zip(src, {"docProps/app.xml": ed})
    out = tmp_path / f"out.{kind}"
    process_file(src, out, rules)
    app = zipfile.ZipFile(out).read("docProps/app.xml").decode()
    assert "suzuki.ichiro" not in app and "AppData" not in app, app
    assert "<Template>Yamada_case.dotm</Template>" in app, "ファイル名は残す"


def test_web_hyperlink_base_kept(tmp_path, rules, secret_map):
    import zipfile
    src = make_docx(tmp_path / "in.docx", secret_map)
    rewrite_zip(src, {"docProps/app.xml": lambda x: x.replace(
        "</Properties>", "<HyperlinkBase>https://example.com/docs/</HyperlinkBase></Properties>")})
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    assert "https://example.com/docs/" in zipfile.ZipFile(out).read("docProps/app.xml").decode()


# ---------- 38周目: Word のフィールドコードの中のパス ----------
# Excel の表を「リンク貼り付け」すると LINK フィールドが元のブックをフルパスで持つ。
# INCLUDEPICTURE・INCLUDETEXT・HYPERLINK "file:///…" も同様。フィールドコードは画面に出ないが残っていた

@pytest.mark.parametrize("instr", [
    r' LINK Excel.Sheet.12 "C:\\Users\\suzuki.ichiro\\Desktop\\Yamada_case\\mitsumori.xlsx" "Sheet1!R1C1:R5C3" \a \p ',
    r' INCLUDEPICTURE "\\\\fileserver\\share\\Yamada_case\\mitsumori.png" \* MERGEFORMATINET ',
    r' HYPERLINK "file:///C:/Users/suzuki.ichiro/Yamada_case/mitsumori.xlsx" ',
])
def test_field_code_paths_removed(tmp_path, rules, secret_map, instr):
    import zipfile
    src = make_docx(tmp_path / "in.docx", secret_map)
    half = len(instr) // 2  # フィールドコードが2つの run に分かれた形も作る
    frag = ('<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>'
            f'<w:r><w:instrText xml:space="preserve">{instr[:half]}</w:instrText></w:r>'
            f'<w:r><w:instrText xml:space="preserve">{instr[half:]}</w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>x</w:t></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>'
            f'<w:p><w:fldSimple w:instr="{instr.replace(chr(34), "&quot;")}"><w:r><w:t>y</w:t></w:r></w:fldSimple></w:p>')
    rewrite_zip(src, {"word/document.xml": lambda x: x.replace("<w:body>", "<w:body>" + frag, 1)})
    out = tmp_path / "out.docx"
    warnings = process_file(src, out, rules)
    xml = zipfile.ZipFile(out).read("word/document.xml").decode()
    for s in ("suzuki.ichiro", "fileserver", "Yamada_case"):
        assert s not in xml, s
    assert xml.count("mitsumori.") == 2, "ファイル名は残す"
    assert any("フォルダー" in w for w in warnings), warnings


# ---------- 39周目: Excel の数式の中のパス ----------
# =HYPERLINK("C:\Users\<ユーザー名>\…\a.pdf","資料") のように、セルには「資料」とだけ出て、数式の中に
# フォルダーの場所が残っていた。画面に見えている文字（セルの値そのもの）は変えない

def test_xlsx_formula_paths_removed(tmp_path, rules):
    import openpyxl
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = '=HYPERLINK("C:\\Users\\suzuki.ichiro\\Desktop\\Yamada_case\\a.pdf","資料")'
    ws["A2"] = '=HYPERLINK("\\\\fileserver\\share\\Yamada_case\\c.pdf")'
    ws["A3"] = "見えている文字 C:\\Temp\\memo.txt"
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    wb.save(src)
    warnings = process_file(src, out, rules)
    assert ooxml_leaks(out, ["suzuki.ichiro", "fileserver", "Yamada_case"]) == {}
    ws2 = openpyxl.load_workbook(out).active
    assert ws2["A1"].value == '=HYPERLINK("a.pdf","資料")', ws2["A1"].value
    assert ws2["A2"].value == '=HYPERLINK("c.pdf")', ws2["A2"].value
    assert ws2["A3"].value == "見えている文字 C:\\Temp\\memo.txt", "画面に見えている文字は変えない"
    assert any("フォルダー" in w for w in warnings), warnings


# ---------- 96周目: アドイン・マクロ用のデータの中のパス ----------
# ユーザー定義の XML（customXml）・PowerPoint のタグ・Word の文書変数は画面に出ないが、アドイン等が
# 手元のフォルダーの場所を入れることがある

PATH = r"C:\Users\suzuki.ichiro\Documents\Yamada_case\list.xlsx"


def test_docvar_path_removed(tmp_path, rules, secret_map):
    import re
    import zipfile
    src = make_docx(tmp_path / "in.docx", secret_map)
    rewrite_zip(src, {"word/settings.xml": lambda x: re.sub(
        r"(<w:settings[^>]*>)", lambda m: m.group(1) + f'<w:docVars><w:docVar w:name="src" w:val="{PATH}"/></w:docVars>',
        x, count=1)})
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    xml = zipfile.ZipFile(out).read("word/settings.xml").decode()
    assert "suzuki.ichiro" not in xml and 'w:val="list.xlsx"' in xml, xml


def test_custom_xml_path_removed(tmp_path, rules, secret_map):
    import zipfile
    src = make_docx(tmp_path / "in.docx", secret_map)
    rewrite_zip(src, {}, add={"customXml/item9.xml": f'<root src="{PATH}"><p>{PATH}</p></root>'})
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    assert ooxml_leaks(out, ["suzuki.ichiro", "Yamada_case"]) == {}


def test_pptx_tag_path_removed(tmp_path, rules, secret_map):
    src = tmp_path / "in.pptx"
    make_pptx(src, secret_map)
    ct = ('<Override PartName="/ppt/tags/tag1.xml" '
          'ContentType="application/vnd.openxmlformats-officedocument.presentationml.tags+xml"/>')
    rewrite_zip(src, {"[Content_Types].xml": lambda x: x.replace("</Types>", ct + "</Types>")},
                add={"ppt/tags/tag1.xml": '<p:tagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/'
                                         f'2006/main"><p:tag name="SRC" val="{PATH}"/></p:tagLst>'})
    out = tmp_path / "out.pptx"
    process_file(src, out, rules)
    assert ooxml_leaks(out, ["suzuki.ichiro", "Yamada_case"]) == {}
