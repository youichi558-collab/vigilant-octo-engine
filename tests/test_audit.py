"""マスク後検査: 残っていれば必ず指摘すること（安全網が機能しているか）"""
import pytest

from builders import make_docx, make_pdf, make_xlsx
from mask_tool import audit_file, audit_pdf


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


@pytest.mark.parametrize("maker,name", [(make_docx, "x.docx"), (make_xlsx, "x.xlsx")])
def test_audit_flags_unmasked_ooxml(tmp_path, secrets, secret_map, maker, name):
    path = maker(tmp_path / name, secret_map)
    flagged = audit_file(name, path.read_bytes(), literal_texts=secrets)
    found = " ".join(h for f in flagged for h in f["hits"])
    for s in secrets:
        assert s[:20].replace(" ", "") in found.replace(" ", ""), f"{s} を指摘していない"
    assert any("文書プロパティ" in f["location"] for f in flagged)


def test_audit_flags_unmasked_pdf(tmp_path, secrets, secret_map):
    path = make_pdf(tmp_path / "x.pdf", secret_map)
    flagged = audit_pdf(path, literal_texts=secrets)
    assert {f["page"] for f in flagged} == {0, 1, 2}  # 0 = 文書情報


def test_audit_clean_after_mask(tmp_path, rules, secrets, secret_map):
    from mask_tool import process_file
    for maker, name in ((make_docx, "x.docx"), (make_xlsx, "x.xlsx"), (make_pdf, "x.pdf")):
        src = maker(tmp_path / name, secret_map)
        out = tmp_path / ("out_" + name)
        process_file(src, out, rules, line_texts=secrets if name.endswith(".pdf") else None)
        if name.endswith(".pdf"):
            assert audit_pdf(out, secrets, rules) == []
        else:
            assert audit_file(name, out.read_bytes(), secrets, rules) == [], name


def test_audit_reports_unknown_ooxml_part(tmp_path, secrets):
    """場所ごとの検査が知らないパートに残った値も「内部データ」として指摘する"""
    from builders import add_custom_props
    from docx import Document
    doc = Document()
    doc.add_paragraph("本文")
    path = tmp_path / "x.docx"
    doc.save(str(path))
    from builders import rewrite_zip
    rewrite_zip(path, {}, add={"customXml/item9.xml": f"<root><v>{secrets[0]}</v></root>"})
    flagged = audit_file("x.docx", path.read_bytes(), literal_texts=secrets)
    assert any(f["location"] == "内部データ(customXml/item9.xml)" for f in flagged)


def test_audit_xlsx_formula_without_cache(tmp_path, secrets):
    import openpyxl
    wb = openpyxl.Workbook()
    wb.active["A1"] = '="山田"&"工業株式会社"'
    path = tmp_path / "x.xlsx"
    wb.save(str(path))
    flagged = audit_file("x.xlsx", path.read_bytes(), literal_texts=secrets)
    assert any(f["location"].endswith("(数式)") for f in flagged)


def test_audit_pdf_forms_links_attachments(tmp_path, secrets):
    import fitz
    path = tmp_path / "x.pdf"
    doc = fitz.open()
    page = doc.new_page()
    w = fitz.Widget()
    w.field_name = "customer"
    w.field_type = fitz.PDF_WIDGET_TYPE_TEXT
    w.field_value = secrets[3]
    w.rect = fitz.Rect(72, 72, 300, 92)
    page.add_widget(w)
    page.insert_link({"kind": fitz.LINK_URI, "from": fitz.Rect(72, 100, 150, 116),
                      "uri": f"https://example.com/{secrets[3]}"})
    doc.embfile_add(f"{secrets[3]}.txt", b"x")
    doc.save(str(path))
    doc.close()
    flagged = audit_pdf(path, literal_texts=[secrets[3]])
    kinds = {h.split("/")[0] for f in flagged for h in f["hits"]}
    assert {"フォーム", "リンク先", "添付ファイル"} <= kinds


def test_process_file_returns_warnings(tmp_path, rules, secrets, secret_map):
    import fitz
    from mask_tool import process_file
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    with fitz.open(str(src)) as doc:
        doc.embfile_add("memo.txt", b"x")
        doc.saveIncr()
    warnings = process_file(src, tmp_path / "out.pdf", rules)
    assert any("添付ファイル" in w for w in warnings)
    # 次のファイルの処理に前の警告が持ち越されない
    src2 = make_pdf(tmp_path / "in2.pdf", secret_map)
    assert not any("添付ファイル" in w for w in process_file(src2, tmp_path / "out2.pdf", rules))
