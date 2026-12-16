"""マスクした Word を、編集された後で元の値に戻す"""
import re
import zipfile

import docx
import pytest

from app import build_literal_rules
from builders import make_docx, rewrite_zip
from conftest import COMPANY, EQUIP, PERSON, PHONE, SECRETS
from mask_tool import MaskRule
from restore_helpers import TOKEN, all_text, mask, roundtrip
from restore_tool import load_table, restore_file

SEC = {"company": COMPANY, "person": PERSON, "phone": PHONE, "equip": EQUIP}


def lit(*values):
    return build_literal_rules([(v, "《マスク》") for v in values])


def body(path):
    return [p.text for p in docx.Document(path).paragraphs]


def simple(tmp_path, *lines):
    d = docx.Document()
    for line in lines:
        d.add_paragraph(line)
    src = tmp_path / "in.docx"
    d.save(src)
    return src


def edit_xml(path, fn, part="word/document.xml"):
    rewrite_zip(path, {part: fn})


def test_roundtrip_unedited(tmp_path, rules):
    src = make_docx(tmp_path / "in.docx", SEC)
    restored, report, masked = roundtrip(src, rules, tmp_path)
    assert TOKEN.search(all_text(masked))
    assert report["problems"] == []
    assert report["restored"] > 5
    assert not re.search(r"《[^《》]*》", all_text(restored))
    a, b = docx.Document(src), docx.Document(restored)
    assert [p.text for p in a.paragraphs] == [p.text for p in b.paragraphs]
    assert a.tables[0].cell(0, 1).text == b.tables[0].cell(0, 1).text == PHONE
    for attr in ("header", "footer", "first_page_header"):
        assert getattr(a.sections[0], attr).paragraphs[0].text == getattr(b.sections[0], attr).paragraphs[0].text
    for attr in ("title", "subject", "keywords", "comments", "category", "author", "last_modified_by"):
        assert getattr(a.core_properties, attr) == getattr(b.core_properties, attr), attr
    with zipfile.ZipFile(restored) as z:
        assert f"表題欄 {EQUIP}" in z.read("word/document.xml").decode("utf-8")
        app = z.read("docProps/app.xml").decode("utf-8")
        assert f"<Company>{COMPANY}</Company>" in app and f"<Manager>{PERSON}</Manager>" in app


def test_edits_kept(tmp_path):
    src = simple(tmp_path, f"納入先: {COMPANY} 御中", f"担当: {PERSON}")

    def edit(path):
        d = docx.Document(path)
        d.paragraphs[0].runs[0].text = d.paragraphs[0].runs[0].text.replace("納入先", "お届け先")
        d.add_paragraph("追記: 納期は来月です")
        t = d.add_table(rows=1, cols=1)
        t.cell(0, 0).text = "追加の表 " + d.paragraphs[1].text.split(" ")[-1]
        d.save(path)
    restored, report, _ = roundtrip(src, lit(COMPANY, PERSON), tmp_path, edit)
    assert body(restored) == [f"お届け先: {COMPANY} 御中", f"担当: {PERSON}", "追記: 納期は来月です"]
    assert docx.Document(restored).tables[0].cell(0, 0).text == f"追加の表 {PERSON}"
    assert report["problems"] == []


def test_token_moved_copied_and_deleted(tmp_path):
    src = simple(tmp_path, f"納入先: {COMPANY}", f"担当: {PERSON}", "末尾")

    def edit(path):
        d = docx.Document(path)
        company, person = d.paragraphs[0].text.split(": ")[1], d.paragraphs[1].text.split(": ")[1]
        d.paragraphs[1].runs[0].text = "担当は削除"      # 人の目印を消す
        for r in d.paragraphs[1].runs[1:]:
            r.text = ""
        d.paragraphs[2].runs[0].text = f"{company} と {company}"  # 会社の目印を写して増やす
        assert person
        d.save(path)
    restored, report, _ = roundtrip(src, lit(COMPANY, PERSON), tmp_path, edit)
    assert body(restored) == [f"納入先: {COMPANY}", "担当は削除", f"{COMPANY} と {COMPANY}"]
    assert report["problems"] == []
    assert any("編集後のファイルに無かった番号" in n and "《マスク" in n for n in report["notes"])


def test_split_token(tmp_path):
    src = simple(tmp_path, f"納入先: {COMPANY} 御中")

    def edit(path):
        edit_xml(path, lambda x: re.sub(r"《マスク(\d+)》", lambda m: '《マ</w:t></w:r><w:proofErr w:type="spellStart"/>'
                                        f'<w:r><w:rPr><w:b/></w:rPr><w:t>スク</w:t></w:r><w:r><w:t>{m.group(1)}》', x))
    restored, report, masked = roundtrip(src, lit(COMPANY), tmp_path, edit)
    assert "《マ</w:t>" in zipfile.ZipFile(masked).read("word/document.xml").decode("utf-8")
    assert body(restored) == [f"納入先: {COMPANY} 御中"]
    assert report["problems"] == []


@pytest.mark.parametrize("form", ["《マスク１》", "《マスク 1》", "《 マスク1 》", "《マスク　1》"])
def test_mangled_tokens_restored(tmp_path, form):
    src = simple(tmp_path, f"納入先: {COMPANY} 御中")
    restored, report, _ = roundtrip(src, lit(COMPANY), tmp_path,
                                    lambda p: edit_xml(p, lambda x: x.replace("《マスク1》", form)))
    assert body(restored) == [f"納入先: {COMPANY} 御中"]
    assert report["problems"] == []


@pytest.mark.parametrize("form,word", [("《会社1》", "名前が変わっている"), ("《Company 1》", "名前が変わっている"),
                                       ("《1》", "名前が変わっている"), ("《マスク》", "番号の無い目印"),
                                       ("マスク1", "かっこ《》の無い"), ("《マスク99》", "対応表にありません")])
def test_tokens_not_restored_are_listed(tmp_path, form, word):
    src = simple(tmp_path, f"納入先: {COMPANY} 御中", f"控え: {COMPANY}")

    def edit(path):
        edit_xml(path, lambda x: x.replace("《マスク1》", form, 1))
    restored, report, _ = roundtrip(src, lit(COMPANY), tmp_path, edit)
    assert body(restored) == [f"納入先: {form} 御中", f"控え: {COMPANY}"]
    assert len(report["problems"]) == 1 and word in report["problems"][0] and "本文" in report["problems"][0]
    if form in ("《会社1》", "《Company 1》", "《1》"):
        assert "番号1は対応表にあります" in report["problems"][0]


def test_special_characters(tmp_path):
    value = "A&B<C>\"D'株式会社"
    src = simple(tmp_path, f"納入先: {value} 御中")
    d = docx.Document(src)
    d.core_properties.title = value
    d.save(src)
    restored, report, masked = roundtrip(src, lit(value), tmp_path)
    assert "A&B" not in all_text(masked)
    assert body(restored) == [f"納入先: {value} 御中"]
    assert docx.Document(restored).core_properties.title == value
    assert report["problems"] == []


def test_prefix_label(tmp_path):
    src = simple(tmp_path, "住所 〒100-0005 東京都")
    rules = [MaskRule(re.compile(r"〒\d{3}-\d{4}"), "〒《郵便番号》")]
    restored, report, masked = roundtrip(src, rules, tmp_path)
    assert body(masked) == ["住所 〒《郵便番号1》 東京都"]
    assert body(restored) == ["住所 〒100-0005 東京都"]


def test_nested_originals(tmp_path):
    src = simple(tmp_path, "瑞穂野")
    masked, table = mask(src, lit("瑞穂野"), tmp_path)
    table["entries"] = {"1": {"original": "外《マスク2》側", "kind": "マスク", "prefix": "", "suffix": ""},
                        "2": {"original": "内", "kind": "マスク", "prefix": "", "suffix": ""}}
    out = tmp_path / "r.docx"
    report = restore_file(src, masked, table, out)
    assert body(out) == ["外内側"]


def test_existing_brackets_untouched(tmp_path):
    """本文にもとからある《…》（ルビ・注の書き方）は書き換えない"""
    src = simple(tmp_path, f"《注1》 {COMPANY} 《マスク5》 《重要》")
    restored, report, _ = roundtrip(src, lit(COMPANY), tmp_path)
    assert body(restored) == [f"《注1》 {COMPANY} 《マスク5》 《重要》"]
    # 対応表に無い番号の目印として知らされる（黙って残さない）
    assert any("《マスク5》" in p for p in report["problems"])


def test_authors_restored(tmp_path):
    src = simple(tmp_path, "本文")
    d = docx.Document(src)
    d.core_properties.author = "佐藤花子"
    d.core_properties.last_modified_by = "佐藤花子"
    d.save(src)
    restored, report, masked = roundtrip(src, lit(COMPANY), tmp_path)
    assert "佐藤花子" not in all_text(masked)
    assert docx.Document(restored).core_properties.author == "佐藤花子"


def test_untouched_parts_are_byte_identical(tmp_path):
    src = make_docx(tmp_path / "in.docx", SEC)
    restored, _, masked = roundtrip(src, lit(COMPANY), tmp_path)
    with zipfile.ZipFile(masked) as a, zipfile.ZipFile(restored) as b:
        assert a.namelist() == b.namelist()
        assert a.read("word/styles.xml") == b.read("word/styles.xml")


def test_bad_inputs(tmp_path):
    src = simple(tmp_path, f"納入先: {COMPANY}")
    masked, table = mask(src, lit(COMPANY), tmp_path)
    for bad in (b"not json", b"{}", b'{"format": "mask-restore-table"}', b'[1]',
                '{"format": "mask-restore-table", "entries": {"x": {}}}'.encode()):
        with pytest.raises(ValueError, match="対応表"):
            load_table(bad)
    pdf = tmp_path / "a.pdf"
    pdf.write_bytes(b"%PDF-1.4")
    with pytest.raises(ValueError, match="Word"):
        restore_file(src, pdf, table, tmp_path / "o.pdf")
    broken = tmp_path / "b.docx"
    broken.write_bytes(b"not a zip")
    with pytest.raises(ValueError, match="開けません"):
        restore_file(src, broken, table, tmp_path / "o.docx")
    import openpyxl
    x = tmp_path / "x.docx"
    openpyxl.Workbook().save(tmp_path / "x.xlsx")
    x.write_bytes((tmp_path / "x.xlsx").read_bytes())
    with pytest.raises(ValueError, match="合っていません"):
        restore_file(src, x, table, tmp_path / "o.docx")


def test_wrong_table_reported(tmp_path):
    """別のファイルの対応表を読ませた: 対応表に無い番号は一覧に出る"""
    a = simple(tmp_path, f"A {COMPANY} {PERSON} {PHONE}")
    masked, _ = mask(a, lit(COMPANY, PERSON, PHONE), tmp_path)
    other_dir = tmp_path / "o"
    other_dir.mkdir()
    b = simple(other_dir, "B 別件")
    _, other_table = mask(b, lit("別件"), other_dir)
    report = restore_file(a, masked, other_table, tmp_path / "r.docx")
    assert sum("対応表にありません" in p for p in report["problems"]) >= 2
