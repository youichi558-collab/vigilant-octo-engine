"""Word・Excel に埋め込んだ別ファイル（Word に貼った Excel 表など）。
PowerPoint は中までマスクする（test_pptx.py）。Word は中身が残る（漏れ）、Excel は黙って消える（欠落）。"""
import zipfile

import pytest

from builders import make_docx, make_xlsx
from leak_check import ooxml_leaks
from mask_tool import process_file


PKG = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"


def _add_embedding(path, part, maker, tmp_path, secret_map, owner, owner_rels):
    """実際の埋め込みと同じく、本文（またはシート）から関連付けで参照させる"""
    inner = maker(tmp_path / ("inner" + part[part.rfind("."):]), secret_map)
    import posixpath
    target = posixpath.relpath(part, posixpath.dirname(owner))
    ext = part[part.rfind(".") + 1:]
    ctype = {"xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
             "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}[ext]
    rel = f'<Relationship Id="rIdEmb1" Type="{PKG}" Target="{target}"/>'
    empty_rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    with zipfile.ZipFile(path) as z:
        items = {n: z.read(n) for n in z.namelist()}
    rels = items.get(owner_rels, empty_rels.encode()).decode()
    items[owner_rels] = rels.replace("</Relationships>", rel + "</Relationships>").encode()
    ct = items["[Content_Types].xml"].decode()
    items["[Content_Types].xml"] = ct.replace(
        "</Types>", f'<Override PartName="/{part}" ContentType="{ctype}"/></Types>').encode()
    items[part] = inner.read_bytes()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, d in items.items():
            z.writestr(n, d)


def _embedded_parts(path):
    with zipfile.ZipFile(path) as z:
        return [n for n in z.namelist() if "/embeddings/" in n]


@pytest.mark.xfail(strict=True, reason="未対応: Word の word/embeddings/ の中身をマスクしない")
def test_docx_embedded_xlsx(tmp_path, secrets, rules):
    secret_map = dict(zip(("company", "person", "phone", "equip"), secrets))
    src = make_docx(tmp_path / "in.docx", secret_map)
    _add_embedding(src, "word/embeddings/Microsoft_Excel_Worksheet.xlsx", make_xlsx, tmp_path, secret_map,
                   "word/document.xml", "word/_rels/document.xml.rels")
    out = tmp_path / "out.docx"
    process_file(src, out, rules)
    assert _embedded_parts(out)  # 埋め込みは残っている（消えたのではなく、中がマスクされている）
    assert ooxml_leaks(out, secrets) == {}


def test_xlsx_embedded_docx_does_not_leak(tmp_path, secrets, rules):
    """Excel は保存時に埋め込みを落とすので漏れはしない（ただし欠落。下の xfail 参照）"""
    secret_map = dict(zip(("company", "person", "phone", "equip"), secrets))
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    _add_embedding(src, "xl/embeddings/Microsoft_Word_Document.docx", make_docx, tmp_path, secret_map,
                   "xl/worksheets/sheet1.xml", "xl/worksheets/_rels/sheet1.xml.rels")
    out = tmp_path / "out.xlsx"
    process_file(src, out, rules)
    assert ooxml_leaks(out, secrets) == {}


@pytest.mark.xfail(strict=True, reason="未対応: Excel の埋め込みは保存時に消えるが、警告が出ない（欠落が分からない）")
def test_xlsx_embedded_dropped_with_warning(tmp_path, secrets, rules):
    secret_map = dict(zip(("company", "person", "phone", "equip"), secrets))
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    _add_embedding(src, "xl/embeddings/Microsoft_Word_Document.docx", make_docx, tmp_path, secret_map,
                   "xl/worksheets/sheet1.xml", "xl/worksheets/_rels/sheet1.xml.rels")
    warnings = process_file(src, tmp_path / "out.xlsx", rules)
    assert _embedded_parts(tmp_path / "out.xlsx") or any("埋め込み" in w for w in warnings)
