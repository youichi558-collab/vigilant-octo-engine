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
