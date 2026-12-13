"""Word の変更履歴で削除したフィールドコード（w:delInstrText。HYPERLINK "tel:…" 等）に入った電話番号等
（書式パターン）（112周目）。削除した本文（w:delText）は前から扱っていたが、削除したフィールドコードは
全パートの掃除（値そのものだけ）にしか掛からず、マスク後検査も見ていなかった。"""
import sys
import zipfile
from pathlib import Path

import docx

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
from app import build_pattern_rules, parse_config  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
RULES = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE = "090-8765-4321"


def test_deleted_field_code_is_masked(tmp_path):
    src = tmp_path / "in.docx"
    d = docx.Document()
    d.add_paragraph("本文")
    d.save(src)
    with zipfile.ZipFile(src) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    body = ('<w:p><w:del w:id="2" w:author="a"><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r>'
            f'<w:delInstrText xml:space="preserve"> HYPERLINK "tel:{PHONE}" </w:delInstrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:del>'
            '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r></w:p>')
    parts["word/document.xml"] = parts["word/document.xml"].replace(b"<w:body>", b"<w:body>" + body.encode(), 1)
    with zipfile.ZipFile(src, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    assert any(h["location"].startswith("フィールドコード") for h in audit_file("in.docx", src.read_bytes(), [], RULES))
    out = tmp_path / "out.docx"
    process_file(src, out, RULES)
    xml = zipfile.ZipFile(out).read("word/document.xml").decode("utf-8")
    assert PHONE not in xml
    assert "> PAGE <" in xml  # 削除していないフィールドコードは元のまま（つなげて混ぜない）
    assert audit_file("out.docx", out.read_bytes(), [], RULES) == []
