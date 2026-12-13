"""Word のコンテンツコントロールの名前・タグ・選択肢、文書変数、旧式フォームの既定値に入った電話番号等
（書式パターン）（108周目）。属性の値なので、全パートの掃除（値そのものだけ）では残り、マスク後検査も見ていなかった。"""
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


def _docx(path):
    d = docx.Document()
    d.add_paragraph("本文")
    d.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    body = (f'<w:sdt><w:sdtPr><w:alias w:val="担当 {PHONE}"/><w:tag w:val="tel {PHONE}"/>'
            f'<w:dropDownList><w:listItem w:displayText="代表 {PHONE}" w:value="{PHONE}"/></w:dropDownList></w:sdtPr>'
            '<w:sdtContent><w:p><w:r><w:t>欄</w:t></w:r></w:p></w:sdtContent></w:sdt>'
            '<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Text1"/>'
            f'<w:helpText w:type="text" w:val="問合せ {PHONE}"/><w:textInput><w:default w:val="{PHONE}"/></w:textInput>'
            '</w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMTEXT </w:instrText></w:r>'
            '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>')
    parts["word/document.xml"] = parts["word/document.xml"].replace(b"<w:body>", b"<w:body>" + body.encode(), 1)
    parts["word/settings.xml"] = parts["word/settings.xml"].replace(
        b"</w:settings>", f'<w:docVars><w:docVar w:name="tel" w:val="{PHONE}"/></w:docVars></w:settings>'.encode())
    with zipfile.ZipFile(path, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    return path


def test_patterns_in_control_attrs_are_masked(tmp_path):
    src = _docx(tmp_path / "in.docx")
    found = {h["location"] for h in audit_file("in.docx", src.read_bytes(), [], RULES)}
    for where in ("alias/val", "tag/val", "listItem/displayText", "listItem/value", "docVar/val",
                  "helpText/val", "default/val"):
        assert any(where in f for f in found), (where, found)
    out = tmp_path / "out.docx"
    process_file(src, out, RULES)
    with zipfile.ZipFile(out) as z:
        left = [n for n in z.namelist() if PHONE in z.read(n).decode("utf-8", "ignore")]
    assert not left
    assert audit_file("out.docx", out.read_bytes(), [], RULES) == []
