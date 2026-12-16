"""「マスク → （編集）→ 元に戻す」を通すテスト用の補助"""
import html
import re
import zipfile
from pathlib import Path

from mask_tool import last_restore_table, process_file
from restore_tool import load_table, restore_file
import json

TOKEN = re.compile(r"《[^《》]*?[0-9０-９]+[ 　]*》")


def all_text(path) -> str:
    with zipfile.ZipFile(path) as z:
        return "\n".join(html.unescape(z.read(n).decode("utf-8", "ignore")) for n in z.namelist()
                         if n.endswith((".xml", ".rels", ".vml")))


def mask(src: Path, rules, tmp_path: Path):
    """戻り値: (マスク済みファイル, 対応表)。対応表は保存→読込と同じく JSON を通す"""
    out = tmp_path / ("masked" + src.suffix)
    process_file(src, out, rules, restorable=True)
    table = last_restore_table()
    assert table is not None
    return out, load_table(json.dumps(table, ensure_ascii=False).encode("utf-8"))


def roundtrip(src: Path, rules, tmp_path: Path, edit=None, original="same"):
    """マスク → edit(マスク済みファイル) → 戻す。戻り値: (戻したファイル, 結果, マスク済みファイル)"""
    masked, table = mask(src, rules, tmp_path)
    if edit:
        edit(masked)
    restored = tmp_path / ("restored" + src.suffix)
    report = restore_file(src if original == "same" else original, masked, table, restored)
    return restored, report, masked
