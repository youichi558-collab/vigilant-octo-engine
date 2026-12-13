"""Base64 の中の圧縮データ（gzip の H4sI…・zlib の eJ…）と UTF-16 の値（118周目）。
ログ・設定・JSON によくある形で、ツールのマスク・検査にも独立チェックにも掛からなかった。"""
import base64
import gzip
import json
import sys
import zlib
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from leak_check import find_in_text  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

NAME = "鈴木一郎"
RULES = build_literal_rules([(NAME, "《マスク》")])
PAYLOAD = json.dumps({"user": NAME}, ensure_ascii=False).encode("utf-8")
CASES = {
    "gzip": ("blob=" + base64.b64encode(gzip.compress(PAYLOAD)).decode(), gzip.decompress),
    "zlib": ("blob=" + base64.b64encode(zlib.compress(PAYLOAD)).decode(), zlib.decompress),
    "utf16": ("x=" + base64.b64encode(NAME.encode("utf-16-le")).decode(), None),
}


@pytest.mark.parametrize("kind", list(CASES))
def test_value_in_compressed_or_utf16_base64(tmp_path, kind):
    text, inflate = CASES[kind]
    assert find_in_text(text, [NAME]), "独立チェックが元の値を読める"
    src = tmp_path / "in.txt"
    src.write_text(text, encoding="utf-8")
    assert audit_file("in.txt", src.read_bytes(), [NAME])
    out = tmp_path / "out.txt"
    process_file(src, out, RULES)
    masked = out.read_text(encoding="utf-8")
    assert not find_in_text(masked, [NAME]), masked
    assert audit_file("out.txt", out.read_bytes(), [NAME]) == []
    if inflate:  # 同じ形（圧縮して Base64）で書き直されていて、戻すとマスク後の値になる
        raw = inflate(base64.b64decode(masked.split("=", 1)[1]))
        assert json.loads(raw.decode("utf-8")) == {"user": "《マスク》"}
