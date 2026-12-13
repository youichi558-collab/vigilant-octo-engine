"""動画・音声の埋め込み情報（曲名・作成者・コメント等のタグ）に入った値（102周目）。
再生画面に出ないが文字のまま残っていた。映像・話し声はマスクできない（知らせる）が、タグは取り除く。"""
import struct
import sys
import zipfile
from pathlib import Path

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules  # noqa: E402
from builders import make_pptx, put_media  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

SECRETS = {"company": "架空商事", "person": "山田花子", "phone": "03-1111-2222", "equip": "EQ-9"}
NAME = "鈴木一郎"
VALUES = [*SECRETS.values(), NAME]
RULES = build_literal_rules([(v, "《マスク》") for v in VALUES])


def _mp3():
    frame = b"\x01\xff\xfe" + NAME.encode("utf-16-le")
    tag = b"TIT2" + struct.pack(">I", len(frame)) + b"\x00\x00" + frame
    size = len(tag)
    syncsafe = bytes([(size >> 21) & 0x7F, (size >> 14) & 0x7F, (size >> 7) & 0x7F, size & 0x7F])
    v1 = b"TAG" + NAME.encode("cp932").ljust(125, b"\x00")
    return b"ID3\x03\x00\x00" + syncsafe + tag + b"\xff\xfb\x90\x00" + bytes(400) + v1


def _wav():
    fmt = b"fmt " + struct.pack("<IHHIIHH", 16, 1, 1, 8000, 8000, 1, 8)
    data = b"data" + struct.pack("<I", 100) + bytes(100)
    inam = NAME.encode("cp932") + b"\x00\x00"  # 偶数の長さ（奇数なら埋め草の1バイトが要る）
    info = b"INFO" + b"INAM" + struct.pack("<I", len(inam)) + inam
    lst = b"LIST" + struct.pack("<I", len(info)) + info
    body = b"WAVE" + fmt + lst + data
    return b"RIFF" + struct.pack("<I", len(body)) + body


def _atom(typ, payload):
    return struct.pack(">I", 8 + len(payload)) + typ + payload


def _mp4():
    udta = _atom(b"udta", _atom(b"\xa9nam", NAME.encode("utf-8")))
    moov = _atom(b"moov", _atom(b"mvhd", bytes(100)) + udta)
    return _atom(b"ftyp", b"isom\x00\x00\x02\x00isom") + moov + _atom(b"mdat", bytes(200))


@pytest.mark.parametrize("name,data,ctype", [
    ("a.mp3", _mp3(), "audio/mpeg"),
    ("a.wav", _wav(), "audio/wav"),
    ("a.mp4", _mp4(), "video/mp4"),
], ids=["mp3", "wav", "mp4"])
def test_av_tags_are_removed(tmp_path, name, data, ctype):
    src = make_pptx(tmp_path / "in.pptx", SECRETS)
    part = put_media(src, name, data, ctype)
    assert any(h["location"].startswith("動画・音声") for h in audit_file("in.pptx", src.read_bytes(), VALUES)), "元ファイルの検査で見つかる"
    out = tmp_path / "out.pptx"
    warnings = process_file(src, out, RULES)
    assert not ooxml_leaks(out, VALUES)
    assert any("動画・音声の埋め込み情報" in w for w in warnings), warnings
    assert any("動画・音声はマスクできない" in w for w in warnings), warnings  # 中身が残ることは今まで通り知らせる
    assert not [h for h in audit_file("out.pptx", out.read_bytes(), VALUES) if h["location"].startswith("動画・音声")]
    with zipfile.ZipFile(out) as z:
        new = z.read(part)
    if name.endswith(".mp4"):
        assert len(new) == len(data) and new[4:8] == b"ftyp"  # 大きさを変えない（再生位置の表がずれない）
    if name.endswith(".wav"):
        assert new[:4] == b"RIFF" and struct.unpack("<I", new[4:8])[0] == len(new) - 8 and b"data" in new
