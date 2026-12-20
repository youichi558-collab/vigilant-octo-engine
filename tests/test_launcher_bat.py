"""Windows 用の .bat が、コマンドプロンプトで読み違えられない形になっているか。

実機で、日本語の rem 行の途中が命令として実行された（「'...' is not recognized as an internal or external command」）。
説明は rem に書かず、exit /b より後ろ（実行されない所）に置く。改行は .gitattributes で CRLF にして取り出す。
"""
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
BATS = sorted(ROOT.glob("*.bat"))


def _executed_lines(path):
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        out.append(line)
        if line.strip().lower().startswith("exit /b") and not line.startswith(" "):
            break
    return out


@pytest.mark.parametrize("bat", BATS, ids=lambda p: p.name)
def test_no_japanese_in_rem_lines(bat):
    bad = [ln for ln in _executed_lines(bat) if ln.strip().lower().startswith("rem") and not ln.isascii()]
    assert not bad, bad


@pytest.mark.parametrize("bat", BATS, ids=lambda p: p.name)
def test_executed_lines_are_short(bat):
    """長い日本語の行は、読み込みの区切りで文字が割れて読み違えられやすい"""
    assert not [ln for ln in _executed_lines(bat) if len(ln.encode("utf-8")) > 160]


def test_bat_is_checked_out_with_crlf():
    assert "*.bat text eol=crlf" in (ROOT / ".gitattributes").read_text(encoding="utf-8")
    assert len(BATS) >= 2
