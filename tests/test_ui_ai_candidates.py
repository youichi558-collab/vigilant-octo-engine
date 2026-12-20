"""ブラウザで画面を操作する確認: AI候補（試作）の表示。

未導入のときは「未導入」と出る。入っているときは候補の一覧に「AI候補」の行が増え、件数が出る。
チェックを付けてマスク実行すると、その語がダウンロードしたファイルから消える。
"""
import pytest

import ner_candidates as nc
from test_ui_browser import FILES, SAMPLES, _payload, _visible, browser, server  # noqa: F401

pytestmark = pytest.mark.skipif(not FILES, reason="samples/files が無い")
NAME = "07_打合せメモ.txt"


def _open(server, browser):
    ctx = browser.new_context(accept_downloads=True, viewport={"width": 1400, "height": 1000})
    page = ctx.new_page()
    page.goto(server)
    page.set_input_files("#fileInput", _payload(SAMPLES / "files" / NAME))
    page.wait_for_function("() => document.getElementById('autoScanLoading').style.display === 'none'", timeout=60000)
    return ctx, page


def test_note_says_not_installed(server, browser):
    ctx, page = _open(server, browser)
    try:
        assert page.is_visible("#aiCandNote")
        assert "未導入" in page.text_content("#aiCandNote")
        assert "AI候補)" not in page.text_content("#autoScanList")
    finally:
        ctx.close()


def test_ai_candidate_is_listed_and_masked(server, browser, monkeypatch, tmp_path):
    monkeypatch.setattr(nc, "find", lambda texts, known=None: {
        "state": "ready", "message": "AI候補: 1件を追加",
        "candidates": [{"value": "北斗制御サービス", "label": nc.COMPANY_LABEL}]})
    ctx, page = _open(server, browser)
    try:
        assert "AI候補: 1件を追加" in page.text_content("#aiCandNote")
        item = page.locator("#autoScanList .candidate-item", has_text="AI候補").first
        assert item.count() == 1
        # AI候補も、ほかの候補と同じく最初からチェックが付いている（利用者の判断。漏れにくい方を取る）
        assert item.locator("input[type=checkbox]").is_checked()
        page.click("#btnProcess")
        page.wait_for_function("() => document.getElementById('downloadLink').offsetParent !== null"
                               " || document.getElementById('errorBox').offsetParent !== null", timeout=60000)
        assert not _visible(page, "#errorBox"), page.text_content("#errorBox")
        with page.expect_download() as dl:
            page.click("#downloadLink")
        out = tmp_path / "out.txt"
        dl.value.save_as(out)
        assert "北斗制御サービス" not in out.read_text(encoding="utf-8")
    finally:
        ctx.close()


def test_note_is_cleared_when_file_changes(server, browser, monkeypatch):
    monkeypatch.setattr(nc, "find", lambda texts, known=None: {"state": "error", "message": "AI候補の検出に失敗しました", "candidates": []})
    ctx, page = _open(server, browser)
    try:
        assert "失敗" in page.text_content("#aiCandNote")
        page.set_input_files("#fileInput", _payload(SAMPLES / "files" / "06_監視画面.png"))
        page.wait_for_function("() => document.getElementById('aiCandNote').style.display === 'none'", timeout=30000)
    finally:
        ctx.close()
