"""ブラウザで画面を操作する確認: PDF のページ送り（前へ／次へ）と、マスク後のプレビュー。

プレビューは保存しない。PDF・画像はマスク後のページの絵、ほかは変わった文字の一覧が出る。
"""
import pytest

from test_ui_browser import FILES, SAMPLES, _hidden, _payload, _visible, _wait_preview, browser, server  # noqa: F401

pytestmark = pytest.mark.skipif(not FILES, reason="samples/files が無い")


def _open(server, browser, name, width=1400):
    ctx = browser.new_context(accept_downloads=True, viewport={"width": width, "height": 1000})
    page = ctx.new_page()
    page.errors = []
    page.on("pageerror", lambda e: page.errors.append(str(e)))
    page.goto(server)
    page.set_input_files("#importConfig", _payload(SAMPLES / "サンプル値.json", "application/json"))
    page.wait_for_function("() => document.getElementById('configMsg').textContent.includes('読み込みました')")
    page.set_input_files("#fileInput", _payload(SAMPLES / "files" / name))
    page.wait_for_function("() => !document.getElementById('btnPreview').disabled", timeout=60000)
    return ctx, page


def _wait_idle(page):
    page.wait_for_function("() => !document.getElementById('btnPreview').disabled", timeout=60000)


def test_pdf_prev_next_buttons(server, browser):
    """PDF は「前へ」「次へ」でページを送れる。端では押せない"""
    ctx, page = _open(server, browser, "04_図面_レイヤー入り.pdf")
    try:
        assert "2" in page.text_content("#pageTotalLabel")
        assert page.is_disabled("#prevPageBtn") and not page.is_disabled("#nextPageBtn")
        first = page.get_attribute("#pagePreviewList img", "src")
        page.click("#nextPageBtn")
        _wait_idle(page)
        assert page.input_value("#pageNumInput") == "2"
        assert page.get_attribute("#pagePreviewList img", "src") != first
        assert page.is_disabled("#nextPageBtn") and not page.is_disabled("#prevPageBtn")
        page.click("#prevPageBtn")
        _wait_idle(page)
        assert page.input_value("#pageNumInput") == "1"
        assert page.get_attribute("#pagePreviewList img", "src") == first
        # 範囲外の番号を入れて読み込むと、出したページの番号に直る（前へ・次へがそこから数える）
        page.fill("#pageNumInput", "99")
        page.click("#loadPageBtn")
        _wait_idle(page)
        assert page.input_value("#pageNumInput") == "2" and page.is_disabled("#nextPageBtn")
        assert not page.errors
    finally:
        ctx.close()


@pytest.mark.parametrize("width", [1400, 800])
def test_pdf_mask_preview(server, browser, width):
    """PDF のプレビュー: 保存せずにマスク後のページの絵が出て、ページを送れる。その後の実行もできる"""
    ctx, page = _open(server, browser, "04_図面_レイヤー入り.pdf", width)
    downloads = []
    page.on("download", lambda d: downloads.append(d))
    try:
        original = page.get_attribute("#pagePreviewList img", "src")
        page.click("#btnPreview")
        page.wait_for_selector("#maskPreviewImg", state="visible", timeout=60000)
        _wait_idle(page)
        assert not downloads and not _visible(page, "#resultBox"), "プレビューで保存・完了表示が出た"
        assert "残存は検出されませんでした" in page.text_content("#maskPreviewStatus")
        shown = page.get_attribute("#maskPreviewImg", "src")
        assert shown.startswith("data:image/") and shown != original, "マスク後の絵が原本と同じ"
        assert page.text_content("#maskPreviewPageLabel").startswith("1 / 2")
        page.click("#maskNextBtn")
        page.wait_for_function("() => document.getElementById('maskPreviewPageLabel').textContent.startsWith('2 / 2')")
        assert page.get_attribute("#maskPreviewImg", "src") != shown
        assert page.is_disabled("#maskNextBtn")
        assert page.evaluate("document.documentElement.scrollWidth <= document.documentElement.clientWidth")
        # 閉じる
        page.click("#maskPreviewClose")
        assert not _visible(page, "#maskPreviewBox")
        # プレビューの後でも、そのままマスク実行できる（プレビューは消える）
        page.click("#btnPreview")
        page.wait_for_selector("#maskPreviewImg", state="visible", timeout=60000)
        _wait_idle(page)
        page.click("#btnProcess")
        page.wait_for_selector("#resultBox.visible", timeout=60000)
        assert not _visible(page, "#maskPreviewBox")
        assert not page.errors
    finally:
        ctx.close()


@pytest.mark.parametrize("name", ["01_納入仕様書.docx", "02_設備台帳.xlsx", "03_提案書.pptx", "07_打合せメモ.txt"])
def test_office_mask_preview_lists_changes(server, browser, name):
    """Office・テキストのプレビュー: 変わった所の一覧（場所・前・後）が出る。「後」に元の値は無い"""
    ctx, page = _open(server, browser, name)
    try:
        page.click("#btnPreview")
        page.wait_for_selector("#maskPreviewBox", state="visible", timeout=60000)
        _wait_idle(page)
        rows = page.eval_on_selector_all("#maskPreviewChanges tbody tr",
                                         "a => a.map(r => [...r.children].map(c => c.textContent))")
        assert rows, "変わった所の一覧が空"
        befores = " ".join(r[1] for r in rows)
        afters = " ".join(r[2] for r in rows)
        assert "瑞穂野ケミカル" in befores and "《" in afters
        for v in ("瑞穂野ケミカル", "霧島"):
            assert v not in afters, f"{v} が「マスク後」に出ている"
        assert all(r[0] for r in rows)
        assert not _visible(page, "#maskPreviewImg") and not _visible(page, "#resultBox")
        assert not page.errors
    finally:
        ctx.close()


def test_image_mask_preview(server, browser):
    """画像のプレビュー: マスク後の絵が出る。「残存なし」とは書かない"""
    ctx, page = _open(server, browser, "06_監視画面.png")
    try:
        _wait_preview(page)
        page.click("#btnPreview")
        page.wait_for_selector("#maskPreviewImg", state="visible", timeout=60000)
        status = page.text_content("#maskPreviewStatus")
        assert "検査できません" in status and "検出されませんでした" not in status
        assert not _visible(page, "#maskPreviewNav")
    finally:
        ctx.close()


def test_preview_cleared_when_file_changes(server, browser):
    """別のファイルを選び直したら、前のファイルのプレビューは消える"""
    ctx, page = _open(server, browser, "07_打合せメモ.txt")
    try:
        page.click("#btnPreview")
        page.wait_for_selector("#maskPreviewBox", state="visible", timeout=60000)
        page.set_input_files("#fileInput", _payload(SAMPLES / "files" / "08_設備一覧_ShiftJIS.csv"))
        _wait_idle(page)
        assert not _visible(page, "#maskPreviewBox")
    finally:
        ctx.close()


def test_preview_error_is_shown(server, browser):
    """値も候補も無いときは、プレビューでも理由が出る"""
    ctx = browser.new_context(viewport={"width": 1400, "height": 1000})
    page = ctx.new_page()
    try:
        page.goto(server)
        page.set_input_files("#fileInput", {"name": "empty.txt", "mimeType": "text/plain", "buffer": "こんにちは".encode()})
        page.wait_for_function("() => !document.getElementById('btnPreview').disabled", timeout=60000)
        page.evaluate("document.querySelectorAll('.left-panel input[type=checkbox]:checked').forEach(e => e.click())")
        page.click("#btnPreview")
        page.wait_for_selector("#errorBox.visible", timeout=30000)
        assert not _visible(page, "#maskPreviewBox")
    finally:
        ctx.close()
