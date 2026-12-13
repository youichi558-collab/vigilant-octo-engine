"""ブラウザで画面を操作する確認（人がやりがちな操作）。

test_ui_browser.py はサンプルを素直に通す。こちらは、読み込み中にすぐ実行する・
ファイルを素早く選び直す・範囲を消す・ドラッグ＆ドロップ・設定の保存→読込など、
画面の状態の受け渡しで壊れやすい操作を通す。
"""
import base64
import json
import time
import zipfile

import pytest

from test_ui_browser import (SAMPLES, _drag_region, _hidden, _payload, _visible,  # noqa: F401
                             _wait_preview, browser, server)
import check_samples

FILES = SAMPLES / "files"
CUSTOMER = check_samples.S.CUST


@pytest.fixture
def page(browser, server):
    ctx = browser.new_context(accept_downloads=True, viewport={"width": 1400, "height": 1000})
    pg = ctx.new_page()
    pg.errors = []
    pg.on("pageerror", lambda e: pg.errors.append(f"pageerror: {e}"))
    pg.goto(server)
    yield pg
    ctx.close()


def _slow(page, path, seconds):
    """そのURLへの応答を遅らせる（重いファイル・遅いPCを再現する）"""
    def handler(route):
        time.sleep(seconds)
        route.continue_()
    page.route(f"**/{path}", handler)


def _wait_loaded(page):
    _hidden(page, "#autoScanLoading")
    if _visible(page, "#imagePanel"):
        _hidden(page, "#imageLoading")
    if _visible(page, "#pagePreviewPanel"):
        _wait_preview(page)


def _run(page, tmp_path):
    page.click("#btnProcess")
    page.wait_for_function(
        "() => document.getElementById('resultBox').classList.contains('visible')"
        " || getComputedStyle(document.getElementById('errorBox')).display !== 'none'",
        timeout=180_000)
    assert not _visible(page, "#errorBox"), page.text_content("#errorBox")
    with page.expect_download() as dl:
        page.click("#downloadLink")
    out = tmp_path / dl.value.suggested_filename
    dl.value.save_as(out)
    return out


def _candidates(page):
    return page.eval_on_selector_all("#autoScanList .candidate-val-input", "a => a.map(x => x.value)")


def test_run_before_candidates_arrive(page, tmp_path):
    """候補の検出が終わる前に実行を押しても、検出されるはずの値（客先名）が漏れない。
    値を入力せず、検出候補だけに頼る使い方（初めての客先）"""
    _slow(page, "scan_candidates", 2.5)
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    # すぐ押す。押せない（読み込み中）なら、押せるようになるまで待ってから押すのが人の動き
    page.click("#btnProcess", timeout=30_000)
    page.wait_for_function(
        "() => document.getElementById('resultBox').classList.contains('visible')"
        " || getComputedStyle(document.getElementById('errorBox')).display !== 'none'",
        timeout=60_000)
    with page.expect_download() as dl:
        page.click("#downloadLink")
    out = tmp_path / "out.txt"
    dl.value.save_as(out)
    assert CUSTOMER not in out.read_text(encoding="utf-8")


def test_quick_reselect_does_not_mix_files(page):
    """ファイルを選び直したとき、前のファイルの検出結果・画像が後から届いて混ざらない"""
    _slow(page, "scan_candidates", 2.0)
    _slow(page, "extract_images", 2.0)
    page.set_input_files("#fileInput", _payload(FILES / "03_提案書.pptx"))
    page.wait_for_timeout(300)
    page.unroute("**/scan_candidates")
    page.unroute("**/extract_images")
    page.set_input_files("#fileInput", _payload(FILES / "02_設備台帳.xlsx"))
    page.wait_for_timeout(3500)  # 前のファイルの応答が届くまで待つ
    _wait_loaded(page)
    mixed_cands = _candidates(page)
    mixed_tiles = page.eval_on_selector_all("#imageGrid > div[data-part]", "a => a.map(x => x.dataset.part)")

    page.reload()
    page.set_input_files("#fileInput", _payload(FILES / "02_設備台帳.xlsx"))
    _wait_loaded(page)
    assert mixed_cands == _candidates(page)
    assert mixed_tiles == page.eval_on_selector_all("#imageGrid > div[data-part]", "a => a.map(x => x.dataset.part)")


def _fake_process(page, headers):
    def handler(route):
        route.fulfill(status=200, body=b"x", headers={
            "Content-Type": "text/plain",
            "Content-Disposition": "attachment; filename=out.txt", **headers})
    page.route("**/process", handler)


def test_audit_failure_is_not_silent(page):
    """マスク後検査がサーバーで失敗したとき、「完了」だけで黙って終わらない"""
    _fake_process(page, {})  # 検査結果のヘッダーが無い＝検査できなかった
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#btnProcess")
    page.wait_for_function("() => document.getElementById('resultBox').classList.contains('visible')")
    assert not _visible(page, "#auditOkBox")
    shown = page.inner_text("#resultBox")  # 画面に見えている文字だけ
    assert "検査" in shown and ("できません" in shown or "できなかった" in shown), shown


def test_audit_text_from_file_is_not_html(page):
    """検査結果の場所・内容（シート名など、ファイル由来の文字）をHTMLとして解釈しない"""
    flagged = [{"location": "<img src=x id=injected>シート", "hits": ["《マスク》: a&b"]}]
    hdr = base64.b64encode(json.dumps(flagged, ensure_ascii=False).encode()).decode()
    _fake_process(page, {"X-Mask-Audit": hdr})
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#btnProcess")
    page.wait_for_function("() => document.getElementById('resultBox').classList.contains('visible')")
    assert page.locator("#injected").count() == 0
    text = page.text_content("#auditList")
    assert "<img src=x id=injected>シート" in text and "a&b" in text


def test_remove_region_and_pages(page, tmp_path):
    """範囲を2ページに付け、1つを✕で消す。消した範囲は塗られず、残した範囲は塗られる"""
    page.set_input_files("#fileInput", _payload(FILES / "05_スキャン_注文書.pdf"))
    _wait_loaded(page)
    _drag_region(page, {"page": 0, "x0": 50, "y0": 470, "x1": 300, "y1": 560})
    _drag_region(page, {"page": 1, "x0": 75, "y0": 95, "x1": 385, "y1": 285})
    assert page.locator("#regionTagList .region-tag").count() == 2
    page.locator("#regionTagList .region-tag button").first.click()
    assert page.locator("#regionTagList .region-tag").count() == 1
    out = _run(page, tmp_path)
    import fitz
    from PIL import Image
    import io
    doc = fitz.open(str(out))

    def dark(pg, rect):
        pix = doc[pg].get_pixmap(dpi=36, clip=fitz.Rect(*rect))
        im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
        h = im.histogram()
        return sum(h[:40]) / max(1, sum(h))
    assert dark(1, (100, 120, 360, 270)) > 0.9   # 残した範囲（2ページ目の名刺）
    assert dark(0, (60, 500, 290, 550)) < 0.5    # 消した範囲（1ページ目の明細欄）は塗られていない


def test_text_line_check_blacks_out(page, tmp_path):
    """PDFのテキスト一覧でチェックした行が塗られる（値を何も入力しない使い方）"""
    page.set_input_files("#fileInput", _payload(FILES / "04_図面_レイヤー入り.pdf"))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    page.fill("#pageNumInput", "2")  # テキスト一覧は表示中のページの行
    page.click("#loadPageBtn")
    _wait_preview(page)
    item = page.locator("#candidateList .candidate-item", has_text="部品表").first
    item.locator("input[type=checkbox]").check()
    out = _run(page, tmp_path)
    import fitz
    assert "部品表" not in fitz.open(str(out))[1].get_text()


def test_drop_file(page, tmp_path):
    """ファイルをドラッグ＆ドロップで選ぶ"""
    data = (FILES / "07_打合せメモ.txt").read_bytes()
    page.evaluate("""([name, b64]) => {
        const bytes = Uint8Array.from(atob(b64), c => c.charCodeAt(0));
        const dt = new DataTransfer();
        dt.items.add(new File([bytes], name, {type: 'text/plain'}));
        const zone = document.getElementById('dropZone');
        zone.dispatchEvent(new DragEvent('dragover', {dataTransfer: dt, bubbles: true}));
        zone.dispatchEvent(new DragEvent('drop', {dataTransfer: dt, bubbles: true}));
    }""", ["07_打合せメモ.txt", base64.b64encode(data).decode()])
    _wait_loaded(page)
    assert "07_打合せメモ.txt" in page.text_content("#selectedFileName")
    out = _run(page, tmp_path)
    assert CUSTOMER not in out.read_text(encoding="utf-8")


def test_settings_save_and_load(page, browser, server, tmp_path):
    """設定を読み込み → 候補を1つ外し → 保存 → 新しい画面で読み込むと、同じ状態に戻る"""
    page.set_input_files("#importConfig", _payload(SAMPLES / "サンプル値.json", "application/json"))
    page.wait_for_function("() => document.getElementById('configMsg').textContent.includes('読み込みました')")
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    first = page.locator("#autoScanList .candidate-item").nth(1)
    dropped = first.locator(".candidate-val-input").input_value()
    first.locator("input[type=checkbox]").uncheck()
    with page.expect_download() as dl:
        page.click("text=💾 保存")
    saved = tmp_path / "saved.json"
    dl.value.save_as(saved)
    data = json.loads(saved.read_text(encoding="utf-8"))
    expected = json.loads((SAMPLES / "サンプル値.json").read_text(encoding="utf-8"))["values"]
    assert data["values"] == expected
    assert dropped not in [c["value"] for c in data["candidates"]]

    ctx = browser.new_context()
    p2 = ctx.new_page()
    p2.goto(server)
    p2.set_input_files("#importConfig", {"name": "s.json", "mimeType": "application/json",
                                         "buffer": saved.read_bytes()})
    p2.wait_for_function("() => document.getElementById('configMsg').textContent.includes('読み込みました')")
    values = p2.eval_on_selector_all("input[name^='val_']", "a => Object.fromEntries(a.filter(x => x.value).map(x => [x.dataset.key, x.value]))")
    assert values == expected
    ctx.close()


def test_no_page_errors(page):
    """ひととおり操作して、画面の処理でエラーが出ない"""
    for name in ("01_納入仕様書.docx", "05_スキャン_注文書.pdf", "06_現場写真_スマホ縦.jpg", "07_打合せメモ.txt"):
        page.set_input_files("#fileInput", _payload(FILES / name))
        _wait_loaded(page)
    assert not page.errors, page.errors


def test_unsupported_file_is_refused(page, tmp_path):
    """対応していない形式（ZIP）は、選んだ時点か実行時に理由が出て、ファイルは返らない"""
    z = tmp_path / "まとめ.zip"
    with zipfile.ZipFile(z, "w") as zf:
        zf.writestr("a.txt", CUSTOMER)
    page.set_input_files("#fileInput", _payload(z))
    _wait_loaded(page)
    if not page.is_disabled("#btnProcess"):
        page.click("#btnProcess")
        page.wait_for_function("() => getComputedStyle(document.getElementById('errorBox')).display !== 'none'")
    assert not page.evaluate("document.getElementById('resultBox').classList.contains('visible')")
    assert "対応していない" in page.inner_text("#errorBox")


def test_page_number_out_of_range(page):
    """ページ数より大きい番号を入れて読込を押しても、壊れず、範囲を囲める状態に戻れる"""
    page.set_input_files("#fileInput", _payload(FILES / "05_スキャン_注文書.pdf"))
    _wait_loaded(page)
    page.fill("#pageNumInput", "99")
    page.click("#loadPageBtn")
    _hidden(page, "#pagePreviewLoading")
    assert not page.errors, page.errors
    assert not page.is_disabled("#btnProcess")
    page.fill("#pageNumInput", "1")
    page.click("#loadPageBtn")
    _wait_preview(page)
    _drag_region(page, {"page": 0, "x0": 50, "y0": 470, "x1": 300, "y1": 560})
    assert page.locator("#regionTagList .region-tag").count() == 1


def test_image_without_regions_says_text_not_checked(page, tmp_path):
    """画像を範囲なしで実行すると、埋め込み情報だけ消え、「画像の中の文字は検査していない」と出る"""
    page.set_input_files("#fileInput", _payload(FILES / "06_監視画面.png"))
    _wait_loaded(page)
    _run(page, tmp_path)
    assert "検査していない" in page.inner_text("#resultBox")
