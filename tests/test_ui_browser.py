"""ブラウザで画面を操作する確認（samples/files/ の全ファイル）。

人が画面でする操作をそのまま行う:
  設定の読込（samples/サンプル値.json）→ ファイル選択 → 候補・画像・プレビューの読み込みを待つ
  → 画像を全部クリック → 決めた範囲をドラッグで囲む → マスク実行 → ダウンロード
そのうえで、画面の表示（エラー・マスク後検査・警告）と、ダウンロードしたファイルの残存
（tests/leak_check.py。ツールの検査とは独立）を調べる。

画面の中の処理（templates/index.html の JavaScript）は、ほかのテストでは通らない。
チェックした候補・選んだ画像・囲んだ範囲がサーバーに届かない、といった壊れ方はここで見つける。

必要なもの: pip install playwright と、Playwright が使える Chromium。
無い環境（Windows で未導入など）では自動で飛ばす。
"""
import json
import sys
import threading
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
SAMPLES = ROOT / "samples"
sys.path.insert(0, str(SAMPLES))

sync_api = pytest.importorskip("playwright.sync_api")

import check_samples  # noqa: E402  （サンプルの値・範囲・旧形式の代用変換を共有する）
from leak_check import image_leaks, ooxml_leaks, pdf_leaks, find_in_text  # noqa: E402

FILES = sorted((SAMPLES / "files").iterdir()) if (SAMPLES / "files").exists() else []
OOXML_OR_LEGACY = (".docx", ".xlsx", ".pptx", ".doc", ".xls", ".ppt")
IMAGE = (".png", ".jpg", ".jpeg")


@pytest.fixture(scope="module")
def server():
    from werkzeug.serving import make_server
    from app import app
    check_samples.use_libreoffice_for_legacy()
    srv = make_server("127.0.0.1", 0, app, threaded=True)
    thread = threading.Thread(target=srv.serve_forever, daemon=True)
    thread.start()
    yield f"http://127.0.0.1:{srv.server_port}/"
    srv.shutdown()


@pytest.fixture(scope="module")
def browser():
    with sync_api.sync_playwright() as p:
        try:
            b = p.chromium.launch()
        except Exception:  # noqa: BLE001 Playwright の版とブラウザの版が合わない環境
            fallback = Path("/opt/pw-browsers/chromium")  # クラウドの開発環境に入っている Chromium
            if not fallback.exists():
                pytest.skip("Chromium を起動できない（python -m playwright install chromium が必要）")
            b = p.chromium.launch(executable_path=str(fallback))
        yield b
        b.close()


def _payload(path: Path, mime="application/octet-stream"):
    # 日本語のファイル名をパスで渡すと選択されないことがあるため、中身と名前で渡す
    return {"name": path.name, "mimeType": mime, "buffer": path.read_bytes()}


def _hidden(page, selector):
    page.wait_for_function(
        "s => { const e = document.querySelector(s); return !e || getComputedStyle(e).display === 'none'; }",
        arg=selector, timeout=120_000)


def _visible(page, selector):
    return page.eval_on_selector(selector, "e => getComputedStyle(e).display !== 'none'")


def _wait_preview(page):
    _hidden(page, "#pagePreviewLoading")
    page.wait_for_function(
        "() => { const c = document.querySelector('#pagePreviewList canvas'); return c && c.width > 0; }",
        timeout=120_000)


def _drag_region(page, region):
    """region（PDFは pt、画像は画素）をプレビューの上でドラッグして囲む"""
    want = int(region.get("page", 0)) + 1
    if _visible(page, "#pageNumRow"):
        current = page.input_value("#pageNumInput")
        if str(want) != current:
            page.fill("#pageNumInput", str(want))
            page.click("#loadPageBtn")
            _wait_preview(page)
    canvas = page.locator("#pagePreviewList canvas").first
    canvas.scroll_into_view_if_needed()  # 画面外だとマウスが届かない（人もスクロールしてから囲む）
    box = canvas.bounding_box()
    pdf_w = float(page.eval_on_selector("#pagePreviewList img", "e => e.dataset.pdfW"))
    pdf_h = float(page.eval_on_selector("#pagePreviewList img", "e => e.dataset.pdfH"))
    # プレビューが画面より高いときは、囲む所が画面に入るまでスクロールする（人と同じ）
    top = box["y"] + region["y0"] / pdf_h * box["height"]
    bottom = box["y"] + region["y1"] / pdf_h * box["height"]
    view_h = page.viewport_size["height"]
    if top < 0 or bottom > view_h:
        page.evaluate("dy => window.scrollBy(0, dy)", (top + bottom) / 2 - view_h / 2)
        box = canvas.bounding_box()
    x0 = box["x"] + region["x0"] / pdf_w * box["width"]
    y0 = box["y"] + region["y0"] / pdf_h * box["height"]
    x1 = box["x"] + region["x1"] / pdf_w * box["width"]
    y1 = box["y"] + region["y1"] / pdf_h * box["height"]
    page.mouse.move(x0, y0)
    page.mouse.down()
    page.mouse.move((x0 + x1) / 2, (y0 + y1) / 2)
    page.mouse.move(x1, y1)
    page.mouse.up()


def _dark_ratio(path: Path, region) -> float:
    """出力の region（PDFは pt、画像は表示上の画素）のうち、真っ黒に近い画素の割合。
    外周の1割は除く（ドラッグの端数で縁がわずかにずれるため）"""
    import io
    from PIL import Image, ImageOps
    mx = (region["x1"] - region["x0"]) * 0.1
    my = (region["y1"] - region["y0"]) * 0.1
    box = (region["x0"] + mx, region["y0"] + my, region["x1"] - mx, region["y1"] - my)
    if path.suffix.lower() == ".pdf":
        import fitz
        doc = fitz.open(str(path))
        pix = doc[int(region.get("page", 0))].get_pixmap(dpi=72, clip=fitz.Rect(*box))
        im = Image.open(io.BytesIO(pix.tobytes("png")))
    else:
        im = ImageOps.exif_transpose(Image.open(path)).crop(tuple(int(v) for v in box))
    hist = im.convert("L").histogram()
    return sum(hist[:12]) / max(1, sum(hist))  # 塗りつぶしは真っ黒。暗い背景（監視画面等）と区別する


def _leaks(path: Path) -> dict:
    suf = path.suffix.lower()
    secrets = check_samples.SECRETS
    if suf in (".docx", ".xlsx", ".pptx"):
        return ooxml_leaks(path, secrets)
    if suf == ".pdf":
        return pdf_leaks(path, secrets)
    if suf in IMAGE:
        found = image_leaks(path, secrets)
        return {"画像ファイル": found} if found else {}
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        text = raw.decode("cp932")
    found = find_in_text(text, secrets)
    return {"本文": found} if found else {}


# 1400: 普通のPC画面。800: 画面を左右に分けて使うとき（設定とファイルが縦に並ぶ）
@pytest.mark.parametrize("width", [1400, 800])
@pytest.mark.parametrize("src", FILES, ids=[f.name for f in FILES])
def test_mask_through_browser(server, browser, src, tmp_path, width):
    ctx = browser.new_context(accept_downloads=True, viewport={"width": width, "height": 1000})
    page = ctx.new_page()
    errors = []
    page.on("pageerror", lambda e: errors.append(f"pageerror: {e}"))
    page.on("console", lambda m: m.type == "error" and errors.append(f"console: {m.text}"))
    try:
        page.goto(server)

        # 1. 設定の読込
        page.set_input_files("#importConfig", _payload(SAMPLES / "サンプル値.json", "application/json"))
        page.wait_for_function("() => document.getElementById('configMsg').textContent.includes('読み込みました')")
        assert "該当欄なし" not in page.text_content("#configMsg")

        # 2. ファイルを選んで、候補・画像・プレビューの読み込みを待つ
        page.set_input_files("#fileInput", _payload(src))
        suffix = src.suffix.lower()
        _hidden(page, "#autoScanLoading")
        if _visible(page, "#imagePanel"):
            _hidden(page, "#imageLoading")
        if suffix == ".pdf" or suffix in IMAGE:
            _wait_preview(page)
        assert not _visible(page, "#errorBox"), page.text_content("#errorBox")

        # 3. 検出候補: 最初から全部チェックされている。設定の値も「・設定」で並ぶ
        if suffix not in IMAGE:
            states = page.eval_on_selector_all(
                "#autoScanList .candidate-item input[type=checkbox]", "a => a.map(x => x.checked)")
            assert states and all(states), "検出候補が最初からチェックされていない"
            tags = page.eval_on_selector_all("#autoScanList .candidate-tag", "a => a.map(x => x.textContent)")
            assert any(t.endswith("・設定") for t in tags), "設定から読み込んだ候補が一覧に無い"

        # 4. 画像は全部選ぶ（画像の中の文字は自動では見つからない）。PDFは図面以外は範囲で塗る
        clicked = 0
        if suffix in OOXML_OR_LEGACY:
            tiles = page.locator("#imageGrid > div[data-part]")
            for i in range(tiles.count()):
                tiles.nth(i).click()
                clicked += 1
            assert clicked == page.locator("#imageGrid > div[data-selected='1']").count()

        # 5. 範囲を囲む
        regions = check_samples.REGIONS.get(src.name, [])
        for r in regions:
            _drag_region(page, r)
        assert page.locator("#regionTagList .region-tag").count() == len(regions)

        # 6. マスク実行
        page.click("#btnProcess")
        page.wait_for_function(
            "() => document.getElementById('resultBox').classList.contains('visible')"
            " || getComputedStyle(document.getElementById('errorBox')).display !== 'none'",
            timeout=180_000)
        assert not _visible(page, "#errorBox"), page.text_content("#errorBox")

        # 7. 画面の表示: マスク後検査は残存なし
        audit = page.text_content("#auditList") if _visible(page, "#auditBox") else ""
        assert not audit, f"マスク後検査が残存を指摘: {audit}"
        assert _visible(page, "#auditOkBox")

        # 8. ダウンロードして、ツールとは独立に残存を調べる
        with page.expect_download() as dl:
            page.click("#downloadLink")
        out = tmp_path / dl.value.suggested_filename
        dl.value.save_as(out)
        assert out.stat().st_size > 0
        assert _leaks(out) == {}, f"残存あり: {_leaks(out)}"

        # 9. 囲んだ範囲が、出力の同じ場所で黒くなっている（画面の座標と画素の対応のずれを見つける）
        for r in regions:
            ratio = _dark_ratio(out, r)
            assert ratio > 0.9, f"囲んだ範囲が塗られていない（黒い割合 {ratio:.2f}）: {r}"

        assert not errors, errors
    finally:
        ctx.close()
