"""ブラウザで画面を操作する確認（続き）。入力の表記ゆれ・タッチ操作・画像の選択・
エラーからの立ち直り・設定ファイルの扱いなど。"""
import json

import pytest

from test_ui_browser import _dark_ratio, _hidden, _payload, _visible, _wait_preview, browser, server  # noqa: F401
from test_ui_scenarios import CUSTOMER, FILES, SAMPLES, _run, _wait_loaded, page  # noqa: F401


def _value_field(page, key):
    return page.locator(f"input[name^='val_'][data-key='{key}']")


# ---------- 5周目: 入力の表記ゆれ・タッチ・画像の選択 ----------

def test_full_width_value_matches_half_width_text(page, tmp_path):
    """全角で入力した値（ＭＺ－Ｌ３－０４２５）でも、半角で書かれた本文が消える"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    _value_field(page, "equipment_no").fill("ＭＺ－Ｌ３－０４２５")
    out = _run(page, tmp_path)
    assert "MZ-L3-0425" not in out.read_text(encoding="utf-8")


def test_value_with_symbols(page, tmp_path):
    """記号（括弧・ドット・プラス等）を含む値でも、そのまま一致した所だけが消え、エラーにならない"""
    src = tmp_path / "memo.txt"
    src.write_text("宛先: (株)瑞穂野.ケミカル+ 御中\n別件: 瑞穂野ケミカル\n", encoding="utf-8")
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    _value_field(page, "customer_full").fill("(株)瑞穂野.ケミカル+")
    out = _run(page, tmp_path)
    text = out.read_text(encoding="utf-8")
    assert "(株)瑞穂野.ケミカル+" not in text
    assert "別件: 瑞穂野ケミカル" in text  # 記号が正規表現として働いて余計に消さない


def test_value_with_spaces_around(page, tmp_path):
    """前後に空白を付けて入力（コピー＆ペーストでよく付く）しても消える"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    _value_field(page, "drawing_no").fill("  DWG-MZ25-0117　")
    out = _run(page, tmp_path)
    assert "DWG-MZ25-0117" not in out.read_text(encoding="utf-8")


def _touch_drag(page, x0, y0, x1, y1):
    """指でなぞる（タッチパネルのPC・タブレット）。CDPでタッチを送る"""
    cdp = page.context.new_cdp_session(page)
    cdp.send("Input.dispatchTouchEvent", {"type": "touchStart", "touchPoints": [{"x": x0, "y": y0}]})
    cdp.send("Input.dispatchTouchEvent", {"type": "touchMove", "touchPoints": [{"x": (x0 + x1) / 2, "y": (y0 + y1) / 2}]})
    cdp.send("Input.dispatchTouchEvent", {"type": "touchMove", "touchPoints": [{"x": x1, "y": y1}]})
    cdp.send("Input.dispatchTouchEvent", {"type": "touchEnd", "touchPoints": []})


def test_touch_drag_adds_region(browser, server, tmp_path):
    """タッチ操作でも範囲を囲める（タッチパネルのノートPC等）"""
    ctx = browser.new_context(accept_downloads=True, has_touch=True, viewport={"width": 1400, "height": 1000})
    page = ctx.new_page()
    page.goto(server)
    page.set_input_files("#fileInput", _payload(FILES / "06_監視画面.png"))
    _wait_loaded(page)
    canvas = page.locator("#pagePreviewList canvas").first
    canvas.scroll_into_view_if_needed()
    box = canvas.bounding_box()
    region = {"page": 0, "x0": 40, "y0": 80, "x1": 380, "y1": 150}
    sx, sy = box["width"] / 800, box["height"] / 450
    _touch_drag(page, box["x"] + region["x0"] * sx, box["y"] + region["y0"] * sy,
                box["x"] + region["x1"] * sx, box["y"] + region["y1"] * sy)
    assert page.locator("#regionTagList .region-tag").count() == 1, "タッチでなぞっても範囲にならない"
    out = _run(page, tmp_path)
    assert _dark_ratio(out, region) > 0.9
    ctx.close()


def test_image_click_twice_unselects(page, tmp_path):
    """画像を2回クリックすると選択が外れ、塗られない"""
    import zipfile
    page.set_input_files("#fileInput", _payload(FILES / "02_設備台帳.xlsx"))
    _wait_loaded(page)
    tile = page.locator("#imageGrid > div[data-part]").first
    tile.click()
    tile.click()
    assert tile.get_attribute("data-selected") == "0"
    out = _run(page, tmp_path)
    part = tile.get_attribute("data-part")
    with zipfile.ZipFile(FILES / "02_設備台帳.xlsx") as a, zipfile.ZipFile(out) as b:
        assert a.read(part) == b.read(part), "選択を外した画像が塗られた"


def test_pattern_toggles_saved_and_loaded(page, browser, server, tmp_path):
    """自動パターンのオン・オフを保存し、読み込むと同じ状態に戻る。オフにしたパターンは消えない"""
    toggles = page.locator("input[name^='pat_']")
    phone = toggles.nth(0)  # 電話番号
    page.locator(".toggle").nth(0).click()
    assert not phone.is_checked()
    with page.expect_download() as dl:
        page.click("text=💾 保存")
    saved = tmp_path / "s.json"
    dl.value.save_as(saved)
    ctx = browser.new_context(accept_downloads=True)
    p2 = ctx.new_page()
    p2.goto(server)
    p2.set_input_files("#importConfig", {"name": "s.json", "mimeType": "application/json", "buffer": saved.read_bytes()})
    p2.wait_for_function("() => document.getElementById('configMsg').textContent.includes('読み込みました')")
    assert not p2.locator("input[name^='pat_']").nth(0).is_checked()
    assert p2.locator("input[name^='pat_']").nth(1).is_checked()
    ctx.close()
