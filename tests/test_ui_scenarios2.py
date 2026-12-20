"""ブラウザで画面を操作する確認（続き）。入力の表記ゆれ・タッチ操作・画像の選択・
エラーからの立ち直り・設定ファイルの扱いなど。"""
import json

import pytest

from test_ui_browser import _dark_ratio, _hidden, _payload, _visible, _wait_preview, browser, server  # noqa: F401
from test_ui_scenarios import CUSTOMER, FILES, SAMPLES, _run, _wait_loaded, page  # noqa: F401


def _value_field(page, key=None):
    """「消したい文字」の欄。以前は種類ごとに欄が分かれていた（key はその名残で、使わない）"""
    return page.locator("#literalValues")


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
        page.click("button.btn-config:has-text('保存')")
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


# ---------- 6周目: エラーからの立ち直り・設定ファイルの扱い ----------

def _fail(page, path, status=500, body=b"<html>Internal Server Error</html>", ctype="text/html"):
    page.route(f"**/{path}", lambda r: r.fulfill(status=status, body=body, headers={"Content-Type": ctype}))


def _settings(page, obj_or_text):
    body = obj_or_text if isinstance(obj_or_text, str) else json.dumps(obj_or_text, ensure_ascii=False)
    page.set_input_files("#importConfig", {"name": "s.json", "mimeType": "application/json",
                                           "buffer": body.encode("utf-8")})
    page.wait_for_function("() => /読み込みました|読み込めません/.test(document.getElementById('configMsg').textContent)")
    return page.text_content("#configMsg")


def test_process_server_error_is_explained_and_button_usable(page):
    """サーバーがHTMLの500（落ちた等）を返しても、意味の分かる表示になり、もう一度押せる"""
    _fail(page, "process")
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#btnProcess")
    page.wait_for_function("() => document.getElementById('errorBox').classList.contains('visible')")
    msg = page.text_content("#errorBox")
    assert "Unexpected token" not in msg and "JSON" not in msg, msg
    assert "500" in msg or "サーバー" in msg, msg
    assert not _visible(page, "#resultBox")
    assert page.is_enabled("#btnProcess")


def test_process_network_abort(page):
    """通信が切れたら通信エラーと出し、ダウンロードは出さず、もう一度押せる"""
    page.route("**/process", lambda r: r.abort())
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#btnProcess")
    page.wait_for_function("() => document.getElementById('errorBox').classList.contains('visible')")
    assert "通信" in page.text_content("#errorBox")
    assert not _visible(page, "#resultBox")
    assert page.is_enabled("#btnProcess")


def test_failed_rerun_hides_previous_download(page, tmp_path):
    """1回目が成功し、条件を変えた2回目が失敗したら、1回目のダウンロードを残さない
    （残ると、変えた条件で塗れたと思って古いファイルを持ち出す）"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    _run(page, tmp_path)
    _fail(page, "process")
    page.click("#btnProcess")
    page.wait_for_function("() => document.getElementById('errorBox').classList.contains('visible')")
    assert not page.is_visible("#downloadLink")
    assert page.get_attribute("#downloadLink", "href") is None  # 古いファイルも取り出せない


@pytest.mark.parametrize("path", ["scan_candidates", "extract_images", "render_pages"])
def test_load_failure_is_prominent_and_not_stuck(page, path):
    """候補の検出・画像の一覧・プレビューが失敗したら、目立つ所に出し、読み込み中のまま止まらない。
    検出・画像の一覧が無いまま実行すると値や画像が残るので、パネルの隅の小さな表示だけにしない"""
    _fail(page, path)
    name = "05_スキャン_注文書.pdf" if path == "render_pages" else "01_納入仕様書.docx"
    page.set_input_files("#fileInput", _payload(FILES / name))
    page.wait_for_function("() => document.getElementById('errorBox').classList.contains('visible')", timeout=20_000)
    assert page.text_content("#errorBox").strip()
    page.wait_for_function("() => !document.getElementById('btnProcess').disabled", timeout=20_000)


def test_load_network_abort_not_stuck(page):
    page.route("**/scan_candidates", lambda r: r.abort())
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    page.wait_for_function("() => document.getElementById('errorBox').classList.contains('visible')", timeout=20_000)
    page.wait_for_function("() => !document.getElementById('btnProcess').disabled", timeout=20_000)
    assert not page.errors, page.errors


@pytest.mark.parametrize("text", ["null", "[]", "123", '"abc"', '{"values": null}',
                                  '{"candidates": {"a": 1}}', '{"values": ["x"]}', '{"patterns": null}',
                                  '{"literal": {"a": 1}}', '{"literal": "x"}'])
def test_odd_settings_file_gives_message(page, text):
    """壊れた・別物の設定ファイルを読んでも、画面が固まらず理由が出る"""
    page.set_input_files("#importConfig", {"name": "s.json", "mimeType": "application/json",
                                           "buffer": text.encode("utf-8")})
    page.wait_for_function("() => /読み込みました|読み込めません/.test(document.getElementById('configMsg').textContent)",
                           timeout=5_000)
    assert not page.errors, page.errors


def test_settings_with_bom(page):
    """メモ帳で保存した（BOM付きUTF-8の）設定ファイルも読める"""
    body = "﻿" + json.dumps({"version": 2, "values": {"customer_full": CUSTOMER}}, ensure_ascii=False)
    msg = _settings(page, body)
    assert "読み込みました" in msg, msg
    assert _value_field(page, "customer_full").input_value() == CUSTOMER


def test_settings_version3_and_old_version2_both_load(page):
    """いまの設定ファイル（literal）も、欄が種類ごとに分かれていた頃のもの（values）も、「消したい文字」に1行ずつ入る"""
    msg = _settings(page, {"version": 3, "literal": [CUSTOMER, "霧島 遥人"]})
    assert "入力値 2件" in msg, msg
    assert _value_field(page).input_value() == CUSTOMER + "\n霧島 遥人"
    # 読み込むと欄を置き換える（前の客先の値が混ざらない）
    msg = _settings(page, {"version": 2, "values": {"customer_full": "北斗制御サービス", "customer_person1": "綾瀬 真琴",
                                                    "drawing_no": "DWG-MZ25-0117"}})
    assert "入力値 3件" in msg, msg
    assert _value_field(page).input_value() == "北斗制御サービス\n綾瀬 真琴\nDWG-MZ25-0117"


def test_one_box_takes_several_lines(page, tmp_path):
    """「消したい文字」に1行ずつ入れた値が、それぞれ消える"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    _value_field(page).fill("霧島 遥人\n綾瀬 真琴\n" + CUSTOMER)
    text = _run(page, tmp_path).read_text(encoding="utf-8")
    assert "霧島 遥人" not in text and "綾瀬 真琴" not in text and CUSTOMER not in text


def test_settings_shift_jis(page):
    """Shift_JISで保存した設定ファイルは、文字化けした値を黙って入れない"""
    body = json.dumps({"version": 2, "values": {"customer_full": CUSTOMER}}, ensure_ascii=False).encode("cp932")
    page.set_input_files("#importConfig", {"name": "s.json", "mimeType": "application/json", "buffer": body})
    page.wait_for_function("() => /読み込みました|読み込めません/.test(document.getElementById('configMsg').textContent)")
    val = _value_field(page, "customer_full").input_value()
    assert val in ("", CUSTOMER), f"文字化けした値が入った: {val!r} / {page.text_content('#configMsg')}"


def test_reselect_same_file_reloads(page):
    """同じファイルをもう一度選んでも（直して保存し直した等）、読み込み直す"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    sent = []
    page.on("request", lambda r: r.url.endswith("/scan_candidates") and sent.append(1))
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    assert sent, "同じファイルを選び直しても読み込まれない"


# ---------- 7周目: ページの向き・大きさ・画像の形式 ----------

def _visible_dark_ratio(pdf_path, page_index, rect):
    """見えている向き（回転後）の座標 rect の、真っ黒に近い画素の割合"""
    import io
    import fitz
    from PIL import Image
    doc = fitz.open(str(pdf_path))
    pix = doc[page_index].get_pixmap(dpi=72)  # 回転を反映した、見たままの画像
    im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("L")
    mx, my = (rect[2] - rect[0]) * 0.1, (rect[3] - rect[1]) * 0.1
    hist = im.crop((int(rect[0] + mx), int(rect[1] + my), int(rect[2] - mx), int(rect[3] - my))).histogram()
    return sum(hist[:12]) / max(1, sum(hist))


def _pdf_pages(tmp_path, specs):
    """specs: [(幅, 高さ, 回転, 文字, cropbox or None)]。文字の見えている位置（回転後）を返す"""
    import fitz
    doc = fitz.open()
    for w, h, rot, text, crop in specs:
        p = doc.new_page(width=w, height=h)
        p.insert_text((120, 220), text, fontsize=22)
        if crop:
            p.set_cropbox(fitz.Rect(*crop))
        p.set_rotation(rot)
    path = tmp_path / "mixed.pdf"
    doc.save(str(path))
    doc = fitz.open(str(path))
    where = []
    for i, (_w, _h, _rot, text, _c) in enumerate(specs):
        p = doc[i]
        r = p.search_for(text)[0] * p.rotation_matrix
        where.append({"page": i, "x0": r.x0 - 6, "y0": r.y0 - 6, "x1": r.x1 + 6, "y1": r.y1 + 6})
    return path, where


@pytest.mark.parametrize("rot", [90, 180, 270])
def test_region_on_rotated_page(page, tmp_path, rot):
    """回転したページ（横向きにスキャンして回した図面等）で囲んだ所が、見えている同じ場所で塗られる"""
    import fitz
    path, where = _pdf_pages(tmp_path, [(595, 842, 0, "PLAIN-0001", None),
                                        (595, 842, rot, "ROTATED-0425", None)])
    page.set_input_files("#fileInput", _payload(path))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    from test_ui_browser import _drag_region
    _drag_region(page, where[1])
    out = _run(page, tmp_path)
    doc = fitz.open(str(out))
    assert "ROTATED-0425" not in doc[1].get_text(), "回転したページで囲んだ文字が残った"
    r = where[1]
    assert _visible_dark_ratio(out, 1, (r["x0"], r["y0"], r["x1"], r["y1"])) > 0.9


def test_region_on_cropped_page(page, tmp_path):
    """表示範囲（CropBox）がずれたページでも、囲んだ所が塗られる"""
    import fitz
    path, where = _pdf_pages(tmp_path, [(595, 842, 0, "CROPPED-0425", (40, 90, 560, 760))])
    page.set_input_files("#fileInput", _payload(path))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    from test_ui_browser import _drag_region
    _drag_region(page, where[0])
    out = _run(page, tmp_path)
    assert "CROPPED-0425" not in fitz.open(str(out))[0].get_text()


def test_region_on_different_size_page(page, tmp_path):
    """A4縦とA3横が混ざったPDFで、2ページ目（A3横）で囲んだ所が塗られる"""
    import fitz
    path, where = _pdf_pages(tmp_path, [(595, 842, 0, "PAGE-A4", None), (1191, 842, 0, "PAGE-A3-0425", None)])
    page.set_input_files("#fileInput", _payload(path))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    from test_ui_browser import _drag_region
    _drag_region(page, where[1])
    out = _run(page, tmp_path)
    assert "PAGE-A3-0425" not in fitz.open(str(out))[1].get_text()


@pytest.mark.parametrize("fmt", ["BMP", "TIFF", "WEBP", "GIF"])
def test_region_on_other_image_formats(page, tmp_path, fmt):
    """BMP・TIFF・WEBP・GIF（静止画）でも、囲んだ所が塗られる"""
    from PIL import Image
    im = Image.new("RGB", (640, 400), (230, 230, 230))
    src = tmp_path / f"img.{fmt.lower()}"
    im.save(src, fmt)
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    region = {"page": 0, "x0": 100, "y0": 100, "x1": 400, "y1": 250}
    from test_ui_browser import _drag_region
    _drag_region(page, region)
    out = _run(page, tmp_path)
    assert _dark_ratio(out, region) > 0.9


def test_large_image_region_position(page, tmp_path):
    """大きな写真（4000×3000）でも、囲んだ所が同じ場所で塗られる"""
    from PIL import Image
    src = tmp_path / "big.jpg"
    Image.new("RGB", (4000, 3000), (200, 210, 220)).save(src, quality=80)
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    region = {"page": 0, "x0": 2600, "y0": 1900, "x1": 3700, "y1": 2700}
    from test_ui_browser import _drag_region
    _drag_region(page, region)
    out = _run(page, tmp_path)
    assert _dark_ratio(out, region) > 0.9


def test_animated_gif_is_refused_clearly(page, tmp_path):
    """動くGIFは塗れない（コマごとに違う）。黙って1コマ目だけ塗らず、理由を出す"""
    from PIL import Image
    frames = [Image.new("RGB", (200, 100), c) for c in [(255, 0, 0), (0, 255, 0)]]
    src = tmp_path / "anim.gif"
    frames[0].save(src, save_all=True, append_images=frames[1:], duration=200, loop=0)
    page.set_input_files("#fileInput", _payload(src))
    page.wait_for_function("() => document.getElementById('errorBox').classList.contains('visible')", timeout=20_000)
    assert page.text_content("#errorBox").strip()


def test_text_line_check_on_rotated_page(page, tmp_path):
    """回転したページでも、テキスト一覧でチェックした行が塗られる"""
    import fitz
    path, _ = _pdf_pages(tmp_path, [(595, 842, 90, "ROTLINE-0425", None)])
    page.set_input_files("#fileInput", _payload(path))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    page.locator("#candidateList .candidate-item", has_text="ROTLINE-0425").locator("input").check()
    out = _run(page, tmp_path)
    assert "ROTLINE-0425" not in fitz.open(str(out))[0].get_text()


# ---------- 8周目: 入力の仕方 ----------

def test_several_names_in_one_field_via_screen(page, tmp_path):
    """「消したい文字」の1行に「、」区切りで2人入れると、どちらも消える"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    _value_field(page).fill("霧島 遥人、綾瀬 真琴")
    text = _run(page, tmp_path).read_text(encoding="utf-8")
    assert "霧島" not in text and "綾瀬" not in text


# ---------- 9周目: 操作の重なり ----------

def test_double_click_runs_once(page):
    """実行ボタンをダブルクリックしても、処理は1回だけ"""
    sent = []
    page.on("request", lambda r: r.url.endswith("/process") and sent.append(1))
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.dblclick("#btnProcess")
    page.wait_for_function("() => document.getElementById('resultBox').classList.contains('visible')")
    assert len(sent) == 1, f"{len(sent)}回送られた"


def test_settings_import_after_file_keeps_unchecked(page, tmp_path):
    """ファイルを選んで誤検出のチェックを外した後に設定を読み込んでも、
    読み込んだ値は対象になり、外したチェックが勝手に戻って画面と結果が食い違わない"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    boxes = page.locator("#autoScanList .candidate-item input[type=checkbox]")
    n = boxes.count()
    assert n >= 2
    first_val = page.locator("#autoScanList .candidate-val-input").first.input_value()
    boxes.first.uncheck()
    msg = _settings(page, {"version": 2, "values": {"customer_full": CUSTOMER}})
    assert "読み込みました" in msg
    # 外した候補は外れたまま
    item = page.locator("#autoScanList .candidate-item", has=page.locator(f"input[value='{first_val}']"))
    if item.count():
        assert not item.first.locator("input[type=checkbox]").is_checked(), "外したチェックが戻った"
    text = _run(page, tmp_path).read_text(encoding="utf-8")
    assert CUSTOMER not in text


def test_change_value_after_run_and_rerun(page, tmp_path):
    """実行後に値を足してもう一度実行すると、足した値も消える（古い結果を使い回さない）"""
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    first = _run(page, tmp_path).read_text(encoding="utf-8")
    assert "DWG-MZ25-0117" in first
    _value_field(page, "drawing_no").fill("DWG-MZ25-0117")
    second = _run(page, tmp_path).read_text(encoding="utf-8")
    assert "DWG-MZ25-0117" not in second


def test_too_large_file_message(page):
    """上限を超えたファイルで実行すると、「大きすぎる」と出る（起動し直せとは言わない）"""
    _fail(page, "process", status=413, body=b"<html>Request Entity Too Large</html>")
    page.set_input_files("#fileInput", _payload(FILES / "07_打合せメモ.txt"))
    _wait_loaded(page)
    page.click("#btnProcess")
    page.wait_for_function("() => document.getElementById('errorBox').classList.contains('visible')")
    assert "大きすぎ" in page.text_content("#errorBox")


# ---------- 10周目 ----------

def test_value_letter_case_differs_from_text(page, tmp_path):
    """ローマ字の客先名を「Mizuho Kogyo」と入れても、本文の「MIZUHO KOGYO」「mizuho kogyo」が消える"""
    src = tmp_path / "memo.txt"
    src.write_text("表題: MIZUHO KOGYO 向け\n本文: Mizuho Kogyo 様\n連絡: mizuho kogyo\n", encoding="utf-8")
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    page.click("#autoScanPanel .btn-bulk:has-text('すべて解除')")
    _value_field(page, "customer_full").fill("Mizuho Kogyo")
    out = _run(page, tmp_path)
    assert "mizuho" not in out.read_text(encoding="utf-8").lower()


def test_image_select_all_and_clear_all(page, tmp_path):
    """画像一覧の「すべて選択」で塗れる画像が全部選ばれて塗られ、「すべて解除」で全部外れる"""
    import zipfile
    src = FILES / "03_提案書.pptx"
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    tiles = page.locator("#imageGrid > div[data-part]")
    assert tiles.count() >= 2, "前提: 画像が複数ある"
    # 比べる元: 何も選ばずに実行した結果（埋め込みの表示用画像は選ばなくても自動で塗られる）
    with zipfile.ZipFile(_run(page, tmp_path)) as z0:
        base = {n: z0.read(n) for n in z0.namelist()}
    page.click("#imagePanel .btn-bulk:has-text('すべて選択')")
    maskable = [t for t in tiles.all() if t.get_attribute("data-maskable") != "0"]
    assert maskable and all(t.get_attribute("data-selected") == "1" for t in maskable)
    # 塗れない形式は選ばない
    assert all(t.get_attribute("data-selected") != "1"
               for t in tiles.all() if t.get_attribute("data-maskable") == "0")
    out = _run(page, tmp_path)
    with zipfile.ZipFile(src) as a, zipfile.ZipFile(out) as b:
        for t in maskable:
            part = t.get_attribute("data-part")
            assert a.read(part) != b.read(part), f"すべて選択したのに塗られていない: {part}"
        assert any(base[t.get_attribute("data-part")] != b.read(t.get_attribute("data-part"))
                   for t in maskable), "選んでも選ばなくても結果が同じ"

    page.click("#imagePanel .btn-bulk:has-text('すべて解除')")
    assert all(t.get_attribute("data-selected") != "1" for t in tiles.all())
    assert all(t.locator("div").filter(has_text="✓").first.is_hidden() for t in maskable)
    out2 = _run(page, tmp_path)
    with zipfile.ZipFile(out2) as b:
        for t in maskable:
            part = t.get_attribute("data-part")
            assert base[part] == b.read(part), f"すべて解除したのに塗られた: {part}"


@pytest.mark.parametrize("width", [800, 1024])
def test_candidates_readable_in_narrow_window(page, width):
    """画面を左右に分けて使う程度の幅でも、検出候補の文字列が途中で切れずに読める
    （切れていると、何をマスクするのか確かめられない）"""
    page.set_viewport_size({"width": width, "height": 900})
    page.set_input_files("#fileInput", _payload(FILES / "05_スキャン_注文書.pdf"))
    _wait_loaded(page)
    cut = page.eval_on_selector_all(
        "#autoScanList .candidate-val-input",
        "els => els.filter(e => e.scrollWidth > e.clientWidth + 1).map(e => e.value)")
    assert not cut, f"候補の文字列が切れている: {cut}"
    assert page.evaluate("document.documentElement.scrollWidth") <= width, "横にはみ出している"


# ---------- 12周目 ----------

@pytest.mark.parametrize("encoding", ["utf-16", "euc_jp"])
def test_text_in_other_encoding_via_screen(page, tmp_path, encoding):
    """メモ帳の「Unicode」(UTF-16)・EUC-JP で保存したメモでも、候補に出て値が消える"""
    src = tmp_path / f"memo_{encoding}.txt"
    src.write_bytes(f"宛先: {CUSTOMER} 御中\r\n電話 0299-12-3456\r\n".encode(encoding))
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    assert "0299-12-3456" in page.eval_on_selector_all(
        "#autoScanList .candidate-val-input", "a => a.map(x => x.value)")
    _value_field(page, "customer_full").fill(CUSTOMER)
    out = _run(page, tmp_path)
    text = out.read_bytes().decode(encoding)  # 入力と同じ文字コードで返る
    assert CUSTOMER not in text and "0299-12-3456" not in text and "御中" in text


def test_unreadable_text_shows_error(page, tmp_path):
    """文字コードを判定できないテキストは、ダウンロードを出さずに理由を出す"""
    src = tmp_path / "broken.txt"
    src.write_bytes(bytes(range(0x80, 0x100)) * 4)
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    page.click("#btnProcess")
    page.wait_for_function("() => getComputedStyle(document.getElementById('errorBox')).display !== 'none'")
    assert "文字コード" in page.text_content("#errorBox") or "読めない" in page.text_content("#errorBox")
    assert not page.locator("#downloadLink").is_visible()


def test_word_exported_html_via_screen(page, tmp_path):
    """Word の「Webページとして保存」のように語の途中にタグ・文字参照が入ったHTMLでも値が消える"""
    import html as _html
    import re as _re
    head, tail = CUSTOMER[:2], CUSTOMER[2:]
    src = tmp_path / "spec.html"
    src.write_text(f"<html><body><p class=MsoNormal>宛先 {head}<span lang=EN-US>{tail}</span> 御中</p>"
                   f"<p>控え: {''.join(f'&#{ord(c)};' for c in CUSTOMER)}</p></body></html>", encoding="utf-8")
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    _value_field(page, "customer_full").fill(CUSTOMER)
    out = _run(page, tmp_path)
    masked = out.read_text(encoding="utf-8")
    assert CUSTOMER not in _html.unescape(_re.sub(r"<[^>]*>", "", masked)), masked
    assert "<span lang=EN-US>" in masked and "御中" in masked


# ---------- 13周目 ----------

def test_download_name_hides_customer(page, tmp_path):
    """ファイル名に客先名が入っていても、ダウンロードの名前・画面の表示には残らない"""
    src = tmp_path / f"{CUSTOMER}様_打合せメモ.txt"
    src.write_bytes((FILES / "07_打合せメモ.txt").read_bytes())
    page.set_input_files("#fileInput", _payload(src))
    _wait_loaded(page)
    out = _run(page, tmp_path)
    assert out.name.startswith("マスク済み_") and out.name.endswith(".txt") and "打合せ" not in out.name, out.name
    assert CUSTOMER not in page.text_content("#resultBox")


# ---------- 24周目: パスワードで保護されたファイル ----------

def _locked_pdf(path):
    import fitz
    d = fitz.open()
    d.new_page().insert_text((72, 72), f"{CUSTOMER} 御中", fontname="japan")
    d.save(path, encryption=fitz.PDF_ENCRYPT_AES_256, owner_pw="own", user_pw="usr")
    return path


def test_password_pdf_shows_reason(page, tmp_path):
    """開くパスワードが要るPDFは、理由とやり方を出し、ダウンロードを出さない
    （以前は「処理エラー: document closed or encrypted」とだけ出ていた）"""
    src = _locked_pdf(tmp_path / "locked.pdf")
    page.set_input_files("#fileInput", _payload(src))
    page.wait_for_function("() => document.getElementById('candidateList').textContent.includes('読めない')")
    assert not page.locator("#candidateLoading").is_visible(), "「候補を検出中…」のまま止まっている"
    page.click("#btnProcess")
    page.wait_for_function("() => getComputedStyle(document.getElementById('errorBox')).display !== 'none'")
    msg = page.text_content("#errorBox")
    assert "パスワード" in msg and "encrypted" not in msg, msg
    assert not page.locator("#downloadLink").is_visible()


def test_encrypted_office_shows_reason(page, tmp_path):
    """パスワードで暗号化したOfficeファイル（中身はZIPではなく複合ファイル）も同じ"""
    src = tmp_path / "locked.xlsx"
    src.write_bytes(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\x00" * 4096)
    page.set_input_files("#fileInput", _payload(src))
    page.wait_for_timeout(1500)
    page.click("#btnProcess")
    page.wait_for_function("() => getComputedStyle(document.getElementById('errorBox')).display !== 'none'")
    msg = page.text_content("#errorBox")
    assert "パスワード" in msg, msg
    assert not page.locator("#downloadLink").is_visible()
