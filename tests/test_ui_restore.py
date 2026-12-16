"""ブラウザで画面を操作する確認: 「あとで元に戻せるようにする」と「元に戻す」。

人と同じ操作（値を入れる→ファイルを選ぶ→チェック→マスク実行→2つのファイルを保存→
「元に戻す」に切り替え→3つのファイルを選ぶ→実行→保存）で通し、戻したファイルが原本と同じ文字になることを確かめる。
"""
import json
import re

import docx
import openpyxl
import pytest

from builders import make_docx, make_pdf, make_xlsx
from conftest import COMPANY, EQUIP, PERSON, PHONE, SECRETS
from leak_check import ooxml_leaks
from restore_helpers import TOKEN, all_text
from test_ui_browser import _hidden, _visible, browser, server  # noqa: F401

SEC = {"company": COMPANY, "person": PERSON, "phone": PHONE, "equip": EQUIP}


@pytest.fixture(params=[1400, 800])
def page(request, browser, server):
    ctx = browser.new_context(accept_downloads=True, viewport={"width": request.param, "height": 1000})
    pg = ctx.new_page()
    pg.errors = []
    pg.on("pageerror", lambda e: pg.errors.append(f"pageerror: {e}"))
    pg.goto(server)
    yield pg
    assert pg.errors == []
    ctx.close()


def _fill_values(page):
    fields = page.locator('input[name^="val_"]')
    for i, s in enumerate(SECRETS):
        fields.nth(i).fill(s)


def _select(page, path):
    page.set_input_files("#fileInput", str(path))
    _hidden(page, "#autoScanLoading")
    if _visible(page, "#imagePanel"):
        _hidden(page, "#imageLoading")
    page.wait_for_function("() => !document.getElementById('btnProcess').disabled", timeout=60_000)


def _toggle_restorable(page):
    page.locator("#restorableCard .toggle-slider").click()


def _mask(page, tmp_path):
    page.click("#btnProcess")
    page.wait_for_function(
        "() => document.getElementById('resultBox').classList.contains('visible')"
        " || getComputedStyle(document.getElementById('errorBox')).display !== 'none'", timeout=180_000)
    assert not _visible(page, "#errorBox"), page.text_content("#errorBox")
    with page.expect_download() as dl:
        page.click("#downloadLink")
    out = tmp_path / dl.value.suggested_filename
    dl.value.save_as(out)
    return out


def _save(page, selector, tmp_path):
    with page.expect_download() as dl:
        page.click(selector)
    out = tmp_path / dl.value.suggested_filename
    dl.value.save_as(out)
    return out


def _restore(page, original, edited, table, tmp_path):
    page.click("#modeRestore")
    assert _visible(page, "#restoreForm") and not _visible(page, "#mainForm")
    assert page.is_disabled("#btnRestore")
    page.set_input_files("#restoreOriginal", str(original))
    page.set_input_files("#restoreEdited", str(edited))
    assert page.is_disabled("#btnRestore"), "3つそろう前に実行できる"
    page.set_input_files("#restoreTable", str(table))
    page.click("#btnRestore")
    page.wait_for_function(
        "() => document.getElementById('restoreResult').classList.contains('visible')"
        " || document.getElementById('restoreError').classList.contains('visible')", timeout=120_000)


def test_option_off_by_default_and_only_for_word_excel(page, tmp_path):
    assert not page.is_checked("#restorableToggle")
    _fill_values(page)
    _select(page, make_pdf(tmp_path / "in.pdf", SEC))
    assert page.is_disabled("#restorableToggle")
    assert "この形式では使えません" in page.text_content("#restorableNote")
    _select(page, make_docx(tmp_path / "in.docx", SEC))
    assert not page.is_disabled("#restorableToggle") and not page.is_checked("#restorableToggle")
    assert "この形式では使えません" not in page.text_content("#restorableNote")
    # 選んだ後で PDF に替えると、チェックが外れる（PDF に番号が付くと思わせない）
    _toggle_restorable(page)
    assert page.is_checked("#restorableToggle")
    _select(page, tmp_path / "in.pdf")
    assert not page.is_checked("#restorableToggle") and page.is_disabled("#restorableToggle")


def test_mask_without_option_has_no_table(page, tmp_path):
    _fill_values(page)
    _select(page, make_docx(tmp_path / "in.docx", SEC))
    out = _mask(page, tmp_path)
    assert not _visible(page, "#tableBox")
    assert not TOKEN.search(all_text(out))


@pytest.mark.parametrize("maker,ext", [(make_docx, ".docx"), (make_xlsx, ".xlsx")])
def test_mask_then_restore(page, tmp_path, maker, ext):
    src = maker(tmp_path / ("原本" + ext), SEC)
    _fill_values(page)
    _select(page, src)
    _toggle_restorable(page)
    masked = _mask(page, tmp_path)
    assert _visible(page, "#tableBox")
    assert "社外に出さないでください" in page.text_content("#tableBox")
    table = _save(page, "#tableLink", tmp_path)
    assert table.name == masked.stem + "_対応表（社外に出さない）.json"
    assert not ooxml_leaks(masked, SECRETS) and TOKEN.search(all_text(masked))
    entries = json.loads(table.read_text(encoding="utf-8"))["entries"]
    assert set(SECRETS) <= {e["original"] for e in entries.values()}

    _restore(page, src, masked, table, tmp_path)
    assert not _visible(page, "#restoreError"), page.text_content("#restoreError")
    msg = page.text_content("#restoreMsg")
    assert re.fullmatch(r"戻した \d+ か所 ／ 戻せなかった 0 か所", msg), msg
    assert _visible(page, "#restoreOkBox") and not _visible(page, "#restoreProblemBox")
    restored = _save(page, "#restoreLink", tmp_path)
    assert restored.name.startswith("元に戻した_") and restored.suffix == ext
    assert not TOKEN.search(all_text(restored))
    if ext == ".docx":
        assert [p.text for p in docx.Document(restored).paragraphs] == [p.text for p in docx.Document(src).paragraphs]
    else:
        a, b = openpyxl.load_workbook(src), openpyxl.load_workbook(restored)
        assert a.sheetnames == b.sheetnames
        assert all(a.worksheets[0][r].value == b.worksheets[0][r].value for r in ("B1", "B2", "B3", "B4", "D1"))


def test_restore_lists_problems(page, tmp_path):
    src = make_docx(tmp_path / "原本.docx", SEC)
    _fill_values(page)
    _select(page, src)
    _toggle_restorable(page)
    masked = _mask(page, tmp_path)
    table = _save(page, "#tableLink", tmp_path)
    d = docx.Document(masked)
    d.add_paragraph("追記 《会社1》 <b>太字</b>")
    d.save(masked)
    _restore(page, src, masked, table, tmp_path)
    assert "戻せなかった 1 か所" in page.text_content("#restoreMsg")
    assert _visible(page, "#restoreProblemBox") and not _visible(page, "#restoreOkBox")
    assert "名前が変わっている" in page.text_content("#restoreProblemList")
    assert page.locator("#restoreProblemList b").count() == 0   # ファイル由来の文字を HTML として解釈しない
    restored = _save(page, "#restoreLink", tmp_path)
    assert docx.Document(restored).paragraphs[-1].text == "追記 《会社1》 <b>太字</b>"


def test_restore_error_and_recover(page, tmp_path):
    src = make_docx(tmp_path / "原本.docx", SEC)
    bad = tmp_path / "設定.json"
    bad.write_text('{"version": 2}', encoding="utf-8")
    _restore(page, src, src, bad, tmp_path)
    assert _visible(page, "#restoreError") and "対応表として読めません" in page.text_content("#restoreError")
    assert not _visible(page, "#restoreResult")
    assert not page.is_disabled("#btnRestore")   # 選び直してもう一度できる


def test_switch_back_keeps_mask_state(page, tmp_path):
    _fill_values(page)
    _select(page, make_docx(tmp_path / "in.docx", SEC))
    _toggle_restorable(page)
    page.click("#modeRestore")
    assert page.get_attribute("#modeRestore", "aria-pressed") == "true"
    page.click("#modeMask")
    assert _visible(page, "#mainForm") and not _visible(page, "#restoreForm")
    assert page.input_value('input[name="val_0"]') == SECRETS[0]
    assert "in.docx" in page.text_content("#selectedFileName")
    assert page.is_checked("#restorableToggle") and not page.is_disabled("#btnProcess")
    out = _mask(page, tmp_path)
    assert TOKEN.search(all_text(out))
