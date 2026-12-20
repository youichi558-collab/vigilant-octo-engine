"""旧形式（.doc/.xls/.ppt）: Microsoft Office で新形式に変換してからマスクする。

Office の自動操作は Windows 専用のため、テストでは変換方法を LibreOffice に差し替えて
「本物の旧形式ファイル → 変換 → マスク → 独立チェック」の流れ全体を確かめる。
Office 用の PowerShell スクリプトは、安全策が入っていることだけを静的に確かめる。
"""
import base64
import io
import json
import shutil
import subprocess
from pathlib import Path

import pytest

import legacy_office
from builders import make_docx, make_pptx, make_xlsx
from leak_check import ooxml_leaks

SOFFICE = shutil.which("soffice")
needs_soffice = pytest.mark.skipif(not SOFFICE, reason="LibreOffice が無い環境では旧形式ファイルを作れない")

_FILTERS = {".doc": "doc:MS Word 97", ".xls": "xls:MS Excel 97", ".ppt": "ppt:MS PowerPoint 97",
            ".docx": "docx:MS Word 2007 XML", ".xlsx": "xlsx:Calc MS Excel 2007 XML",
            ".pptx": "pptx:Impress MS PowerPoint 2007 XML"}


def soffice_convert(src: Path, dst: Path):
    outdir = dst.parent / "lo_out"
    outdir.mkdir(exist_ok=True)
    subprocess.run([SOFFICE, "--headless", "--norestore", "--convert-to", _FILTERS[dst.suffix],
                    "--outdir", str(outdir), str(src)], capture_output=True, timeout=300, check=True)
    (outdir / (src.stem + dst.suffix)).replace(dst)


@pytest.fixture(scope="session")
def legacy_files(tmp_path_factory):
    """builders で作った新形式を LibreOffice で旧形式に保存したもの"""
    if not SOFFICE:
        pytest.skip("LibreOffice なし")
    import conftest
    d = tmp_path_factory.mktemp("legacy")
    sm = dict(zip(("company", "person", "phone", "equip"), conftest.SECRETS))
    files = {}
    for maker, name in ((make_docx, "a.docx"), (make_xlsx, "b.xlsx"), (make_pptx, "c.pptx")):
        modern = maker(d / name, sm)
        legacy = d / (modern.stem + {".docx": ".doc", ".xlsx": ".xls", ".pptx": ".ppt"}[modern.suffix])
        soffice_convert(modern, legacy)
        files[legacy.suffix] = legacy
    return files


@pytest.fixture
def converter_calls():
    """変換方法を LibreOffice に差し替え、呼ばれた回数を数える"""
    calls = []

    def fake(src, dst):
        calls.append(src.suffix)
        soffice_convert(src, dst)

    legacy_office.clear_cache()
    previous = legacy_office.set_converter(fake)
    yield calls
    legacy_office.set_converter(previous)
    legacy_office.clear_cache()


@needs_soffice
@pytest.mark.parametrize("suffix", [".doc", ".xls", ".ppt"])
def test_legacy_masked_without_leak(tmp_path, rules, secrets, legacy_files, converter_calls, suffix):
    from mask_tool import output_suffix, process_file
    src = legacy_files[suffix]
    assert secrets[0].encode("utf-16-le") in src.read_bytes() or suffix == ".xls", "前提: 旧形式に値が入っている"
    out = tmp_path / ("out" + output_suffix(src.name))
    warnings = process_file(src, out, rules)
    assert out.suffix == legacy_office.LEGACY_TO_MODERN[suffix]
    assert ooxml_leaks(out, secrets) == {}
    assert any("変換" in w for w in warnings)


@needs_soffice
def test_app_legacy_flow(tmp_path, secrets, legacy_files, converter_calls):
    """画面: 候補検出・画像一覧・マスク実行で変換は1回だけ。出力は新形式で、検査も通る"""
    from app import app
    client = app.test_client()
    raw = legacy_files[".ppt"].read_bytes()

    def send(path, data=None):
        form = dict(data or {})
        form["file"] = (io.BytesIO(raw), "提案書.ppt")
        return client.post(path, data=form, content_type="multipart/form-data")

    values = [c["value"] for c in send("/scan_candidates").get_json()["candidates"]]
    assert any(secrets[0] in v for v in values)
    images = send("/extract_images").get_json()["images"]
    assert images and images[0]["part"].startswith("ppt/media/")
    resp = send("/process", {"literal_values": "\n".join(secrets)} | {"img_part": images[0]["part"]})
    assert resp.status_code == 200, resp.get_data(as_text=True)
    assert resp.headers["Content-Disposition"].rstrip('"').endswith(".pptx")
    out = tmp_path / "out.pptx"
    out.write_bytes(resp.data)
    assert ooxml_leaks(out, secrets) == {}
    assert json.loads(base64.b64decode(resp.headers["X-Mask-Audit"])) == []
    warnings = json.loads(base64.b64decode(resp.headers["X-Mask-Warnings"]))
    assert any("変換" in w for w in warnings)
    assert converter_calls == [".ppt"]


def test_app_reports_conversion_failure(tmp_path):
    """Office が無い等で変換できなければ、ファイルを返さずに理由を表示する"""
    from app import app

    def failing(src, dst):
        raise legacy_office.LegacyConversionError("Microsoft Office（Word）が見つからないため、旧形式（.doc）を変換できません")

    legacy_office.clear_cache()
    previous = legacy_office.set_converter(failing)
    try:
        resp = app.test_client().post("/process", data={
            "file": (io.BytesIO(b"\xd0\xcf\x11\xe0 dummy"), "old.doc"), "literal_values": "山田工業株式会社"},
            content_type="multipart/form-data")
    finally:
        legacy_office.set_converter(previous)
    assert resp.status_code == 400
    assert "Microsoft Office" in resp.get_json()["error"]


def test_encrypted_ppt_refused_before_office():
    """パスワード付き .ppt は PowerPoint が入力待ちで止まるため、開く前に断る"""
    called = []
    previous = legacy_office.set_converter(lambda s, d: called.append(s))
    legacy_office.clear_cache()
    try:
        with pytest.raises(legacy_office.LegacyConversionError, match="パスワード"):
            legacy_office.convert_legacy_bytes(b"xx" + "EncryptedSummary".encode("utf-16-le"), "a.ppt")
    finally:
        legacy_office.set_converter(previous)
    assert called == []


@pytest.mark.skipif(__import__("os").name == "nt", reason="Windows以外での案内文を確かめる")
def test_default_converter_needs_windows_office(tmp_path):
    src = tmp_path / "a.xls"
    src.write_bytes(b"x")
    with pytest.raises(legacy_office.LegacyConversionError, match="Microsoft Office"):
        legacy_office.convert_with_office(src, tmp_path / "a.xlsx")


@pytest.mark.parametrize("suffix", [".doc", ".xls", ".ppt"])
def test_office_scripts_have_safety_settings(suffix):
    script = legacy_office.OFFICE_SCRIPTS[suffix]
    assert "AutomationSecurity = 3" in script  # マクロを強制無効
    assert "RemovePersonalInformation" in script  # 操作した人の名前を書き込まない
    assert "$env:MASK_SRC" in script and "$env:MASK_DST" in script  # パスは環境変数で渡す
    if suffix == ".doc":
        assert "Documents.Open($env:MASK_SRC, $false, $true, $false, '__mask_tool_no_password__')" in script
    if suffix == ".xls":
        assert "Workbooks.Open($env:MASK_SRC, 0, $true," in script  # リンク更新なし・読み取り専用
        assert "__mask_tool_no_password__" in script
    if suffix == ".ppt":
        assert "Presentations.Open($env:MASK_SRC, -1, 0, 0)" in script  # 読み取り専用・ウィンドウなし
        assert "$userHadOpen -eq 0" in script  # 利用者のPowerPointを終了させない


def test_parallel_requests_share_one_conversion(legacy_files):
    """画面は候補検出と画像一覧を同時に送る。変換は1回だけ、衝突させない"""
    import threading
    calls = []
    active = []

    def slow(src, dst):
        active.append(1)
        assert len(active) == 1, "変換が同時に走った"
        calls.append(src)
        import time
        time.sleep(0.2)
        soffice_convert(src, dst)
        active.pop()

    legacy_office.clear_cache()
    prev = legacy_office.set_converter(slow)
    try:
        raw = legacy_files[".xls"].read_bytes()
        out, errs = [], []

        def run():
            try:
                out.append(legacy_office.convert_legacy_bytes(raw, "a.xls"))
            except Exception as e:  # noqa: BLE001
                errs.append(e)
        ts = [threading.Thread(target=run) for _ in range(3)]
        [t.start() for t in ts]
        [t.join() for t in ts]
    finally:
        legacy_office.set_converter(prev)
        legacy_office.clear_cache()
    assert not errs and len(out) == 3 and len(calls) == 1


def test_unexpected_converter_error_becomes_conversion_error(legacy_files):
    def boom(src, dst):
        raise RuntimeError("COM failure")

    legacy_office.clear_cache()
    prev = legacy_office.set_converter(boom)
    try:
        with pytest.raises(legacy_office.LegacyConversionError):
            legacy_office.convert_legacy_bytes(legacy_files[".doc"].read_bytes(), "a.doc")
    finally:
        legacy_office.set_converter(prev)
