#!/usr/bin/env python3
"""サンプル（samples/files/）を、画面と同じ経路（Flaskの /scan_candidates → /extract_images →
/process）でマスクし、マスク後のファイルをツール自身の検査とは独立した方法
（tests/leak_check.py）で調べる。

画面で利用者がする操作を次のように真似る:
  - 入力欄: samples/サンプル値.json の値（設定の読込と同じ）
  - 自動パターン: すべてON
  - 検出候補: サンプル値.json の candidates をチェック
  - 画像: 一覧に出た画像をすべて選ぶ（ロゴ・スクリーンショットの中の文字は自動では見つからないため）
  - 範囲指定: スキャンPDFの2ページ目（文字の層が無い名刺）と、写真の銘板を囲む

使い方:
  cd tools/mask
  python samples/check_samples.py
出力: samples/masked/（コミットしない）
"""
import base64
import io
import json
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
MASK_DIR = HERE.parent
sys.path.insert(0, str(MASK_DIR))
sys.path.insert(0, str(MASK_DIR / "tests"))

import make_samples as S  # noqa: E402

# 残っていてはいけない値（入力した値＋書式パターンで消えるべき値＋姓だけ・空白なしの表記）
SECRETS = list(dict.fromkeys(
    list(S.SAMPLE_VALUES.values()) + [S.P1_FAMILY, S.P1_NOSPACE, S.TEL, S.FAX, S.MAIL, S.ZIP,
                                      "192.168.10.21", "00:1A:2B:3C:4D:5E"]))

# 範囲指定（画面で囲む操作）。PDFは pt、画像は表示上の画素
REGIONS = {
    "05_スキャン_注文書.pdf": [{"page": 1, "x0": 75, "y0": 95, "x1": 385, "y1": 285}],
    "06_現場写真_スマホ縦.jpg": [{"page": 0, "x0": 240, "y0": 410, "x1": 660, "y1": 650}],
    "06_監視画面.png": [{"page": 0, "x0": 0, "y0": 0, "x1": 800, "y1": 40},
                       {"page": 0, "x0": 410, "y0": 390, "x1": 800, "y1": 430}],
}


def use_libreoffice_for_legacy():
    """Windows+Office が無い環境では、旧形式の変換を LibreOffice で代用する"""
    import shutil
    import subprocess
    import legacy_office
    if sys.platform == "win32" or not shutil.which("soffice"):
        return
    filters = {".docx": "docx:MS Word 2007 XML", ".xlsx": "xlsx:Calc MS Excel 2007 XML",
               ".pptx": "pptx:Impress MS PowerPoint 2007 XML"}

    def convert(src, dst):
        outdir = dst.parent / "lo_out"
        outdir.mkdir(exist_ok=True)
        subprocess.run(["soffice", "--headless", "--norestore", "--convert-to", filters[dst.suffix],
                        "--outdir", str(outdir), str(src)], capture_output=True, timeout=300, check=True)
        (outdir / (src.stem + dst.suffix)).replace(dst)
    legacy_office.set_converter(convert)
    print("（旧形式は Microsoft Office の代わりに LibreOffice で変換して確認）")


def leaks(path: Path) -> dict:
    from leak_check import image_leaks, ooxml_leaks, pdf_leaks, find_in_text
    suf = path.suffix.lower()
    if suf in (".docx", ".xlsx", ".pptx"):
        return ooxml_leaks(path, SECRETS)
    if suf == ".pdf":
        return pdf_leaks(path, SECRETS)
    if suf in (".jpg", ".png"):
        found = image_leaks(path, SECRETS)
        return {"画像ファイル": found} if found else {}
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError:
        text = raw.decode("cp932")
    found = find_in_text(text, SECRETS)
    return {"本文": found} if found else {}


def main():
    from app import app, parse_config, CONFIG_PATH
    use_libreoffice_for_legacy()
    settings = json.loads((HERE / "サンプル値.json").read_text(encoding="utf-8"))
    config = parse_config(CONFIG_PATH)
    form_base = {}
    for i, rule in enumerate(config["value_rules"]):
        if rule["key"] in settings["values"]:
            form_base[f"val_{i}"] = settings["values"][rule["key"]]
    for i, _ in enumerate(config["pattern_rules"]):
        form_base[f"pat_{i}"] = "on"
    form_base["auto_scan_candidates"] = json.dumps(settings["candidates"], ensure_ascii=False)

    out_dir = HERE / "masked"
    out_dir.mkdir(exist_ok=True)
    client = app.test_client()
    ok = True
    for src in sorted((HERE / "files").iterdir()):
        raw = src.read_bytes()

        def upload(extra=None):
            d = {"file": (io.BytesIO(raw), src.name)}
            d.update(extra or {})
            return d

        print(f"\n■ {src.name}")
        cands = client.post("/scan_candidates", data=upload(), content_type="multipart/form-data").get_json()
        found_vals = [c["value"] for c in cands.get("candidates", [])]
        missed = [v for v in S.SAMPLE_VALUES.values() if not any(v.replace(" ", "") in f.replace(" ", "") for f in found_vals)]
        print(f"  自動検出候補 {len(found_vals)}件" + (f"（候補に出なかった入力値: {len(missed)}件）" if missed else ""))

        form = dict(form_base)
        if src.suffix.lower() in (".docx", ".xlsx", ".pptx", ".doc", ".xls", ".ppt", ".pdf"):
            imgs = client.post("/extract_images", data=upload(), content_type="multipart/form-data").get_json()
            images = imgs.get("images", [])
            if src.suffix.lower() == ".pdf":
                form["img_xref"] = [str(i["xref"]) for i in images if "xref" in i and src.name.startswith("04")]
            else:
                form["img_part"] = [i["part"] for i in images if "part" in i]
            print(f"  画像一覧 {len(images)}件 → すべて選択" if images else "  画像一覧 なし")
        if src.name in REGIONS:
            form["regions"] = json.dumps(REGIONS[src.name])
            print(f"  範囲指定 {len(REGIONS[src.name])}か所")

        resp = client.post("/process", data=upload(form), content_type="multipart/form-data")
        if resp.status_code != 200:
            print(f"  ✗ エラー: {resp.get_json()}")
            ok = False
            continue
        from mask_tool import output_suffix
        out = out_dir / (src.stem + "_masked" + output_suffix(src.name))
        out.write_bytes(resp.data)
        warnings = json.loads(base64.b64decode(resp.headers.get("X-Mask-Warnings", "W10=")).decode())
        audit = json.loads(base64.b64decode(resp.headers.get("X-Mask-Audit", "W10=")).decode())
        for w in warnings:
            print(f"  ⚠ {w}")
        print(f"  ツールのマスク後検査: {'残存なし' if not audit else f'{len(audit)}件指摘'}")
        for a in audit[:10]:
            print(f"    - {a}")
        found = leaks(out)
        if found:
            ok = False
            print("  ✗ 独立チェックで残存あり:")
            for where, vals in found.items():
                print(f"    - {where}: {vals}")
        else:
            print(f"  ✓ 独立チェック: 残存なし → {out.name}")
    print("\n結果:", "すべて残存なし" if ok else "残存・エラーあり（上を参照）")
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
