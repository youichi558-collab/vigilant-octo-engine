#!/usr/bin/env python3
"""
マスクツール Web UI

起動:
  （リポジトリの直下で）
  python app.py
  → ブラウザで http://localhost:5000 を開く
"""

import base64
from datetime import datetime
import io
import json
import os
import re
import secrets
import shutil
import socket
import tempfile
import threading
import time
import webbrowser
import zipfile
from pathlib import Path

import yaml
from flask import Flask, jsonify, render_template, request, send_file

from mask_tool import _literal_rules, apply_rules, OOXML_MEDIA_PREFIXES, SUPPORTED_LABEL, MaskRule, UnsupportedFormatError, as_modern, audit_file, is_supported, output_suffix, audit_pdf, extract_page_text_candidates, extract_pdf_images, extract_xlsx_images, last_restore_table, process_file, render_pdf_pages, reject_locked, scan_text_candidates, scan_file_candidates, tolerant_pattern, address_pattern, address_extra_values, address_number_after_mask, person_name_split, single_char_name_pattern, reading_patterns, reading_available, company_short_forms, company_reading_patterns, code_patterns, company_core, company_core_pattern, project_pattern, name_initial_patterns
from image_mask import IMAGE_SUFFIXES, ImageNotSupported, render_image_preview
from restore_tool import load_table, restore_file

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100MB

CONFIG_PATH = Path(__file__).parent / "mask_config.yaml"

# 「あとで元に戻せるようにする」で作った対応表。マスク済みファイルとは別に受け取らせるため、
# 受け取りに来るまでメモリに持つ（ファイルには書かない。1回渡したら消す。多くても直近20件）
_TABLES: dict[str, tuple[str, bytes]] = {}
_TABLES_MAX = 20
RESTORABLE_SUFFIXES = (".docx", ".xlsx", ".doc", ".xls")


@app.errorhandler(413)
def too_large(_e):
    """上限を超えたファイル。既定のHTMLの413だと画面に理由が出ない"""
    limit = app.config["MAX_CONTENT_LENGTH"] // (1024 * 1024)
    return jsonify({"error": f"ファイルが大きすぎます（上限 {limit}MB）。ページやシートを分けてから試してください"}), 413


@app.after_request
def no_cache(response):
    """ブラウザが古いUIをキャッシュして修正が反映されない事故を防ぐ"""
    response.headers["Cache-Control"] = "no-store"
    return response


def parse_config(config_path: Path) -> dict:
    """YAMLを読み込み、value規則とpattern規則に分けて返す"""
    data = yaml.safe_load(config_path.read_text(encoding="utf-8"))
    value_rules = []
    pattern_rules = []
    for i, m in enumerate(data.get("masks", [])):
        label = m.get("label", "《MASKED》")
        if "value" in m:
            # key は設定の保存・読込で欄を対応付ける識別子。同じラベルの欄が
            # 複数あるため label では区別できない。未指定なら通し番号で代用する。
            value_rules.append({
                "key": str(m.get("key") or f"value_{i}"),
                # 入力欄の上に出す項目名（「客先名(正式)」等）。置き換え後のラベルは
                # どの欄も《マスク》で区別にならないため、何を入れる欄かはこれで示す
                "name": str(m.get("value") or ""),
                "placeholder": "マスクする値を入力",
                "label": label,
                "value": "",
            })
        elif "pattern" in m:
            pattern_rules.append({
                "key": str(m.get("key") or f"pattern_{i}"),
                "pattern": m["pattern"],
                "label": label,
            })
    return {"value_rules": value_rules, "pattern_rules": pattern_rules}


def collect_entered_values(form: dict, value_rules: list) -> list[tuple[str, str]]:
    """置き換えリストに入力された (値, ラベル) を集める"""
    entered = []
    for i, rule in enumerate(value_rules):
        val = form.get(f"val_{i}", "").strip()
        if not val:
            continue
        entered.append((val, rule["label"]))
        # 欄が足りないと「霧島 遥人、綾瀬 真琴」のように1つの欄へ区切って入れる。
        # 全体のままだと一致する所が無く、どちらの名前も残る。区切った一つずつも対象にする
        # 「・」（外国人名・社名）と半角の「/」（図番 A/B 等）は値の一部なので区切りにしない。
        # 区切った後が1文字・数字だけ（「1,234」の 234 等）になるものは、関係ない所まで
        # 消えるので対象にしない（全体のままのルールは残る）
        parts = [p.strip() for p in VALUE_SEPARATORS.split(val)]
        if len(parts) > 1:
            entered.extend((p, rule["label"]) for p in parts
                           if len(p) >= 2 and not re.fullmatch(r"[\d\W_]+", p))
    return entered


VALUE_SEPARATORS = re.compile(r"[、,，／;；\n]")


def build_pattern_rules(form: dict, pattern_rules: list) -> list[MaskRule]:
    """ONになっている自動検出パターンのルールを設定ファイルの順で返す。

    順序に意味がある（電話番号を郵便番号より先に適用する等）ため並べ替えない。
    """
    rules = []
    for i, rule in enumerate(pattern_rules):
        if form.get(f"pat_{i}") == "on":
            try:
                rules.append(MaskRule(pattern=re.compile(rule["pattern"]), label=rule["label"]))
            except re.error:
                pass
    return rules


# 氏名・住所を入れる欄（mask_config.yaml の key）と、検出候補の種類
PERSON_KEYS = ("customer_person", "own_person")
ADDRESS_KEYS = ("customer_address",)
PERSON_LABELS = ("個人名", "担当者名", "会社名/個人名")
ADDRESS_LABELS = ("住所",)
COMPANY_KEYS = ("customer_full", "customer_short", "customer_abbrev", "own_company", "vendor")
COMPANY_LABELS = ("会社名",)
CODE_KEYS = ("equipment_no", "machine_no", "drawing_no", "order_no", "serial_no")
PROJECT_KEYS = ("project_name",)
PROJECT_LABELS = ("プロジェクト名",)


def expand_name_address(entries: list[tuple[str, str, str]]) -> tuple[list[tuple[str, str]], list[tuple[str, str, str]], list[str]]:
    """(値, ラベル, 種類) から、別の書き方も消すための値と正規表現を作る。

    氏名は文書中で姓だけ・名だけで書かれることが多い（「鈴木様」「一郎さん」）。
    住所は丁目番地とハイフン、都道府県・市の省略、ビル名の有無で書き方が変わる。
    入れた書き方1つだけでは、残りの書き方がそのまま社外に出る。
    戻り値は (追加の値, 正規表現 (値, ラベル, 正規表現), 画面に出す警告)。
    1文字の姓・名は名前として書かれた所だけに一致する正規表現にする。"""
    extra, regexes, warnings, guessed = [], [], [], []
    person_values = [v for v, _, k in entries if k in ("person", "person_candidate")]
    for val, label, kind in entries:
        if kind in ("person", "person_candidate"):
            # 入力欄の氏名は分けられなければ知らせる。候補は氏名とは限らないので推測しない
            parts = person_name_split(val, guess=(kind == "person"))
            if parts == [] and kind == "person_candidate":
                # 辞書に無い姓でも、文書に姓だけの書き方（「霧島様」）が別の候補として
                # あれば、それで区切れる（「霧島遥人」→ 霧島・遥人）
                parts = _split_by_other(val, person_values)
            if parts is None:
                # 分けられないまま通すと、姓だけ・名だけで書かれた所が黙って残る
                warnings.append(f"「{val}」を姓と名に分けられませんでした。姓だけ・名だけで書かれた所は"
                                f"消えていない可能性があります。姓と名の間に空白を入れて入力し直してください")
                continue
            for i, p in enumerate(parts):
                if len(p) >= 2:
                    extra.append((p, label))
                else:
                    regexes.append((p, label, single_char_name_pattern(p, surname=(i == 0))))
            # 読み（すずき・スズキ・SUZUKI）も推測して消す。姓と名を続けた読み（スズキイチロウ）も
            words = parts or ([val] if re.fullmatch(r"[一-龥々]{2,4}", val) else [])
            readings = [r for w in words for r in reading_patterns(w)]
            if len(parts or []) == 2:
                readings += [r for r in reading_patterns("".join(parts))[:2] if len(r[0]) >= 4]
                both = [reading_patterns(w) for w in parts]
                if all(both):
                    for i in (0, 1):  # ひらがな・カタカナ
                        kana = both[0][i][0] + both[1][i][0]
                        readings.append((kana, tolerant_pattern(kana)))
            for shown, pat in readings:
                regexes.append((shown, label, pat))
                guessed.append(shown)
            if len(parts or []) == 2:
                # 「鈴木(一)」「I.Suzuki」のように名・姓を頭文字にした書き方
                regexes += [(shown, label, pat) for shown, pat in name_initial_patterns(*parts)]
        elif kind == "code":
            for shown, pat in code_patterns(val):
                regexes.append((shown, label, pat))
        elif kind == "project":
            found = project_pattern(val)
            if found:
                regexes.append((found[0], label, found[1]))
        elif kind == "company":
            # 会社の種類（株式会社・㈱ 等）の位置や有無を変えた書き方（㈱瑞穂野ケミカル・瑞穂野ケミカルさん）
            found = company_core_pattern(val)
            if found:
                # 入れた値そのもののルールより先に当てる（同じ長さなら正規表現が先）。値そのもののルールは字の間の
                # 改行も許すので、先に当たると次の行の頭の (株) まで取り込み、行がつながる
                regexes.append((val, label, found[1]))
            elif company_core(val) != val.strip(" 　"):
                warnings.append(f"「{val}」は、会社の種類（株式会社等）を除いた「{company_core(val)}」が一般の語・地名のため、"
                                f"種類を付けずに書かれた所は消していません。消す場合は、その書き方も入力欄に入れてください")
            for f in company_short_forms(val):
                extra.append((f, label))
                guessed.append(f)
            for shown, pat in company_reading_patterns(val):
                regexes.append((shown, label, pat))
                guessed.append(shown)
        elif kind == "address":
            pat = address_pattern(val)
            if pat:
                regexes.append((val, label, pat))
            after = address_number_after_mask(val)
            if after:
                # 値の長さを短くして、住所そのもののルールより後に当てる
                regexes.append(("", label, after))
            extra += [(p, label) for p in address_extra_values(val)]
    guessed = list(dict.fromkeys(guessed))
    if guessed:
        # 読みや略し方は推測なので外れることがある。何を消したかを見せて、違えば入力欄に正しい書き方を入れてもらう
        shown = "、".join(guessed[:30]) + (f" ほか{len(guessed) - 30}件" if len(guessed) > 30 else "")
        warnings.append(f"入れた・選んだ氏名・会社名から推測した読み・略し方も消しました: {shown}。"
                        f"推測は外れることがあります。違う読み・略し方で書かれていれば、その書き方も入力欄に入れてください")
    if not reading_available() and any(k in ("person", "person_candidate", "company") for _, _, k in entries):
        warnings.append("読みの辞書（pykakasi）が入っていないため、氏名・会社名の読み（すずき・SUZUKI 等）を推測できませんでした。"
                        "起動.bat で起動し直すと入ります")
    return extra, regexes, warnings


def _split_by_other(val: str, others: list[str]) -> list[str]:
    """他の候補が val の先頭（姓）か末尾（名）なら、そこで分ける"""
    for o in sorted(others, key=len, reverse=True):
        if o == val or not (1 <= len(o) < len(val)):
            continue
        rest = val[len(o):] if val.startswith(o) else val[:-len(o)] if val.endswith(o) else ""
        rest = rest.strip(" 　")
        if 1 <= len(rest) <= 4 and re.fullmatch(r"[一-龥々ァ-ヶーぁ-ん]+", rest):
            return [o, rest] if val.startswith(o) else [rest, o]
    return []


def entry_kind(key: str = "", label: str = "") -> str:
    if key.startswith(PERSON_KEYS):
        return "person"
    if key.startswith(COMPANY_KEYS) or label in COMPANY_LABELS:
        return "company"
    if key.startswith(CODE_KEYS):
        return "code"
    if key.startswith(PROJECT_KEYS) or label in PROJECT_LABELS:
        return "project"
    if label in PERSON_LABELS:
        return "person_candidate"
    if key.startswith(ADDRESS_KEYS) or label in ADDRESS_LABELS:
        return "address"
    return ""


def build_literal_rules(entries: list[tuple[str, str]],
                        regexes: list[tuple[str, str, str]] = ()) -> list[MaskRule]:
    """値そのものを消すルールを、長い値から順に適用されるよう並べて返す。

    ルールは上から順に置換されるため、短い値が先だと長い値の一部しか消えない
    （「山田」を先に適用すると「山田工業株式会社」→「《マスク》工業株式会社」）。
    入力欄はどれも同じで候補の並びも検出順なので、利用者側では順序を制御できない。
    """
    rules = []
    seen = set()
    # 住所の正規表現は、同じ住所の値そのものより先に（より広く一致するので）当てる
    items = [(val, label, pat, 1) for val, label, pat in regexes] + \
            [(val, label, None, 0) for val, label in entries]
    for val, label, pat, is_re in sorted(items, key=lambda x: (len(x[0]), x[3]), reverse=True):
        if pat is None and val in seen:
            continue
        seen.add(val)
        rules.append(MaskRule(pattern=re.compile(pat or tolerant_pattern(val)), label=label, literal=True))
    return rules


@app.route("/")
def index():
    config = parse_config(CONFIG_PATH)
    return render_template("index.html", **config)


# 壊れたファイル（拡張子と中身が合わない等）を読もうとした例外をそのままにすると HTTP 500 になり、
# 画面はサーバーの故障として扱う。原因はファイルの方なので、そう分かる文を返す
UNREADABLE = "ファイルを読めません（壊れているか、拡張子と中身が合っていない可能性があります）"


def _unreadable_input(path, suffix):
    """/process が失敗したとき、原因が「ファイルを開けない」ことかを調べる（PDF・新形式の Office だけ）"""
    try:
        if suffix == ".pdf":
            import fitz
            fitz.open(str(path)).close()
            return False
        if suffix in (".docx", ".xlsx", ".pptx"):
            with zipfile.ZipFile(str(path)) as z:
                return "[Content_Types].xml" not in z.namelist()
    except Exception:  # noqa: BLE001
        return True
    return False


@app.route("/render_pages", methods=["POST"])
def render_pages():
    file = request.files.get("file")
    if not file:
        return jsonify({"pages": [], "total": 0})
    pdf_bytes = file.read()

    # 画像ファイル単体: 1枚として表示し、座標は実際の画素（向きを直した後）で扱う
    if Path(file.filename or "").suffix.lower() in IMAGE_SUFFIXES:
        try:
            return jsonify({"pages": [render_image_preview(pdf_bytes)], "total": 1, "text_lines": []})
        except ImageNotSupported as e:
            return jsonify({"pages": [], "total": 0, "text_lines": [], "error": str(e)})

    # ページとして表示できるのは PDF と画像だけ。それ以外（テキスト・Office 等）を PDF として
    # 開こうとすると例外で HTTP 500 になり、画面に「サーバーを起動し直して」と出てしまう
    if Path(file.filename or "").suffix.lower() != ".pdf":
        return jsonify({"pages": [], "total": 0, "text_lines": [],
                        "error": "ページを表示できるのは PDF と画像だけです"})

    try:
        reject_locked(file.filename or "", pdf_bytes)
    except UnsupportedFormatError as e:
        return jsonify({"pages": [], "total": 0, "text_lines": [], "error": str(e)})
    try:
        import fitz
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        total = len(doc)
        doc.close()
    except ImportError:
        total = 0
    except Exception:  # noqa: BLE001
        return jsonify({"pages": [], "total": 0, "text_lines": [], "error": UNREADABLE})

    try:
        page_num = int(request.form.get("page_num", 1)) - 1  # 0-indexed
    except ValueError:
        page_num = 0
    page_num = max(0, min(page_num, total - 1))

    try:
        pages = render_pdf_pages(pdf_bytes, max_pages=1, start_page=page_num)
        text_lines = extract_page_text_candidates(pdf_bytes, page_num)
    except Exception:  # noqa: BLE001
        return jsonify({"pages": [], "total": 0, "text_lines": [], "error": UNREADABLE})
    return jsonify({"pages": pages, "total": total, "text_lines": text_lines})


@app.route("/scan_candidates", methods=["POST"])
def scan_candidates():
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify({"candidates": []})
    raw = file.read()
    try:
        candidates = scan_file_candidates(file.filename, raw)
    except UnsupportedFormatError as e:
        return jsonify({"candidates": [], "error": str(e)})
    except Exception:  # noqa: BLE001
        return jsonify({"candidates": [], "error": UNREADABLE})
    # 中身が ZIP でない Office ファイルは候補が空で返り、「候補なし」に見えてしまう
    if Path(file.filename).suffix.lower() in (".xlsx", ".pptx", ".docx") and not zipfile.is_zipfile(io.BytesIO(raw)):
        return jsonify({"candidates": [], "error": UNREADABLE})
    # ファイル名にしか無い客先名（本文は「貴社」等）も候補に出す。出力のファイル名も同じ規則で置き換わる
    seen = {c["value"] for c in candidates}
    for c in scan_text_candidates(Path(file.filename).stem.replace("_", " ")):
        if c["value"] not in seen:
            candidates.append({**c, "label": f"{c['label']}（ファイル名）"})
            seen.add(c["value"])
    return jsonify({"candidates": candidates})


@app.route("/extract_images", methods=["POST"])
def extract_images():
    """ロゴ・写真の一覧を返す。識別子はPDFがxref、XLSX/PPTXがZIP内のパス。"""
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify({"images": []})
    raw = file.read()
    try:
        # 旧形式は新形式に変換した結果の画像を返す（マスク実行時も同じ変換結果を使う）
        filename, raw = as_modern(file.filename, raw)
    except UnsupportedFormatError as e:
        return jsonify({"images": [], "error": str(e)})
    suffix = Path(filename).suffix.lower()
    if suffix in (".xlsx", ".pptx", ".docx"):
        # 中身が ZIP でないと一覧が空で返り、「画像なし」に見えてしまう
        if not zipfile.is_zipfile(io.BytesIO(raw)):
            return jsonify({"images": [], "error": UNREADABLE})
        try:
            return jsonify({"images": extract_xlsx_images(io.BytesIO(raw))})
        except Exception:  # noqa: BLE001
            return jsonify({"images": [], "error": UNREADABLE})
    if suffix == ".pdf":
        try:
            return jsonify({"images": extract_pdf_images(raw)})
        except Exception:  # noqa: BLE001
            return jsonify({"images": [], "error": UNREADABLE})
    if not is_supported(filename):
        # 「画像なし」に見せない
        return jsonify({"images": [], "error": f"このファイル形式（{suffix or '(拡張子なし)'}）には対応していません。"
                                               f"対応形式: {SUPPORTED_LABEL}"})
    # テキスト・画像ファイル単体には、選んで塗る画像の一覧が無い（PDF として開くと例外で HTTP 500 になっていた）
    return jsonify({"images": []})


@app.route("/process", methods=["POST"])
def process():
    file = request.files.get("file")
    if not file or not file.filename:
        return jsonify({"error": "ファイルが選択されていません"}), 400

    if not is_supported(file.filename):
        # 原本を「マスク済み」として返すと、中身が丸ごと残ったファイルが社外に出る
        suffix = Path(file.filename).suffix.lower() or "(拡張子なし)"
        return jsonify({"error": f"このファイル形式（{suffix}）には対応していないため処理できません。"
                                 f"対応形式: {SUPPORTED_LABEL}"}), 400

    config = parse_config(CONFIG_PATH)

    # 自動検出候補パネルでチェックされた値。種別ラベル(会社名/電話番号/個人名など)を
    # 引き継ぎ、マスク後の置換文字列にも反映する（一律「検出候補」にすると何の情報が
    # 隠されたのか分からなくなるため）。"(略記)"/"(推定)"/"(ラベル)" 等の検出方式を示す
    # 補足はUI上の区別用なので、置換ラベルには含めない。
    try:
        auto_scan_candidates = json.loads(request.form.get("auto_scan_candidates", "[]"))
    except Exception:
        auto_scan_candidates = []

    auto_scan_vals = []
    address_regexes_pre = []
    literal_entries = collect_entered_values(request.form, config["value_rules"])
    kinded = [(part.strip(), r["label"], entry_kind(key=r["key"]))
              for i, r in enumerate(config["value_rules"])
              for part in {request.form.get(f"val_{i}", ""),
                           *VALUE_SEPARATORS.split(request.form.get(f"val_{i}", ""))}]
    for item in auto_scan_candidates:
        val = str(item.get("value", "")).strip()
        if not val:
            continue
        raw_label = str(item.get("label") or "検出候補").strip()
        base_label = raw_label.split("(")[0].split("（")[0].strip() or "検出候補"
        # 検出方式の呼び名がそのまま置換文字列になると不自然なため、意味の通る表記に寄せる
        base_label = {"姓のみ": "個人名"}.get(base_label, base_label)
        kind = entry_kind(label=base_label)
        if kind == "person_candidate" and re.fullmatch(r"[一-龥々]", val):
            # 1文字の姓（森・林）をどこでも消すと「森林」「竹林」まで消えるので、名前として書かれた所だけ
            # （PDFの文字単位の照合・マスク後検査の候補一覧にも入れない。入れるとどこでも消える）
            address_regexes_pre.append((val, f"《{base_label}》", single_char_name_pattern(val, surname=True)))
            continue
        auto_scan_vals.append(val)
        literal_entries.append((val, f"《{base_label}》"))
        kinded.append((val, f"《{base_label}》", kind))

    # 氏名の姓だけ・名だけ、住所の別の書き方も消す
    extra, address_regexes, name_warnings = expand_name_address(
        list(dict.fromkeys(k for k in kinded if k[0] and k[2])))
    literal_entries += extra
    address_regexes = address_regexes_pre + address_regexes

    # 値そのものを消すルールを先に（長い値から）、書式パターンは設定順で後に適用する
    rules = build_literal_rules(literal_entries, address_regexes) + build_pattern_rules(
        request.form, config["pattern_rules"])

    image_xrefs = [int(x) for x in request.form.getlist("img_xref") if x.isdigit()]

    # XLSX/PPTXの画像はZIP内のパスで指定する。想定外のパートを書き換えないよう、
    # 画像の置き場所（xl/media/・ppt/media/）だけを受け付ける。
    image_parts = [p for p in request.form.getlist("img_part")
                   if p.startswith(OOXML_MEDIA_PREFIXES) and ".." not in p]

    try:
        regions = json.loads(request.form.get("regions", "[]"))
    except Exception:
        regions = []

    # テキスト候補のbboxもregionsに追加（テキスト検索より確実）
    try:
        candidate_regions = json.loads(request.form.get("candidate_regions", "[]"))
        regions.extend(candidate_regions)
    except Exception:
        pass

    # テキスト候補の文字列: 全ページ走査で同じ文字列を含む行も黒塗りする
    try:
        candidate_texts = [t for t in json.loads(request.form.get("candidate_texts", "[]")) if t.strip()]
    except Exception:
        candidate_texts = []

    # 自動検出候補(candidate_val)もPDFでは文字単位の頑健な照合(_redact_text_occurrences)に
    # 合流させる。rulesだけに頼ると page.search_for() の単純一致に頼ることになり、
    # テキストが複数オブジェクトに分割されている場合などに黒塗りが抜けることがある。
    for val in auto_scan_vals:
        if val not in candidate_texts:
            candidate_texts.append(val)

    # 形式マスク: チェックした候補を形式パターンに汎化して全ページ照合
    generalize = request.form.get("generalize") == "on"

    suffix = Path(file.filename).suffix.lower()
    is_image = suffix in IMAGE_SUFFIXES
    # 画像は範囲が無くても埋め込み情報を取り除いて返す（その旨は警告で表示する）
    if not is_image and not rules and not image_xrefs and not image_parts and not regions and not candidate_texts:
        return jsonify({"error": "有効なマスクルールがありません。値を入力するか自動パターンをONにしてください"}), 400

    out_suffix = output_suffix(file.filename)  # 旧形式は新形式で出力する
    # ファイル名にも客先名・設備番号を入れることが多い（「○○様_納入仕様書.docx」）。
    # 元の名前にマスクのルールを当てる方式は、入力していない値や書き方の違いが微妙に残り、
    # 《マスク》の字が名前に入って不自然だった。元の名前は一切使わず、日時だけの名前にする
    output_name = "マスク済み_" + datetime.now().strftime("%Y%m%d_%H%M%S") + out_suffix

    # 一時フォルダーには原本の写し（機密そのもの）とマスク済みファイルが入る。
    # 成功・失敗のどの経路でも、検査まで済ませてから必ず消す（finally）
    tmp_dir = Path(tempfile.mkdtemp())
    tmp_in = tmp_dir / ("input" + suffix)
    tmp_out = tmp_dir / ("output" + out_suffix)
    audit_headers = {}
    try:
        file.save(str(tmp_in))
        warnings = process_file(tmp_in, tmp_out, rules,
                     image_xrefs if suffix == ".pdf" else None,
                     regions if (suffix == ".pdf" or is_image) else None,
                     candidate_texts if suffix == ".pdf" else None,
                     generalize,
                     image_parts=image_parts if out_suffix in (".xlsx", ".pptx", ".docx") else None,
                     restorable=request.form.get("restorable") == "on")
        table = last_restore_table()
        output_bytes = tmp_out.read_bytes()

        # マスク後検査: 対象がまだ残っている箇所を特定してヘッダーで返す
        try:
            if suffix == ".pdf":
                flagged = audit_pdf(tmp_out, candidate_texts, rules, generalize)
            else:
                flagged = audit_file(output_name, output_bytes, candidate_texts, rules, generalize)
            audit_json = json.dumps(flagged[:50], ensure_ascii=False)
            audit_headers["X-Mask-Audit"] = base64.b64encode(audit_json.encode()).decode()
        except Exception as e:  # noqa: BLE001
            # 検査できなかったことを画面に出す（「残存なし」と取り違えさせない）
            audit_headers["X-Mask-Audit-Error"] = base64.b64encode(
                f"検査中にエラーが発生しました: {e}".encode()).decode()
    except UnsupportedFormatError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        # 壊れたファイル（拡張子と中身が合わない・空）は、内部のエラー文（英語・一時フォルダーの場所）ではなく
        # 読めないと分かる文を返す。500 にすると画面は道具の故障として扱う
        if _unreadable_input(tmp_in, suffix):
            return jsonify({"error": UNREADABLE}), 400
        return jsonify({"error": f"処理エラー: {e}"}), 500
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)
    warnings = name_warnings + list(warnings or [])

    response = send_file(io.BytesIO(output_bytes), as_attachment=True, download_name=output_name)

    # 処理中の警告（塗れなかった画像・取り除いた添付ファイル等）。画面に表示する
    response.headers["X-Mask-Warnings"] = base64.b64encode(
        json.dumps(warnings or [], ensure_ascii=False).encode()).decode()

    # 対応表（番号 → 元の文字列）。機密そのものなので、マスク済みファイルには入れず別に渡す
    if table is not None:
        table["masked_file"] = output_name
        table["original_file"] = Path(file.filename).name
        token = secrets.token_urlsafe(24)
        table_name = output_name.rsplit(".", 1)[0] + "_対応表（社外に出さない）.json"
        while len(_TABLES) >= _TABLES_MAX:
            _TABLES.pop(next(iter(_TABLES)))
        _TABLES[token] = (table_name, json.dumps(table, ensure_ascii=False, indent=1).encode("utf-8"))
        response.headers["X-Mask-Table"] = token
        response.headers["X-Mask-Table-Name"] = base64.b64encode(table_name.encode()).decode()

    response.headers.update(audit_headers)

    return response


@app.route("/restore_table/<token>")
def restore_table(token):
    item = _TABLES.pop(token, None)
    if item is None:
        return jsonify({"error": "対応表が見つかりません（受け取り済みか、ツールを起動し直しています）。もう一度マスクしてください"}), 404
    name, data = item
    return send_file(io.BytesIO(data), as_attachment=True, download_name=name, mimetype="application/json")


@app.route("/restore", methods=["POST"])
def restore():
    """マスクしたファイルを、編集された後で元の値に戻す。原本・編集後のファイル・対応表の3つを受け取る"""
    original, edited, table_file = (request.files.get(k) for k in ("original", "edited", "table"))
    missing = [label for f, label in ((original, "原本のファイル"), (edited, "編集後のファイル"), (table_file, "対応表"))
               if not f or not f.filename]
    if missing:
        return jsonify({"error": "、".join(missing) + " が選ばれていません"}), 400
    try:
        table = load_table(table_file.read())
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    edited_suffix = Path(edited.filename).suffix.lower()
    original_suffix = Path(original.filename).suffix.lower()
    tmp_dir = Path(tempfile.mkdtemp())
    tmp_original = tmp_dir / ("original" + original_suffix)
    tmp_edited = tmp_dir / ("edited" + edited_suffix)
    tmp_out = tmp_dir / ("restored" + edited_suffix)
    original.save(str(tmp_original))
    edited.save(str(tmp_edited))
    try:
        report = restore_file(tmp_original, tmp_edited, table, tmp_out)
        restored_bytes = tmp_out.read_bytes()
    except ValueError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:  # noqa: BLE001
        return jsonify({"error": f"処理エラー: {e}"}), 500
    finally:
        # 原本・戻したファイルには元の値が入っている。一時フォルダーに残さない
        shutil.rmtree(tmp_dir, ignore_errors=True)

    # 3つが対にならないときも止めない（ファイル名は利用者が変えることがある）。知らせるだけ
    modern = {".doc": ".docx", ".xls": ".xlsx"}
    if modern.get(original_suffix, original_suffix) != edited_suffix:
        report["notes"].insert(0, f"原本（{original_suffix}）と編集後のファイル（{edited_suffix}）の形式が違います。"
                                  "選んだファイルを確かめてください")
    if table.get("original_file") and table["original_file"] != Path(original.filename).name:
        report["notes"].insert(0, "原本のファイル名が、対応表を作ったときの原本の名前と違います"
                                  "（名前を変えただけなら問題ありません。別のファイルなら選び直してください）")
    if table.get("masked_file") and table["masked_file"] != Path(edited.filename).name:
        report["notes"].insert(0, "編集後のファイル名が、対応表と一緒に作ったマスク済みファイルの名前と違います"
                                  "（名前を変えただけなら問題ありません。別のファイルの対応表なら選び直してください）")

    output_name = "元に戻した_" + datetime.now().strftime("%Y%m%d_%H%M%S") + edited_suffix
    response = send_file(io.BytesIO(restored_bytes), as_attachment=True, download_name=output_name)
    response.headers["X-Restore-Report"] = base64.b64encode(
        json.dumps(report, ensure_ascii=False).encode()).decode()
    return response


def open_browser_when_ready(url: str, port: int, opener=None, tries: int = 150) -> threading.Thread:
    """サーバーが受け付けを始めてからブラウザを開く。起動.bat が先に開いていた頃は、サーバーの準備が
    終わる前にブラウザが開き「このサイトにアクセスできません」と出ていた"""
    def wait():
        for _ in range(tries):
            try:
                with socket.create_connection(("127.0.0.1", port), timeout=0.2):
                    break
            except OSError:
                time.sleep(0.2)
        else:
            return
        (opener or webbrowser.open)(url)
    t = threading.Thread(target=wait, daemon=True)
    t.start()
    return t


if __name__ == "__main__":
    # localhost ではなく 127.0.0.1 で開く。Windows のブラウザは localhost をまず IPv6（::1）で試し、
    # こちらは IPv4 だけで待っているので、つながるまで数秒待たされる
    URL = "http://127.0.0.1:5000"
    print("マスクツール UI 起動中...")
    print(f"ブラウザで → {URL}（自動で開きます。閉じるときはこの黒い画面を閉じる）")
    if not os.environ.get("MASK_NO_BROWSER"):
        open_browser_when_ready(URL, 5000)
    app.run(debug=False, port=5000)
