"""マスクしたファイル（Word・Excel）を、編集された後で元の値に戻す。

マスクのときに「あとで元に戻せるようにする」を選ぶと、目印に番号が付き（《マスク1》）、番号 → 元の文字列 の
対応表ができる（mask_tool.process_file(restorable=True)）。ここでは、原本・編集後のファイル・対応表の3つから、
編集を失わずに元の値へ戻したファイルを作る。

考え方:
- 土台は編集後のファイル。ZIP の中の XML を直接書き換える（ライブラリで開いて保存し直すと、図形・書式など
  ライブラリが知らないものが落ちるため）。書き換えない部品は編集後のファイルのバイトのまま
- 目印は、番号が対応表にあり、種類の名前も対応表と同じときだけ元の文字列に置き換える。
  種類の名前が変わったもの（《会社2》）は、本文にもとからある字を誤って書き換えないよう戻さず、場所を知らせる
- 原本を使うのは Excel のセルの差し戻しだけ（マスクのときに文字列へ置き換えた数式・数値）。
  行・列がずれたシートに別の行の数式を黙って入れないよう、シートごとに条件を満たすときだけ戻す
- 戻せなかった所は必ず一覧（problems）に出す。知らせるだけのものは notes
"""
import html
import json
import re
import unicodedata
import zipfile
from pathlib import Path

import mask_tool

# 《種類の名前 番号》。編集で入りがちな崩れ（全角数字・かっこや番号の間の空白）は同じ目印として読む
_SP = r"[ 　\t\u00a0]*"
TOKEN = re.compile(rf"《{_SP}([^《》]*?){_SP}([0-9０-９]+){_SP}》")
_ANY_BRACKET = re.compile(r"《[^《》]{0,40}》")
_FORMULA_TAGS = ("f", "definedName", "formula", "formula1", "formula2")
_PART_NAMES = [
    (r"word/document\d*\.xml$", "本文"), (r"word/header\d*\.xml$", "ヘッダー"), (r"word/footer\d*\.xml$", "フッター"),
    (r"word/comments\w*\.xml$", "コメント"), (r"word/footnotes\.xml$", "脚注"), (r"word/endnotes\.xml$", "文末脚注"),
    (r"docProps/", "文書プロパティ"), (r"xl/workbook\.xml$", "シート名・名前の定義"),
    (r"xl/comments\d*\.xml$|xl/threadedComments/", "セルのコメント"), (r"xl/drawings/", "図形"),
    (r"xl/charts/", "グラフ"), (r"xl/tables/", "表の定義"), (r"xl/worksheets/", "シート"),
]
MAX_LISTED = 200


def _digits(s: str) -> int:
    return int(unicodedata.normalize("NFKC", s))


def _kind_key(s: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", s))


def load_table(data: bytes) -> dict:
    """対応表（JSON）を読む。対応表でないものは ValueError"""
    hint = "マスクのときに一緒に保存された「…_対応表（社外に出さない）.json」を選んでください"
    try:
        table = json.loads(data.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError) as e:
        raise ValueError(f"対応表として読めません。{hint}") from e
    if not isinstance(table, dict) or table.get("format") != mask_tool.RESTORE_TABLE_FORMAT \
            or not isinstance(table.get("entries"), dict):
        raise ValueError(f"対応表として読めません。{hint}")
    entries = {}
    for key, e in table["entries"].items():
        if not (isinstance(key, str) and key.isdigit() and isinstance(e, dict)
                and isinstance(e.get("original"), str) and isinstance(e.get("kind"), str)):
            raise ValueError(f"対応表の中身が壊れています。{hint}")
        entries[key] = {"original": e["original"], "kind": e["kind"],
                        "prefix": str(e.get("prefix") or ""), "suffix": str(e.get("suffix") or "")}
    table["entries"] = entries
    # 手で書き換えられた対応表でも止まらないよう、形の合うものだけを使う
    cells = table.get("cells") if isinstance(table.get("cells"), list) else []
    table["cells"] = [c for c in cells if isinstance(c, dict)
                      and all(isinstance(c.get(k), str) for k in ("sheet", "original_sheet", "cell", "kind", "text"))
                      and re.fullmatch(r"[A-Z]{1,3}[0-9]{1,7}", c["cell"])]
    sheets = table.get("sheets") if isinstance(table.get("sheets"), dict) else {}
    table["sheets"] = {k: v for k, v in sheets.items() if isinstance(v, dict)
                       and isinstance(v.get("rows"), int) and isinstance(v.get("cols"), int)}
    titles = table.get("sheet_titles") if isinstance(table.get("sheet_titles"), dict) else {}
    table["sheet_titles"] = {k: v for k, v in titles.items() if isinstance(k, str) and isinstance(v, str)}
    return table


class _Restorer:
    def __init__(self, table: dict):
        self.entries = {int(k): e for k, e in table["entries"].items()}
        self.kinds = {_kind_key(e["kind"]) for e in self.entries.values()}
        self.seen: set[int] = set()
        self.count = 0

    def spans(self, text: str, formula: bool = False) -> list[tuple[int, int, str]]:
        """text の中の、戻せる目印の (開始, 終了, 元の文字列)"""
        out = []
        for m in TOKEN.finditer(text):
            entry = self.entries.get(_digits(m.group(2)))
            if entry is None or _kind_key(m.group(1)) != _kind_key(entry["kind"]):
                continue
            start, end = m.start(), m.end()
            # 〒《郵便番号3》のように、目印の外に付く字（マスクのときに足したもの）も一緒に戻す
            if entry["prefix"] and text.endswith(entry["prefix"], 0, start):
                start -= len(entry["prefix"])
            if entry["suffix"] and text.startswith(entry["suffix"], end):
                end += len(entry["suffix"])
            value = entry["original"]
            if formula:
                # 数式の中: 'シート名' の中の ' と、"文字列" の中の " は2つ重ねる
                in_sq = in_dq = False
                for ch in text[:start]:
                    if ch == '"' and not in_sq:
                        in_dq = not in_dq
                    elif ch == "'" and not in_dq:
                        in_sq = not in_sq
                if in_sq:
                    value = value.replace("'", "''")
                elif in_dq:
                    value = value.replace('"', '""')
            out.append((start, end, value))
            self.seen.add(_digits(m.group(2)))
        return out

    def replace(self, text: str, formula: bool = False) -> tuple[str, int]:
        total = 0
        for _ in range(3):  # 元の文字列が別の目印を含む場合（重ねて置き換えられた値）に備えてくり返す
            spans = self.spans(text, formula) if "《" in text else []
            if not spans:
                break
            parts, pos = [], 0
            for start, end, value in spans:
                parts += [text[pos:start], value]
                pos = end
            text = "".join(parts) + text[pos:]
            total += len(spans)
        self.count += total
        return text, total


def _local(tag) -> str:
    return tag.rsplit("}", 1)[-1] if isinstance(tag, str) else ""


def _restore_split_tokens(xml_bytes: bytes, restorer: _Restorer) -> bytes | None:
    """書式の切れ目で分かれた目印（《マスク と 1》 が別の要素）を戻す。段落・セルの単位で文字をつないで照合する"""
    from lxml import etree
    try:
        root = etree.fromstring(xml_bytes)
    except etree.XMLSyntaxError:
        return None
    containers = {"p", "si", "is", "text", "comment"}
    changed = False
    for box in root.iter():
        if _local(box.tag) not in containers:
            continue
        nodes = []
        for el in box.iter():
            if _local(el.tag) not in ("t", "delText") or not el.text:
                continue
            anc, nearest, phonetic = el.getparent(), None, False
            while anc is not None:
                name = _local(anc.tag)
                if name in ("rPh", "phoneticPr"):
                    phonetic = True
                if nearest is None and name in containers:
                    nearest = anc
                anc = anc.getparent()
            if nearest is box and not phonetic:
                nodes.append(el)
        if len(nodes) < 2:
            continue
        for _ in range(3):
            texts = [n.text or "" for n in nodes]
            full = "".join(texts)
            spans = restorer.spans(full) if "《" in full else []
            if not spans:
                break
            starts, pos = [], 0
            for t in texts:
                starts.append(pos)
                pos += len(t)
            for s, e, value in reversed(spans):
                placed = False
                for i, t in enumerate(texts):
                    a, b = starts[i], starts[i] + len(t)
                    if b <= s or a >= e or a == b:
                        continue
                    texts[i] = t[:max(0, s - a)] + (value if not placed else "") + (t[e - a:] if e < b else "")
                    placed = True
            restorer.count += len(spans)
            for n, t in zip(nodes, texts):
                if (n.text or "") != t:
                    n.text = t
                    n.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                    changed = True
    if not changed:
        return None
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _restore_part(name: str, data: bytes, restorer: _Restorer) -> bytes:
    decoded = mask_tool._decode_xml_part(data)
    if decoded is None:
        return data
    xml, enc, bom = decoded
    if "《" not in xml and "&#" not in xml:
        return data
    before = restorer.count
    new = xml
    if name.startswith("xl/"):
        # 数式の中は引用符の重ね方が要るので先に処理する
        def fix_formula(m):
            text, n = restorer.replace(html.unescape(m.group(2)), formula=True)
            return m.group(1) + html.escape(text, quote=False) + m.group(3) if n else m.group(0)
        new = mask_tool._XLSX_FORMULA_ELEM.sub(fix_formula, new)
    new, _ = mask_tool._sweep_xml_with(new, restorer.replace)
    out = bom + new.encode(enc, "xmlcharrefreplace") if restorer.count != before else data
    if "《" in html.unescape(new):
        fixed = _restore_split_tokens(out, restorer)
        if fixed is not None:
            out = fixed
    return out


# ---- Excel: 数式・数値だったセルを原本から戻す ----

_CELL = re.compile(r"<c\b([^>]*?)(/>|>(.*?)</c>)", re.S)


def _cell_number(value) -> str | None:
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return None
    return str(value) if isinstance(value, int) else repr(float(value))


def _plan_cell_restores(original: Path | None, edited: Path, table: dict,
                        problems: list[str], notes: list[str]) -> dict[str, dict[str, tuple[str, str]]]:
    """差し戻すセルを決める。戻り値: {シートのパート名: {番地: ("f" か "n", 中身)}}"""
    by_sheet: dict[str, list[dict]] = {}
    for c in table["cells"]:
        by_sheet.setdefault(c["sheet"], []).append(c)
    if not by_sheet:
        return {}
    total = sum(len(v) for v in by_sheet.values())

    def give_up(reason: str):
        problems.append(f"数式・数値だったセル（{total}個）は、文字として戻しました。{reason}")
        return {}

    import openpyxl
    if original is None:
        return give_up("原本のファイルが無いため、数式には戻せません")
    try:
        if original.suffix.lower() in mask_tool.LEGACY_TO_MODERN:
            import io
            _, data = mask_tool.as_modern(original.name, original.read_bytes())
            wb_orig = openpyxl.load_workbook(io.BytesIO(data), data_only=False)
        else:
            wb_orig = openpyxl.load_workbook(str(original), data_only=False)
    except Exception as e:  # noqa: BLE001
        if original.suffix.lower() in mask_tool.LEGACY_TO_MODERN:
            return give_up("原本が旧形式で、変換できませんでした（旧形式の変換には Windows と Microsoft Office が必要です）")
        return give_up(f"原本のファイルを Excel のブックとして開けません（{type(e).__name__}）")
    try:
        wb_edit = openpyxl.load_workbook(str(edited), data_only=False)
    except Exception as e:  # noqa: BLE001
        return give_up(f"編集後のファイルのセルを読めません（{type(e).__name__}）")
    with zipfile.ZipFile(edited) as z:
        parts = {html.unescape(title): path for title, path in mask_tool._xlsx_sheets(z)}

    # 表の名前・名前の定義は戻さない（《》の無い マスク1_単価 の形のまま）。原本の数式がその元の名前を
    # 使っていると、戻した数式は無い名前を指して #NAME? になる。そういう数式は戻さない
    entries = {int(k): e for k, e in table["entries"].items()}
    kept_names: set[str] = set()
    with zipfile.ZipFile(edited) as z:
        for name in z.namelist():
            if name == "xl/workbook.xml" or name.startswith("xl/tables/"):
                xml = html.unescape(z.read(name).decode("utf-8", "replace"))
                for m in re.finditer(r'<(?:definedName|table|tableColumn)\b[^>]*?\b(?:name|displayName)="([^"]*)"', xml):
                    masked_name = m.group(1)
                    orig_name = masked_name
                    for num, e in entries.items():
                        orig_name = re.sub(rf"{re.escape(e['kind'])}{num}(?![0-9])", lambda _m, v=e["original"]: v, orig_name)
                    if orig_name != masked_name:
                        kept_names.add(orig_name)

    plan: dict[str, dict[str, tuple[str, str]]] = {}
    for sheet, cells in by_sheet.items():
        n = len(cells)

        def skip(reason: str, sheet=sheet, n=n):
            problems.append(f"シート「{sheet}」は数式・数値には戻せませんでした（{n}個。文字として戻しています）: {reason}")

        if sheet not in wb_edit.sheetnames or sheet not in parts:
            skip("編集後のファイルにこの名前のシートがありません（名前が変わったか、消されています）")
            continue
        ws = wb_edit[sheet]
        extent = table["sheets"].get(sheet) or {}
        rows, cols = mask_tool.xlsx_value_extent(ws)
        if (rows, cols) != (extent.get("rows"), extent.get("cols")):
            skip("行・列が増減しています（別の行の数式を入れてしまわないよう、このシートは戻していません）")
            continue
        if any(ws[c["cell"]].value != c["text"] for c in cells):
            skip("マスクのときに置き換えたセルが、編集されているか別の場所へ動いています")
            continue
        orig_name = cells[0]["original_sheet"]
        if orig_name not in wb_orig.sheetnames:
            skip("原本にこのシートがありません（原本として別のファイルを選んでいませんか）")
            continue
        wo = wb_orig[orig_name]
        sheet_plan, bad, kept_text = {}, 0, 0
        for c in cells:
            value = wo[c["cell"]].value
            if c["kind"] == "formula":
                if isinstance(value, str) and value.startswith("=") and len(value) > 1:
                    used = sorted(n for n in kept_names if n in value)
                    if used:
                        problems.append(f"{sheet}!{c['cell']} は数式には戻せませんでした（文字として戻しています）: "
                                        f"数式が使う名前「{used[0]}」は、戻していない表の名前・名前の定義です")
                    else:
                        sheet_plan[c["cell"]] = ("f", value[1:])
                elif getattr(wo[c["cell"]], "data_type", "") == "f":
                    bad += 1  # 配列数式など、文字として取り出せない数式
                else:
                    sheet_plan = None
                    break
            else:
                num = _cell_number(value)
                if num is None:
                    sheet_plan = None
                    break
                if c.get("formatted"):
                    kept_text += 1
                else:
                    sheet_plan[c["cell"]] = ("n", num)
        if sheet_plan is None:
            skip("原本の同じ番地が数式・数値ではありません（原本として別のファイルを選んでいませんか）")
            continue
        if bad:
            problems.append(f"シート「{sheet}」の配列数式など（{bad}個）は数式には戻せませんでした（文字として戻しています）")
        if kept_text:
            notes.append(f"シート「{sheet}」の表示形式つきの数値（{kept_text}個。郵便番号・電話番号など）は、"
                         "数値ではなく文字として戻しました（見た目は元と同じです）")
        if sheet_plan:
            plan[parts[sheet]] = sheet_plan
    wb_orig.close()
    wb_edit.close()
    return plan


def _apply_cell_restores(xml: str, cells: dict[str, tuple[str, str]]) -> tuple[str, int]:
    done = 0

    def fix(m):
        nonlocal done
        attrs = m.group(1)
        ref = re.search(r'\br="([A-Z]+[0-9]+)"', attrs)
        if not ref or ref.group(1) not in cells:
            return m.group(0)
        kind, body = cells[ref.group(1)]
        attrs = re.sub(r'\s+t="[^"]*"', "", attrs)  # 書式（s=）は編集後のまま
        done += 1
        if kind == "f":
            return f"<c{attrs}><f>{html.escape(body, quote=False)}</f></c>"  # 結果は開いたときに計算させる
        return f"<c{attrs}><v>{body}</v></c>"
    return _CELL.sub(fix, xml), done


def _force_recalc(xml: str) -> str:
    """開いたときに数式を計算し直させる（差し戻した数式は結果を持っていない）"""
    m = re.search(r"<calcPr\b[^>]*?/?>", xml)
    if m:
        tag = m.group(0)
        if "fullCalcOnLoad" in tag:
            return xml
        return xml.replace(tag, tag.replace("<calcPr", '<calcPr fullCalcOnLoad="1"', 1), 1)
    for anchor in ("</definedNames>", "</externalReferences>", "</sheets>"):
        if anchor in xml:
            return xml.replace(anchor, anchor + '<calcPr fullCalcOnLoad="1"/>', 1)
    return xml


def _dedupe_sheet_names(xml: str, problems: list[str]) -> str:
    """戻した結果、同じ名前のシートが2つになったら、後ろに _2 を付ける（Excel は同じ名前を開けない）"""
    used: set[str] = set()

    def fix(m):
        name = html.unescape(m.group(2))
        new, i = name, 2
        while new.lower() in used:
            suffix = f"_{i}"
            new, i = name[:31 - len(suffix)] + suffix, i + 1
        used.add(new.lower())
        if new == name:
            return m.group(0)
        problems.append(f"シート名「{name}」が2つになったので、1つを「{new}」にしました（数式の参照を確かめてください）")
        return m.group(1) + html.escape(new) + m.group(3)
    return re.sub(r'(<sheet\b[^>]*?\bname=")([^"]*)(")', fix, xml)


# ---- 戻せなかった目印の洗い出し ----

def _part_label(name: str) -> str:
    for pat, label in _PART_NAMES:
        if re.search(pat, name):
            return label
    return f"ファイル内部（{name}）"


def _shared_string_cells(z: zipfile.ZipFile) -> dict[int, str]:
    """共有文字列の番号 → 最初に使っているセル（シート名!番地）"""
    where: dict[int, str] = {}
    for title, path in mask_tool._xlsx_sheets(z):
        try:
            xml = z.read(path).decode("utf-8", "replace")
        except KeyError:
            continue
        for m in re.finditer(r'<c\b[^>]*?\br="([A-Z]+[0-9]+)"[^>]*?\bt="s"[^>]*>\s*<v>(\d+)</v>', xml):
            where.setdefault(int(m.group(2)), f"{html.unescape(title)}!{m.group(1)}")
        for m in re.finditer(r'<c\b[^>]*?\bt="s"[^>]*?\br="([A-Z]+[0-9]+)"[^>]*>\s*<v>(\d+)</v>', xml):
            where.setdefault(int(m.group(2)), f"{html.unescape(title)}!{m.group(1)}")
    return where


def _iter_places(path: Path):
    """戻したファイルの文字を (場所の説明, 文字, 名前の欄か) で列挙する"""
    with zipfile.ZipFile(path) as z:
        is_xlsx = "xl/workbook.xml" in z.namelist()
        shared = _shared_string_cells(z) if is_xlsx else {}
        sheet_titles = {p: html.unescape(t) for t, p in mask_tool._xlsx_sheets(z)} if is_xlsx else {}
        for name in z.namelist():
            if mask_tool._ooxml_import_suffix(name) in mask_tool._OOXML_IMPORT_TEXT:
                raw = z.read(name)
                for enc in ("utf-8", "utf-16", "cp932"):
                    try:
                        text = raw.decode(enc)
                        break
                    except UnicodeError:
                        text = ""
                yield (f"取り込まれた別形式の文書（{name.rsplit('/', 1)[-1]}）",
                       html.unescape(re.sub(r"<[^>]*>", " ", text)), False)
                continue
            if not mask_tool._is_ooxml_text_part(name):
                continue
            decoded = mask_tool._decode_xml_part(z.read(name))
            if decoded is None:
                continue
            xml = decoded[0]
            label = _part_label(name)
            if name == "xl/sharedStrings.xml":
                for i, m in enumerate(re.finditer(r"<si\b[^>]*>(.*?)</si>|<si\s*/>", xml, re.S)):
                    text = html.unescape(re.sub(r"<[^>]*>", "", m.group(1) or ""))
                    yield shared.get(i, "セル"), text, False
                continue
            if name in sheet_titles:
                for m in _CELL.finditer(xml):
                    if m.group(3) and 't="s"' not in m.group(1):
                        ref = re.search(r'\br="([A-Z]+[0-9]+)"', m.group(1))
                        yield (f"{sheet_titles[name]}!{ref.group(1) if ref else '?'}",
                               html.unescape(re.sub(r"<[^>]*>", "", m.group(3))), False)
                rest = _CELL.sub("", xml)
                label = f"シート「{sheet_titles[name]}」のヘッダー・入力規則など"
            else:
                rest = xml
            for chunk in re.split(r"</(?:\w+:)?(?:p|comment|c|definedName|si)>", rest):
                text = html.unescape(re.sub(r"<[^>]*>", "", chunk))
                if text.strip():
                    yield label, text, False
                for m in re.finditer(r'\s([\w:.\-]+)="([^"]*)"', chunk):
                    if m.group(2):
                        yield label, html.unescape(m.group(2)), m.group(1).rsplit(":", 1)[-1] in (
                            "name", "displayName", "Target", "ref", "codeName")
                if name.endswith("workbook.xml"):
                    for m in re.finditer(r"<definedName\b[^>]*>([^<]*)$", chunk):
                        yield label, html.unescape(m.group(1)), True


def _snippet(text: str, start: int, end: int) -> str:
    a, b = max(0, start - 8), min(len(text), end + 8)
    return ("…" if a else "") + text[a:b].replace("\n", " ") + ("…" if b < len(text) else "")


def _find_leftovers(path: Path, restorer: _Restorer, problems: list[str], notes: list[str]):
    plain = re.compile("《" + _SP + "(?:" + "|".join(re.escape(k) for k in sorted(restorer.kinds, key=len, reverse=True))
                       + ")" + _SP + "》") if restorer.kinds else None
    # かっこの無い・かっこが別の字に変わった目印（マスク1・≪マスク1≫）。「マスク」以外の名前（電話番号1）は
    # 普通の文にもある字なので、その番号の目印がファイルのどこにも無かったときだけ知らせる
    kind_alt = "|".join(re.escape(e["kind"]) for e in sorted(restorer.entries.values(), key=lambda e: -len(e["kind"])))
    bare = re.compile(rf"(?<![《\w])({kind_alt}){_SP}([0-9０-９]+)(?![0-9０-９》])") if kind_alt else None
    found: list[str] = []
    names_left = 0
    seen = set()
    for where, text, is_name in _iter_places(path):
        if "《" in text:
            for m in TOKEN.finditer(text):
                num = _digits(m.group(2))
                entry = restorer.entries.get(num)
                if entry is None:
                    msg = f"{where}: {m.group(0)} は対応表にありません（別のファイルの対応表ではありませんか）"
                elif _kind_key(m.group(1)) != _kind_key(entry["kind"]):
                    msg = (f"{where}: {m.group(0)} は目印の名前が変わっているので戻していません"
                           f"（番号{num}は対応表にあります: 《{entry['kind']}{num}》。手で直してください）")
                else:
                    msg = f"{where}: {m.group(0)} を戻せませんでした（{_snippet(text, m.start(), m.end())}）"
                if (where, m.group(0)) not in seen:
                    seen.add((where, m.group(0)))
                    found.append(msg)
            if plain:
                for m in plain.finditer(text):
                    if (where, m.group(0), m.start()) not in seen:
                        seen.add((where, m.group(0), m.start()))
                        found.append(f"{where}: 番号の無い目印 {m.group(0)} は戻せません（{_snippet(text, m.start(), m.end())}）")
        if bare:
            for m in bare.finditer(text):
                num = _digits(m.group(2))
                entry = restorer.entries.get(num)
                if entry is None or _kind_key(entry["kind"]) != _kind_key(m.group(1)):
                    continue
                if m.group(1) != "マスク" and num in restorer.seen:
                    continue
                if is_name:
                    names_left += 1
                elif (where, m.group(0), m.start()) not in seen:
                    seen.add((where, m.group(0), m.start()))
                    found.append(f"{where}: かっこ《》の無い（または別のかっこに変わった）目印 {m.group(0)} は戻していません"
                                 f"（{_snippet(text, m.start(), m.end())}）")
    problems += found[:MAX_LISTED]
    if len(found) > MAX_LISTED:
        problems.append(f"ほかに {len(found) - MAX_LISTED} か所、戻せなかった目印があります")
    if names_left:
        notes.append(f"表の名前・名前の定義・ファイル内部の名前に、《》の無い目印（マスク1_台帳 の形）が {names_left} か所残っています"
                     "（名前を戻すと数式の参照が壊れやすいため、戻していません）")


def restore_file(original: Path | None, edited: Path, table: dict, output: Path) -> dict:
    """編集後のファイルの目印を元の値に戻して output に書く。

    戻り値: {"restored": 戻した目印の数, "cells_restored": 数式・数値に戻したセルの数,
             "problems": 戻せなかった所, "notes": 知らせるだけのこと}
    """
    suffix = edited.suffix.lower()
    if suffix not in (".docx", ".xlsx"):
        raise ValueError(f"元に戻せるのは Word（.docx）・Excel（.xlsx）だけです（編集後のファイル: {suffix or '拡張子なし'}）")
    try:
        with zipfile.ZipFile(edited) as z:
            items = [(info, z.read(info.filename)) for info in z.infolist()]
            names = set(z.namelist())
    except (zipfile.BadZipFile, OSError) as e:
        raise ValueError("編集後のファイルを開けません（壊れているか、パスワードが付いています）") from e
    if ("word/document.xml" if suffix == ".docx" else "xl/workbook.xml") not in names:
        raise ValueError("編集後のファイルの中身が、拡張子の形式（Word・Excel）と合っていません")

    problems: list[str] = []
    notes: list[str] = []
    restorer = _Restorer(table)
    cell_plan = _plan_cell_restores(original, edited, table, problems, notes) if suffix == ".xlsx" else {}
    cells_restored = 0

    new_items = []
    for info, data in items:
        name = info.filename
        if name in cell_plan:
            decoded = mask_tool._decode_xml_part(data)
            if decoded is not None:
                xml, enc, bom = decoded
                xml, n = _apply_cell_restores(xml, cell_plan[name])
                cells_restored += n
                if n != len(cell_plan[name]):
                    problems.append(f"シートの一部のセル（{len(cell_plan[name]) - n}個）を数式・数値に戻せませんでした")
                data = bom + xml.encode(enc, "xmlcharrefreplace")
        if mask_tool._is_ooxml_text_part(name):
            data = _restore_part(name, data, restorer)
        new_items.append((info, data))

    if suffix == ".xlsx":
        fixed = []
        for info, data in new_items:
            if info.filename == "xl/workbook.xml":
                decoded = mask_tool._decode_xml_part(data)
                if decoded is not None:
                    xml, enc, bom = decoded
                    new = _dedupe_sheet_names(xml, problems)
                    if cells_restored:
                        new = _force_recalc(new)
                    if new != xml:
                        data = bom + new.encode(enc, "xmlcharrefreplace")
            fixed.append((info, data))
        new_items = fixed

    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in new_items:
            z.writestr(info, data)

    if suffix == ".xlsx" and table.get("sheet_titles"):
        # シート名は31文字まで。番号を足して切れた分は目印からは戻らないので、元の名前と一緒に知らせる
        probe = _Restorer(table)
        with zipfile.ZipFile(edited) as z:
            present = {html.unescape(title) for title, _ in mask_tool._xlsx_sheets(z)}
        for masked_title, original_title in table["sheet_titles"].items():
            if masked_title in present and probe.replace(masked_title)[0] != original_title:
                problems.append(f"シート名を元どおりには戻せませんでした（31文字までの決まりで、マスクのときに名前が切れています）。"
                                f"元の名前は「{original_title}」です。手で直してください")

    _find_leftovers(output, restorer, problems, notes)

    if restorer.entries and not restorer.count:
        problems.insert(0, "編集後のファイルに、対応表の目印が1つも見つかりませんでした"
                           "（原本と編集後のファイルを逆に選んでいないか、別のファイルの対応表でないか確かめてください）")
    missing = sorted(set(restorer.entries) - restorer.seen)
    if missing:
        shown = "、".join(f"《{restorer.entries[n]['kind']}{n}》" for n in missing[:20])
        notes.append(f"対応表にあるのに、編集後のファイルに無かった番号が {len(missing)} 個あります"
                     f"（編集で消されたか、マスクのときに取り除かれた所）: {shown}" + (" ほか" if len(missing) > 20 else ""))
    if original is not None:
        try:
            with zipfile.ZipFile(original) as z:
                orig_names = z.namelist()
            if any("/media/" in n or "/embeddings/" in n for n in orig_names):
                notes.append("黒塗りした画像・取り除かれた埋め込みファイルは戻りません（必要なら原本から貼り直してください）")
        except (zipfile.BadZipFile, OSError):
            pass
    if any("/embeddings/" in n and not n.endswith("/") for n in names):
        notes.append("埋め込まれた文書（貼り付けた Excel の表など）の中は、元に戻していません（マスクされたままです）")
    notes.append("リンク先のフォルダーの場所・プリンター設定・自動で入る作成者名など、マスクが目印を入れずに"
                 "取り除いた・書き換えたものは戻りません")
    return {"restored": restorer.count, "cells_restored": cells_restored, "problems": problems, "notes": notes}
