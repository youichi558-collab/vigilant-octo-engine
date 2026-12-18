"""マスク前後のファイルを比べて「どこの、何が、何に変わったか」の一覧を作る（画面のプレビュー用）。

マスク処理（mask_tool.py）とは別に、できあがったファイルを読み直して比べる。一覧は画面で確かめるための
目安で、本文・セル・スライド等の文字が対象。残存の検査（audit_*）の代わりにはならない。
"""
from __future__ import annotations

import difflib
import io
import re
import zipfile
from pathlib import Path

MAX_CHANGES = 300
MAX_TEXT = 240

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def _clip(text: str) -> str:
    text = re.sub(r"\s+", " ", text).strip()
    return text if len(text) <= MAX_TEXT else text[:MAX_TEXT] + "…"


def _part_label(name: str) -> str:
    """ZIP 内のパート名を、画面で読める場所の名前にする"""
    base = Path(name).stem
    num = re.sub(r"\D", "", base)
    table = [
        (r"^word/document\.xml$", "本文"), (r"^word/header", f"ヘッダー{num}"), (r"^word/footer", f"フッター{num}"),
        (r"^word/comments", "コメント"), (r"^word/footnotes", "脚注"), (r"^word/endnotes", "文末脚注"),
        (r"^ppt/slides/slide", f"スライド{num}"), (r"^ppt/notesSlides/", f"ノート{num}"),
        (r"^ppt/slideLayouts/", f"レイアウト{num}"), (r"^ppt/slideMasters/", f"マスター{num}"),
        (r"^ppt/comments", "コメント"), (r"^docProps/", "文書のプロパティ"),
        (r"/charts?/", f"グラフ{num}"), (r"/drawings?/", f"図形{num}"), (r"/diagrams/", f"図表{num}"),
    ]
    for pat, label in table:
        if re.search(pat, name):
            return label
    return name


def _xml_units(data: bytes) -> list[str] | None:
    """XML パートの文字を、段落（w:p・a:p）ごとにまとめて返す。段落が無いパートは文字のかたまりごと"""
    try:
        from lxml import etree
        root = etree.fromstring(data)
    except Exception:  # noqa: BLE001
        return None
    paras = [el for el in root.iter(_W + "p", _A + "p")]
    if paras:
        # 入れ子の段落（テキストボックスの中）は外側と重ねて数えない
        units = []
        for p in paras:
            texts = []
            for el in p.iter():
                if el is not p and el.tag in (_W + "p", _A + "p"):
                    break
                if el.tag in (_W + "t", _A + "t", _W + "delText") and el.text:
                    texts.append(el.text)
            units.append("".join(texts))
        return units
    return [t for t in (x.strip() for x in root.itertext()) if t]


_TIMESTAMP = re.compile(r"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}")


def _pair(where: str, before: list[str], after: list[str], out: list[dict]) -> None:
    """同じ場所の文字の並びを比べ、変わったものを out に足す"""
    if len(before) == len(after):
        for i, (b, a) in enumerate(zip(before, after)):
            # 保存し直しで変わる更新日時は、マスクの結果ではないので出さない
            if b != a and not (_TIMESTAMP.match(b) and _TIMESTAMP.match(a)):
                out.append({"where": where, "before": _clip(b), "after": _clip(a)})
        return
    # 数が合わないとき（段落が増減した）は、並びの差分で対応を取る
    sm = difflib.SequenceMatcher(None, before, after, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == "equal":
            continue
        out.append({"where": where, "before": _clip(" / ".join(before[i1:i2])),
                    "after": _clip(" / ".join(after[j1:j2])) if j2 > j1 else "（取り除かれました）"})


def _zip_parts(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: z.read(n) for n in z.namelist()}


def _ooxml_changes(before: bytes, after: bytes, out: list[dict]) -> None:
    pb, pa = _zip_parts(before), _zip_parts(after)
    for name in pb:
        if not name.endswith((".xml", ".vml")) or name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        if re.search(r"/(theme|styles|settings|fontTable|webSettings|numbering|presProps|viewProps|tableStyles)", name):
            continue
        if name not in pa:
            ub = _xml_units(pb[name]) or []
            if any(ub):
                out.append({"where": _part_label(name), "before": _clip(" / ".join(u for u in ub if u)),
                            "after": "（取り除かれました）"})
            continue
        if pb[name] == pa[name]:
            continue
        ub, ua = _xml_units(pb[name]), _xml_units(pa[name])
        if ub is None or ua is None:
            continue
        _pair(_part_label(name), ub, ua, out)


def _cell_text(v) -> str:
    return "" if v is None else str(v)


def _xlsx_changes(before: bytes, after: bytes, out: list[dict]) -> None:
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(before))
    wa = openpyxl.load_workbook(io.BytesIO(after))
    for i, sb in enumerate(wb.worksheets):
        if i >= len(wa.worksheets):
            out.append({"where": f"シート「{sb.title}」", "before": "（シート全体）", "after": "（取り除かれました）"})
            continue
        sa = wa.worksheets[i]
        if sb.title != sa.title:
            out.append({"where": f"シート名（{i + 1}枚目）", "before": sb.title, "after": sa.title})
        cells_a = {c.coordinate: c for row in sa.iter_rows() for c in row if c.value is not None or c.comment}
        seen = set()
        for row in sb.iter_rows():
            for c in row:
                if c.value is None and not c.comment:
                    continue
                seen.add(c.coordinate)
                ca = cells_a.get(c.coordinate)
                vb, va = _cell_text(c.value), _cell_text(ca.value if ca else None)
                if vb != va:
                    out.append({"where": f"{sa.title}!{c.coordinate}", "before": _clip(vb),
                                "after": _clip(va) if va else "（空）"})
                cb = c.comment.text if c.comment else ""
                cma = ca.comment.text if ca is not None and ca.comment else ""
                if cb != cma:
                    out.append({"where": f"{sa.title}!{c.coordinate} のメモ", "before": _clip(cb),
                                "after": _clip(cma) if cma else "（空）"})
    # セル以外（図形・グラフ・プロパティ等）は、パートの文字で比べる
    pb, pa = _zip_parts(before), _zip_parts(after)
    rest_b = {n: d for n, d in pb.items() if not re.match(r"xl/(worksheets/sheet|sharedStrings|workbook|styles|comments|theme)", n)}
    buf_b, buf_a = io.BytesIO(), io.BytesIO()
    for buf, parts, src in ((buf_b, rest_b, pb), (buf_a, {n: pa[n] for n in rest_b if n in pa}, pa)):
        with zipfile.ZipFile(buf, "w") as z:
            for n, d in parts.items():
                z.writestr(n, d)
    _ooxml_changes(buf_b.getvalue(), buf_a.getvalue(), out)


def _decode(data: bytes) -> str:
    for enc in ("utf-8-sig", "cp932", "utf-16"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def _text_changes(before: bytes, after: bytes, out: list[dict]) -> None:
    lb, la = _decode(before).splitlines(), _decode(after).splitlines()
    if len(lb) == len(la):
        for i, (b, a) in enumerate(zip(lb, la), 1):
            if b != a:
                out.append({"where": f"{i}行目", "before": _clip(b), "after": _clip(a)})
        return
    sm = difflib.SequenceMatcher(None, lb, la, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag != "equal":
            out.append({"where": f"{i1 + 1}行目", "before": _clip(" / ".join(lb[i1:i2])),
                        "after": _clip(" / ".join(la[j1:j2])) if j2 > j1 else "（取り除かれました）"})


def list_changes(suffix: str, before: bytes, after: bytes) -> dict:
    """マスク前後の文字の違いの一覧。suffix は出力（新形式）の拡張子。
    戻り値: {"changes": [{"where","before","after"}], "total": 件数, "note": 比べられなかったときの説明}"""
    out: list[dict] = []
    note = ""
    try:
        if suffix == ".xlsx":
            _xlsx_changes(before, after, out)
        elif suffix in (".docx", ".pptx"):
            _ooxml_changes(before, after, out)
        else:
            _text_changes(before, after, out)
    except Exception:  # noqa: BLE001
        note = "マスク前後を比べられませんでした（一覧は出せません。マスクと検査は済んでいます）"
    out.sort(key=lambda c: c["where"] == "文書のプロパティ")  # 見える所（本文・セル）を先に、プロパティは後ろに
    return {"changes": out[:MAX_CHANGES], "total": len(out), "note": note}
