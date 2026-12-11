"""マスク後ファイルの残存チェック（マスクツールとは独立した実装）。

OOXML(DOCX/XLSX)は ZIP 内の全パートを対象にする。マスクツールが扱う場所
（本文・表・プロパティ等）に限らず、コメント・脚注・リレーション・未知のパートまで
すべてのXMLからタグを除いた文字列を連結して探す。runが分割されていても見つかる。

PDFはページ本文・文書情報・XMPメタデータ・しおり・注釈・フォーム・
添付ファイル・全ストリーム（ASCIIの値のみ）を対象にする。
"""
import html
import re
import unicodedata
import zipfile
from pathlib import Path

_TAG = re.compile(r"<[^>]*>")


def _norm(s: str) -> str:
    """全角/半角・空白・ハイフン字種の違いを吸収する（表記ゆれでの見逃しを防ぐ）"""
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"[‐‑‒–—―−ー－]", "-", s)
    return re.sub(r"\s+", "", s)


def find_in_text(text: str, secrets: list[str]) -> list[str]:
    stream = _norm(text)
    return [s for s in secrets if _norm(s) in stream]


def ooxml_leaks(path, secrets: list[str], _prefix: str = "") -> dict[str, list[str]]:
    """{パート名: [残っている値]} を返す。空なら漏洩なし。

    埋め込まれたOffice文書（グラフの元データのExcel等。ZIPの中のZIP）も中まで調べる。
    """
    import io
    found = {}
    source = io.BytesIO(path) if isinstance(path, bytes) else path
    with zipfile.ZipFile(source) as z:
        for name in z.namelist():
            data = z.read(name)
            if data[:2] == b"PK":
                try:
                    for k, v in ooxml_leaks(data, secrets, f"{_prefix}{name}!").items():
                        found[k] = v
                    continue
                except zipfile.BadZipFile:
                    pass
            if not (name.endswith(".xml") or name.endswith(".rels") or name.endswith(".vml")):
                # バイナリ（画像等）はUTF-8として読める範囲だけ見る
                text = data.decode("utf-8", "ignore")
            else:
                text = html.unescape(_TAG.sub("", data.decode("utf-8", "replace")))
                # 属性値（name="..." descr="..." 等）にも値が入りうる
                text += "\n" + html.unescape(" ".join(re.findall(r'="([^"]*)"', data.decode("utf-8", "replace"))))
            hits = find_in_text(text, secrets)
            if hits:
                found[_prefix + name] = hits
    return found


def pdf_leaks(path: Path, secrets: list[str]) -> dict[str, list[str]]:
    """{場所: [残っている値]} を返す。空なら漏洩なし"""
    import fitz
    found = {}

    def check(where, text):
        if text:
            hits = find_in_text(str(text), secrets)
            if hits:
                found.setdefault(where, []).extend(hits)

    doc = fitz.open(str(path))
    try:
        for i, page in enumerate(doc, 1):
            check(f"page{i}", page.get_text())
            for annot in page.annots() or []:
                info = annot.info or {}
                check(f"page{i}/annot", " ".join(str(v) for v in info.values()))
            for w in page.widgets() or []:
                check(f"page{i}/widget", f"{w.field_name} {w.field_value}")
        for k, v in (doc.metadata or {}).items():
            check(f"metadata/{k}", v)
        check("xmp", doc.get_xml_metadata())
        for entry in doc.get_toc():
            check("toc", entry[1])
        for name in doc.embfile_names():
            check(f"embfile/{name}", name)
            check(f"embfile/{name}", doc.embfile_get(name).decode("utf-8", "ignore"))
        # ASCIIの値はストリームの生バイトでも探す（抽出されないテキスト・隠しオブジェクト対策）
        ascii_secrets = [s for s in secrets if s.isascii()]
        if ascii_secrets:
            for xref in range(1, doc.xref_length()):
                try:
                    raw = (doc.xref_object(xref) or "")
                    if doc.xref_is_stream(xref):
                        raw += doc.xref_stream(xref).decode("latin-1", "ignore")
                except Exception:
                    continue
                for s in ascii_secrets:
                    if s in raw:
                        found.setdefault(f"xref{xref}", []).append(s)
    finally:
        doc.close()
    return found
