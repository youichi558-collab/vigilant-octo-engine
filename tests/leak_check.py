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
import io
import zipfile
from pathlib import Path

_TAG = re.compile(r"<[^>]*>")
_READING = re.compile(r"<(w:rt|rPh)\b[^>]*>.*?</\1>", re.S)


def _norm(s: str) -> str:
    """全角/半角・英字の大文字/小文字・空白・ハイフン字種の違いを吸収する（表記ゆれでの見逃しを防ぐ）"""
    s = unicodedata.normalize("NFKC", s).casefold()
    s = re.sub("[\u200b\u200c\u200d\u2060\u00ad\ufeff\ufe00-\ufe0f\U000e0100-\U000e01ef]", "", s)  # 幅ゼロの文字・異体字の選択子
    s = re.sub(r"[‐‑‒–—―−ー－]", "-", s)
    return re.sub(r"\s+", "", s)


def find_in_text(text: str, secrets: list[str]) -> list[str]:
    stream = _norm(text)
    # 英語の行末のハイフネーション（「Chemi-」改行「cal」）は、つないだ形でも見る
    if re.search(r"[A-Za-z][-‐‑][ \t]*\r?\n", text):
        stream += "\n" + _norm(re.sub(r"(?<=[A-Za-z])[-‐‑][ \t]*\r?\n\s*(?=[a-z])", "", text))
    if "%" in text:  # リンク先URLの中で %E7%91%9E… とエンコードされた値も見る
        from urllib.parse import unquote
        stream += "\n" + _norm(unquote(text))
        # Shift_JIS・EUC-JP でエンコードしたURL（?q=%90%A3…）も、%XX の並びごとに戻して見る
        from urllib.parse import unquote_to_bytes
        # （Shift_JIS の2バイト目は英字のことがあり、エンコードされずに %XX の間に入る）
        for m in re.finditer(r"(?:%[0-9A-Fa-f]{2}|[A-Za-z0-9_.~-])+", text):
            raw = unquote_to_bytes(m.group(0))
            for enc in ("cp932", "euc_jp"):
                stream += "\n" + _norm(raw.decode(enc, "ignore"))
    if "&#" in text or "\\u" in text or ";#" in text:  # 文字参照・\uXXXX（Markdown は文字参照を文字で表示する）
        dec = text
        for _ in range(3):  # 二重に書いたもの（&amp;#37428;・JSON の中の JSON の \\u9234）も
            dec = re.sub(r"\\+u([0-9a-fA-F]{4})", lambda m: chr(int(m.group(1), 16)), html.unescape(dec))
            stream += "\n" + _norm(dec)
    if "%25" in text:  # 二重に %XX にしたもの（%25E9%2588…）
        from urllib.parse import unquote
        dec = text
        for _ in range(3):
            dec = unquote(dec)
            stream += "\n" + _norm(dec)
    # Base64 の語・メールの件名の形（=?UTF-8?B?…?=）で書いた値
    import base64
    import quopri
    for m in re.finditer(r"=\?([\w-]+)\?([BbQq])\?([^?\s]*)\?=", text):
        try:
            raw = (base64.b64decode(m.group(3) + "===") if m.group(2) in "Bb"
                   else quopri.decodestring(m.group(3).replace("_", " ").encode(), header=False))
            stream += "\n" + _norm(raw.decode(m.group(1), "ignore"))
        except Exception:
            pass
    import gzip
    import zlib
    for m in re.finditer(r"[A-Za-z0-9+/_-]{8,}", text):
        t = m.group(0)
        for alt in (t, t.replace("-", "+").replace("_", "/")):
            try:
                raw = base64.b64decode(alt + "=" * (-len(alt) % 4))
            except Exception:
                continue
            for inflate in (gzip.decompress, zlib.decompress):  # 圧縮してから Base64 にしたもの
                try:
                    raw = inflate(raw)
                    break
                except Exception:
                    pass
            stream += "\n" + "\n".join(_norm(raw.decode(e, "ignore")) for e in ("utf-8", "cp932", "utf-16-le", "utf-16-be"))
    # 日本語のドメイン名（xn--… の形）
    for m in re.finditer(r"xn--[a-z0-9-]+", text, re.I):
        try:
            stream += "\n" + _norm(m.group(0).lower().encode().decode("idna"))
        except Exception:
            try:
                stream += "\n" + _norm(m.group(0)[4:].encode().decode("punycode"))
            except Exception:
                pass
    found = [s for s in secrets if _norm(s) in stream]
    # バイト・文字の番号を並べて書いた形（\xe9\x88、16進ダンプ、=E9=88 、8進数、%u9234、U+9234）
    flat = re.sub(r"=\r?\n", "", text)
    low = flat.lower()
    for s in secrets:
        if s in found or s.isascii():  # 英数字だけの値は、16進の並びが偶然一致しやすいので見ない
            continue
        forms = ["".join(f"%u{ord(c):04x}" for c in s), " ".join(f"u+{ord(c):04x}" for c in s),
                 "".join(f"u+{ord(c):04x}" for c in s)]
        for enc in ("utf-8", "cp932", "euc_jp"):
            try:
                b = s.encode(enc)
            except UnicodeEncodeError:
                continue
            forms += [b.hex(), "".join(f"={x:02x}" for x in b), "".join(f"\\{x:03o}" for x in b),
                      "".join(f"\\x{x:02x}" for x in b),
                      # Python の表示は、英数字にあたるバイトをそのまま文字で出す
                      "".join(chr(x).lower() if 0x20 < x < 0x7f and chr(x) not in "\\'\"" else f"\\x{x:02x}" for x in b)]
        if any(f in low for f in forms):
            found.append(s)
    return found


def ooxml_leaks(path, secrets: list[str], _prefix: str = "") -> dict[str, list[str]]:
    """{パート名: [残っている値]} を返す。空なら漏洩なし。

    埋め込まれたOffice文書（グラフの元データのExcel等。ZIPの中のZIP）も中まで調べる。
    """
    import io
    found = {}
    source = io.BytesIO(path) if isinstance(path, bytes) else path
    with zipfile.ZipFile(source) as z:
        # ZIP そのものの注釈（全体・部品ごと）と付加情報（extra）にも文字を入れられる
        zip_meta = z.comment.decode("utf-8", "ignore") + "\n" + "\n".join(
            i.comment.decode("utf-8", "ignore") + "\n" + i.extra.decode("utf-8", "ignore") for i in z.infolist())
        hits = find_in_text(zip_meta, secrets)
        if hits:
            found[f"{_prefix}(ZIPの注釈・付加情報)"] = hits
        for name in z.namelist():
            # 部品の名前（ZIP内のファイル名）にも値が入りうる
            hits = find_in_text(name, secrets)
            if hits:
                found.setdefault(f"{_prefix}(部品名){name}", []).extend(hits)
            data = z.read(name)
            if data[:2] == b"PK":
                try:
                    for k, v in ooxml_leaks(data, secrets, f"{_prefix}{name}!").items():
                        found[k] = v
                    continue
                except zipfile.BadZipFile:
                    pass
            if not (name.endswith(".xml") or name.endswith(".rels") or name.endswith(".vml")):
                # バイナリ（画像等）。EMFはUTF-16、WMFはShift_JIS で文字を持つので、
                # UTF-8・UTF-16(両方の並び)・Shift_JIS として読める範囲を全部見る
                text = "\n".join([data.decode("utf-8", "ignore"),
                                  data.decode("utf-16-le", "ignore"),
                                  data[1:].decode("utf-16-le", "ignore"),
                                  data.decode("utf-16-be", "ignore"),
                                  data[1:].decode("utf-16-be", "ignore"),
                                  data.decode("cp932", "ignore")])
                text += "\n" + _image_profile_text(data)
            else:
                # UTF-16 で保存された部品もある（先頭の BOM・1文字目の後ろの 0 で分かる）
                if data[:2] in (b"\xff\xfe", b"\xfe\xff") or data[1:2] == b"\0" or data[:1] == b"\0":
                    enc = ("utf-16" if data[:2] in (b"\xff\xfe", b"\xfe\xff")
                           else "utf-16-le" if data[1:2] == b"\0" else "utf-16-be")
                    xml = data.decode(enc, "replace")
                else:
                    decl = re.match(rb'<\?xml[^>]*?encoding\s*=\s*["\']([A-Za-z0-9_.\-]+)', data[:200])
                    try:
                        xml = data.decode(decl.group(1).decode() if decl else "utf-8")
                    except (LookupError, UnicodeDecodeError):
                        xml = data.decode("utf-8", "replace")
                text = html.unescape(_TAG.sub("", xml))
                # Word の「改行なしハイフン」は文字ではなく要素で入る。ハイフンの字に直した形でも見る
                if "noBreakHyphen" in xml:
                    text += "\n" + html.unescape(_TAG.sub("", re.sub(r"<(?:\w+:)?noBreakHyphen\s*/>", "-", xml)))
                # 文字の要素（w:t・a:t・t）だけをつないだ形も見る。図形の位置などの数字の要素が間に入ると、
                # 2つのテキストボックスに分けた「鈴木」「一郎」がつながらない
                text += "\n" + html.unescape("".join(re.findall(r"<(?:\w+:)?t(?:\s[^>]*)?>([^<]*)</(?:\w+:)?t>", xml)))
                # ふりがな（Wordのルビ w:rt、Excelの読み rPh）は文字の間に挟まるので、
                # 除いた形でも見る（「鈴木」+「すずき」+「一郎」でも「鈴木一郎」と分かる）
                text += "\n" + html.unescape(_TAG.sub("", _READING.sub("", xml)))
                # Excelの印刷ヘッダー/フッターは書式の記号（&B=太字の切り替え・&K文字色 等）が
                # 値の途中に入りうるので、記号を除いた形でも見る
                for hf in re.findall(r"<(?:\w+:)?(?:odd|even|first)(?:Header|Footer)>([^<]*)<", xml):
                    hf = html.unescape(hf).replace("&&", "\x00")
                    hf = re.sub(r'&(?:"[^"]*"|K[0-9A-Fa-f]{6}|K\d\d[+-]\d{3}|\d+|[A-Za-z])', "", hf)
                    text += "\n" + hf.replace("\x00", "&")
                # 属性値（name="..." descr="..." 等）にも値が入りうる
                text += "\n" + html.unescape(" ".join(re.findall(r'="([^"]*)"', xml)))
                # Base64 で書いた値（文書プロパティの vt:blob、図形の o:gfxdata 等）。ZIP なら中も見る
                text += "\n" + _base64_values_text(xml)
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
    # 非表示のレイヤー（オプションコンテンツ）も全部読む。レイヤーの定義ごと外すと、
    # 一覧に無い層・印刷時だけの層も含めて全部が表示扱いになる
    cat = doc.pdf_catalog()
    if doc.xref_get_key(cat, "OCProperties")[0] != "null":
        doc.xref_set_key(cat, "OCProperties", "null")
        data = doc.tobytes()
        doc.close()
        doc = fitz.open("pdf", data)
    try:
        for i, page in enumerate(doc, 1):
            check(f"page{i}", page.get_text())
            # 画面の並びでも調べる（描いた順が逆だと取り出した文字はつながらない）。ツールは PyMuPDF の
            # sort=True を使うので、こちらは文字を1字ずつ自分で行（高さ）→左右の順に並べる
            chars = [(round((c["bbox"][1] + c["bbox"][3]) / 4), c["bbox"][0], c["c"])
                     for b in page.get_text("rawdict").get("blocks", []) if b.get("type") == 0
                     for ln in b["lines"] for sp in ln["spans"] for c in sp["chars"]]
            check(f"page{i}/visual", "".join(c for _, _, c in sorted(chars)))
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
        # リンク先（別ファイルを開く・別PDFへ・URI）。フォルダーのパスや客先名が入る
        for i, page in enumerate(doc, 1):
            for link in page.get_links():
                check(f"page{i}/link", f"{link.get('file') or ''} {link.get('uri') or ''}")
        # オブジェクトの文字列は16進（UTF-16）・URLエスケープで書かれることがあるので、戻してから探す
        from urllib.parse import unquote
        for xref in range(1, doc.xref_length()):
            try:
                obj = doc.xref_object(xref) or ""
            except Exception:
                continue
            decoded = [unquote(obj)]
            for hx in re.findall(r"<([0-9A-Fa-f\s]{4,})>", obj):
                b = bytes.fromhex(re.sub(r"\s", "", hx) + ("0" if len(re.sub(r"\s", "", hx)) % 2 else ""))
                decoded.append(b[2:].decode("utf-16-be", "ignore") if b[:2] == b"\xfe\xff"
                               else b.decode("utf-8", "ignore"))
            check(f"xref{xref}/strings", unquote(" ".join(decoded)))
            check(f"xref{xref}/names", _pdf_names_text(obj.encode("latin-1", "ignore")))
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
        # 全ストリーム（圧縮を戻した中身）を UTF-8・UTF-16・Shift_JIS のバイト列で探す。
        # 非公開データ（PieceInfo）・ページや画像ごとのXMP・XFAフォーム等は文字列ではなく
        # ストリームに入るので、上の文字列の検査ではかからない
        forms = [(s, f) for s in secrets for f in _byte_forms(s)]
        for xref in range(1, doc.xref_length()):
            try:
                data = doc.xref_stream(xref) if doc.xref_is_stream(xref) else None
            except Exception:
                data = None
            if data:
                for s, f in forms:
                    if f in data:
                        found.setdefault(f"xref{xref}/stream", []).append(s)
                # 描画の命令の中の文字列（/ActualText <FEFF…> 等）は16進のUTF-16で書かれる
                utf16 = []
                for hx in re.findall(rb"<([0-9A-Fa-f\s]{4,})>", data):
                    hx = re.sub(rb"\s", b"", hx)
                    if hx[:4].upper() == b"FEFF":
                        try:
                            utf16.append(bytes.fromhex(hx[4:].decode() + ("0" if len(hx) % 2 else "")).decode("utf-16-be", "ignore"))
                        except ValueError:
                            pass
                check(f"xref{xref}/stream", " ".join(utf16))
                check(f"xref{xref}/names", _pdf_names_text(data))
        # ファイルの生のバイト列（参照されなくなった古い版・壊れた部分など、読み込みでは見えない所）
        raw_file = Path(path).read_bytes()
        for s, f in forms:
            if f in raw_file:
                found.setdefault("file_bytes", []).append(s)
        # ページの表示範囲の外（切り抜き範囲 CropBox の外・用紙 MediaBox の外）に置かれた文字。
        # ビューアには出ず、ページの文字の取り出しにもかからないが、ファイルには残っていて取り出せる。
        # 用紙を最大の大きさに広げてから読む
        wide = fitz.open("pdf", doc.tobytes())
        for i, page in enumerate(wide, 1):
            try:
                page.set_mediabox(fitz.Rect(-14400, -14400, 14400, 14400))
            except Exception:
                continue
            check(f"page{i}/outside", page.get_text())
        wide.close()
    finally:
        doc.close()
    return found


def _pdf_names_text(data: bytes) -> str:
    """PDF の名前（/名前。辞書のキー・タグ名・名前付きのリンク先等）を #xx を戻して UTF-8・Shift_JIS で読む"""
    out = []
    for m in re.finditer(rb"/([^\s/\[\]()<>{}%]+)", data):
        tok = m.group(1)
        if b"#" not in tok:
            continue
        raw = re.sub(rb"#([0-9A-Fa-f]{2})", lambda x: bytes([int(x.group(1), 16)]), tok)
        out.append(raw.decode("utf-8", "ignore"))
        out.append(raw.decode("cp932", "ignore"))
    return " ".join(out)


# ---------- 画像ファイル単体 ----------
# ツールは Pillow で読み直して書き出すので、検査は Pillow を使わず
# ファイルのバイト列とチャンク/セグメント構造を直接調べる。

def _image_profile_text(data: bytes) -> str:
    """画像の色の情報（ICC。PNG では圧縮されている）を取り出して文字として読む"""
    try:
        from PIL import Image
        icc = Image.open(io.BytesIO(data)).info.get("icc_profile") or b""
    except Exception:
        return ""
    return "\n".join(icc[k:].decode(enc, "ignore") for enc in ("utf-8", "utf-16-be", "utf-16-le") for k in (0, 1))


def _base64_values_text(xml: str) -> str:
    import base64
    out = []
    for v in re.findall(r'(?:>|=")([A-Za-z0-9+/=\s&#xA;]{12,})(?:<|")', xml):
        v = re.sub(r"\s+|&#xA;|&#10;", "", v)
        try:
            raw = base64.b64decode(v + "=" * (-len(v) % 4))
        except Exception:
            continue
        datas = [raw]
        if b"PK\x03\x04" in raw:
            try:
                with zipfile.ZipFile(io.BytesIO(raw)) as z:
                    datas += [z.read(n) for n in z.namelist()]
            except Exception:
                pass
        for d in datas:
            out += [d.decode("utf-8", "ignore"), d.decode("utf-16-le", "ignore"),
                    d[1:].decode("utf-16-le", "ignore"), d.decode("cp932", "ignore"),
                    html.unescape(_TAG.sub("", d.decode("utf-8", "ignore")))]
    return "\n".join(out)


def _byte_forms(s: str) -> list[bytes]:
    forms = [s.encode("utf-8"), s.encode("utf-16-le"), s.encode("utf-16-be")]
    try:
        forms.append(s.encode("cp932"))
    except UnicodeEncodeError:
        pass
    return forms


def image_metadata_blocks(path: Path) -> list[str]:
    """画素以外の情報を持つブロック名の一覧（PNGのチャンク・JPEGのAPPn/COM・末尾の余分なデータ）"""
    data = Path(path).read_bytes()
    found = []
    if data.startswith(b"\x89PNG\r\n\x1a\n"):
        pos = 8
        allowed = {b"IHDR", b"PLTE", b"IDAT", b"IEND", b"tRNS"}
        while pos + 8 <= len(data):
            length = int.from_bytes(data[pos:pos + 4], "big")
            kind = data[pos + 4:pos + 8]
            if kind not in allowed:
                found.append("PNG:" + kind.decode("latin-1"))
            pos += 12 + length
            if kind == b"IEND":
                break
        if data[pos:].strip(b"\x00"):
            found.append("PNG:末尾データ")
    elif data.startswith(b"\xff\xd8"):
        pos = 2
        while pos + 4 <= len(data):
            if data[pos] != 0xFF:
                break
            marker = data[pos + 1]
            if marker == 0xD9:
                break
            length = int.from_bytes(data[pos + 2:pos + 4], "big")
            if marker == 0xFE or (0xE1 <= marker <= 0xEF):  # COM, APP1..APP15（APP0=JFIFは可）
                found.append(f"JPEG:{marker:02X}")
            if marker == 0xDA:  # 画素データ開始。EOIまで飛ばす
                end = data.rfind(b"\xff\xd9")
                if end != -1 and data[end + 2:].strip(b"\x00"):
                    found.append("JPEG:末尾データ")
                break
            pos += 2 + length
    return found


def image_leaks(path: Path, secrets: list[str]) -> list[str]:
    data = Path(path).read_bytes()
    return [s for s in secrets if any(f in data for f in _byte_forms(s))]
