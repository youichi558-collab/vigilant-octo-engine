#!/usr/bin/env python3
"""
マスクツール: 取扱説明書等から客先名・設備番号等の機密情報を隠蔽する

対応形式:
  PDF       → 黒塗り（PyMuPDF による真のリダクション）
  DOCX      → ラベル置換（例: [客先名]）
  TXT/MD/その他 → ラベル置換

インストール:
  pip install -r requirements.txt

使い方:
  # 単一ファイル
  python mask_tool.py input.pdf --config mask_config.yaml
  python mask_tool.py input.docx --config mask_config.yaml

  # 出力先を明示
  python mask_tool.py input.pdf --config mask_config.yaml --output masked.pdf

  # フォルダ内の全ファイルを一括処理
  python mask_tool.py ./manual_draft/ --config mask_config.yaml

  # 出力サフィックスを変更（デフォルト: _masked）
  python mask_tool.py input.docx --config mask_config.yaml --suffix _公開版
"""

import argparse
import base64
import re
import shutil
import sys
import unicodedata
from pathlib import Path
from typing import NamedTuple

try:
    import yaml
except ImportError:
    sys.exit("エラー: pip install pyyaml が必要です")


class MaskRule(NamedTuple):
    pattern: re.Pattern
    label: str
    # 値そのもの（入力した値・チェックした候補）を消すルールなら True。
    # 書式パターン（電話番号の形等）と違い、ファイル内部のどこに現れても機密なので、
    # OOXMLの全パートを掃除する最終処理(_sweep_ooxml_literals)にも使う。
    literal: bool = False


class CountingPattern:
    """正規表現（re.Pattern）の代わりに置いて、一致した回数を数える。

    入力した値が文書の中に1か所も無かったとき（打ち間違い・書き方の違い）に、それを画面で知らせるために使う。
    数えないと、何も消えていないのに「完了・残存なし」とだけ出る（検査は同じ値を探すので必ず「残存なし」になる）。
    値から作り直した正規表現（タグ・列の区切りをまたぐ形）は derive で同じ数え場所につなぐ"""

    def __init__(self, compiled, box=None):
        self._p = compiled
        self._box = box if box is not None else [0]

    @property
    def hits(self) -> int:
        return self._box[0]

    def derive(self, compiled):
        return CountingPattern(compiled, self._box)

    def __getattr__(self, name):
        return getattr(self._p, name)

    def subn(self, repl, string, count=0):
        out = self._p.subn(repl, string, count)
        self._box[0] += out[1]
        return out

    def sub(self, repl, string, count=0):
        new, n = self._p.subn(repl, string, count)
        self._box[0] += n
        return new

    def finditer(self, string, *args):
        for m in self._p.finditer(string, *args):
            self._box[0] += 1
            yield m

    def findall(self, string, *args):
        out = self._p.findall(string, *args)
        self._box[0] += len(out)
        return out

    def _one(self, m):
        self._box[0] += 1 if m else 0
        return m

    def search(self, string, *args):
        return self._one(self._p.search(string, *args))

    def match(self, string, *args):
        return self._one(self._p.match(string, *args))

    def fullmatch(self, string, *args):
        return self._one(self._p.fullmatch(string, *args))


def _derived_pattern(parent, compiled):
    """parent から作り直した正規表現。parent が数えているなら、同じ所に数える"""
    return parent.derive(compiled) if isinstance(parent, CountingPattern) else compiled


# ハイフン・ダッシュ類（全角/半角・長音記号を含む）。表記ゆれ許容パターンと
# 監査用の文字正規化(_norm_char)の両方で同じ集合を使う。
HYPHEN_CHARS = "‐‑‒–—―−ーｰ－-"  # 半角カナの長音「ｰ」も（トーワ ⇔ ﾄｰﾜ）
_HYPHEN_ALT = "|".join(re.escape(ch) for ch in dict.fromkeys(HYPHEN_CHARS))
# 全角/半角スペース（「姓　名」のように区切りに使われる。全角スペースは通常の
# 空白文字とは別扱いされるため、単純な\sだけでは拾えない）
SPACE_CHARS = " 　"
# 文字の間に入りうる空白。見えない幅ゼロの文字（ゼロ幅スペース・ソフトハイフン・結合子）も
# Webやシステムから写した名前に混ざるので、空白と同じく間に入っていてよいものとして扱う
_ZERO_WIDTH = "\u200b\u200c\u200d\u2060\u00ad\ufeff"
# 改行しない空白（Word の Ctrl+Shift+Space・Webから写した文字の &nbsp;）・幅の決まった空白（U+2000〜200A）も
# 姓と名の間に入る（124周目: 「鈴木&nbsp;一郎」が残っていた）
_OTHER_SPACES = "\u00a0" + "".join(chr(c) for c in range(0x2000, 0x200b)) + "\u202f\u205f"
# セル内の改行（Alt+Enter）・タブも、値の途中に入っていてよい（「瑞穂野⏎ケミカル」が残っていた）
_SPACE_CLASS = f"[ 　\\t\\r\\n{_OTHER_SPACES}{_ZERO_WIDTH}]"


# ---- 警告の収集 ----
# 「マスクできなかった」ことは黙って通さない。処理中の警告はコンソールに出すと同時に
# 集めておき、画面（app.py）が利用者に表示する。画面は複数のリクエストを並行して
# 処理しうるため、スレッドごとに分けて持つ。
import threading

_warning_state = threading.local()


def _warn(message: str):
    print(f"  警告: {message}")
    items = getattr(_warning_state, "items", None)
    if items is not None:
        items.append(message)


def _reset_warnings():
    _warning_state.items = []


def collected_warnings() -> list[str]:
    return list(getattr(_warning_state, "items", None) or [])


class UnsupportedFormatError(ValueError):
    """マスクに対応していない形式。原本をコピーすると未マスクのまま出力に混ざるため、処理しない"""


# 氏名・社名に多い異体字。設定には「高橋」「山崎」と打っても、文書側は正式表記の
# 「髙橋」「山﨑」のことがある（逆もある）。同じまとまりの字は同じ字として扱う。
# 別人の名前まで消えることはあるが、漏らさない側に倒す
_KANJI_VARIANT_GROUPS = (
    "高髙", "崎﨑嵜碕", "斎齋齊斉", "辺邊邉", "沢澤", "島嶋嶌", "浜濱濵", "国國", "広廣",
    "桜櫻", "徳德", "吉𠮷", "栄榮", "恵惠", "滝瀧", "竜龍", "関關", "槙槇", "条條", "富冨",
    "真眞", "黒黑", "寿壽", "実實", "団團", "増增", "曽曾", "渕淵", "峰峯", "穂穗", "蔵藏",
    "県縣", "与與", "豊豐", "礼禮", "会會", "伝傳", "静靜", "晋晉", "塚塚", "隆隆", "神神",
    "福福", "都都", "郎郞", "朗朗", "羽羽", "海海", "祐祐", "禎禎", "德德", "瀬瀨", "蓮蓮",
    "鴎鷗", "躯軀", "庄荘", "舘館", "柳栁", "籠篭", "藪薮", "檜桧", "萩萩", "櫛櫛",
    # 地名・社名の「ヶ」と「ケ」（霞ヶ関⇔霞ケ関）
    "ケヶ",
)
_KANJI_VARIANTS: dict[str, set[str]] = {}
for _g in _KANJI_VARIANT_GROUPS:
    for _c in _g:
        _KANJI_VARIANTS.setdefault(unicodedata.normalize("NFKC", _c), set()).update(_g)
_KANJI_CANON = {c: unicodedata.normalize("NFKC", g[0]) for g in _KANJI_VARIANT_GROUPS for c in g}
_KANJI_CANON.update({unicodedata.normalize("NFKC", c): unicodedata.normalize("NFKC", g[0])
                     for g in _KANJI_VARIANT_GROUPS for c in g})
# 異体字の選択子（葛󠄀 のように字の後ろに付いて字形を指定する見えない文字）
_VS_CHARS = "\ufe00-\ufe0f\U000e0100-\U000e01ef"
_VS_OPT = f"[{_VS_CHARS}]?"
_VS_RE = re.compile(f"[{_VS_CHARS}]")


# 漢数字と数字（第一工場⇔第1工場、一号機⇔1号機）。1字ずつ同じ数字として扱う（十・百は対応しない）
_KANJI_DIGITS = "〇一二三四五六七八九"
_KANJI_DIGIT_OF = {k: str(i) for i, k in enumerate(_KANJI_DIGITS)}

# 会社の種類の書き方（株式会社⇔(株)⇔㈱）。どれで入れても、どれで書かれていても同じ値として扱う
_CORP_FORMS = (
    ("株式会社", "株", "㈱"), ("有限会社", "有", "㈲"), ("合同会社", "同", None), ("合資会社", "資", "㈾"),
    ("合名会社", "名", "㈴"), ("一般社団法人", "一社", None), ("一般財団法人", "一財", None),
    ("公益社団法人", "公社", None), ("公益財団法人", "公財", None), ("医療法人", "医", None),
    ("社会福祉法人", "福", None), ("学校法人", "学", None), ("特定非営利活動法人", "特非", "NPO法人"),
)
_PAREN_OPEN, _PAREN_CLOSE = "[(（]", "[)）]"


def _corp_regex(long: str, short: str, sym: str | None) -> str:
    # 長い書き方は、ほかの文字と同じく字の間に空白・改行（HTML ではタグ）が入ってよい
    alts = [f"{_SPACE_CLASS}*".join(re.escape(ch) for ch in long),
            f"{_PAREN_OPEN}[ 　]*{re.escape(short)}[ 　]*{_PAREN_CLOSE}"]
    if sym:
        alts.append(re.escape(sym))
    return "(?:" + "|".join(alts) + ")"


_CORP_TOKEN = re.compile("|".join(
    [re.escape(l) for l, _, _ in _CORP_FORMS]
    + [f"{_PAREN_OPEN}[ 　]*{re.escape(sh)}[ 　]*{_PAREN_CLOSE}" for _, sh, _ in _CORP_FORMS]
    + [re.escape(sy) for _, _, sy in _CORP_FORMS if sy]))


def _corp_form_of(token: str):
    t = re.sub(r"[ 　]", "", unicodedata.normalize("NFKC", token))
    for long, short, sym in _CORP_FORMS:
        if t in (long, f"({short})") or (sym and t == unicodedata.normalize("NFKC", sym)):
            return long, short, sym
    return None


# 濁点・半濁点などを別の文字で後ろに付けた書き方（Mac で作ったファイル名等。ス＋゛）を1文字にまとめる
_COMBINING_SEQ = re.compile(r".[\u0300-\u036f\u3099\u309a]+")


def _compose_marks(s: str) -> str:
    return _COMBINING_SEQ.sub(lambda m: unicodedata.normalize("NFC", m.group(0)), s) if s else s


def tolerant_pattern(value: str) -> str:
    """値の完全一致(re.escape)の代わりに、全角/半角の数字・ハイフン類・スペースの
    表記ゆれを許容する正規表現パターン文字列を作る。

    PDFの黒塗り(_redact_text_occurrences)は文字単位で正規化して照合するため
    表記ゆれに強いが、DOCX/XLSX/テキストのラベル置換(apply_rules)は単純な
    文字列一致のため、同じ電話番号でもセルによって全角/半角が混在していると
    一部だけマスクされ一部が素通りする、という不具合につながっていた。

    さらに、日本語の帳票では字幅を揃えるために「遠　藤」「遠 藤」のように
    文字と文字の間へ空白を挿入することがある(均等割り付けの手打ち版)。
    見た目も検索結果も同じ値なのに、素の「遠藤」だけがマスクされて
    空白入りが残るため、文字の間に空白があっても一致するようにする。

    英字・記号・カナの全角/半角（ＭＺ⇔MZ、（株）⇔(株)、ガ⇔ｶﾞ）も同じ値として扱う。
    英字の大文字/小文字（Mizuho⇔MIZUHO）も同じ値として扱う（ロゴ・表題・メールアドレスで混ざるため）。
    """
    # 半角カナの濁点・半濁点は別の文字なので、先に1文字にまとめる（ｶﾞ→ガ）
    value = re.sub(r"[\uff66-\uff9d][\uff9e\uff9f]",
                   lambda m: unicodedata.normalize("NFKC", m.group(0)), value)
    value = _compose_marks(value)
    # 会社の種類（株式会社・(株)・㈱ 等）は、どの書き方にも一致する1つのまとまりにする
    pieces, last = [], 0
    for m in _CORP_TOKEN.finditer(value):
        form = _corp_form_of(m.group(0))
        if form:
            pieces += [value[last:m.start()], form]
            last = m.end()
    pieces.append(value[last:])
    parts = []
    for piece in pieces:
        if isinstance(piece, tuple):
            parts.append(_corp_regex(*piece))
            continue
        parts += _tolerant_char_parts(piece)
    # 文字の間に挿入されうる空白を許容する(値自体が空白を含む位置は上で処理済み)。
    # 字の後ろの異体字の選択子も許す
    return f"{_VS_OPT}{_SPACE_CLASS}*".join(parts) + (_VS_OPT if parts else "")


def _build_compat_maps():
    """1字で書ける別の形（合字 ﬁ・ローマ数字 Ⅲ・№・℡・囲み数字 ①・単位 ㎏・上付き ²）。
    戻り値: (同じ1字 → 別の形の字, 複数の字の並び → 1字で書いた形, 1字で書いた形 → 複数の字の並び)"""
    single: dict[str, set[str]] = {}
    multi: dict[str, set[str]] = {}
    expand: dict[str, str] = {}
    ranges = ((0xFB00, 0xFB07), (0x2160, 0x2180), (0x2100, 0x2150), (0x2460, 0x2500), (0x3300, 0x3400),
              (0x2070, 0x209D), (0xB2, 0xB4), (0xB9, 0xBA))
    for lo, hi in ranges:
        for cp in range(lo, hi):
            ch = chr(cp)
            n = unicodedata.normalize("NFKC", ch)
            if n == ch or not n.strip() or " " in n or len(n) > 6:
                continue
            if len(n) == 1:
                single.setdefault(n, set()).add(ch)
            else:
                multi.setdefault(n.casefold(), set()).add(ch)
                expand[ch] = n
    return single, multi, expand


_COMPAT_SINGLE, _COMPAT_MULTI, _COMPAT_EXPAND = _build_compat_maps()
_COMPAT_MAX = max(len(k) for k in _COMPAT_MULTI)
# 英語の行末のハイフネーション（「Chemi-」改行「cal」）。値の英字と英字の間だけで許す
_HYPHEN_BREAK = "(?:[-\u2010\u2011]\\r?\\n)?"


def _tolerant_char_parts(value: str) -> list[str]:
    # 値の側が1字の形（Fujiﬁlm・Ⅲ号機）なら、普通の字の並びに直してから組み立てる（どちらの書き方にも一致させる）
    if any(c in _COMPAT_EXPAND for c in value):
        value = "".join(_COMPAT_EXPAND.get(c, c) for c in value)
    value = "".join(c for c in value if not ("\ufe00" <= c <= "\ufe0f" or "\U000e0100" <= c <= "\U000e01ef"))
    # 値の「fi」「III」「No」「10」の所に、本文が1字（ﬁ・Ⅲ・№・⑩）で書かれていてもよい。
    # 並びの先頭の字は1字の形でもよく、残りの字は「直前がその1字なら無くてよい」とする
    folded = [unicodedata.normalize("NFKC", c).casefold() for c in value]
    starts: dict[int, set[str]] = {}
    covered: dict[int, set[str]] = {}
    for i in range(len(value) - 1):
        for k in range(2, min(_COMPAT_MAX, len(value) - i) + 1):
            cs = _COMPAT_MULTI.get("".join(folded[i:i + k]))
            if cs:
                starts.setdefault(i, set()).update(cs)
                for j in range(i + 1, i + k):
                    covered.setdefault(j, set()).update(cs)
    parts = []
    for i, c in enumerate(value):
        _tolerant_one_char(c, parts)
        if i in starts or i in covered:
            alts = [re.escape(x) for x in sorted(starts.get(i, ()))]
            if i in covered:
                alts.append("(?<=[" + "".join(re.escape(x) for x in sorted(covered[i])) + "])")
            parts[-1] = "(?:" + "|".join(alts + [parts[-1]]) + ")"
        if c.isascii() and c.isalpha() and i + 1 < len(value) and value[i + 1].isascii() and value[i + 1].isalpha():
            parts[-1] += _HYPHEN_BREAK
    return parts


def _tolerant_one_char(c: str, parts: list[str]) -> None:
    nc = unicodedata.normalize("NFKC", c)
    # 数字は同じ数字の全角/半角だけに一致させる（下の字幅の扱いと同じ）。以前は「どの数字でも」
    # 一致していて、20240815 と入れると同じ桁数の日付・金額まで消え、Officeの全パートの
    # 掃除では色の定義（00000000）まで書き換えてファイルを壊していた
    if c in HYPHEN_CHARS:
        parts.append(f"(?:{_HYPHEN_ALT})")
    elif c in SPACE_CHARS or c == "\t":
        # 値の中の空白は、本文に無くてもよい。タブ（Excel の隣り合うセルを貼ると入る）も空白と同じ。
        # 値の中の空白は、本文に無くてもよい（「霧島 遥人」と入れて本文が「霧島遥人」）
        parts.append(f"{_SPACE_CLASS}*")
    elif len(nc) == 1:
        alts = {c, nc, *_WIDTH_VARIANTS.get(nc, ()), *_KANJI_VARIANTS.get(nc, ())}
        if nc in _KANJI_DIGIT_OF:  # 漢数字 → 数字（全角/半角）
            d = _KANJI_DIGIT_OF[nc]
            alts |= {d, *_WIDTH_VARIANTS.get(d, ())}
        elif nc.isascii() and nc.isdigit():  # 数字 → 漢数字
            alts.add(_KANJI_DIGITS[int(nc)])
        # 濁点を別の文字で付けた書き方（ス＋゛）
        alts |= {unicodedata.normalize("NFD", x) for x in list(alts)} - alts
        if nc.isascii() and nc.isalpha():
            # 英字は大文字/小文字を問わない（Mizuho ⇔ MIZUHO ⇔ ｍｉｚｕｈｏ）
            for other in (nc.lower(), nc.upper()):
                alts |= {other, *_WIDTH_VARIANTS.get(other, ()), *_COMPAT_SINGLE.get(other, ())}
        alts |= _COMPAT_SINGLE.get(nc, set())  # 囲み数字・上付き（① ² Ⓐ）
        if len(alts) == 1:
            parts.append(re.escape(c))
        else:  # 長いもの（半角カナ＋濁点）から試す
            parts.append("(?:" + "|".join(re.escape(x) for x in sorted(alts, key=len, reverse=True)) + ")")
    else:  # ㈱ のように複数文字に展開される文字は、そのままの形だけ
        parts.append(re.escape(c))


def _build_width_variants() -> dict[str, list[str]]:
    """全角/半角の文字 → 同じ文字になる別の書き方（全角英数記号・半角カナ・半角カナ＋濁点）"""
    variants: dict[str, list[str]] = {}
    for cp in list(range(0xFF01, 0xFF5F)) + list(range(0xFF61, 0xFFA0)):
        ch = chr(cp)
        n = unicodedata.normalize("NFKC", ch)
        if len(n) == 1 and n != ch:
            variants.setdefault(n, []).append(ch)
    for base in range(0xFF66, 0xFF9E):
        for mark in "\uff9e\uff9f":
            pair = chr(base) + mark
            n = unicodedata.normalize("NFKC", pair)
            if len(n) == 1:
                variants.setdefault(n, []).append(pair)
    # 康熙部首（⼀ U+2F00 等）・CJK互換漢字（U+F900 台・U+2F800 台）。Word から作った PDF の文字の対応表や、
    # その文字をコピーした文書で「一」が「⼀」になる。見た目は同じで、検査では同じ文字として見つかるのに、
    # マスクでは別の文字として素通りしていた（119周目）
    for cp in list(range(0x2F00, 0x2FD6)) + list(range(0xF900, 0xFB00)) + list(range(0x2F800, 0x2FA20)):
        ch = chr(cp)
        n = unicodedata.normalize("NFKC", ch)
        if len(n) == 1 and n != ch and ("\u4e00" <= n <= "\u9fff" or "\u3400" <= n <= "\u4dbf"
                                         or "\U00020000" <= n <= "\U0003134f"):
            variants.setdefault(n, []).append(ch)
    return variants


_WIDTH_VARIANTS = _build_width_variants()


def load_rules(config_path: str) -> list[MaskRule]:
    with open(config_path, encoding="utf-8") as f:
        data = yaml.safe_load(f)

    value_rules: list[MaskRule] = []
    pattern_rules: list[MaskRule] = []
    for m in data.get("masks", []):
        label = m.get("label", "[MASKED]")
        if "pattern" in m:
            try:
                pattern_rules.append(MaskRule(pattern=re.compile(m["pattern"]), label=label))
            except re.error as e:
                print(f"警告: 正規表現エラー ({m['pattern']}): {e} — スキップします")
        elif "value" in m:
            value_rules.append(MaskRule(pattern=re.compile(tolerant_pattern(m["value"])), label=label, literal=True))
        else:
            print(f"警告: 'value' または 'pattern' がないエントリをスキップ: {m}")

    # 値そのものを消すルールは長いものから適用する。ルールは上から順に置換するため、
    # 短い値が先だと長い値の一部しか消えない
    # （「山田」が先だと「山田工業株式会社」→「《マスク》工業株式会社」）。
    # 書式パターンは適用順に意味がある（電話番号を郵便番号より先に等）ので並べ替えない。
    value_rules.sort(key=lambda r: len(r.pattern.pattern), reverse=True)
    return value_rules + pattern_rules


_BOMS = ((b"\xef\xbb\xbf", "utf-8"), (b"\xff\xfe\x00\x00", "utf-32-le"), (b"\x00\x00\xfe\xff", "utf-32-be"),
         (b"\xff\xfe", "utf-16-le"), (b"\xfe\xff", "utf-16-be"))


def _guess_utf16(raw: bytes) -> str | None:
    """BOMの無い UTF-16。日本語でも改行・空白・英数字の片側が 0x00 になることを手がかりにする"""
    if len(raw) < 4 or len(raw) % 2:
        return None
    even, odd = raw[0::2].count(0), raw[1::2].count(0)
    half = len(raw) // 2
    if odd > half * 0.2 and even < half * 0.02:
        return "utf-16-le"
    if even > half * 0.2 and odd < half * 0.02:
        return "utf-16-be"
    return None


def _read_text_bytes(raw: bytes) -> tuple[str, str, bytes]:
    """テキストファイルの文字コードを判定して読む。戻り値: (文字列, 文字コード, 先頭のBOM)。

    Shift_JIS として決め打ちで読むと、UTF-16（メモ帳の「Unicode」保存）・EUC-JP・
    ISO-2022-JP（JIS）の文字が化けて値が一つも見つからず、元の文字の一部が残った
    文字化けの出力が「完了」になっていた。どの文字コードでも読めないものは止める。
    """
    for bom, enc in _BOMS:
        if raw.startswith(bom):
            try:
                return raw[len(bom):].decode(enc), enc, bom
            except UnicodeDecodeError:
                break
    enc16 = _guess_utf16(raw)
    if enc16:
        try:
            return raw.decode(enc16), enc16, b""
        except UnicodeDecodeError:
            pass
    if b"\x00" in raw:
        raise UnsupportedFormatError("テキストとして読めないファイルです（文字コードを判定できません）。"
                                     "UTF-8 か Shift_JIS で保存し直してください")
    # JIS は英数記号だけで書かれ UTF-8 としても読めてしまうので、切り替えの記号があれば先に試す
    if b"\x1b$" in raw:
        try:
            return raw.decode("iso2022_jp"), "iso2022_jp", b""
        except UnicodeDecodeError:
            pass
    try:
        return raw.decode("utf-8"), "utf-8", b""
    except UnicodeDecodeError:
        pass
    decoded = {}
    for enc in ("cp932", "euc_jp"):
        try:
            decoded[enc] = raw.decode(enc)
        except UnicodeDecodeError:
            pass
    if not decoded:
        raise UnsupportedFormatError("テキストとして読めないファイルです（UTF-8・UTF-16・Shift_JIS・EUC-JP・JIS の"
                                     "どれでもありません）。UTF-8 か Shift_JIS で保存し直してください")
    # 両方で読めるときは、読み違えたときに出やすい半角カナ・外字の少ない方を選ぶ
    # （EUC-JP を Shift_JIS として読むと、かなが半角カナの羅列になる）
    def oddness(t: str) -> int:
        return sum(1 for ch in t if "\uff61" <= ch <= "\uff9f" or "\ue000" <= ch <= "\uf8ff")
    enc, text = min(decoded.items(), key=lambda kv: (oddness(kv[1]), kv[0] != "cp932"))
    return text, enc, b""


def _decode_text_bytes(raw: bytes) -> str:
    return _read_text_bytes(raw)[0]


def _encode_text_like(text: str, enc: str, bom: bytes) -> bytes:
    """入力と同じ文字コード・BOMで書き戻す（Shift_JIS のCSVを UTF-8 で出すと Excel で文字化けする）。
    ラベル等がその文字コードで書けないときは UTF-8（BOM付き）にして知らせる"""
    try:
        return bom + text.encode(enc)
    except UnicodeEncodeError:
        _warn(f"元の文字コード（{enc}）で書けない文字があるため、UTF-8（BOM付き）で出力しました")
        return b"\xef\xbb\xbf" + text.encode("utf-8")


# ---------- 文書プロパティ（DOCX/XLSX 共通） ----------

# Office文書は本文とは別に「作成者」「最終更新者」「会社名」等をZIP内のXMLに保持する。
# 画面上のどこにも現れないため見落とされやすいが、客先で作成された文書を
# そのまま社外に出すと担当者名・客先社名がここから丸ごと漏れる。
# core.xml   : 作成者・最終更新者・タイトル・件名・キーワード・コメント
# app.xml    : 会社名・管理者名・テンプレート名
# custom.xml : ユーザー設定のプロパティ（ファイル→情報→プロパティ→詳細設定）
_OOXML_PROPERTY_PARTS = ("docProps/core.xml", "docProps/app.xml", "docProps/custom.xml")

# 人が入力した文字列を持つプロパティ項目だけを対象にする（名前空間の接頭辞を除いた
# タグ名で判定）。ページ数・編集時間・アプリのバージョンといった内部値まで拾うと、
# 候補一覧とマスク後検査が無意味な値で埋まってしまう。
_OOXML_PROPERTY_TAGS = {
    # docProps/core.xml
    "title", "subject", "creator", "description",
    "lastModifiedBy", "keywords", "category", "contentStatus",
    # docProps/app.xml
    "Company", "Manager", "Template",
    # 文書タイトル・シート名の控え（app.xml の TitlesOfParts 内の文字列ベクタ）
    "lpstr",
    # ユーザー設定のプロパティ（docProps/custom.xml。「客先」「担当者」等を自由に作れる）
    "lpwstr", "bstr",
}

# 開始タグと終了タグに挟まれたテキストだけを取り出す。タグ名・属性・名前空間宣言には
# 一切触れないため、置換しても文書構造を壊さない。
_XML_ELEMENT = re.compile(r"<((?:[\w.\-]+:)?([\w.\-]+))(?:\s[^<>]*)?>([^<>]+)</\1>")


def _iter_ooxml_property_texts(source):
    """OOXML(DOCX/XLSX)の文書プロパティの文字列を (場所の説明, 文字列) で列挙する"""
    import zipfile
    if hasattr(source, "seek"):
        source.seek(0)
    try:
        with zipfile.ZipFile(source) as z:
            names = set(z.namelist())
            for part in _OOXML_PROPERTY_PARTS:
                if part not in names:
                    continue
                xml = z.read(part).decode("utf-8", "replace")
                for m in _XML_ELEMENT.finditer(xml):
                    if m.group(2) not in _OOXML_PROPERTY_TAGS:
                        continue
                    text = m.group(3).strip()
                    if text:
                        yield f"文書プロパティ({m.group(2)})", text
    except (zipfile.BadZipFile, OSError):
        return


def _mask_ooxml_properties(path: Path, rules: list[MaskRule]) -> int:
    """保存済みのDOCX/XLSXを開き直し、文書プロパティのテキストにルールを適用する。

    python-docx/openpyxl はどちらもこれらのプロパティを一括で扱えないため、
    ZIPを直接書き換える。テキストノードのみを対象にするので、タグや
    名前空間宣言は元のまま保たれる。
    """
    import zipfile
    total = 0
    try:
        with zipfile.ZipFile(path) as z:
            items = [(info, z.read(info.filename)) for info in z.infolist()]
    except (zipfile.BadZipFile, OSError):
        return 0

    new_items = []
    for info, data in items:
        if info.filename in _OOXML_PROPERTY_PARTS:
            xml = data.decode("utf-8", "replace")

            def repl(m, _rules=rules):
                nonlocal total
                if m.group(2) not in _OOXML_PROPERTY_TAGS:
                    return m.group(0)
                new_text, n = apply_rules(m.group(3), _rules)
                total += n
                return f"{m.group(0)[:m.start(3) - m.start(0)]}{new_text}</{m.group(1)}>"

            new_xml = _XML_ELEMENT.sub(repl, xml)
            data = new_xml.encode("utf-8")
        new_items.append((info, data))

    if not total:
        return 0

    # 書き換えが発生した場合のみ、元の圧縮方式・タイムスタンプを保って書き戻す
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in new_items:
            z.writestr(info, data)
    return total


# ---- プレビュー画像（docProps/thumbnail.*） ----
# Office はファイル一覧やエクスプローラーのプレビュー用に、1ページ目（1枚目のスライド）を
# 描いた画像を保存することがある。本文をマスクしても画像の中の客先名はそのまま見えるため、
# 常に黒く塗る。塗れない形式（EMF/WMF等）は画像ごと取り除く。

def _blacken_ooxml_thumbnail(path: Path) -> int:
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            infos = z.infolist()
            parts = {i.filename: z.read(i.filename) for i in infos}
    except (zipfile.BadZipFile, OSError):
        return 0
    targets = [n for n in parts if n.lower().startswith("docprops/thumbnail")]
    if not targets:
        return 0
    removed = []
    for name in targets:
        blacked = _blacken_image_bytes(parts[name])
        if blacked is None:
            del parts[name]
            removed.append(name)
        else:
            parts[name] = blacked
    if removed and "_rels/.rels" in parts:
        rels = parts["_rels/.rels"].decode("utf-8")
        for name in removed:
            rels = re.sub(r'<Relationship\b[^>]*Target="/?%s"[^>]*/>' % re.escape(name), "", rels)
        parts["_rels/.rels"] = rels.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info in infos:
            if info.filename in parts:
                z.writestr(info, parts[info.filename])
    return len(targets)


# ---- プリンターの設定（printerSettings*.bin） ----
# 印刷の設定（DEVMODE）がバイナリのまま保存され、プリンター名（\\サーバー\部署・人の名前のプリンター 等）が
# UTF-16 で入る。中身はマスクできず要らないものなので、部品ごと取り除く（印刷の設定が既定に戻るだけ）。
# Excel は保存し直すときに openpyxl が落とす。

def _drop_ooxml_printer_settings(path: Path) -> int:
    import posixpath
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            infos = z.infolist()
            parts = {i.filename: z.read(i.filename) for i in infos}
    except (zipfile.BadZipFile, OSError):
        return 0
    targets = {n for n in parts if "/printersettings/" in n.lower() or n.lower().startswith("printersettings/")}
    if not targets:
        return 0
    for name in targets:
        del parts[name]
    for rels_name in [n for n in parts if n.endswith(".rels")]:
        d, base = posixpath.split(rels_name)
        owner_dir = posixpath.dirname(d)  # .../_rels/xxx.rels → ...
        rels = parts[rels_name].decode("utf-8")

        def keep(m, owner_dir=owner_dir):
            tgt = re.search(r'Target="([^"]*)"', m.group(0))
            if not tgt or 'TargetMode="External"' in m.group(0):
                return m.group(0)
            t = tgt.group(1)
            full = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(owner_dir, t))
            return "" if full in targets else m.group(0)

        new = re.sub(r"<Relationship\b[^>]*/>", keep, rels)
        if new != rels:
            parts[rels_name] = new.encode("utf-8")
    ct = parts.get("[Content_Types].xml")
    if ct:
        text = ct.decode("utf-8")
        for name in targets:
            text = re.sub(r'<Override\b[^>]*PartName="/%s"[^>]*/>' % re.escape(name), "", text)
        parts["[Content_Types].xml"] = text.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info in infos:
            if info.filename in parts:
                z.writestr(info, parts[info.filename])
    return len(targets)


# ---- 画像の編集前の元画像（a14:imgProps / a14:imgLayer。HD Photo *.wdp） ----
# アート効果・背景の削除・色の変更などをかけた画像は、表示用の画像（効果をかけた結果）とは別に、
# やり直し用の元画像を持つ。背景の削除で消したつもりの部分や、黒塗りする前の画像がそのまま入っている。
# 表示は表示用の画像なので、元画像と参照を取り除く（効果の編集はやり直せなくなる）。

_IMG_LAYER_EXT = re.compile(
    r'<((?:\w+:)?)ext\b[^>]*uri="\{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B\}"[^>]*>.*?</\1ext>', re.S)


def _drop_ooxml_image_layers(path: Path) -> int:
    import posixpath
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            infos = z.infolist()
            parts = {i.filename: z.read(i.filename) for i in infos}
    except (zipfile.BadZipFile, OSError):
        return 0
    dropped_ids: dict[str, set[str]] = {}
    count = 0
    for name in list(parts):
        if not name.endswith(".xml") or b"BEBA8EAE" not in parts[name]:
            continue
        xml = parts[name].decode("utf-8")
        ids = set()

        def drop(m, ids=ids):
            ids.update(re.findall(r'\br:(?:embed|link)="([^"]+)"', m.group(0)))
            return ""

        new, n = _IMG_LAYER_EXT.subn(drop, xml)
        if n:
            new = re.sub(r"<((?:\w+:)?)extLst>\s*</\1extLst>|<(?:\w+:)?extLst\s*/>", "", new)
            parts[name] = new.encode("utf-8")
            dropped_ids[name] = ids
            count += n
    if not count:
        return 0
    targets = set()
    for name, ids in dropped_ids.items():
        d, base = posixpath.split(name)
        rels_name = posixpath.join(d, "_rels", base + ".rels")
        rels = parts.get(rels_name)
        if not rels:
            continue
        text = rels.decode("utf-8")

        def drop_rel(m, d=d):
            rid = re.search(r'\bId="([^"]+)"', m.group(0))
            tgt = re.search(r'Target="([^"]+)"', m.group(0))
            if rid and rid.group(1) in ids and 'TargetMode="External"' not in m.group(0):
                if tgt:
                    t = tgt.group(1)
                    targets.add(t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(d, t)))
                return ""
            return m.group(0)

        parts[rels_name] = re.sub(r"<Relationship\b[^>]*/>", drop_rel, text).encode("utf-8")
    # ほかから参照されていない元画像の部品を消す
    still = set()
    for rname, data in parts.items():
        if rname.endswith(".rels"):
            owner_dir = posixpath.dirname(posixpath.dirname(rname))
            for t in re.findall(r'Target="([^"]+)"', data.decode("utf-8", "ignore")):
                still.add(t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(owner_dir, t)))
    for t in targets - still:
        parts.pop(t, None)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info in infos:
            if info.filename in parts:
                z.writestr(info, parts[info.filename])
    _warn(f"画像に付いていた編集前の元画像（アート効果・背景の削除などをやり直すためのもの。{count}件）を取り除きました"
          "（背景の削除で消した部分や黒塗り前の画像が入っているため。見た目は変わりません）")
    return count


# ---- 代わりに表示する画像（mc:Fallback）・ズームの縮小画像 ----
# 新しい形式（新しいグラフ・数式・インク等）は、古い Office 向けに、その時点の見た目を描いた画像を
# mc:Fallback に持つ。中の文字をマスクしても画像はマスク前のまま。スライドズーム・セクションズーム・
# サマリーズームは、飛び先のスライドを写した縮小画像を持つ（これもマスク前のまま）。どちらも黒く塗る。

_MC_FALLBACK = re.compile(r"<mc:Fallback\b.*?</mc:Fallback>", re.S)
_ZOOM_BLOCK = re.compile(r'<((?:\w+:)?)graphicData\b[^>]*uri="[^"]*zoom[^"]*"[^>]*>.*?</\1graphicData>', re.S | re.I)
_REL_REF = re.compile(r'\br:(?:embed|id|link|pict)="([^"]+)"')


def _blacken_stale_renderings(path: Path) -> int:
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            parts = {i.filename: z.read(i.filename) for i in z.infolist()}
    except (zipfile.BadZipFile, OSError):
        return 0
    fallback, outside, zoom = set(), set(), set()
    for name, data in parts.items():
        if not name.endswith(".xml") or (b"mc:Fallback" not in data and b"zoom" not in data.lower()):
            continue
        xml = data.decode("utf-8", "ignore")
        rels = _rel_targets_in(parts, name)
        fb_text = "".join(m.group(0) for m in _MC_FALLBACK.finditer(xml))
        rest = _MC_FALLBACK.sub("", xml)
        fallback |= {rels[i] for i in _REL_REF.findall(fb_text) if i in rels}
        outside |= {rels[i] for i in _REL_REF.findall(rest) if i in rels}
        for m in _ZOOM_BLOCK.finditer(xml):
            zoom |= {rels[i] for i in _REL_REF.findall(m.group(0)) if i in rels}
    def is_image(t):
        data = parts.get(t)
        return bool(data) and "/media/" in t and _blacken_image_bytes(data) is not None

    fb_only = {t for t in fallback - outside if is_image(t)}
    zoom = {t for t in zoom if is_image(t)}
    targets = sorted(fb_only | zoom)
    if not targets:
        return 0
    blacked, failed = _blacken_xlsx_images(path, targets)
    if fb_only:
        _warn(f"古い Office で代わりに表示する画像（新しい形式のグラフ・数式等を描いたもの。{len(fb_only)}件）を黒塗りしました"
              "（マスク前の内容が写っているため。新しい Office での表示は変わりません）")
    if zoom:
        _warn(f"ズーム（スライドズーム等）の縮小画像（飛び先のスライドを写したもの。{len(zoom)}件）を黒塗りしました"
              "（マスク前のスライドが写っているため）")
    return blacked


def _warn_ooxml_ink(path: Path) -> int:
    """手書きの書き込み（ペン・インク）は中身が線の座標で、文字として読めない。残ることを知らせる"""
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            names = [n for n in z.namelist() if re.search(r"(?:^|/)ink/ink\d*\.xml$", n, re.I)]
    except (zipfile.BadZipFile, OSError):
        return 0
    if names:
        _warn(f"手書きの書き込み（ペン・インク。{len(names)}件）が残っています。サイン・書き込んだ名前などの中身は"
              "文字として読めないので、検出もマスク後検査もできません。目視で確認し、必要なら元のファイルで消してください")
    return len(names)


# ---- 中身を調べられない部品（ActiveX コントロール・マクロ・種類の分からないバイナリ） ----
# XML でも画像でもない部品は、文字がどの形で入っているか分からず（マクロのソースは圧縮されている等）
# 掃除も検査もかからない。中身を空にして知らせる（埋め込みオブジェクトと同じ扱い）。

_IMAGE_MAGIC = (b"\x89PNG", b"\xff\xd8", b"GIF8", b"BM", b"II*\x00", b"MM\x00*",
                b"\xd7\xcd\xc6\x9a", b"\x01\x00\x09\x00", b"\x02\x00\x09\x00")
_FONT_SUFFIXES = (".odttf", ".fntdata", ".ttf", ".otf", ".ttc")


def _opaque_part_kind(name: str, data: bytes) -> str | None:
    """中身を調べられない部品なら、画面に出す種類の名前を返す（調べられる・扱い済みなら None）"""
    low = name.lower()
    if not data or name.endswith("/") or low.endswith((".xml", ".rels", ".vml")) or name == "[Content_Types].xml":
        return None
    if data.lstrip()[:1] == b"<":
        return None  # XML・SVG・HTML（全パートの掃除にかかる）
    if "/embeddings/" in low or low.startswith("docprops/thumbnail") or _ooxml_import_suffix(name):
        return None  # 埋め込みオブジェクト・プレビュー画像・Word の取り込み部分（altChunk）は別に扱う
    if data.startswith(_IMAGE_MAGIC) or data[40:44] == b" EMF" or (data[:4] == b"RIFF" and data[8:12] == b"WEBP"):
        return None
    if _gunzip_vector(data) is not None:
        return None  # 圧縮した図（.emz・.wmz）。中の文字は別に扱う
    if low.endswith(_FONT_SUFFIXES):
        return None  # 埋め込みフォント（字形のデータ。文書の文字は入らない）
    if low.endswith(_PPTX_AV_SUFFIXES):
        return None  # 動画・音声（別に知らせる）
    if "activex" in low:
        return "ActiveXコントロール"
    if "vbaproject" in low or "vbadata" in low:
        return "マクロ"
    if low.endswith(".wdp") or data[:3] == b"II\xbc":
        return "画像の編集前の元画像（HD Photo）"
    return "種類の分からない部品"


def _empty_opaque_ooxml_parts(path: Path) -> int:
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            infos = z.infolist()
            parts = {i.filename: z.read(i.filename) for i in infos}
    except (zipfile.BadZipFile, OSError):
        return 0
    emptied = []
    for name, data in parts.items():
        kind = _opaque_part_kind(name, data)
        if kind:
            parts[name] = b""
            emptied.append(f"{name}（{kind}）")
    if not emptied:
        return 0
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info in infos:
            z.writestr(info, parts[info.filename])
    _warn("中身を検査・マスクできない部品を空にしました（文字がどの形で入っているか分からず、"
          "残っても見つけられないため。その部分の動作・表示は失われます）: " + "、".join(emptied))
    return len(emptied)


# ---- OOXML 全パートの最終掃除 ----
# 個別の処理（本文・表・コメント・図形・プロパティ等）は場所ごとに書いているため、
# 想定していない場所（リンク先、フィールドコード、名前の定義、入力規則、グラフの
# キャッシュ、未知の拡張パート等）に値が残りうる。最後にZIP内の全XMLパートの
# 文字と属性値に「値そのもの」のルールを適用して、どこに置かれていても消す。
# 書式パターン（電話番号の形等）は使わない。日付・ID・数値に誤って一致して
# ファイルを壊すおそれがあるため。

_OOXML_TEXT_SEGMENT = re.compile(r">([^<]+)<")
_OOXML_ATTR_VALUE = re.compile(r'(\s[\w:.\-]+=)("([^"]*)"|\'([^\']*)\')')


# ---- 全パートの掃除・検査で触れない「構造の値」 ----
# 掃除は値そのものをどこでも消すが、ファイルの骨組み（セル番地・色・寸法・部品の番号・名前空間）まで書き換えると
# 出力が開けなくなる（「A1」「11」「FF0000」と入れただけで起きていた）。骨組みの値は機密ではないので、掃除も検査も見ない。
# 名前・説明のように自由に書ける属性は、数字だけでも必ず見る
_XML_CELL = r"\$?[A-Za-z]{1,3}\$?[0-9]{1,7}"
_XML_STRUCT_VALUE = re.compile(
    r"[+\-]?[0-9]+(?:\.[0-9]+)?%?"                       # 数（寸法・番号・個数）
    r"|[0-9A-Fa-f]{6}|[0-9A-Fa-f]{8}"                      # 色
    r"|r?Id[0-9]+"                                         # 部品の番号
    rf"|{_XML_CELL}(?::{_XML_CELL})?(?: {_XML_CELL}(?::{_XML_CELL})?)*"   # セル番地・範囲
    r"|(?:https?://(?:schemas\.|purl\.|www\.w3\.org)|urn:schemas)\S*"  # 名前空間
    r"|application/[\w.+\-]+|image/[\w.+\-]+"             # 部品の種類
    r"|[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9:.]+(?:Z|[+\-][0-9:]+)?"   # 保存日時（変更履歴・プロパティ）
    r"|true|false|on|off")
_XML_ISO_DATETIME = re.compile(r"\s*[0-9]{4}-[0-9]{2}-[0-9]{2}T[0-9:.]+(?:Z|[+\-][0-9:]+)?\s*")
_XML_FREE_ATTRS = {"name", "descr", "title", "display", "tooltip", "location", "author", "userId", "displayName",
                   "caption", "alt", "text", "string", "label", "prompt", "error", "promptTitle", "errorTitle",
                   "comment", "description", "summary", "uniqueName", "initials", "providerId", "altText",
                   "lastModifiedBy", "creator", "ascii", "hAnsi", "eastAsia", "cs", "typeface", "codeName",
                   "Target", "tgtFrame", "anchor", "docLocation", "address", "ref2"}
# val 属性に自由な文字が入る要素（コンテンツコントロールの名前・タグ、文書変数 等）
_XML_FREE_VAL_TAGS = {"tag", "alias", "docVar", "name", "aliases", "placeholder", "category", "description",
                      "docPartGallery", "dataBinding", "lid", "listItem", "text", "result", "default", "statusText",
                      "helpText", "entryMacro", "exitMacro", "format", "instrText", "pStyle", "rStyle", "tblStyle",
                      "basedOn", "next", "link", "styleLink", "numStyleLink"}
_XML_NUMERIC_TEXT_TAGS = {"v", "i1", "i2", "i4", "i8", "int", "uint", "ui1", "ui2", "ui4", "ui8", "r4", "r8", "bool",
                          "Pages", "Words", "Characters", "Lines", "Paragraphs", "TotalTime", "CharactersWithSpaces",
                          "Slides", "Notes", "HiddenSlides", "MMClips", "DocSecurity", "AppVersion", "revision",
                          "ScaleCrop", "LinksUpToDate", "SharedDoc", "HyperlinksChanged", "idx", "ptCount",
                          "formatCode", "xdr:col", "col", "colOff", "row", "rowOff", "x", "y"}
_XML_FORMULA_TAGS = {"f", "formula", "formula1", "formula2", "definedName", "oddHeader_", "sqref"}
# 数式の中のセル番地・数（引用符の外）。「B2」「100」と入れても数式を壊さない
_FORMULA_QUOTED = re.compile(r'"(?:[^"]|"")*"|\'(?:[^\']|\'\')*\'')
_FORMULA_TOKEN = re.compile(rf"(?<![A-Za-z0-9_.\u3040-\u9fff]){_XML_CELL}(?![A-Za-z0-9_(\u3040-\u9fff])"
                            r"|(?<![A-Za-z0-9_.\u3040-\u9fff\-])[0-9]+(?:\.[0-9]+)?(?![A-Za-z0-9_\u3040-\u9fff\-])")


def _xml_local(name: str) -> str:
    return name.rsplit(":", 1)[-1]


def _xml_attr_is_structural(tag: str, attr: str, value: str) -> bool:
    """属性の値が骨組み（機密の入らない決まった形）か。tag・attr は接頭辞つきの名前"""
    if attr == "xmlns" or attr.startswith("xmlns:") or attr.startswith("xml:") or attr.startswith("mc:"):
        return True
    a = _xml_local(attr)
    if a in _XML_FREE_ATTRS or (a == "val" and _xml_local(tag) in _XML_FREE_VAL_TAGS):
        return False
    return bool(_XML_STRUCT_VALUE.fullmatch(value))


def _xml_text_is_structural(tag: str, value: str) -> bool:
    """要素の文字が骨組みか（数値のセルの中身・共有文字列の番号・個数のプロパティ）"""
    if _XML_ISO_DATETIME.fullmatch(value):
        return True  # 作成日時・更新日時（「12」と入れてプロパティの日時を壊さない）
    return _xml_local(tag) in _XML_NUMERIC_TEXT_TAGS and bool(re.fullmatch(r"\s*[+\-]?[0-9]+(?:\.[0-9]+)?(?:[eE][+\-]?[0-9]+)?\s*", value))


def _formula_free_parts(formula: str) -> list[tuple[str, bool]]:
    """数式を (文字, 触れてよいか) に分ける。引用符の中（文字列・シート名）は触れてよい。外のセル番地・数は触れない"""
    out, pos = [], 0
    for q in _FORMULA_QUOTED.finditer(formula):
        for chunk, lo in ((formula[pos:q.start()], pos),):
            last = 0
            for t in _FORMULA_TOKEN.finditer(chunk):
                out.append((chunk[last:t.start()], True))
                out.append((t.group(0), False))
                last = t.end()
            out.append((chunk[last:], True))
        out.append((q.group(0), True))
        pos = q.end()
    chunk, last = formula[pos:], 0
    for t in _FORMULA_TOKEN.finditer(chunk):
        out.append((chunk[last:t.start()], True))
        out.append((t.group(0), False))
        last = t.end()
    out.append((chunk[last:], True))
    return [(c, ok) for c, ok in out if c]


def apply_rules_formula(formula: str, rules: list) -> tuple[str, int]:
    """数式にルールを当てる。引用符の外のセル番地・数には触れない（「B2」と入れて =B2+B3 を壊さない）"""
    new, n = "", 0
    for chunk, ok in _formula_free_parts(formula):
        if ok:
            chunk, k = apply_rules(chunk, rules)
            n += k
        new += chunk
    return new, n


def _xml_tag_before(xml: str, pos: int) -> str:
    """pos の直前にあるタグの名前（閉じタグなら空）"""
    lt = xml.rfind("<", 0, pos)
    m = re.match(r"<([\w:.\-]+)", xml[lt:lt + 80]) if lt >= 0 else None
    return m.group(1) if m else ""


def _is_ooxml_text_part(name: str) -> bool:
    return name.lower().endswith((".xml", ".rels", ".vml"))


# Wordの「別形式の取り込み」（altChunk）。HTML・テキストをそのまま文書の一部として持ち、
# 開くと本文として表示される。XMLではないので全パートの掃除・検査にかからず残っていた
_OOXML_IMPORT_TEXT = (".html", ".htm", ".xhtml", ".txt", ".csv")
# RTF・MHT は文字の書き方（\'82\'a0、quoted-printable 等）が多様で検査しきれないので取り除く
_OOXML_IMPORT_OPAQUE = {".rtf": b"{\\rtf1 }", ".mht": b"", ".mhtml": b""}


def _ooxml_import_suffix(name: str) -> str:
    low = name.lower()
    if "/" not in low or low.startswith(("docprops/", "customxml/")):
        return ""
    suf = "." + low.rsplit(".", 1)[-1] if "." in low.rsplit("/", 1)[-1] else ""
    return suf if suf in _OOXML_IMPORT_TEXT or suf in _OOXML_IMPORT_OPAQUE else ""


def _mask_ooxml_import_part(name: str, data: bytes, rules: list[MaskRule]) -> tuple[bytes, int]:
    suf = _ooxml_import_suffix(name)
    if suf in _OOXML_IMPORT_OPAQUE:
        if data.strip() and data != _OOXML_IMPORT_OPAQUE[suf]:
            _warn(f"文書に取り込まれた {suf[1:].upper()} の部分（{name}）は中身を検査・マスクできないため、"
                  "取り除きました（その部分の本文は出力に出ません）")
            return _OOXML_IMPORT_OPAQUE[suf], 1
        return data, 0
    try:
        text, enc, bom = _read_text_bytes(data)
    except UnsupportedFormatError:
        _warn(f"文書に取り込まれた部分（{name}）の文字を読めないため、取り除きました")
        return b"", 1
    md = ".html" if suf in (".html", ".htm", ".xhtml") else ""
    text = _unescape_text_for(text, md)
    new, n = apply_rules(text, rules)
    if md:
        new, k = _apply_markup_rules(new, rules)
        n += k
    return (_encode_text_like(new, enc, bom), n) if n else (data, 0)


def _ooxml_import_text_for_audit(name: str, data: bytes) -> str:
    import html as _html
    try:
        text, _, _ = _read_text_bytes(data)
    except UnsupportedFormatError:
        return data.decode("utf-8", "ignore")
    if _ooxml_import_suffix(name) in (".html", ".htm", ".xhtml"):
        text = _html.unescape(_unescape_text_for(text, ".html"))
        text += "\n" + re.sub(r"\s+", "", _TAG.sub("", text))
    return text


def _sweep_xml_text(xml: str, rules: list[MaskRule]) -> tuple[str, int]:
    """XML文字列の文字（タグの間）と属性値にルールを適用する。タグ名・属性名には触れない"""
    import html
    from xml.sax.saxutils import escape
    total = 0

    def text_repl(m):
        nonlocal total
        raw = m.group(1)
        tag = _xml_tag_before(xml, m.start() + 1)
        plain = html.unescape(raw)
        if _xml_text_is_structural(tag, plain):
            return m.group(0)   # 数値のセルの中身・共有文字列の番号（「11」と入れても壊さない）
        if _xml_local(tag) in _XML_FORMULA_TAGS:
            new, n = apply_rules_formula(plain, rules)  # 数式: 引用符の外のセル番地・数には触れない
        elif _xml_local(tag) in _HF_TAGS:
            new, n = _mask_hf_text(plain, rules)        # 印刷ヘッダー/フッター: 文字の & は && と入っている
        else:
            new, n = apply_rules(plain, rules)
        if not n:
            return m.group(0)
        total += n
        return ">" + escape(new) + "<"

    cur_tag = [""]

    def attr_repl(m):
        nonlocal total
        quote = m.group(2)[0]
        raw = m.group(3) if m.group(3) is not None else m.group(4)
        plain = html.unescape(raw)
        attr = m.group(1).strip()[:-1]
        if _xml_attr_is_structural(cur_tag[0], attr, plain):
            return m.group(0)   # セル番地・色・寸法・部品の番号・名前空間
        new, n = apply_rules(plain, rules)
        if not n:
            return m.group(0)
        # 決まった語を入れる属性（w:val="auto" t="s"）: 英数字だけの1語は、語の全体が値のときだけ書き換える
        # （「a」と入れて auto の a を消すと開けなくなる）。自由に書ける属性はいつでも書き換える
        a = _xml_local(attr)
        free = a in _XML_FREE_ATTRS or (a == "val" and _xml_local(cur_tag[0]) in _XML_FREE_VAL_TAGS)
        if not free and re.fullmatch(r"[A-Za-z0-9_]+", plain) and (len(plain) < 3 or re.search(r"[A-Za-z0-9]", new)):
            return m.group(0)
        total += n
        return m.group(1) + quote + escape(new, {'"': "&quot;", "'": "&apos;"}) + quote

    # 属性はタグの中だけを対象にする（文字の中の「x="..."」に誤って反応しない）
    def tag_repl(m):
        t = re.match(r"<([\w:.\-]+)", m.group(0))
        cur_tag[0] = t.group(1) if t else ""
        return _OOXML_ATTR_VALUE.sub(attr_repl, m.group(0))

    xml = re.sub(r"<[^<>!?][^<>]*>", tag_repl, xml)
    xml = _OOXML_TEXT_SEGMENT.sub(text_repl, xml)
    return xml, total


# ---- 文書に貼った写真の埋め込み情報 ----
# スマホ・デジカメの写真を文書に貼ると、JPEG の EXIF（撮影者・説明・著作権・GPS）、XMP、コメントが
# そのまま入る。画素は描き直さず（画質を落とさない）、情報の部分だけを切り取る。
# 色の情報（JFIF・ICC・Adobe）は残し、向きは向きだけの最小の EXIF に入れ直す（縦写真が横倒しにならない）。
_PNG_META_CHUNKS = {b"tEXt", b"zTXt", b"iTXt", b"eXIf", b"tIME"}
# 残す塊（画素・色・透明・解像度・アニメーション）。ほかは捨てる: 名前の付く sPLT・pCAL、編集ソフトの独自の塊
# （Fireworks の mkBS 等は、文字の層を含む編集前の元データを持つ。91周目まで残っていた）
_PNG_KEEP_CHUNKS = {b"IHDR", b"PLTE", b"IDAT", b"IEND", b"tRNS", b"cHRM", b"gAMA", b"sBIT", b"sRGB", b"bKGD",
                    b"pHYs", b"hIST", b"cICP", b"mDCv", b"cLLi", b"acTL", b"fcTL", b"fdAT"}
_WEBP_KEEP_CHUNKS = {b"VP8 ", b"VP8L", b"VP8X", b"ALPH", b"ANIM", b"ANMF", b"ICCP"}


# 色の情報（ICC プロファイル）は色を正しく出すために残すが、説明・著作権等の文字の項目
# （desc・cprt・機器名等）に会社名・作成者が入りうる（88周目まで残っていた）。
# 色の計算に使う項目はそのままにし、文字の項目と、どの項目にも属さない隙間の中身を 0 で埋める（長さは変えない）
_ICC_TEXT_TYPES = (b"desc", b"text", b"mluc")


def _scrub_icc(icc: bytes) -> bytes:
    if len(icc) < 132:
        return bytes(len(icc))
    out = bytearray(icc)
    n = len(icc)
    count = int.from_bytes(icc[128:132], "big")
    if 132 + 12 * count > n:
        return bytes(n)
    used = bytearray(n)  # 1 = 色の計算に使う部分（残す）
    used[:132 + 12 * count] = b"\x01" * (132 + 12 * count)
    for k in range(count):
        e = 132 + 12 * k
        off = int.from_bytes(icc[e + 4:e + 8], "big")
        size = int.from_bytes(icc[e + 8:e + 12], "big")
        if off >= n or size <= 0:
            continue
        end = min(n, off + size)
        typ = icc[off:off + 4]
        used[off:end] = b"\x01" * (end - off)
        if typ in _ICC_TEXT_TYPES:
            body = off + 8
            if typ == b"mluc" and end - off >= 16:
                recs = int.from_bytes(icc[off + 8:off + 12], "big")
                rsize = int.from_bytes(icc[off + 12:off + 16], "big") or 12
                for r in range(recs):
                    rp = off + 16 + r * rsize
                    if rp + 12 > end:
                        break
                    ln = int.from_bytes(icc[rp + 4:rp + 8], "big")
                    so = off + int.from_bytes(icc[rp + 8:rp + 12], "big")
                    out[so:min(end, so + ln)] = bytes(max(0, min(end, so + ln) - so))
            elif typ == b"desc" and end - off >= 12:
                # ASCII（数＋文字）・Unicode（言語・数＋文字）・Macintosh 用（固定長）の順。数は残し、文字だけ 0 にする
                asc = int.from_bytes(icc[off + 8:off + 12], "big")
                a0 = off + 12
                out[a0:min(end, a0 + asc)] = bytes(max(0, min(end, a0 + asc) - a0))
                u = a0 + asc
                if u + 8 <= end:
                    uc = int.from_bytes(icc[u + 4:u + 8], "big")
                    out[u + 8:min(end, u + 8 + 2 * uc)] = bytes(max(0, min(end, u + 8 + 2 * uc) - (u + 8)))
                    sc = u + 8 + 2 * uc
                    if sc + 3 < end:
                        out[sc + 3:end] = bytes(end - (sc + 3))
            else:
                out[body:end] = bytes(max(0, end - body))
    for i in range(132, n):  # どの項目にも属さない隙間・末尾（中身は読まれないが、文字が入りうる）
        if not used[i]:
            out[i] = 0
    return bytes(out)


def _strip_jpeg_metadata(data: bytes) -> bytes | None:
    """JPEG の情報部分を取り除いたものを返す。変わらなければそのまま、読めなければ None"""
    import io
    from PIL import Image
    if not data.startswith(b"\xff\xd8"):
        return None
    out = bytearray(b"\xff\xd8")
    orientation = None
    try:
        exif = Image.open(io.BytesIO(data)).getexif()
        orientation = exif.get(0x0112)
    except Exception:  # noqa: BLE001
        pass
    if orientation and orientation != 1:
        ex = Image.Exif()
        ex[0x0112] = orientation
        payload = ex.tobytes()
        if not payload.startswith(b"Exif"):
            payload = b"Exif\x00\x00" + payload
        out += b"\xff\xe1" + (len(payload) + 2).to_bytes(2, "big") + payload
    pos, n = 2, len(data)
    icc_segs = _jpeg_icc_segments(data)
    icc_clean = _scrub_icc(b"".join(data[a:b] for a, b in icc_segs)) if icc_segs else b""
    icc_at = {a: (b, sum(y - x for x, y in icc_segs[:k])) for k, (a, b) in enumerate(icc_segs)}
    while pos + 2 <= n:
        if data[pos] != 0xFF:
            return None
        marker = data[pos + 1]
        if marker == 0xFF:  # 詰め物
            pos += 1
            continue
        if marker == 0xD9:  # 画像の終わり。後ろの余分なデータ（別の画像・情報）は捨てる
            out += b"\xff\xd9"
            return bytes(out)
        if 0xD0 <= marker <= 0xD7 or marker == 0x01:
            out += data[pos:pos + 2]
            pos += 2
            continue
        if pos + 4 > n:
            return None
        length = int.from_bytes(data[pos + 2:pos + 4], "big")
        seg = data[pos:pos + 2 + length]
        body = data[pos + 4:pos + 2 + length]
        keep = True
        if marker == 0xFE or (0xE1 <= marker <= 0xEF and marker not in (0xE2, 0xEE)):
            keep = False  # コメント・EXIF・XMP・その他のアプリ情報
        elif marker == 0xE2 and not body.startswith(b"ICC_PROFILE\x00"):
            keep = False  # APP2 のうち色の情報（ICC）以外（MPF の別画像の一覧等）
        if keep and marker == 0xE2 and pos + 18 in icc_at:  # 色の情報。文字の項目を消したものに差し替える
            b_end, done = icc_at[pos + 18]
            seg = data[pos:pos + 18] + icc_clean[done:done + (b_end - pos - 18)]
        if keep:
            out += seg
        pos += 2 + length
        if marker == 0xDA:  # 画像データ。次の区切りまでそのまま写す
            start = pos
            while pos + 1 < n:
                if data[pos] == 0xFF and data[pos + 1] not in (0x00,) and not (0xD0 <= data[pos + 1] <= 0xD7):
                    break
                pos += 1
            out += data[start:pos]
    return None


def _jpeg_icc_segments(data: bytes) -> list[tuple[int, int]]:
    """JPEG の色の情報（APP2 ICC_PROFILE。長いと複数の区切りに分かれる）の中身の範囲を、並び順に返す"""
    segs, pos, n = [], 2, len(data)
    while pos + 4 <= n and data[pos] == 0xFF:
        marker = data[pos + 1]
        if marker == 0xFF:
            pos += 1
            continue
        if marker in (0xD9, 0xDA) or 0xD0 <= marker <= 0xD7 or marker == 0x01:
            break
        length = int.from_bytes(data[pos + 2:pos + 4], "big")
        if marker == 0xE2 and data[pos + 4:pos + 16] == b"ICC_PROFILE\x00":
            segs.append((data[pos + 16], pos + 18, pos + 2 + length))
        pos += 2 + length
    return [(a, b) for _, a, b in sorted(segs, key=lambda t: t[0])]


def _strip_png_metadata(data: bytes) -> bytes | None:
    if not data.startswith(b"\x89PNG\r\n\x1a\n"):
        return None
    out = bytearray(data[:8])
    pos = 8
    while pos + 12 <= len(data):
        length = int.from_bytes(data[pos:pos + 4], "big")
        kind = data[pos + 4:pos + 8]
        if kind == b"iCCP":  # 色の情報。名前（作成者が付けることがある）と文字の項目を消す
            import zlib
            body = data[pos + 8:pos + 8 + length]
            try:
                icc = zlib.decompress(body[body.index(b"\x00") + 2:])
                body = b"ICC\x00\x00" + zlib.compress(_scrub_icc(icc))
                out += len(body).to_bytes(4, "big") + b"iCCP" + body + zlib.crc32(b"iCCP" + body).to_bytes(4, "big")
            except Exception:  # noqa: BLE001
                pass  # 読めない色の情報は捨てる
        elif kind in _PNG_KEEP_CHUNKS:
            out += data[pos:pos + 12 + length]
        pos += 12 + length
        if kind == b"IEND":
            return bytes(out)  # 後ろの余分なデータは捨てる
    return None


def _strip_image_metadata(data: bytes) -> bytes | None:
    """埋め込み情報を取り除いた画像を返す（JPEG/PNG/TIFF/GIF/WebP）。変わらない・対象外なら None"""
    if data[:2] == b"\xff\xd8":
        new = _strip_jpeg_metadata(data)
    elif data[:4] in (b"II*\x00", b"MM\x00*"):
        new = _strip_tiff_metadata(data)
    elif data[:4] == b"GIF8":
        new = _strip_gif_metadata(data)
    elif data[:4] == b"RIFF" and data[8:12] == b"WEBP":
        new = _strip_webp_metadata(data)
    else:
        new = _strip_png_metadata(data)
    return new if new is not None and new != data else None


def _strip_tiff_metadata(data: bytes) -> bytes | None:
    """TIFF を画素だけで作り直す（作成者・説明・文書名・EXIF 等のタグを捨てる）。
    2ページ目以降は文書に表示されないので捨てる（隠れたページになるため）"""
    import io
    from PIL import Image
    try:
        im = Image.open(io.BytesIO(data))
        frames = getattr(im, "n_frames", 1)
        im.seek(0)
        im.load()
        comp = im.info.get("compression") or "raw"
        mode = im.mode if im.mode in ("1", "L", "RGB", "RGBA", "CMYK") else "RGB"
        work = im.convert(mode) if im.mode != mode else im
        clean = Image.frombytes(work.mode, work.size, work.tobytes())
        buf = io.BytesIO()
        try:
            clean.save(buf, "TIFF", compression=comp, dpi=im.info.get("dpi") or (96, 96))
        except Exception:  # noqa: BLE001
            buf = io.BytesIO()
            clean.save(buf, "TIFF", compression="tiff_lzw")
    except Exception:  # noqa: BLE001
        return None
    if frames > 1:
        _warn(f"文書に貼った TIFF 画像の2ページ目以降（{frames - 1}ページ。文書には1ページ目だけが表示されます）を取り除きました")
    return buf.getvalue()


def _strip_gif_metadata(data: bytes) -> bytes | None:
    """GIF のコメント・アプリの拡張（XMP 等）を捨てる。コマ（アニメーション）は残す"""
    out = bytearray(data[:13])
    if len(data) < 13:
        return None
    flags = data[10]
    pos = 13
    if flags & 0x80:
        pos += 3 * (2 << (flags & 7))
    out = bytearray(data[:pos])
    n = len(data)
    try:
        while pos < n:
            b = data[pos]
            if b == 0x3B:  # 終わり
                out.append(0x3B)
                return bytes(out)
            if b == 0x21:  # 拡張
                label = data[pos + 1]
                q = pos + 2
                while data[q]:
                    q += data[q] + 1
                q += 1
                block = data[pos:q]
                if label in (0xFE, 0x01):  # コメント・文字の拡張（Plain Text。文字そのものを持つ。表示するソフトは少ない）
                    pass
                elif label == 0xFF and not data[pos + 3:pos + 14].startswith((b"NETSCAPE2.0", b"ANIMEXTS1.0")):
                    pass  # XMP 等のアプリの拡張（繰り返しの指定だけ残す）
                else:
                    out += block
                pos = q
            elif b == 0x2C:  # 画像
                q = pos + 10
                lflags = data[pos + 9]
                if lflags & 0x80:
                    q += 3 * (2 << (lflags & 7))
                q += 1  # LZW の最小符号長
                while data[q]:
                    q += data[q] + 1
                q += 1
                out += data[pos:q]
                pos = q
            else:
                return None
    except IndexError:
        return None
    return None


def _strip_webp_metadata(data: bytes) -> bytes | None:
    """WebP の EXIF・XMP の塊を捨てる（画素はそのまま）"""
    chunks, pos, n = [], 12, len(data)
    while pos + 8 <= n:
        tag = data[pos:pos + 4]
        size = int.from_bytes(data[pos + 4:pos + 8], "little")
        body = data[pos + 8:pos + 8 + size]
        if len(body) < size:
            return None
        chunks.append([tag, bytearray(body)])
        pos += 8 + size + (size & 1)
    kept = [c for c in chunks if c[0] in _WEBP_KEEP_CHUNKS]  # EXIF・XMP・独自の塊は捨てる
    for c in kept:
        if c[0] == b"ICCP":
            c[1] = bytearray(_scrub_icc(bytes(c[1])))  # 色の情報の文字の項目
    for c in kept:
        if c[0] == b"VP8X" and c[1]:
            c[1][0] &= ~0x0C & 0xFF  # EXIF・XMP ありの印を消す
    body = b"WEBP" + b"".join(t + len(b).to_bytes(4, "little") + bytes(b) + (b"\x00" if len(b) & 1 else b"")
                              for t, b in kept)
    return b"RIFF" + len(body).to_bytes(4, "little") + body


# ---- 図（EMF・WMF・SVG）の中の文字 ----
# 図面（CAD）・Visio・Excel の表を「図として貼り付け」ると EMF/WMF になり、表題欄の客先名等が
# 文字の記録として入る（EMF は UTF-16 と Shift_JIS、WMF は Shift_JIS）。埋め込んだ Excel 等の
# 表示用の図も EMF。文字は (位置, バイト数, 文字コード, 文字) の並びにして照合し、一致した文字を
# 同じバイト数の ■ / * で塗る（図の大きさ・記録の長さは変えない）。

def _sjis_chars(data: bytes, start: int, length: int) -> list[tuple[int, int, str, str]]:
    out, i, end = [], start, min(start + length, len(data))
    while i < end:
        b = data[i]
        if (0x81 <= b <= 0x9F or 0xE0 <= b <= 0xFC) and i + 1 < end:
            ch = data[i:i + 2].decode("cp932", "replace")
            out.append((i, 2, "cp932", ch))
            i += 2
        else:
            out.append((i, 1, "cp932", chr(b) if b < 0x80 else data[i:i + 1].decode("cp932", "replace")))
            i += 1
    return out


def _utf16_chars(data: bytes, start: int, nchars: int) -> list[tuple[int, int, str, str]]:
    out = []
    for k in range(nchars):
        a = start + 2 * k
        if a + 2 > len(data):
            break
        out.append((a, 2, "utf-16-le", data[a:a + 2].decode("utf-16-le", "replace")))
    return out


# 字形の番号で書いた文字の記録の数（読めないので照合できない。知らせる）
_EMF_GLYPH_TEXT = [0]


def _emf_text_runs(data: bytes) -> list[list[tuple[int, int, str, str]]]:
    """EMF の文字の記録（EXTTEXTOUT W/A・POLYTEXTOUT・SMALLTEXTOUT・EMF+ の DrawString 等）の文字"""
    import struct
    runs, pos, n = [], 0, len(data)
    while pos + 8 <= n:
        typ, size = struct.unpack_from("<II", data, pos)
        if size < 8 or pos + size > n:
            break
        try:
            if typ in (83, 84):  # EMR_EXTTEXTOUTA / W
                cnt, off, opts = struct.unpack_from("<III", data, pos + 44)
                if opts & 0x0010:  # ETO_GLYPH_INDEX: 文字でなく字形の番号（読めない）
                    if cnt:
                        _EMF_GLYPH_TEXT[0] += 1
                else:
                    runs.append(_utf16_chars(data, pos + off, cnt) if typ == 84 else _sjis_chars(data, pos + off, cnt))
            elif typ in (96, 97):  # EMR_POLYTEXTOUTA / W
                k = struct.unpack_from("<I", data, pos + 36)[0]
                for j in range(min(k, 4096)):
                    cnt, off = struct.unpack_from("<II", data, pos + 40 + 40 * j + 8)
                    runs.append(_utf16_chars(data, pos + off, cnt) if typ == 97 else _sjis_chars(data, pos + off, cnt))
            elif typ == 108:  # EMR_SMALLTEXTOUT
                cnt, opts = struct.unpack_from("<II", data, pos + 16)
                at = pos + 36 + (0 if opts & 0x100 else 16)
                runs.append(_sjis_chars(data, at, cnt) if opts & 0x200 else _utf16_chars(data, at, cnt))
            elif typ == 70 and data[pos + 12:pos + 16] == b"EMF+":  # EMF+ の記録が入ったコメント
                q, qend = pos + 16, pos + size
                while q + 12 <= qend:
                    ptype, _flags, psize, dsize = struct.unpack_from("<HHII", data, q)
                    if psize < 12 or q + psize > qend:
                        break
                    d = q + 12
                    if ptype == 0x401C:  # DrawString
                        cnt = struct.unpack_from("<I", data, d + 8)[0]
                        runs.append(_utf16_chars(data, d + 28, cnt))
                    elif ptype == 0x4036:  # DrawDriverString（文字の番号でなく文字のとき）
                        opts, _m, cnt = struct.unpack_from("<III", data, d + 4)
                        if opts & 0x1:
                            runs.append(_utf16_chars(data, d + 16, cnt))
                        elif cnt:
                            _EMF_GLYPH_TEXT[0] += 1
                    q += psize
        except struct.error:
            pass
        if typ == 14:  # EMR_EOF
            break
        pos += size
    return [r for r in runs if r]


def _wmf_text_runs(data: bytes) -> list[list[tuple[int, int, str, str]]]:
    """WMF の文字の記録（TEXTOUT・EXTTEXTOUT。Shift_JIS）の文字"""
    import struct
    pos = 22 if data[:4] == b"\xd7\xcd\xc6\x9a" else 0
    try:
        pos += 2 * struct.unpack_from("<H", data, pos + 2)[0]  # 見出し（ふつう 9 語）
    except struct.error:
        return []
    runs, n = [], len(data)
    while pos + 6 <= n:
        size, fn = struct.unpack_from("<IH", data, pos)
        if size < 3 or pos + 2 * size > n:
            break
        try:
            if fn == 0x0521:  # META_TEXTOUT
                cnt = struct.unpack_from("<H", data, pos + 6)[0]
                runs.append(_sjis_chars(data, pos + 8, cnt))
            elif fn == 0x0A32:  # META_EXTTEXTOUT
                cnt, opts = struct.unpack_from("<HH", data, pos + 10)
                runs.append(_sjis_chars(data, pos + 14 + (8 if opts & 0x0006 else 0), cnt))
        except struct.error:
            pass
        if fn == 0:
            break
        pos += 2 * size
    return [r for r in runs if r]


def _gunzip_vector(data: bytes) -> bytes | None:
    """圧縮した図（.emz・.wmz。古い Office・Excel から貼った図）なら、戻した EMF/WMF を返す"""
    if data[:2] != b"\x1f\x8b":
        return None
    import zlib
    try:
        d = zlib.decompressobj(16 + zlib.MAX_WBITS)
        plain = d.decompress(data, 256 * 1024 * 1024)
    except (zlib.error, OSError, EOFError):
        return None
    return plain if _vector_kind(plain) else None


def _vector_text_runs(data: bytes):
    kind = _vector_kind(data)
    if kind == "EMF":
        return _emf_text_runs(data)
    if kind == "WMF":
        return _wmf_text_runs(data)
    return None


def _vector_text(data: bytes) -> str | None:
    """図の文字（検査用）。記録ごとの文字と、記録をつないだ文字（1文字ずつの書き出し）"""
    runs = _vector_text_runs(data)
    if runs is None:
        return None
    texts = ["".join(c[3] for c in r) for r in runs]
    return "\n".join(texts) + "\n" + "".join(texts) + "\n" + _vector_raw_text(data)


def _vector_raw_text(data: bytes) -> str:
    """図の全体を文字として読んだもの（文字の記録以外＝知らない記録・コメントに入った文字も見る）"""
    return "\n".join([data.decode("utf-16-le", "ignore"), data[1:].decode("utf-16-le", "ignore"),
                      data.decode("cp932", "ignore")])


def _mask_vector_text(data: bytes, rules: list[MaskRule]) -> tuple[bytes, int]:
    """図（EMF・WMF）の文字のうち値に一致したものを、同じバイト数の ■ / * で塗る"""
    runs = _vector_text_runs(data)
    if not runs:
        return data, 0
    targets, total = set(), 0

    def mark(chars, rule_list):
        nonlocal total
        text = "".join(c[3] for c in chars)
        for rule in rule_list:
            for m in rule.pattern.finditer(text):
                if m.end() > m.start():
                    targets.update(chars[k][:3] for k in range(m.start(), m.end()))
                    total += 1

    for r in runs:  # 記録ごとに全ルール
        mark(r, rules)
    joined = [c for r in runs for c in r]  # 記録をまたぐもの（1文字ずつの書き出し）は値そのもののルールだけ
    mark(joined, [r for r in rules if r.literal])
    if not targets:
        return data, 0
    out = bytearray(data)
    for off, nb, enc in targets:
        if enc == "utf-16-le":
            out[off:off + 2] = "■".encode("utf-16-le")
        elif nb == 2:
            out[off:off + 2] = "■".encode("cp932")
        else:
            out[off] = ord("*")
    return bytes(out), total


def _mask_svg_text(data: bytes, rules: list[MaskRule]) -> tuple[bytes, int]:
    """SVG（XML）の文字・属性（title・aria-label 等）と、タグで分かれた文字を置き換える"""
    try:
        text = data.decode("utf-8")
    except UnicodeDecodeError:
        return data, 0
    new, n = apply_rules(text, rules)
    new, n2 = _apply_markup_rules(new, rules)
    # 文字参照（&#37428;）・URL の %XX・Base64（data: の埋め込み）・\u 等で書いた値も（93周目まで残っていた）
    new, n3 = _sweep_xml_text(new, rules)
    new, n4 = _mask_pct_encoded(new, rules)
    new, n5 = _mask_xml_encoded_words(new, rules)
    # 作ったソフトが書く保存場所（inkscape:export-filename="C:\Users\<ユーザー名>\…" 等）。値に関係なく取り除く
    new, n6 = _WIN_DIRS.subn("", new)
    _SVG_PATHS_STRIPPED[0] += n6
    n += n2 + n3 + n4 + n5
    return (new.encode("utf-8"), n) if n or n6 else (data, 0)


_SVG_PATHS_STRIPPED = [0]


def _blank_emf_description(data: bytes) -> bytes:
    """EMF の見出しの説明（作ったソフトの名前と元のファイル名。CAD 等は C:\\Users\\<ユーザー名>\\… の
    フルパスを書く）を 0 で埋める。表示には使われない。値に関係なく消す（94周目まで残っていた）"""
    if len(data) < 88 or data[40:44] != b" EMF":
        return data
    n = int.from_bytes(data[60:64], "little")
    off = int.from_bytes(data[64:68], "little")
    if not n or off < 88 or off + 2 * n > len(data) or not any(data[off:off + 2 * n]):
        return data
    return data[:off] + bytes(2 * n) + data[off + 2 * n:]


def _mask_ooxml_vector_images(path: Path, rules: list[MaskRule]) -> int:
    """文書に貼った図（EMF・WMF・SVG）の中の文字をマスクする"""
    import zipfile
    if not rules:
        return 0
    changed, total, vec_parts, blacked = {}, 0, 0, 0
    _EMF_GLYPH_TEXT[0] = 0
    _SVG_PATHS_STRIPPED[0] = 0
    glyph_parts = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            low = name.lower()
            if name.endswith("/") or low.endswith((".xml", ".rels")):
                continue
            data = z.read(name)
            if low.endswith(".svg") or _looks_like_svg(data):
                new, n = _mask_svg_text(data, rules)
                if new != data and not n:  # 保存場所だけを取り除いた
                    changed[name] = new
            elif _gunzip_vector(data) is not None:  # 圧縮した図（.emz・.wmz）
                import gzip
                plain = _gunzip_vector(data)
                before = _EMF_GLYPH_TEXT[0]
                desc_blank = _blank_emf_description(plain)
                new, n = _mask_vector_text(desc_blank, rules)
                glyph_parts += 1 if _EMF_GLYPH_TEXT[0] > before else 0
                raw = _vector_raw_text(new)
                if any(r.pattern.search(raw) for r in rules if r.literal):
                    black = _black_emf(new) if _vector_kind(new) == "EMF" else _black_wmf(new)
                    if black:
                        new, n = black, n + 1
                        blacked += 1
                vec_parts += 1 if n else 0
                new = gzip.compress(new) if n or desc_blank != plain else data
                if desc_blank != plain and not n:
                    changed[name] = new  # 見出しの説明だけを消した
            elif _vector_kind(data):
                before = _EMF_GLYPH_TEXT[0]
                desc_blank = _blank_emf_description(data)
                new, n = _mask_vector_text(desc_blank, rules)
                glyph_parts += 1 if _EMF_GLYPH_TEXT[0] > before else 0
                vec_parts += 1 if n else 0
                if desc_blank != data and not n:
                    changed[name] = new  # 見出しの説明だけを消した
                raw = _vector_raw_text(new)
                if any(r.pattern.search(raw) for r in rules if r.literal):
                    # 文字の記録以外のところに値がある（知らない形の記録）。図ごと黒塗りにする
                    black = _black_emf(new) if _vector_kind(new) == "EMF" else _black_wmf(new)
                    if black:
                        new, n = black, n + 1
                        blacked += 1
            else:
                continue
            if n:
                changed[name] = new
                total += n
    if changed:
        with zipfile.ZipFile(path) as z:
            items = [(info, changed.get(info.filename) or z.read(info.filename)) for info in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in items:
                z.writestr(info, data)
    if vec_parts:
        _warn(f"貼り付けた図（EMF・WMF。図面・Visio・図として貼った表 等。{vec_parts}件）の中の文字を、"
              "一致した文字だけ ■ で塗りつぶしました（図の中の文字は長さを変えられないため。図の見た目を確認してください）")
    if _SVG_PATHS_STRIPPED[0]:
        _warn(f"貼り付けた図（SVG）に、作ったソフトが書いた保存場所（フォルダーの場所。ユーザー名が入る）があったので、"
              f"フォルダー部分を取り除きました（{_SVG_PATHS_STRIPPED[0]}か所）")
    if glyph_parts:
        _warn(f"貼り付けた図（EMF。{glyph_parts}件）に、文字ではなく字形の番号で書かれた文字があります。読めないので、"
              "検出もマスク後検査もできません。図を目視で確認し、値があれば図を差し替えてください")
    if blacked:
        _warn(f"貼り付けた図（EMF・WMF。{blacked}件）の、文字として読めない所に値があったため、図全体を黒塗りにしました")
    return total


# ---- 動画・音声の埋め込み情報（102周目） ----
# 曲名・作成者・コメント等のタグ（MP3 の ID3、WAV の LIST/INFO 等、MP4/MOV の udta/meta）は再生画面に
# 出ないが文字のまま入る。映像・話し声はマスクできない（知らせる）が、タグは取り除ける
_WAV_DROP_CHUNKS = {b"LIST", b"id3 ", b"ID3 ", b"bext", b"iXML", b"_PMX", b"cart", b"DISP", b"axml"}
_MP4_CONTAINERS = {b"moov", b"trak", b"mdia", b"minf", b"stbl", b"edts", b"dinf", b"moof", b"traf"}
_MP4_META_ATOMS = {b"udta", b"meta", b"XMP_", b"uuid"}


def _is_av_data(data: bytes) -> str | None:
    if data[:3] == b"ID3" or (len(data) > 1 and data[0] == 0xFF and data[1] & 0xE0 == 0xE0):
        return "mp3"
    if data[:4] == b"RIFF" and data[8:12] in (b"WAVE", b"AVI "):
        return "riff"
    if data[4:8] in (b"ftyp", b"moov", b"mdat", b"free", b"wide", b"skip"):
        return "mp4"
    return None


def _strip_av_metadata(data: bytes) -> bytes | None:
    """動画・音声のタグを取り除いた中身を返す（取り除く物が無い・形式が分からなければ None）"""
    import struct
    kind = _is_av_data(data)
    if kind == "mp3":
        out = data
        while out[:3] == b"ID3" and len(out) >= 10:
            size = ((out[6] & 0x7F) << 21) | ((out[7] & 0x7F) << 14) | ((out[8] & 0x7F) << 7) | (out[9] & 0x7F)
            out = out[10 + size + (10 if out[5] & 0x10 else 0):]
        if out[-128:-125] == b"TAG":
            out = out[:-128]
        pos = out.rfind(b"APETAGEX")
        if pos >= 0 and len(out) - pos <= 64 * 1024:
            start = out.rfind(b"APETAGEX", 0, pos)
            out = out[:start if start >= 0 and pos - start < 64 * 1024 else pos]
        return out if out != data else None
    if kind == "riff":
        pos, chunks, dropped = 12, [], False
        while pos + 8 <= len(data):
            cid, size = data[pos:pos + 4], struct.unpack("<I", data[pos + 4:pos + 8])[0]
            end = min(len(data), pos + 8 + size + (size & 1))
            if cid in _WAV_DROP_CHUNKS and not (cid == b"LIST" and data[pos + 8:pos + 12] in (b"hdrl", b"movi")):
                dropped = True
            else:
                chunks.append(data[pos:end])
            pos = end
        if not dropped:
            return None
        body = data[8:12] + b"".join(chunks)
        return b"RIFF" + struct.pack("<I", len(body)) + body
    if kind == "mp4":
        buf = bytearray(data)

        def walk(start: int, end: int) -> bool:
            changed, pos = False, start
            while pos + 8 <= end:
                size = struct.unpack(">I", buf[pos:pos + 4])[0]
                typ = bytes(buf[pos + 4:pos + 8])
                head = 8
                if size == 1 and pos + 16 <= end:
                    size, head = struct.unpack(">Q", buf[pos + 8:pos + 16])[0], 16
                elif size == 0:
                    size = end - pos
                if size < head or pos + size > end:
                    break
                if typ in _MP4_META_ATOMS:
                    buf[pos + 4:pos + 8] = b"free"  # 大きさを変えない（再生位置の表がずれないように）
                    buf[pos + head:pos + size] = bytes(size - head)
                    changed = True
                elif typ in _MP4_CONTAINERS:
                    changed |= walk(pos + head, pos + size)
                pos += size
            return changed
        return bytes(buf) if walk(0, len(buf)) else None
    return None


def _av_text_hits(data: bytes, literals: list[str]) -> list[str]:
    """動画・音声の中身に、文字として値が入っているか（タグを取り除けない形式も含めて調べる）"""
    texts = [data.decode(enc, "ignore") for enc in ("utf-8", "utf-16-le", "utf-16-be", "cp932")]
    texts.append(data[1:].decode("utf-16-le", "ignore"))
    texts.append(data[1:].decode("utf-16-be", "ignore"))
    return sorted({v for v in literals if v and any(v in t for t in texts)})


def _strip_ooxml_image_metadata(path: Path) -> int:
    import zipfile
    changed, av_changed = {}, []
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            # 拡張子ではなく中身の形で決める（image1.bin・拡張子なし等の名前でも写真として表示され、
            # 撮影者名等の埋め込み情報が残っていた）。埋め込みオブジェクトは別に扱う
            if "/embeddings/" in name.lower() or _is_ooxml_text_part(name):
                continue
            data = z.read(name)
            if data[:2] == b"\xff\xd8" or data[:4] in (b"\x89PNG", b"II*\x00", b"MM\x00*", b"GIF8") \
                    or (data[:4] == b"RIFF" and data[8:12] == b"WEBP"):
                new = _strip_image_metadata(data)
                if new is not None:
                    changed[name] = new
            elif _is_av_data(data):
                new = _strip_av_metadata(data)
                if new is not None:
                    changed[name] = new
                    av_changed.append(name)
    n_av = len(av_changed)
    if av_changed:
        _warn(f"動画・音声の埋め込み情報（曲名・作成者・コメント等のタグ。{n_av}件）を取り除きました")
    if changed:
        with zipfile.ZipFile(path) as z:
            items = [(info, changed.get(info.filename) or z.read(info.filename)) for info in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in items:
                z.writestr(info, data)
    if len(changed) > n_av:
        _warn(f"貼り付けた写真・画像の埋め込み情報（撮影日時・位置情報・撮影者等。{len(changed) - n_av}件）を取り除きました")
    return len(changed)


# ---- JPEG 2000（PDF の JPXDecode の画像） ----
# 画像の箱（box）に XML・uuid（XMP 等）・知的財産の情報・URL を、画素の符号の中にコメント（COM）を持てる。
# 画素・色に要る箱だけを残し、符号の中のコメントを除く（92周目まで残り、マスク後検査も見ていなかった）
_JP2_KEEP_BOXES = {b"jP  ", b"ftyp", b"jp2h", b"jp2c", b"jpch", b"jplh", b"rreq", b"dtbl"}


def _strip_j2k_comments(cs: bytes) -> bytes | None:
    """JPEG 2000 の符号（FF4F で始まる）から COM（FF64）を除く。読めなければ None"""
    if cs[:2] != b"\xff\x4f":
        return None
    out = bytearray(b"\xff\x4f")
    pos, n = 2, len(cs)
    # 本体の見出し（SOT まで）
    while pos + 4 <= n and cs[pos:pos + 2] != b"\xff\x90":
        if cs[pos] != 0xFF:
            return None
        seg_len = int.from_bytes(cs[pos + 2:pos + 4], "big")
        if cs[pos + 1] != 0x64:
            out += cs[pos:pos + 2 + seg_len]
        pos += 2 + seg_len
    # タイルごとの見出し（SOT〜SOD）。COM を除いたら、タイルの長さ（Psot）を直す
    while pos + 12 <= n and cs[pos:pos + 2] == b"\xff\x90":
        psot = int.from_bytes(cs[pos + 6:pos + 10], "big")
        end = n - 2 if psot == 0 else pos + psot
        sot = bytearray(cs[pos:pos + 12])
        q = pos + 12
        head = bytearray()
        while q + 2 <= end and cs[q:q + 2] != b"\xff\x93":
            if cs[q] != 0xFF or q + 4 > end:
                return None
            seg_len = int.from_bytes(cs[q + 2:q + 4], "big")
            if cs[q + 1] != 0x64:
                head += cs[q:q + 2 + seg_len]
            q += 2 + seg_len
        body = cs[q:end]
        if psot:
            sot[6:10] = (12 + len(head) + len(body)).to_bytes(4, "big")
        out += sot + head + body
        pos = end
    out += cs[pos:]
    return bytes(out)


def _strip_jp2_metadata(data: bytes) -> bytes | None:
    """JPEG 2000（JP2 の箱の形・符号だけの形）の情報を除いたものを返す。読めなければ None"""
    if data[:2] == b"\xff\x4f":
        return _strip_j2k_comments(data)
    if data[4:8] != b"jP  ":
        return None
    out = bytearray()
    pos, n = 0, len(data)
    while pos + 8 <= n:
        lbox = int.from_bytes(data[pos:pos + 4], "big")
        tbox = data[pos + 4:pos + 8]
        hdr = 8
        if lbox == 1:
            lbox = int.from_bytes(data[pos + 8:pos + 16], "big")
            hdr = 16
        elif lbox == 0:
            lbox = n - pos
        if lbox < hdr or pos + lbox > n:
            return None
        if tbox == b"jp2c":
            cs = _strip_j2k_comments(data[pos + hdr:pos + lbox])
            if cs is None:
                return None
            out += (8 + len(cs)).to_bytes(4, "big") + b"jp2c" + cs
        elif tbox in _JP2_KEEP_BOXES:
            out += data[pos:pos + lbox]
        pos += lbox
    return bytes(out)


# ---- PDF の描画データの中の注釈行（% から行末まで） ----
# 描画には使われず画面にも出ないが、作ったソフトの情報や元の文字を書くことがあり、そのまま残っていた
# （100周目まで。マスク後検査も見ていなかった）。文字列・埋め込み画像の中の % は注釈ではないので飛ばす
_PDF_WS = b" \t\r\n\f\x00"
_PDF_DELIM = b"()<>[]{}/%"


def _pdf_content_comments(data: bytes) -> list[tuple[int, int]]:
    """描画データの注釈行の範囲 [(開始, 終了)]"""
    out, i, n = [], 0, len(data)
    while i < n:
        c = data[i]
        if c == 0x28:  # ( 文字列 )
            depth, i = 1, i + 1
            while i < n and depth:
                if data[i] == 0x5C:
                    i += 2
                    continue
                depth += {0x28: 1, 0x29: -1}.get(data[i], 0)
                i += 1
        elif c == 0x3C and data[i + 1:i + 2] != b"<":  # <16進の文字列>
            j = data.find(b">", i)
            i = n if j < 0 else j + 1
        elif c == 0x25:  # % 注釈
            j = i
            while j < n and data[j] not in (0x0A, 0x0D):
                j += 1
            out.append((i, j))
            i = j
        elif data[i:i + 2] == b"ID" and (i == 0 or data[i - 1] in _PDF_WS) and data[i + 2:i + 3] in (b" ", b"\n", b"\r", b"\t"):
            # 埋め込み画像の中身（BI … ID ＜画素＞ EI）。中身に % が入りうる
            j = i + 3
            while j < n:
                k = data.find(b"EI", j)
                if k < 0:
                    j = n
                    break
                if data[k - 1:k] in (b" ", b"\n", b"\r", b"\t") and (k + 2 >= n or data[k + 2] in _PDF_WS):
                    j = k + 2
                    break
                j = k + 2
            i = j
        else:
            i += 1
    return out


def _decode_pdf_comment(raw: bytes) -> str:
    for enc in ("utf-8", "cp932"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


def _strip_pdf_content_comments(doc) -> int:
    """ページ・フォーム（共通の部品）の描画データから注釈行を取り除く"""
    count = 0
    xrefs = set()
    for page in doc:
        xrefs.update(page.get_contents())
    for xref in range(1, doc.xref_length()):
        try:
            if doc.xref_is_stream(xref) and doc.xref_get_key(xref, "Subtype")[1] == "/Form":
                xrefs.add(xref)
        except Exception:  # noqa: BLE001
            continue
    for xref in xrefs:
        try:
            data = doc.xref_stream(xref)
        except Exception:  # noqa: BLE001
            continue
        if not data or b"%" not in data:
            continue
        spans = _pdf_content_comments(data)
        if not spans:
            continue
        out, last = bytearray(), 0
        for a, b in spans:
            out += data[last:a]
            last = b
        out += data[last:]
        doc.update_stream(xref, bytes(out))
        count += len(spans)
    return count


def _strip_pdf_image_metadata(path: Path) -> int:
    """PDFに貼った JPEG（DCTDecode のまま入る）の埋め込み情報を取り除く"""
    import fitz
    doc = fitz.open(str(path))
    count = 0
    for xref in range(1, doc.xref_length()):
        try:
            if not doc.xref_is_stream(xref) or "DCTDecode" not in doc.xref_get_key(xref, "Filter")[1]:
                continue
            raw = doc.xref_stream_raw(xref)
        except Exception:  # noqa: BLE001
            continue
        new = _strip_jpeg_metadata(raw)
        if new is not None and new != raw:
            filt = doc.xref_get_key(xref, "Filter")[1]
            doc.update_stream(xref, new, compress=False)
            doc.xref_set_key(xref, "Filter", filt)
            count += 1
    for xref in range(1, doc.xref_length()):  # JPEG 2000 の画像
        try:
            if not doc.xref_is_stream(xref) or "JPXDecode" not in doc.xref_get_key(xref, "Filter")[1]:
                continue
            raw = doc.xref_stream_raw(xref)
        except Exception:  # noqa: BLE001
            continue
        new = _strip_jp2_metadata(raw)
        if new is not None and new != raw:
            filt = doc.xref_get_key(xref, "Filter")[1]
            doc.update_stream(xref, new, compress=False)
            doc.xref_set_key(xref, "Filter", filt)
            count += 1
    # 色の情報（ICCBased の色空間。画像を貼ると PDF の別のデータとして入る）の文字の項目
    for xref in range(1, doc.xref_length()):
        try:
            if not doc.xref_is_stream(xref) or doc.xref_get_key(xref, "N")[0] == "null":
                continue
            data = doc.xref_stream(xref)
        except Exception:  # noqa: BLE001
            continue
        if data and data[36:40] == b"acsp":
            clean = _scrub_icc(data)
            if clean != data:
                doc.update_stream(xref, clean)
                count += 1
    if count:
        tmp = path.with_suffix(".img.pdf")
        doc.save(str(tmp), garbage=3, deflate=True)
        doc.close()
        tmp.replace(path)
        _warn(f"貼り付けた写真の埋め込み情報（撮影日時・位置情報・撮影者等。{count}件）を取り除きました")
    else:
        doc.close()
    return count


# Office が自動で書き込む「手元のフォルダーの場所」。Excel は保存した場所を absPath に、
# Word はテンプレートの場所を、どの形式も別ファイルへのリンク先をフルパスで持つ
# （C:\\Users\\<Windowsのユーザー名>\\Documents\\<客先名>様\\…）。画面に出ず、入力した値とも
# 関係なく利用者名・フォルダー構成が漏れるため、値に関係なく取り除く。
_ABS_PATH_BLOCK = re.compile(
    r"<mc:AlternateContent\b[^>]*>(?:(?!</mc:AlternateContent>).)*?absPath\b"
    r"(?:(?!</mc:AlternateContent>).)*?</mc:AlternateContent>", re.S)
_ABS_PATH_ELEM = re.compile(r"<(?:\w+:)?absPath\b[^>]*?(?:/>|>.*?</(?:\w+:)?absPath>)", re.S)
_EXTERNAL_REL = re.compile(r"<Relationship\b[^>]*?TargetMode=\"External\"[^>]*?>")
_WEB_TARGET = re.compile(r"(?i)^(?:https?|mailto|tel|ftp|news|urn):")


_MAIL_MERGE = re.compile(r"<w:mailMerge\b.*?</w:mailMerge>", re.S)
# 文字列の中のフォルダー部分（C:\\Users\\…\\、\\\\サーバー\\共有\\…\\）。ファイル名は残す
_WIN_DIRS = re.compile(r"(?:(?<![A-Za-z0-9+.\-])[A-Za-z]:[\\/]|\\\\|(?<![A-Za-z])file:/+)(?:[^\\/\"`;<>|*?\r\n]*[\\/])+")


def _local_target_basename(target: str) -> str | None:
    """リンク先が手元・共有フォルダーのパスなら、ファイル名だけにしたものを返す（Web等は None）"""
    import html as _html
    from urllib.parse import unquote
    t = _html.unescape(target)
    if _WEB_TARGET.match(t) or ("/" not in t and "\\" not in t):
        return None
    base = re.split(r"[\\/]", unquote(t).rstrip("\\/"))[-1]
    return base.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")


def _strip_field_code_paths(xml: str) -> tuple[str, int]:
    """Word のフィールドコード（w:instrText・w:fldSimple の instr）の中の手元・共有フォルダーの場所を取り除く。
    フィールドコードは複数の run に分かれることがあるので、段落ごとにつないで扱う"""
    from lxml import etree
    try:
        root = etree.fromstring(xml.encode("utf-8"))
    except etree.XMLSyntaxError:
        return xml, 0
    w = _OOXML_W_NS
    count = 0
    for para, nodes in ((p_, list(p_.iter(f"{{{w}}}{tag}"))) for p_ in root.iter(f"{{{w}}}p")
                        for tag in ("instrText", "delInstrText")):  # 削除したフィールドコードは別につなぐ
        if nodes:
            joined = "".join(n.text or "" for n in nodes)
            fixed, k = _WIN_DIRS.subn("", joined)
            if k:
                nodes[0].text = fixed
                for n in nodes[1:]:
                    n.text = ""
                count += k
    for el in root.iter(f"{{{w}}}fldSimple"):
        instr = el.get(f"{{{w}}}instr") or ""
        fixed, k = _WIN_DIRS.subn("", instr)
        if k:
            el.set(f"{{{w}}}instr", fixed)
            count += k
    if not count:
        return xml, 0
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True).decode("utf-8"), count


def _strip_local_paths(path: Path) -> int:
    """保存場所（absPath）を消し、別ファイルへのリンク先・テンプレートの場所をファイル名だけにする"""
    import zipfile
    count = 0
    changed = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not (name.endswith(".rels") or name.endswith(".xml")):
                continue
            decoded = _decode_xml_part(z.read(name))  # UTF-16 の部品もある
            if decoded is None:
                continue
            xml, xml_enc, xml_bom = decoded
            new = xml
            if name == "word/settings.xml" and "mailMerge" in new:
                # 差し込み印刷の宛先一覧の場所（接続文字列・問い合わせ文の中のフルパス）
                block = _MAIL_MERGE.search(new)
                if block:
                    fixed, n = _WIN_DIRS.subn("", block.group(0))
                    if n:
                        new = new[:block.start()] + fixed + new[block.end():]
                        count += n
            if name.startswith("word/") and ("instrText" in new or "InstrText" in new or "fldSimple" in new):
                # フィールドコードの中のパス（Excel の表のリンク貼り付け LINK・INCLUDEPICTURE・INCLUDETEXT・
                # HYPERLINK "file:///…"）。フォルダー部分を取り除き、ファイル名は残す
                new, n = _strip_field_code_paths(new)
                count += n
            if (name.endswith(".xml") and (name.startswith("xl/") or "/charts/" in name)
                    and ("\\" in new or "file:" in new)):
                # 数式の中のパス（=HYPERLINK("C:\\Users\\…\\a.pdf","資料") 等。セルには出ない）
                def fix_formula(m):
                    nonlocal count
                    import html as _h
                    text = _h.unescape(m.group(2))
                    fixed, k = _WIN_DIRS.subn("", text)
                    if not k:
                        return m.group(0)
                    count += k
                    return m.group(1) + fixed.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;") + m.group(3)
                new = _XLSX_FORMULA_ELEM.sub(fix_formula, new)
            if name == "docProps/custom.xml":
                # ユーザー設定のプロパティに文書管理システム等が入れるフォルダーの場所
                def fix_val(m):
                    nonlocal count
                    fixed, k = _WIN_DIRS.subn("", m.group(2))
                    count += k
                    return m.group(1) + fixed + m.group(3) if k else m.group(0)
                new = re.sub(r"(<vt:\w+>)([^<]*)(</vt:\w+>)", fix_val, new)
            if name == "docProps/app.xml" and "HyperlinkBase" in new:
                # 「ハイパーリンクの基点」（プロパティの詳細）。手元・共有フォルダーの場所なら取り除く
                def drop_base(m):
                    nonlocal count
                    import html as _h
                    if _LOCAL_ABS.match(_h.unescape(m.group(1)).strip()):
                        count += 1
                        return ""
                    return m.group(0)
                new = re.sub(r"<HyperlinkBase>([^<]*)</HyperlinkBase>", drop_base, new)
            if ((name.startswith("customXml/") or name.startswith("ppt/tags/") or name == "word/settings.xml")
                    and ("\\" in new or "file:" in new)):
                # 画面に出ない、アドイン・マクロ用のデータ（ユーザー定義の XML・PowerPoint のタグ・Word の文書変数）。
                # 手元のフォルダーの場所（C:\\Users\\<ユーザー名>\\…）を入れるものがある（96周目まで残っていた）
                def fix_hidden(m):
                    nonlocal count
                    fixed, k = _WIN_DIRS.subn("", m.group(2))
                    count += k
                    return m.group(1) + fixed + m.group(3) if k else m.group(0)
                if name == "word/settings.xml":
                    new = re.sub(r'(<w:docVar\b[^>]*?w:val=")([^"]*)(")', fix_hidden, new)
                else:
                    new = re.sub(r'(=")([^"]*)(")', fix_hidden, new)
                    new = re.sub(r"(>)([^<]+)(<)", fix_hidden, new)
            if name == "docProps/app.xml" and "<Template>" in new:
                # 使ったテンプレート。フルパス（C:\\Users\\<ユーザー名>\\AppData\\…\\Normal.dotm）で入ることがある
                def fix_template(m):
                    nonlocal count
                    fixed, k = _WIN_DIRS.subn("", m.group(1))
                    count += k
                    return f"<Template>{fixed}</Template>"
                new = re.sub(r"<Template>([^<]*)</Template>", fix_template, new)
            if name.endswith(".xml") and "absPath" in new:
                new, n1 = _ABS_PATH_BLOCK.subn("", new)
                new, n2 = _ABS_PATH_ELEM.subn("", new)
                count += n1 + n2
            if name.endswith(".rels"):
                def fix(m):
                    nonlocal count
                    tag = m.group(0)
                    tm = re.search(r'Target="([^"]*)"', tag)
                    base = _local_target_basename(tm.group(1)) if tm else None
                    if base is None:
                        return tag
                    count += 1
                    return tag[:tm.start(1)] + base + tag[tm.end(1):]
                new = _EXTERNAL_REL.sub(fix, new)
            if new != xml:
                changed[name] = xml_bom + new.encode(xml_enc, "xmlcharrefreplace")
    if changed:
        with zipfile.ZipFile(path) as z:
            items = [(info, changed.get(info.filename) or z.read(info.filename)) for info in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in items:
                z.writestr(info, data)
    if count:
        _warn(f"保存したフォルダーの場所・別ファイルへのリンク先のフォルダー（{count}件）を取り除きました"
              "（Windowsのユーザー名やフォルダー名が入るため。リンク先はファイル名だけ残します）")
    return count


_PART_REF_ATTR = re.compile(r'(\s(?:Target|PartName)=")([^"]*)(")')


def _rename_masked_parts(path: Path, rules: list[MaskRule]) -> int:
    """部品の名前（ZIP 内のファイル名。他のソフトが作った文書では貼った画像の元のファイル名になる）に
    値が入っていれば付け替え、参照（.rels の Target・[Content_Types].xml の PartName）も同じ名前に直す。
    部品の名前には《》を使わない（使える文字に限る）"""
    import zipfile
    from urllib.parse import unquote
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        names = [i.filename for i in infos]
    seg_map: dict[str, str] = {}
    for name in names:
        for seg in name.split("/"):
            if seg in seg_map or not seg:
                continue
            new, n = apply_rules(seg, rules)
            if n:
                new = re.sub(r"[《》]", "", new) or "masked"
                seg_map[seg] = new
    if not seg_map:
        return 0

    def map_path(p: str) -> str:
        return "/".join(seg_map.get(unquote(seg), seg) for seg in p.split("/"))

    taken = set(names)
    rename = {}
    for name in names:
        new = map_path(name)
        if new != name:
            base, k = new, 2
            while new in taken:
                stem, dot, ext = base.rpartition(".")
                new = f"{stem}_{k}.{ext}" if dot else f"{base}_{k}"
                k += 1
            taken.add(new)
            rename[name] = new
            seg_map[name.rsplit("/", 1)[-1]] = new.rsplit("/", 1)[-1]  # 重なりで付け直した名前も参照に反映
    with zipfile.ZipFile(path) as z:
        items = []
        for info in infos:
            data = z.read(info.filename)
            if info.filename.endswith(".rels") or info.filename == "[Content_Types].xml":
                xml = data.decode("utf-8")
                data = _PART_REF_ATTR.sub(lambda m: m.group(1) + map_path(m.group(2)) + m.group(3), xml).encode("utf-8")
            items.append((rename.get(info.filename, info.filename), info, data))
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for new_name, info, data in items:
            zi = zipfile.ZipInfo(new_name, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(zi, data)
    return len(rename)


# URLエンコードされた語（%E7%91%9E%E7%A9%82… と、間に入る英数字・記号）
_PCT_TOKEN = re.compile(r"(?:%[0-9A-Fa-f]{2}|[\w\-.~])*%[0-9A-Fa-f]{2}(?:%[0-9A-Fa-f]{2}|[\w\-.~])*")


# URLの %XX の中身の文字コード。UTF-8 で戻せないときは、古い社内システム・日本のサイトが使う
# Shift_JIS・EUC-JP として戻す（?q=%90%A3%95%E4… ）
_PCT_ENCODINGS = ("utf-8", "cp932", "euc_jp")


def _pct_decodings(token: str) -> list[tuple[str, str]]:
    """%XX を含む文字列を、戻せる文字コードごとに [(元の文字, 文字コード)] で返す"""
    from urllib.parse import unquote_to_bytes
    raw = unquote_to_bytes(token)
    if raw == token.encode("latin-1", "ignore"):
        return []
    out = []
    for enc in _PCT_ENCODINGS:
        try:
            plain = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        if plain != token and all(plain != p for p, _ in out):
            out.append((plain, enc))
        if enc == "utf-8":
            break  # UTF-8 で戻せるものは UTF-8（偶然 Shift_JIS としても読めることがある）
    return out


def _mask_pct_encoded(text: str, rules: list[MaskRule], depth: int = 0) -> tuple[str, int]:
    """URLの中で %E7%91%9E… とエンコードされた値を、元の文字に戻して照合し、一致したら
    置き換えた結果をエンコードし直して入れる（SharePoint・Teams のリンクはフォルダー名をこの形で持つ）"""
    if "%" not in text:
        return text, 0
    from urllib.parse import quote
    total = 0

    def fix(m):
        nonlocal total
        token = m.group(0)
        for plain, enc in _pct_decodings(token):
            new, n = apply_rules(plain, rules)
            if not n and depth < 3 and "%" in plain:  # 二重に変換したもの（%25E9%2588…。117周目）
                new, n = _mask_pct_encoded(plain, rules, depth + 1)
            if not n:
                continue
            total += n
            try:
                return quote(new.encode(enc), safe="-._~")
            except UnicodeEncodeError:
                return quote(new, safe="-._~")
        return token

    return _PCT_TOKEN.sub(fix, text), total


# ---- XMLの中の Base64（文書プロパティの vt:blob、図形の o:gfxdata、Word の w:binData 等） ----
# 値が Base64 の形で入っていると、文字の掃除にも検査にもかからず残っていた（80周目）。
# 値全体が Base64 のものを戻し、文字として読めれば同じ文字コード・同じ形で書き直す。
# 文字として読めない（ZIP・画像等）のに値が入っているものは中身ごと取り除く。
_XML_B64_VALUE = re.compile(r"\s*(?:[A-Za-z0-9+/]\s*){8,}(?:=\s*){0,2}")


def _b64_value_bytes(value: str) -> bytes | None:
    if not _XML_B64_VALUE.fullmatch(value):
        return None
    t = re.sub(r"\s+", "", value)
    if len(t) % 4:
        return None
    try:
        return base64.b64decode(t, validate=True)
    except Exception:  # noqa: BLE001
        return None


def _blob_readings(raw: bytes) -> list[str]:
    """バイト列を文字として読める限り読んだもの（ZIPなら中の部品も）。検査・判定用"""
    import io
    import zipfile
    out = [raw.decode("utf-8", "ignore"), raw.decode("utf-16-le", "ignore"),
           raw[1:].decode("utf-16-le", "ignore"), raw.decode("cp932", "ignore")]
    if b"PK\x05\x06" in raw:  # ZIP（前に見出しが付いたもの＝Power Query の DataMashup 等も。zipfile は前置きを読み飛ばす）
        try:
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                for n in z.namelist():
                    d = z.read(n)
                    out += [n, d.decode("utf-8", "ignore"), d.decode("utf-16-le", "ignore"),
                            d[1:].decode("utf-16-le", "ignore")]
                    if d.lstrip()[:1] == b"<":
                        import html as _html
                        out.append(_html.unescape(re.sub(r"<[^>]*>", "", d.decode("utf-8", "ignore"))))
        except Exception:  # noqa: BLE001
            pass
    return out


def _blob_as_text(raw: bytes) -> tuple[str, str, bytes, bytes] | None:
    """文字の入れ物として読めるなら (文字, 文字コード, 先頭のBOM, 末尾のNUL) を返す"""
    for enc, bom in (("utf-16-le", b"\xff\xfe"), ("utf-8", b"\xef\xbb\xbf")):
        if raw.startswith(bom):
            raw = raw[len(bom):]
            break
    else:
        bom = b""
    cands = ["utf-16-le", "utf-8", "cp932"] if not bom else [enc]
    for enc in cands:
        if enc == "utf-16-le" and len(raw) % 2:
            continue
        try:
            text = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        body = text.rstrip("\x00")
        if body and all(c.isprintable() or c in "\r\n\t" for c in body):
            return body, enc, bom, text[len(body):].encode(enc)
    return None


def _mask_xml_b64_value(value: str, rules: list[MaskRule]) -> tuple[str, int, bool]:
    """(新しい値, 置換数, 中身ごと取り除いたか)"""
    raw = _b64_value_bytes(value)
    if raw is None:
        return value, 0, False
    as_text = _blob_as_text(raw)
    if as_text:
        text, enc, bom, tail = as_text
        new, n = apply_rules(text, rules)
        if n:
            try:
                data = new.encode(enc)
            except UnicodeEncodeError:
                data = new.encode("utf-8")
            return base64.b64encode(bom + data + tail).decode("ascii"), n, False
    if any(r.pattern.search(t) for t in _blob_readings(raw) for r in rules):
        return "", 1, True
    return value, 0, False


_XML_B64_DROPPED = [0]


def _mask_xml_b64(xml: str, rules: list[MaskRule]) -> tuple[str, int]:
    """XMLの文字・属性値のうち、値全体が Base64 のものを戻して照合し、書き直す"""
    import html
    total = 0

    def fix(raw):
        nonlocal total
        new, n, dropped = _mask_xml_b64_value(html.unescape(raw), rules)
        if n:
            total += n
            _XML_B64_DROPPED[0] += dropped
            return new
        return None

    def text_repl(m):
        new = fix(m.group(1))
        return m.group(0) if new is None else ">" + new + "<"

    def attr_repl(m):
        raw = m.group(3) if m.group(3) is not None else m.group(4)
        new = fix(raw)
        q = m.group(2)[0]
        return m.group(0) if new is None else m.group(1) + q + new + q

    xml = re.sub(r"<[^<>!?][^<>]*>", lambda m: _OOXML_ATTR_VALUE.sub(attr_repl, m.group(0)), xml)
    xml = _OOXML_TEXT_SEGMENT.sub(text_repl, xml)
    return xml, total


def _mask_xml_encoded_words(xml: str, rules: list[MaskRule]) -> tuple[str, int]:
    """XMLの文字・属性値の中の、メールの件名の形・Base64 の語・バイトや文字の番号を並べて書いた値
    （セルに貼ったログ等）。戻して照合し、同じ形で書き直す"""
    import html
    from xml.sax.saxutils import escape
    total = 0

    def text_repl(m):
        nonlocal total
        new, n = _mask_encoded_words(html.unescape(m.group(1)), rules)
        new, n2 = _mask_escaped_values(new, rules)  # 文字として書いた \u9234・&#37428;
        n += n2
        if not n:
            return m.group(0)
        total += n
        return ">" + escape(new) + "<"

    def attr_repl(m):
        nonlocal total
        raw = m.group(3) if m.group(3) is not None else m.group(4)
        new, n = _mask_encoded_words(html.unescape(raw), rules)
        new, n2 = _mask_escaped_values(new, rules)  # 文字として書いた \u9234・&#37428;
        n += n2
        if not n:
            return m.group(0)
        total += n
        q = m.group(2)[0]
        return m.group(1) + q + escape(new, {'"': "&quot;", "'": "&apos;"}) + q

    xml = re.sub(r"<[^<>!?][^<>]*>", lambda m: _OOXML_ATTR_VALUE.sub(attr_repl, m.group(0)), xml)
    return _OOXML_TEXT_SEGMENT.sub(text_repl, xml), total


def _xml_b64_readings(xml: str) -> list[str]:
    """検査用: XMLの中の Base64 の値を戻して読んだもの"""
    import html
    vals = list(_OOXML_TEXT_SEGMENT.findall(xml))
    for tag in re.findall(r"<[^<>!?][^<>]*>", xml):
        vals += [m.group(3) if m.group(3) is not None else m.group(4) for m in _OOXML_ATTR_VALUE.finditer(tag)]
    out = []
    for v in vals:
        raw = _b64_value_bytes(html.unescape(v))
        if raw:
            out += _blob_readings(raw)
    return out


def _decode_xml_part(data: bytes) -> tuple[str, str, bytes] | None:
    """XML の部品を文字にする: (文字, 文字コード, 先頭のBOM)。UTF-16 で保存された部品（Power Query 等が
    書くユーザー定義の XML）もある。UTF-8 として読んで読めないと、掃除も検査も飛ばしていた（97周目まで残っていた）"""
    for bom, enc in ((b"\xff\xfe", "utf-16-le"), (b"\xfe\xff", "utf-16-be"), (b"\xef\xbb\xbf", "utf-8")):
        if data.startswith(bom):
            try:
                return data[len(bom):].decode(enc), enc, bom
            except UnicodeDecodeError:
                return None
    if len(data) > 1 and data[0] == 0 and data[1:2] == b"<":
        enc = "utf-16-be"
    elif len(data) > 1 and data[1] == 0 and data[:1] == b"<":
        enc = "utf-16-le"
    else:
        # 宣言の文字コード（encoding="Shift_JIS" 等）。無ければ UTF-8
        m = re.match(rb'<\?xml[^>]*?encoding\s*=\s*["\']([A-Za-z0-9_.\-]+)["\']', data[:200])
        enc = m.group(1).decode("ascii").lower() if m else "utf-8"
        try:
            "".encode(enc)
        except LookupError:
            enc = "utf-8"
        if enc in ("shift_jis", "shift-jis", "sjis", "x-sjis", "windows-31j", "ms932"):
            enc = "cp932"
        if enc.startswith("utf-16"):
            enc = "utf-8"  # BOM も 0 の並びも無いのに UTF-16 と宣言している（実際は UTF-8 で書かれている）
    try:
        return data.decode(enc), enc, b""
    except UnicodeDecodeError:
        return None


def _sweep_ooxml_literals(path: Path, rules: list[MaskRule]) -> int:
    """保存済みDOCX/XLSXの全XMLパートに、値そのもののルールを適用する"""
    import zipfile
    literal_rules = [r for r in rules if r.literal]
    if not literal_rules:
        return 0
    # 部品の名前を先に付け替える（後の掃除で参照の方だけが書き換わり、部品が切れるのを防ぐ）
    _rename_masked_parts(path, literal_rules)
    try:
        with zipfile.ZipFile(path) as z:
            items = [(info, z.read(info.filename)) for info in z.infolist()]
    except (zipfile.BadZipFile, OSError):
        return 0

    total = 0
    new_items = []
    for info, data in items:
        if _ooxml_import_suffix(info.filename):
            data, n = _mask_ooxml_import_part(info.filename, data, literal_rules)
            total += n
            new_items.append((info, data))
            continue
        if _is_ooxml_text_part(info.filename):
            decoded = _decode_xml_part(data)
            if decoded is None:
                new_items.append((info, data))
                continue
            xml, xml_enc, xml_bom = decoded
            new_xml, n = _sweep_xml_text(xml, literal_rules)
            new_xml, n2 = _mask_pct_encoded(new_xml, literal_rules)
            n += n2
            new_xml, n3 = _mask_xml_b64(new_xml, literal_rules)
            n += n3
            new_xml, n4 = _mask_xml_encoded_words(new_xml, literal_rules)
            n += n4
            if n:
                data = xml_bom + new_xml.encode(xml_enc, "xmlcharrefreplace")
                total += n
        new_items.append((info, data))
    if _XML_B64_DROPPED[0]:
        _warn(f"ファイル内部に Base64 の形で入っていたデータのうち、値を含むもの（{_XML_B64_DROPPED[0]}件。"
              "図形の予備のデータ・文書プロパティの値等）を取り除きました")
        _XML_B64_DROPPED[0] = 0

    if total:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in new_items:
                z.writestr(info, data)
    return total


_OOXML_RUN_TEXT = re.compile(r"<(?:\w+:)?(?:t|delText)(?:\s[^>]*)?>([^<]*)</(?:\w+:)?(?:t|delText)>")


def _iter_ooxml_all_part_texts(source):
    """全XMLパートの文字と属性値を (パート名, 文字列) で列挙する（マスク後検査の安全網）"""
    import html
    import zipfile
    if hasattr(source, "seek"):
        source.seek(0)
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                if _ooxml_import_suffix(name):
                    yield name, _ooxml_import_text_for_audit(name, z.read(name))
                    continue
                if not _is_ooxml_text_part(name):
                    if not name.lower().endswith((".xml", ".rels")):
                        data = z.read(name)
                        if name.lower().endswith(".svg") or _looks_like_svg(data):
                            svg = data.decode("utf-8", "replace")
                            yield name, html.unescape(svg + "\n" + re.sub(r"<[^>]*>", "", svg))
                        else:
                            vt = _vector_text(_gunzip_vector(data) or data)
                            if vt:
                                yield name, vt
                    continue
                raw = z.read(name)
                decoded = _decode_xml_part(raw)
                xml = decoded[0] if decoded else raw.decode("utf-8", "replace")
                # 骨組みの値（セル番地・色・寸法・数値のセルの中身・数式の中のセル番地）は見ない（掃除と同じ決まり）
                texts, joined_segments = [], []
                for sm in _OOXML_TEXT_SEGMENT.finditer(xml):
                    tname = _xml_tag_before(xml, sm.start() + 1)
                    plain = html.unescape(sm.group(1))
                    if _xml_text_is_structural(tname, plain):
                        continue
                    if _xml_local(tname) in _XML_FORMULA_TAGS:
                        plain = " ".join(c for c, ok in _formula_free_parts(plain) if ok)
                        texts.append(plain)
                        continue
                    if _xml_local(tname) in _HF_TAGS and "&" in plain:
                        texts.append(_strip_hf_style_codes(plain))  # 見えるとおりの文字（&& → &、書式の記号なし）
                    texts.append(plain)
                    joined_segments.append(sm.group(1))
                for tag in re.findall(r"<[^<>!?][^<>]*>", xml):
                    tm = re.match(r"<([\w:.\-]+)", tag)
                    tname = tm.group(1) if tm else ""
                    for m in _OOXML_ATTR_VALUE.finditer(tag):
                        aval = html.unescape(m.group(3) if m.group(3) is not None else m.group(4))
                        if not _xml_attr_is_structural(tname, m.group(1).strip()[:-1], aval):
                            texts.append(aval)
                # Base64 の形で入った値（vt:blob・o:gfxdata 等）も戻して調べる
                texts += _xml_b64_readings(xml)
                # タグで分割された値も見つかるよう、文字は連結しても調べる
                # 文字の要素（w:t・a:t・t 等）だけをつないだ形も（図形の位置など数字の要素が間に入ると、2つの
                # テキストボックス・図形に分けた「鈴木」「一郎」がつながらない。128周目）
                runs = html.unescape("".join(_OOXML_RUN_TEXT.findall(xml)))
                yield name, "\n".join(texts) + "\n" + "".join(joined_segments) + "\n" + runs
    except (zipfile.BadZipFile, OSError):
        return


def _audit_ooxml_parts(source, literals: list[str], gen_pats: list[re.Pattern]) -> list[dict]:
    """全パートを対象に、値そのもの（と形式マスク）の残りを探す。

    場所ごとの検査が知らない場所に残った値も、ここで「内部データ(パート名)」として出る。
    書式パターンは使わない（XMLの日付・IDに一致して誤検出だらけになるため）。
    """
    flagged = []
    for name, text in _iter_ooxml_all_part_texts(source):
        hits = _collect_hits(text, literals, gen_pats, None)
        if hits:
            flagged.append({"location": f"内部データ({name})", "hits": sorted(set(hits))})
    left = _ooxml_images_with_metadata(source)
    if left:
        flagged.append({"location": "画像の埋め込み情報", "hits": left})
    for name, hits in _ooxml_av_hits(source, literals):
        flagged.append({"location": f"動画・音声の中身({name})", "hits": hits})
    return flagged


def _ooxml_av_hits(source, literals: list[str]) -> list[tuple[str, list[str]]]:
    import zipfile
    if hasattr(source, "seek"):
        source.seek(0)
    found = []
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                if "/embeddings/" in name.lower() or _is_ooxml_text_part(name):
                    continue
                data = z.read(name)
                if _is_av_data(data) or name.lower().endswith(_PPTX_AV_SUFFIXES):
                    hits = _av_text_hits(data, literals)
                    if _strip_av_metadata(data) is not None:
                        hits = hits or ["埋め込み情報（タグ）"]
                    if hits:
                        found.append((name, hits))
    except (zipfile.BadZipFile, OSError):
        return []
    return found


def _audit_xlsx_formula_texts(source, regex_rules) -> list[dict]:
    """（検査用）入力規則・条件付き書式・グラフの参照の式に、書式パターンが残っていないか"""
    import html as _html
    import zipfile
    if not regex_rules:
        return []
    if hasattr(source, "seek"):
        source.seek(0)
    found = []
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                if not (name.endswith(".xml") and (name.startswith("xl/worksheets/") or "/charts/" in name
                                                   or name == "xl/workbook.xml")):
                    continue
                xml = z.read(name).decode("utf-8", "replace")
                elem = _XLSX_RULE_FORMULA_ELEM if name.startswith("xl/w") else _XLSX_FORMULA_ELEM
                hits = set()
                for m in elem.finditer(xml):
                    hits.update(_collect_hits(_html.unescape(m.group(2)), [], [], regex_rules))
                if hits:
                    found.append({"location": f"式({name.split('/')[-1]})", "hits": sorted(hits)})
    except (zipfile.BadZipFile, OSError):
        return []
    return found


def _audit_ooxml_human_attrs(source, regex_rules) -> list[dict]:
    """代替テキスト等の属性に、書式パターン（電話番号の形等）が残っていないか（値そのものは全パートの検査で見る）"""
    if not regex_rules:
        return []
    found: dict[str, set] = {}
    for where, text in _iter_ooxml_human_attr_texts(source):
        hits = _collect_hits(text, [], [], regex_rules)
        if hits:
            found.setdefault(where, set()).update(hits)
    return [{"location": k, "hits": sorted(v)} for k, v in found.items()]


def _ooxml_images_with_metadata(source) -> list[str]:
    """埋め込み情報（撮影者名等）が残っている画像の部品名（名前の拡張子に関係なく中身で見る）"""
    import zipfile
    if hasattr(source, "seek"):
        source.seek(0)
    names = []
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                if "/embeddings/" in name.lower() or _is_ooxml_text_part(name):
                    continue
                data = z.read(name)
                if data[:1] in (b"\xff", b"\x89", b"I", b"M", b"G", b"R") and _strip_image_metadata(data) is not None:
                    names.append(name)
    except (zipfile.BadZipFile, OSError):
        return []
    return names


# ---- リンク先・フィールドコード・PowerPointのコメント本文 ----
# 最後の全パート掃除は「値そのもの」のルールしか使わない（書式パターンは日付・IDに
# 誤一致して壊すため）。そのため書式パターン（電話番号・メールアドレス等）は、
# 場所を知っている所で個別に適用しないと残る。次の3か所は画面に出ないか出にくく、
# メールアドレス・電話番号が入りやすい:
#   - 外部リンクの飛び先（.rels の TargetMode="External" の Target。mailto: 等）
#   - Wordのフィールドコード（w:instrText、w:fldSimple の w:instr。HYPERLINK "mailto:…"）
#   - PowerPoint の旧形式コメントの本文（p:text）

_OOXML_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_OOXML_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"


# 人が書く文字を持つ属性（106周目）。代替テキスト（画像・図形・グラフの「説明」「タイトル」）・図形の名前・
# リンクのヒント・入力規則のメッセージ等。全パートの掃除は値そのものしか消さないので、電話番号・
# メールアドレス等の書式パターンが残っていた（PowerPoint の代替テキスト）
_HUMAN_TEXT_ATTRS = {"descr", "tooltip", "prompt", "error", "promptTitle", "errorTitle"}
_HUMAN_TITLE_OWNERS = {"cNvPr", "docPr"}  # title・name はこの要素のものだけ（他では ID・書式名）
# 要素ごとに人が書く文字を持つ属性（108周目。Word のコンテンツコントロールの名前・タグ・選択肢、文書変数、
# 旧式フォームの既定値・ヘルプ。val は他の要素では書式の値なので、この要素のものだけ）
_HUMAN_OWNER_ATTRS = {"alias": {"val"}, "tag": {"val"}, "docVar": {"val"}, "listItem": {"displayText", "value"},
                      "default": {"val"}, "helpText": {"val"}, "statusText": {"val"},
                      "cfRule": {"text"},  # 条件付き書式「文字列を含む」の文字（113周目）
                      # 122周目: スマートタグ・ユーザー定義タグの属性値（人名のスマートタグは名前そのもの）、
                      # 差し込み印刷の接続先・抽出条件・件名・列名、編集を許可した人（メールアドレス）、
                      # Excel のシナリオの名前・作成者・説明・値、PowerPoint のセクション名・目的別スライドショーの名前
                      "attr": {"val"}, "connectString": {"val"}, "query": {"val"}, "udl": {"val"},
                      "table": {"val"}, "mailSubject": {"val"}, "name": {"val"}, "permStart": {"ed"},
                      "scenario": {"name", "user", "comment"}, "inputCells": {"val"},
                      "section": {"name"}, "custShow": {"name"},
                      # 123周目: スライド・レイアウトの名前、テーマの名前、ユーザー設定の文書プロパティの名前・
                      # アドインの設定値、段落番号の書式（「第%1条」等）
                      "cSld": {"name"}, "theme": {"name"}, "property": {"name", "value"}, "lvlText": {"val"},
                      # 132周目: Excel の表の列名（見出しのセルと同じ文字でないと Excel が修復する）・表示形式に書いた文字
                      "tableColumn": {"name"}, "numFmt": {"formatCode"}}
_HUMAN_ATTR_HINT = re.compile(rb'\s(?:\w+:)?(?:descr|tooltip|prompt|error|promptTitle|errorTitle|title|name)="'
                              rb'|<(?:\w+:)?(?:alias|tag|docVar|listItem|default|helpText|statusText|cfRule|attr'
                              rb'|connectString|query|udl|table|mailSubject|name|permStart|scenario|inputCells'
                              rb'|section|custShow|cSld|theme|property|lvlText|tableColumn|numFmt)\b')


# ピボットテーブル・スライサー・タイムラインは、元の表の値を属性に写して持つ（元データの s v="…"・項目名 n・
# 見出し caption 等。109周目: 書式パターンの値が残っていた）。参照し合う名前（name・sourceName）は
# 同じルールで同じ文字になるので、そろったまま変わる
_PIVOT_PARTS = ("xl/pivotCache/", "xl/pivotTables/", "xl/slicers/", "xl/slicerCaches/", "xl/timelines/",
                "xl/timelineCaches/")
_PIVOT_TEXT_ATTRS = {"n", "name", "caption", "sourceName", "uniqueName", "displayFolder"}


def _is_pivot_part(name: str) -> bool:
    return name.startswith(_PIVOT_PARTS) and name.endswith(".xml")


def _is_custom_data_part(name: str) -> bool:
    """ユーザー定義のデータの部品（customXml/item1.xml 等。SharePoint の列の値＝担当者のメールアドレス等、
    コンテンツコントロールの連動先の値が入る。111周目: 書式パターンの値が残っていた）"""
    low = name.lower()
    return low.startswith("customxml/item") and low.endswith(".xml") and "itemprops" not in low


def _iter_custom_data_values(root):
    """(要素, 属性名 or None=文字, 値)。名前空間の宣言・スキーマの場所は除く"""
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        if el.text and el.text.strip():
            yield el, None, el.text
        for key, val in el.attrib.items():
            if val and _local_name(key) not in ("schemaLocation", "noNamespaceSchemaLocation", "nil", "type"):
                yield el, key, val


def _audit_custom_data(source, regex_rules) -> list[dict]:
    import zipfile
    from lxml import etree
    if not regex_rules:
        return []
    if hasattr(source, "seek"):
        source.seek(0)
    found = []
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                if not _is_custom_data_part(name):
                    continue
                try:
                    root = etree.fromstring(z.read(name))
                except etree.XMLSyntaxError:
                    continue
                hits = set()
                for _, _, val in _iter_custom_data_values(root):
                    hits.update(_collect_hits(val, [], [], regex_rules))
                if hits:
                    found.append({"location": f"ユーザー定義のデータ({name})", "hits": sorted(hits)})
    except (zipfile.BadZipFile, OSError):
        return []
    return found


def _is_chart_part(name: str) -> bool:
    """グラフの部品（110周目: 値の写しに書式パターンの値が残っていた）"""
    return "/charts/" in name and name.endswith(".xml") and "/_rels/" not in name


def _iter_chart_cache_values(root):
    for el in root.iter():
        if isinstance(el.tag, str) and _local_name(el.tag) in ("v", "pt") and el.text and el.text.strip():
            yield el


def _audit_chart_caches(source, regex_rules) -> list[dict]:
    """（検査用）グラフの値の写しに、書式パターンが残っていないか（値そのものは全パートの検査で見る）"""
    import zipfile
    from lxml import etree
    if not regex_rules:
        return []
    if hasattr(source, "seek"):
        source.seek(0)
    found = []
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                if not _is_chart_part(name):
                    continue
                try:
                    root = etree.fromstring(z.read(name))
                except etree.XMLSyntaxError:
                    continue
                hits = set()
                for el in _iter_chart_cache_values(root):
                    hits.update(_collect_hits(el.text, [], [], regex_rules))
                if hits:
                    found.append({"location": f"グラフの値の写し({name.split('/')[-1]})", "hits": sorted(hits)})
    except (zipfile.BadZipFile, OSError):
        return []
    return found


def _iter_human_text_attrs(root, pivot: bool = False):
    for el in root.iter():
        if not isinstance(el.tag, str):
            continue
        owner = _local_name(el.tag)
        if pivot:
            for key, val in el.attrib.items():
                local = _local_name(key)
                if val and ((local == "v" and owner == "s") or local in _PIVOT_TEXT_ATTRS):
                    yield el, key, val
            continue
        for key, val in el.attrib.items():
            local = _local_name(key)
            if not val or key.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"):
                continue
            if local in _HUMAN_TEXT_ATTRS or (local in ("title", "name") and owner in _HUMAN_TITLE_OWNERS) \
                    or local in _HUMAN_OWNER_ATTRS.get(owner, ()):
                yield el, key, val


def _iter_ooxml_human_attr_texts(source):
    """（検査用）人が書く文字を持つ属性の値を (場所, 文字) で列挙する"""
    import zipfile
    from lxml import etree
    if hasattr(source, "seek"):
        source.seek(0)
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                if not name.endswith(".xml"):
                    continue
                data = z.read(name)
                pivot = _is_pivot_part(name)
                if not pivot and not _HUMAN_ATTR_HINT.search(data):
                    continue
                try:
                    root = etree.fromstring(data)
                except etree.XMLSyntaxError:
                    continue
                kind = "ピボットテーブル・スライサー" if pivot else "代替テキスト・ヒント等"
                for el, key, val in _iter_human_text_attrs(root, pivot):
                    yield f"{kind}({name.split('/')[-1]} の {_local_name(el.tag)}/{_local_name(key)})", val
    except (zipfile.BadZipFile, OSError):
        return


def _xml_bytes_like(root, original: bytes) -> bytes:
    """書き換えた XML を、元の部品と同じ文字コード・BOM で書き出す（UTF-16 の部品を UTF-8 にしない）"""
    from lxml import etree
    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
    dec = _decode_xml_part(original)
    if not dec or dec[1] == "utf-8":
        return data
    _, enc, bom = dec
    text = data.decode("utf-8")
    label = {"utf-16-le": "UTF-16", "utf-16-be": "UTF-16", "cp932": "Shift_JIS"}.get(enc, enc)
    text = re.sub(r'encoding=[\'"][^\'"]+[\'"]', f'encoding="{label}"', text, count=1)
    return bom + text.encode(enc, "xmlcharrefreplace")


def _mask_ooxml_links_and_fields(path: Path, rules: list[MaskRule]) -> int:
    """保存済みDOCX/XLSX/PPTXの、リンク先・フィールドコード・コメント本文に全ルールを適用する"""
    import zipfile
    from lxml import etree
    if not rules:
        return 0
    try:
        with zipfile.ZipFile(path) as z:
            items = [(info, z.read(info.filename)) for info in z.infolist()]
    except (zipfile.BadZipFile, OSError):
        return 0

    w, p = _OOXML_W_NS, _OOXML_P_NS
    total = 0
    changed = False
    new_items = []
    for info, data in items:
        name = info.filename
        is_rels = name.endswith(".rels")
        is_word = name.startswith("word/") and name.endswith(".xml")
        is_ppt = name.startswith("ppt/") and name.endswith(".xml")
        has_attrs = name.endswith(".xml") and (_HUMAN_ATTR_HINT.search(data) is not None or _is_pivot_part(name))
        is_chart = _is_chart_part(name)
        is_data = _is_custom_data_part(name)
        if not (is_rels or is_word or is_ppt or has_attrs or is_chart or is_data):
            new_items.append((info, data))
            continue
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            new_items.append((info, data))
            continue
        n = 0
        if is_rels:
            for rel in root:
                target = rel.get("Target")
                if rel.get("TargetMode") == "External" and target:
                    new, k = apply_rules(target, rules)
                    if k:
                        rel.set("Target", new)
                        n += k
        if is_word:
            # フィールドコードは複数のrunに分かれていることが多いので、段落ごとにまとめて扱う
            for para in root.iter(f"{{{w}}}p"):
                for tag in ("instrText", "delInstrText"):  # 変更履歴で削除したフィールドコードも（112周目）
                    nodes = list(para.iter(f"{{{w}}}{tag}"))
                    if nodes:
                        n += _replace_in_text_nodes(nodes, rules)
            for el in root.iter(f"{{{w}}}fldSimple"):
                instr = el.get(f"{{{w}}}instr")
                if instr:
                    new, k = apply_rules(instr, rules)
                    if k:
                        el.set(f"{{{w}}}instr", new)
                        n += k
        if is_ppt:
            for el in root.iter(f"{{{p}}}text"):
                if el.text:
                    new, k = apply_rules(el.text, rules)
                    if k:
                        el.text = new
                        n += k
        if is_data:  # ユーザー定義のデータ（SharePoint の列の値・入力欄の連動先。111周目）
            for el, key, val in _iter_custom_data_values(root):
                new, k = apply_rules(val, rules)
                if k:
                    if key is None:
                        el.text = new
                    else:
                        el.set(key, new)
                    n += k
        if is_chart:  # グラフが持つ値の写し（項目名・系列名の c:v、新しいグラフの cx:pt）
            for el in _iter_chart_cache_values(root):
                new, k = apply_rules(el.text, rules)
                if k:
                    el.text = new
                    n += k
        if has_attrs:
            for el, key, val in _iter_human_text_attrs(root, _is_pivot_part(name)):
                new, k = apply_rules(val, rules)
                if k:
                    el.set(key, new)
                    n += k
        if n:
            data = _xml_bytes_like(root, data)
            total += n
            changed = True
        new_items.append((info, data))

    if changed:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in new_items:
                z.writestr(info, data)
    return total


def _iter_ooxml_link_texts(source):
    """外部リンクの飛び先とWordのフィールドコードを (場所の説明, 文字列) で列挙する（検査・候補検出用）。
    PowerPointのコメント本文は _iter_pptx_texts が列挙する"""
    import zipfile
    from lxml import etree
    if hasattr(source, "seek"):
        source.seek(0)
    w = _OOXML_W_NS
    try:
        with zipfile.ZipFile(source) as z:
            for name in z.namelist():
                is_rels = name.endswith(".rels")
                is_word = name.startswith("word/") and name.endswith(".xml")
                if not (is_rels or is_word):
                    continue
                try:
                    root = etree.fromstring(z.read(name))
                except etree.XMLSyntaxError:
                    continue
                if is_rels:
                    owner = name.replace("_rels/", "").removesuffix(".rels") or "(パッケージ)"
                    for rel in root:
                        target = rel.get("Target")
                        if rel.get("TargetMode") == "External" and target:
                            yield f"リンク先({owner})", target
                    continue
                part = name.rsplit("/", 1)[-1]
                for para in root.iter(f"{{{w}}}p"):
                    for tag in ("instrText", "delInstrText"):
                        text = "".join(t.text or "" for t in para.iter(f"{{{w}}}{tag}"))
                        if text.strip():
                            yield f"フィールドコード({part})", text
                for el in root.iter(f"{{{w}}}fldSimple"):
                    instr = el.get(f"{{{w}}}instr")
                    if instr and instr.strip():
                        yield f"フィールドコード({part})", instr
    except (zipfile.BadZipFile, OSError, KeyError):
        return


def apply_rules(text: str, rules: list[MaskRule]) -> tuple[str, int]:
    count = 0
    for rule in rules:
        new_text, n = rule.pattern.subn(rule.label, text)
        count += n
        text = new_text
    return text, count


def apply_rules_encoded(text: str, rules: list[MaskRule]) -> tuple[str, int]:
    """apply_rules に加えて、エンコードして書いた値（URL の %XX・\\u9234・&#37428;・Base64・
    メールの件名の形・16進ダンプ等）も戻して照合し、同じ形で書き直す（PDF の文書情報・注釈等の文字列用）"""
    text, n = apply_rules(text, rules)
    text, n2 = _mask_pct_encoded(text, rules)
    text, n3 = _mask_escaped_values(text, rules)
    text, n4 = _mask_encoded_words(text, rules)
    return text, n + n2 + n3 + n4


# ---------- テキストファイル ----------

# HTML・XML・JSON は同じ文字を別の書き方にできる（&#23665; &#x5c71; \u5c71）。
# Word/Excel が書き出したHTMLは語の途中にタグが入る（山田<span lang=EN-US>工業</span>）。
# そのまま照合すると値が見つからず残るため、照合の前に普通の文字へ書き直し、
# HTML/XML ではタグをまたいでも一致させる（タグは残して文字だけを消す）。
_MARKUP_SUFFIXES = {".html", ".htm", ".xml"}
_CHAR_REF = re.compile(r"&#(?:([0-9]{1,7})|[xX]([0-9a-fA-F]{1,6}));")
_JSON_U = re.compile(r"(?<!\\)((?:\\\\)*)\\u([dD][89abAB][0-9a-fA-F]{2})\\u([dD][c-fC-F][0-9a-fA-F]{2})"
                     r"|(?<!\\)((?:\\\\)*)\\u([0-9a-fA-F]{4})")
_TAG = re.compile(r"<[^<>]*>")
_KEEP_ESCAPED = set('<>&"\'\\')


def _plain_char(cp: int) -> str | None:
    """書き直してよい文字なら返す（構文に使う記号・制御文字・サロゲートは書き直さない）"""
    if cp < 0x20 or cp > 0x10FFFF or 0xD800 <= cp <= 0xDFFF:
        return None
    ch = chr(cp)
    return None if ch in _KEEP_ESCAPED else ch


def _unescape_text_for(text: str, suffix: str) -> str:
    if suffix in _MARKUP_SUFFIXES:
        def ref(m):
            cp = int(m.group(1)) if m.group(1) else int(m.group(2), 16)
            if cp == 0x26:  # & は構文の記号なので &amp; にそろえる（照合では & と同じに扱う）
                return "&amp;"
            return _plain_char(cp) or m.group(0)
        return _CHAR_REF.sub(ref, text)
    if suffix == ".json":
        def esc(m):
            if m.group(2):  # サロゲートペア
                hi, lo = int(m.group(2), 16), int(m.group(3), 16)
                ch = _plain_char(0x10000 + ((hi - 0xD800) << 10) + (lo - 0xDC00))
                return m.group(1) + ch if ch else m.group(0)
            ch = _plain_char(int(m.group(5), 16))
            return m.group(4) + ch if ch else m.group(0)
        return _JSON_U.sub(esc, text)
    return text


# \u9234（JSON・JavaScript）、&#37428; / &#x9234;（HTML・XML）、\9234 （CSS の content 等。後ろの空白1つまで）
# 二重に書いたもの（JSON の中の JSON の \\u9234・&amp;#37428;）も1つとして戻す（117周目）
_ANY_ESCAPE = re.compile(r"\\+u([0-9a-fA-F]{4})|&(?:amp;)*#(?:([0-9]{1,7})|[xX]([0-9a-fA-F]{1,6}));|\\+([0-9a-fA-F]{4,6}) ?")


def _escaped_char_map(text: str):
    """文字参照（&#37428; / &#x9234;）・\\u9234 を戻した文字列と、戻した各文字の元の位置 [(開始, 終了)]"""
    out, spans, last = [], [], 0
    for m in _ANY_ESCAPE.finditer(text):
        for k in range(last, m.start()):
            out.append(text[k])
            spans.append((k, k + 1))
        cp = (int(m.group(1), 16) if m.group(1) else int(m.group(2)) if m.group(2)
              else int(m.group(3), 16) if m.group(3) else int(m.group(4), 16))
        ch = _plain_char(cp)
        if ch:
            out.append(ch)
            spans.append((m.start(), m.end()))
        else:
            for k in range(m.start(), m.end()):
                out.append(text[k])
                spans.append((k, k + 1))
        last = m.end()
    for k in range(last, len(text)):
        out.append(text[k])
        spans.append((k, k + 1))
    return "".join(out), spans


def _decode_text_escapes(text: str) -> str:
    """検査・候補の検出用: 文字参照と \\u を戻す（読むだけ）"""
    return _escaped_char_map(text)[0] if _ANY_ESCAPE.search(text) else text


def _mask_escaped_values(text: str, rules: list[MaskRule]) -> tuple[str, int]:
    """テキスト・Markdown 等の中で、文字参照（&#37428;）や \\u9234 で書かれた値を消す。
    Markdown は文字参照を文字として表示し、ログ等の \\u も読めば分かる。値に当たった所だけを書き換え、
    ほかのエスケープはそのまま残す"""
    if not _ANY_ESCAPE.search(text):
        return text, 0
    total = 0
    for rule in rules:
        dec, spans = _escaped_char_map(text)
        hits = [m for m in rule.pattern.finditer(dec) if m.end() > m.start()
                and any(spans[i][1] - spans[i][0] > 1 for i in range(m.start(), m.end()))]
        for m in reversed(hits):
            a, b = spans[m.start()][0], spans[m.end() - 1][1]
            new, _ = apply_rules(m.group(0), [rule])
            text = text[:a] + new + text[b:]
            total += 1
        if not _ANY_ESCAPE.search(text):
            break
    return text, total


_TOLERANT_JOIN = f"{_SPACE_CLASS}*"
# 126周目: HTML の空白の名前付き参照（鈴木&nbsp;一郎）と、ルビの読み（<ruby>鈴木<rt>すずき</rt></ruby>一郎）も
# 間に入ってよい。読みは名前の一部なので、一致した範囲ごと消える
_MARKUP_GAP_REF = r"&(?:nbsp|ensp|emsp|emsp13|emsp14|thinsp|hairsp|numsp|puncsp|MediumSpace|NoBreak|ZeroWidthSpace|shy);"
_RUBY_READING_RE = re.compile(r"<[rR][tT]\b[^<>]*>[^<]*</[rR][tT]\s*>|<[rR][pP]\b[^<>]*>[^<]*</[rR][pP]\s*>")
_MARKUP_JOIN = f"(?:[ 　\\t\\r\\n{_OTHER_SPACES}{_ZERO_WIDTH}]|{_RUBY_READING_RE.pattern}|{_MARKUP_GAP_REF}|<[^<>]*>)*"


# Markdown: 値の途中の強調（**・_・~~）・コード（`）・エスケープ（\\）・HTML のタグと注釈は、表示では消えて
# 文字がつながる（鈴木**一郎** → 鈴木一郎）
_MD_MARK = r"<!--.*?-->|<[^<>]*>|\*+|_+|~~|`+|\\"
_MD_JOIN = f"(?:[ 　\\t\\r\\n{_OTHER_SPACES}{_ZERO_WIDTH}]|{_MARKUP_GAP_REF}|{_MD_MARK})*"


def _apply_markup_rules(text: str, rules: list[MaskRule], markdown: bool = False) -> tuple[str, int]:
    """値の途中にタグがあっても一致させる。タグは残し、最初の文字の所にラベルを入れて他の文字は消す。
    markdown: 強調などの記号も、タグと同じく間に入ってよいものとして扱い、残す"""
    count = 0
    keep = re.compile(f"({_MD_MARK})" if markdown else r"(<[^<>]*>)", re.S)
    for rule in rules:
        if not rule.literal or _TOLERANT_JOIN not in rule.pattern.pattern:
            continue
        src = rule.pattern.pattern.replace(_TOLERANT_JOIN, _MD_JOIN if markdown else _MARKUP_JOIN) \
            .replace(re.escape("&"), "(?:&amp;|&)")
        if not markdown:  # 最後の文字の後ろのルビの読み（<ruby>一郎<rt>いちろう</rt>）も一緒に消す
            src = f"(?:{src})(?:{_RUBY_READING_RE.pattern})*"
        pat = _derived_pattern(rule.pattern, re.compile(src, re.S))

        def repl(m, label=rule.label):
            out, placed = [], False
            for seg in keep.split(m.group(0)):
                if seg and keep.fullmatch(seg):
                    out.append(seg)
                elif seg.strip() and not placed:
                    out.append(label)
                    placed = True
            return "".join(out)
        text, n = pat.subn(repl, text)
        count += n
    if not markdown and "<" in text:
        # 先に普通の照合で消えた値（<ruby>鈴木一郎<rt>すずきいちろう</rt>）の直後の読みも消す（タグは残す）
        for label in {r.label for r in rules if r.literal and r.label}:
            text = re.sub(f"(?<={re.escape(label)})(?:{_RUBY_READING_RE.pattern})+",
                          lambda m: "".join(re.findall(r"<[^<>]*>", m.group(0))), text)
    return text, count


# メールの件名・差出人の形（=?UTF-8?B?…?= / =?ISO-2022-JP?Q?…?=）。長いものは複数の語に分かれ、
# 値が語の境目をまたぐことがあるので、空白だけで続く語はまとめて戻す
_ENC_WORD = r"=\?([\w\-]+)(?:\*[\w\-]+)?\?([BbQq])\?([^?\s]*)\?="
_ENC_WORD_RUN = re.compile(rf"{_ENC_WORD}(?:[ \t]*{_ENC_WORD})*")
_ENC_WORD_ONE = re.compile(_ENC_WORD)
# Base64 の語（ログのトークン・業務システムの引数）。12文字以上、URL向けの -_ の形も見る
_B64_TOKEN = re.compile(r"(?<![A-Za-z0-9+/_\-])(?:[A-Za-z0-9+/]{8,}={0,2}|[A-Za-z0-9_\-]{8,}={0,2})(?![A-Za-z0-9+/=_\-])")


def _decode_enc_word_run(run: str) -> tuple[str, str] | None:
    """=?…?= の並びを戻して (元の文字, 文字コード) を返す。戻せなければ None"""
    import quopri
    out, charset = [], None
    for m in _ENC_WORD_ONE.finditer(run):
        cs, kind, data = m.group(1).lower(), m.group(2).upper(), m.group(3)
        try:
            raw = (base64.b64decode(data + "=" * (-len(data) % 4)) if kind == "B"
                   else quopri.decodestring(data.replace("_", " ").encode("ascii"), header=False))
            out.append(raw.decode(cs))
        except Exception:
            return None
        charset = charset or cs
    return "".join(out), charset or "utf-8"


def _decode_b64_token(tok: str) -> tuple[str, str, bool] | None:
    """Base64 の語を戻して (元の文字, 文字コード, URL向けの形か) を返す。文字として読めなければ None"""
    url = "-" in tok or "_" in tok
    t = tok.rstrip("=")
    try:
        raw = base64.b64decode((t.replace("-", "+").replace("_", "/") if url else t) + "=" * (-len(t) % 4),
                               validate=True)
    except Exception:
        return None
    wrap = ""
    if raw[:2] == b"\x1f\x8b" or (len(raw) > 2 and raw[0] == 0x78 and (raw[0] * 256 + raw[1]) % 31 == 0):
        # 圧縮してから Base64 にしたもの（ログ・設定の H4sI…・eJ…。118周目）
        import gzip
        import zlib
        try:
            raw, wrap = (gzip.decompress(raw), "gzip+") if raw[:2] == b"\x1f\x8b" else (zlib.decompress(raw), "zlib+")
        except Exception:  # noqa: BLE001
            return None
    for enc in ("utf-8", "cp932", "utf-16"):
        if enc == "utf-16":  # UTF-16 で書いてから Base64 にしたもの（Windows の設定・PowerShell 等。118周目）
            if len(raw) % 2 or len(raw) < 4:
                continue
            enc = ("utf-16-le" if raw[:2] != b"\xfe\xff" else "utf-16-be") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") \
                else "utf-16-le"
        try:
            plain = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        if plain.isprintable() or all(c.isprintable() or c in "\r\n\t" for c in plain):
            return plain, wrap + enc, url
    return None


def _encode_b64_payload(new: str, enc: str) -> bytes:
    """_decode_b64_token の文字コード（圧縮の印つき）で書き直したバイト列"""
    wrap, _, cs = enc.rpartition("+")
    try:
        raw = new.encode(cs)
    except (UnicodeEncodeError, LookupError):
        raw = new.encode("utf-8")
    if wrap == "gzip":
        import gzip
        raw = gzip.compress(raw, mtime=0)
    elif wrap == "zlib":
        import zlib
        raw = zlib.compress(raw)
    return raw


# バイトや文字の番号を並べて書いた値（81周目まで残っていた）:
#   \xe9\x88\xb4（Python のバイト列の表示・ログ）、\351\210\264（8進数）、=E9=88=B4（メールの quoted-printable）、
#   E988B4E69CA8（16進数のダンプ）、%u9234（古い JavaScript の escape()）、U+9234（文字の番号）
# 戻して照合し、一致したら置き換えた結果を同じ形で書き直す
_BYTE_FORMS = {
    "pyx": (re.compile(r"(?:\\x[0-9a-fA-F]{2}|[\w\-.~])*(?:\\x[0-9a-fA-F]{2}){2}(?:\\x[0-9a-fA-F]{2}|[\w\-.~])*"),
            re.compile(r"\\x([0-9a-fA-F]{2})")),
    "oct": (re.compile(r"(?:\\[0-3][0-7]{2}|[\w\-.~])*(?:\\[0-3][0-7]{2}){2}(?:\\[0-3][0-7]{2}|[\w\-.~])*"),
            re.compile(r"\\([0-3][0-7]{2})")),
    "qp": (re.compile(r"(?:=[0-9A-F]{2}|=\r?\n|[\w\-.~])*(?:=[0-9A-F]{2}){2}(?:=[0-9A-F]{2}|=\r?\n|[\w\-.~])*"),
           re.compile(r"=([0-9A-F]{2})")),
    "hex": (re.compile(r"(?<![0-9A-Za-z])(?:[0-9A-Fa-f]{2}){4,}(?![0-9A-Za-z])"), None),
}
_CODEPOINT_FORMS = {
    "pctu": re.compile(r"(?:%u[0-9A-Fa-f]{4})+"),
    "uplus": re.compile(r"U\+[0-9A-Fa-f]{4,5}(?:[ ,]?U\+[0-9A-Fa-f]{4,5})*"),
}


def _byte_form_bytes(kind: str, token: str) -> bytes | None:
    if kind == "hex":
        return bytes.fromhex(token)
    esc = _BYTE_FORMS[kind][1]
    out, last = bytearray(), 0
    if kind == "qp":
        token = re.sub(r"=\r?\n", "", token)
    for m in esc.finditer(token):
        out += token[last:m.start()].encode("ascii", "ignore")
        out.append(int(m.group(1), 8 if kind == "oct" else 16))
        last = m.end()
    out += token[last:].encode("ascii", "ignore")
    return bytes(out)


def _byte_form_encode(kind: str, raw: bytes, upper: bool) -> str:
    if kind == "hex":
        h = raw.hex()
        return h.upper() if upper else h
    out = []
    for b in raw:
        if kind != "hex" and (chr(b).isalnum() or chr(b) in "_-.~") and b < 0x80:
            out.append(chr(b))
        elif kind == "pyx":
            out.append(f"\\x{b:02X}" if upper else f"\\x{b:02x}")
        elif kind == "oct":
            out.append(f"\\{b:03o}")
        else:
            out.append(f"={b:02X}")
    return "".join(out)


def _byte_form_plains(kind: str, token: str) -> list[tuple[str, str]]:
    raw = _byte_form_bytes(kind, token)
    if not raw or raw.isascii():
        return []
    out = []
    for enc in _PCT_ENCODINGS:
        try:
            plain = raw.decode(enc)
        except UnicodeDecodeError:
            continue
        if all(c.isprintable() or c in "\r\n\t" for c in plain):
            out.append((plain, enc))
        if enc == "utf-8":
            break
    return out


def _codepoint_plain(token: str) -> str | None:
    try:
        return "".join(chr(int(h, 16)) for h in re.findall(r"(?:%u|U\+)([0-9A-Fa-f]{4,5})", token))
    except ValueError:
        return None


def _byte_form_texts(text: str) -> list[str]:
    """検査用: バイト・文字の番号で書かれた値を戻した文字"""
    out = []
    for kind, (tok, _) in _BYTE_FORMS.items():
        if kind == "pyx" and "\\x" not in text or kind == "oct" and "\\" not in text or kind == "qp" and "=" not in text:
            continue
        for m in tok.finditer(text):
            out += [p for p, _ in _byte_form_plains(kind, m.group(0))]
    for tok in _CODEPOINT_FORMS.values():
        for m in tok.finditer(text):
            p = _codepoint_plain(m.group(0))
            if p:
                out.append(p)
    return out


def _encoded_tokens_matching(text: str, rules: list[MaskRule]) -> list[str]:
    """戻すと値に一致する、メールの件名の形・Base64 の語・バイトや文字の番号の並び（PDFで並びごと黒塗りする用）"""
    out = []
    if "%" in text:  # URLの %E9%88%B4…（Shift_JIS 等も）
        for m in _PCT_TOKEN.finditer(text):
            if any(r.pattern.search(p) for p, _ in _pct_decodings(m.group(0)) for r in rules):
                out.append(m.group(0))
    if _ANY_ESCAPE.search(text):  # 文字として書いた \u9234・&#37428;
        dec, spans = _escaped_char_map(text)
        for r in rules:
            for m in r.pattern.finditer(dec):
                if m.end() > m.start() and any(spans[i][1] - spans[i][0] > 1 for i in range(m.start(), m.end())):
                    out.append(text[spans[m.start()][0]:spans[m.end() - 1][1]])
    for m in _ENC_WORD_RUN.finditer(text) if "=?" in text else ():
        dec = _decode_enc_word_run(m.group(0))
        if dec and any(r.pattern.search(dec[0]) for r in rules):
            out.append(m.group(0))
    for m in _B64_TOKEN.finditer(text):
        dec = _decode_b64_token(m.group(0))
        if dec and any(r.pattern.search(dec[0]) for r in rules):
            out.append(m.group(0))
    for m in _PUNY_LABEL.finditer(text) if "-" in text else ():
        plain = _puny_plain(m.group(0))
        if plain and any(r.pattern.search(plain) for r in rules):
            out.append(m.group(0))
    for kind, (tok, _) in _BYTE_FORMS.items():
        for m in tok.finditer(text):
            if any(r.pattern.search(p) for p, _ in _byte_form_plains(kind, m.group(0)) for r in rules):
                out.append(m.group(0))
    for tok in _CODEPOINT_FORMS.values():
        for m in tok.finditer(text):
            p = _codepoint_plain(m.group(0))
            if p and any(r.pattern.search(p) for r in rules):
                out.append(m.group(0))
    return out


def _mask_byte_forms(text: str, rules: list[MaskRule]) -> tuple[str, int]:
    total = 0
    for kind, (tok, _) in _BYTE_FORMS.items():
        if kind == "pyx" and "\\x" not in text or kind == "oct" and "\\" not in text or kind == "qp" and "=" not in text:
            continue

        def fix(m, kind=kind):
            nonlocal total
            token = m.group(0)
            for plain, enc in _byte_form_plains(kind, token):
                new, n = apply_rules(plain, rules)
                if not n:
                    continue
                total += n
                try:
                    raw = new.encode(enc)
                except UnicodeEncodeError:
                    raw = new.encode("utf-8")
                return _byte_form_encode(kind, raw, not re.search(r"[a-f]", token.replace("\\x", "")))
            return token

        text = tok.sub(fix, text)
    for kind, tok in _CODEPOINT_FORMS.items():

        def fix_cp(m, kind=kind):
            nonlocal total
            plain = _codepoint_plain(m.group(0))
            if not plain:
                return m.group(0)
            new, n = apply_rules(plain, rules)
            if not n:
                return m.group(0)
            total += n
            sep = " " if kind == "uplus" and " " in m.group(0) else ""
            return sep.join((f"%u{ord(c):04X}" if kind == "pctu" else f"U+{ord(c):04X}") for c in new)

        text = tok.sub(fix_cp, text)
    return text, total


# 日本語のドメイン名（瑞穂野ケミカル.jp）は、URL・メールアドレスでは xn--lckl2lybv868csnhv36b.jp の形になる（86周目まで残っていた）
_PUNY_LABEL = re.compile(r"(?<![\w-])[xX][nN]--[a-zA-Z0-9-]+")


def _puny_plain(label: str) -> str | None:
    try:
        return label[4:].encode("ascii").decode("punycode")
    except Exception:  # noqa: BLE001
        return None


def _puny_encode(text: str) -> str:
    return "xn--" + text.encode("punycode").decode("ascii")


def _encoded_plains(text: str) -> list[str]:
    """テキストの中のメールの形・Base64 の語を戻した文字（検査用）"""
    out = []
    if "=?" in text:
        for m in _ENC_WORD_RUN.finditer(text):
            dec = _decode_enc_word_run(m.group(0))
            if dec:
                out.append(dec[0])
    for m in _B64_TOKEN.finditer(text):
        dec = _decode_b64_token(m.group(0))
        if dec:
            out.append(dec[0])
    out += _byte_form_texts(text)
    if "-" in text:
        out += [p for p in (_puny_plain(m.group(0)) for m in _PUNY_LABEL.finditer(text)) if p]
    return out


def _mask_encoded_words(text: str, rules: list[MaskRule]) -> tuple[str, int]:
    """メールの形（=?…?=）・Base64 の語を戻して照合し、一致したら置き換えて同じ形に書き直す"""
    total = 0

    def fix_mime(m):
        nonlocal total
        dec = _decode_enc_word_run(m.group(0))
        if not dec:
            return m.group(0)
        new, n = apply_rules(dec[0], rules)
        if not n:
            return m.group(0)
        total += n
        cs = dec[1]
        try:
            raw = new.encode(cs)
        except (UnicodeEncodeError, LookupError):
            cs, raw = "utf-8", new.encode("utf-8")
        return f"=?{cs.upper()}?B?{base64.b64encode(raw).decode('ascii')}?="

    def fix_b64(m):
        nonlocal total
        tok = m.group(0)
        dec = _decode_b64_token(tok)
        if not dec:
            return tok
        new, n = apply_rules(dec[0], rules)
        if not n:
            return tok
        total += n
        raw = _encode_b64_payload(new, dec[1])
        enc = base64.urlsafe_b64encode(raw) if dec[2] else base64.b64encode(raw)
        enc = enc.decode("ascii")
        return enc if tok.endswith("=") else enc.rstrip("=")

    if "=?" in text:
        text = _ENC_WORD_RUN.sub(fix_mime, text)
    def fix_puny(m):
        nonlocal total
        plain = _puny_plain(m.group(0))
        if not plain:
            return m.group(0)
        new, n = apply_rules(plain, rules)
        if not n:
            return m.group(0)
        total += n
        return _puny_encode(new)

    if "-" in text:  # 日本語のドメイン名（xn--…）。Base64 の語より先に戻す
        text = _PUNY_LABEL.sub(fix_puny, text)
    text = _B64_TOKEN.sub(fix_b64, text)
    text, n = _mask_byte_forms(text, rules)
    return text, total + n


# CSV の列の区切り（, と、前後の空白・囲みの "）。値が列をまたぐ（姓,名）ときに、文字の間に入る
_CSV_SEP = r'[ \t]*"?[ \t]*,[ \t]*"?[ \t]*'
_CSV_SEP_RE = re.compile(_CSV_SEP)
# Markdown の表の列の区切り（| 鈴木 | 一郎 |）
_MD_CELL_SEP = r"[ \t]*(?<!\\)\|[ \t]*"
# JSON の続く2つの文字の値（{"姓": "鈴木", "名": "一郎"} / ["鈴木", "一郎"]）。値の終わりの " から、
# 次の項目の名前と : を挟んで、次の値の始まりの " まで（利用者の決定 2026-12-13: 両方消す）
_JSON_VALUE_SEP = r'"\s*,\s*(?:"(?:[^"\\\n]|\\.)*"\s*:\s*)?"'
_COL_SEPS = {".csv": _CSV_SEP, ".md": _MD_CELL_SEP, ".json": _JSON_VALUE_SEP}


def _csv_split_rules(rules: list[MaskRule], sep: str = _CSV_SEP) -> list[MaskRule]:
    """値そのもののルールを、文字の間に列の区切りが入っても一致する形にする（CSV・Markdown の表）"""
    joiner = f"{_VS_OPT}{_SPACE_CLASS}*"
    out = []
    for r in rules:
        if not r.literal or joiner not in r.pattern.pattern:
            continue
        pat = r.pattern.pattern.replace(joiner, f"{_VS_OPT}(?:{sep}|{_SPACE_CLASS}*)")
        try:
            out.append(MaskRule(pattern=_derived_pattern(r.pattern, re.compile(pat)), label=r.label, literal=True))
        except re.error:
            continue
    return out


def _mask_csv_split_values(text: str, rules: list[MaskRule], sep: str = _CSV_SEP) -> tuple[str, int]:
    """CSV・Markdown の表で列に分けて入れた値（鈴木,一郎 / | 鈴木 | 一郎 |）を置き換える。
    列がずれないよう、区切りは残して先の列にラベルを入れ、後の列を空にする"""
    total = 0
    sep_re = re.compile(sep)
    for rule in _csv_split_rules(rules, sep):
        def fix(m):
            nonlocal total
            seps = sep_re.findall(m.group(0))
            if not seps:
                return m.group(0)
            total += 1
            return rule.label + "".join(x.strip(" \t") if sep == _CSV_SEP else x for x in seps)
        text = rule.pattern.sub(fix, text)
    return text, total


def mask_text_file(input_path: Path, output_path: Path, rules: list[MaskRule]) -> int:
    suffix = input_path.suffix.lower()
    text, enc, bom = _read_text_bytes(input_path.read_bytes())
    text = _unescape_text_for(text, suffix)
    new_text, count = apply_rules(text, rules)
    new_text, n = _mask_pct_encoded(new_text, rules)
    count += n
    # HTML の中のスクリプト・スタイルの \u9234 / \9234、JSON の中に文字列として入れた JSON の \\u9234（117周目）も
    new_text, n = _mask_escaped_values(new_text, rules)
    count += n
    new_text, n = _mask_encoded_words(new_text, rules)  # メールの件名の形・Base64 の語
    count += n
    if suffix in _COL_SEPS:  # 列に分けて入れた値（姓,名 / Markdown の表）
        new_text, n = _mask_csv_split_values(new_text, rules, _COL_SEPS[suffix])
        count += n
    if suffix == ".md":
        new_text, n = _apply_markup_rules(new_text, rules, markdown=True)
        count += n
    if suffix in _MARKUP_SUFFIXES:
        new_text, n = _apply_markup_rules(new_text, rules)
        count += n
        new_text = _strip_html_local_paths(new_text)
        _warn_html_embedded_images(new_text)
    output_path.write_bytes(_encode_text_like(new_text, enc, bom))
    return count


# HTML のリンク先・画像の場所のうち、手元・共有フォルダーの絶対パス（Word が書き出した HTML 等）
_HTML_URL_ATTR = re.compile(r"""(\s(?:href|src|background|action|data|poster)\s*=\s*)(["'])([^"']*)\2""", re.I)
_LOCAL_ABS = re.compile(r"(?i)^(?:file:|[a-z]:[\\/]|\\\\|//[^/])")
_HTML_DATA_IMAGE = re.compile(r"""(?i)(?:src\s*=\s*["']?|url\(\s*["']?)data:image/""")


def _strip_html_local_paths(text: str) -> str:
    """Office と同じく、手元・共有フォルダーのパス（C:\\Users\\<ユーザー名>\\…、\\\\サーバー\\…、file:）を
    ファイル名だけにする。相対パス（spec.files/image001.png）・Web のリンクは変えない"""
    import html as _html
    count = 0

    def fix(m):
        nonlocal count
        target = _html.unescape(m.group(3))
        if not _LOCAL_ABS.match(target):
            return m.group(0)
        base = _local_target_basename(target)
        if base is None:
            return m.group(0)
        count += 1
        return m.group(1) + m.group(2) + base + m.group(2)

    new = _HTML_URL_ATTR.sub(fix, text)
    if count:
        _warn(f"リンク先・画像の場所に入っていた手元・共有フォルダーの場所（{count}件）を取り除きました"
              "（Windowsのユーザー名やフォルダー名が入るため。ファイル名だけ残します）")
    return new


def _warn_html_embedded_images(text: str) -> None:
    n = len(_HTML_DATA_IMAGE.findall(text))
    if n:
        _warn(f"HTML に直接埋め込まれた画像（{n}件）は、写っている内容を検査・マスクできないため、そのまま残っています。"
              "内容を確認し、必要なら元のファイルで削除してください")


# ---------- PDF ----------

# ---- PDFのレイヤー（オプションコンテンツ） ----
# 図面PDFは「表示を切り替えられる層」を持つことがある。非表示の層の文字は、
# 普通に読むと出てこないので検索にも黒塗りにも掛からず、そのまま残ってしまう
# （層を表示に切り替えれば誰でも読める）。一覧に載っていない層や、印刷したときだけ
# 出る層もある。処理の間はレイヤーの定義ごと外して全部を表示扱いにし、
# マスク結果を保存する前に元の定義を戻す。

def _open_pdf_all_layers(source):
    """全レイヤーを表示扱いにして開く。戻り値: (doc, 元のレイヤー定義 or None)"""
    import fitz
    doc = fitz.open(stream=source, filetype="pdf") if isinstance(source, (bytes, bytearray)) \
        else fitz.open(str(source))
    try:
        cat = doc.pdf_catalog()
        kind, value = doc.xref_get_key(cat, "OCProperties")
    except Exception:  # noqa: BLE001 壊れたPDF等。レイヤーは扱わない
        return doc, None
    if kind == "null":
        return doc, None
    doc.xref_set_key(cat, "OCProperties", "null")
    data = doc.tobytes()  # 番号を振り直さないので、戻す定義の参照先はそのまま有効
    doc.close()
    return fitz.open(stream=data, filetype="pdf"), value


def _warn_pdf_hidden_layers(input_path, all_layers_doc) -> None:
    """非表示のレイヤー（普通に開くと出ない層）に文字があることを知らせる（104周目。利用者の決定:
    見えない文字は知らせるだけ）。中の文字もマスクの対象だが、見て確かめられない"""
    import fitz
    pages, chars = [], 0
    try:
        with (fitz.open(stream=input_path, filetype="pdf") if isinstance(input_path, (bytes, bytearray))
              else fitz.open(str(input_path))) as shown:
            for i, page in enumerate(all_layers_doc):
                n = len("".join(page.get_text().split())) - len("".join(shown[i].get_text().split()))
                if n > 0:
                    pages.append(i + 1)
                    chars += n
    except Exception:  # noqa: BLE001
        return
    if pages:
        _warn(f"普通に開くと表示されないレイヤー（層）に文字があります（{chars}文字）。層を表示に切り替えれば読めます。"
              "中の文字もマスクの対象ですが、見て確認できないので、マスクする値の入力し忘れが無いか候補の一覧で"
              f"確かめてください（ページ {_page_list(pages)}）")


def _restore_pdf_layers(doc, original):
    if original:
        doc.xref_set_key(doc.pdf_catalog(), "OCProperties", original)


def extract_pdf_images(pdf_bytes: bytes) -> list[dict]:
    """PDF内の画像を抽出してbase64サムネイル付きで返す"""
    try:
        import fitz
    except ImportError:
        return []
    try:
        from PIL import Image as PilImage
        import io, base64
    except ImportError:
        return []

    doc, _ = _open_pdf_all_layers(pdf_bytes)  # 非表示レイヤーの文字・画像も候補に出す
    seen: set[int] = set()
    result = []

    for page in doc:
        for img in page.get_images():
            xref = img[0]
            if xref in seen:
                continue
            seen.add(xref)
            try:
                img_data = doc.extract_image(xref)
                pil = PilImage.open(io.BytesIO(img_data["image"]))
                pil.thumbnail((120, 120))
                buf = io.BytesIO()
                pil.save(buf, format="PNG")
                b64 = base64.b64encode(buf.getvalue()).decode()
                result.append({
                    "xref": xref,
                    "width": img_data["width"],
                    "height": img_data["height"],
                    "thumbnail": f"data:image/png;base64,{b64}",
                })
            except Exception:
                pass

    doc.close()
    return result


def extract_page_text_candidates(pdf_bytes: bytes, page_num: int = 0) -> list[dict]:
    """指定ページのテキストを行単位で抽出し、座標付きで返す（重複除去・短行除外）"""
    try:
        import fitz
    except ImportError:
        return []

    doc, _ = _open_pdf_all_layers(pdf_bytes)  # 非表示レイヤーの文字・画像も候補に出す
    if page_num >= len(doc):
        doc.close()
        return []

    page = doc[page_num]
    data = page.get_text("dict")
    doc.close()

    seen: set[str] = set()
    results: list[dict] = []

    for block in data.get("blocks", []):
        if block.get("type") != 0:  # テキストブロック以外はスキップ
            continue
        for line in block.get("lines", []):
            text = "".join(span["text"] for span in line.get("spans", [])).strip()
            if len(text) < 2 or text in seen:
                continue
            seen.add(text)
            bbox = line["bbox"]  # (x0, y0, x1, y1)
            results.append({
                "text": text,
                "bbox": list(bbox),
                "page": page_num,
            })

    return results


# 主要な日本人の姓（個人名の推定候補検出用。網羅ではなく代表的なもののみ）
_COMMON_SURNAMES = [
    "佐藤", "鈴木", "高橋", "田中", "渡辺", "伊藤", "山本", "中村", "小林", "加藤",
    "吉田", "山田", "佐々木", "山口", "松本", "井上", "木村", "林", "斉藤", "斎藤",
    "清水", "山崎", "森", "池田", "橋本", "阿部", "石川", "前田", "藤田", "小川",
    "岡田", "後藤", "長谷川", "村上", "近藤", "石井", "坂本", "遠藤", "青木", "藤井",
    "西村", "福田", "太田", "三浦", "岡本", "松田", "中川", "中野", "原田", "小野",
    "田村", "竹内", "金子", "和田", "中山", "石田", "上田", "森田", "柴田", "菅原",
    "酒井", "工藤", "横山", "宮崎", "宮本", "内田", "高木", "安藤", "谷口", "大野",
    "丸山", "今井", "高田", "藤本", "武田", "上野", "杉山", "増田", "小島", "村田",
    "平野", "千葉", "岩崎", "松尾", "菊地", "野口", "松井", "梅田", "山下", "新井",
    "杉本", "野村", "小山", "水野", "浜田", "北村", "秋山", "大塚", "西田", "服部",
    "小泉", "小池", "谷", "望月", "河野", "荒木", "本田", "落合", "浅野", "松岡",
    "植田", "永井", "大西", "久保", "小松", "岸本", "宮城", "斎木", "須藤", "堀",
    "篠原", "熊谷", "宇野", "牧野", "上原", "石橋", "村田", "白石", "高野", "河合",
    "北川", "森本", "田口", "大橋", "三宅", "村松", "馬場", "岸田", "森下", "白井",
    "西山", "堀内", "戸田", "岩本", "植村", "板垣", "小森", "沢田", "宮田", "村岡",
    "重松", "深田", "南", "北野", "西川", "東", "桜井", "柳沢", "柳原", "柴崎",
    "菅野", "菅井", "須田", "笹川", "笹本", "笠原", "小笠原", "小早川", "小山田", "小関",
    "神谷", "神田", "神戸", "神山", "石塚", "石黒", "石渡", "岩田", "岩下", "岩井",
    "秋元", "秋田", "安田", "安達", "阿部", "青山", "青柳", "赤松", "浅井", "浅田",
    "荒井", "有馬", "生田", "五十嵐", "池上", "池谷", "石岡", "泉", "磯部", "市川",
    "一色", "伊東", "稲垣", "稲葉", "井田", "井関", "岩瀬", "岩橋", "植木", "上村",
    "宇都宮", "梅原", "梅本", "遠山", "大石", "大川", "大久保", "大倉", "大坂", "大澤",
    "大島", "大谷", "大槻", "大平", "大森", "大山", "岡崎", "岡野", "岡部", "小笠",
    "奥山", "奥村", "尾崎", "尾形", "尾上", "角田", "梶原", "梶山", "片岡", "片桐",
    "勝又", "勝田", "加瀬", "門脇", "金井", "金沢", "金田", "金森", "上條", "唐沢",
    "河原", "河村", "菊池", "岸", "北条", "喜多", "木下", "北原", "北山", "木下",
    "楠", "熊倉", "久米", "栗原", "栗田", "小出", "小柳", "小澤", "駒沢", "小林",
    "斎木", "境", "阪本", "崎山", "笹原", "佐野", "佐久間", "沢井", "重田", "篠田",
    "柴山", "島田", "島崎", "清川", "須賀", "杉江", "杉浦", "杉田", "須永", "関口",
    "妹尾", "曽根", "高垣", "高城", "高瀬", "高柳", "高山", "滝沢", "武井", "竹下",
    "田島", "田代", "田沢", "田端", "田畑", "田辺", "田淵", "玉井", "玉川", "千田",
    "築山", "土屋", "堤", "手塚", "寺尾", "寺田", "寺島", "戸川", "土肥", "冨田",
    "冨永", "豊田", "永田", "長沼", "永野", "中井", "中尾", "永岡", "永島", "中嶋",
    "中西", "永瀬", "中谷", "中津", "中根", "中原", "中丸", "中森", "永山", "夏目",
    "難波", "西尾", "西岡", "西田", "西野", "西堀", "西脇", "布施", "沼田", "根本",
    "野沢", "野田", "野中", "野々村", "萩原", "橋口", "橋詰", "長谷部", "畑中", "服部",
    "浜口", "浜崎", "早川", "林田", "原口", "原島", "半田", "東海林", "樋口", "肥田",
    "菱田", "平井", "平田", "平沼", "深沢", "福井", "福岡", "福島", "福原", "藤井",
    "藤岡", "藤木", "藤崎", "藤沢", "藤野", "藤原", "船橋", "古川", "古田", "細川",
    "細野", "堀田", "堀口", "本間", "前川", "前野", "牧田", "町田", "松浦", "松崎",
    "松永", "松原", "松山", "丸田", "三上", "水谷", "溝口", "三田", "湊", "南野",
    "宮沢", "宮下", "宮武", "向井", "村山", "元木", "森岡", "森谷", "森山", "門田",
    "矢野", "柳", "山内", "山岡", "山川", "山北", "山越", "山根", "山之内", "山室",
    "山室", "湯浅", "横田", "横川", "吉川", "吉岡", "吉沢", "吉村", "米田", "渡部",
]
# 重複除去 + 長い姓を優先してマッチさせる（例: 「山之内」が「山内」等の部分一致で切れないように）
_SURNAMES_UNIQUE = sorted(dict.fromkeys(_COMMON_SURNAMES), key=len, reverse=True)
_SURNAME_ALT = "|".join(_SURNAMES_UNIQUE)
# 姓のみで記載されたケースの検出用。1文字姓（森・林・東・南・谷 等）は普通名詞や
# 地名と紛れて誤検出が多すぎるため、2文字以上の姓に限定する。
_SURNAME_MULTICHAR_ALT = "|".join(s for s in _SURNAMES_UNIQUE if len(s) >= 2)

# 会社名の構成文字（漢字・カタカナ・半角全角英数字・記号のみ。\w は日本語の助詞(ひらがな)も
# 「単語文字」とみなすため使わない。含めると「〇〇株式会社が受注した」の「が受注した」まで
# 巻き込んで一致してしまう）
_NAME_CHARS = r"一-龥ァ-ヶーA-Za-z0-9・\-－～（）()"

# 敬称（様・御中）の直前から名前として遡ってよい文字。ひらがなを含めないことで
# 「〜について〇〇様」の助詞部分で止まり、名前だけを取り出せる。
_HONORIFIC_TARGET_CHARS = r"一-龥ァ-ヶーA-Za-z0-9＆&・"
# 「仕様」「同様」「多様」「模様」「一様」等、様が付く一般語の直前文字。
# これらで終わる文字列は人名・会社名ではないため候補にしない。
_SAMA_EXCLUDE_TAIL = r"仕同多模一異神王"

# 氏名の直後に付く役職・敬称。これらを名前の一部として取り込むと
# 「遠藤課長」のような複合語が候補になり、チェックしてもその表記の箇所しか
# 消えず、姓だけで書かれた大多数のセルが残ってしまう。名前の切れ目として扱う。
_TITLE_SUFFIXES = [
    "課長代理", "部長代理", "工場長", "取締役", "代表", "社長", "専務", "常務",
    "本部長", "事業部長", "部長", "次長", "課長", "係長", "室長", "所長", "店長",
    "主任", "主査", "主幹", "班長", "組長", "監督", "技師", "技士", "博士",
    "先生", "殿", "様", "氏", "君", "さん", "担当", "御中", "宛て", "宛",
]
_TITLE_ALT = "|".join(sorted(_TITLE_SUFFIXES, key=len, reverse=True))

# 住所の後ろに空白を挟んで続くビル名（「… 1-2-3 丸の内ビル5F」）。住所と同じく所在地を示す。
# ひらがな・数字で始まるもの（文の続き・電話番号）や TEL/FAX の見出しは取り込まない
_ADDR_BUILDING_TAIL = (r"(?:[ 　]+(?!TEL|FAX|ＴＥＬ|ＦＡＸ|Tel|電話|〒)"
                       r"[^\s、。,，ぁ-ん0-9０-９:：][^\s、。,，:：ぁ-ん]{1,29})?")
# 名前にひらがなが入る市（「さいたま市」）。都道府県を書かない住所で、市の名前の途中から拾わないため
_KANA_CITY = ("(?:さいたま|つくばみらい|つくば|ひたちなか|いわき|かすみがうら|あきる野|みどり|みよし|うるま"
              "|えびの|いちき串木野|南さつま|さくら|あさぎり|むかわ|ニセコ|せたな|にかほ|かほく|あわら|おいらせ"
              "|みなかみ|ときがわ|みやき|たつの|つがる|むつ|かつらぎ|みやま|うきは|いすみ|南あわじ|しまなみ)")

# スキャン用パターン（会社名・住所は新規、その他は既存パターンから値を拾う）
# 末尾に (?P<v>...) のような明示グループがある場合はその部分のみ、なければ全体一致を候補値とする
SCAN_PATTERNS = [
    ("会社名", rf"(?:株式会社|有限会社|合同会社|合資会社|合名会社"
               rf"|一般社団法人|公益社団法人|一般財団法人|公益財団法人|特定非営利活動法人|独立行政法人)"
               rf"[{_NAME_CHARS}]{{1,30}}"),
    ("会社名", rf"[{_NAME_CHARS}]{{2,30}}(?:株式会社|有限会社|合同会社)"),
    # (株)(有) 等の略記（前株・後株どちらも。全角/半角カッコと㈱㈲の合字ライゲーションに対応）
    ("会社名(略記)", rf"(?:\(株\)|（株）|㈱|\(有\)|（有）|㈲|\(同\)|（同）)[{_NAME_CHARS}]{{1,30}}"),
    ("会社名(略記)", rf"[{_NAME_CHARS}]{{2,30}}(?:\(株\)|（株）|㈱|\(有\)|（有）|㈲|\(同\)|（同）)"),
    ("会社名", r"\b[A-Z][A-Za-z0-9&.,\-' ]{1,40}(?:Corporation|Corp\.?|Incorporated|Inc\.?|Co\.,?\s*Ltd\.?|LLC|K\.K\.)"),
    # 法人格が付かない社名（例: 日東工業・〇〇電機・〇〇製作所）。日本の製造業では
    # 取引先を法人格抜きで書くことが多く、上の株式会社系パターンでは拾えない。
    # 直前がひらがなの場合は文章の途中なので除外する（「板金工業」等の誤検出を抑える）。
    ("会社名(業種語尾)",
     rf"(?<![ぁ-ん]) [{_HONORIFIC_TARGET_CHARS}]{{2,12}}"
     rf"(?:工業|電機|電気|製作所|工作所|鉄工所|精機|機械|産業|技研|工機|製鋼|化成|商会|商事|樹脂|金属)"
     .replace(" ", "")),
    # 法人格を付けずに書く社名のうち、電設・建設や「〜ケミカル」「〜エンジニアリング」で終わるもの。
    # 頭が一般の技術語（制御システム・監視システム）のものは scan_text_candidates で除く
    ("会社名(業種語尾)",
     rf"(?<![ぁ-んァ-ヶー一-龥])[一-龥々ァ-ヶー]{{2,10}}?"
     rf"(?:電設|電工|設備工業|建設|工務店|化学|製薬|電子|物産|エンジニアリング|ケミカル|テクノロジー|テクノ"
     rf"|システムズ|プラント|マシナリー|エレクトロニクス|インダストリー|ファクトリー|ソリューションズ)"
     rf"(?![ぁ-んァ-ヶー一-龥])"),
    # 工場・事業所の名前（「瑞穂野ケミカル 大宮工場」）。どこの拠点かが分かる
    ("事業所名",
     rf"(?<![一-龥々0-9０-９])[一-龥々]{{2,4}}?(?:工場|事業所|営業所|研究所|支店|支社|物流センター)(?![一-龥])"),
    ("住所",   r"(?:北海道|東京都|大阪府|京都府|神奈川県|埼玉県|千葉県|愛知県|福岡県|兵庫県"
               r"|静岡県|茨城県|広島県|宮城県|新潟県|長野県|岐阜県|栃木県|群馬県|岡山県"
               r"|三重県|熊本県|鹿児島県|山口県|愛媛県|長崎県|奈良県|青森県|岩手県|大分県"
               r"|石川県|山形県|富山県|秋田県|香川県|和歌山県|山梨県|福島県|徳島県|高知県"
               r"|島根県|宮崎県|鳥取県|福井県|佐賀県|沖縄県)"
               r"[\S]{1,60}(?:市|区|町|村)[\S]{1,40}" + _ADDR_BUILDING_TAIL),
    # 都道府県を書かない住所（「千代田区丸の内1-2-3」「横浜市港北区新横浜2-5-10」）。
    # 番地は「1-2」「1丁目」「264番地」のように区切りまで要ることにする（「都市計画2号機」等を拾わない）
    ("住所",   r"(?<![一-龥ァ-ヶーぁ-ん])(?:[一-龥]{2,3}[都道府県][一-龥ぁ-んァ-ヶー]{1,6}|" + _KANA_CITY + r"|[一-龥]{1,5})(?:市|区|郡)(?:[一-龥]{1,5}(?:区|町|村))?"
               # 町名。京都の通り名（「烏丸通御池下る虎屋町」）は上る・下る・西入る等のひらがなを含む
               r"(?:[一-龥ァ-ヶーの]|上る|下る|西入る?|東入る?|上ル|下ル|西入ル|東入ル){1,16}?"
               # 番地。2つ目からの数は区切りの後だけ（区切りの無い「1 六本木ヒルズ」の『六』を番地にしない）
               r"[0-9０-９一二三四五六七八九十]+[ 　]*(?:丁目|番地|番|[\-－‐−])"
               r"(?:[ 　]*[0-9０-９一二三四五六七八九十]+(?:[ 　]*(?:丁目|番地|番|号|[\-－‐−])"
               r"(?:[ 　]*[0-9０-９一二三四五六七八九十]+(?:[ 　]*(?:丁目|番地|番|号|[\-－‐−])"
               r"(?:[ 　]*[0-9０-９一二三四五六七八九十]+(?:[ 　]*(?:号|番地?))?)?)?)?)?)?" + _ADDR_BUILDING_TAIL),
    # 数字の形の候補は、前後が英数字・ハイフンに続く場合は拾わない（注文番号・図番の一部を
    # 切り出さない。例: PO-2025-08812 の「025-0881」）。候補は最初からチェックされるため
    ("電話番号", r"(?<![0-9A-Za-z\-－])0\d{1,4}[\-－]\d{1,4}[\-－]\d{4}(?![0-9\-－])"),
    ("携帯番号", r"(?<![0-9A-Za-z\-－])0[789]0[\-－]\d{4}[\-－]\d{4}(?![0-9\-－])"),
    ("FAX番号",  r"FAX[：:\s]*0\d{1,4}[\-－]\d{1,4}[\-－]\d{4}"),
    ("メール",   r"[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}"),
    ("郵便番号", r"(?:〒|(?<![0-9A-Za-z\-－]))\d{3}[\-－]\d{4}(?![0-9\-－])"),
    ("IPアドレス", r"\b(?:192\.168|10\.\d{1,3}|172\.(?:1[6-9]|2\d|3[01]))\.\d{1,3}\.\d{1,3}\b"),
    # 会社のホームページ・社内サーバーの URL（ドメインから会社が分かる）。メールアドレスと違い形式ルールには
    # 入れていない（部品メーカーのカタログの URL まで黙って消さないよう、候補として見せて選んでもらう）
    ("URL", r"(?:https?://|(?<![A-Za-z0-9@.\-])www\.)[A-Za-z0-9][A-Za-z0-9.\-]*(?::\d+)?"
            r"(?:/[A-Za-z0-9\-._~%!$&'*+,;=:@/?#]*[A-Za-z0-9\-_~%&=/#])?"),

    # ---- ここから: 会社名/プロジェクト名/個人名など「形式のない自由記述」の推定候補 ----
    # ラベル一致（〇〇：△△ の△△部分を候補にする。誤検出が少なく精度が高い）
    ("会社名(ラベル)",     r"(?:客先名|お客様名|得意先名|貴社名|社名|発注者名?)[：:]\s*([^\n\r、。]{2,40})"),
    ("プロジェクト名(ラベル)", r"(?:件名|案件名|プロジェクト名|工事名|物件名|設備名)[：:]\s*([^\n\r、。]{2,60})"),
    # 担当者名は氏名しか入らないため、名前らしい文字だけに限定する
    # （[^、。]で貪欲に取ると「担当者名：変更内容」の形式で…」のような説明文を丸ごと拾う）
    # 「（担当 真壁）」のように空白で区切った書き方は、続くのがひらがな（「承認済み」）なら名前ではない
    ("担当者名(ラベル)",   rf"(?:担当者?|作成者|ご担当)[ 　]+([{_HONORIFIC_TARGET_CHARS}]{{1,4}})(?![{_HONORIFIC_TARGET_CHARS}ぁ-ん])"),
    ("担当者名(ラベル)",   rf"(?:担当者?名?|作成者|お客様担当|ご担当)[：:][ 　]*([{_HONORIFIC_TARGET_CHARS}]{{2,12}}(?:[ 　][{_HONORIFIC_TARGET_CHARS}]{{1,8}})?)"),

    # 本文・申込書の「氏名：綾瀬 真琴」「お名前：真壁 涼」
    ("個人名(氏名の欄)",
     r"(?<![一-龥々ァ-ヶーA-Za-z])(?:氏[ 　]?名|お?名前|ご芳名)[ 　]*[：:][ 　]*"
     r"([一-龥々ァ-ヶー・]{2,12}(?:[ 　][一-龥々ぁ-んァ-ヶー]{1,8})?)(?![一-龥々ァ-ヶー])"),
    # 「霧島 遥人 様」: 下の敬称の決まりは敬称の直前の語（名）だけを取る。姓と名を空白で分けた書き方は、姓から取る
    ("個人名(敬称)",
     r"(?m)(?:^|(?<=[\s　、。:：（(「｜|]))([一-龥々]{2,4}[ 　][一-龥々ぁ-んァ-ヶー]{1,4})(?=[ 　]*(?:様|殿|氏|さん|先生)(?![々式子方邸相]))"),

    # 敬称一致（会社名・個人名どちらにも付く）。
    # 敬称の直前から「名前らしい文字」だけを遡って取る。文中の助詞等(ひらがな)で
    # 止めないと「タッチパネルについて〇〇様」から『タッチパネルについて〇〇』を
    # 拾ってしまい、その1箇所しかマスクされない候補ができてしまう。
    # また「仕様」「同様」「様々」等の一般語を人名と誤認しないよう前後を除外する。
    ("会社名/個人名(御中)", rf"([{_HONORIFIC_TARGET_CHARS}]{{2,30}})[ 　]*御中"),
    ("会社名/個人名(様)",
     rf"([{_HONORIFIC_TARGET_CHARS}]{{2,15}})(?<![{_SAMA_EXCLUDE_TAIL}])[ 　]*様(?![々式子方邸相])"),

    # 姓の辞書一致による個人名推定（名は漢字/カタカナのみ対象とし、助詞等のひらがなを含めない。
    # 姓と名の間の全角/半角スペース区切り「鈴木　一郎」「鈴木 一郎」にも対応。誤検出あり・要確認）
    # 名の部分に役職・敬称(課長/様/氏 等)を取り込まないこと。取り込むと「遠藤課長」が
    # 候補になり、これは完全一致で消すため、姓だけで書かれた他のセルが全て残ってしまう。
    # 末尾も、続くのが役職・敬称ならそこで名前が終わったとみなす
    # （「鈴木一郎課長」から「鈴木一郎」を取り出すため）
    # 名の各文字位置で役職・敬称の始まりでないことを確認する。末尾だけ見ると
    # 「鈴木一郎様」の『様』まで名前に取り込んでしまうため。
    ("個人名(推定)",
     rf"(?<![一-龥々])(?:{_SURNAME_ALT})[ 　]?(?:(?!(?:{_TITLE_ALT}))[一-龥ァ-ヶー]){{1,3}}"
     # 名の後ろに長音が続くなら、名ではなくカタカナの語の途中（千葉センター → 「センタ」＋「ー」）
     rf"(?:(?=[ 　]?(?:{_TITLE_ALT}))|(?![一-龥ァ-ヶー]))"),

    # 姓のみの記載（管理台帳の担当者欄など、名を伴わず姓だけ書かれるケース）。
    # 上の「姓+名」パターンは名が最低1文字必要なため、姓だけのセルは候補に出ない。
    # 名が続く場合は上のパターンに任せるが、続くのが役職・敬称(課長/様 等)なら
    # それは名前ではないので、ここで姓だけを候補にする。
    # 1文字姓（森・林・東・南・谷 等）は普通名詞と紛れて誤検出が多すぎるため対象外。
    ("姓のみ(推定)",
     rf"(?<![一-龥々])(?:{_SURNAME_MULTICHAR_ALT})(?:(?=[ 　]?(?:{_TITLE_ALT}))|(?![ 　]?[一-龥ァ-ヶー]))"),
    # 辞書に無い姓でも、役職・敬称が続けば人の名前（「霧島課長」「綾瀬主任」「早乙女さん」）。
    # 「担当者様」「業者さん」のような一般の語は scan_text_candidates で除く
    ("個人名(役職・敬称)",
     rf"(?<![一-龥々])([一-龥々]{{2,3}})(?=[ 　]?(?:課長代理|部長代理|工場長|本部長|事業部長|課長|部長|次長|係長|室長|所長"
     rf"|主任|主査|主幹|班長|社長|専務|常務|取締役|さん|様|殿|氏|君|先生))"),
    # メールの名乗り（「瑞穂野ケミカルの霧島です」「生産技術部の霧島と申します」）
    ("個人名(名乗り)", r"(?:の|、|。|^)[ 　]*([一-龥々]{2,4})(?:[ 　][一-龥々]{1,3})?(?=です|と申します|でございます)"),
    # 氏名の後ろのかっこに書いたふりがな（「鈴木一郎（スズキ イチロウ）」）。申込書・名簿でよく書く。
    # 漢字の名前と同じ人を指すので、読みも候補にする
    ("個人名(ふりがな)",
     rf"(?:{_SURNAME_ALT})[ 　]?[一-龥々]{{0,3}}[ 　]*[（(][ 　]*([ァ-ヶー]{{2,8}}(?:[ 　・][ァ-ヶー]{{1,8}})?"
     rf"|[ぁ-ゖー]{{2,8}}(?:[ 　・][ぁ-ゖー]{{1,8}})?|[ｦ-ﾟ]{{2,10}}(?:[ 　・][ｦ-ﾟ]{{1,10}})?)[ 　]*[）)]"),
    # 「先日鈴木様」「本日佐藤さん」のように前に語が付いていても、敬称・役職が続く姓は拾う
    # （上の「様」のパターンは「先日鈴木」までを1つとして拾い、姓だけで書かれた所が残る）
    ("姓のみ(推定)",
     rf"(?<=[一-龥々])(?:{_SURNAME_MULTICHAR_ALT})(?=[ 　]?(?:様|さん|殿|氏|課長|部長|係長|主任|社長|専務|常務|所長|工場長))"),
]



# ---- 入力・選択された氏名と住所から、文書中の別の書き方も消すための補助 ----
# 氏名は文書の中で「鈴木様」「一郎さん」のように姓だけ・名だけで書かれることが多い。
# 住所は「1丁目2番3号」「1-2-3」、都道府県・市の省略、ビル名の有無で書き方が変わる。
# 入力された1つの書き方だけを消すと、残りの書き方がそのまま社外に出てしまう。

_PREFECTURE_RE = (r"(?:北海道|東京都|大阪府|京都府|神奈川県|埼玉県|千葉県|愛知県|福岡県|兵庫県"
                  r"|静岡県|茨城県|広島県|宮城県|新潟県|長野県|岐阜県|栃木県|群馬県|岡山県"
                  r"|三重県|熊本県|鹿児島県|山口県|愛媛県|長崎県|奈良県|青森県|岩手県|大分県"
                  r"|石川県|山形県|富山県|秋田県|香川県|和歌山県|山梨県|福島県|徳島県|高知県"
                  r"|島根県|宮崎県|鳥取県|福井県|佐賀県|沖縄県)")
_KANJI_DIGITS = "〇一二三四五六七八九"
_ADDR_NUM_CHARS = r"0-9０-９〇一二三四五六七八九十百"
_ADDR_SEP = r"(?:丁目|番地|番|号|の|[\-－‐‑‒–—―−ー])"


def _kanji_number(n: int) -> list[str]:
    """数を漢数字の書き方にする（12 → 十二・一二）"""
    if n <= 0 or n >= 1000:
        return []
    forms = ["".join(_KANJI_DIGITS[int(d)] for d in str(n))]
    h, t, o = n // 100, n // 10 % 10, n % 10
    w = (("" if h == 1 else _KANJI_DIGITS[h]) + "百" if h else "") \
        + (("" if t == 1 else _KANJI_DIGITS[t]) + "十" if t else "") \
        + (_KANJI_DIGITS[o] if o else "")
    if w not in forms:
        forms.append(w)
    return forms


def _kanji_to_int(s: str) -> int | None:
    s = unicodedata.normalize("NFKC", s)
    if s.isdigit():
        return int(s)
    if all(c in _KANJI_DIGITS for c in s):
        return int("".join(str(_KANJI_DIGITS.index(c)) for c in s))
    total, cur = 0, 0
    for c in s:
        if c in _KANJI_DIGITS:
            cur = _KANJI_DIGITS.index(c)
        elif c in "十百":
            total += (cur or 1) * (10 if c == "十" else 100)
            cur = 0
        else:
            return None
    return total + cur


def _addr_number_regex(n: int) -> str:
    """番地の数を、半角・全角・漢数字のどの書き方でも一致させる"""
    forms = [str(n), str(n).translate(str.maketrans("0123456789", "０１２３４５６７８９"))]
    forms += _kanji_number(n)
    # 前後に数字が続く所（12 の中の 1 等）には一致させない
    return rf"(?<![{_ADDR_NUM_CHARS}])(?:{'|'.join(map(re.escape, forms))})(?![{_ADDR_NUM_CHARS}])"


def address_pattern(value: str) -> str | None:
    """住所の値から、書き方の違い（都道府県・市区郡の省略、丁目番地号⇔ハイフン、
    全角・漢数字、ビル名の有無）にも一致する正規表現を作る。住所らしくなければ None"""
    v = _compose_marks(value.strip())
    m = re.search(rf"[{_ADDR_NUM_CHARS}]", v)
    if not m or m.start() == 0:
        return None
    head, tail = v[:m.start()], v[m.start():]
    head = head.strip(" 　")
    # 都道府県・市区郡の区切りごとに省略できるようにする（町名は必ず要る）
    pref = re.match(_PREFECTURE_RE, head) or re.match(r"[一-龥]{2,3}[都道府県](?=.)", head)
    pref_part = ""
    if pref:
        pref_part = tolerant_pattern(pref.group(0))
        head = head[pref.end():]
    units = re.findall(r".+?(?:市|区|郡)(?=.)", head)
    town = head[sum(map(len, units)):]
    if not town or not (pref or units or re.search(r"[町村]", town)):
        return None
    # 番地部分: 数と区切りに分け、区切りはどの書き方でもよいことにする
    num_m = re.match(rf"(?:[{_ADDR_NUM_CHARS}]+[ 　]*{_ADDR_SEP}*[ 　]*)+", tail)
    nums_text = num_m.group(0) if num_m else ""
    rest = tail[len(nums_text):].strip(" 　")
    nums = [_kanji_to_int(x) for x in re.findall(rf"[{_ADDR_NUM_CHARS}]+", nums_text)]
    if not nums or None in nums:
        return None
    # 区切り・町名と番地の間は改行も許す（PDF・表の折り返しで「丸の内」と「1-2-3」が別の行になる）
    sep = rf"\s*{_ADDR_SEP}+\s*"
    # 途中までの書き方（「丸の内一丁目」「丸の内1-2」）にも一致させる。最初の数の後に
    # 区切りが要る（「丸の内1」だけでは住所と限らない）。2つ目以降は無くてもよい
    num_re = ""
    for n in reversed(nums[1:]):
        num_re = f"(?:{_addr_number_regex(n)}(?:{sep}{num_re})?)" if num_re else _addr_number_regex(n)
    num_re = _addr_number_regex(nums[0]) + (rf"\s*{_ADDR_SEP}+" + (rf"(?:\s*{num_re})?" if num_re else ""))
    num_re += rf"(?:\s*(?:号|番地?))?"
    out = (f"(?:{pref_part}\\s*)?" if pref_part else "")
    out += "".join(f"(?:{tolerant_pattern(u)}\\s*)?" for u in units)
    out += tolerant_pattern(town) + r"\s*" + num_re
    if rest:
        out += rf"(?:\s*{_building_regex(rest)})?"
    return out


def address_number_after_mask(value: str) -> str | None:
    """置き換えたばかりの住所（《…》）の直後に続く番地（次の段落・行の「1-2-3」）に一致する正規表現。
    Word・PowerPoint は段落ごとの置き換えを先に済ませるため、「東京都千代田区丸の内」の段落が
    先に消えると、次の段落の番地が住所として一致しなくなり残る。番地は全部の数がそろう時だけ"""
    v = _compose_marks(value.strip())
    m = re.search(rf"[{_ADDR_NUM_CHARS}]", v)
    if not m:
        return None
    num_m = re.match(rf"(?:[{_ADDR_NUM_CHARS}]+[ 　]*{_ADDR_SEP}*[ 　]*)+", v[m.start():])
    nums = [_kanji_to_int(x) for x in re.findall(rf"[{_ADDR_NUM_CHARS}]+", num_m.group(0))]
    if len(nums) < 2 or None in nums:
        return None
    sep = rf"\s*{_ADDR_SEP}+\s*"
    return r"(?<=》)\s*" + sep.join(_addr_number_regex(n) for n in nums) + r"(?:\s*(?:号|番地?))?"


def _building_regex(rest: str) -> str:
    """ビル名の階の書き方（5F・５Ｆ・5階）を同じに扱う"""
    m = re.fullmatch(r"(.*?)[ 　]*([0-9０-９]+)[ 　]*(?:F|Ｆ|f|階)", rest)
    if not m:
        return tolerant_pattern(rest)
    n = int(unicodedata.normalize("NFKC", m.group(2)))
    floor = rf"[ 　]*{_addr_number_regex(n)}[ 　]*(?:F|Ｆ|f|階)"
    return (tolerant_pattern(m.group(1)) if m.group(1) else "") + f"(?:{floor})?"


def address_extra_values(value: str) -> list[str]:
    """住所の後ろに付いたビル名等や、市区郡の名前は、住所と離れて単独で書かれることもある
    （台帳の「市区町村」欄に「千代田区」だけ）。市区郡・町名は2文字（北区・中区）だと一般の語の
    一部（東北区域）まで消えるので3文字以上に限る。都道府県だけは範囲が広いので消さない"""
    v = value.strip()
    m = re.search(rf"[{_ADDR_NUM_CHARS}]+(?:[ 　]*{_ADDR_SEP}*[ 　]*[{_ADDR_NUM_CHARS}]*)*{_ADDR_SEP}?", v)
    if not m:
        return []
    head = v[:m.start()].strip(" 　")
    pref = re.match(_PREFECTURE_RE, head) or re.match(r"[一-龥]{2,3}[都道府県](?=.)", head)
    if pref:
        head = head[pref.end():]
    found = re.findall(r".+?(?:市|区|郡)(?=.)", head)
    town = head[sum(map(len, found)):]
    # 町名（「丸の内」「新横浜」）も、台帳では番地と別の欄に書く。2文字の町名（本町・中央）は
    # 一般の語なので消さない
    units = [u for u in found + [town] if len(u) >= 3]
    rest = v[m.end():].strip(" 　")
    if len(rest) < 3 or re.fullmatch(r"[\d\W_A-Za-z]+", rest):
        return units
    # 階を省いたビル名だけの書き方（「丸の内ビル5階」「丸の内ビル」）も消す
    name = re.sub(r"[ 　]*[0-9０-９]+[ 　]*(?:F|Ｆ|f|階)$", "", rest)
    return units + [rest] + ([name] if name != rest and len(name) >= 3 else [])


_PERSON_PART = r"[一-龥々ァ-ヶーぁ-ん]"
# 姓の後ろに続いても名ではない語（「山田工業」「鈴木建設」は社名）
_NOT_GIVEN_NAME = ("工業|電機|電気|製作|工作|鉄工|精機|機械|産業|技研|工機|製鋼|化成|化学|商会|商事|樹脂|金属"
                   "|建設|工務|設計|設備|興業|組|店|社|屋|園|堂|会|館|局|課|部|係|室|所|科|班|工場|事務"
                   # 姓に続く業種の語（山田運送・鈴木塗装）。名として分けると「運送」「塗装」がどこでも消える
                   "|運送|運輸|通運|物流|倉庫|塗装|電設|電工|食品|薬品|印刷|製薬|製菓|酒造|農園|不動産|自動車|石油|水産"
                   "|造園|板金|鈑金|溶接|交通|観光|薬局|医院|病院|歯科|建材|木材|鋼材|紙業|運搬|重機|建機|電器|電子|精工"
                   "|製缶|鍍金|鋳造|技建|土木|開発|測量|興産|物産|商工|通商|貿易|工芸|製材|鉄筋|解体|清掃|警備|設計")
# 姓の後ろに続いても名ではないカタカナの語（森田ポンプ・小林モーター）
_KATAKANA_NOUNS = ("ポンプ|モータ|バルブ|タンク|ライン|センサ|ケーブル|ベルト|ファン|ヒータ|ガス|ビル|ホーム|ストア|ハウス"
                   "|パーツ|フーズ|テック|リース|ゴム|メッキ|ネジ|バネ|ガラス|タイヤ|ホテル|ビルド|サービス|センター"
                   "|プラント|システム|モーター|マシン|ツール|パック|フード|ケア|ラボ|オート|エナジー|カンパニー")


def person_name_split(value: str, guess: bool = True) -> list[str] | None:
    """氏名の値を姓と名に分ける。氏名でない（社名等）なら []、氏名らしいが分けられないなら None。

    姓と名の間に空白があればそこで、無ければ姓の辞書で区切る。辞書に無い姓でも、
    4文字なら2文字ずつに分ける（日本の氏名で最も多い形）。それ以外は分けられないとして
    None を返し、画面で「空白を入れて入力してください」と知らせる。"""
    v = _compose_marks(value.strip())
    v = re.sub(rf"(?:{_TITLE_ALT})$", "", v).strip(" 　")
    parts = re.split(r"[ 　\u00a0]+", v)
    if len(parts) == 2 and all(re.fullmatch(rf"{_PERSON_PART}{{1,5}}", p) for p in parts):
        return parts
    if len(parts) != 1 or not re.fullmatch(rf"{_PERSON_PART}{{3,7}}", v):
        return []

    def given_ok(g):
        return bool(re.fullmatch(r"[一-龥々ァ-ヶーぁ-ん]{1,4}", g)) \
            and not re.match(rf"(?:{_TITLE_ALT})", g)

    # 社名（「山田工業」「鈴木建設」）は姓と名に分けない
    if re.search(rf"(?:{_NOT_GIVEN_NAME})$", v):
        return []
    # 辞書の姓のうち、名として自然な長さ（名が2〜3文字）になる区切りを優先する
    # （「東山紀之」を「東」＋「山紀之」にしない）
    sur = [s for s in _SURNAMES_UNIQUE if v.startswith(s) and given_ok(v[len(s):])]
    sur.sort(key=lambda s: (not (2 <= len(v) - len(s) <= 3), len(s) < 2, -len(s)))
    if sur and (len(sur[0]) >= 2 or len(v) == 3 or len(v) - len(sur[0]) <= 2):
        if not (len(v) == 4 and len(sur[0]) == 1):
            return [sur[0], v[len(sur[0]):]]
    if not guess:
        # 自動検出の候補（「先日鈴木」等、氏名とは限らない）は辞書で分けられた時だけ分ける
        return []
    if len(v) == 4 and re.fullmatch(r"[一-龥々]{4}", v):
        return [v[:2], v[2:]]
    return None


def person_name_parts(value: str) -> list[str]:
    """氏名の値から、姓だけ・名だけで書かれた所も消すための部分を返す（1文字の部分も含む）"""
    return person_name_split(value) or []


def single_char_name_pattern(ch: str, surname: bool = False) -> str:
    """1文字の姓・名（「林」「誠」）は、どこでも消すと「誠に」「竹林」まで消えるので、
    名前として書かれた所だけに一致させる: 敬称・役職が続く所（林様・誠さん・林課長）と、
    前後に他の文字が無い所（担当欄に「林」だけ、「担当: 林」「林、田中」）"""
    c = re.escape(ch)
    sep = r"[\s、。,，・/／()（）「」『』【】\[\]：:]"
    if surname:
        # 姓は文の中で助詞が続く（「森は現地調査を担当」）。名（誠）は「誠に」と紛れるので付けない
        sep = rf"(?:{sep}|は|が|を|へ|と|も|から|より|まで|の)"
    return (rf"(?<![一-龥々])(?:{c})(?=[ 　]*(?:{_TITLE_ALT}))"
            rf"|(?<![一-龥々ァ-ヶーぁ-んA-Za-z0-9])(?:{c})(?=[ 　]*(?:$|{sep}))")


# ---- 読み・略し方の推測 ----
# 氏名は「すずき様」「SUZUKI」、会社名は「瑞穂野」「ミズホノケミカル」のように、入れた漢字と違う
# 書き方で文書に出てくる。読みは辞書（pykakasi）で推測する。名前の読みは外れることがあるので、
# 推測した書き方は画面に出して確かめられるようにする（app.py）。
_KAKASI = []


def _kakasi():
    if not _KAKASI:
        try:
            import pykakasi
            _KAKASI.append(pykakasi.kakasi())
        except Exception:  # 入っていなければ読みの推測はしない（画面で知らせる）
            _KAKASI.append(None)
    return _KAKASI[0]


def reading_available() -> bool:
    return _kakasi() is not None


def kanji_reading(word: str) -> str | None:
    """漢字（かな混じり可）の読みをひらがなで返す。読めない字があれば None"""
    k = _kakasi()
    if k is None or not word:
        return None
    w = _norm_variant_kanji(word)
    items = k.convert(w)
    hira = "".join(x["hira"] for x in items)
    if not hira or not re.fullmatch(r"[ぁ-ゖー]+", hira):
        return None
    return hira


def _norm_variant_kanji(word: str) -> str:
    # 辞書に無い異体字（髙・﨑 等）は普通の字にしてから読む
    return word.translate(str.maketrans("髙﨑德濵邊邉齋齊嶋", "高崎徳浜辺辺斎斉島"))


def _hira_to_kata(s: str) -> str:
    return "".join(chr(ord(c) + 0x60) if "ぁ" <= c <= "ゖ" else c for c in s)


_ROMA = {}


def _romaji_forms(hira: str) -> list[str]:
    """ひらがなの読みのローマ字の書き方（ichirou / ichiro / ichiroh、shi/si 等）"""
    k = _kakasi()
    if k is None:
        return []
    base = "".join(x["hepburn"] for x in k.convert(hira))
    if not re.fullmatch(r"[a-z]+", base or ""):
        return []
    forms = {base}
    for a, b in (("ou", "o"), ("ou", "oh"), ("oo", "o"), ("uu", "u"), ("ei", "e")):
        forms |= {f.replace(a, b) for f in forms}
    forms |= {f.replace("shi", "si").replace("chi", "ti").replace("tsu", "tu").replace("fu", "hu")
              .replace("ji", "zi") for f in forms}
    return sorted(f for f in forms if len(f) >= 3)


def _kana_word_pattern(kana: str) -> str:
    """読みのかなは一般の語にも出る（「まこと」→「まことに」）ので、前後に同じ種類のかなが
    続かない所と、敬称・役職が続く所だけに一致させる"""
    kind = r"ぁ-ゖ" if re.match(r"[ぁ-ゖ]", kana) else r"ァ-ヶーｦ-ﾟ"
    t = tolerant_pattern(kana)
    return rf"(?<![{kind}])(?:{t})(?:(?=[ 　]*(?:{_TITLE_ALT}))|(?![{kind}]))"


def _romaji_pattern(forms: list[str]) -> str:
    alt = "|".join(sorted(map(re.escape, forms), key=len, reverse=True))
    return rf"(?i)(?<![A-Za-z])(?:{alt})(?![A-Za-z])"


def reading_patterns(word: str) -> list[tuple[str, str]]:
    """漢字の語から、読みのかな（ひらがな・カタカナ）とローマ字に一致する (見せる値, 正規表現)"""
    if not re.search(r"[一-龥々]", word):
        return []
    hira = kanji_reading(word)
    if not hira or len(hira) < 2:
        return []
    out = [(hira, _kana_word_pattern(hira)), (_hira_to_kata(hira), _kana_word_pattern(_hira_to_kata(hira)))]
    roma = _romaji_forms(hira)
    if roma:
        out.append((roma[0].upper(), _romaji_pattern(roma)))
    return out


# 会社名の頭の語として、それだけで消すと一般の語・別の会社まで消えるもの
_COMPANY_PREFIX_STOP = set("""日本 東洋 中央 国際 総合 第一 第二 東京 大阪 名古屋 京都 横浜 神戸 福岡 札幌 仙台 広島
関東 関西 東海 北陸 九州 四国 中部 東北 中国 北海道 東日本 西日本 全国 共同 協和 富士 三菱 三井 住友 日立 東芝
日産 本田 新日本 大日本 太平洋 昭和 大正 明治 平成 令和 帝国 朝日 日東 日新 日興 大和 光 新 大 東 西 南 北
""".split())
_JP_PREFS = re.compile(r"(?:北海道|東京|大阪|京都|神奈川|埼玉|千葉|愛知|福岡|兵庫|静岡|茨城|広島|宮城|新潟|長野"
                       r"|岐阜|栃木|群馬|岡山|三重|熊本|鹿児島|山口|愛媛|長崎|奈良|青森|岩手|大分|石川|山形|富山"
                       r"|秋田|香川|和歌山|山梨|福島|徳島|高知|島根|宮崎|鳥取|福井|佐賀|沖縄)$")
_INDUSTRY_TAIL = ("工業|電機|電気|製作所|工作所|鉄工所|精機|機械|産業|技研|工機|製鋼|化成|化学|商会|商事|樹脂|金属"
                  "|建設|工務店|設計|設備|興業|製薬|薬品|食品|物産|通商|電子|電工|製紙|運輸|物流|開発|工業所")


def company_short_forms(value: str) -> list[str]:
    """会社名から、略した書き方を推測する（「瑞穂野ケミカル株式会社」→「瑞穂野」、
    「瑞穂野化学工業」→「瑞穂野」）。頭の語が地名・一般の語・大きな企業グループ名なら推測しない"""
    core = _CORP_TOKEN.sub("", _compose_marks(value)).strip(" 　")
    forms = []
    m = re.match(r"([一-龥々]{2,})([ァ-ヶー]{2,}.*)$", core) or re.match(r"([ァ-ヶー]{2,})([一-龥々]{2,}.*)$", core)
    if not m:
        m = re.match(rf"([一-龥々ァ-ヶー]{{2,}}?)(?:{_INDUSTRY_TAIL})+$", core)
    if m:
        head = m.group(1)
        if head != core and head not in _COMPANY_PREFIX_STOP and not _JP_PREFS.match(head):
            forms.append(head)
    return forms


# 社名の後ろに付く、会社の種類のほかの書き方（旧字の株式會社・KK・「〜社」）
_CORP_ANY = "(?:" + "|".join(_corp_regex(*f) for f in _CORP_FORMS) + ")"
_CORP_AFTER = ("(?:" + "|".join(_corp_regex(*f) for f in _CORP_FORMS)
               + r"|株[ 　]*式[ 　]*會[ 　]*社|[KＫ][.．]?[KＫ][.．]?(?![A-Za-zＡ-Ｚａ-ｚ])|社(?![一-龥々]))")


def company_core(value: str) -> str:
    """会社名から会社の種類（株式会社・(株)・㈱ 等）を除いた名前"""
    return _CORP_TOKEN.sub("", _compose_marks(value)).strip(" 　")


def company_core_is_generic(core: str) -> bool:
    """種類を除いた名前だけで消すと、一般の語・地名まで消える（東京株式会社 → 東京）"""
    return len(core) < 2 or core in _COMPANY_PREFIX_STOP or bool(_JP_PREFS.match(core))


def company_core_pattern(value: str) -> tuple[str, str] | None:
    """正式名（瑞穂野ケミカル株式会社）を入れても、文書には会社の種類の位置や有無を変えて書かれる
    （㈱瑞穂野ケミカル・株式会社瑞穂野ケミカル・瑞穂野ケミカルさん・瑞穂野ケミカル社）。種類を除いた名前と、
    その前後に付いた種類の語をまとめて消す (見せる値, 正規表現) を返す"""
    core = company_core(value)
    if company_core_is_generic(core):
        return None
    return core, rf"(?:{_CORP_ANY}[ 　]*)?(?:{tolerant_pattern(core)})(?:[ 　]*{_CORP_AFTER})?"


_PROJECT_NUM = re.compile(r"(第|No\.?|#)?[ 　]*([0-9]+|[〇一二三四五六七八九]+)(号)?", re.I)
_KANA_KANJI_EDGE = re.compile(r"(?<=[ァ-ヶー])(?=[一-龥々])|(?<=[一-龥々])(?=[ァ-ヶー])")


def project_pattern(value: str) -> tuple[str, str] | None:
    """工事名・案件名の言い換え（「2号ライン更新工事」⇔「2号ライン更新」「第2ライン更新工事」
    「No.2ライン更新工事」「2号ラインの更新工事」）にも一致する (見せる値, 正規表現) を返す。
    末尾の「工事」の有無、番号の書き方（N号・第N・No.N・#N）、カタカナと漢字の境目の「の」だけを許す。
    「工事」を除いて4文字に満たない名前は、一般の語まで消えるので推測しない"""
    v = unicodedata.normalize("NFKC", _compose_marks(value)).strip(" 　")
    stem = re.sub(r"工事$", "", v)
    if len(stem) < 4:
        return None

    def text(piece: str) -> str:
        return "の?".join(tolerant_pattern(t) for t in _KANA_KANJI_EDGE.split(piece) if t)

    parts, last = [], 0
    for m in _PROJECT_NUM.finditer(stem):
        kanji = not m.group(2).isdigit()
        if not (m.group(1) or m.group(3)) or (kanji and len(m.group(2)) > 1):
            continue  # 番号の印（第・No.・#・号）が付いた所だけ
        if m.start() > last:
            parts.append(text(stem[last:m.start()]))
        num = f"{_VS_OPT}".join(_tolerant_char_parts(m.group(2)))
        parts.append(rf"(?:第|[NnＮｎ][OoＯｏ][.．]?|№|[#＃])?[ 　]*(?<![0-9０-９〇一二三四五六七八九十])(?:{num})"
                     rf"(?![0-9０-９〇一二三四五六七八九十])[ 　]*号?")
        last = m.end()
    if last < len(stem):
        parts.append(text(stem[last:]))
    return stem, "の?".join(p for p in parts if p) + rf"(?:{_SPACE_CLASS}*工{_SPACE_CLASS}*事)?"


def name_initial_patterns(surname: str, given: str) -> list[tuple[str, str]]:
    """同じ姓の人を区別する書き方「鈴木(一)」と、ローマ字の頭文字「I.Suzuki」「Suzuki I.」「S. Ichiro」。
    姓・名だけを消すと頭文字が残る"""
    out = []
    if surname and given:
        out.append((f"{surname}({given[0]})",
                    rf"(?:{tolerant_pattern(surname)})[ 　]*[(（][ 　]*(?:{tolerant_pattern(given[0])})[ 　]*[)）]"))
    roma = []
    for w in (surname, given):
        hira = kanji_reading(w) if re.search(r"[一-龥々]", w or "") else None
        roma.append(_romaji_forms(hira) if hira else [])
    not_alpha_before, not_alpha_after = r"(?<![A-Za-zＡ-Ｚａ-ｚ])", r"(?![A-Za-zＡ-Ｚａ-ｚ])"
    for word, other in ((roma[0], roma[1]), (roma[1], roma[0])):
        if not word or not other:
            continue
        alt = "|".join(tolerant_pattern(f) for f in sorted(word, key=len, reverse=True))
        ini = tolerant_pattern(other[0][0])
        shown = f"{other[0][0].upper()}.{word[0].upper()}"
        out.append((shown, rf"{not_alpha_before}(?:{ini})[.．][ 　]?(?:{alt}){not_alpha_after}"
                           rf"|{not_alpha_before}(?:{alt})[,，]?[ 　]*(?:{ini})[.．]"))
    return out


def company_reading_patterns(value: str) -> list[tuple[str, str]]:
    """会社名の漢字の部分を読みにした書き方（「瑞穂野ケミカル」→「ミズホノケミカル」、「瑞穂野」→ MIZUHONO）"""
    core = _CORP_TOKEN.sub("", _compose_marks(value)).strip(" 　")
    out = []
    m = re.match(r"([一-龥々]{2,})([ァ-ヶー]{2,})$", core)
    if m:
        hira = kanji_reading(m.group(1))
        if hira:
            kata = _hira_to_kata(hira) + m.group(2)
            out.append((kata, tolerant_pattern(kata)))
    for head in company_short_forms(value):
        if re.fullmatch(r"[一-龥々]+", head):
            out += [p for p in reading_patterns(head) if len(p[0]) >= 3]
    return out


# 役職・敬称の前や名簿の欄に出てくるが、人の名前ではない語
_NOT_PERSON_WORDS = set("""担当 担当者 先方 当方 当社 弊社 貴社 御社 皆様 各位 関係者 業者 職人 社員 作業員 運転手 監督
お客 お客様 客先 顧客 取引先 得意先 納入先 納品先 発注元 発注者 施主 元請 下請 協力会社 代理 部門 部署 現場 工場 本社 支社 支店 営業 技術 製造 品質 総務
経理 人事 購買 資材 設計 開発 生産 保全 工務 管理 事業 本部 事務 責任者 管理者 代表 社長 部長 課長 係長 主任 所長
安全 環境 保安 情報 経営 企画 業務 施設 電気 機械 計装 動力 保守 検査 試験 物流 調達 法務 広報 財務 会計 研究 教育
衛生 防災 品証 品管 生技 製技 施工 工事 電装 制御 運転 操業 整備 庶務 秘書 監査 営繕 技師 医師 弁護 税理 社労
年月日 日付 年月 印 欄 済 署名 氏名 図番 尺度 名称 品名 備考 変更 内容 日時 承認 照査 検図 設計 製図 作成 確認 審査 検査
不要 未定 済み 完了 予定 調整 中 他 等 各位 以上 以下 同上 同左 なし 無し 有り 未 要 否 可 不可 正 副
新任 前任 後任 歴代 同課 同部 同社 当課 当部 自社 他社 両社 双方 各社 本人 ご本人 個人 全員 一同 上司 部下 同僚 先輩 後輩
""".split())
_NOT_PERSON_TAIL = "者員方位客家側部課係室所社場店局会署庁"
# 社名の語尾に続いても会社と限らない一般の技術語・部署名の頭
_GENERIC_COMPANY_HEADS = set("""制御 監視 管理 生産 搬送 計装 電気 電装 安全 情報 通信 品質 設備 保全 空調 衛生 消防 防災
照明 動力 受変電 配電 計測 検査 試験 物流 在庫 販売 会計 基幹 業務 工程 設計 開発 社内 当社 弊社 貴社 御社 既設 新設 全体
標準 共通 一般 有機 無機 環境 エネルギー ネットワーク セキュリティ データ クラウド 産業 総合 電子 化学 製造 組込 組込み
制御盤 盤 電源 水処理 排水 給水 本社 新 旧 各 第一 第二 本 当 同 次期 現行
""".split())
# 部品・機器のメーカー名。仕様書・図面に型式と一緒に必ず出てくるので、社名の語尾だけで候補にすると
# 部品の記載まで全部消える。取引先として隠したいときは入力欄に入れてもらう
_MAKER_NAMES = set("""三菱電機 富士電機 安川電機 横河電機 日立産機 東芝産業 明電舎 日東工業 河村電器産業 未来工業
パナソニック オムロン キーエンス シーメンス 春日電機 和泉電気 IDEC アズビル 山武 新電元工業 東洋電機 オリエンタルモーター
日本電産 ニデック 住友重機械工業 SMC CKD 太陽工業 椿本チエイン THK NSK 日本精工 ミスミ 三菱重工業 東京エレクトロン
""".split())
_NOT_FACILITY_HEADS = set("当社 弊社 貴社 御社 本社 自社 他社 各 全 新 旧 同 当 既設 新設 主要 国内 海外 地方 第一 第二 第三".split())


# 敬称を付けて呼ぶ相手の立場の語（「ユーザー様」「メーカー様」「お世話様」）
_ROLE_WORDS = set("""ユーザー ユーザ エンドユーザー エンドユーザ メーカー メーカ ベンダー ベンダ オペレーター オペレータ サプライヤー
サプライヤ クライアント オーナー パートナー カスタマー バイヤー ディーラー スタッフ メンバー マネージャー マネジャー リーダー ゲスト
ドライバー エンジニア テナント ユーザー各位 世話 利用 来場 来客 取引 協力 関係 お疲れ ご苦労 ご馳走 お互い お陰 おかげ お蔭 お世話
""".split())


def _generic_candidate(label: str, val: str) -> bool:
    """推定の候補のうち、一般の語で人・会社・拠点の名前ではないもの"""
    if label == "個人名(役職・敬称)":
        # 「仕様書」「同様」の『様』を敬称と取り違えない
        return val in _NOT_PERSON_WORDS or val in _ROLE_WORDS or val[-1] in _NOT_PERSON_TAIL or val[-1] in _SAMA_EXCLUDE_TAIL
    if label in ("会社名/個人名(様)", "会社名/個人名(御中)"):
        # 「客先 御中」の『客先』は見出しの語で、名前ではない。「ユーザー様」「業者様」「製造部御中」も同じ
        # （候補はチェック済みで出るので、そのまま実行すると文書中の「ユーザー」「製造部」が全部消える）
        if val in _NOT_PERSON_WORDS or val in _ROLE_WORDS or val[-1] in "者員":
            return True
        dept = re.fullmatch(r"(.+?)(?:部|課|係|室|グループ|チーム|センター)", val)
        return bool(dept and (dept.group(1) in _NOT_PERSON_WORDS or _GENERIC_ONLY.fullmatch(dept.group(1))))
    if label in ("個人名(敬称)", "個人名(氏名の欄)"):
        # 「技術部 設計課 様」「品質 管理 様」「氏名：変更」は名前ではない
        return any(w in _NOT_PERSON_WORDS or w[-1] in _NOT_PERSON_TAIL or _GENERIC_ONLY.fullmatch(w)
                   for w in re.split(r"[ 　]+", val) if w)
    if label == "個人名(名乗り)":
        return val in _NOT_PERSON_WORDS or val[-1] in _NOT_PERSON_TAIL
    if label == "個人名(推定)":
        # 1文字の姓＋1文字の名（森林・林道・東西）は一般の語と見分けられない。姓＋カタカナの語（森田ポンプ）は名前ではない
        return len(val) == 2 or bool(re.search(rf"(?:{_KATAKANA_NOUNS})$", val))
    if label == "会社名(業種語尾)":
        head = re.sub(r"(?:電設|電工|設備工業|建設|工務店|化学|製薬|電子|物産|エンジニアリング|ケミカル|テクノロジー|テクノ"
                      r"|システムズ|プラント|マシナリー|エレクトロニクス|インダストリー|ファクトリー|ソリューションズ)$", "", val)
        return not head or head in _GENERIC_COMPANY_HEADS or len(head) < 2 or val in _MAKER_NAMES
    if label == "事業所名":
        head = re.sub(r"(?:工場|事業所|営業所|研究所|支店|支社|物流センター)$", "", val)
        return not head or head in _NOT_FACILITY_HEADS or head in _NOT_PERSON_WORDS
    return False


_LIST_LABEL = re.compile(r"^[ 　・\-]*(?:出席者|参加者|出席|参加|同席者?|立会者?|立会い|メンバー|cc|CC|Cc|宛先|To|TO"
                         r"|From|FROM|差出人|送信者|受信者|宛名"
                         r"|作成|承認|照査|確認|検図|審査|設計|製図|担当者?|記録|記)[ 　]*[：:]", re.M)


def _listed_names(text: str) -> list[str]:
    """出席者・cc 等の欄（続く字下げの行も）に、読点・空白で区切って並べた名前を取り出す。
    名前の後ろの役職・敬称は除く。会社名・部署名・一般の語は名前にしない。1文字の姓（森）も名前にする"""
    out = []
    lines = text.splitlines()
    i = 0
    while i < len(lines):
        m = _LIST_LABEL.match(lines[i])
        if not m:
            i += 1
            continue
        chunk = [lines[i][m.end():]]
        i += 1
        while i < len(lines) and re.match(r"[ 　\t]+\S", lines[i]) and not _LIST_LABEL.match(lines[i]):
            chunk.append(lines[i])
            i += 1
        for tok in re.split(r"[、,，/／・;；\s]+", " ".join(chunk)):
            tok = re.sub(rf"(?:{_TITLE_ALT})$", "", tok.strip("()（）「」"))
            if re.fullmatch(r"[一-龥々]{1,4}", tok) and tok not in _NOT_PERSON_WORDS \
                    and tok[-1] not in _NOT_PERSON_TAIL and tok not in out:
                out.append(tok)
    # 図面の表題欄（「設計  霧島」「検図\n綾瀬」）: 役割の語の後に、空白・改行を挟んで名前だけが続く
    for m in re.finditer(r"(?m)(?:^|[ 　]{2,})(?:設計|製図|検図|照査|承認|審査|作成|担当|確認|検査|審査)[ 　]*(?:者)?"
                         r"(?:[ 　]+|\n)([一-龥々]{1,4})(?=[ 　]{2,}|[ 　]*$)", text):
        tok = m.group(1)
        if tok not in _NOT_PERSON_WORDS and tok[-1] not in _NOT_PERSON_TAIL and tok not in out:
            out.append(tok)
    return out


# 表の見出しから、その列に入るのが人の名前・会社名だと分かるもの（台帳の「客先担当」「当社担当」「客先」）
_PERSON_HEADER = re.compile(r"(?:担当者?|氏名|名前|作成者?|承認者?|確認者?|照査者?|検図者?|責任者|設計者?|依頼者|発注者"
                            r"|記入者|点検者|作業者|立会者?|窓口|連絡先|営業)(?:名)?[ 　]*$")
_COMPANY_HEADER = re.compile(r"(?:客先|顧客|取引先|得意先|発注元|発注者|注文主|依頼主|依頼元|納入先|納品先|ユーザー|お客様|施主|元請)"
                             r"(?:名称?|会社名?|様名?)?[ 　]*$")


# 「客先」「納入先」等の見出しの隣（同じ行の右・次の行・コロンの後ろ）に書いた会社名。
# 会社の種類（株式会社）も業種の語尾（〜ケミカル）も付かない名前（トーワ・瑞穂野）は、ほかの決まりでは拾えない
# 見出しは字間を空けて書くことが多い（「客　先」「納 入 先」）。「御客先」「客先名称」も同じ見出し
_SP = "[ 　]{0,3}"
_CUSTOMER_WORDS = "客先 顧客 お客様 得意先 取引先 納入先 納品先 発注元 発注者 注文主 依頼主 依頼元 施主 元請".split()
_CUSTOMER_LABEL = ("(?:[御ごお]" + _SP + ")?(?:" + "|".join(_SP.join(w) for w in _CUSTOMER_WORDS) + ")"
                   + "(?:" + _SP + "(?:名" + _SP + "称|名|会" + _SP + "社" + _SP + "名|会" + _SP + "社|様" + _SP + "名|様))?")
# 字間の空白を除いた文字が、見出しだけでできているか（PDF の文字のまとまり・表のセル）
_CUSTOMER_LABEL_ONLY = re.compile("(?:[御ごお])?(?:" + "|".join(_CUSTOMER_WORDS) + ")(?:名称?|会社名?|様名?)?[：:]?")
_CUSTOMER_AFTER_COLON = re.compile(
    rf"{_CUSTOMER_LABEL}[ 　]*[：:】\]］〕][ 　\t]*((?:(?![ 　]{{2,}})[^\n\r\t、。：:]){{2,40}})")
_CUSTOMER_AFTER_SPACE = re.compile(
    # 見出しの前は、行の先頭・タブ・縦線か、2つ以上の空白。空白の並びを取り直さないよう、直前の2字だけを見る
    # （以前は「[ 　]{2,}…[ 　]*」で、空白が長く続くと並びの長さの3乗の時間がかかった）
    rf"(?m)(?:^[■●◆□○◎◇・※＊*]?|(?<=[\t|｜])|(?<=[ 　\t|｜][ 　])|(?<=^[ 　])){_CUSTOMER_LABEL}"
    rf"(?:[ 　\t]{{1,40}}|[ 　]{{0,40}}\n[ 　]{{0,40}})([^\s　、。：:,，|｜]{{2,30}})(?=[ 　\t]|$)")
# 見出しの後ろに続いても会社の名前ではない語（別の見出し・文の続き）
_NOT_COMPANY_HEAD = re.compile(
    r"(?:支給|仕様|承認|立会|検収|都合|指定|手配|情報|図面|資料|対応|訪問|打合|提出|納入|納品|確認|要求|要望|希望|コード|番号"
    r"|住所|所在|担当|連絡|一覧|リスト|工場|現場|未定|同上|同左|別紙|各社|複数|不明|案件|件名|工事|納期|数量|品名|型式|形式"
    r"|金額|単価|備考|日付|向け|都道府県|名称|区分|種別|分類|業種|略称|部署|役職|氏名|電話|郵便|ＴＥＬ|ＦＡＸ|TEL|FAX|No|NO|ｎｏ"
    # 台帳・一覧表の見出しによく並ぶ語（「客先 | 機種 | 台数 | 納期」）
    r"|見積|有効期限|期限|機種|機番|製番|工番|型番|品番|品目|用途|地区|地域|台数|個数|員数|単位|材質|規格|寸法|重量|価格"
    r"|合計|小計|総計|税込|税抜|消費税|値引|摘要|記事|状態|進捗|年度|年月|月日|日時|時刻|種類|メール|ＵＲＬ|URL|url|Email|E-mail"
    r"|図番|注番|受注|発注|出荷|請求|支払|入金|検査|決裁|宛先|送付|回答|質問|目的|理由|原因|対策|結果|評価|判定|優先|改訂|版数"
    r"|にて|より|から|まで|への|での|との|および|及び|または|又は|の[一-龥ぁ-ん])")
_NOT_COMPANY_BODY = re.compile(r"により|について|として|ください|します|しました|する|した|です|ます|であ|の件|のため|こと"
                               # 語と語をつなぐ助詞（「標準仕様に準拠」「既設設備との取り合い」）。「あけぼの食品」の『の』は見ない
                               r"|[一-龥ァ-ヶーA-Za-z0-9](?:に|で|と|を|が|は|へ|も|との|での|への|から|より|まで)[一-龥ァ-ヶーA-Za-z]"
                               r"|^側")
# 一般の語だけでできた文字（「工程会議」「所掌範囲」「コメント反映」）は会社の名前ではない。
# 名前の語が1つでも入っていれば残す（「東和設備」）
_GENERIC_NOUNS = """会議 範囲 条件 事項 設備 機器 装置 仕様 標準 承認 検査 検収 反映 満足度 満足 工程 日程 予定 対応 手配 要求 要望
指示 支給 支給品 所掌 担当 窓口 様式 規格 基準 情報 都合 事情 回答 質問 質疑 コメント クレーム ニーズ サイド マター 責任 負担
判断 意向 了承 了解 合意 協議 調整 説明 報告 連絡 提出 返却 貸与 在庫 資産 所有 保管 作業 工事 施工 試験 試運転 運転 操作 保守
点検 教育 訓練 監査 査察 保証 推進 統括 戦略 改善 革新 来場 来社 訪問 出張 立会 立会い 立合 立合い 見学 名簿 一覧 リスト 図面 図書 資料 書類 データ システム
ネットワーク サーバ サーバー ライン ユーティリティ 電源 配線 配管 建屋 敷地 構内 場内 現地 現場 最終 最新 既設 新設 全体 一部
詳細 概要 方針 計画 実績 結果 状況 内容 項目 課題 問題 懸案 変更 追加 削除 修正 更新 改造 改修 増設 移設 撤去 導入 納入 納品
出荷 発注 受注 注文 見積 契約 請求 支払 検討 確定 決定 指定 希望 依頼 要請 打合せ 打合 会社 企業 各社 複数 向け 関係 関連
部品 製品 商品 品質 安全 環境 管理 運用 業務 生産 製造 技術 営業 購買 資材 設計 開発 保全 事務 本社 工場 支社 支店 事業所
PLC HMI PC CAD OK NG LAN CPU IO DCS SCADA""".split()
_GENERIC_ONLY = re.compile(
    "(?:(?:" + "|".join(sorted(map(re.escape, set(_GENERIC_NOUNS) | {w for w in _NOT_PERSON_WORDS if len(w) > 1}),
                               key=len, reverse=True)) + r")[の・／/ 　]?){1,5}")
# 「田中」「松前」のような名前を落とさないよう、語尾で見るのは見出し・書類の語だけ
_NOT_COMPANY_TAIL = re.compile(r"(?:書|図|表|番号|名|欄|[0-9０-９]+)$")


def _customer_name_ok(v: str) -> str:
    """見出し（客先 等）の隣の文字が会社の名前らしければ、敬称を除いた名前を返す。そうでなければ空"""
    v = (v or "").strip(" 　\t「」『』\"'")
    d = re.sub(r"[ 　]", "", v)  # 字間を空けた見出し（「件　名」）も見出しとして見る
    if _CUSTOMER_LABEL_ONLY.fullmatch(d) or d in _NOT_PERSON_WORDS or _NOT_COMPANY_HEAD.match(d) \
            or _PERSON_HEADER.search(d) or _COMPANY_HEADER.search(d) or _NOT_COMPANY_TAIL.search(d):
        return ""
    if _GENERIC_ONLY.fullmatch(v):  # 敬称を外す前に見る（「システム仕様」の『様』を敬称と取り違えない）
        return ""
    v = re.sub(r"[ 　]*(?:御中|様|殿|さん)$", "", v).strip(" 　")
    if not (2 <= len(v) <= 40) or "《" in v or "》" in v:
        return ""
    if len(re.findall(r"[一-龥々ぁ-んァ-ヶーA-Za-zＡ-Ｚａ-ｚｦ-ﾟ]", v)) < 2 or re.match(r"[0-9０-９]", v):
        return ""
    v = re.sub(rf"(?:{_TITLE_ALT})$", "", v)  # 「客先 霧島課長」は名前だけにする
    if len(v) < 2 or _GENERIC_ONLY.fullmatch(v):
        return ""
    if v in _NOT_PERSON_WORDS or _NOT_COMPANY_HEAD.match(v) or _NOT_COMPANY_BODY.search(v) \
            or _NOT_COMPANY_TAIL.search(v) or _PERSON_HEADER.search(v) or _COMPANY_HEADER.search(v):
        return ""
    return v


def _customer_label_candidates(text: str) -> list[str]:
    """文字の並びから「客先：トーワ」「客先　瑞穂野」「客先(改行)瑞穂野」の名前を取り出す"""
    out = []
    for m in _CUSTOMER_AFTER_COLON.finditer(text):
        v = m.group(1)
        if text[m.end(1):m.end(1) + 1] in ("：", ":"):  # 「客先：トーワ 担当：霧島」の『担当』は次の見出し
            # 空白のほか、かっこ・斜線・カンマで続けた書き方（「瑞穂野（担当：真壁）」「トーワ,担当:霧島」）も、前の名前は残す
            cut = re.sub(r"(?:[ 　]+|[ 　]*[（(／/,，;；])[^ 　（(／/,，;；]*$", "", v)
            v = cut if cut != v else ""
        v = _customer_name_ok(v)
        if v and v not in out:
            out.append(v)
    for m in _CUSTOMER_AFTER_SPACE.finditer(text):
        v = _customer_name_ok(m.group(1))
        if v and "\n" not in m.group(0):
            # 見出しの行（「客先 機種 台数」の下に「トーワ A-100 2」）: 同じ位置の下の語が名前で、右隣の下にも語があるなら、
            # 右隣は別の見出し。下の語を採る（表・PDF の位置での決まりと同じ）
            ls = text.rfind("\n", 0, m.start()) + 1
            le = text.find("\n", m.end())
            le = len(text) if le < 0 else le
            k = len(text[ls:m.start(1)].split())          # 右隣の語が、行の何番目か
            nxt = text[le + 1:le + 400].split("\n", 1)[0].split()
            if k >= 1 and len(nxt) > k and _customer_name_ok(nxt[k - 1]):
                v = _customer_name_ok(nxt[k - 1])
        if v and v not in out:
            out.append(v)
    return out


def _is_customer_header(h) -> bool:
    """セル・文字のまとまりが、客先の見出しだけか。「客先：」「【客先】」「■客先」「１．客　先」「客先（社名）」も見出し"""
    if not isinstance(h, str) or not h.strip() or len(h) > 20:
        return False
    d = re.sub(r"\s+", "", h)
    d = re.sub(r"^(?:[0-9０-９①-⑳]{1,2}[.．、)）]?)?[■●◆□○◎◇・※*＊\-－（(【\[［〔<＜「]*", "", d)
    d = re.sub(r"[（(][^（()）]{1,8}[）)]$", "", d)       # 「客先（社名）」「客先(納入先)」
    d = re.sub(r"[】\]］〕)）>＞」：:]+$", "", d)
    return bool(_CUSTOMER_LABEL_ONLY.fullmatch(d)) or bool(_COMPANY_HEADER.fullmatch(d))


def _pdf_customer_neighbours(page) -> list[str]:
    """PDF のページで、見出し（客先 等）だけの文字のまとまりの右隣・すぐ下にある文字を取り出す。
    PDF は文字が位置ごとにばらばらに入っていて、ファイルの中の並びでは見出しの次に名前が来るとは限らない
    （見出しの列を先に、値の列を後に書いた表題欄・注文書）。隣かどうかは位置で見る"""
    items = []
    for block in page.get_text("dict").get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            text = "".join(sp.get("text", "") for sp in line.get("spans", []))
            if text.strip():
                x0, y0, x1, y1 = line["bbox"]
                items.append({"t": text.strip(), "x0": x0, "y0": y0, "x1": x1, "y1": y1})
    rows: list[list[dict]] = []   # 上下の位置が重なるものを同じ行にまとめ、左から並べる
    for it in sorted(items, key=lambda i: (i["y0"] + i["y1"]) / 2):
        for row in rows:
            r = row[0]
            if min(it["y1"], r["y1"]) - max(it["y0"], r["y0"]) > 0.5 * min(it["y1"] - it["y0"], r["y1"] - r["y0"]):
                row.append(it)
                break
        else:
            rows.append([it])
    out = []
    for row in rows:
        row.sort(key=lambda i: i["x0"])
        i = 0
        while i < len(row):
            # 1字ずつ離して置いた見出し（「客」「先」）は、つないで見る
            hit = next((j for j in range(min(len(row), i + 5) - 1, i - 1, -1)
                        if _CUSTOMER_LABEL_ONLY.fullmatch(re.sub(r"[ 　]", "", "".join(c["t"] for c in row[i:j + 1])))), None)
            if hit is None:
                i += 1
                continue
            lab = {"x0": row[i]["x0"], "x1": row[hit]["x1"], "y0": min(c["y0"] for c in row[i:hit + 1]),
                   "y1": max(c["y1"] for c in row[i:hit + 1])}
            h = max(lab["y1"] - lab["y0"], 1.0)
            def under(box):  # すぐ下（見出しの高さの2.5倍まで）で、左右が重なる文字のうち一番上
                found = [c for c in items if c["y0"] >= box["y1"] - 0.3 * h and c["y0"] - box["y1"] < 2.5 * h
                         and c["x0"] < box["x1"] and c["x1"] > box["x0"] - h]
                return min(found, key=lambda c: c["y0"]) if found else None

            name, parts = "", []
            # 右隣。見出しの高さの15倍より離れた文字は隣ではない。すぐ続く文字（「瑞穂野ケミカル」「株式会社」）はつなぐ
            if hit + 1 < len(row) and row[hit + 1]["x0"] - lab["x1"] <= 15 * h:
                parts = [row[hit + 1]]
                for c in row[hit + 2:]:
                    if c["x0"] - parts[-1]["x1"] > 1.5 * h:
                        break
                    parts.append(c)
            b = under(lab)
            below = _customer_name_ok(b["t"]) if b else ""
            if below and parts and under(parts[0]):
                name = below           # 見出しの行（「客先 機種 台数」の下に値が並ぶ）: 右隣は別の見出し
            elif parts:
                name = _customer_name_ok(" ".join(c["t"] for c in parts)) or _customer_name_ok(parts[0]["t"])
            name = name or below       # 右が無い・右が見出しの語なら、すぐ下
            if name and name not in out:
                out.append(name)
            i = hit + 1
    return out


def table_column_candidates(rows: list[list[str]]) -> list[dict]:
    """表（Excelのシート・Wordの表）の見出しが「担当」「客先」の列に入った値を候補にする。
    台帳では名前に敬称も「担当:」も付かず、辞書に無い姓（霧島）や略した社名（東邦エンジ）は他では拾えない"""
    out, seen = [], set()
    for hi, header in enumerate(rows[:30]):  # 見出しは表の上の方にある
        for col, h in enumerate(header):
            h = (h or "").strip() if isinstance(h, str) else ""
            if not h or len(h) > 12:
                continue
            hd = re.sub(r"[ 　]", "", h)  # 「客　先」
            kind = "person" if _PERSON_HEADER.search(h) else "company" \
                if _COMPANY_HEADER.search(hd) or _is_customer_header(h) else None
            if not kind:
                continue
            for row in rows[hi + 1:]:
                v = row[col] if col < len(row) else None
                if not isinstance(v, str) or not v.strip():
                    continue
                v = v.strip()
                if kind == "person":
                    for tok in re.split(r"[、,，/／・;；\s]+", v):
                        tok = re.sub(rf"(?:{_TITLE_ALT})$", "", tok)
                        if re.fullmatch(r"[一-龥々]{1,4}|[ァ-ヶー]{2,8}", tok) and tok not in _NOT_PERSON_WORDS \
                                and tok[-1] not in _NOT_PERSON_TAIL and tok not in seen:
                            seen.add(tok)
                            out.append({"value": tok, "label": "個人名(担当の列)"})
                elif 2 <= len(v) <= 40 and not re.fullmatch(r"[\d\W_]+", v) and v not in _NOT_PERSON_WORDS \
                        and re.sub(r"[ 　]", "", v) not in _NOT_PERSON_WORDS and not _GENERIC_ONLY.fullmatch(v) \
                        and not _is_customer_header(v) and _customer_name_ok(v) \
                        and v not in _MAKER_NAMES and v not in seen:
                    seen.add(v)
                    out.append({"value": v, "label": "会社名(客先の列)"})
    # 見出しが左、値が右の並び（「客先 | トーワ」。表題欄・申込書）。結合セルで空いた所は飛ばす。
    # 右隣が無い・見出しの語（「客先 | 品名 | 数量」の見出しの行）なら、すぐ下のセル（3行まで）を見る。
    # 見出しは表のどこにあってもよい（上の列の決まりは先頭30行の見出しだけ）
    for ri, row in enumerate(rows):
        for col, h in enumerate(row):
            if not _is_customer_header(h):
                continue
            rcol = next((k for k in range(col + 1, len(row)) if isinstance(row[k], str) and row[k].strip()), None)
            right = row[rcol] if rcol is not None else None
            brow = next((r for r in rows[ri + 1:ri + 4]
                         if col < len(r) and isinstance(r[col], str) and r[col].strip()), None)
            below = _customer_name_ok(brow[col]) if brow is not None and "\n" not in brow[col].strip() else ""
            # 見出しの行（「客先 | 機種 | 台数」）: すぐ下が名前で、右隣の下にも値がある。右隣は別の見出しなので下を採る
            if below and rcol is not None and rcol < len(brow) and brow[rcol] not in (None, ""):
                v = below
            else:
                v = (_customer_name_ok(right) if right and "\n" not in right.strip() else "") or below
            if v and v not in _MAKER_NAMES and v not in seen:
                seen.add(v)
                out.append({"value": v, "label": "会社名(客先の欄)"})
    return out



_CODE_SEP = r"[\-－‐‑‒–—―−_＿ 　/／.．・]"


def code_patterns(value: str) -> list[tuple[str, str]]:
    """設備番号・図番・注文番号などの英数字の番号から、区切りの書き方の違い
    （MZ-L3-0425 ⇔ MZL30425・MZ_L3_0425・MZ L3 0425）にも一致する正規表現を作る。
    最後の区切りの後が5桁以上の数字なら、その数字だけで書かれた所（注文No.08812）も消す。
    戻り値は (見せる値, 正規表現) の一覧"""
    v = unicodedata.normalize("NFKC", value.strip())
    chunks = [c for c in re.split(_CODE_SEP + "+", v) if c]
    if len(chunks) < 2 or not all(re.fullmatch(r"[A-Za-z0-9]+", c) for c in chunks) \
            or not re.search(r"\d", v) or len("".join(chunks)) < 5:
        return []
    body = (_CODE_SEP + "?").join(tolerant_pattern(c) for c in chunks)
    out = [(value, rf"(?<![A-Za-z0-9Ａ-Ｚａ-ｚ０-９]){body}(?![0-9０-９])")]
    tail = chunks[-1]
    if re.fullmatch(r"\d{5,}", tail):
        out.append((tail, rf"(?<![0-9０-９]){tolerant_pattern(tail)}(?![0-9０-９])"))
    return out

# 候補検出の途中で読んだ文字を集める入れ物（既定は None＝集めない）。形式ごとの読み方（本文・セル・図形・
# ヘッダー等）をもう一度書かずに、同じ文字を AI候補にも渡すために使う
import contextvars
SCAN_TEXT_TAP: contextvars.ContextVar = contextvars.ContextVar("scan_text_tap", default=None)


def scan_text_candidates(text: str, extra_patterns: list[dict] | None = None) -> list[dict]:
    """任意のテキストからマスク候補を検出して返す（PDF/DOCX/テキスト共通）

    パターンに捕捉グループ(...)がある場合はグループ1の値のみを候補にする
    （「客先名：〇〇」のようなラベル一致で、ラベル部分を候補に含めないため）。
    """
    tap = SCAN_TEXT_TAP.get()
    if tap is not None:
        tap.append(text)  # 候補検出が読んだ文字を、AI候補（ner_candidates.py）にも渡すための控え
    patterns = list(SCAN_PATTERNS)
    for ep in (extra_patterns or []):
        patterns.append((ep.get("label", "その他"), ep["pattern"]))

    seen: set[str] = set()
    results: list[dict] = []
    for label, pat in patterns:
        try:
            for m in re.finditer(pat, text):
                val = (m.group(1) if m.lastindex else m.group(0)).strip()
                if _generic_candidate(label, val):
                    continue
                out_label = label
                if label == "個人名(推定)" and re.search(rf"(?:{_NOT_GIVEN_NAME})$", val):
                    # 姓＋業種の語（山田運送・鈴木塗装）は会社の名前。個人名として選ぶと姓と名に分けて消すので、
                    # 「運送」「塗装」だけの所まで消える
                    out_label = "会社名(姓と業種)"
                # マスク済みの置換ラベル(《客先名》等)を候補として出さない。
                # 一度マスクしたファイルを再度かけたときに無意味な候補が並ぶため。
                if "《" in val or "》" in val:
                    continue
                if val and val not in seen:
                    seen.add(val)
                    results.append({"value": val, "label": out_label})
        except re.error:
            pass

    # 「客先」「納入先」等の見出しの隣に書いた会社名（「客先：トーワ」「客先　瑞穂野」）
    for val in _customer_label_candidates(text):
        if val not in seen:
            seen.add(val)
            results.append({"value": val, "label": "会社名(客先の欄)"})

    # 出席者・参加者・cc 等の欄に並べた名前（「出席者: 霧島課長、綾瀬主任、真壁」「当社 高橋、伊藤、森」）
    for val in _listed_names(text):
        if val not in seen:
            seen.add(val)
            results.append({"value": val, "label": "個人名(出席者等の欄)"})

    # 姓だけ候補になった人の、名まで書いた所（「綾瀬主任」で姓が分かり、連絡先に「綾瀬 真琴」）
    person_labels = ("個人名", "姓のみ", "担当者名", "会社名/個人名")
    surnames = [r["value"] for r in results
                if r["value"] and r["label"].startswith(person_labels) and re.fullmatch(r"[一-龥々]{2,3}", r["value"])]
    for sur in surnames:
        for m in re.finditer(rf"(?<![一-龥々]){re.escape(sur)}[ 　]?((?:(?!(?:{_TITLE_ALT}))[一-龥々]){{1,3}})"
                             rf"(?:(?=[ 　]?(?:{_TITLE_ALT}))|(?![一-龥々]))", text):
            given = m.group(1)
            full = m.group(0)
            if given in _NOT_PERSON_WORDS or given[-1] in _NOT_PERSON_TAIL or re.search(_NOT_GIVEN_NAME, given):
                continue
            if full not in seen:
                seen.add(full)
                results.append({"value": full, "label": "個人名(姓に続く名)"})

    # 会社名から会社の種類（株式会社・(株) 等）を除いた名前。文書の別の所に種類を付けずに書かれて
    # いる（「瑞穂野ケミカルの設備」）と、正式名だけを選んでも残るので、候補として並べる
    for r in list(results):
        core = _CORP_TOKEN.sub("", r["value"]).strip(" 　")
        if len(core) < 2 or core == r["value"] or core in seen:
            continue
        rest = re.sub(tolerant_pattern(r["value"]), "\0", text)  # 正式名で書かれた所を除いて探す
        if re.search(tolerant_pattern(core), rest):
            seen.add(core)
            results.append({"value": core, "label": "会社名(株式会社等を除いた名前)"})

    return results


def scan_pdf_candidates(pdf_bytes: bytes, extra_patterns: list[dict] | None = None) -> list[dict]:
    """PDFテキストからマスク候補を検出して返す"""
    try:
        import fitz
    except ImportError:
        return []

    doc, _ = _open_pdf_all_layers(pdf_bytes)  # 非表示レイヤーの文字・画像も候補に出す
    texts = [page.get_text() for page in doc]
    # 見た目の並びの文字も見る（表題欄の「設計」と「霧島」は別の文字のまとまりで、見た目では同じ行）
    texts += [page.get_text(sort=True) for page in doc]
    # 罫線のある表は、見出しが「担当」「客先」の列の値も候補にする（表を探すのは1ページ0.1秒ほどかかるので、
    # 見出しになる語があるページだけ、先頭100ページまで）
    table_found = []
    # 見出し（客先 等）の右隣・すぐ下にある文字（位置で見る）
    for page in list(doc)[:300]:
        try:
            table_found += [{"value": v, "label": "会社名(客先の欄)"} for v in _pdf_customer_neighbours(page)]
        except Exception:
            pass
    header_hint = re.compile(r"担当|氏名|作成者|承認者|責任者|設計者|客先|顧客|取引先|得意先|発注|納入先|納品先|施主|窓口")
    for page, ptext in list(zip(doc, texts))[:100]:
        if not header_hint.search(ptext):  # 見出しになる語が無いページは表を探さない
            continue
        try:
            for tab in page.find_tables().tables:
                rows = [[c if isinstance(c, str) else None for c in r] for r in tab.extract()]
                table_found += table_column_candidates(rows)
        except Exception:
            pass
    # 文書情報（タイトル・作成者等）も候補の対象にする。ここを見ないと、
    # ページ上に出てこない客先名・担当者名が候補一覧に現れず、
    # 利用者がチェックする機会のないままファイルに残ってしまう。
    meta = doc.metadata or {}
    texts += [meta[f] for f in _PDF_METADATA_FIELDS
              if isinstance(meta.get(f), str) and meta[f].strip()]
    # XMP・しおり・注釈も同じ理由で候補の対象にする
    texts += [text for _, _, text in _iter_pdf_hidden_texts(doc)]
    doc.close()
    found = scan_text_candidates("\n".join(texts), extra_patterns)
    have = {f["value"] for f in found}
    return found + [f for f in dict((t["value"], t) for t in table_found).values() if f["value"] not in have]


def scan_docx_candidates(source, extra_patterns: list[dict] | None = None) -> list[dict]:
    """DOCXテキストからマスク候補を検出して返す（sourceはパスまたはfile-like）。
    表の見出しが「担当」「客先」の列の値も候補にする"""
    found = scan_text_candidates(extract_docx_text(source), extra_patterns)
    try:
        from docx import Document
        if hasattr(source, "seek"):
            source.seek(0)
        have = {f["value"] for f in found}
        for table in Document(source).tables:
            rows = [[cell.text for cell in row.cells] for row in table.rows]
            found += [f for f in table_column_candidates(rows) if f["value"] not in have]
            have = {f["value"] for f in found}
    except Exception:
        pass
    return found


def scan_plain_text_candidates(raw: bytes, extra_patterns: list[dict] | None = None,
                               suffix: str = "") -> list[dict]:
    """テキストファイルの内容からマスク候補を検出して返す（HTML/XML/JSONは文字参照を直し、タグを除いて読む）"""
    text = _unescape_text_for(_decode_text_bytes(raw), suffix)
    if suffix in _MARKUP_SUFFIXES:
        text = _TAG.sub(" ", text)
    elif suffix != ".json":
        text = _decode_text_escapes(text)
    found = scan_text_candidates(text, extra_patterns)
    if suffix in (".csv", ".tsv"):
        # 表の見出しが「担当」「客先」の列の値も候補にする（台帳を CSV で出したもの）
        import csv
        try:
            rows = list(csv.reader(text.splitlines(), delimiter="\t" if suffix == ".tsv" else ","))
            have = {f["value"] for f in found}
            found += [f for f in table_column_candidates(rows) if f["value"] not in have]
        except csv.Error:
            pass
    return found


def scan_file_candidates(filename: str, raw: bytes, extra_patterns: list[dict] | None = None) -> list[dict]:
    """ファイル種別を判定してマスク候補を検出して返す（PDF/DOCX/テキスト共通の入口）。
    旧形式は新形式に変換してから調べる（変換できなければ UnsupportedFormatError）"""
    filename, raw = as_modern(filename, raw)
    suffix = Path(filename).suffix.lower()
    if suffix == ".pdf":
        return scan_pdf_candidates(raw, extra_patterns)
    elif suffix == ".docx":
        import io
        return scan_docx_candidates(io.BytesIO(raw), extra_patterns)
    elif suffix == ".xlsx":
        import io
        return scan_xlsx_candidates(io.BytesIO(raw), extra_patterns)
    elif suffix == ".pptx":
        import io
        return scan_pptx_candidates(io.BytesIO(raw), extra_patterns)
    elif suffix in TEXT_SUFFIXES or suffix == "":
        return scan_plain_text_candidates(raw, extra_patterns, suffix=suffix)
    return []


def render_pdf_pages(pdf_bytes: bytes, max_pages: int = 10, scale: float = 1.5, start_page: int = 0) -> list[dict]:
    """PDF各ページをPNG画像としてレンダリングして返す"""
    try:
        import fitz
        import base64
    except ImportError:
        return []

    doc, _ = _open_pdf_all_layers(pdf_bytes)  # 非表示レイヤーの文字・画像も候補に出す
    mat = fitz.Matrix(scale, scale)
    pages = []

    end = min(start_page + max_pages, len(doc))
    for i in range(start_page, end):
        page = doc[i]
        pix = page.get_pixmap(matrix=mat)
        b64 = base64.b64encode(pix.tobytes("png")).decode()
        pages.append({
            "page": i,
            "pdf_width": page.rect.width,
            "pdf_height": page.rect.height,
            "image": f"data:image/png;base64,{b64}",
        })

    doc.close()
    return pages


def _norm_char(c: str) -> str:
    """照合用の文字正規化: 全角/半角の差・英字の大文字/小文字・ハイフン類の字種差を吸収する"""
    if _VS_RE.fullmatch(c) or c in _ZERO_WIDTH:
        return ""  # 異体字の選択子・幅ゼロの文字は見えないので照合では無視する
    c = unicodedata.normalize("NFKC", c)
    c = "".join(ch.lower() if ch.isascii() else _KANJI_DIGIT_OF.get(ch) or _KANJI_CANON.get(ch, ch) for ch in c)
    # ハイフン・ダッシュ類はすべて '-' に寄せる
    return "".join("-" if ch in HYPHEN_CHARS else ch for ch in c)


def _generalize_pattern(tn: str) -> str:
    """正規化済み文字列を形式パターン(正規表現)に汎化する。
    例: '5263-1649F' → r'\\d\\d\\d\\d-\\d\\d\\d\\d[A-Za-z]'
    数字→\\d、半角英字→[A-Za-z]、その他(記号・日本語)はリテラルのまま。
    """
    parts = []
    for c in tn:
        if c.isdigit():
            parts.append(r"\d")
        elif c.isalpha() and c.isascii():
            parts.append("[A-Za-z]")
        else:
            parts.append(re.escape(c))
    return "".join(parts)


def _canon_corp_forms(s: str) -> str:
    """会社の種類の書き方を (株) の形にそろえる（照合用）"""
    def one(m):
        form = _corp_form_of(m.group(0))
        return f"({form[1]})" if form else m.group(0)
    return _CORP_TOKEN.sub(one, s)


_HALF_KANA_RUN = re.compile(r"[\uff61-\uff9f]+")


def _norm_str(s: str) -> str:
    # 半角カナは並びごと全角にする（1文字ずつでは「ｽﾞ」が「ス」と濁点に分かれ、「ズ」と一致しない。125周目）
    s = _HALF_KANA_RUN.sub(lambda m: unicodedata.normalize("NFKC", m.group()), s)
    s = _canon_corp_forms(_compose_marks(s))
    return "".join(_norm_char(c) for c in s if not c.isspace())


class _AuditLiteral(str):
    """照合用に正規化した値（小文字化を含む）。検査結果には入力に近い表記（.shown）を出す"""
    def __new__(cls, original: str):
        obj = super().__new__(cls, _norm_str(original))
        obj.shown = "".join(unicodedata.normalize("NFKC", c) for c in original if not c.isspace())
        return obj


def _build_audit_matchers(literal_texts: list[str] | None, generalize: bool) -> tuple[list[str], list[re.Pattern]]:
    """監査(残存チェック)用の照合対象を組み立てる。戻り値: (正規化済みリテラル一覧, 汎化パターン一覧)"""
    literals = [_AuditLiteral(t) for t in (literal_texts or []) if _norm_str(t)]
    gen_pats = []
    if generalize:
        for tn in literals:
            if len(tn) >= 6:
                try:
                    gen_pats.append(re.compile(_generalize_pattern(tn)))
                except re.error:
                    pass
    return literals, gen_pats


def _collect_hits(raw_val: str, literals: list[str], gen_pats: list[re.Pattern],
                  regex_rules: list[MaskRule] | None) -> list[str]:
    """1つの文字列に対する残存検出の内訳を返す（監査の共通処理）"""
    stream = _norm_str(raw_val)
    if "%" in raw_val:  # URLの中でエンコードされた値（%E7%91%9E…・Shift_JIS の %90%A3…）も見る
        from urllib.parse import unquote
        layer = raw_val
        for _ in range(3):  # 二重・三重に変換したもの（%25E9…）も戻す
            for m in _PCT_TOKEN.finditer(layer):
                for plain, _enc in _pct_decodings(m.group(0)):
                    stream += "\n" + _norm_str(plain)
            plain = unquote(layer)
            if plain == layer:
                break
            stream += "\n" + _norm_str(plain)
            layer = plain
    # メールの件名の形（=?…?=）・Base64 の語・バイトや文字の番号を並べて書いた値（\xe9\x88…・16進ダンプ等）
    for plain in _encoded_plains(raw_val):
        stream += "\n" + _norm_str(plain)
    if "\\" in raw_val or "&#" in raw_val or ";#" in raw_val:  # 文字として書いた \u9234・&#37428;・\9234（CSS）
        dec = _decode_text_escapes(raw_val)
        if dec != raw_val:
            stream += "\n" + _norm_str(dec)
    hits = []
    for lit in literals:
        if lit in stream:
            hits.append(f"文字列: {getattr(lit, 'shown', lit)[:20]}")
    for pat in gen_pats:
        m = pat.search(stream)
        if m:
            hits.append(f"形式一致: {m.group()[:20]}")
    for rule in (regex_rules or []):
        m = rule.pattern.search(raw_val)
        if m:
            hits.append(f"{rule.label}: {m.group()[:20]}")
    return hits


def audit_pdf(pdf_path: Path, literal_texts: list[str] | None = None,
              regex_rules: list[MaskRule] | None = None,
              generalize: bool = False) -> list[dict]:
    """マスク済みPDFを再スキャンし、対象文字列・形式・パターンが残っているページを返す。

    数百ページのPDFでも、目視確認が必要なページだけを特定できる。
    戻り値: [{"page": ページ番号(1始まり), "hits": [検出内容, ...]}, ...]
    """
    try:
        import fitz
    except ImportError:
        return []

    literals, gen_pats = _build_audit_matchers(literal_texts, generalize)

    doc, _ = _open_pdf_all_layers(pdf_path)  # 非表示レイヤーに残っていないかも調べる
    flagged = []
    for i, page in enumerate(doc):
        hits = _collect_hits(page.get_text(), literals, gen_pats, regex_rules)
        # 画面の並び（上→下・左→右）に並べ直した文字（描いた順が画面の並びと違うと、つながらない）
        hits += [h for h in _collect_hits(page.get_text(sort=True), literals, gen_pats, regex_rules)
                 if h not in hits]
        # 切り抜きの形（クリップ）の外に置かれて見えない文字（既定の取り出しでは出てこない）
        noclip = page.get_text(flags=fitz.TEXTFLAGS_TEXT & ~fitz.TEXT_MEDIABOX_CLIP)
        hits += [f"見えない所/{h}" for h in _collect_hits(noclip, literals, gen_pats, regex_rules) if h not in hits]
        outside = _pdf_text_outside_view(doc, page)
        if outside:
            hits += [f"表示範囲の外/{h}" for h in _collect_hits(outside, literals, gen_pats, regex_rules)]
        if hits:
            flagged.append({"page": i + 1, "hits": sorted(set(hits))})

    # 文書情報（ページ本文ではないため page 番号を持たない。0 で「ページ外」を表す）
    meta = doc.metadata or {}
    meta_hits = []
    for field in _PDF_METADATA_FIELDS:
        val = meta.get(field)
        if isinstance(val, str) and val:
            meta_hits += [f"{field}/{h}" for h in _collect_hits(val, literals, gen_pats, regex_rules)]
    # XMP・しおり（文書単位: page 0）と注釈（そのページ）
    by_page: dict[int, list[str]] = {}
    for page_no, kind, text in _iter_pdf_hidden_texts(doc):
        hits = _collect_hits(text, literals, gen_pats, regex_rules)
        by_page.setdefault(page_no, []).extend(f"{kind}/{h}" for h in hits)
    for page_no, text in _pdf_appearance_texts(doc):
        hits = _collect_hits(text, literals, gen_pats, regex_rules)
        by_page.setdefault(page_no, []).extend(f"注釈・入力欄・署名欄の見た目/{h}" for h in hits)
    meta_hits += by_page.pop(0, [])
    # データの入れ物（ストリーム）。どの文字コードか分からず読み違えた文字に誤一致しうるので、
    # 入力した値・選んだ候補（リテラル）だけで調べる
    for xref, text in _iter_pdf_data_stream_texts(doc):
        meta_hits += [f"PDF内部のデータ(xref {xref})/{h}" for h in _collect_hits(text, literals, [], None)]
    for page in doc:  # 音声・動画・3Dモデル（中身をマスクできない。マスクでは取り除く）
        for annot_xref in _pdf_annot_xrefs(doc, page):
            sub = doc.xref_get_key(annot_xref, "Subtype")[1].lstrip("/")
            if sub in _PDF_MEDIA_ANNOTS:
                meta_hits.append(f"{_PDF_MEDIA_ANNOTS[sub]}(ページ {page.number + 1}・xref {annot_xref})/中身を検査できません")
    # 描画データの注釈行（% から行末まで。画面に出ない）
    comment_xrefs = set()
    for page in doc:
        comment_xrefs.update(page.get_contents())
    for xref in range(1, doc.xref_length()):
        try:
            if doc.xref_is_stream(xref) and doc.xref_get_key(xref, "Subtype")[1] == "/Form":
                comment_xrefs.add(xref)
        except Exception:  # noqa: BLE001
            continue
    for xref in sorted(comment_xrefs):
        try:
            data = doc.xref_stream(xref) or b""
        except Exception:  # noqa: BLE001
            continue
        if b"%" in data:
            text = "\n".join(_decode_pdf_comment(data[a:b]) for a, b in _pdf_content_comments(data))
            meta_hits += [f"描画データの注釈行(xref {xref})/{h}" for h in _collect_hits(text, literals, [], None)]
    # 画像（JPEG・JPEG 2000）の埋め込み情報が残っていないか（値の有無に関係なく。マスクが取り除くはずのもの）
    for xref in range(1, doc.xref_length()):
        try:
            if not doc.xref_is_stream(xref):
                continue
            filt = doc.xref_get_key(xref, "Filter")[1]
            if "DCTDecode" not in filt and "JPXDecode" not in filt:
                continue
            raw = doc.xref_stream_raw(xref)
        except Exception:  # noqa: BLE001
            continue
        new = _strip_jpeg_metadata(raw) if "DCTDecode" in filt else _strip_jp2_metadata(raw)
        if new is not None and new != raw:
            meta_hits.append(f"画像の埋め込み情報(xref {xref})")
    # 名前（/名前。名前付きのリンク先の見出し・タグ名等）
    lit_lower = [str(t).lower().encode("utf-8", "ignore") for t in (literal_texts or []) if str(t).isascii()]

    def _maybe_name(data: bytes) -> bool:
        if b"#" in data:
            return True
        low = data.lower()
        return any(n and n in low for n in lit_lower)

    for xref, text in _iter_pdf_name_texts(doc, _maybe_name):
        meta_hits += [f"PDF内部の名前(xref {xref})/{h}" for h in _collect_hits(text, literals, [], None)]
    for entry in flagged:
        entry["hits"] = sorted(set(entry["hits"] + by_page.pop(entry["page"], [])))
    for page_no, hits in by_page.items():
        if hits:
            flagged.append({"page": page_no, "hits": sorted(set(hits))})
    if meta_hits:
        flagged.append({"page": 0, "hits": sorted(set(meta_hits))})
    flagged.sort(key=lambda f: f["page"])

    doc.close()
    return flagged


def audit_text_blob(text: str, literal_texts: list[str] | None = None,
                     regex_rules: list[MaskRule] | None = None,
                     generalize: bool = False, unit: str = "行") -> list[dict]:
    """任意のテキストを行単位で再スキャンし、対象文字列・形式・パターンが残っている行を返す。

    DOCX/テキストファイルの監査に使う（PDFのページ単位に相当する行/段落単位）。
    戻り値: [{"location": "行N" 等, "hits": [検出内容, ...]}, ...]
    """
    literals, gen_pats = _build_audit_matchers(literal_texts, generalize)

    flagged = []
    for i, line in enumerate(text.splitlines()):
        if not line.strip():
            continue
        hits = _collect_hits(line, literals, gen_pats, regex_rules)
        if hits:
            flagged.append({"location": f"{unit}{i + 1}", "hits": sorted(set(hits))})
    return flagged


def audit_docx(source, literal_texts: list[str] | None = None,
               regex_rules: list[MaskRule] | None = None,
               generalize: bool = False) -> list[dict]:
    """マスク済みDOCXを再スキャンし、対象文字列・形式・パターンが残っている箇所を返す。

    戻り値: [{"location": "本文 段落3" / "表1 2行1列" / "文書プロパティ(creator)" 等,
              "hits": [検出内容, ...]}, ...]
    """
    literals, gen_pats = _build_audit_matchers(literal_texts, generalize)

    flagged = []
    for where, text in _iter_docx_texts(source):
        hits = _collect_hits(text, literals, gen_pats, regex_rules)
        if hits:
            flagged.append({"location": where, "hits": sorted(set(hits))})
    flagged += _audit_ooxml_parts(source, literals, gen_pats)
    flagged += _audit_ooxml_human_attrs(source, regex_rules)
    flagged += _audit_chart_caches(source, regex_rules)
    flagged += _audit_custom_data(source, regex_rules)
    return flagged


def audit_text_file(raw: bytes, literal_texts: list[str] | None = None,
                     regex_rules: list[MaskRule] | None = None,
                     generalize: bool = False, suffix: str = "") -> list[dict]:
    """マスク済みテキストファイルを再スキャンし、対象文字列・形式・パターンが残っている行を返す。
    HTML/XML/JSON は文字参照・エスケープを普通の文字に直して読み、HTML/XML はタグを除いた本文も調べる"""
    text = _unescape_text_for(_decode_text_bytes(raw), suffix)
    if suffix != ".json":
        text = _decode_text_escapes(text)  # 文字参照・\u で書かれた値（Markdown は文字参照を文字で表示する）
    if suffix in _MARKUP_SUFFIXES:
        import html as _html
        text = _html.unescape(text)  # 検査は読むだけなので、名前付きの参照（&amp; 等）も文字に戻す
    flagged = audit_text_blob(text, literal_texts, regex_rules, generalize, unit="行")
    if suffix in _COL_SEPS and literal_texts:  # 列に分けて入れた値（姓,名 / Markdown の表）
        seen = {h for f in flagged for h in f["hits"]}
        sep_re = re.compile(_COL_SEPS[suffix])
        # JSON は項目が行をまたぐ（整形した JSON）ので、区切りを除いてから行に分ける
        lines = sep_re.sub("", text).splitlines() if suffix == ".json" else text.splitlines()
        for i, line in enumerate(lines):
            if suffix != ".json" and not sep_re.search(line):
                continue
            for f in audit_text_blob(sep_re.sub("", line), literal_texts, None, False,
                                     unit=f"行{i + 1}（列の区切りを除いた文字）"):
                f["hits"] = [h for h in f["hits"] if h not in seen]
                if f["hits"]:
                    f["location"] = f"行{i + 1}（列の区切りを除いた文字）"
                    flagged.append(f)
    # メールの件名・差出人の形（=?…?=）や Base64 で書かれた値（ログ等）
    seen = {h for f in flagged for h in f["hits"]}
    # quoted-printable は「=」で終わる行が次の行に続く（長い行の折り返し）ので、つないでから行に分ける
    lines = [(f"行{i + 1}", line) for i, line in enumerate(text.splitlines())]
    if "=\n" in text or "=\r\n" in text:  # 元の行も、折り返しをつないだ行も見る
        lines += [("折り返しをつないだ行", line) for line in re.sub(r"=\r?\n", "", text).splitlines()]
    for where, line in lines:
        plains = _encoded_plains(line)
        if plains:
            loc = f"{where}（メールの件名の形・Base64・バイトの並びを戻した文字）"
            for f in audit_text_blob("\n".join(plains), literal_texts, regex_rules, generalize, unit=loc):
                f["hits"] = [h for h in f["hits"] if h not in seen]
                if f["hits"]:
                    f["location"] = loc
                    seen.update(f["hits"])
                    flagged.append(f)
    if suffix == ".md":  # 強調・タグの記号を除いた（表示される）文字でも調べる
        seen = {h for f in flagged for h in f["hits"]}
        import html as _html
        shown = _html.unescape(re.sub(r"<!--.*?-->|<[^<>\n]*>|[*_~`\\]", "", text))  # &nbsp; 等も文字で表示される
        for f in audit_text_blob(shown, literal_texts, regex_rules, generalize, unit="行"):
            f["hits"] = [h for h in f["hits"] if h not in seen]
            if f["hits"]:
                flagged.append(f)
    if suffix in _MARKUP_SUFFIXES:
        seen = {h for f in flagged for h in f["hits"]}
        body = _TAG.sub("", text)
        if "<r" in text.lower():  # ルビの読みを除いた本文（<ruby>鈴木<rt>すずき</rt></ruby>一郎）も
            body += "\n" + _TAG.sub("", _RUBY_READING_RE.sub("", text))
        for f in audit_text_blob(re.sub(r"[^\S\n]+", "", body), literal_texts, regex_rules, generalize,
                                 unit="タグを除いた本文"):
            f["hits"] = [h for h in f["hits"] if h not in seen]
            if f["hits"]:
                flagged.append(f)
    return flagged


def audit_file(filename: str, raw: bytes, literal_texts: list[str] | None = None,
               regex_rules: list[MaskRule] | None = None,
               generalize: bool = False) -> list[dict]:
    """ファイル種別を判定してマスク後の残存チェックを行う（PDFを除く共通の入口。PDFはaudit_pdfを直接使用）"""
    suffix = Path(filename).suffix.lower()
    if suffix == ".docx":
        import io
        return audit_docx(io.BytesIO(raw), literal_texts, regex_rules, generalize)
    elif suffix == ".xlsx":
        import io
        return audit_xlsx(io.BytesIO(raw), literal_texts, regex_rules, generalize)
    elif suffix == ".pptx":
        import io
        return audit_pptx(io.BytesIO(raw), literal_texts, regex_rules, generalize)
    elif suffix in TEXT_SUFFIXES or suffix == "":
        return audit_text_file(raw, literal_texts, regex_rules, generalize, suffix=suffix)
    elif suffix in IMAGE_SUFFIXES:
        return audit_image(raw, literal_texts)
    return []


def _pdf_search(page, needle: str, drop_flags: int = 0) -> list:
    """ページの文字の検索。行末のハイフンをつなぐ既定の動き（TEXT_DEHYPHENATE）は使わない。
    使うと、行末が半角「-」の行（表の空欄の「-」・型式の途中）より後ろで、返る位置が数文字ずれ、
    値の一部が塗られずに見えたまま残る（マスク後検査は文字が欠けているので気づかない）"""
    import fitz
    return page.search_for(needle, flags=fitz.TEXTFLAGS_SEARCH & ~fitz.TEXT_DEHYPHENATE & ~drop_flags)


def _redact_text_occurrences(page, targets: list[str], generalize: bool = False, skip_rects=None) -> int:
    """ページ内の全文字を空白無視で連結し、対象文字列に一致する箇所を黒塗りする。

    - テキストが複数のオブジェクトに分割されていても(例: '5'+'ABC-123'+'C')全体をカバー
    - 全角/半角・ハイフン字種の違いを正規化して照合
    - 一致部分の前後にスペースなしで密着している文字(枝番・改訂記号など)も塗り広げる
    - 一致文字がその行の過半を占める場合は行全体を黒塗り
      (図面欄のように1文字ずつ間隔をあけて配置され、シート番号・改訂記号が
       スペースを挟んで同じ欄に入っているケースをカバーする)
    - generalize=True の場合、対象文字列を形式パターンに汎化して照合する
      (例: '5263-1649F' → 数字4桁-数字4桁+英字1字 の形式すべてに一致。
       誤爆防止のため6文字以上の候補のみ汎化し、短い候補はリテラル一致)
    """
    import fitz

    def norm_str(s: str) -> str:
        return "".join(_norm_char(c) for c in s if not c.isspace())

    target_norms = [norm_str(t) for t in targets if norm_str(t)]
    if not target_norms:
        return 0

    # 照合パターンを構築(リテラル or 汎化形式)
    patterns: list[re.Pattern] = []
    for tn in target_norms:
        if generalize and len(tn) >= 6:
            patterns.append(re.compile(_generalize_pattern(tn)))
        else:
            patterns.append(re.compile(re.escape(tn)))

    # sort=True で視覚的な並び順(上→下、左→右)に文字を取得する
    # スペースは「区切りマーカー」として保持する(塗り広げの停止条件に使う)
    blocks = [b for b in page.get_text("rawdict", sort=True).get("blocks", []) if b.get("type") == 0]
    # 同じブロックの中の行は、描いた順のまま（左右逆に描かれた「一郎」「鈴木」は、画面では「鈴木一郎」と
    # 並んで見えても、つながらない。127周目）。上→下・左→右に並べ直した順でも照合する
    orders = [[ln for b in blocks for ln in b.get("lines", [])]]
    visual = [ln for b in blocks for ln in sorted(
        b.get("lines", []), key=lambda ln: (round((ln["bbox"][1] + ln["bbox"][3]) / 2), ln["bbox"][0]))]
    if [id(x) for x in visual] != [id(x) for x in orders[0]]:
        orders.append(visual)
    count = 0
    for lines in orders:
        count += _redact_in_line_order(page, lines, patterns, skip_rects=skip_rects)
    # 英語の行末のハイフネーション（「Chemi-」改行「cal」）: ハイフンを除いてつないだ並びでも照合する
    count += _redact_in_line_order(page, orders[-1], patterns, dehyphenate=True)
    return count


def _page_char_rects(page) -> list:
    import fitz
    return [fitz.Rect(ch["bbox"]) for b in page.get_text("rawdict").get("blocks", []) if b.get("type") == 0
            for ln in b.get("lines", []) for sp in ln.get("spans", []) for ch in sp.get("chars", [])
            if ch.get("c", "").strip()]


def _fit_redact_rect(rect, char_rects, margin: float = 0):
    """黒塗りの範囲（文字の枠＋余白）を、上下の行の文字の枠に重ならない高さに縮めて返す。
    行間が詰まった PDF（ブラウザで印刷した領収書等）は文字の枠が上下の行と重なり、範囲に入った隣の行の
    文字まで取り除かれて「パーソナライズド広告規約」が「パ　　約」のように欠ける（黒い四角は出ないので気づきにくい）。
    縮めるのは上下それぞれ文字の高さの2割まで（消す文字そのものが残らないようにする）"""
    out = rect + (-margin, -margin, margin, margin)
    limit = rect.height * 0.2
    y0, y1 = out.y0, out.y1
    for r in char_rects:
        if r.x1 <= out.x0 or r.x0 >= out.x1 or r.y1 <= out.y0 or r.y0 >= out.y1:
            continue
        if min(r.y1, rect.y1) - max(r.y0, rect.y0) > 0.5 * min(r.height, rect.height):
            continue  # 同じ段の文字（消す文字そのもの・横に並んだ別のまとまり）
        if (r.y0 + r.y1) < (rect.y0 + rect.y1):
            y0 = max(y0, r.y1)
        else:
            y1 = min(y1, r.y0)
    out.y0 = min(y0, rect.y0 + limit)
    out.y1 = max(y1, rect.y1 - limit)
    return out


def _redact_in_line_order(page, lines, patterns, dehyphenate: bool = False, skip_rects=None) -> int:
    import fitz
    items: list[tuple[str, "fitz.Rect | None", int]] = []  # (char, rect, line_id)
    line_bboxes: list["fitz.Rect"] = []
    line_char_counts: list[int] = []  # 行ごとの非スペース文字数
    for line in lines:
        line_id = len(line_bboxes)
        line_bboxes.append(fitz.Rect(line["bbox"]))
        n_chars = 0
        for span in line.get("spans", []):
            for ch in span.get("chars", []):
                c = ch.get("c", "")
                if not c:
                    continue
                if c.isspace():
                    items.append((" ", None, line_id))
                else:
                    items.append((c, fitz.Rect(ch["bbox"]), line_id))
                    n_chars += 1
        line_char_counts.append(n_chars)
        items.append((" ", None, line_id))  # 行末も区切り扱い

    # 正規化ストリームと、各位置→itemsインデックスの対応表を作る
    stream_chars: list[str] = []
    stream_map: list[int] = []
    joins: set[int] = set()   # 行末のハイフンを除いてつないだ位置（dehyphenate のとき）
    visible = [i for i, it in enumerate(items) if it[1] is not None]
    for k, i in enumerate(visible):
        c = items[i][0]
        if dehyphenate and c in "-\u2010\u2011" and 0 < k < len(visible) - 1:
            prev_i, next_i = visible[k - 1], visible[k + 1]
            if items[prev_i][2] == items[i][2] != items[next_i][2] and items[prev_i][0].isascii() \
                    and items[prev_i][0].isalpha() and items[next_i][0].isascii() and items[next_i][0].islower():
                joins.add(len(stream_chars))
                continue
        for nc in _norm_char(c):
            stream_chars.append(nc)
            stream_map.append(i)
    if dehyphenate and not joins:
        return 0
    stream = "".join(stream_chars)

    def _adjacent(a, b):  # aがbの左隣か
        h = max(a.height, b.height)
        same_row = abs((a.y0 + a.y1) - (b.y0 + b.y1)) / 2 < h * 0.7
        gap = b.x0 - a.x1
        return same_row and -h * 0.5 < gap < h * 0.35

    # （下のループの char_rects とは別の名前にする。同じ名前だと一致した文字だけの一覧に置き換わり、縮まらない）
    all_char_rects = [r for _, r, _ in items if r is not None]

    def _fit(rect, own_lines):
        return _fit_redact_rect(rect, all_char_rects, margin=1)

    count = 0
    for pat in patterns:
        for m in pat.finditer(stream):
            idx = m.start()
            mlen = m.end() - m.start()
            if mlen <= 0:
                continue
            if dehyphenate and not any(m.start() < j < m.end() for j in joins):
                continue  # ハイフンをまたがない一致は、普通の照合で塗ってある
            lo = stream_map[idx]
            hi = stream_map[idx + mlen - 1]
            if skip_rects:
                # 検索で見つけて塗ってある所（普通の書き方）は、もう一度は塗らない。ここの塗り方は前後の字・行の
                # 過半まで広げるので、塗り直すと消さなくてよい字まで消える
                cs = [items[i][1] for i in range(lo, hi + 1) if items[i][1] is not None]
                if cs and all(any(sr.contains(fitz.Point((c.x0 + c.x1) / 2, (c.y0 + c.y1) / 2)) for sr in skip_rects)
                              for c in cs):
                    continue

            # 前後に密着している文字まで塗り広げる
            # (スペースで停止。テキストオブジェクトの境界は幾何的な隣接判定で越える)
            while lo - 1 >= 0 and items[lo - 1][1] is not None and _adjacent(items[lo - 1][1], items[lo][1]):
                lo -= 1
            while hi + 1 < len(items) and items[hi + 1][1] is not None and _adjacent(items[hi][1], items[hi + 1][1]):
                hi += 1

            # 行ごとの一致文字数を数える
            matched_per_line: dict[int, int] = {}
            for i in range(lo, hi + 1):
                if items[i][1] is not None:
                    matched_per_line[items[i][2]] = matched_per_line.get(items[i][2], 0) + 1

            covered_lines: set[int] = set()
            char_rects: list["fitz.Rect"] = []
            for line_id, n_matched in matched_per_line.items():
                if line_char_counts[line_id] > 0 and n_matched / line_char_counts[line_id] >= 0.5:
                    # 行の過半が一致 → 行全体(欄全体)を黒塗り
                    covered_lines.add(line_id)
                else:
                    # 文中の一部 → 一致した文字だけ黒塗り
                    char_rects.extend(items[i][1] for i in range(lo, hi + 1)
                                      if items[i][1] is not None and items[i][2] == line_id)

            for line_id in covered_lines:
                page.add_redact_annot(_fit(line_bboxes[line_id], {line_id}), fill=(0, 0, 0))
                count += 1

            if char_rects:
                cur = fitz.Rect(char_rects[0])
                for r in char_rects[1:]:
                    same_row = abs((r.y0 + r.y1) - (cur.y0 + cur.y1)) / 2 < max(r.height, cur.height) * 0.7
                    if same_row:
                        cur |= r
                    else:
                        page.add_redact_annot(_fit(cur, set(matched_per_line)), fill=(0, 0, 0))
                        count += 1
                        cur = fitz.Rect(r)
                page.add_redact_annot(_fit(cur, set(matched_per_line)), fill=(0, 0, 0))
                count += 1

    return count


def _page_list(pages: list[int], limit: int = 20) -> str:
    text = ", ".join(str(p) for p in pages[:limit])
    return text + (f" ほか{len(pages) - limit}ページ" if len(pages) > limit else "")


def _pdf_has_unreadable_font(doc, page) -> bool:
    """文字として読み取れない字体（字の番号 → 文字の対応表 ToUnicode が無い CID 字体・Type3 字体）が
    ページにあるか。画面には字が見えても、取り出した文字は意味の無い字になるので、検索・黒塗り・検査にかからない"""
    try:
        fonts = page.get_fonts(full=True)
    except Exception:  # noqa: BLE001
        return False
    for f in fonts:
        xref, ftype, enc = f[0], f[2], f[5] or ""
        if not xref:
            continue
        try:
            has_map = doc.xref_get_key(xref, "ToUnicode")[0] != "null"
        except Exception:  # noqa: BLE001
            continue
        if has_map:
            continue
        if ftype == "Type3":
            return True
        if ftype == "Type0" and (enc.startswith("Identity") or not enc):
            return True
    return False


def _pdf_scan_kind(page) -> str | None:
    """スキャンしたページか。"no_text"=画像だけ、"ocr"=画像に文字の層が重なる、None=普通のページ"""
    import fitz
    try:
        boxes = [fitz.Rect(i["bbox"]) & page.rect for i in page.get_image_info()]
    except Exception:  # noqa: BLE001
        return None
    covered = max((b.get_area() for b in boxes), default=0)
    if covered < 0.5 * page.rect.get_area():
        return None
    words = page.get_text("words")
    if not words:
        return "no_text"
    big = [b for b in boxes if b.get_area() >= 0.5 * page.rect.get_area()]
    on_image = sum(1 for w in words if any(b.contains(fitz.Rect(w[:4])) for b in big))
    return "ocr" if on_image >= 0.5 * len(words) else None


def _widen_redactions_over_images(page) -> int:
    """画像の上（または下）に重なった文字への黒塗りを、その行全体＋余白に広げる。

    スキャンしてOCRをかけたPDFは、ページの画像に写った字の上に透明な文字の層を
    重ねている。文字の層の位置は画像の字と一字一字は合っていない（フォントも字幅も
    違う）ので、文字の層の位置どおりに塗ると、画像に写った字が端からはみ出して
    読めてしまう。画像と重なる行は、行全体を少し余白を取って塗る。
    """
    import fitz
    try:
        image_boxes = [fitz.Rect(i["bbox"]) for i in page.get_image_info()]
    except Exception:  # noqa: BLE001
        return 0
    image_boxes = [b for b in image_boxes if b.width > 20 and b.height > 10]
    if not image_boxes:
        return 0
    lines = []
    for block in page.get_text("dict").get("blocks", []):
        for line in block.get("lines", []):
            r = fitz.Rect(line["bbox"])
            if any(b.contains(r) or (b & r).get_area() > 0.5 * r.get_area() for b in image_boxes):
                lines.append(r)
    if not lines:
        return 0
    added = 0
    pending = [a.rect for a in page.annots(types=[fitz.PDF_ANNOT_REDACT])]
    for r in pending:
        for line in lines:
            overlap = min(r.y1, line.y1) - max(r.y0, line.y0)
            if overlap <= 0.3 * min(r.height, line.height) or not (r & line).width > 0:
                continue
            h = line.height
            wide = (line | r) + (-h * 0.6, -h * 0.3, h * 0.6, h * 0.3)
            page.add_redact_annot(wide, fill=(0, 0, 0))
            added += 1
    return added


# PDFの文書情報のうち、機密情報が入りうる文字列フィールド。
# format/encryption や日時はマスク対象にしない。
_PDF_METADATA_FIELDS = ("title", "author", "subject", "keywords", "creator", "producer")


def _literal_rules(values: list[str] | None, label: str = "《マスク》") -> list[MaskRule]:
    """値の一覧を、表記ゆれを許容する完全一致ルールに変換する（長い値から適用）"""
    rules = []
    for v in sorted({v for v in (values or []) if v.strip()}, key=len, reverse=True):
        rules.append(MaskRule(pattern=re.compile(tolerant_pattern(v)), label=label, literal=True))
    return rules


def _pdf_metadata_rules(rules: list[MaskRule], literal_texts: list[str] | None) -> list[MaskRule]:
    """文書情報の照合に使うルール。画面で選んだ候補文字列も完全一致ルールとして加える
    （候補はページの黒塗りでは文字単位照合に回るため rules に含まれないことがある）。"""
    return _literal_rules(literal_texts) + list(rules or [])


def _mask_pdf_metadata(doc, rules: list[MaskRule], literal_texts: list[str] | None = None) -> int:
    all_rules = _pdf_metadata_rules(rules, literal_texts)
    if not all_rules:
        return 0

    meta = doc.metadata or {}
    updates = {}
    total = 0
    for field in _PDF_METADATA_FIELDS:
        val = meta.get(field)
        if not isinstance(val, str) or not val:
            continue
        new_val, n = apply_rules(val, all_rules)
        if n:
            updates[field] = new_val
            total += n

    if updates:
        doc.set_metadata({**meta, **updates})
    return total


# ---- PDFのページ外のテキスト（XMP・しおり・注釈） ----
# いずれもページ本文ではないため黒塗りでは消えない。ビューアのプロパティ画面・
# しおりパネル・コメント一覧にそのまま表示される。

# 注釈の文字列を持つキー（info の名前）。content=本文、title=作成者名、subject=件名
_PDF_ANNOT_FIELDS = ("content", "title", "subject")


def _xmp_text(xmp: str) -> str:
    """XMP(XML)からタグを除いた文字列（検査・候補検出用）"""
    import html
    return html.unescape(re.sub(r"<[^>]+>", "\n", xmp or ""))


def _pdf_appearance_texts(doc):
    """（検査用）注釈・入力欄・署名欄の見た目（外観ストリーム）に描かれた文字を (ページ番号, 文字) で返す。
    ページの本文の取り出しには入らないので、写しのPDFで見た目をページに焼き付けて読む（114周目まで、
    署名欄の見た目に描かれた署名者の名前を見ていなかった）"""
    import fitz
    pages = [i for i, page in enumerate(doc)
             if any(doc.xref_get_key(r, "Subtype")[1] not in ("/Link", "/Popup") and doc.xref_get_key(r, "AP")[0] != "null"
                    for r in _pdf_annot_xrefs(doc, page))]
    if not pages:
        return []
    try:
        copy = fitz.open(stream=doc.tobytes(), filetype="pdf")
        before = {i: copy[i].get_text() for i in pages}
        copy.bake(annots=True, widgets=True)
        out = []
        for i in pages:
            after = copy[i].get_text()
            if after != before[i]:
                out.append((i + 1, after))
        copy.close()
        return out
    except Exception:  # noqa: BLE001
        return []


def _iter_pdf_hidden_texts(doc):
    """ページ外のテキストを (ページ番号(文書単位は0), 種別, 文字列) で列挙する"""
    try:
        xmp = doc.get_xml_metadata()
    except Exception:
        xmp = ""
    if xmp and xmp.strip():
        yield 0, "XMP", _xmp_text(xmp)
    for entry in doc.get_toc():
        if entry[1].strip():
            yield 0, "しおり", entry[1]
    for i, page in enumerate(doc):
        for annot in page.annots() or []:
            info = annot.info or {}
            for field in _PDF_ANNOT_FIELDS:
                val = info.get(field)
                if isinstance(val, str) and val.strip():
                    yield i + 1, "注釈", val
            kind, rc = doc.xref_get_key(annot.xref, "RC")
            if kind == "string" and rc.strip():
                yield i + 1, "注釈", _xmp_text(rc)
        for widget in page.widgets() or []:
            for attr in ("field_value", "field_label", "field_name"):
                val = getattr(widget, attr, None)
                if isinstance(val, str) and val.strip():
                    yield i + 1, "フォーム", val
        for link in page.get_links():
            if isinstance(link.get("uri"), str) and link["uri"].strip():
                yield i + 1, "リンク先", link["uri"]
    for name in doc.embfile_names():
        yield 0, "添付ファイル", name
    for key, text in _pdf_object_texts(doc):
        yield 0, f"PDF内部({key})", text
    for _, _, found in _iter_pdf_marked_content(doc):
        for _, _, key, text in found:
            if text.strip():
                yield 0, f"PDF内部({key})", text


_PDF_FONT_SUBTYPES = {"/Type1C", "/CIDFontType0C", "/OpenType"}
_PDF_DATA_STREAM_MAX = 50 * 1024 * 1024


def _iter_pdf_data_stream_texts(doc):
    """ページの描画・画像・フォント以外のストリーム（データの入れ物）の中身を
    (xref, 文字) で列挙する（マスク後検査用）。

    アプリの非公開データ・ページや画像ごとのXMP・XFAフォーム・未知の拡張などは、文字列ではなく
    ストリームに入るので、全オブジェクトの文字列の検査ではかからない。どの文字コードで
    書かれているか分からないので、UTF-8・UTF-16・Shift_JIS のそれぞれで読む。
    文書全体のXMPは別に読むので除く。
    """
    skip = set()
    for page in doc:
        try:
            skip.update(page.get_contents())
        except Exception:  # noqa: BLE001
            pass
    kind, val = doc.xref_get_key(doc.pdf_catalog(), "Metadata")
    if kind == "xref":
        skip.add(int(val.split()[0]))
    for xref in range(1, doc.xref_length()):
        if xref in skip:
            continue
        try:
            if not doc.xref_is_stream(xref):
                continue
            subtype = doc.xref_get_key(xref, "Subtype")[1]
            if subtype in ("/Image", "/Form") or subtype in _PDF_FONT_SUBTYPES:
                continue
            if any(doc.xref_get_key(xref, k)[0] != "null" for k in ("Length1", "Length2", "Length3")):
                continue
            data = doc.xref_stream(xref)
        except Exception:  # noqa: BLE001
            continue
        if not data or len(data) > _PDF_DATA_STREAM_MAX:
            continue
        for enc in ("utf-8", "utf-16-be", "utf-16-le", "cp932"):
            text = data.decode(enc, "ignore")
            if text.strip():
                yield xref, text
        for enc in ("utf-16-be", "utf-16-le"):  # 奇数番目のバイトから始まる UTF-16（音声のタグ等）
            text = data[1:].decode(enc, "ignore")
            if text.strip():
                yield xref, text


_PDF_INFO_STANDARD = {"Title", "Author", "Subject", "Keywords", "Creator", "Producer",
                      "CreationDate", "ModDate", "Trapped"}


def _remove_pdf_private_data(doc) -> int:
    """ページの描画に使われない「データの入れ物」を取り除く。

    - ページの縮小画像（/Thumb）: マスク前のページの絵がそのまま写っている
    - アプリの非公開データ（/PieceInfo。Illustrator の AIPrivateData 等）: 編集用に元の図を丸ごと持つ
    - ページ・画像等ごとのXMP（/Metadata。文書全体のXMPは別に扱う）
    - XFAフォーム（/AcroForm/XFA）: フォームの中身をXMLで持つ
    どれもストリームなので文字列の掃除にかからず、中を確実にマスクできないため、値に関係なく取り除く
    """
    cat = doc.pdf_catalog()
    counts = {"thumb": 0, "piece": 0, "meta": 0, "xfa": 0}
    # 文書情報の独自の項目（元ファイルの場所 /SourceFile・更新者名 等。中身が決まっていない）
    custom_keys = []
    kind, val = doc.xref_get_key(-1, "Info")
    if kind == "xref":
        ix = int(val.split()[0])
        for key in doc.xref_get_keys(ix):
            if key not in _PDF_INFO_STANDARD:
                doc.xref_set_key(ix, key, "null")
                custom_keys.append(key)
    if custom_keys:
        _warn(f"文書情報の独自の項目（{', '.join(custom_keys[:10])}）を取り除きました"
              "（作成ソフトが元のファイルの場所・更新者名などを入れることがあるため）")
    for xref in range(1, doc.xref_length()):
        try:
            keys = doc.xref_get_keys(xref)
        except Exception:  # noqa: BLE001
            continue
        if "Thumb" in keys:
            doc.xref_set_key(xref, "Thumb", "null")
            counts["thumb"] += 1
        if "PieceInfo" in keys:
            doc.xref_set_key(xref, "PieceInfo", "null")
            counts["piece"] += 1
        if "Metadata" in keys and xref != cat:
            doc.xref_set_key(xref, "Metadata", "null")
            counts["meta"] += 1
        if "XFA" in keys:
            doc.xref_set_key(xref, "XFA", "null")
            counts["xfa"] += 1
    if doc.xref_get_key(cat, "AcroForm/XFA")[0] != "null":  # 辞書がカタログの中に直接書かれている場合
        doc.xref_set_key(cat, "AcroForm/XFA", "null")
        counts["xfa"] += 1
    if counts["thumb"]:
        _warn(f"ページの縮小画像（{counts['thumb']}ページ分）を取り除きました"
              "（マスク前のページの絵がそのまま写っているため。ビューアが作り直すので見た目は変わりません）")
    if counts["piece"]:
        _warn(f"アプリの非公開データ（Illustrator 等が編集用に持つ元の図。{counts['piece']}件）を取り除きました"
              "（中を検査・マスクしきれないため。そのアプリで開くと、元の編集状態ではなくPDFとして開きます）")
    if counts["meta"]:
        _warn(f"ページ・画像ごとの埋め込み情報（XMP。{counts['meta']}件）を取り除きました"
              "（作成者・元のファイル名などが入るため。見た目は変わりません）")
    if counts["xfa"]:
        _warn("XFAフォーム（フォームの中身をXMLで持つもの）を取り除きました"
              "（中を検査・マスクしきれないため。通常のフォームとして表示されます）")
    return sum(counts.values()) + len(custom_keys)


_PDF_ESCAPES = {b"n": b"\n", b"r": b"\r", b"t": b"\t", b"b": b"\b", b"f": b"\f",
                b"(": b"(", b")": b")", b"\\": b"\\"}


def _pdf_string_spans(src: str):
    """PDFオブジェクトの記述から文字列（(…) と <…>）の (開始, 終了, 中身の文字) を列挙する"""
    i, n = 0, len(src)
    while i < n:
        ch = src[i]
        if ch == "%":  # コメント
            while i < n and src[i] not in "\r\n":
                i += 1
            continue
        if ch == "(":
            start, depth, buf = i, 1, bytearray()
            i += 1
            while i < n and depth:
                c = src[i]
                if c == "\\" and i + 1 < n:
                    nxt = src[i + 1]
                    if nxt in "01234567":
                        j = i + 1
                        while j < n and j < i + 4 and src[j] in "01234567":
                            j += 1
                        buf.append(int(src[i + 1:j], 8) & 0xFF)
                        i = j
                        continue
                    if nxt in "\r\n":  # 行の継続
                        i += 2
                        if nxt == "\r" and i < n and src[i] == "\n":
                            i += 1
                        continue
                    buf += _PDF_ESCAPES.get(nxt.encode("latin-1", "replace"), nxt.encode("latin-1", "replace"))
                    i += 2
                    continue
                if c == "(":
                    depth += 1
                elif c == ")":
                    depth -= 1
                    if depth == 0:
                        i += 1
                        break
                buf += c.encode("latin-1", "replace") if ord(c) < 256 else c.encode("utf-8")
                i += 1
            yield start, i, _pdf_bytes_text(bytes(buf))
            continue
        if ch == "<" and i + 1 < n and src[i + 1] == "<":
            i += 2
            continue
        if ch == "<":
            j = src.find(">", i)
            if j < 0:
                return
            hexs = re.sub(r"\s", "", src[i + 1:j])
            if len(hexs) % 2:
                hexs += "0"
            try:
                yield i, j + 1, _pdf_bytes_text(bytes.fromhex(hexs))
            except ValueError:
                pass
            i = j + 1
            continue
        i += 1


_JA_CHARS = re.compile(r"[\u3040-\u30ff\u3400-\u9fff\uff66-\uff9f]")


def _pdf_bytes_text(b: bytes) -> str:
    if b[:2] == b"\xfe\xff":
        return b[2:].decode("utf-16-be", "replace")
    if b[:3] == b"\xef\xbb\xbf":
        return b[3:].decode("utf-8", "replace")
    if any(c >= 0x80 for c in b):
        # 規格外だが、古い日本のソフトはしおり・入力欄の値等を Shift_JIS（や UTF-8）のまま書く。
        # 規格どおり（PDFDocEncoding）に読むと化けてマスクの値と一致しないので、日本語として読めればそれで読む
        for enc in ("utf-8", "cp932", "euc_jp"):
            try:
                t = b.decode(enc)
            except UnicodeDecodeError:
                continue
            if _JA_CHARS.search(t):
                return t
    return b.decode("latin-1")


def _pdf_raw_key_string(doc, xref: int, key: str) -> str | None:
    """辞書のキーの文字列の値を、元のバイト列から読み直す（PyMuPDF は規格どおりに読んだ文字しか返さない）"""
    try:
        src = doc.xref_object(xref, compressed=False)
    except Exception:  # noqa: BLE001
        return None
    m = re.search(r"/" + re.escape(key) + r"(?![\w#.])\s*(?=[(<](?!<))", src)
    if not m:
        return None
    for _, _, text in _pdf_string_spans(src[m.end():]):
        return text
    return None


def _iter_pdf_object_strings(doc):
    """全オブジェクトの辞書に入っている文字列を (xref, キー, 値の記述, [(開始,終了,文字)]) で列挙する。

    レイヤー名・ページ番号の表示名・名前付きの飛び先・フォーム欄の名前と説明・
    JavaScript・未知の拡張等。個別に扱う場所（しおり・注釈・フォームの値）以外にも
    文字は入るので、最後にここで全部を洗う（OfficeのXML全パートの掃除と同じ考え方）。
    ページの中身（描画の命令）はここでは扱わない（黒塗りで消す）。
    """
    for xref in range(1, doc.xref_length()):
        try:
            keys = doc.xref_get_keys(xref)
        except Exception:  # noqa: BLE001
            continue
        for key in keys:
            try:
                kind, val = doc.xref_get_key(xref, key)
            except Exception:  # noqa: BLE001
                continue
            if kind in ("null", "xref", "name", "int", "float", "bool") or not val:
                continue
            if kind != "string" and "(" not in val and "<" not in val:
                continue
            # 文字列そのものの値は読み解いた文字で返ってくる。辞書・配列は記述のまま
            if kind == "string" and not val.isascii():
                raw = _pdf_raw_key_string(doc, xref, key)
                if raw and raw != val and _JA_CHARS.search(raw):
                    val = raw  # Shift_JIS 等のまま書かれた文字列
            spans = [(0, len(val), val)] if kind == "string" else list(_pdf_string_spans(val))
            if spans:
                yield xref, key, kind, val, spans


def _pdf_object_texts(doc):
    for _, key, _, _, spans in _iter_pdf_object_strings(doc):
        for _, _, text in spans:
            if text.strip():
                yield key, text


_PDF_MC_KEY = re.compile(r"/(ActualText|Alt|E)(?![\w#.])\s*(?=[(<])")
_PDF_MC_QUICK = re.compile(rb"/(?:ActualText|Alt|E)\b")


def _pdf_drawing_stream_xrefs(doc) -> list[int]:
    """ページの描画の命令のストリーム（ページの中身・Form XObject）"""
    xrefs = set()
    for page in doc:
        try:
            xrefs.update(page.get_contents())
        except Exception:  # noqa: BLE001
            pass
    for xref in range(1, doc.xref_length()):
        try:
            if doc.xref_is_stream(xref) and doc.xref_get_key(xref, "Subtype")[1] == "/Form":
                xrefs.add(xref)
        except Exception:  # noqa: BLE001
            continue
    return sorted(xrefs)


def _iter_pdf_marked_content(doc):
    """描画の命令の中の文字列（読み上げ・コピー用の /ActualText、代替テキスト /Alt、略語の展開 /E）を
    (xref, ストリームの文字, [(開始, 終了, キー, 中身の文字)]) で列挙する。黒塗りは字形だけを消すので
    これらは残り、全オブジェクトの文字列の掃除にもかからない（ストリームの中にあるため）"""
    for xref in _pdf_drawing_stream_xrefs(doc):
        try:
            data = doc.xref_stream(xref)
        except Exception:  # noqa: BLE001
            continue
        if not data or not _PDF_MC_QUICK.search(data):
            continue
        src = data.decode("latin-1")
        found = []
        for m in _PDF_MC_KEY.finditer(src):
            span = next(_pdf_string_spans(src[m.end():]), None)
            if span and span[0] == 0:
                found.append((m.end(), m.end() + span[1], m.group(1), span[2]))
        if found:
            yield xref, src, found


def _mask_pdf_marked_content(doc, rules: list[MaskRule]) -> int:
    import fitz
    total = 0
    for xref, src, found in list(_iter_pdf_marked_content(doc)):
        out, last, count = [], 0, 0
        for a, b, _, text in found:
            new, n = apply_rules(text, rules)
            if n:
                out += [src[last:a], fitz.get_pdf_str(new)]
                last = b
                count += n
        if count:
            out.append(src[last:])
            doc.update_stream(xref, "".join(out).encode("latin-1"))
            total += count
    return total


_PDF_AA_EVENTS = ("O", "C", "K", "F", "V", "Fo", "Bl", "PO", "PC", "PV", "PI", "E", "X", "D", "U",
                  "WC", "WS", "DS", "WP", "DP")


def _remove_pdf_javascript(doc) -> int:
    """JavaScript（開いたとき・欄の計算・ボタン等）を取り除く。中で文字を組み立てられるので
    検査しきれず、値を隠しても表示のときに作り直されることがあるため"""
    removed = 0
    cat = doc.pdf_catalog()
    kind, names = doc.xref_get_key(cat, "Names")
    if kind != "null":
        m = re.match(r"(\d+) 0 R", names or "")
        nx = int(m.group(1)) if m else None
        if nx and doc.xref_get_key(nx, "JavaScript")[0] != "null":
            doc.xref_set_key(nx, "JavaScript", "null")
            removed += 1
        elif not nx and "/JavaScript" in (names or ""):
            doc.xref_set_key(cat, "Names/JavaScript", "null")
            removed += 1
    for xref in range(1, doc.xref_length()):
        try:
            keys = doc.xref_get_keys(xref)
        except Exception:  # noqa: BLE001
            continue
        if "S" in keys and doc.xref_get_key(xref, "S") == ("name", "/JavaScript"):
            # 動作そのものを「何もしない」にする（参照している側を壊さない）
            doc.xref_set_key(xref, "JS", "null")
            doc.xref_set_key(xref, "S", "/Named")
            doc.xref_set_key(xref, "N", "/NoOp")
            removed += 1
        # 辞書の中にじかに書いた動作（/OpenAction <</S /JavaScript /JS 7 0 R>>・注釈の /A・/AA の各場面）。
        # 別のオブジェクトにした動作しか見ていなかったため、中の文字ごと残っていた（129周目）
        # 別のオブジェクトを指しているもの（7 0 R）は、そのオブジェクトを上で扱う
        paths = [k for k in ("OpenAction", "A", "Next") if k in keys and doc.xref_get_key(xref, k)[0] == "dict"]
        if "AA" in keys and doc.xref_get_key(xref, "AA")[0] == "dict":
            paths += [f"AA/{k}" for k in _PDF_AA_EVENTS if doc.xref_get_key(xref, f"AA/{k}")[0] == "dict"]
        for path in paths:
            if doc.xref_get_key(xref, f"{path}/S") == ("name", "/JavaScript"):
                doc.xref_set_key(xref, f"{path}/JS", "null")
                doc.xref_set_key(xref, f"{path}/S", "/Named")
                doc.xref_set_key(xref, f"{path}/N", "/NoOp")
                removed += 1
    if removed:
        _warn(f"JavaScript（{removed}件）を取り除きました（中の文字を検査・マスクしきれないため。"
              "開いたときの動作・入力欄の自動計算などは動かなくなります）")
    return removed


_PDF_PATHS_STRIPPED = [0]  # 文書情報・XMP・その他の文字列から取り除いたフォルダーの場所の数（警告用）


def _strip_pdf_string_dirs(text: str) -> tuple[str, int]:
    """文字列の中の手元・共有フォルダーの場所（C:\\Users\\<ユーザー名>\\…、\\\\サーバー\\…、file:///…）を
    取り除き、ファイル名だけ残す（文書情報のタイトルに文書の場所を入れるソフト・別ファイルを開く動作 等）"""
    new = _WIN_DIRS.sub("", text)
    return new, int(new != text)


def _sweep_pdf_strings(doc, rules: list[MaskRule]) -> int:
    """全オブジェクトの文字列にルールを適用する（最後の掃除）"""
    import fitz
    total = 0
    for xref, key, kind, val, spans in list(_iter_pdf_object_strings(doc)):
        if kind == "string":
            new, n = apply_rules_encoded(spans[0][2], rules)  # エンコードして書いた値（リンク先の %XX 等）も
            n2 = 0
            new, n3 = _strip_pdf_string_dirs(new)
            _PDF_PATHS_STRIPPED[0] += n3
            n += n2
            if n or n3:
                doc.xref_set_key(xref, key, fitz.get_pdf_str(new))
                total += n
            continue
        out, last, count = [], 0, 0
        for a, b, text in spans:
            new, n = apply_rules_encoded(text, rules)
            n2 = 0
            new, n3 = _strip_pdf_string_dirs(new)
            _PDF_PATHS_STRIPPED[0] += n3
            n += n2 + n3
            if n:
                out += [val[last:a], fitz.get_pdf_str(new)]
                last = b
                count += n
        if count:
            out.append(val[last:])
            doc.xref_set_key(xref, key, "".join(out))
            total += count
    return total


_PDF_NAME_DELIM = frozenset(b" \t\r\n\f\x00/[]()<>{}%")


def _pdf_name_tokens(data: bytes):
    """PDF の記述から名前（/名前）を (開始, 終了, # を含む生の名前) で列挙する（文字列の中は飛ばす）"""
    i, n = 0, len(data)
    while i < n:
        c = data[i]
        if c == 0x28:  # ( 文字列 )
            depth, i = 1, i + 1
            while i < n and depth:
                ch = data[i]
                if ch == 0x5C:
                    i += 2
                    continue
                depth += (ch == 0x28) - (ch == 0x29)
                i += 1
        elif c == 0x3C:  # <16進の文字列> か <<辞書
            if i + 1 < n and data[i + 1] == 0x3C:
                i += 2
            else:
                j = data.find(b">", i)
                i = n if j < 0 else j + 1
        elif c == 0x25:  # % 注釈（描画の命令の中）
            j = data.find(b"\n", i)
            i = n if j < 0 else j + 1
        elif c == 0x2F:
            j = i + 1
            while j < n and data[j] not in _PDF_NAME_DELIM:
                j += 1
            yield i, j, data[i + 1:j]
            i = j
        else:
            i += 1


def _pdf_name_text(raw: bytes) -> str:
    """# の付いた名前を文字に戻す（UTF-8、だめなら Shift_JIS）"""
    b = re.sub(rb"#([0-9A-Fa-f]{2})", lambda m: bytes([int(m.group(1), 16)]), raw)
    for enc in ("utf-8", "cp932"):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            pass
    return b.decode("latin-1")


def _pdf_name_bytes(text: str) -> bytes:
    out = []
    for ch in text:
        if ch.isascii() and (ch.isalnum() or ch in "-_.+*"):
            out.append(ch)
        else:
            out.append("".join("#%02X" % b for b in ch.encode("utf-8")))
    return "".join(out).encode("ascii")


def _pdf_name_used_anywhere(doc, name: bytes) -> bool:
    pat = re.compile(rb"/" + re.escape(name) + rb"(?![^\s/\[\]()<>{}%])")
    for xref in range(1, doc.xref_length()):
        try:
            if pat.search((doc.xref_object(xref, compressed=False) or "").encode("latin-1", "ignore")):
                return True
            if doc.xref_is_stream(xref) and pat.search(doc.xref_stream(xref) or b""):
                return True
        except Exception:  # noqa: BLE001
            continue
    return False


def _mask_pdf_names(doc, rules: list[MaskRule]) -> int:
    """名前（/名前）に入った値を付け替える。

    名前は文字列とは別の種類の値で、名前付きのリンク先（Word のしおり名等）の見出し・リソースの呼び名・
    描画の命令のタグ名・構造の種類などに使われ、文字列の掃除にかからない。同じ名前はファイルの中の
    どこでも同じ新しい名前にする（名前で参照し合っているため。名前に使えない《》は除く）。
    書式のパターン（電話番号の形等）は使わない。/F1・/Type のような決まった名前に当たると壊れるため、
    入力した値・選んだ候補（値そのもの）だけで照らす。
    """
    rules = [r for r in rules if r.literal]
    if not rules:
        return 0
    xrefs = []
    for xref in range(1, doc.xref_length()):
        try:
            src = doc.xref_object(xref, compressed=False)
        except Exception:  # noqa: BLE001
            continue
        if src and "/" in src:
            xrefs.append((xref, src))
    streams = _pdf_drawing_stream_xrefs(doc)
    stream_data = {}
    for xref in streams:
        try:
            stream_data[xref] = doc.xref_stream(xref) or b""
        except Exception:  # noqa: BLE001
            pass
    def maybe(data: bytes) -> bool:
        # 名前を1つずつ読むのは遅いので、値が入りうるもの（# で書いた日本語か、値そのもの）だけ読む
        return b"#" in data or any(r.pattern.search(data.decode("latin-1")) for r in rules)

    xrefs = [(x, src) for x, src in xrefs if maybe(src.encode("latin-1", "ignore"))]
    stream_data = {x: d for x, d in stream_data.items() if maybe(d)}
    existing, mapping, total = set(), {}, 0
    sources = [src.encode("latin-1", "ignore") for _, src in xrefs] + list(stream_data.values())
    for data in sources:
        for _, _, raw in _pdf_name_tokens(data):
            existing.add(raw)
    for raw in sorted(existing):
        if not raw:
            continue
        text = _pdf_name_text(raw)
        new, n = apply_rules(text, rules)
        if not n:
            continue
        cleaned = re.sub(r"[《》\s]+", "", new).strip() or "Masked"
        cand = _pdf_name_bytes(cleaned)
        base, k = cand, 2
        # 読まなかったところにある名前とも重ならないようにする（名前は参照し合うため）
        while cand in existing or cand in mapping.values() or _pdf_name_used_anywhere(doc, cand):
            cand = base + b"_%d" % k
            k += 1
        mapping[raw] = cand
        total += n
    if not mapping:
        return 0

    def rename(data: bytes) -> bytes:
        out, last = [], 0
        for a, b, raw in _pdf_name_tokens(data):
            if raw in mapping:
                out += [data[last:a], b"/", mapping[raw]]
                last = b
        if not out:
            return data
        out.append(data[last:])
        return b"".join(out)

    for xref, src in xrefs:
        data = src.encode("latin-1", "ignore")
        new = rename(data)
        if new != data:
            try:
                doc.update_object(xref, new.decode("latin-1"))
            except Exception:  # noqa: BLE001
                pass
    for xref, data in stream_data.items():
        new = rename(data)
        if new != data:
            try:
                doc.update_stream(xref, new)
            except Exception:  # noqa: BLE001
                pass
    return total


def _iter_pdf_name_texts(doc, maybe=lambda data: True):
    """名前（/名前）を文字に戻して (xref, 文字) で列挙する（マスク後検査用）。
    maybe: 値が入りうるか素早く見る関数（名前を1つずつ読むのは遅いので、それ以外は読まない）"""
    for xref in range(1, doc.xref_length()):
        chunks = []
        try:
            data = (doc.xref_object(xref, compressed=False) or "").encode("latin-1", "ignore")
            if maybe(data):
                chunks.append(data)
        except Exception:  # noqa: BLE001
            pass
        for data in chunks:
            names = [_pdf_name_text(raw) for _, _, raw in _pdf_name_tokens(data) if raw]
            if names:
                yield xref, " ".join(names)
    for xref in _pdf_drawing_stream_xrefs(doc):
        try:
            data = doc.xref_stream(xref) or b""
        except Exception:  # noqa: BLE001
            continue
        if not maybe(data):
            continue
        names = [_pdf_name_text(raw) for _, _, raw in _pdf_name_tokens(data) if raw]
        if names:
            yield xref, " ".join(names)


_PDF_WIDE = (-14400, -14400, 14400, 14400)  # PDFで扱える最大の用紙


def _pdf_outside_view(doc, page):
    """ページの表示範囲（切り抜き範囲 CropBox と用紙 MediaBox の重なり）の外にある文字を
    探すため、用紙を最大に広げる。戻り値: (元に戻す関数, 広げた座標での表示範囲)。
    広げられなければ (None, None)"""
    import fitz
    keys = {k: doc.xref_get_key(page.xref, k) for k in ("MediaBox", "CropBox", "Rotate")}
    try:
        rot = page.rotation
        if rot:
            page.set_rotation(0)
        to_pdf = ~page.transformation_matrix
        # 表示範囲をPDFの座標で。page.rect は切り抜き範囲（用紙からはみ出す分は MuPDF が除いてある）で、
        # transformation_matrix はこの page.rect の座標と PDF の座標を対応させる。
        # 以前は page.cropbox（用紙の左上が原点の別の座標）との重なりを取っていて、切り抜きの原点が (0,0) でない
        # PDF（トリミングした PDF・原点のずれた用紙）で、見えている文字まで「表示範囲の外」として取り除いていた
        view_pdf = fitz.Rect(page.rect) * to_pdf
        page.set_mediabox(fitz.Rect(*_PDF_WIDE))
        view = (view_pdf * page.transformation_matrix).normalize()
    except Exception:  # noqa: BLE001
        _restore_pdf_page_keys(doc, page, keys)
        return None, None
    return (lambda: _restore_pdf_page_keys(doc, page, keys)), view


def _restore_pdf_page_keys(doc, page, keys):
    for k, (kind, val) in keys.items():
        doc.xref_set_key(page.xref, k, val if kind != "null" else "null")


def _pdf_text_outside_view(doc, page) -> str:
    """表示範囲の外にある文字（ビューアには出ないがファイルに残り、取り出せる）"""
    restore, view = _pdf_outside_view(doc, page)
    if restore is None:
        return ""
    import fitz  # noqa: F401
    try:
        out = []
        for b in page.get_text("dict")["blocks"]:
            for line in b.get("lines", []):
                for span in line["spans"]:
                    if span["text"].strip() and not view.contains(_bbox_center(span["bbox"])):
                        out.append(span["text"])
        return "\n".join(out)
    finally:
        restore()


def _bbox_center(bbox):
    import fitz
    x0, y0, x1, y1 = bbox
    return fitz.Point((x0 + x1) / 2, (y0 + y1) / 2)


def _is_grid_like(d) -> bool:
    """四角と縦横の線だけの図形（背景・表の枠・罫線）。塗る範囲にかかっても、その部分は中身を持たない"""
    for it in d.get("items") or []:
        if it[0] in ("re", "qu"):
            continue
        if it[0] == "l" and (abs(it[1][0] - it[2][0]) < 0.01 or abs(it[1][1] - it[2][1]) < 0.01):
            continue
        return False
    return True


def _remove_paths_under_redactions(page) -> tuple[int, int]:
    """これから塗る範囲（redact 注釈）の中の線を、黒塗りの前に取り除く。

    MuPDF は範囲に覆われた図形を部分（サブパス）ごとに消すが、線は太さの約10倍の余白を含めて
    「覆われたか」を判定するので、範囲に入った細い線（線で描いた文字・線のロゴ・署名）が黒い四角の
    下に残って取り出せた。範囲を線の余白ぶん広げ、文字を残す指定で線だけを先に消す（範囲のすぐ外
    （余白の中）の小さな線も消えることがある）。範囲から大きくはみ出す線（四角・縦横の線だけのものを
    除く）は、範囲の中の部分も残るので数を返して知らせる。
    戻り値: (古い PyMuPDF のため消せなかった数, はみ出して残した数)。
    塗る範囲の注釈はいったん外し、線を消してから同じ範囲で付け直す"""
    import fitz
    rects = [a.rect for a in page.annots(types=[fitz.PDF_ANNOT_REDACT]) or []]
    if not rects:
        return 0, 0
    # 図形の一覧には注釈の見た目（塗る範囲の枠も）が入るので、塗る範囲の注釈を外してから読む
    for a in list(page.annots(types=[fitz.PDF_ANNOT_REDACT]) or []):
        page.delete_annot(a)
    try:
        return _remove_strokes_in(page, rects)
    finally:
        for r in rects:
            page.add_redact_annot(r, fill=(0, 0, 0))


def _remove_strokes_in(page, rects) -> tuple[int, int]:
    import fitz
    widths = {}  # 範囲の番号 → かかる線の最大の太さ
    large = 0
    for d in page.get_cdrawings():
        if "s" not in (d.get("type") or ""):
            continue
        r = fitz.Rect(d["rect"])
        probe = r + (-0.5, -0.5, 0.5, 0.5)
        w = d.get("width") or 1.0
        margin = max(10 * w, 8.0) + 2.0
        hit = [k for k, R in enumerate(rects) if probe.intersects(R)]
        for k in hit:
            widths[k] = max(widths.get(k, 0.0), w)
        if hit and not any((rects[k] + (-margin, -margin, margin, margin)).contains(r) for k in hit) \
                and not _is_grid_like(d):
            large += 1
    if not widths:
        return 0, large
    if not hasattr(fitz, "PDF_REDACT_TEXT_NONE"):
        return len(widths), large  # 文字を残して線だけ消す指定ができない（古い PyMuPDF）
    for k, w in widths.items():
        m = min(max(10 * w, 8.0) + 2.0, 30.0)
        page.add_redact_annot(rects[k] + (-m, -m, m, m), fill=False)
    left = 0
    try:
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE,
                              graphics=fitz.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED,
                              text=fitz.PDF_REDACT_TEXT_NONE)
    except (TypeError, AttributeError):
        for a in list(page.annots(types=[fitz.PDF_ANNOT_REDACT]) or []):
            page.delete_annot(a)
        left = len(widths)
    return left, large


_STROKE_SHORT = 6.0     # 線で描いた文字の1画の長さの目安（ポイント）
_STROKE_MIN_COUNT = 300  # これより多く短い線・曲線があれば、線で描いた文字がありそうとみなす


def _pdf_has_stroked_text(page) -> bool:
    """線で描いた文字（CAD の SHX 文字・アウトライン化した文字）がありそうか。
    文字の1画にあたる短い線・曲線が多数あるかで見る（点線を1本ずつ描いた図面でも出ることがある）"""
    try:
        drawings = page.get_cdrawings()
    except Exception:  # noqa: BLE001
        return False
    count = 0
    for d in drawings:
        for it in d.get("items", []):
            if it[0] in ("l", "c"):
                a, b = it[1], it[-1]
                short = abs(a[0] - b[0]) + abs(a[1] - b[1]) < _STROKE_SHORT
            elif it[0] in ("qu", "re"):  # 小さな四角（線をまとめて四角として返すことがある）
                pts = it[1] if it[0] == "qu" else ((it[1][0], it[1][1]), (it[1][2], it[1][3]))
                xs, ys = [q[0] for q in pts], [q[1] for q in pts]
                short = (max(xs) - min(xs)) + (max(ys) - min(ys)) < 2 * _STROKE_SHORT
            else:
                continue
            if short:
                count += 1
                if count >= _STROKE_MIN_COUNT:
                    return True
    return False


def _remove_annots_over_redactions(page) -> int:
    """黒塗り（redact 注釈）の範囲に重なる注釈・入力欄を取り除く。取り除いた数を返す"""
    import fitz
    try:
        rects = [a.rect for a in page.annots(types=[fitz.PDF_ANNOT_REDACT])]
    except Exception:  # noqa: BLE001
        return 0
    if not rects:
        return 0
    removed = 0
    for annot in list(page.annots() or []):
        if annot.type[0] in (fitz.PDF_ANNOT_REDACT, fitz.PDF_ANNOT_LINK, fitz.PDF_ANNOT_POPUP):
            continue
        if any(annot.rect.intersects(r) for r in rects):
            try:
                page.delete_annot(annot)
                removed += 1
            except Exception:  # noqa: BLE001
                pass
    for widget in list(page.widgets() or []):
        if any(widget.rect.intersects(r) for r in rects):
            try:
                page.delete_widget(widget)
                removed += 1
            except Exception:  # noqa: BLE001
                pass
    return removed


def _pdf_picture_annot_pages(doc) -> list[int]:
    """中身が文字ではない注釈（手書き・スタンプ）が残っているページ（1始まり）"""
    import fitz
    pages = []
    for page in doc:
        try:
            if any(a.type[0] in (fitz.PDF_ANNOT_INK, fitz.PDF_ANNOT_STAMP) for a in page.annots() or []):
                pages.append(page.number + 1)
        except Exception:  # noqa: BLE001
            continue
    return pages


def _remove_pdf_text_outside_view(doc, page) -> int:
    """表示範囲の外にある文字を、値かどうかに関係なく取り除く（画面に出ないので見た目は変わらない）。
    取り除いた文字のかたまり（span）の数を返す"""
    import fitz
    restore, view = _pdf_outside_view(doc, page)
    if restore is None:
        return 0
    try:
        count = 0
        for b in page.get_text("dict")["blocks"]:
            for line in b.get("lines", []):
                for span in line["spans"]:
                    if span["text"].strip() and not view.contains(_bbox_center(span["bbox"])):
                        count += 1
        if count:
            wide = fitz.Rect(page.rect)
            for band in (fitz.Rect(wide.x0, wide.y0, wide.x1, view.y0),
                         fitz.Rect(wide.x0, view.y1, wide.x1, wide.y1),
                         fitz.Rect(wide.x0, view.y0, view.x0, view.y1),
                         fitz.Rect(view.x1, view.y0, wide.x1, view.y1)):
                if not band.is_empty:
                    page.add_redact_annot(band)
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE,
                                  graphics=fitz.PDF_REDACT_LINE_ART_NONE)
        return count
    finally:
        restore()


_PDF_SHX_REDACTED = [0]


def _mask_pdf_annots(doc, page, rules: list[MaskRule]) -> int:
    """注釈（付箋・テキストボックス等の本文・作成者名・件名）にルールを適用する。

    ページの黒塗りより先に呼ぶこと。テキストボックス注釈の文字はページの文字として
    検索にかかり、黒塗りの範囲に重なった注釈はMuPDFが丸ごと削除してしまうため、
    先に注釈側の値を消しておく。
    """
    total = 0
    for annot in page.annots() or []:
        info = annot.info or {}
        updates = {}
        # AutoCAD が PDF に書き出す「SHX 文字」は、線で描いた文字の上に、同じ文字を本文に持つ
        # 見えない注釈（件名 AutoCAD SHX Text）を重ねる。本文に値があれば、下の線も値なので範囲ごと塗る
        if "SHX" in (info.get("subject") or "") + (info.get("title") or ""):
            body = info.get("content") or ""
            if body and apply_rules(body, rules)[1]:
                page.add_redact_annot(annot.rect, fill=(0, 0, 0))
                _PDF_SHX_REDACTED[0] += 1
        for field in _PDF_ANNOT_FIELDS:
            val = info.get(field)
            if isinstance(val, str) and val:
                new_val, n = apply_rules_encoded(val, rules)
                if n:
                    updates[field] = new_val
                    total += n
        # リッチテキスト版の本文(RC)。本文と同じ内容を書式付きで持つため、
        # 一致した場合は捨てて、マスク後の本文から表示を作り直させる
        kind, rc = doc.xref_get_key(annot.xref, "RC")
        rc_hit = kind == "string" and apply_rules(rc, rules)[1] > 0
        if rc_hit:
            doc.xref_set_key(annot.xref, "RC", "null")
            total += 1
        if updates:
            annot.set_info(**updates)
        if updates or rc_hit:
            # テキストボックス等は見た目(外観ストリーム)に文字を持つので作り直す
            try:
                annot.update()
            except Exception as e:
                _warn(f"注釈の表示を更新できませんでした (p.{page.number + 1}): {e}")
    # 見た目（外観ストリーム）だけに文字を持つ注釈（スタンプ・作り直せない注釈等）。
    # 本文欄が空でも絵の中に値が描かれていることがある。作り直しても残るものは注釈ごと取り除く
    import fitz
    dropped = 0
    for annot in list(page.annots() or []):
        if annot.type[0] in (fitz.PDF_ANNOT_WIDGET, fitz.PDF_ANNOT_LINK, fitz.PDF_ANNOT_REDACT):
            continue
        try:
            shown = annot.get_text()
        except Exception:  # noqa: BLE001
            continue
        if not shown or not apply_rules(shown, rules)[1]:
            continue
        try:
            annot.update()
            shown = annot.get_text()
        except Exception:  # noqa: BLE001
            pass
        if shown and apply_rules(shown, rules)[1]:
            page.delete_annot(annot)
            dropped += 1
            total += 1
    if dropped:
        _warn(f"見た目にマスク対象の値が描かれた注釈（スタンプ等 {dropped}件、p.{page.number + 1}）を"
              "取り除きました（見た目だけを書き換えられないため）")
    return total


def _mask_pdf_widgets_and_links(page, rules: list[MaskRule]) -> int:
    """フォームの入力値・項目名と、リンク先(URI)にルールを適用する（黒塗りより先に呼ぶ）"""
    total = 0
    for widget in page.widgets() or []:
        changed = False
        for attr in ("field_value", "field_label", "field_name"):
            val = getattr(widget, attr, None)
            if isinstance(val, str) and val:
                new_val, n = apply_rules_encoded(val, rules)
                if n:
                    setattr(widget, attr, new_val)
                    total += n
                    changed = True
        if changed:
            try:
                widget.update()
            except Exception as e:
                _warn(f"フォーム項目の表示を更新できませんでした (p.{page.number + 1}): {e}")
    import fitz
    local = 0
    for link in page.get_links():
        changed = False
        # 別ファイルを開く・別PDFへ・file: のリンクは手元のフォルダーのパスを持つ
        # （Windowsのユーザー名・客先フォルダー）。ファイル名だけを残す（Officeと同じ扱い）
        f = link.get("file")
        if link.get("kind") in (fitz.LINK_LAUNCH, fitz.LINK_GOTOR) and isinstance(f, str) and f:
            base = _local_target_basename(f.replace("%3A", ":"))
            if base is not None and base != f:
                link["file"] = base
                local += 1
                changed = True
        uri = link.get("uri")
        if isinstance(uri, str) and uri:
            base = _local_target_basename(uri) if uri.lower().startswith("file:") else None
            new_uri, n = (base, 1) if base is not None else apply_rules(uri, rules)
            if base is not None:
                local += 1
            if n:
                link["uri"] = new_uri
                changed = True
                total += n if base is None else 0
        if changed:
            page.update_link(link)
    if local:
        _warn(f"別ファイルへのリンク先のフォルダー（{local}件、p.{page.number + 1}）を取り除きました"
              "（Windowsのユーザー名やフォルダー名が入るため。リンク先はファイル名だけ残します）")
    return total


def _remove_pdf_attachments(doc) -> int:
    """添付ファイルを取り除く。中身は任意の形式で検査もマスクもできないため、
    残すと未マスクの資料がそのまま渡ってしまう（取り除いたことは警告で知らせる）"""
    import fitz
    removed = 0
    for name in list(doc.embfile_names()):
        doc.embfile_del(name)
        removed += 1
    for page in doc:
        for annot in list(page.annots(types=[fitz.PDF_ANNOT_FILE_ATTACHMENT]) or []):
            page.delete_annot(annot)
            removed += 1
    # 添付の一覧・添付の注釈の外から指したファイルの中身（PDF/A-3・電子帳票の関連ファイル /AF、
    # 別の文書を開く動作 /GoToE の中にじかに書いたもの 等。130周目: 中身がそのまま残っていた）
    # 上で消した添付の中身は、どこからも指されない残りかすとして保存のときに落ちる。数えないよう、
    # どこかから指されているもの（とカタログ・ページ）が指すものだけを数える
    sources = {}
    for xref in range(1, doc.xref_length()):
        try:
            sources[xref] = doc.xref_object(xref, compressed=True)
        except Exception:  # noqa: BLE001
            continue
    live, todo = set(), [doc.pdf_catalog()]
    while todo:  # カタログからたどれるもの
        x = todo.pop()
        if x in live or x not in sources:
            continue
        live.add(x)
        todo += [int(r) for r in re.findall(r"(\d+) 0 R", sources[x])]
    referenced = live
    contents: dict[int, bool] = {}
    for xref, src in sources.items():
        try:
            if doc.xref_is_stream(xref) and doc.xref_get_key(xref, "Type") == ("name", "/EmbeddedFile"):
                contents.setdefault(xref, xref in referenced)
        except Exception:  # noqa: BLE001
            continue
        if "/EF" in src:
            for m in re.finditer(r"/EF\s*<<(.*?)>>", src, re.S):
                for r in re.findall(r"(\d+) 0 R", m.group(1)):
                    contents[int(r)] = contents.get(int(r), False) or xref in live
    for xref, counted in sorted(contents.items()):
        try:
            if doc.xref_is_stream(xref) and doc.xref_stream_raw(xref):
                doc.update_stream(xref, b"")
                removed += int(counted)
        except Exception:  # noqa: BLE001
            continue
    if removed:
        _warn(f"添付ファイル {removed} 件を取り除きました（中身をマスクできないため）。"
              "必要なら元の添付ファイルを別途マスクしてください")
    return removed


_PDF_MEDIA_ANNOTS = {"Sound": "音声", "Movie": "動画", "Screen": "動画・音声", "RichMedia": "動画・音声・Flash",
                     "3D": "3Dモデル"}


def _pdf_annot_xrefs(doc, page) -> list[int]:
    import re as _re
    kind, val = doc.xref_get_key(page.xref, "Annots")
    if kind == "xref":
        val = doc.xref_object(int(val.split()[0]), compressed=True)
    elif kind != "array":
        return []
    return [int(r) for r in _re.findall(r"(\d+) 0 R", val)]


def _drop_pdf_widgets_with_masked_appearance(doc, rules: list[MaskRule]) -> int:
    """見た目（外観ストリーム）に値が描かれたまま残った入力欄を取り除く（114周目）。入力値は書き換えて見た目を
    作り直しているが、作り直せない欄（種類の分からない欄・見た目だけの欄）は絵の中に値が残っていた"""
    import fitz
    pages = [no for no, text in _pdf_appearance_texts(doc) if apply_rules(text, rules)[1]]
    if not pages:
        return 0
    dropped = 0
    data = doc.tobytes()
    for no in pages:
        page = doc[no - 1]
        refs = _pdf_annot_xrefs(doc, page)
        bad = []
        for r in refs:
            if doc.xref_get_key(r, "Subtype")[1] != "/Widget":
                continue
            copy = fitz.open(stream=data, filetype="pdf")
            cp = copy[no - 1]
            for other in _pdf_annot_xrefs(copy, cp):
                if other != r:
                    copy.xref_set_key(other, "AP", "null")
            before = cp.get_text()
            try:
                copy.bake(annots=True, widgets=True)
                shown = copy[no - 1].get_text()
            except Exception:  # noqa: BLE001
                shown = ""
            copy.close()
            if shown != before and apply_rules(shown, rules)[1]:
                bad.append(r)
        if bad:
            keep = [f"{r} 0 R" for r in refs if r not in bad]
            kind, val = doc.xref_get_key(page.xref, "Annots")
            new = "[" + " ".join(keep) + "]"
            if kind == "xref":
                doc.update_object(int(val.split()[0]), new)
            else:
                doc.xref_set_key(page.xref, "Annots", new)
            for r in bad:
                doc.update_object(r, "null")
            dropped += len(bad)
    if dropped:
        _warn(f"見た目にマスク対象の値が描かれた入力欄（{dropped}件、ページ {_page_list(pages)}）を取り除きました"
              "（見た目を作り直せないため）。マスクではなく欠落です")
    return dropped


def _remove_pdf_signatures(doc) -> int:
    """電子署名を取り除く（114周目）。署名の値には署名者の名前・連絡先・証明書（名前・会社名・メールアドレス）が
    入り、見える署名欄の見た目にも名前が描かれる。証明書は16進の文字列で、見た目は字形の番号なので、
    マスクも検査もできていなかった。マスクで中身が変わると署名はどのみち無効になる"""
    import re as _re
    removed = 0
    for page in doc:
        refs = _pdf_annot_xrefs(doc, page)
        keep = []
        for r in refs:
            if doc.xref_get_key(r, "FT")[1] == "/Sig" or doc.xref_get_key(r, "V")[0] == "xref" and \
                    doc.xref_get_key(int(doc.xref_get_key(r, "V")[1].split()[0]), "Type")[1] == "/Sig":
                removed += 1
                doc.update_object(r, "null")
            else:
                keep.append(f"{r} 0 R")
        if len(keep) != len(refs):
            kind, val = doc.xref_get_key(page.xref, "Annots")
            new = "[" + " ".join(keep) + "]"
            if kind == "xref":
                doc.update_object(int(val.split()[0]), new)
            else:
                doc.xref_set_key(page.xref, "Annots", new)
    cat = doc.pdf_catalog()
    # 署名の値だけを持つ欄（ページに置かれていない署名欄）と、署名に結び付いた権限の設定
    for xref in range(1, doc.xref_length()):
        try:
            if doc.xref_get_key(xref, "Type")[1] == "/Sig" or doc.xref_get_key(xref, "FT")[1] == "/Sig":
                doc.update_object(xref, "null")
                removed += 1
        except Exception:  # noqa: BLE001
            continue
    if doc.xref_get_key(cat, "Perms")[0] != "null":
        doc.xref_set_key(cat, "Perms", "null")
    # 長期署名用の証明書・失効情報の保管場所（DSS。証明書に署名者の名前が入る。116周目）
    if doc.xref_get_key(cat, "DSS")[0] != "null":
        doc.xref_set_key(cat, "DSS", "null")
        removed += 1
    kind, val = doc.xref_get_key(cat, "AcroForm")
    if kind != "null":
        form = int(val.split()[0]) if kind == "xref" else None
        fields = doc.xref_get_key(form, "Fields") if form else ("null", "")
        if fields[0] == "array":
            live = [r for r in _re.findall(r"(\d+) 0 R", fields[1]) if doc.xref_object(int(r)).strip() != "null"]
            doc.xref_set_key(form, "Fields", "[" + " ".join(f"{r} 0 R" for r in live) + "]")
        if form:
            doc.xref_set_key(form, "SigFlags", "null")
        elif "SigFlags" in val:
            doc.xref_set_key(cat, "AcroForm/SigFlags", "null")
    if removed:
        _warn("電子署名（署名者の名前・証明書・署名欄の見た目・長期署名用の証明書の保管場所）を取り除きました（名前・会社名・メールアドレスが"
              "マスクできない形で入っているため。マスクで中身が変わると署名はどのみち無効になります）。"
              "マスクではなく欠落です")
    return removed


def _remove_pdf_media(doc) -> int:
    """音声・動画・3Dモデルの注釈を取り除く（103周目）。中身（話し声・映像・3Dの部品名）はマスクできず、
    曲名等のタグや3Dの部品名に値が文字のまま残っていた。添付ファイルと同じく取り除き、欠落を知らせる"""
    import re as _re
    removed: dict[str, int] = {}
    for page in doc:
        arr = doc.xref_get_key(page.xref, "Annots")
        if arr[0] == "xref":
            arr_xref = int(arr[1].split()[0])
            arr = ("array", doc.xref_object(arr_xref, compressed=True))
        else:
            arr_xref = 0
        if arr[0] != "array":
            continue
        refs = _re.findall(r"(\d+) 0 R", arr[1])
        keep = []
        for r in refs:
            sub = doc.xref_get_key(int(r), "Subtype")[1].lstrip("/")
            if sub in _PDF_MEDIA_ANNOTS:
                kind = _PDF_MEDIA_ANNOTS[sub]
                removed[kind] = removed.get(kind, 0) + 1
                doc.update_object(int(r), "null")
            else:
                keep.append(f"{r} 0 R")
        if len(keep) != len(refs):
            new = "[" + " ".join(keep) + "]"
            if arr_xref:
                doc.update_object(arr_xref, new)
            else:
                doc.xref_set_key(page.xref, "Annots", new)
    if removed:
        kinds = "・".join(f"{k} {n}件" for k, n in removed.items())
        _warn(f"音声・動画・3Dモデル（{kinds}）を取り除きました（中身をマスクできず、曲名・部品名等に値が文字のまま"
              "残るため）。マスクではなく欠落です。必要なら元のファイルで内容を確認してください")
    return sum(removed.values())


def _mask_pdf_hidden_texts(doc, rules: list[MaskRule]) -> int:
    """XMP・しおりの文字列にルールを適用する（注釈は _mask_pdf_annots）"""
    import fitz
    total = 0

    # XMPメタデータ（文書情報とは別に保存され、ビューアによってはこちらを表示する）
    try:
        xmp = doc.get_xml_metadata()
    except Exception:
        xmp = ""
    if xmp:
        new_xmp, n = apply_rules_encoded(xmp, rules)
        stripped = _WIN_DIRS.sub("", new_xmp)  # 文書の場所（C:\\Users\\<ユーザー名>\\…）を入れるソフトがある
        if stripped != new_xmp:
            _PDF_PATHS_STRIPPED[0] += 1
            new_xmp = stripped
        if new_xmp != xmp:
            doc.set_xml_metadata(new_xmp)
            total += n

    # しおり（目次）。項目のタイトルだけを書き換え、飛び先・階層はそのまま保つ
    for entry in doc.get_toc(simple=False):
        new_title, n = apply_rules_encoded(entry[1], rules)
        xref = entry[3].get("xref") if len(entry) > 3 and isinstance(entry[3], dict) else None
        if n and xref:
            doc.xref_set_key(xref, "Title", fitz.get_pdf_str(new_title))
            total += n

    return total


_PDF_CLIP_OP = re.compile(rb"(?:^|[\s\]\)>])W\*?(?=[\s\[\(<]|$)")


def _pdf_page_images_plainly_visible(page, placements) -> bool:
    """スキャンしたページのように、画像が用紙の内側に1枚ずつ置かれ、切り抜きも図形も注釈も無いなら
    描いて調べるまでもなく全部見えている（多いページ数のスキャン PDF で描画を省くため。迷ったら False）。"""
    try:
        doc = page.parent
        if page.first_annot is not None or page.get_cdrawings():
            return False
        for item in page.get_xobjects():  # フォームの中に切り抜きがあるかもしれない
            return False
        for xref in page.get_contents():
            if _PDF_CLIP_OP.search(doc.xref_stream(xref) or b""):
                return False
        rect = page.rect
        boxes = [p[2] for p in placements]
        if any(not rect.contains(b) or abs(p[3].b) > 1e-6 or abs(p[3].c) > 1e-6 for b, p in zip(boxes, placements)):
            return False
        for i in range(len(boxes)):
            for j in range(i + 1, len(boxes)):
                if boxes[i].intersects(boxes[j]):
                    return False
        return True
    except Exception:  # noqa: BLE001
        return False


def _blank_hidden_pdf_image_parts(doc) -> int:
    """画像のうち画面に見えていない部分（切り抜き・用紙の外・上に重ねた図形で隠れた所）の画素を消す。

    隠れた部分は画面に出ないが、画像のデータには丸ごと残っていて取り出せる（Word でトリミングした
    画像を PDF にしたもの、ロゴを白い四角で隠したもの等）。画像ごとに別の単色に置き換えた写しを描いて、
    その色が見えている範囲を画像ごとに求め、範囲の外の画素を黒にする（見えている所は1画素も変えない）。
    同じ画像を何か所に置いても、どこかで見えている所は残す。透明部分のある画像は扱わない。
    """
    import fitz
    from PIL import Image, ImageChops
    placements = []  # (ページ番号, xref, 置いた範囲, 変換行列, 幅, 高さ)
    whole = set()  # 描かずに「全体が見えている」と分かった画像
    for pno, page in enumerate(doc):
        try:
            # 先に画像を解かずに済む方法で調べ、スキャンのような単純なページは描かない
            # （xrefs=True は画像ごとに中身を解いて比べるので遅い）
            quick = page.get_image_info()
            if quick and _pdf_page_images_plainly_visible(
                    page, [(pno, 0, fitz.Rect(i["bbox"]), fitz.Matrix(i["transform"])) for i in quick]):
                whole.update(img[0] for img in page.get_images(full=True))
                continue
            infos = page.get_image_info(xrefs=True) if quick else []
        except Exception:  # noqa: BLE001
            continue
        for info in infos:
            if info.get("xref") and not info.get("has-mask"):
                placements.append((pno, info["xref"], fitz.Rect(info["bbox"]), fitz.Matrix(info["transform"]),
                                   info["width"], info["height"]))
    placements = [p for p in placements if p[1] not in whole]
    if not placements:
        return 0
    tmp = fitz.open("pdf", doc.tobytes())
    colors = {}
    for k, xref in enumerate(sorted({p[1] for p in placements})):
        col = (40 + (k * 37) % 180, 40 + (k * 91) % 180, 40 + (k * 151) % 180)
        try:
            img_mask = doc.xref_get_key(xref, "SMask")[0] != "null" or doc.xref_get_key(xref, "Mask")[0] != "null"
            if img_mask:
                continue
            pix = fitz.Pixmap(fitz.csRGB, fitz.IRect(0, 0, 2, 2), False)
            pix.set_rect(pix.irect, col)
            tmp[next(p[0] for p in placements if p[1] == xref)].replace_image(xref, pixmap=pix)
            colors[xref] = col
        except Exception:  # noqa: BLE001
            continue
    zoom = 2.0
    visible: dict[int, list] = {}
    rendered = {}
    for pno, xref, bbox, mat, w, h in placements:
        if xref not in colors:
            continue
        if pno not in rendered:
            pm = tmp[pno].get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            rendered[pno] = Image.frombytes("RGB", (pm.width, pm.height), pm.samples)
        im = rendered[pno]
        box = (max(0, int(bbox.x0 * zoom)), max(0, int(bbox.y0 * zoom)),
               min(im.width, int(bbox.x1 * zoom) + 1), min(im.height, int(bbox.y1 * zoom) + 1))
        vis_px = None
        if box[2] > box[0] and box[3] > box[1]:
            region = im.crop(box)
            diff = ImageChops.difference(region, Image.new("RGB", region.size, colors[xref])).convert("L")
            got = diff.point(lambda v: 255 if v < 8 else 0).getbbox()
            if got:
                vr = fitz.Rect((box[0] + got[0]) / zoom, (box[1] + got[1]) / zoom,
                               (box[0] + got[2]) / zoom, (box[1] + got[3]) / zoom)
                # 用紙の上の範囲 → 画像の画素の範囲（変換行列の逆で単位正方形へ戻す）
                try:
                    unit = (vr * ~mat).normalize()
                except Exception:  # noqa: BLE001
                    unit = fitz.Rect(0, 0, 1, 1)
                # 2倍の解像度で描いて求めるので、境目のずれは半ポイント以内（四捨五入で画素にそろえる）
                vis_px = (max(0, round(unit.x0 * w)), max(0, round(unit.y0 * h)),
                          min(w, round(unit.x1 * w)), min(h, round(unit.y1 * h)))
        visible.setdefault(xref, [])
        if vis_px:
            visible[xref].append(vis_px)
    tmp.close()

    changed = 0
    for xref, rects in visible.items():
        w, h = next((p[4], p[5]) for p in placements if p[1] == xref)
        if any(r[0] <= 1 and r[1] <= 1 and r[2] >= w - 1 and r[3] >= h - 1 for r in rects):
            continue  # どこかで全体が見えている
        try:
            pix = fitz.Pixmap(doc, xref)
            if pix.alpha or pix.n not in (1, 3, 4):
                pix = fitz.Pixmap(fitz.csRGB, pix)
            mode = {1: "L", 3: "RGB"}.get(pix.n)
            if mode is None:
                pix = fitz.Pixmap(fitz.csRGB, pix)
                mode = "RGB"
            orig = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
        except Exception:  # noqa: BLE001
            continue
        if orig.size != (w, h):
            continue
        out = Image.new(mode, orig.size, 0)
        for r in rects:
            if r[2] > r[0] and r[3] > r[1]:
                out.paste(orig.crop(r), r[:2])
        import io as _io
        buf = _io.BytesIO()
        out.save(buf, "PNG")
        try:
            doc[next(p[0] for p in placements if p[1] == xref)].replace_image(xref, stream=buf.getvalue())
            changed += 1
        except Exception:  # noqa: BLE001
            continue
    if changed:
        _warn(f"画像のうち画面に見えていない部分（切り抜き・用紙の外・上に重ねた図形で隠れた所。{changed}枚）を"
              "画像のデータから消しました（画面に出なくても、画像を取り出すと見えるため。見た目は変わりません）")
    return changed


_PDF_MARKUP_ANNOTS = {"Highlight", "Underline", "Squiggly", "StrikeOut"}


def _count_invisible_pdf_text(page, ocr_page: bool) -> int:
    """画面では読めない描き方の文字を数える: 見えない描き方（描画モード 3。スキャンの文字の層＝OCR は除く）・
    透明（不透明度 0）・白い紙の上の白い文字・極めて小さい文字（1pt 未満）。文字は残り、選択・コピーで読める。
    取り除かずに知らせる（利用者の決定 2026-12-13: 見えない文字は知らせるだけ。101周目まで知らせていなかった）"""
    import fitz
    try:
        spans = page.get_texttrace()
    except Exception:  # noqa: BLE001
        return 0
    fills = None
    count = 0
    for span in spans:
        kind = span.get("type", 0)
        color = tuple(span.get("color") or (0, 0, 0))
        white = len(color) in (1, 3, 4) and (all(c > 0.97 for c in color) if len(color) in (1, 3)
                                            else all(c < 0.03 for c in color))  # CMYK の 0,0,0,0 は白
        invisible = ((kind == 3 and not ocr_page) or (span.get("opacity", 1.0) or 0) < 0.01
                     or (span.get("size") or 0) * max(abs(x) for x in (span.get("dir") or (1, 0))) < 1.0)
        if not invisible and white and kind in (0, 2):
            if fills is None:  # 白い文字の下に色を塗った所があれば見える
                try:
                    fills = [(d.get("seqno", -1), fitz.Rect(d["rect"])) for d in page.get_drawings()
                             if d.get("fill") is not None and "f" in (d.get("type") or "")
                             and not all(c > 0.97 for c in d["fill"])]
                except Exception:  # noqa: BLE001
                    fills = []
                fills += [(-1, fitz.Rect(page.get_image_bbox(img)))
                          for img in page.get_images(full=True) if _safe_image_bbox(page, img)]
            seq = span.get("seqno", 0)
            under = [r for sq, r in fills if sq < seq]
            for ch in span.get("chars", []):
                if ch[0] in (32, 0x3000):
                    continue
                bb = fitz.Rect(ch[3])
                c = fitz.Point((bb.x0 + bb.x1) / 2, (bb.y0 + bb.y1) / 2)
                if not any(r.contains(c) for r in under):
                    count += 1
            continue
        if invisible:
            count += sum(1 for ch in span.get("chars", []) if ch[0] not in (32, 0x3000))
    return count


def _safe_image_bbox(page, img) -> bool:
    try:
        return not page.get_image_bbox(img).is_empty
    except Exception:  # noqa: BLE001
        return False


def _count_text_under_opaque_shapes(page) -> int:
    """上に重ねた不透明な四角（黒塗りのつもりの黒い四角・白い四角・塗った注釈）で隠れた文字を数える。
    見た目は隠れていても文字は残り、選択・コピー・取り出しで読める。取り除かずに知らせる
    （利用者の決定 2026-12-13: 見えない文字は知らせるだけ。マスクする値に一致したものは通常どおり黒塗り）"""
    import fitz
    try:
        drawings = page.get_drawings()
    except Exception:  # noqa: BLE001
        return 0
    marks = [a.rect for a in (page.annots() or []) if a.type[1] in _PDF_MARKUP_ANNOTS]
    boxes = []
    for d in drawings:
        if d.get("fill") is None or "f" not in (d.get("type") or ""):
            continue
        if (d.get("fill_opacity") if d.get("fill_opacity") is not None else 1.0) < 0.99:
            continue
        if not d.get("items") or any(it[0] not in ("re", "qu") for it in d["items"]):
            continue
        r = fitz.Rect(d["rect"])
        if r.is_empty or any(abs(r & m) > 0.8 * abs(r) for m in marks if r.intersects(m)):
            continue  # 蛍光ペンの注釈（文字に重ねて掛け合わせるので文字は見える）
        boxes.append((d.get("seqno", -1), r))
    if not boxes:
        return 0
    try:
        spans = page.get_texttrace()
    except Exception:  # noqa: BLE001
        return 0
    count = 0
    for span in spans:
        seq = span.get("seqno", 0)
        above = [r for s, r in boxes if s > seq]
        if not above:
            continue
        for ch in span.get("chars", []):
            if ch[0] in (32, 0x3000):
                continue
            bb = fitz.Rect(ch[3])
            if bb.is_empty:
                continue
            c = fitz.Point((bb.x0 + bb.x1) / 2, (bb.y0 + bb.y1) / 2)
            if any(r.contains(c) for r in above):
                count += 1
    return count


_PDF_DO_NAME = re.compile(rb"/([^\s/\[\]()<>{}%]+)\s*Do\b")
_PDF_REF_ENTRY = re.compile(r"/([^\s/\[\]()<>{}%]+)\s+(\d+)\s+0\s+R")


def _pdf_xobject_holder(doc, owner: int):
    """owner（ページ・図形のまとまり・模様）の部品一覧（/Resources/XObject）を
    (書き換え先の xref, キーの前置き, {名前: xref}) で返す。無ければ None"""
    kind, val = doc.xref_get_key(owner, "Resources")
    if kind == "null":
        return None
    if kind == "xref":
        res, prefix = int(val.split()[0]), ""
    else:
        res, prefix = owner, "Resources/"
    k2, v2 = doc.xref_get_key(res, f"{prefix}XObject")
    if k2 == "xref":
        res, prefix = int(v2.split()[0]), ""
        k2, v2 = "dict", doc.xref_object(res, compressed=True)
    elif k2 == "dict":
        prefix = f"{prefix}XObject/"
    else:
        return None
    names = {m.group(1): int(m.group(2)) for m in _PDF_REF_ENTRY.finditer(v2)}
    return res, prefix, names


def _drop_unused_pdf_xobjects(doc) -> int:
    """ページの部品の一覧にあるが、どこからも描かれていない図形のまとまり・画像を一覧から外す
    （保存のときに中身ごと捨てられる）。消した図形・前の版の表題欄、黒塗りで MuPDF が描き直した
    図形の元の版が残るため。描かれないので見た目は変わらない"""
    holders: dict[tuple, dict] = {}
    used: dict[tuple, set] = {}
    seen: set[tuple] = set()

    def walk(stream_xref, owner, inherited):
        key = (stream_xref, inherited[0] if inherited else None)
        if key in seen:
            return
        seen.add(key)
        h = _pdf_xobject_holder(doc, owner) if owner else None
        holder = h if h is not None else inherited
        if holder is not None:
            hid = (holder[0], holder[1])
            holders.setdefault(hid, holder)
        try:
            data = doc.xref_stream(stream_xref) if stream_xref else b""
        except Exception:  # noqa: BLE001
            data = b""
        for m in _PDF_DO_NAME.finditer(data or b""):
            if holder is None:
                continue
            name = m.group(1).decode("latin-1")
            used.setdefault((holder[0], holder[1]), set()).add(name)
            x = holder[2].get(name)
            if x and doc.xref_get_key(x, "Subtype")[1] == "/Form":
                walk(x, x, holder)
        # 模様（パターン）の中身も描かれる
        if owner:
            pk, pv = doc.xref_get_key(owner, "Resources/Pattern")
            if pk == "dict":
                for m in _PDF_REF_ENTRY.finditer(pv):
                    px = int(m.group(2))
                    if doc.xref_is_stream(px):
                        walk(px, px, holder)

    import fitz  # noqa: F401
    for page in doc:
        if doc.xref_get_key(page.xref, "Resources")[0] == "null":
            continue  # 親から受け継ぐ一覧は、どのページが使うか分からないので触らない
        h = _pdf_xobject_holder(doc, page.xref)
        for c in page.get_contents():
            walk(c, None, h)
        if h is not None:
            holders.setdefault((h[0], h[1]), h)
        # 注釈の見た目（独自の一覧を持つ図形のまとまり）
        for annot in page.annots() or []:
            k, v = doc.xref_get_key(annot.xref, "AP/N")
            if k == "xref":
                ax = int(v.split()[0])
                walk(ax, ax, None)
    removed = 0
    for hid, (res, prefix, names) in holders.items():
        keep = used.get(hid, set())
        for name in names:
            if name in keep or not name.isascii():
                continue
            doc.xref_set_key(res, f"{prefix}{name}", "null")
            removed += 1
    return removed


def _blank_pdf_pattern_text(doc, rules: list[MaskRule]) -> int:
    """模様（タイリングパターン）の中身に値の文字があれば、その模様を空にする。
    模様の中の文字は描かれるが、文字として取り出されないので黒塗りにかからない"""
    literal_rules = [r for r in rules if r.literal]
    if not literal_rules:
        return 0
    count = 0
    for xref in range(1, doc.xref_length()):
        try:
            if not doc.xref_is_stream(xref) or doc.xref_get_key(xref, "PatternType")[1] != "1":
                continue
            data = doc.xref_stream(xref) or b""
        except Exception:  # noqa: BLE001
            continue
        texts = [data.decode(enc, "ignore") for enc in ("latin-1", "utf-16-be", "cp932")]
        if any(r.pattern.search(t) for r in literal_rules for t in texts):
            doc.update_stream(xref, b"")
            count += 1
    return count


def mask_pdf(
    input_path: Path,
    output_path: Path,
    rules: list[MaskRule],
    image_xrefs: list[int] | None = None,
    regions: list[dict] | None = None,
    line_texts: list[str] | None = None,
    generalize: bool = False,
) -> int:
    try:
        import fitz  # PyMuPDF
    except ImportError:
        sys.exit("エラー: pip install pymupdf が必要です")

    _PDF_PATHS_STRIPPED[0] = 0
    _PDF_SHX_REDACTED[0] = 0
    covered_annots = 0
    stroke_left = 0
    large_paths_pages = []
    # 非表示レイヤーの文字も検索・黒塗りに掛ける。保存前に元のレイヤー定義へ戻す
    doc, hidden_layers = _open_pdf_all_layers(input_path)
    if hidden_layers:
        _warn_pdf_hidden_layers(input_path, doc)
    total_pages = len(doc)
    total = 0
    xref_set = set(image_xrefs or [])

    # 範囲指定黒塗り: allPages=true の場合は全ページに展開
    # ページサイズが指定元と異なる場合(A4/A3混在等)は比率でスケーリングする
    region_map: dict[int, list] = {}
    line_region_ids: set[int] = set()   # テキスト一覧の行（文字の枠そのまま）。上下の行に掛からない高さに縮めて塗る
    for r in (regions or []):
        targets = range(total_pages) if r.get("allPages") else [int(r["page"])]
        src_w = float(r.get("pdfW", 0)) or None
        src_h = float(r.get("pdfH", 0)) or None
        for pg in targets:
            pw, ph = doc[pg].rect.width, doc[pg].rect.height
            sx = pw / src_w if src_w else 1.0
            sy = ph / src_h if src_h else 1.0
            rect = fitz.Rect(r["x0"] * sx, r["y0"] * sy, r["x1"] * sx, r["y1"] * sy)
            if src_w:
                # プレビューで囲んだ範囲は、見えている向き（回転後）の座標。黒塗りは回転前の
                # 座標で置くので戻す（戻さないと、回転したページでは別の場所が塗られ、
                # 囲んだ文字が残っていた）。テキスト一覧の行（pdfW なし）は元から回転前の座標
                rect = (rect * doc[pg].derotation_matrix).normalize()
            else:
                line_region_ids.add(id(rect))
            region_map.setdefault(pg, []).append(rect)

    # 画像のうち見えていない部分（切り抜き・用紙の外・重ねた図形の下）を画像のデータから消す
    _blank_hidden_pdf_image_parts(doc)

    hidden_rules = _pdf_metadata_rules(rules, line_texts)
    scan_no_text, scan_ocr = [], []
    stroked_pages = []
    outside_pages = []
    unreadable_pages = []
    clipped_pages: set[int] = set()
    covered_text, covered_text_pages = 0, []
    invisible_text, invisible_pages = 0, []
    for i, page in enumerate(doc):
        # 表示範囲の外（切り抜き範囲の外・用紙の外）の文字は画面に出ず、検索・黒塗りにも
        # かからないが、ファイルには残って取り出せる。値に関係なく先に取り除く
        if _remove_pdf_text_outside_view(doc, page):
            outside_pages.append(i + 1)
        n_cov = _count_text_under_opaque_shapes(page)
        if n_cov:
            covered_text += n_cov
            covered_text_pages.append(i + 1)
        if _pdf_has_unreadable_font(doc, page):
            unreadable_pages.append(i + 1)
        if _pdf_has_stroked_text(page):
            stroked_pages.append(i + 1)
        kind = _pdf_scan_kind(page)
        if kind == "no_text":
            scan_no_text.append(i + 1)
        elif kind == "ocr":
            scan_ocr.append(i + 1)
        n_inv = _count_invisible_pdf_text(page, kind == "ocr")
        if n_inv:
            invisible_text += n_inv
            invisible_pages.append(i + 1)
        # 注釈・フォーム・リンク先（黒塗りより先に。理由は _mask_pdf_annots を参照）
        total += _mask_pdf_annots(doc, page, hidden_rules)
        total += _mask_pdf_widgets_and_links(page, hidden_rules)

        # テキスト黒塗り
        page_text = page.get_text()
        matched_strings: set[str] = set()
        for rule in rules:
            for m in rule.pattern.finditer(page_text):
                matched_strings.add(m.group())
        # エンコードして書いた値（印刷したログ・URL の %E9%88…・\u9234・Base64・16進ダンプ等）は、その並びごと塗る
        matched_strings.update(_encoded_tokens_matching(page_text, rules))
        page_chars = _page_char_rects(page) if matched_strings else []
        unfound, done_rects = [], []
        for s in matched_strings:
            rects = _pdf_search(page, s)
            done_rects += rects
            if not rects and s.strip():
                unfound.append(s)  # 一致したのに位置が取れない（行末のハイフンで分かれた語・合字）
            for rect in rects:
                # 行間が詰まっていると、文字の枠どおりの範囲では上下の行の文字まで取り除く
                page.add_redact_annot(_fit_redact_rect(rect, page_chars), fill=(0, 0, 0))
                total += 1
        if unfound:  # 文字を1字ずつ照らして塗る（黙って残さない）
            total += _redact_text_occurrences(page, sorted(unfound))
        # 画面の並び（上→下・左→右）でつながる値。描いた順が逆（「一郎」を先に、左に「鈴木」を後から）だと、
        # 取り出した文字も検索もつながらない（127周目）
        sorted_text = page.get_text(sort=True)
        if sorted_text != page_text:
            visual_hits = [m.group() for rule in rules for m in rule.pattern.finditer(sorted_text)]
            plain_hits = [m.group() for rule in rules for m in rule.pattern.finditer(page_text)]
            # 同じページに普通の書き方もあると、検索は普通の方だけを返す。画面の並びでの数の方が多ければ、
            # 描いた順が逆の所が別にある（以前は検索で1つでも見つかると対象から外していて、逆順の所が残った）
            visual_only = {v for v in visual_hits if v.strip() and (
                not _pdf_search(page, v) or visual_hits.count(v) > plain_hits.count(v))}
            if visual_only:
                total += _redact_text_occurrences(page, sorted(visual_only), skip_rects=done_rects)
        # 切り抜きの形（クリップ）の外に置かれて見えない文字。既定の取り出しでは出てこない。
        # 見えていないので黒い四角は描かず、文字だけを取り除く
        hidden_text = page.get_text(flags=fitz.TEXTFLAGS_TEXT & ~fitz.TEXT_MEDIABOX_CLIP)
        if hidden_text != page_text:
            hidden_strings: set[str] = set()
            for rule in rules:
                for m in rule.pattern.finditer(hidden_text):
                    hidden_strings.add(m.group())
            shown = [r for s in matched_strings for r in _pdf_search(page, s)]
            for s in hidden_strings:
                for rect in _pdf_search(page, s, fitz.TEXT_MEDIABOX_CLIP):
                    if any(abs(rect & v) > 0.5 * abs(rect) for v in shown if v.intersects(rect)):
                        continue
                    page.add_redact_annot(rect, fill=False)
                    total += 1
                    clipped_pages.add(i + 1)

        # 画像黒塗り（get_image_bbox は full=True の一覧の要素しか受け付けない。
        # 既定の一覧を渡すと例外になり、選んだ画像が黙って素通りしていた）
        for img in page.get_images(full=True):
            xref = img[0]
            if xref in xref_set:
                try:
                    bbox = page.get_image_bbox(img)
                except Exception as e:
                    _warn(f"画像の位置を特定できず黒塗りできませんでした (xref {xref}): {e}")
                    continue
                page.add_redact_annot(bbox, fill=(0, 0, 0))
                total += 1

        # 範囲指定黒塗り
        region_chars = None
        for rect in region_map.get(i, []):
            if id(rect) in line_region_ids:
                # 行の範囲は文字の枠（字体の高さ）で、行間が詰まっていると上下の行に重なる。囲んだ範囲と同じに塗ると
                # 隣の行の文字まで取り除く（黒い四角は出ないので欠落に気づきにくい）。人が囲んだ範囲は縮めない
                if region_chars is None:
                    region_chars = _page_char_rects(page)
                rect = _fit_redact_rect(rect, region_chars)
            page.add_redact_annot(rect, fill=(0, 0, 0))
            total += 1

        # テキスト候補: 文字単位で照合して黒塗り
        # （番号が複数のテキストオブジェクトに分割されている場合や
        #   スペース有無の違いがあっても、文字列全体をカバーする）
        if line_texts:
            total += _redact_text_occurrences(page, line_texts, generalize)

        # スキャンPDFの文字の層は、画像に写った字と位置がずれる。行全体に広げる
        total += _widen_redactions_over_images(page)

        # 黒塗りの範囲に重なる注釈（スタンプ＝電子印鑑・手書き・入力欄等）は、ページの上に重ねて
        # 表示されるので、黒塗りの上に残って見える。取り除く
        covered_annots += _remove_annots_over_redactions(page)

        # 範囲にかかる図形のうち、黒い四角の下に中身が残るもの（範囲に入った細い線・範囲から
        # はみ出したアウトライン化した文字等）を先に消す（理由は _remove_paths_under_redactions）
        left, large = _remove_paths_under_redactions(page)
        stroke_left += left
        if large:
            large_paths_pages.append(i + 1)
        # 画像・ベクターグラフィックにも黒塗りを適用
        try:
            page.apply_redactions(
                images=fitz.PDF_REDACT_IMAGE_PIXELS,
                graphics=fitz.PDF_REDACT_LINE_ART_REMOVE_IF_COVERED,
            )
        except TypeError:
            page.apply_redactions()

    # 文書情報（タイトル・作成者等）。ページ上には現れないがビューアの
    # プロパティ画面に出るため、黒塗りしても客先名がここから読めてしまう。
    total += _mask_pdf_metadata(doc, rules, line_texts)

    # XMP・しおり。画面で選んだ候補文字列も完全一致ルールとして使う
    total += _mask_pdf_hidden_texts(doc, hidden_rules)

    # 添付ファイル（マスクできないので取り除く）
    total += _remove_pdf_attachments(doc)
    total += _remove_pdf_media(doc)
    total += _remove_pdf_signatures(doc)
    total += _drop_pdf_widgets_with_masked_appearance(doc, hidden_rules)

    # JavaScript を取り除き、全オブジェクトの文字列を洗う（レイヤー名・ページ番号の表示名・
    # 名前付きの飛び先・フォーム欄の名前と説明 等。個別に扱っていない場所の最後の掃除）
    _remove_pdf_javascript(doc)
    total += _sweep_pdf_strings(doc, hidden_rules)
    # 描画の命令の中の ActualText・Alt 等（黒塗りは字形だけを消すので残る）
    total += _mask_pdf_marked_content(doc, hidden_rules)
    # 名前（/名前。名前付きのリンク先の見出し・タグ名等。文字列ではないので上の掃除にかからない）
    total += _mask_pdf_names(doc, hidden_rules)
    # 縮小画像・非公開データ・個別のXMP・XFA（ストリームなので上の掃除にかからない）
    _remove_pdf_private_data(doc)

    if stroke_left:
        _warn(f"黒塗りした範囲にかかる図形・線（{stroke_left}個）を取り除けませんでした（PyMuPDF が古いため）。"
              "黒い四角の下に残り、取り出すと見えるので、PyMuPDF を新しくしてからやり直してください")
    if large_paths_pages:
        _warn("黒塗りした範囲から大きくはみ出す線の図形は、消すと範囲の外まで消えるため残しました。"
              "黒い四角の下にその線の一部が残り、取り出すと見えます（線で描いた文字なら、その部分も）"
              f"（ページ {_page_list(large_paths_pages)}）")
    if _PDF_SHX_REDACTED[0]:
        _warn(f"CAD の SHX 文字（線で描いた文字。{_PDF_SHX_REDACTED[0]}か所）に値があったので、"
              "その範囲の線を黒塗りしました（同じ文字を持つ見えない注釈で見つけました）")
    if covered_annots:
        _warn(f"黒塗りした範囲に重なっていた注釈（スタンプ・手書き・入力欄等。{covered_annots}件）を取り除きました"
              "（注釈はページの上に重ねて表示されるので、黒塗りの上に残って見えるため）")
    picture_pages = _pdf_picture_annot_pages(doc)
    if picture_pages:
        _warn(f"手書き（インク）・スタンプの注釈が残っています（ページ {_page_list(picture_pages)}）。印影・サインなどの"
              "中身は文字として読めないので、検出もマスク後検査もできません。目視で確認し、必要なら範囲を指定して黒塗りしてください")
    if _PDF_PATHS_STRIPPED[0]:
        _warn(f"文書情報・XMP・その他の文字列に入っていた手元・共有フォルダーの場所（{_PDF_PATHS_STRIPPED[0]}件）を"
              "取り除きました（Windowsのユーザー名やフォルダー名が入るため。ファイル名だけ残します）")
    if covered_text:
        _warn(f"上に重ねた四角（黒い四角・白い四角・塗った注釈）で隠れている文字（{covered_text}文字）があります。"
              "見た目だけの黒塗りは、文字が残っていて選択・コピーで読めます。マスクする値の入力し忘れが無いか"
              f"候補の一覧で確かめてください（ページ {_page_list(covered_text_pages)}）")
    if invisible_text:
        _warn(f"画面では読めない文字（白い紙の上の白い文字・透明な文字・見えない描き方の文字・極めて小さい文字。"
              f"{invisible_text}文字）があります。文字は残っていて選択・コピーで読めます。中の文字もマスクの対象ですが、"
              f"見て確認できないので、マスクする値の入力し忘れが無いか候補の一覧で確かめてください"
              f"（ページ {_page_list(invisible_pages)}）")
    if clipped_pages:
        _warn("切り抜きの形の外に置かれて見えていなかった文字に値があったので、取り除きました"
              f"（画面には出ませんが、ファイルから取り出せるため。ページ {_page_list(sorted(clipped_pages))}）")
    if outside_pages:
        _warn("ページの表示範囲の外（切り抜いた範囲の外・用紙の外）に置かれていた文字を取り除きました"
              f"（画面には出ませんが、ファイルから取り出せるため。ページ {_page_list(outside_pages)}）")

    if unreadable_pages:
        _warn("文字として読み取れない字体で書かれた文字があるページがあります。画面に見えていても、"
              "検索・自動の黒塗り・マスク後検査のどれにもかからないので、目視で確認し、必要なら範囲指定で"
              f"黒塗りしてください（ページ {_page_list(unreadable_pages)}）")
    # スキャンしたページは画像に写った字を読めない。黙って「残存なし」にしない
    if stroked_pages:
        _warn("線で描いた文字（CAD の図面の SHX 文字・アウトライン化した文字等）がありそうなページがあります。"
              "線は文字として読めないので、検出もマスク後検査もできません。目視で確認し、"
              f"範囲指定で黒塗りしてください（ページ {_page_list(stroked_pages)}）")
    if scan_no_text:
        _warn("スキャン画像だけで文字の層が無いページは、自動では何も隠せません。"
              f"範囲指定で黒塗りしてください（ページ {_page_list(scan_no_text)}）")
    if scan_ocr:
        _warn("スキャンしたページは、文字の層（OCR）で見つけた行を画像ごと黒塗りしました。"
              "OCRが読み違えた・読めなかった画像に写った文字は残るので、目視で確認してください"
              f"（ページ {_page_list(scan_ocr)}）")

    if _blank_pdf_pattern_text(doc, rules):
        _warn("模様（パターン）の中に値の文字があったので、その模様を消しました（模様の中の文字は"
              "文字として取り出せず黒塗りにかからないため。見た目を確認してください）")
    _drop_unused_pdf_xobjects(doc)
    _strip_pdf_content_comments(doc)  # 描画データの注釈行（画面に出ない。値に関係なく取り除く）

    _restore_pdf_layers(doc, hidden_layers)
    doc.save(str(output_path), garbage=4, deflate=True)
    doc.close()
    return total


# ---------- DOCX ----------

def _docx_textbox_paragraphs(doc):
    """DOCX内のテキストボックス(図形内テキスト)の段落を列挙する。

    doc.paragraphs は本文直下の段落しか返さず、cell.paragraphs も同様のため、
    テキストボックスの中身はどちらにも現れない。図面の表題欄や注記は
    テキストボックスで作られることが多く、そこに客先名が入っていると
    抽出にも監査にも出ないまま素通りしていた。
    """
    try:
        from docx.oxml.ns import qn
        from docx.text.paragraph import Paragraph
    except ImportError:
        return

    # 本文・ヘッダー/フッターの各パートを走査する（テキストボックスはどこにでも置ける）
    elements = [doc.element.body]
    for section in doc.sections:
        for part in (section.header, section.footer,
                     section.even_page_header, section.first_page_header,
                     section.even_page_footer, section.first_page_footer):
            elements.append(part._element)

    for element in elements:
        for txbx in element.iter(qn("w:txbxContent")):
            for p in txbx.iter(qn("w:p")):
                yield Paragraph(p, doc)


_MC_FALLBACK_TAG = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


def _docx_text_box_pairs(root):
    """続けて置いた2つのテキストボックス（w:txbxContent）の組。互換用の写し（mc:Fallback の中の VML）は
    写しどうしで組にする（本物と写しを組にすると、本物どうしが組にならない）。並べ方は分からないので
    両方の向きで"""
    tag = f"{{{_W_NS}}}txbxContent"
    groups: dict[bool, list] = {True: [], False: []}
    for box in root.iter(tag):
        in_fallback = any(a.tag == _MC_FALLBACK_TAG for a in box.iterancestors())
        if any(a.tag == tag for a in box.iterancestors()):
            continue  # テキストボックスの中のテキストボックス
        groups[in_fallback].append(box)
    for boxes in groups.values():
        for a, b in zip(boxes, boxes[1:]):
            yield a, b
            yield b, a


def _text_box_nodes(box) -> list:
    return [n for p in box.iter(f"{{{_W_NS}}}p") for n in _paragraph_text_nodes(p)]


def _replace_across_text_boxes(root, rules: list[MaskRule]) -> int:
    """2つのテキストボックスに分けて入れた値（「鈴木」「一郎」。128周目: マスクもマスク後検査も素通りしていた）"""
    literal_rules = [r for r in rules if r.literal]
    if not literal_rules:
        return 0
    total = 0
    for a, b in list(_docx_text_box_pairs(root)):
        na, nb = _text_box_nodes(a), _text_box_nodes(b)
        if na and nb:
            total += _replace_in_text_nodes(na + nb, literal_rules)
    return total


def _iter_docx_texts(source):
    """DOCXの全テキストを (場所の説明, 文字列) で列挙する。

    本文・表・ヘッダー/フッター・テキストボックス・文書プロパティを対象にする。
    場所を持たせているのは、マスク後検査で「どこに残っているか」を示すため
    （通し番号だけだと、文書プロパティの残存が本文の段落番号として表示され、
    本文を探しても見つからない、ということになる）。
    """
    try:
        from docx import Document
    except ImportError:
        return

    doc = Document(source)

    def paragraphs_of(where, paragraphs):
        # p.text はリンク・変更履歴・コンテンツコントロール内の文字を一部含まないため、
        # マスク処理と同じ文字要素から組み立てる
        for i, p in enumerate(paragraphs, 1):
            text = _paragraph_text(p._p)
            if text.strip():
                yield f"{where} 段落{i}", text

    def texts_of_table(where, table):
        for r, row in enumerate(table.rows, 1):
            for c, cell in enumerate(row.cells, 1):
                yield from paragraphs_of(f"{where} {r}行{c}列", cell.paragraphs)
                for nested in cell.tables:
                    yield from texts_of_table(f"{where} {r}行{c}列 内表", nested)

    yield from paragraphs_of("本文", doc.paragraphs)
    for i, table in enumerate(doc.tables, 1):
        yield from texts_of_table(f"表{i}", table)

    for i, section in enumerate(doc.sections, 1):
        for name, part in (("ヘッダー", section.header), ("フッター", section.footer),
                           ("偶数ページヘッダー", section.even_page_header),
                           ("先頭ページヘッダー", section.first_page_header),
                           ("偶数ページフッター", section.even_page_footer),
                           ("先頭ページフッター", section.first_page_footer)):
            yield from paragraphs_of(f"セクション{i} {name}", part.paragraphs)

    yield from paragraphs_of("テキストボックス", _docx_textbox_paragraphs(doc))
    for a, b in _docx_text_box_pairs(doc.element):  # 2つのテキストボックスに分けて入れた値
        text = "".join(n.text or "" for n in _text_box_nodes(a) + _text_box_nodes(b))
        if text.strip():
            yield "並んだテキストボックス", text

    yield from _iter_docx_part_texts(source)

    yield from _iter_ooxml_link_texts(source)

    yield from _iter_ooxml_property_texts(source)


def extract_docx_text(source) -> str:
    """DOCXから本文・表・ヘッダー/フッター・テキストボックス・文書プロパティの
    全テキストを抽出する（sourceはパスまたはfile-like）"""
    return "\n".join(text for _, text in _iter_docx_texts(source))


# 段落の文字を持つ要素。w:delText は変更履歴で削除された文字で、画面には出ないが
# ファイルには残っているため対象にする。
_DOCX_TEXT_TAGS = ("t", "delText")
# 数式の中の文字（m:t）。本文の文字と並べて照合する
_M_T = "{http://schemas.openxmlformats.org/officeDocument/2006/math}t"


def _paragraph_text_nodes(p_element) -> list:
    """段落の文字要素(w:t / w:delText)を文書順に返す。

    直下のrunだけでなく、ハイパーリンク・変更履歴(w:ins/w:del)・コンテンツコントロール
    (w:sdt)等の内側のrunも含める。python-docx の para.runs / para.text はこれらの一部しか
    返さないため、そこに頼ると値が残る。ただし段落内に置かれたテキストボックスの中身
    (w:txbxContent)は別の段落として扱うので除く（二重に処理しない）。

    ルビ（ふりがな）の読み w:rt は除く。読みは振った文字の直前に置かれるため、含めると
    「鈴木」「すずき」「一郎」とつながって名前に一致しない。読みは、振った文字をマスクした
    ときに消す（_drop_masked_ruby_readings）。
    """
    from docx.oxml.ns import qn
    txbx = qn("w:txbxContent")
    rt = qn("w:rt")
    tags = {qn(f"w:{t}") for t in _DOCX_TEXT_TAGS} | {_M_T}
    # 「改行なしハイフン」（Ctrl+Shift+-）は文字ではなく専用の要素 w:noBreakHyphen で入る。そのままだと
    # 「EQ」「2024」「0815」がハイフン無しでつながり、「EQ-2024-0815」に一致しない。見た目が同じ文字（U+2011）に直す
    for el in list(p_element.iter(qn("w:noBreakHyphen"))):
        holder = el.getparent()
        if holder is None:
            continue
        new = holder.makeelement(qn("w:delText") if _tracked_kind(el) == "del" else qn("w:t"), {})
        new.text, new.tail = "\u2011", el.tail
        holder.replace(el, new)
    nodes = []
    for el in p_element.iter(*tags):
        parent = el.getparent()
        in_reading = False
        while parent is not None and parent is not p_element and parent.tag != txbx:
            if parent.tag == rt:
                in_reading = True
            parent = parent.getparent()
        if parent is p_element and not in_reading:
            nodes.append(el)
    return nodes


def _drop_masked_ruby_readings(nodes: list) -> None:
    """文字を書き換えたルビの読み（ふりがな）を空にする。読みは名前そのものなので残さない"""
    from docx.oxml.ns import qn
    ruby, rt = qn("w:ruby"), qn("w:rt")
    for n in nodes:
        parent = n.getparent()
        while parent is not None and parent.tag != ruby:
            parent = parent.getparent()
        if parent is None:
            continue
        for reading in parent.iter(rt):
            for t in reading.iter(qn("w:t")):
                t.text = ""


def _tracked_kind(node) -> str:
    """文字要素が変更履歴のどちらか: "del"（削除・移動元。最終版には無い）/ "ins"（挿入・移動先。元の版には無い）/ ""。"""
    tag = getattr(node, "tag", None)
    if not isinstance(tag, str):
        return ""  # XML の要素ではない（Excel のセルを文字要素の代わりに渡す場合）
    tag = tag.rsplit("}", 1)[-1]
    if tag == "delText":
        return "del"
    parent = node.getparent()
    while parent is not None:
        t = parent.tag.rsplit("}", 1)[-1] if isinstance(parent.tag, str) else ""
        if t in ("del", "moveFrom"):
            return "del"
        if t in ("ins", "moveTo"):
            return "ins"
        if t in ("p", "txbxContent", "body"):
            break
        parent = parent.getparent()
    return ""


def _tracked_views(nodes: list) -> list[list]:
    """変更履歴のある文字の並びを、最終版（削除を除く）と元の版（挿入を除く）に分けて返す。履歴が無ければ空。
    全部をつないだ並びは「霧島興工業」のようにどちらの版にも無い文字になり、名前の途中に履歴があると一致しない"""
    kinds = [_tracked_kind(n) for n in nodes]
    if not any(kinds):
        return []
    views = []
    if "del" in kinds:
        views.append([n for n, k in zip(nodes, kinds) if k != "del"])
    if "ins" in kinds:
        views.append([n for n, k in zip(nodes, kinds) if k != "ins"])
    return [v for v in views if v]


def _paragraph_text(p_element) -> str:
    nodes = _paragraph_text_nodes(p_element)
    text = "".join(n.text or "" for n in nodes)
    # 変更履歴があれば、最終版・元の版の並びも（検査・候補が、画面に見える並びで値を見つけられるように）
    for view in _tracked_views(nodes):
        text += "\n" + "".join(n.text or "" for n in view)
    return text


def _replace_in_text_nodes(nodes: list, rules: list[MaskRule], preserve_space: bool = True) -> int:
    """文字要素の並びにルールを当てる。変更履歴（挿入・削除）があれば、最終版・元の版の並びにも当てる"""
    total = _replace_in_text_nodes_1(nodes, rules, preserve_space)
    for view in _tracked_views(nodes):
        total += _replace_in_text_nodes_1(view, rules, preserve_space)
    return total


def _replace_in_text_nodes_1(nodes: list, rules: list[MaskRule], preserve_space: bool = True) -> int:
    """文字要素の並びを1つの文字列とみなしてルールを適用し、変わった部分だけを書き戻す。

    一致した値は「値の先頭がある要素」に1つのラベルとして入れ、後続の要素からは
    値の残りの部分だけを取り除く。要素そのもの（run・書式・画像・リンク）には触れない。
    従来は段落の全runを空にして先頭runに詰め直していたため、段落内の画像・図形が消え、
    書式が先頭runに揃い、リンク内の文字は残ったまま段落の文字順が崩れていた。
    """
    from docx.oxml.ns import qn
    texts = [n.text or "" for n in nodes]
    total = 0
    for rule in rules:
        full = "".join(texts)
        matches = [m for m in rule.pattern.finditer(full) if m.end() > m.start()]
        if not matches:
            continue
        starts, pos = [], 0
        for t in texts:
            starts.append(pos)
            pos += len(t)
        # 後ろから置換する（前方の要素の位置がずれない）
        for m in reversed(matches):
            s, e = m.start(), m.end()
            placed = False
            for i, t in enumerate(texts):
                a, b = starts[i], starts[i] + len(t)
                if b <= s or a >= e or a == b:
                    continue
                head = t[:max(0, s - a)]
                tail = t[e - a:] if e < b else ""
                texts[i] = head + (rule.label if not placed else "") + tail
                placed = True
            total += 1
    changed = []
    for n, t in zip(nodes, texts):
        if (n.text or "") != t:
            n.text = t
            changed.append(n)
            # 先頭・末尾の空白が消えないようにする（WordprocessingML の w:t の場合。
            # DrawingML の a:t は空白をそのまま保つので付けない）
            if preserve_space:
                n.set(qn("xml:space"), "preserve")
    if preserve_space and changed:
        _drop_masked_ruby_readings(changed)
    return total


# 段落と段落の間に置かれても、文字の並びを切らない要素（しおり・コメントの範囲・校正の印 等）
_PARA_GAP_TAGS = {"bookmarkStart", "bookmarkEnd", "proofErr", "commentRangeStart", "commentRangeEnd",
                  "permStart", "permEnd", "moveFromRangeStart", "moveFromRangeEnd",
                  "moveToRangeStart", "moveToRangeEnd"}


def _replace_across_paragraphs(root, p_tag: str, nodes_of, rules: list[MaskRule],
                               preserve_space: bool = True) -> int:
    """Enter で2つの段落に分けた値（「株式会社瑞穂野」「ケミカル 御中」）を置き換える。

    同じ入れ物（本文・表のセル・図形・ヘッダー）の中で続く2つの段落の文字をつないで、値そのものの
    ルールだけを照合する（形式のルールは段落をまたぐと別の値どうしがつながって誤検出になる）。
    段落ごとの置き換えを先に済ませておくので、ここで一致するのは段落の境目をまたぐものだけ"""
    literal_rules = [r for r in rules if r.literal]
    if not literal_rules:
        return 0
    total = 0
    for parent in {p.getparent() for p in root.iter(p_tag)}:
        if parent is None:
            continue
        prev = None
        for child in parent:
            if not isinstance(child.tag, str):
                continue
            if child.tag == p_tag:
                if prev is not None:
                    a, b = nodes_of(prev), nodes_of(child)
                    if a and b:
                        total += _replace_in_text_nodes(a + b, literal_rules, preserve_space)
                prev = child
            elif _local_name(child.tag) not in _PARA_GAP_TAGS:
                prev = None
    return total


def _replace_across_table_cells(root, ns: str, p_path: tuple, nodes_of, rules: list[MaskRule],
                                preserve_space: bool = True) -> int:
    """表の隣り合うセル（右・下）に分けて入れた値（姓・名の列の「鈴木」「一郎」）を置き換える。
    ns は Word（w:）か DrawingML（a:）の名前空間、p_path はセルから段落までの要素名"""
    literal_rules = [r for r in rules if r.literal]
    if not literal_rules:
        return 0
    tbl, tr, tc = (f"{{{ns}}}{t}" for t in ("tbl", "tr", "tc"))

    def cell_nodes(cell):
        parents = [cell]
        for tag in p_path[:-1]:
            parents = [c for p in parents for c in p if c.tag == f"{{{ns}}}{tag}"]
        out = []
        for p in parents:
            for para in p:
                if para.tag == f"{{{ns}}}{p_path[-1]}":
                    out += nodes_of(para)
        return out

    def span(cell):
        for el in cell.iter(f"{{{ns}}}gridSpan"):  # Word: w:tcPr/w:gridSpan
            try:
                return max(1, int(el.get(f"{{{ns}}}val", "1")))
            except ValueError:
                return 1
        try:
            return max(1, int(cell.get("gridSpan", "1")))  # DrawingML: a:tc の属性
        except ValueError:
            return 1

    total = 0
    for table in root.iter(tbl):
        grid = []
        for row in table:
            if row.tag != tr:
                continue
            cols, x = {}, 0
            for cell in row:
                if cell.tag != tc:
                    continue
                cols[x] = cell
                x += span(cell)
            grid.append(cols)
        pairs = []
        for r, cols in enumerate(grid):
            xs = sorted(cols)
            pairs += [(cols[a], cols[b]) for a, b in zip(xs, xs[1:])]
            if r + 1 < len(grid):
                pairs += [(cols[x], grid[r + 1][x]) for x in xs if x in grid[r + 1]]
        for a, b in pairs:
            na, nb = cell_nodes(a), cell_nodes(b)
            if na and nb:
                total += _replace_in_text_nodes(na + nb, literal_rules, preserve_space)
    return total


# ---- 校閲コメント・脚注・作成者名（ZIP内のパートを直接扱う） ----
# コメント・脚注・文末脚注は本文とは別のパートにあり、python-docx の本文・表・ヘッダーの
# どこにも現れない。python-docx の doc.comments はコメントの無い文書にも空のパートを
# 作ってしまうため使わない（脚注は python-docx に読み書きの手段が無い）。
# {パート: (各項目の要素名, 場所の表示名)}
_DOCX_NOTE_PARTS = {
    "word/comments.xml": ("comment", "コメント"),
    "word/footnotes.xml": ("footnote", "脚注"),
    "word/endnotes.xml": ("endnote", "文末脚注"),
}

# 作成者名を持つ属性（名前空間を除いた名前）。コメントと変更履歴の w:author / w:initials、
# 共同編集者一覧 word/people.xml の w15:author と w15:userId（メールアドレスのことがある）。
_DOCX_PERSON_ATTRS = ("author", "initials", "userId")

_W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _docx_xml_parts(names) -> list[str]:
    return [n for n in names if n.startswith("word/") and n.endswith(".xml") and "/_rels/" not in n]


def _local_name(name: str) -> str:
    return name.rsplit("}", 1)[-1]


def _iter_docx_part_texts(source):
    """コメント・脚注の本文と作成者名を (場所の説明, 文字列) で列挙する（検査・候補検出用）"""
    import zipfile
    from lxml import etree
    if hasattr(source, "seek"):
        source.seek(0)
    try:
        with zipfile.ZipFile(source) as z:
            names = z.namelist()
            for part, (tag, label) in _DOCX_NOTE_PARTS.items():
                if part not in names:
                    continue
                root = etree.fromstring(z.read(part))
                for c in root.iter(f"{{{_W_NS}}}{tag}"):
                    cid = c.get(f"{{{_W_NS}}}id", "?")
                    for i, p in enumerate(c.iter(f"{{{_W_NS}}}p"), 1):
                        text = _paragraph_text(p)
                        if text.strip():
                            yield f"{label}{cid} 段落{i}", text
            for part in _docx_xml_parts(names):
                try:
                    root = etree.fromstring(z.read(part))
                except etree.XMLSyntaxError:
                    continue
                seen = set()
                for el in root.iter():
                    for key, val in el.attrib.items():
                        if _local_name(key) in _DOCX_PERSON_ATTRS and val.strip() and val not in seen:
                            seen.add(val)
                            yield f"作成者名({part.split('/')[-1]})", val
    except (zipfile.BadZipFile, OSError, KeyError):
        return


def _mask_docx_parts(path: Path, rules: list[MaskRule]) -> int:
    """保存済みDOCXの全パート（コメント・脚注・文末脚注・用語集 等）の段落と、作成者名の属性をマスクする"""
    import zipfile
    from lxml import etree
    try:
        with zipfile.ZipFile(path) as z:
            items = [(info, z.read(info.filename)) for info in z.infolist()]
    except (zipfile.BadZipFile, OSError):
        return 0

    targets = set(_docx_xml_parts([info.filename for info, _ in items]))
    total = 0
    changed = False
    new_items = []
    for info, data in items:
        if info.filename in targets:
            try:
                root = etree.fromstring(data)
            except etree.XMLSyntaxError:
                new_items.append((info, data))
                continue
            n = 0
            # 段落はどのパートでも洗う（コメント・脚注に加え、段落や表を丸ごと囲むコンテンツコントロール・
            # 用語集など、python-docx の段落一覧に出てこない所がある。処理済みの段落は一致しないので二重にならない）
            for p in root.iter(f"{{{_W_NS}}}p"):
                nodes = _paragraph_text_nodes(p)
                if nodes:
                    n += _replace_in_text_nodes(nodes, rules)
            n += _replace_across_paragraphs(root, f"{{{_W_NS}}}p", _paragraph_text_nodes, rules)
            n += _replace_across_table_cells(root, _W_NS, ("p",), _paragraph_text_nodes, rules)
            n += _replace_across_text_boxes(root, rules)
            for el in root.iter():
                for key, val in list(el.attrib.items()):
                    if _local_name(key) in _DOCX_PERSON_ATTRS and val:
                        new_val, k = apply_rules(val, rules)
                        if k:
                            el.set(key, new_val)
                            n += k
            if n:
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                total += n
                changed = True
        new_items.append((info, data))

    if changed:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in new_items:
                z.writestr(info, data)
    return total


def _w_on(el) -> bool:
    """w:vanish 等の入/切の書式。値が無いか 0/false/off 以外なら入"""
    if el is None:
        return False
    return el.get(f"{{{_W_NS}}}val", "true").lower() not in ("0", "false", "off")


def _docx_run_white_on_white(r, rpr, w: str) -> bool:
    """白い文字で、文字・段落・表のセル・図形のどれにも塗りが無い（白い紙の上で見えない）"""
    color = rpr.find(f"{w}color")
    if color is None or (color.get(f"{w}val") or "").upper() not in ("FFFFFF", "WHITE"):
        return False
    if rpr.find(f"{w}highlight") is not None:
        return False

    def shaded(el):
        shd = el.find(f"{w}shd") if el is not None else None
        fill = (shd.get(f"{w}fill") or "auto").upper() if shd is not None else "AUTO"
        return fill not in ("AUTO", "FFFFFF")

    if shaded(rpr):
        return False
    for a in r.iterancestors():
        tag = a.tag.rsplit("}", 1)[-1]
        if tag == "p" and shaded(a.find(f"{w}pPr")):
            return False
        if tag == "tc" and shaded(a.find(f"{w}tcPr")):
            return False
        if tag == "txbxContent":
            return False  # 図形の中（図形の塗りは別の所にあり、見えているか分からない）
    return True


def _docx_run_tiny(rpr, w: str) -> bool:
    """文字の大きさが 1pt 以下（w:sz は半ポイント単位。Word・PowerPoint で選べる最小が 1pt）"""
    for tag in ("sz", "szCs"):
        el = rpr.find(f"{w}{tag}")
        if el is not None:
            try:
                return int(el.get(f"{w}val") or "99") <= 2
            except ValueError:
                return False
    return False


def _warn_docx_hidden_text(path: Path) -> tuple[int, int]:
    """Word の隠し文字（書式・スタイルの「隠し文字」）・黒い蛍光ペン・黒い網掛けに黒い文字（黒塗りのつもりで
    塗っただけの文字）・白い紙の上の白い文字を数えて知らせる。どれも画面では読めないので見て確認する人が
    気づかないが、文字は残ってコピーで読める。取り除かない（利用者の決定 2026-12-13: 知らせるだけ）。
    戻り値: (隠し文字の数, 黒い帯の文字の数)"""
    import zipfile
    from lxml import etree
    w = f"{{{_W_NS}}}"
    with zipfile.ZipFile(path) as z:
        items = [(info, z.read(info.filename)) for info in z.infolist()]
    names = {info.filename for info, _ in items}
    hidden_styles = set()
    if "word/styles.xml" in names:
        try:
            st = etree.fromstring(dict((i.filename, d) for i, d in items)["word/styles.xml"])
            for style in st.iter(f"{w}style"):
                rpr = style.find(f"{w}rPr")
                if rpr is not None and _w_on(rpr.find(f"{w}vanish")):
                    hidden_styles.add(style.get(f"{w}styleId"))
        except etree.XMLSyntaxError:
            pass
    hidden, black, n_white, n_pic, n_tiny = 0, 0, 0, 0, 0
    doc_xml = dict((i.filename, d) for i, d in items).get("word/document.xml", b"")
    has_background = b"<w:background" in doc_xml
    for info, data in items:
        name = info.filename
        if not (name.startswith("word/") and name.endswith(".xml")) or b"<w:r" not in data and b":r>" not in data:
            continue
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            continue
        n_h = n_b = 0
        for r in root.iter(f"{w}r"):
            rpr = r.find(f"{w}rPr")
            para = next((a for a in r.iterancestors(f"{w}p")), None)
            pstyle = None
            if para is not None:
                ps = para.find(f"{w}pPr/{w}pStyle")
                pstyle = ps.get(f"{w}val") if ps is not None else None
            rstyle = rpr.find(f"{w}rStyle").get(f"{w}val") if rpr is not None and rpr.find(f"{w}rStyle") is not None else None
            is_hidden = ((rpr is not None and _w_on(rpr.find(f"{w}vanish")))
                         or rstyle in hidden_styles or pstyle in hidden_styles)
            if rpr is not None and rpr.find(f"{w}vanish") is not None and not _w_on(rpr.find(f"{w}vanish")):
                is_hidden = False  # スタイルの隠し文字を、この文字だけ解除している
            is_black = False
            if rpr is not None and not is_hidden:
                color = rpr.find(f"{w}color")
                hl = rpr.find(f"{w}highlight")
                shd = rpr.find(f"{w}shd")
                if color is not None and (color.get(f"{w}val") or "").upper() == "000000":
                    is_black = ((hl is not None and hl.get(f"{w}val") == "black")
                                or (shd is not None and (shd.get(f"{w}fill") or "").upper() == "000000"))
            if not (is_hidden or is_black):
                if rpr is not None and _docx_run_white_on_white(r, rpr, w) and not has_background:
                    n_white += sum(len((t.text or "").strip()) for t in r.iter(f"{w}t"))
                elif rpr is not None and _docx_run_tiny(rpr, w):  # 1pt 以下の文字（105周目）
                    n_tiny += sum(len("".join((t.text or "").split())) for t in r.iter(f"{w}t"))
                continue
            # 取り除かずに数えて知らせる（利用者の決定 2026-12-13: 見えない文字は知らせるだけ）
            if is_hidden:  # 隠し文字にした画像（画像の中の文字は自動ではマスクされない）
                n_pic += sum(1 for el in r.iter(f"{w}drawing", f"{w}pict", f"{w}object"))
            for t in r.iter(f"{w}t"):
                if not t.text:
                    continue
                if is_hidden:
                    n_h += len(t.text.strip())
                else:
                    n_b += sum(1 for c in t.text if not c.isspace())
        hidden += n_h
        black += n_b
    if hidden:
        _warn(f"Word の隠し文字（画面・印刷に出ない文字。{hidden}文字）があります。中の文字もマスクの対象ですが、"
              "見て確認できないので、マスクする値の入力し忘れが無いか候補の一覧で確かめてください")
    if n_pic:
        _warn(f"Word の隠し文字にした画像（画面・印刷に出ない画像。{n_pic}枚）があります。画像の中の文字は自動では"
              "マスクされず、見て確認もできないので、見せられない内容があればその画像を選んで塗りつぶしてください")
    if n_white:
        _warn(f"白い文字（白い紙の上で見えない文字。{n_white}文字）があります。中の文字もマスクの対象ですが、"
              "見て確認できないので、マスクする値の入力し忘れが無いか候補の一覧で確かめてください")
    if n_tiny:
        _warn(f"極めて小さい文字（1pt 以下。画面では点や線にしか見えない文字。{n_tiny}文字）があります。中の文字も"
              "マスクの対象ですが、見て確認できないので、マスクする値の入力し忘れが無いか候補の一覧で確かめてください")
    if black:
        _warn(f"黒い蛍光ペン・黒い網掛けで塗っただけの文字（{black}文字）があります。見た目は黒い帯でも文字は残り、"
              "コピーで読めます。マスクする値の入力し忘れが無いか候補の一覧で確かめてください")
    return hidden, black


def _process_paragraphs(paragraphs, rules: list[MaskRule]) -> int:
    count = 0
    for para in paragraphs:
        nodes = _paragraph_text_nodes(para._p)
        if nodes:
            count += _replace_in_text_nodes(nodes, rules)
    return count


def mask_docx(input_path: Path, output_path: Path, rules: list[MaskRule],
              image_parts: list[str] | None = None) -> int:
    try:
        from docx import Document
    except ImportError:
        sys.exit("エラー: pip install python-docx が必要です")

    shutil.copy2(input_path, output_path)
    doc = Document(str(output_path))
    total = 0

    # 本文
    total += _process_paragraphs(doc.paragraphs, rules)

    # テーブル（ネスト対応）
    def process_table(table):
        nonlocal total
        for row in table.rows:
            for cell in row.cells:
                total += _process_paragraphs(cell.paragraphs, rules)
                for nested in cell.tables:
                    process_table(nested)

    for table in doc.tables:
        process_table(table)

    # ヘッダー・フッター
    for section in doc.sections:
        total += _process_paragraphs(section.header.paragraphs, rules)
        total += _process_paragraphs(section.footer.paragraphs, rules)
        # 偶数・奇数ページのヘッダー/フッター
        for hdr in (section.even_page_header, section.first_page_header):
            total += _process_paragraphs(hdr.paragraphs, rules)
        for ftr in (section.even_page_footer, section.first_page_footer):
            total += _process_paragraphs(ftr.paragraphs, rules)

    # テキストボックス（図面の表題欄・注記等。本文段落としては拾えない）
    total += _process_paragraphs(_docx_textbox_paragraphs(doc), rules)

    doc.save(str(output_path))

    # 埋め込みファイル（Word に貼った Excel 表等）の中身と表示用画像
    total += _mask_ooxml_embedded_objects(output_path, "word/embeddings/", rules)

    # 選択されたロゴ・写真（word/media/）を塗りつぶす
    blacked, failed = _blacken_xlsx_images(output_path, image_parts)
    total += blacked
    for part in failed:
        _warn(f"画像を塗りつぶせませんでした（対応していない形式）: {part}")
    # トリミングで隠した部分を画像から切り取る（表示で隠すだけで画像には残っている）。
    # 塗りつぶしの後に行う（選んだ画像の名前のまま塗るため）
    _apply_ooxml_image_crops(output_path)

    # 校閲コメント・脚注・文末脚注と作成者名（コメント・変更履歴・共同編集者一覧）
    total += _mask_docx_parts(output_path, rules)

    # リンク先・フィールドコード（書式パターンも適用する。全パートの掃除では使わないため）
    total += _mask_ooxml_links_and_fields(output_path, rules)

    # 作成者・会社名等の文書プロパティは保存後にZIPを直接書き換える
    total += _mask_ooxml_properties(output_path, rules)

    # ファイル一覧のプレビュー画像（1ページ目を描いたもの）
    _blacken_ooxml_thumbnail(output_path)
    _drop_ooxml_printer_settings(output_path)
    _drop_ooxml_image_layers(output_path)
    _blacken_stale_renderings(output_path)
    _warn_ooxml_ink(output_path)
    _empty_opaque_ooxml_parts(output_path)

    # 最後に全パートを掃除する（個別処理が知らない場所に残った値を消す）
    # グラフ・SmartArt・図形の DrawingML の段落（書式の切れ目で分かれた値）
    total += _mask_drawingml_paragraphs(output_path, "word/", rules)
    _warn_docx_hidden_text(output_path)

    _strip_local_paths(output_path)
    total += _mask_ooxml_vector_images(output_path, rules)
    _strip_ooxml_image_metadata(output_path)
    total += _sweep_ooxml_literals(output_path, rules)
    _quote_masked_sheet_refs(output_path)  # グラフが参照する埋め込みExcelのシート名
    return total


# ---------- XLSX ----------

def _open_xlsx(source, data_only: bool = False):
    """XLSXを開く（sourceはパス、またはfile-like。file-likeは複数回開けるようseek(0)する）"""
    import openpyxl
    if hasattr(source, "seek"):
        source.seek(0)
    return openpyxl.load_workbook(source, data_only=data_only)


def _is_formula_cell(cell) -> bool:
    val = cell.value
    return cell.data_type == "f" or (isinstance(val, str) and val.startswith("="))


# ---- 図形・テキストボックス（xl/drawings/） ----
# openpyxl は図形を読み書きできず、保存時に黙って削除してしまう。そのため
# 「マスクすると図面注記や吹き出しが消えたファイルが出来上がる」状態だった。
# ZIPを直接扱い、原本の図形パートをマスクした上で出力に戻す。

# DrawingML の文字列要素。図形・グラフのタイトル等の文字はすべてここに入る。
_DRAWINGML_TEXT = re.compile(r"(<a:t(?:\s[^>]*)?>)([^<]*)(</a:t>)")

_RELS_DRAWING_TYPE = "/relationships/drawing"


def _rels_path_of(part: str) -> str:
    """パートに対応する関係定義(.rels)のパスを返す"""
    directory, name = part.rsplit("/", 1)
    return f"{directory}/_rels/{name}.rels"


def _resolve_part(base_part: str, target: str) -> str:
    """関係定義のTargetをZIP内のパスに解決する。

    Targetはパート基準の相対パス("../drawings/drawing1.xml")のこともあれば、
    パッケージ先頭からの絶対パス("/xl/worksheets/sheet1.xml")のこともある
    （openpyxlは後者で書く）。両方を扱わないとパスを取り違える。
    """
    if target.startswith("/"):
        return target.lstrip("/")
    head = base_part.rsplit("/", 1)
    segments = head[0].split("/") if len(head) > 1 else []
    for seg in target.split("/"):
        if seg == "..":
            if segments:
                segments.pop()
        elif seg not in ("", "."):
            segments.append(seg)
    return "/".join(segments)


def _parse_rels(xml: str) -> dict[str, tuple[str, str]]:
    """関係定義XMLを {Id: (Type, Target)} で返す（外部リンクは除く）"""
    rels = {}
    for tag in re.findall(r"<Relationship\b[^>]*?/?>", xml):
        rid = re.search(r'\bId="([^"]+)"', tag)
        target = re.search(r'\bTarget="([^"]+)"', tag)
        mode = re.search(r'\bTargetMode="([^"]+)"', tag)
        if rid and target and (not mode or mode.group(1) != "External"):
            rtype = re.search(r'\bType="([^"]+)"', tag)
            rels[rid.group(1)] = (rtype.group(1) if rtype else "", target.group(1))
    return rels


def _read_part(z, part: str) -> str | None:
    try:
        return z.read(part).decode("utf-8", "replace")
    except KeyError:
        return None


def _xlsx_sheets(z) -> list[tuple[str, str]]:
    """ブック内のワークシートを (シート名, ZIP内パス) でシート順に返す"""
    wb_xml = _read_part(z, "xl/workbook.xml")
    rels_xml = _read_part(z, "xl/_rels/workbook.xml.rels")
    if wb_xml is None or rels_xml is None:
        return []
    rels = _parse_rels(rels_xml)

    sheets = []
    for tag in re.findall(r"<sheet\b[^>]*?/?>", wb_xml):
        rid = re.search(r'\br:id="([^"]+)"', tag)
        name = re.search(r'\bname="([^"]+)"', tag)
        if rid and rid.group(1) in rels:
            path = _resolve_part("xl/workbook.xml", rels[rid.group(1)][1])
            sheets.append((name.group(1) if name else path, path))
    return sheets


def _sheet_drawing_parts(z, sheet_path: str) -> list[str]:
    """シートが参照している図形パートのZIP内パスを返す"""
    sheet_xml = _read_part(z, sheet_path)
    rels_xml = _read_part(z, _rels_path_of(sheet_path))
    if sheet_xml is None or rels_xml is None:
        return []
    rels = _parse_rels(rels_xml)
    parts = []
    for rid in re.findall(r'<drawing\b[^>]*?\br:id="([^"]+)"', sheet_xml):
        if rid in rels:
            parts.append(_resolve_part(sheet_path, rels[rid][1]))
    return parts


def _collect_related_parts(z, start_parts: list[str]) -> set[str]:
    """パートとそれが参照するパート（画像・グラフ等）をたどって集める"""
    names = set(z.namelist())
    collected: set[str] = set()
    queue = list(start_parts)
    while queue:
        part = queue.pop()
        if part in collected or part not in names:
            continue
        collected.add(part)
        rels_path = _rels_path_of(part)
        rels_xml = _read_part(z, rels_path)
        if rels_xml is None:
            continue
        collected.add(rels_path)
        for _, target in _parse_rels(rels_xml).values():
            queue.append(_resolve_part(part, target))
    return collected


def _iter_xlsx_drawing_texts(source):
    """XLSXの図形・テキストボックス・グラフの文字列を (場所の説明, 文字列) で列挙する"""
    import zipfile
    if hasattr(source, "seek"):
        source.seek(0)
    try:
        with zipfile.ZipFile(source) as z:
            for sheet_name, sheet_path in _xlsx_sheets(z):
                for part in sorted(_collect_related_parts(z, _sheet_drawing_parts(z, sheet_path))):
                    if not part.endswith(".xml") or "/_rels/" in part:
                        continue
                    xml = _read_part(z, part) or ""
                    for m in _DRAWINGML_TEXT.finditer(xml):
                        text = m.group(2).strip()
                        if text:
                            yield f"{sheet_name}!図形", text
    except (zipfile.BadZipFile, OSError, KeyError):
        return


def _restore_xlsx_drawings(input_path: Path, output_path: Path, rules: list[MaskRule]) -> int:
    """openpyxl が保存時に削除してしまった図形を、原本からマスクした上で出力に戻す。

    シートの対応付けはシート順で行う（openpyxl はシートの順序を保つが、
    パート名は付け直すことがあるため、パス名では対応が取れない）。
    """
    import zipfile

    try:
        with zipfile.ZipFile(input_path) as zin:
            src_sheets = _xlsx_sheets(zin)
            wanted = {i: _sheet_drawing_parts(zin, path)
                      for i, (_, path) in enumerate(src_sheets)}
            wanted = {i: parts for i, parts in wanted.items() if parts}
            if not wanted:
                return 0

            all_related: set[str] = set()
            for parts in wanted.values():
                all_related |= _collect_related_parts(zin, parts)
            src_data = {p: zin.read(p) for p in all_related}
            src_content_types = _read_part(zin, "[Content_Types].xml") or ""

        with zipfile.ZipFile(output_path) as zout:
            out_sheets = _xlsx_sheets(zout)
            out_parts = {info.filename: zout.read(info.filename) for info in zout.infolist()}
            order = [info.filename for info in zout.infolist()]
    except (zipfile.BadZipFile, OSError, KeyError):
        return 0

    total = 0

    # 図形の文字をマスクする（画像等のバイナリはそのまま戻す）
    for part, data in src_data.items():
        if part.endswith(".xml") and "/_rels/" not in part:
            xml = data.decode("utf-8", "replace")

            def repl(m, _rules=rules):
                nonlocal total
                new_text, n = apply_rules(m.group(2), _rules)
                total += n
                return f"{m.group(1)}{new_text}{m.group(3)}"

            data = _DRAWINGML_TEXT.sub(repl, xml).encode("utf-8")
        out_parts[part] = data

    # シートから図形を参照し直す
    for i, parts in wanted.items():
        if i >= len(out_sheets):
            continue
        sheet_path = out_sheets[i][1]
        if sheet_path not in out_parts:
            continue
        sheet_xml = out_parts[sheet_path].decode("utf-8", "replace")
        rels_path = _rels_path_of(sheet_path)
        rels_xml = out_parts.get(rels_path, b"").decode("utf-8", "replace") or (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            "</Relationships>"
        )

        # openpyxl が独自に書いた図形参照は取り除く（原本の図形で置き換えるため。
        # 1シートに <drawing> は1つしか置けない）
        sheet_xml = re.sub(r"<drawing\b[^>]*?/>", "", sheet_xml)
        rels_xml = re.sub(
            r'<Relationship\b(?=[^>]*?Type="[^"]*%s")[^>]*?/>' % re.escape(_RELS_DRAWING_TYPE),
            "", rels_xml)

        used_ids = set(re.findall(r'\bId="([^"]+)"', rels_xml))
        n = 1
        while f"rIdDrawing{n}" in used_ids:
            n += 1
        new_id = f"rIdDrawing{n}"

        target = "../" + parts[0].split("/", 1)[1] if parts[0].startswith("xl/") else parts[0]
        rels_xml = rels_xml.replace(
            "</Relationships>",
            f'<Relationship Id="{new_id}" Type="http://schemas.openxmlformats.org'
            f'{_RELS_DRAWING_TYPE}" Target="{target}"/></Relationships>')

        # <drawing> は </worksheet> の直前（スキーマ上ほぼ最後）に置く。
        # r: 接頭辞は要素自身で宣言する。openpyxl はルートではなく各要素に xmlns:r を
        # 書くため、取り除いた <drawing> の宣言に頼ると接頭辞が未定義になり、
        # メモ付きシート（<legacyDrawing xmlns:r=...> が残る）で壊れたXMLを出力していた。
        sheet_xml = sheet_xml.replace(
            "</worksheet>",
            '<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
            f' r:id="{new_id}"/></worksheet>')

        out_parts[sheet_path] = sheet_xml.encode("utf-8")
        out_parts[rels_path] = rels_xml.encode("utf-8")

    # 戻したパートの種類を宣言する（宣言が無いとExcelが破損として扱う）
    ct = out_parts.get("[Content_Types].xml", b"").decode("utf-8", "replace")
    if ct:
        for part in sorted(src_data):
            if "/_rels/" in part:
                continue
            if f'PartName="/{part}"' in ct:
                continue
            m = re.search(r'<Override\b[^>]*?PartName="/%s"[^>]*?/>' % re.escape(part),
                          src_content_types)
            if m:
                ct = ct.replace("</Types>", m.group(0) + "</Types>")
                continue
            ext = part.rsplit(".", 1)[-1].lower()
            if f'Extension="{ext}"' not in ct:
                d = re.search(r'<Default\b[^>]*?Extension="%s"[^>]*?/>' % re.escape(ext),
                              src_content_types)
                if d:
                    ct = ct.replace("</Types>", d.group(0) + "</Types>")
        out_parts["[Content_Types].xml"] = ct.encode("utf-8")

    remaining = [p for p in out_parts if p not in order]
    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as z:
        for part in order + sorted(remaining):
            z.writestr(part, out_parts[part])
    return total


# ---- 図形として貼られた画像（xl/media/） ----
# ロゴ・写真・図面のスクリーンショットは文字ではないためテキスト置換では消えない。
# PDF と同じように、利用者が選んだものを塗りつぶす。

def _blacken_image_bytes(data: bytes) -> bytes | None:
    """画像を同じ形式・同じ画素数の黒画像に差し替えたバイト列を返す。

    形式と寸法を変えないことで、シート上の配置やパートの種類宣言が
    そのまま通る。形式を読み書きできない場合(EMF/WMF等のベクタ形式)は
    None を返し、呼び出し側で「塗れなかった」ものとして扱う。
    """
    if data[:2] == b"\x1f\x8b":  # EMZ/WMZ（gzip で圧縮したEMF/WMF）
        import gzip
        try:
            inner = _blacken_image_bytes(gzip.decompress(data))
        except OSError:
            return None
        return gzip.compress(inner) if inner is not None else None
    if _looks_like_svg(data):
        return _black_svg(data)
    if _vector_kind(data) == "EMF":
        return _black_emf(data)
    if _vector_kind(data) == "WMF":
        return _black_wmf(data)
    try:
        from PIL import Image
    except ImportError:
        return None
    import io

    try:
        with Image.open(io.BytesIO(data)) as im:
            fmt, size, mode = im.format, im.size, im.mode
        if not fmt:
            return None
        out_mode = "RGBA" if mode in ("RGBA", "LA", "PA") else "RGB"
        fill = (0, 0, 0, 255) if out_mode == "RGBA" else (0, 0, 0)
        buf = io.BytesIO()
        Image.new(out_mode, size, fill).save(buf, format=fmt)
        return buf.getvalue()
    except Exception:
        return None


# ---- EMF/WMF（Officeに貼ったExcelの表・Visio図などのベクタ画像） ----
# Pillow では描けないので、同じ大きさの「黒い四角を1つ描くだけ」の画像を一から作る。
# 元の文字・図形・説明文（EMFの見出しにはアプリ名や文書名が入ることがある）は引き継がない。

def _vector_kind(data: bytes) -> str | None:
    import struct
    if len(data) >= 44 and struct.unpack("<I", data[:4])[0] == 1 and data[40:44] == b" EMF":
        return "EMF"
    if data[:4] == b"\xd7\xcd\xc6\x9a":  # placeable WMF
        return "WMF"
    if len(data) >= 18 and struct.unpack("<HHH", data[:6]) in ((1, 9, 0x0300), (2, 9, 0x0300), (1, 9, 0x0100), (2, 9, 0x0100)):
        return "WMF"
    return None


def _black_emf(data: bytes) -> bytes | None:
    import struct
    try:
        bounds = struct.unpack("<4i", data[8:24])
        frame = struct.unpack("<4i", data[24:40])
        device = struct.unpack("<2i", data[72:80])
        mm = struct.unpack("<2i", data[80:88])
    except struct.error:
        return None
    l, t, r, b = bounds
    if r <= l or b <= t:  # 大きさが入っていなければ frame（0.01mm単位）から計算する
        fl, ft, fr, fb = frame
        if fr > fl and fb > ft and mm[0] > 0 and mm[1] > 0:
            sx, sy = device[0] / (mm[0] * 100), device[1] / (mm[1] * 100)
            l, t, r, b = int(fl * sx), int(ft * sy), int(fr * sx), int(fb * sy)
        else:
            l, t, r, b = 0, 0, 100, 100
    select_brush = struct.pack("<III", 37, 12, 0x80000004)  # 黒い塗り（BLACK_BRUSH）
    select_pen = struct.pack("<III", 37, 12, 0x80000007)    # 黒い線（BLACK_PEN）
    rect = struct.pack("<II4i", 43, 24, l, t, r, b)
    eof = struct.pack("<IIIII", 14, 20, 0, 16, 20)
    body = select_brush + select_pen + rect + eof
    header = struct.pack("<II4i4iIIIIHHIIIii ii", 1, 88, l, t, r, b, *frame,
                         0x464D4520, 0x10000, 88 + len(body), 5, 1, 0, 0, 0, 0,
                         device[0], device[1], mm[0], mm[1])
    return header + body


def _black_wmf(data: bytes) -> bytes | None:
    import struct
    if data[:4] == b"\xd7\xcd\xc6\x9a":
        left, top, right, bottom, inch = struct.unpack("<hhhhH", data[6:16])
    else:  # 見出しの無いWMF: 大きさが分からないので標準の大きさにする
        left, top, right, bottom, inch = 0, 0, 1000, 1000, 1440
    if right <= left or bottom <= top:
        left, top, right, bottom = 0, 0, 1000, 1000
    inch = inch or 1440
    apm = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, left, top, right, bottom, inch, 0)
    chk = 0
    for (w,) in struct.iter_unpack("<H", apm):
        chk ^= w
    apm += struct.pack("<H", chk)
    records = [
        struct.pack("<IHhh", 5, 0x020B, top, left),                        # SETWINDOWORG(y, x)
        struct.pack("<IHhh", 5, 0x020C, bottom - top, right - left),       # SETWINDOWEXT(h, w)
        struct.pack("<IHHIH", 7, 0x02FC, 0, 0x00000000, 0),               # 黒の塗り
        struct.pack("<IHH", 4, 0x012D, 0),                                 # 塗りを選ぶ
        struct.pack("<IHhhhh", 7, 0x041B, bottom, right, top, left),       # 四角
        struct.pack("<IH", 3, 0x0000),                                     # 終わり
    ]
    body = b"".join(records)
    header = struct.pack("<HHHIHIH", 1, 9, 0x0300, 9 + len(body) // 2, 1, 7, 0)
    return apm + header + body


def _looks_like_svg(data: bytes) -> bool:
    head = data[:2048].lstrip().lower()
    return head.startswith(b"<svg") or (head.startswith(b"<?xml") and b"<svg" in head)


def _black_svg(data: bytes) -> bytes | None:
    """SVG を同じ大きさ（width/height/viewBox）の真っ黒な四角だけの SVG に差し替える。
    元の図形・文字は一切引き継がない"""
    m = re.search(rb"<svg\b[^>]*>", data, re.I)
    if not m:
        return None
    tag = m.group(0).decode("utf-8", "replace")
    keep = []
    for name in ("width", "height", "viewBox"):
        a = re.search(r"\s" + name + r"\s*=\s*(\"([^\"]*)\"|'([^']*)')", tag)
        if a:
            value = a.group(2) if a.group(2) is not None else a.group(3)
            if re.fullmatch(r"[0-9.\s%a-zA-Z,+-]*", value):  # 寸法以外の文字は持ち込まない
                keep.append(f'{name}="{value}"')
    vb = re.search(r'viewBox="([^"]*)"', " ".join(keep))
    if vb:
        nums = vb.group(1).replace(",", " ").split()
        rect = (f'<rect x="{nums[0]}" y="{nums[1]}" width="{nums[2]}" height="{nums[3]}" fill="#000000"/>'
                if len(nums) == 4 else '<rect width="100%" height="100%" fill="#000000"/>')
    else:
        rect = '<rect width="100%" height="100%" fill="#000000"/>'
    return (f'<svg xmlns="http://www.w3.org/2000/svg" {" ".join(keep)}>{rect}</svg>').encode("utf-8")


# 利用者が選んで塗りつぶせる画像の置き場所（XLSX・PPTX・DOCX）
OOXML_MEDIA_PREFIXES = ("xl/media/", "ppt/media/", "word/media/")


def _ooxml_rel_targets(z, part: str) -> dict[str, str]:
    """パートの関連付け（rId → ZIP内パス）"""
    import posixpath
    from lxml import etree
    d, base = posixpath.split(part)
    rels_name = posixpath.join(d, "_rels", base + ".rels")
    try:
        root = etree.fromstring(z.read(rels_name))
    except (KeyError, etree.XMLSyntaxError):
        return {}
    out = {}
    for rel in root:
        if rel.get("TargetMode") == "External":
            continue
        target = rel.get("Target") or ""
        path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(d, target))
        out[rel.get("Id")] = path
    return out


def _ooxml_svg_pairs(z) -> dict[str, set[str]]:
    """SVG本体とPNG代替画像の組（Office 365 が SVG を貼ると両方を持ち、新しい Office は
    SVG を、古い Office は PNG を表示する）。片方だけ塗るともう片方が見えてしまう"""
    from lxml import etree
    pairs: dict[str, set[str]] = {}
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    for name in z.namelist():
        if not name.endswith(".xml") or "/_rels/" in name:
            continue
        data = z.read(name)
        if b"svgBlip" not in data:
            continue
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            continue
        rels = None
        for blip in root.iter(f"{{{_A_NS}}}blip"):
            svgs = [e for e in blip.iter() if isinstance(e.tag, str) and e.tag.endswith("}svgBlip")]
            if not svgs:
                continue
            if rels is None:
                rels = _ooxml_rel_targets(z, name)
            group = {rels.get(blip.get(f"{{{r_ns}}}embed"))}
            group |= {rels.get(e.get(f"{{{r_ns}}}embed")) for e in svgs}
            group.discard(None)
            for member in group:
                pairs.setdefault(member, set()).update(group - {member})
    return pairs


def _xlsx_media_parts(z) -> list[str]:
    """ブック・プレゼン内の画像パートのZIP内パスを返す"""
    return sorted(n for n in z.namelist()
                  if n.startswith(OOXML_MEDIA_PREFIXES) and not n.endswith("/"))


def extract_xlsx_images(source) -> list[dict]:
    """XLSX内の画像を抽出してbase64サムネイル付きで返す。

    識別子は xl/media/... のパス（PDFのxrefに相当）。
    塗りつぶせない形式は maskable=False で返し、画面側で区別できるようにする。
    """
    import zipfile
    if hasattr(source, "seek"):
        source.seek(0)

    try:
        from PIL import Image
    except ImportError:
        return []
    import base64
    import io

    result = []
    try:
        with zipfile.ZipFile(source) as z:
            for part in _xlsx_media_parts(z):
                data = z.read(part)
                entry = {"part": part, "width": 0, "height": 0,
                         "thumbnail": "", "maskable": False}
                plain = data
                if data[:2] == b"\x1f\x8b":
                    import gzip
                    try:
                        plain = gzip.decompress(data)
                    except OSError:
                        pass
                vector = "SVG" if _looks_like_svg(plain) else _vector_kind(plain)
                if vector:
                    # SVG・EMF・WMF は Pillow で描けないので、塗れることだけ示す（画面では形式名の枠）
                    entry["maskable"] = _blacken_image_bytes(data) is not None
                    entry["format"] = vector
                    result.append(entry)
                    continue
                try:
                    with Image.open(io.BytesIO(data)) as im:
                        entry["width"], entry["height"] = im.size
                        thumb = im.convert("RGBA" if im.mode in ("RGBA", "LA", "PA") else "RGB")
                        thumb.thumbnail((120, 120))
                        buf = io.BytesIO()
                        thumb.save(buf, format="PNG")
                    entry["thumbnail"] = "data:image/png;base64," + base64.b64encode(buf.getvalue()).decode()
                    entry["maskable"] = _blacken_image_bytes(data) is not None
                except Exception:
                    pass
                result.append(entry)
    except (zipfile.BadZipFile, OSError):
        return []
    return result


_BLIPFILL = re.compile(r"<((?:\w+:)?blipFill)\b[^>]*>.*?</\1>", re.S)
_SRC_RECT = re.compile(r"<a:srcRect\b([^>]*?)/>")
_VML_IMAGEDATA = re.compile(r"<v:imagedata\b[^>]*>")
_VML_CROP_ATTR = re.compile(r'\bcrop(left|top|right|bottom)="(-?\d+f|-?[\d.]+)"')
_VML_CROP_ATTR_FULL = re.compile(r'\s+crop(?:left|top|right|bottom)="[^"]*"')
_REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"


def _apply_ooxml_image_crops(path: Path) -> int:
    """トリミング（a:srcRect）した画像を、切り抜いた形に切り詰める。

    トリミングは表示の上で端を隠すだけで、ファイルの中の画像は元のまま残る（取り出す・トリミングを
    戻すだけで見える）。切り抜くたびに切り詰めた画像を新しい部品として作って差し替え、表示の切り抜きは
    外す。元の画像は、切り抜かずに使っている所が無ければ取り除く。
    """
    import io
    import posixpath
    import zipfile
    from PIL import Image
    with zipfile.ZipFile(path) as z:
        infos = z.infolist()
        parts = {i.filename: z.read(i.filename) for i in infos}
    order = [i.filename for i in infos]
    cropped, failed, touched = 0, [], set()
    new_parts: dict[str, bytes] = {}
    rel_add: dict[str, list[str]] = {}

    for name in list(order):
        if not name.endswith(".xml") or "/_rels/" in name or (b"srcRect" not in parts[name]
                                                               and b"imagedata" not in parts[name]):
            continue
        xml = parts[name].decode("utf-8")
        rels = _rel_targets_in(parts, name)
        d, base = posixpath.split(name)

        def crop_block(m):
            block = m.group(0)
            rect = _SRC_RECT.search(block)
            em = re.search(r'\br:embed="([^"]+)"', block)
            if not rect or not em:
                return block
            vals = {k: max(0, int(v)) for k, v in re.findall(r'\b([ltrb])="(-?\d+)"', rect.group(1))}
            if not any(vals.values()):
                return block
            target = rels.get(em.group(1))
            if not target or target not in parts:
                return block
            if "svgBlip" in block:
                failed.append(target)
                return block
            rid = crop_to_part(target, vals)
            if not rid:
                return block
            block = block[:em.start(1)] + rid + block[em.end(1):]
            return _SRC_RECT.sub("<a:srcRect/>", block, count=1)

        def vml_block(m):
            # 古い形式の図（VML。Word の互換モード・テキストボックス内の図等）のトリミング:
            # cropleft="32768f"（65536 分の 1 単位）や cropleft="0.5"（割合）
            block = m.group(0)
            em = re.search(r'\br:id="([^"]+)"', block)
            vals = {}
            for side, v in _VML_CROP_ATTR.findall(block):
                frac = int(v[:-1]) / 65536 if v.endswith("f") else float(v)
                vals[side[0]] = max(0, round(frac * 100000))
            if not em or not any(vals.values()):
                return block
            target = rels.get(em.group(1))
            if not target or target not in parts:
                return block
            rid = crop_to_part(target, vals)
            if not rid:
                return block
            block = block[:em.start(1)] + rid + block[em.end(1):]
            return _VML_CROP_ATTR_FULL.sub("", block)

        def crop_to_part(target, vals):
            nonlocal cropped
            try:
                im = Image.open(io.BytesIO(parts[target]))
                fmt = im.format
                im.load()
            except Exception:  # noqa: BLE001 EMF/WMF 等。切り詰められない
                failed.append(target)
                return None
            w, h = im.size
            box = (round(w * vals.get("l", 0) / 100000), round(h * vals.get("t", 0) / 100000),
                   round(w * (1 - vals.get("r", 0) / 100000)), round(h * (1 - vals.get("b", 0) / 100000)))
            if box[2] - box[0] < 1 or box[3] - box[1] < 1:
                failed.append(target)
                return None
            out = im.crop(box)
            if fmt == "JPEG" and out.mode not in ("RGB", "L", "CMYK"):
                out = out.convert("RGB")
            buf = io.BytesIO()
            save_kw = {"quality": 95} if fmt == "JPEG" else {}
            out.save(buf, fmt or "PNG", **save_kw)
            stem, ext = posixpath.splitext(target)
            k = 1
            while f"{stem}_crop{k}{ext}" in parts or f"{stem}_crop{k}{ext}" in new_parts:
                k += 1
            new_name = f"{stem}_crop{k}{ext}"
            new_parts[new_name] = buf.getvalue()
            rid = f"rIdCrop{len(new_parts)}"
            rel_add.setdefault(name, []).append(
                f'<Relationship Id="{rid}" Type="{_REL_IMAGE}" '
                f'Target="{posixpath.relpath(new_name, d or ".")}"/>')
            touched.add(target)
            cropped += 1
            return rid

        new_xml = _BLIPFILL.sub(crop_block, xml)
        new_xml = _VML_IMAGEDATA.sub(vml_block, new_xml)
        if new_xml != xml:
            parts[name] = new_xml.encode("utf-8")

    if not cropped and not failed:
        return 0
    for name, rels_xml in rel_add.items():
        d, base = posixpath.split(name)
        rp = posixpath.join(d, "_rels", base + ".rels")
        text = parts[rp].decode("utf-8")
        parts[rp] = text.replace("</Relationships>", "".join(rels_xml) + "</Relationships>").encode("utf-8")
    for n, data in new_parts.items():
        parts[n] = data
        order.append(n)

    # 元の画像は、ほかに使っている所が無ければ取り除く（残すと切り抜く前の全体が残る）
    def still_used(target):
        for rp in [n for n in parts if n.endswith(".rels")]:
            owner = rp.replace("_rels/", "").rsplit(".rels", 1)[0]
            if owner not in parts:
                continue
            for rid, t in _rel_targets_in(parts, owner).items():
                if t == target and re.search(rf'="{re.escape(rid)}"', parts[owner].decode("utf-8", "ignore")):
                    return True
        return False

    for target in touched:
        if still_used(target):
            continue
        del parts[target]
        order.remove(target)
        for rp in [n for n in parts if n.endswith(".rels")]:
            text = parts[rp].decode("utf-8")
            owner_dir = posixpath.dirname(posixpath.dirname(rp))
            rel_target = posixpath.relpath(target, owner_dir or ".")
            new = re.sub(rf'<Relationship\b[^>]*Target="(?:{re.escape(rel_target)}|/{re.escape(target)})"[^>]*/>', "", text)
            if new != text:
                parts[rp] = new.encode("utf-8")

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n in order:
            z.writestr(n, parts[n])
    if cropped:
        _warn(f"トリミングで隠していた画像の外側を切り取りました（{cropped}か所。トリミングは表示で隠すだけで、"
              "画像の中には元のまま残っていたため。見た目は変わりません）")
    if failed:
        _warn("トリミングで隠した部分を切り取れない画像があります（" + ", ".join(sorted(set(failed))[:10]) +
              "。EMF・SVG 等）。画像の中には隠した部分も残っているので、必要なら画像を選んで黒塗りしてください")
    return cropped


def _blacken_xlsx_images(output_path: Path, image_parts: list[str]) -> tuple[int, list[str]]:
    """指定した画像パートを黒画像に差し替える。戻り値: (塗った枚数, 塗れなかったパート)"""
    import zipfile
    targets = set(image_parts or [])
    if not targets:
        return 0, []

    try:
        with zipfile.ZipFile(output_path) as z:
            order = [info.filename for info in z.infolist()]
            parts = {name: z.read(name) for name in order}
            pairs = _ooxml_svg_pairs(z)
    except (zipfile.BadZipFile, OSError):
        return 0, []
    # SVG本体とPNG代替画像は、どちらを選んでも両方塗る
    for t in list(targets):
        targets |= pairs.get(t, set())

    count = 0
    failed = []
    for name in list(parts):
        if name not in targets:
            continue
        blacked = _blacken_image_bytes(parts[name])
        if blacked is None:
            failed.append(name)
        else:
            parts[name] = blacked
            count += 1

    if count:
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as z:
            for name in order:
                z.writestr(name, parts[name])
    return count, failed


# 印刷ヘッダー/フッターは「奇数/偶数/先頭ページ」×「左/中央/右」で保持される
_HF_GROUPS = ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")
_HF_PARTS = ("left", "center", "right")


# ヘッダー/フッターの書式の記号（&B=太字・&I=斜体・&U/&E=下線・&S=取り消し線・&X/&Y=上付き/下付き・
# &K=文字色・&"フォント"・&数字=文字の大きさ）。値の途中に入ると（瑞穂&B野ケミカル）一致しなくなる。
# ページ番号（&P）・日付（&D）・ファイル名（&F）等は中身なので残す。&& は & そのもの
_HF_STYLE_CODE = re.compile(r'&&|&(?:[BIUESXY]|K(?:[0-9A-Fa-f]{6}|\d\d[+-]\d{3})|"[^"]*"|\d+)')


# 書式以外の記号（&P ページ番号・&D 日付・&L/&C/&R 左中右 等）
_HF_FIELD_CODE = re.compile(r"&[A-Za-z]")
_HF_TAGS = ("oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter")


def _strip_hf_style_codes(text: str) -> str:
    """見えるとおりの文字にする: 書式の記号を除き、文字の「&」（Excel は && と保存する）を1つに戻す"""
    return _HF_STYLE_CODE.sub(lambda m: "&" if m.group(0) == "&&" else "", text)


def _mask_hf_text(text: str, rules: list[MaskRule]) -> tuple[str, int]:
    """ヘッダー/フッターの文字にルールを適用する。書式の記号を除くと一致が増えるなら、
    記号を除いた形で置き換える（太字等の切り替えは失われるが、値を残さない方を優先する）。
    文字の「&」は && と保存されているので、1つに戻して照合する（「J&J商事」「R&Dセンター」）"""
    new, n = apply_rules(text, rules)
    if "&" not in new:
        return new, n
    # 書式の記号は除き、ページ番号等の記号は照合の間だけ別の字に置き換えておく（文字の & と取り違えない）
    codes: list[str] = []

    def hold(m):
        g = m.group(0)
        if g == "&&":
            return "&"
        if _HF_STYLE_CODE.fullmatch(g):
            return ""   # 書式の記号（太字 &B 等）
        if _HF_FIELD_CODE.fullmatch(g):
            codes.append(g)
            return chr(0xE000 + len(codes) - 1)
        return ""
    plain = re.sub(_HF_STYLE_CODE.pattern + "|" + _HF_FIELD_CODE.pattern, hold, new)
    new2, n2 = apply_rules(plain, rules)
    if not n2:
        return new, n
    new2 = new2.replace("&", "&&")
    for i, code in enumerate(codes):
        new2 = new2.replace(chr(0xE000 + i), code)
    return new2, n + n2


def _iter_xlsx_header_footer(ws):
    """シートの印刷ヘッダー/フッターの文字列を (場所の説明, 文字列) で列挙する"""
    for group_name in _HF_GROUPS:
        group = getattr(ws, group_name, None)
        if group is None:
            continue
        for part_name in _HF_PARTS:
            part = getattr(group, part_name, None)
            text = getattr(part, "text", None)
            if isinstance(text, str) and text.strip():
                yield f"{group_name}.{part_name}", _strip_hf_style_codes(text)


def _iter_xlsx_all_texts(source):
    """全シートの「文字列として扱えるセル値」を (シート名, セル位置, 表示テキスト, 数式か) で列挙する。

    通常の文字列セルに加え、数式セル（例: =B2&" "&C2 で氏名を結合しているセル）についても
    Excelが保存時に書き込むキャッシュ済み計算結果(data_only=True)を対象にする。数式セルは
    値を書き換えると数式が壊れるため、検出・監査の対象としては拾うが、実際の値の変更は
    mask_xlsx側でルールに一致したセルのみ行う（一致しない数式は温存する）。
    キャッシュが存在しない（一度もExcelで計算・保存されていない）場合は検出できない。
    """
    try:
        wb = _open_xlsx(source, data_only=False)
        wb_cached = _open_xlsx(source, data_only=True)
    except ImportError:
        return
    try:
        for ws in wb.worksheets:
            ws_cached = wb_cached[ws.title] if ws.title in wb_cached.sheetnames else None
            for row in _xlsx_rows(ws):
                for cell in row:
                    if _is_formula_cell(cell):
                        cached_val = ws_cached[cell.coordinate].value if ws_cached is not None else None
                        if isinstance(cached_val, str) and cached_val.strip():
                            yield ws.title, cell.coordinate, cached_val, True
                        # 数式の文字そのものと、文字列定数を連結したもの
                        # （キャッシュが無くても数式の中に書かれた値は見つかる）
                        if isinstance(cell.value, str):
                            # セル番地・数（=B2+B3 の B2）は値ではないので、検査・候補には出さない
                            yield ws.title, cell.coordinate, \
                                " ".join(c for c, ok in _formula_free_parts(cell.value) if ok), True
                            joined = _formula_string_literals(cell.value)
                            if joined.strip():
                                yield ws.title, cell.coordinate, joined, True
                    else:
                        val = cell.value
                        if isinstance(val, str) and val.strip():
                            yield ws.title, cell.coordinate, val, False
                        elif _xlsx_number_text(val):  # 数値のセル（表示形式を付けた表示も）
                            shown, more = _xlsx_shown_texts(val, cell.number_format)
                            yield ws.title, cell.coordinate, "\n".join([_xlsx_number_text(val)] + shown + more), False
                        elif val is not None and not isinstance(val, (str, bool)):  # 日付・時刻のセル
                            shown, more = _xlsx_shown_texts(val, cell.number_format)
                            if shown or more:
                                yield ws.title, cell.coordinate, "\n".join(shown + more), False
                    # セルのメモ（コメント）。セル値とは別に保持されるため
                    # セルだけ見ていると氏名が残る。
                    comment = getattr(cell, "comment", None)
                    if comment is not None and isinstance(comment.text, str) and comment.text.strip():
                        yield ws.title, f"{cell.coordinate}(メモ)", comment.text, False
            # 印刷時のヘッダー/フッター。画面上のセルには現れないが文字列として保存される。
            for where, text in _iter_xlsx_header_footer(ws):
                yield ws.title, where, text, False
            # シート名そのもの（「〇〇工業_台帳」のように客先名が入ることがある）
            if ws.title.strip():
                yield ws.title, "シート名", ws.title, False
        # 図形・テキストボックス・グラフ（openpyxl では読めないためZIPから直接読む）
        for where, text in _iter_xlsx_drawing_texts(source):
            yield where, "図形テキスト", text, False
        # 外部リンクの飛び先（セルのハイパーリンク mailto: 等）
        for where, text in _iter_ooxml_link_texts(source):
            yield "(ブック)", where, text, False
        # 作成者・会社名等の文書プロパティ
        for where, text in _iter_ooxml_property_texts(source):
            yield "(ブック)", where, text, False
    finally:
        wb.close()
        wb_cached.close()


def extract_xlsx_text(source) -> str:
    """XLSXの全シートの文字列（数式セルはキャッシュ済み計算結果を含む）を改行区切りで抽出する
    （sourceはパスまたはfile-like）"""
    return "\n".join(val for _, _, val, _ in _iter_xlsx_all_texts(source))


def scan_xlsx_candidates(source, extra_patterns: list[dict] | None = None) -> list[dict]:
    """XLSXの文字列セルからマスク候補を検出して返す（見出しが「担当」「客先」の列の値も）"""
    import openpyxl
    if hasattr(source, "seek"):
        source.seek(0)
    found = scan_text_candidates(extract_xlsx_text(source), extra_patterns)
    try:
        if hasattr(source, "seek"):
            source.seek(0)
        wb = openpyxl.load_workbook(source, read_only=True, data_only=True)
        for ws in wb.worksheets:
            rows = [[c if isinstance(c, str) else None for c in r] for r in ws.iter_rows(values_only=True, max_row=5000)]
            have = {f["value"] for f in found}
            found += [f for f in table_column_candidates(rows) if f["value"] not in have]
    except Exception:
        pass
    return found


# ---- 数式セル ----

_FORMULA_STRING = re.compile(r'"((?:[^"]|"")*)"')


def _formula_string_literals(formula: str) -> str:
    """数式中の文字列定数を連結したもの（="山田"&"工業株式会社" → 山田工業株式会社）"""
    return "".join(m.group(1).replace('""', '"') for m in _FORMULA_STRING.finditer(formula))


def _mask_formula_cell(cell, ws_cached, rules: list[MaskRule]) -> int:
    """数式セルをマスクする。機密を数式経由で再現させないことを、数式を保つことより優先する。

    1. 計算結果（Excelが保存したキャッシュ）が一致 → マスク後の文字列で数式ごと置き換える
    2. 数式の文字列定数を連結すると一致（="山田"&"工業株式会社" のように分割、かつ
       一度も計算・保存されておらずキャッシュが無い） → 連結結果をマスクした文字列で置き換える
    3. 数式の文字に値がそのまま書かれている（=IF(A1="山田工業株式会社",...)）
       → 数式の中の値だけを置き換え、数式は残す
    """
    formula = cell.value if isinstance(cell.value, str) else None
    cached_val = ws_cached[cell.coordinate].value if ws_cached is not None else None
    if isinstance(cached_val, str) and cached_val:
        new_val, n = apply_rules(cached_val, rules)
        if n:
            cell.value = new_val
            return n
    if formula is None:
        return 0
    joined = _formula_string_literals(formula)
    new_formula, n = apply_rules_formula(formula, rules)
    if n:
        cell.value = new_formula
        return n
    if joined:
        new_joined, n = apply_rules(joined, rules)
        if n:
            cell.value = new_joined
            return n
    return 0


# 数式を持つ要素（セルの数式・名前の定義・グラフの参照・入力規則・条件付き書式）
_XLSX_FORMULA_ELEM = re.compile(
    r"(<(?:\w+:)?(?:f|definedName|formula|formula1|formula2)\b[^>]*>)([^<]*)(</(?:\w+:)?(?:f|definedName|formula|formula1|formula2)>)")
# 引用符の無いシート参照のうち、置き換えたラベル（《…》）を含むもの
_UNQUOTED_MASKED_SHEET = re.compile(
    r"(?<![\w'\]])([^\s'\"!=(),;:&+\-*/<>^{}\[\]]*《[^》]*》[^\s'\"!=(),;:&+\-*/<>^{}\[\]]*)!")


def _sheet_ref_pattern(old: str) -> re.Pattern:
    """シート名 old への参照（'旧名'! と、記号の無い名前なら引用符なしの 旧名!）"""
    quoted = "'" + re.escape(old.replace("'", "''")) + "'"
    if re.fullmatch(r"[^\W\d][\w.]*", old):
        return re.compile(rf"(?:{quoted}|(?<![\w'\].]){re.escape(old)})(?=!)")
    return re.compile(rf"{quoted}(?=!)")


def _rewrite_zip_xml(path: Path, fix, only=lambda name: True) -> int:
    import zipfile
    changed = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if name.endswith(".xml") and only(name):
                xml = z.read(name).decode("utf-8", "replace")
                new = fix(name, xml)
                if new != xml:
                    changed[name] = new.encode("utf-8")
    if changed:
        with zipfile.ZipFile(path) as z:
            items = [(info, changed.get(info.filename) or z.read(info.filename)) for info in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in items:
                z.writestr(info, data)
    return len(changed)


def _rename_xlsx_sheet_refs(path: Path, renamed: dict[str, str]) -> int:
    """名前を変えたシートへの参照を新しい名前に付け替える"""
    import html as _html
    if not renamed:
        return 0
    pats = [(_sheet_ref_pattern(old), "'" + new.replace("'", "''") + "'") for old, new in renamed.items()]

    def fix_text(text: str) -> str:
        for pat, repl in pats:
            text = pat.sub(lambda m: repl, text)
        return text

    def esc(t: str) -> str:
        return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")

    def fix(name, xml):
        xml = _XLSX_FORMULA_ELEM.sub(lambda m: m.group(1) + esc(fix_text(_html.unescape(m.group(2)))) + m.group(3), xml)
        # リンク先の場所（location="'旧名'!A1"）・ピボットの元データ（sheet="旧名"）
        xml = re.sub(r'(\slocation=")([^"]*)(")',
                     lambda m: m.group(1) + _html.escape(fix_text(_html.unescape(m.group(2)))) + m.group(3), xml)
        for old, new in renamed.items():
            xml = xml.replace(f' sheet="{_html.escape(old)}"', f' sheet="{_html.escape(new)}"')
        return xml
    return _rewrite_zip_xml(path, fix, lambda n: n.startswith("xl/") or "/charts/" in n)


_XLSX_RULE_FORMULA_ELEM = re.compile(
    r"(<(?:\w+:)?(?:formula|formula1|formula2|definedName)\b[^>]*>)([^<]*)"
    r"(</(?:\w+:)?(?:formula|formula1|formula2|definedName)>)")  # 名前の定義の中の文字列も（131周目）


def _mask_xlsx_rule_formula_strings(path: Path, rules: list[MaskRule]) -> int:
    """入力規則・条件付き書式の式の中の文字列（"…" で囲んだ所）に全ルールを当てる。
    一覧の選択肢（"090-1234-5678,他"）は人が書いた文字で、書式パターンの値が残っていた"""
    import html as _html
    count = [0]

    def fix_str(m):
        inner = m.group(1).replace('""', '"')
        new, k = apply_rules(inner, rules)
        if not k:
            return m.group(0)
        count[0] += k
        return '"' + new.replace('"', '""') + '"'

    def fix(name, xml):
        return _XLSX_RULE_FORMULA_ELEM.sub(
            lambda m: m.group(1) + _html.escape(re.sub(r'"((?:[^"]|"")*)"', fix_str, _html.unescape(m.group(2))),
                                                quote=False) + m.group(3), xml)
    if rules:
        _rewrite_zip_xml(path, fix, lambda n: n.startswith("xl/worksheets/") or n == "xl/workbook.xml")
    return count[0]


def _quote_masked_sheet_refs(path: Path) -> int:
    """シート名の客先名を《マスク》にすると、参照が =《マスク》_台帳!A1 と引用符なしになり、
    記号を含むシート名は引用符が要るため数式エラーになる。'《マスク》_台帳'!A1 に直す"""
    import html as _html
    import zipfile

    def fix_elem(m):
        text = _html.unescape(m.group(2))
        fixed = _UNQUOTED_MASKED_SHEET.sub(r"'\1'!", text)
        if fixed == text:
            return m.group(0)
        return m.group(1) + fixed.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;") + m.group(3)

    changed = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if (name.startswith("xl/") or "/charts/" in name) and name.endswith(".xml"):
                xml = z.read(name).decode("utf-8")
                new = _XLSX_FORMULA_ELEM.sub(fix_elem, xml)
                if new != xml:
                    changed[name] = new.encode("utf-8")
    if changed:
        with zipfile.ZipFile(path) as z:
            items = [(info, changed.get(info.filename) or z.read(info.filename)) for info in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in items:
                z.writestr(info, data)
    return len(changed)


_DEFINED_NAME_ATTR = re.compile(r'(<(?:\w+:)?definedName\b[^>]*?\sname=")([^"]*)(")')
# テーブル（リスト）の開始タグと、その name / displayName 属性（列の tableColumn は対象外）
_TABLE_TAG = re.compile(r'<(?:\w+:)?table\b[^>]*>')
_TABLE_NAME_ATTR = re.compile(r'(\s(?:name|displayName)=")([^"]*)(")')


def _valid_name_char(ch: str) -> bool:
    import unicodedata
    return unicodedata.category(ch)[0] in "LN" or ch in "_.\\"


def _xlsx_uniquify_masked_names(wb, rules: list[MaskRule]) -> int:
    """マスクで書き換わる「表の列の名前」と「名前の定義」を、先に重ならない名前に付け替える。
    別々の名前（早乙女遥人・霧島太郎）がどちらも《マスク》になると、表の列名・名前の定義が重複し、
    Excel が「問題が見つかりました」と修復を求める。数式（=SUM(表[早乙女遥人])）もどの列か分からなくなる。
    2つ目からは連番を付け（《マスク》2）、見出しのセルと数式の参照も同じ名前に直す"""
    col_map: dict[str, str] = {}
    name_map: dict[str, str] = {}
    total = 0
    tables = [(ws, t) for ws in wb.worksheets for t in getattr(ws, "tables", {}).values()]
    used = {c.name for _, t in tables for c in (t.tableColumns or []) if isinstance(c.name, str)}
    for ws, t in tables:
        try:
            from openpyxl.utils.cell import range_boundaries
            min_col, min_row, _, _ = range_boundaries(t.ref)
        except Exception:  # noqa: BLE001
            continue
        for i, col in enumerate(t.tableColumns or []):
            old = col.name
            if not isinstance(old, str) or not old:
                continue
            if old not in col_map:
                masked, n = apply_rules(old, rules)
                if not n:
                    continue
                new, k = masked, 2
                while new in used or new in col_map.values():
                    new, k = f"{masked}{k}", k + 1
                col_map[old] = new
                total += n
            col.name = col_map[old]
            if t.headerRowCount is None or t.headerRowCount:
                ws.cell(row=min_row, column=min_col + i).value = col_map[old]  # 見出しのセルは列の名前と同じでないと壊れる

    scopes = [wb.defined_names] + [ws.defined_names for ws in wb.worksheets if getattr(ws, "defined_names", None)]
    taken = {n for sc in scopes for n in sc} | {t.displayName for _, t in tables if t.displayName}
    for sc in scopes:
        for old in list(sc):
            if old.startswith("_xlnm."):
                continue
            masked, n = apply_rules(old, rules)
            if not n:
                continue
            if old not in name_map:
                base = "".join(ch for ch in masked if _valid_name_char(ch)) or "名前"
                if not (base[0] in "_\\" or base[0].isalpha()):
                    base = "_" + base
                if re.fullmatch(r"(?i)[a-z]{1,3}\d+|r\d*c\d*|[rc]", base):
                    base = "_" + base
                new, k = base, 2
                while new in taken or new in name_map.values():
                    new, k = f"{base}_{k}", k + 1
                name_map[old] = new
                total += n
            dn = sc.pop(old)
            dn.name = name_map[old]
            sc[name_map[old]] = dn
    if not col_map and not name_map:
        return 0

    names = sorted(name_map, key=len, reverse=True)

    def swap(text: str) -> str:
        for old, new in col_map.items():
            text = text.replace(f"[{old}]", f"[{new}]")
        for old in names:
            text = text.replace(old, name_map[old])
        return text

    for ws in wb.worksheets:
        for row in _xlsx_rows(ws):
            for cell in row:
                if _is_formula_cell(cell) and isinstance(cell.value, str):
                    fixed = swap(cell.value)
                    if fixed != cell.value:
                        cell.value = fixed
    for sc in scopes:
        for dn in sc.values():
            if isinstance(dn.attr_text, str):
                dn.attr_text = swap(dn.attr_text)
    return total


def _warn_xlsx_lost_details(input_path: Path, output_path: Path) -> None:
    """保存し直しで黙って変わるものを知らせる: セルの一部だけに付けた書式・シートの拡張部分（extLst）"""
    import zipfile
    try:
        with zipfile.ZipFile(input_path) as zi, zipfile.ZipFile(output_path) as zo:
            sheets_in = [n for n in zi.namelist() if n.startswith("xl/worksheets/") and n.endswith(".xml")]
            sheets_out = [n for n in zo.namelist() if n.startswith("xl/worksheets/") and n.endswith(".xml")]
            rich_pat = re.compile(rb"<(?:\w+:)?r>\s*<(?:\w+:)?rPr\b")
            rich = sum(len(rich_pat.findall(zi.read(n))) for n in sheets_in + [
                n for n in zi.namelist() if n == "xl/sharedStrings.xml"])
            rich_out = sum(len(rich_pat.findall(zo.read(n))) for n in sheets_out + [
                n for n in zo.namelist() if n == "xl/sharedStrings.xml"])
            ext_in = sum(zi.read(n).count(b"<extLst") for n in sheets_in)
            ext_out = sum(zo.read(n).count(b"<extLst") for n in sheets_out)
    except Exception:  # noqa: BLE001
        return
    if rich > rich_out:
        _warn("セルの文字の一部だけに付けた書式（上付き・下付き・色・太字・取り消し線）は、出力では無くなり、"
              "セル全体の書式になります（例: 「m²」の上付きが「m2」になります。文字は変わりません）")
    if ext_in > ext_out:
        _warn("シートの拡張部分（新しい形式の入力規則・条件付き書式・スパークライン等）が、保存し直すときに出力から"
              "無くなりました（マスクではなく欠落です。必要なら元のファイルで確認してください）")


def _fix_masked_defined_names(path: Path) -> int:
    """名前の定義（鈴木一郎_単価）の値を《マスク》にすると、《》は名前に使えない文字なので、
    その名前と、名前を使う数式（=《マスク》_単価*2）がエラーになる。使えない文字を除いた
    名前（マスク_単価）に付け替え、数式の参照も同じ名前に直す。
    テーブル（リスト）の名前も同じ決まりの名前で、数式から =SUM(鈴木一郎_台帳[数量]) と参照されるので同様に直す"""
    import html as _html
    import zipfile

    with zipfile.ZipFile(path) as z:
        if "xl/workbook.xml" not in z.namelist():
            return 0
        wb_xml = z.read("xl/workbook.xml").decode("utf-8")
        table_parts = {n: z.read(n).decode("utf-8") for n in z.namelist()
                       if n.startswith("xl/tables/") and n.endswith(".xml")}
    existing = {_html.unescape(m.group(2)) for m in _DEFINED_NAME_ATTR.finditer(wb_xml)}
    for xml in table_parts.values():
        tag = _TABLE_TAG.search(xml)
        if tag:
            existing |= {_html.unescape(m.group(2)) for m in _TABLE_NAME_ATTR.finditer(tag.group(0))}
    rename = {}
    for old in sorted(existing):
        if all(_valid_name_char(ch) for ch in old) and old and (
                _valid_name_char(old[0]) and not old[0].isdigit() and old[0] != "."):
            continue
        base = "".join(ch for ch in old if _valid_name_char(ch)) or "名前"
        if not (base[0] == "_" or base[0] == "\\" or (base[0].isalpha())):
            base = "_" + base
        if re.fullmatch(r"(?i)[a-z]{1,3}\d+|r\d*c\d*|[rc]", base):
            base = "_" + base  # セル番地と紛れる名前は使えない
        new, k = base, 2
        while new in existing or new in rename.values():
            new, k = f"{base}_{k}", k + 1
        rename[old] = new
    if not rename:
        return 0
    order = sorted(rename, key=len, reverse=True)

    def swap(text):
        for old in order:
            text = text.replace(old, rename[old])
        return text

    def fix_elem(m):
        text = _html.unescape(m.group(2))
        fixed = swap(text)
        if fixed == text:
            return m.group(0)
        return m.group(1) + fixed.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;") + m.group(3)

    def fix_attr(m):
        old = _html.unescape(m.group(2))
        return m.group(1) + _html.escape(rename.get(old, old), quote=True) + m.group(3)

    changed = {}
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not name.endswith(".xml"):
                continue
            if name.startswith("xl/") or "/charts/" in name:
                xml = z.read(name).decode("utf-8")
                new = _XLSX_FORMULA_ELEM.sub(fix_elem, xml)
                if name == "xl/workbook.xml":
                    new = _DEFINED_NAME_ATTR.sub(fix_attr, new)
                elif name in table_parts:
                    new = _TABLE_TAG.sub(lambda t: _TABLE_NAME_ATTR.sub(fix_attr, t.group(0)), new, count=1)
            elif name == "docProps/app.xml":  # 「名前付き一覧」に名前が並ぶ
                xml = z.read(name).decode("utf-8")
                new = re.sub(r"(<vt:lpstr>)([^<]*)(</vt:lpstr>)", lambda m: m.group(1) + _html.escape(
                    rename.get(_html.unescape(m.group(2)), _html.unescape(m.group(2))), quote=False)
                    + m.group(3), xml)
            else:
                continue
            if new != xml:
                changed[name] = new.encode("utf-8")
    if changed:
        with zipfile.ZipFile(path) as z:
            items = [(info, changed.get(info.filename) or z.read(info.filename)) for info in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in items:
                z.writestr(info, data)
    return len(rename)


def _xlsx_display_number(val, fmt) -> str:
    """表示形式で区切りや文字を付けた整数の表示（郵便番号 000-0000・電話番号・"No."0 等）。
    小数・日付・パーセント・桁区切り等の形式は扱わない（空を返す）"""
    if isinstance(val, bool) or not isinstance(val, (int, float)) or not isinstance(fmt, str):
        return ""
    if isinstance(val, float):
        if not val.is_integer() or abs(val) >= 1e16:
            return ""
        val = int(val)
    if val < 0 or fmt in ("General", "@", "0") or "0" not in fmt and "#" not in fmt:
        return ""
    sec = fmt.split(";")[0]
    tokens, i = [], 0
    while i < len(sec):
        c = sec[i]
        if c == '"':
            j = sec.find('"', i + 1)
            if j < 0:
                return ""
            tokens.append(("lit", sec[i + 1:j]))
            i = j + 1
        elif c == "\\" and i + 1 < len(sec):
            tokens.append(("lit", sec[i + 1]))
            i += 2
        elif c == "[":
            j = sec.find("]", i)
            if j < 0:
                return ""
            i = j + 1  # 色・条件（[Red] 等）
        elif c in "0#":
            tokens.append(("d", c))
            i += 1
        elif c in ".,%Ee?/" or c.lower() in "ymdhsa":
            return ""  # 小数・桁区切り・日付等は扱わない
        elif c in "_*":
            i += 2  # 幅合わせ・繰り返し
        else:
            tokens.append(("lit", c))
            i += 1
    places = sum(1 for t in tokens if t[0] == "d")
    digits = str(val)
    if not places:
        return ""
    extra = digits[:-places] if len(digits) > places else ""
    digits = digits[-places:].rjust(places, " ")
    out, k, first = [], 0, True
    for kind, v in tokens:
        if kind == "lit":
            out.append(v)
            continue
        d = digits[k]
        k += 1
        if first:
            out.append(extra)
            first = False
        out.append("0" if d == " " and v == "0" else ("" if d == " " else d))
    return "".join(out)


# ---- 表示形式つきの日付・数値（セルの中身は数で、画面には 1985/4/12・1,234,567・¥1,234,567 と出る）----
# 利用者は画面に見えるとおりに入れるので、見える形にして照合する。以前は桁区切り・小数・％・日付を扱わず、
# 生年月日や契約金額が素通りして「残存なし」になっていた

_ERAS = ((2019, 5, 1, "令和", "令", "R"), (1989, 1, 8, "平成", "平", "H"), (1926, 12, 25, "昭和", "昭", "S"),
         (1912, 7, 30, "大正", "大", "T"), (1868, 1, 25, "明治", "明", "M"))
_WEEK_JA = "月火水木金土日"
_WEEK_EN = ("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
_MONTH_EN = ("January", "February", "March", "April", "May", "June", "July", "August", "September", "October",
             "November", "December")


def _era_of(y: int, mo: int, d: int):
    for ey, em, ed, name, short, letter in _ERAS:
        if (y, mo, d) >= (ey, em, ed):
            return name, short, letter, y - ey + 1
    return None


def _xlsx_format_date(val, fmt) -> str:
    """日付・時刻のセルを、表示形式どおりの文字にする（yyyy/m/d・yyyy"年"m"月"d"日"・ggge"年"…・h:mm 等）。作れなければ空"""
    import datetime as _dt
    if not isinstance(fmt, str) or fmt in ("General", "@"):
        return ""
    y = getattr(val, "year", None)
    mo, d = getattr(val, "month", None), getattr(val, "day", None)
    h, mi, sec = getattr(val, "hour", 0), getattr(val, "minute", 0), getattr(val, "second", 0)
    toks, i, sect = [], 0, fmt.split(";")[0]
    low = sect.lower()
    while i < len(sect):
        c = sect[i]
        if c == '"':
            j = sect.find('"', i + 1)
            if j < 0:
                return ""
            toks.append(("lit", sect[i + 1:j]))
            i = j + 1
        elif c == "\\" and i + 1 < len(sect):
            toks.append(("lit", sect[i + 1]))
            i += 2
        elif c == "[":
            j = sect.find("]", i)
            if j < 0:
                return ""
            i = j + 1
        elif c in "_*":
            i += 2
        elif low.startswith("am/pm", i):
            toks.append(("ampm", "AM/PM"))
            i += 5
        elif c.lower() in "ymdhsgea":
            j = i
            while j < len(sect) and sect[j].lower() == c.lower():
                j += 1
            toks.append((c.lower(), j - i))
            i = j
        elif c in "0#?" or c == "%":
            return ""  # 数の形式
        else:
            toks.append(("lit", c))
            i += 1
    if not any(k in "ymdhsge" for k, _ in toks if k not in ("lit", "ampm")):
        return ""
    has_ampm = any(k == "ampm" for k, _ in toks)
    era = _era_of(y, mo, d) if y is not None else None
    out = []
    for n, (k, v) in enumerate(toks):
        if k == "lit":
            out.append(v)
        elif k == "ampm":
            out.append("AM" if h < 12 else "PM")
        elif k == "y" and y is not None:
            out.append(f"{y % 100:02d}" if v <= 2 else str(y))
        elif k == "m":
            # 「h:mm」「mm:ss」の m は分
            prev = next((t for t in reversed(toks[:n]) if t[0] != "lit"), None)
            nxt = next((t for t in toks[n + 1:] if t[0] != "lit"), None)
            if (prev and prev[0] == "h") or (nxt and nxt[0] == "s"):
                out.append(f"{mi:02d}" if v >= 2 else str(mi))
            elif mo is None:
                return ""
            elif v >= 4:
                out.append(_MONTH_EN[mo - 1])
            elif v == 3:
                out.append(_MONTH_EN[mo - 1][:3])
            else:
                out.append(f"{mo:02d}" if v == 2 else str(mo))
        elif k == "d" and d is not None:
            wd = _dt.date(y, mo, d).weekday()
            out.append(_WEEK_EN[wd] if v >= 4 else _WEEK_EN[wd][:3] if v == 3 else f"{d:02d}" if v == 2 else str(d))
        elif k == "a" and y is not None:
            wd = _dt.date(y, mo, d).weekday()
            out.append(_WEEK_JA[wd] + ("曜日" if v >= 4 else ""))
        elif k == "h":
            hh = (h % 12 or 12) if has_ampm else h
            out.append(f"{hh:02d}" if v >= 2 else str(hh))
        elif k == "s":
            out.append(f"{sec:02d}" if v >= 2 else str(sec))
        elif k == "g" and era:
            out.append(era[0] if v >= 3 else era[1] if v == 2 else era[2])
        elif k == "e" and era:
            out.append(f"{era[3]:02d}" if v >= 2 else str(era[3]))
        else:
            return ""
    return "".join(out)


def _xlsx_date_variants(val) -> list[str]:
    """日付のセルの、よくある見え方。表示形式が「既定の日付」（PC の設定で見え方が変わる）でも照合できるように並べる"""
    y, mo, d = getattr(val, "year", None), getattr(val, "month", None), getattr(val, "day", None)
    if y is None:
        h, mi, sec = val.hour, val.minute, val.second
        return [f"{h}:{mi:02d}", f"{h:02d}:{mi:02d}", f"{h}:{mi:02d}:{sec:02d}", f"{h:02d}:{mi:02d}:{sec:02d}"]
    out = [f"{y}/{mo}/{d}", f"{y}/{mo:02d}/{d:02d}", f"{y}-{mo:02d}-{d:02d}", f"{y}-{mo}-{d}", f"{y}年{mo}月{d}日",
           f"{y}.{mo}.{d}", f"{y}.{mo:02d}.{d:02d}", f"{y % 100:02d}/{mo}/{d}", f"{y % 100:02d}/{mo:02d}/{d:02d}",
           f"{mo}/{d}/{y}", f"{mo:02d}/{d:02d}/{y}", f"{mo}月{d}日", f"{mo}/{d}", f"{y}年{mo}月"]
    era = _era_of(y, mo, d)
    if era:
        name, _short, letter, n = era
        ny = "元" if n == 1 else str(n)
        out += [f"{name}{ny}年{mo}月{d}日", f"{name}{n}年{mo}月{d}日", f"{letter}{n}.{mo}.{d}", f"{letter}{n}/{mo}/{d}",
                f"{letter}{n:02d}.{mo:02d}.{d:02d}"]
    h, mi, sec = getattr(val, "hour", 0), getattr(val, "minute", 0), getattr(val, "second", 0)
    if h or mi or sec:
        out = [f"{o} {t}" for o in out[:5] for t in (f"{h}:{mi:02d}", f"{h:02d}:{mi:02d}", f"{h}:{mi:02d}:{sec:02d}")] + out
    return list(dict.fromkeys(out))


def _xlsx_format_number(val, fmt) -> str:
    """数値のセルを、桁区切り・小数・通貨・％の表示形式どおりの文字にする（#,##0・"¥"#,##0・0.0%・#,##0"円"）。
    数字の間に文字が入る形式（000-0000）は _xlsx_display_number が扱う。作れなければ空"""
    from decimal import ROUND_HALF_UP, Decimal
    if isinstance(val, bool) or not isinstance(val, (int, float)) or not isinstance(fmt, str) or fmt in ("General", "@"):
        return ""
    sect, i = fmt.split(";")[0], 0
    pre, post, digits, seen_digit, closed = [], [], "", False, False
    while i < len(sect):
        c = sect[i]
        lit = None
        if c == '"':
            j = sect.find('"', i + 1)
            if j < 0:
                return ""
            lit, i = sect[i + 1:j], j + 1
        elif c == "\\" and i + 1 < len(sect):
            lit, i = sect[i + 1], i + 2
        elif c == "[":
            j = sect.find("]", i)
            if j < 0:
                return ""
            cur = re.match(r"\[\$([^\-\]]*)", sect[i:j + 1])   # [$¥-411] の通貨記号
            lit, i = (cur.group(1) if cur else ""), j + 1
        elif c in "_*":
            i += 2
            continue
        elif c in "0#?.,":
            if closed:
                return ""  # 数字の間に文字が入る形式
            digits += c
            seen_digit = True
            i += 1
            continue
        elif c in "Ee" or c.lower() in "ymdhs" or c == "/":
            return ""
        else:
            lit, i = c, i + 1
        if lit:
            if seen_digit:
                closed = True
                post.append(lit)
            else:
                pre.append(lit)
    if not re.search(r"[0#?]", digits):
        return ""
    scale = len(digits) - len(digits.rstrip(","))          # 末尾の「,」は千単位
    digits = digits.rstrip(",")
    int_part, _, dec_part = digits.partition(".")
    grouping = "," in int_part
    decimals = len(re.findall(r"[0#?]", dec_part))
    num = Decimal(str(val))
    if "%" in "".join(pre + post):
        num *= 100
    num /= Decimal(1000) ** scale
    q = abs(num).quantize(Decimal(1).scaleb(-decimals), rounding=ROUND_HALF_UP)
    text = f"{q:,.{decimals}f}" if grouping else f"{q:.{decimals}f}"
    min_int = int_part.count("0")
    whole, dot, frac = text.partition(".")
    if len(whole.replace(",", "")) < min_int:
        whole = whole.replace(",", "").rjust(min_int, "0")
    return ("-" if num < 0 else "") + "".join(pre) + whole + dot + frac + "".join(post)


def _xlsx_shown_texts(val, fmt) -> tuple[list[str], list[str]]:
    """セルの値の見え方を (表示形式どおりの文字, そのほかのよくある見え方) で返す。文字のセル・空のセルは ([], [])。
    前者には形式ルール（電話番号の形 等）も当てる。後者は入力した値・チェックした候補だけを照合する"""
    import datetime as _dt
    if isinstance(val, (_dt.datetime, _dt.date, _dt.time)):
        try:
            shown = _xlsx_format_date(val, fmt)
            return ([shown] if shown else []), [v for v in _xlsx_date_variants(val) if v != shown]
        except (ValueError, TypeError):
            return [], []
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        return [], []
    shown = [t for t in (_xlsx_display_number(val, fmt), _xlsx_format_number(val, fmt)) if t]
    more = []
    try:
        if isinstance(val, int) or (isinstance(val, float) and val.is_integer() and abs(val) < 1e16):
            if abs(val) >= 1000:
                more.append(f"{int(val):,}")
        elif isinstance(val, float) and abs(val) < 1e16:
            more += [f"{val:,}"] if abs(val) >= 1000 else []
    except (ValueError, OverflowError):
        pass
    return list(dict.fromkeys(shown)), [v for v in more if v not in shown]


def _mask_shown_cell(val, fmt, rules: list) -> tuple[str, int]:
    """日付・数値のセルを、見え方のどれかがルールに一致したらマスク後の文字にする。一致しなければ ("", 0)"""
    shown, more = _xlsx_shown_texts(val, fmt)
    for text in shown:
        new, n = apply_rules(text, rules)
        if n:
            return new, n
    literal_rules = [r for r in rules if r.literal]
    for text in more:
        new, n = apply_rules(text, literal_rules)
        if n:
            return new, n
    return "", 0


def _xlsx_number_text(val) -> str:
    """数値のセルを、表示に近い文字（4500012345.0 → 4500012345）にする。数値でなければ空"""
    if isinstance(val, bool) or not isinstance(val, (int, float)):
        return ""
    if isinstance(val, float) and val.is_integer() and abs(val) < 1e16:
        return str(int(val))
    return str(val)


# 保存し直したときに無くなっても知らせなくてよい部品（中身がもともと要らない・意図して捨てるもの）
# sharedStrings: 文字はセルの中に移る（openpyxl はセルに直接書く）
_DROP_OK = ("thumbnail", "calcChain", "printerSettings", ".person+xml", "sharedStrings")
# 無くなったときに知らせる名前（Content-Type の一部 → 画面に出す名前）
_DROP_NAMES = (
    ("threadedcomments", "スレッド形式のコメント（返信できるコメント。Excelが一緒に保存するメモ形式の写しは残ります）"),
    ("pivotTable", "ピボットテーブル"),
    ("pivotCache", "ピボットテーブルの元データ"),
    ("slicer", "スライサー"),
    ("timeline", "タイムライン"),
    ("connections", "外部データの接続"),
    ("queryTable", "クエリ"),
    ("customXml", "ユーザー定義のデータ"),
    ("vbaProject", "マクロ"),
    ("ink", "手書きの書き込み"),
    ("model", "データモデル"),
)


def _ooxml_part_kinds(path: Path) -> "collections.Counter":
    """ZIP内の部品を種類（Content-Type）ごとに数える。部品の名前が付け替わっても比べられる"""
    import collections
    import zipfile
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        try:
            ct = z.read("[Content_Types].xml").decode("utf-8")
        except KeyError:
            return collections.Counter()
    overrides = dict(re.findall(r'PartName="/([^"]+)"\s+ContentType="([^"]+)"', ct))
    defaults = {e.lower(): t for e, t in re.findall(r'Extension="([^"]+)"\s+ContentType="([^"]+)"', ct)}
    kinds = collections.Counter()
    for n in names:
        if n.endswith("/") or n == "[Content_Types].xml":
            continue
        t = overrides.get(n) or defaults.get(n.rsplit(".", 1)[-1].lower(), "")
        if t.endswith("relationships+xml"):
            continue
        if n == "docProps/custom.xml" and b"<property" not in _zip_read(path, n):
            continue  # 項目の無いユーザー設定のプロパティ（無くなっても失うものが無い）
        kinds[(t, "thumbnail" if "thumbnail" in n else "customXml" if n.startswith("customXml/") else "")] += 1
    return kinds


def _zip_read(path: Path, name: str) -> bytes:
    import zipfile
    with zipfile.ZipFile(path) as z:
        return z.read(name)


def _warn_dropped_ooxml_parts(input_path: Path, output_path: Path) -> None:
    try:
        before, after = _ooxml_part_kinds(input_path), _ooxml_part_kinds(output_path)
    except Exception:  # noqa: BLE001
        return
    lost = []
    for (t, hint), n in before.items():
        if after.get((t, hint), 0) >= n:
            continue
        key = f"{t} {hint}"
        if any(ok in key for ok in _DROP_OK):
            continue
        name = next((label for k, label in _DROP_NAMES if k.lower() in key.lower()), None)
        if not name and "custom-properties" in t:
            name = "ユーザー設定のプロパティ"
        lost.append(name or f"その他の部品（{t.rsplit('/', 1)[-1] or '種類不明'}）")
    if lost:
        _warn("保存し直すときに、次の部分が出力から無くなりました（マスクではなく欠落です。"
              "必要なら元のファイルで確認してください）: " + "、".join(dict.fromkeys(lost)))


def _xlsx_rgb(color) -> str | None:
    """openpyxl の色を RRGGBB で返す（テーマ・色番号の色は分からないので None）"""
    rgb = getattr(color, "rgb", None) if color is not None else None
    if getattr(color, "type", "rgb") != "rgb" or not isinstance(rgb, str) or len(rgb) < 6:
        return None
    return rgb[-6:].upper()


def _xlsx_text_invisible(cell) -> bool:
    """文字の色が背景と同じ（白い文字で塗りなし・塗りと同じ色の文字）"""
    font = _xlsx_rgb(getattr(cell.font, "color", None))
    if font is None:
        return False
    fill = cell.fill
    if getattr(fill, "fill_type", None) in (None, "none"):
        return font == "FFFFFF"
    if fill.fill_type == "solid":
        return _xlsx_rgb(fill.fgColor) == font
    return False


def _xlsx_rows(ws):
    """シートの、中身のあるセルだけを行ごとに返す（120周目）。iter_rows は使われている範囲の全部の升目を作るので、
    遠くのセル（XFD1048576 等。書式だけを列全体に付けたシートにもある）が1つあると、何十億もの升目を作って
    処理が終わらなかった"""
    cells = getattr(ws, "_cells", None)
    if cells is None:
        yield from ws.iter_rows()
        return
    row, current = [], None
    for (r, _c), cell in sorted(cells.items()):
        if r != current and row:
            yield row
            row = []
        current = r
        row.append(cell)
    if row:
        yield row


def _xlsx_hidden_places(wb) -> list[str]:
    """画面に見えない所にある値の場所（非表示のシート・値のある非表示の行と列・;;; で隠したセル）"""
    from openpyxl.utils import get_column_letter
    out = []
    for ws in wb.worksheets:
        if ws.sheet_state != "visible":
            pics = len(getattr(ws, "_images", []) or []) + len(getattr(ws, "_charts", []) or [])
            if pics or any(c.value not in (None, "") for row in _xlsx_rows(ws) for c in row):
                out.append(f"シート「{ws.title}」（{'再表示できない' if ws.sheet_state == 'veryHidden' else ''}非表示"
                           + (f"。画像・グラフ {pics}個。画像の中の文字は自動ではマスクされません" if pics else "") + "）")
            continue
        # 高さ 0 の行・幅 0 の列も、非表示にしたのと同じく見えない（120周目）
        rows = {r for r, d in ws.row_dimensions.items() if d.hidden or (d.customHeight and d.ht is not None and d.ht < 0.5)}
        cols = set()
        for key, d in ws.column_dimensions.items():
            if d.hidden or (d.width is not None and d.width < 0.1):
                lo, hi = (d.min or 0), (d.max or 0)
                cols.update(range(lo, hi + 1) if lo and hi else [])
        hr, hc, fmt, same = set(), set(), [], []
        for row in _xlsx_rows(ws):
            for c in row:
                if c.value in (None, ""):
                    continue
                if c.row in rows:
                    hr.add(c.row)
                if c.column in cols:
                    hc.add(c.column)
                if isinstance(c.number_format, str) and c.number_format.replace(" ", "").startswith(";;;"):
                    fmt.append(c.coordinate)
                elif _xlsx_text_invisible(c):
                    same.append(c.coordinate)
        parts = []
        if hr:
            parts.append("行 " + ",".join(str(r) for r in sorted(hr)[:10]) + ("…" if len(hr) > 10 else ""))
        if hc:
            parts.append("列 " + ",".join(get_column_letter(x) for x in sorted(hc)[:10]) + ("…" if len(hc) > 10 else ""))
        if fmt:
            parts.append("表示形式 ;;; で隠したセル " + ",".join(fmt[:10]) + ("…" if len(fmt) > 10 else ""))
        if same:
            parts.append("背景と同じ色の文字のセル " + ",".join(same[:10]) + ("…" if len(same) > 10 else ""))
        if parts:
            out.append(f"シート「{ws.title}」の" + "・".join(parts))
    return out


def _mask_split_over_cells(ws, rules: list[MaskRule]) -> int:
    """隣り合う2つのセル（右・下）に分けて入れた値を置き換える。値そのもののルールだけを、
    2つのセルの文字をつないで照合する（セルごとの置き換えは済んでいるので、ここで一致するのは
    境目をまたぐものだけ）。先のセルにラベルを入れ、後のセルからは値の残りを除く"""
    from types import SimpleNamespace
    literal_rules = [r for r in rules if r.literal]
    if not literal_rules:
        return 0
    texts = {}
    for row in _xlsx_rows(ws):
        for cell in row:
            if isinstance(cell.value, str) and cell.value and not _is_formula_cell(cell):
                texts[(cell.row, cell.column)] = cell
    # 大きな表でも速いように、全部のルールを1つにまとめた式で境目をまたぐ一致があるかを先に見る
    try:
        any_pat = re.compile("|".join(f"(?:{r.pattern.pattern})" for r in literal_rules))
    except re.error:
        any_pat = None
    total = 0
    for (r, c) in sorted(texts):
        for nr, nc in ((r, c + 1), (r + 1, c)):
            a, b = texts.get((r, c)), texts.get((nr, nc))
            if a is None or b is None or not a.value or not b.value:
                continue
            if any_pat is not None:
                joined, cut = a.value + b.value, len(a.value)
                # 境目から始まる一致も見る（前のセルの《…》の直後に続く番地のルールは、境目から始まる）
                if not any(m.start() <= cut < m.end() for m in any_pat.finditer(joined)):
                    continue
            nodes = [SimpleNamespace(text=a.value), SimpleNamespace(text=b.value)]
            n = _replace_in_text_nodes(nodes, literal_rules, preserve_space=False)
            if n:
                a.value = nodes[0].text or None
                b.value = nodes[1].text or None
                total += n
    return total


def _plan_xlsx_sheet_renames(wb, rules: list[MaskRule]) -> tuple[dict[str, str], int]:
    """マスク後のシート名を決める。同名になるシートは連番で区別する（Excelは同名シートを許さない）。
    シート名は31文字まで。戻り値: ({元の名前: 新しい名前}, 一致した数)"""
    used = {ws.title for ws in wb.worksheets}
    renamed: dict[str, str] = {}
    count = 0
    for ws in wb.worksheets:
        new_title, n = apply_rules(ws.title, rules)
        if not n or new_title == ws.title:
            continue
        used.discard(ws.title)
        base = new_title[:31] or "Sheet"
        candidate, i = base, 2
        while candidate in used:
            suffix = f"_{i}"
            candidate = base[:31 - len(suffix)] + suffix
            i += 1
        used.add(candidate)
        renamed[ws.title] = candidate
        count += n
    return renamed, count


def mask_xlsx(input_path: Path, output_path: Path, rules: list[MaskRule],
              image_parts: list[str] | None = None) -> int:
    try:
        import openpyxl
    except ImportError:
        sys.exit("エラー: pip install openpyxl が必要です")

    shutil.copy2(input_path, output_path)
    wb = openpyxl.load_workbook(str(output_path), data_only=False)
    wb_cached = openpyxl.load_workbook(str(output_path), data_only=True)
    total = 0
    # シートの新しい名前を先に決め、数式の参照を新しい名前に付け替えてから数式をマスクする（107周目。
    # 後で付け替えると、同じ名前を避けて連番を付けたシートへの参照が、連番の無い別のシートを指していた）
    try:
        total += _xlsx_uniquify_masked_names(wb, rules)
    except Exception as e:  # noqa: BLE001  付け替えに失敗しても、マスクは続ける（名前は後の掃除で消える）
        print(f"  表の列名・名前の定義の付け替えに失敗: {e}")
    renamed_sheets, rename_count = _plan_xlsx_sheet_renames(wb, rules)
    ref_pats = [(_sheet_ref_pattern(o), "'" + n.replace("'", "''") + "'") for o, n in renamed_sheets.items()]

    for ws in wb.worksheets:
        ws_cached = wb_cached[ws.title] if ws.title in wb_cached.sheetnames else None
        for row in _xlsx_rows(ws):
            for cell in row:
                if ref_pats and _is_formula_cell(cell) and isinstance(cell.value, str):
                    for pat, repl in ref_pats:
                        cell.value = pat.sub(lambda m, r=repl: r, cell.value)
                if _is_formula_cell(cell):
                    total += _mask_formula_cell(cell, ws_cached, rules)
                else:
                    val = cell.value
                    if isinstance(val, str) and val:
                        new_val, n = apply_rules(val, rules)
                        if n:
                            cell.value = new_val
                            total += n
                    elif _xlsx_number_text(val):
                        # 発注番号・製造番号を数値として入れたセル。一致したら文字列のセルにする
                        # （数値の欄に《マスク》を書くと Excel が開けなくなる）
                        new_val, n = apply_rules(_xlsx_number_text(val), rules)
                        # 表示形式で区切り・通貨・％を付けた数値（郵便番号 000-0000・1,234,567・¥1,234,567）は、
                        # 表示の形でも照合する
                        if not n:
                            new_val, n = _mask_shown_cell(val, cell.number_format, rules)
                        if n:
                            cell.value = new_val
                            cell.number_format = "General"
                            total += n
                    elif val is not None and not isinstance(val, (str, bool)):
                        # 日付・時刻のセル（生年月日・契約日）。見える形（1985/4/12・昭和60年4月12日）で照合する
                        new_val, n = _mask_shown_cell(val, cell.number_format, rules)
                        if n:
                            cell.value = new_val
                            cell.number_format = "General"
                            total += n

                # セルのメモ（コメント）はセル値とは別に保存されるため個別に処理する
                comment = getattr(cell, "comment", None)
                if comment is not None and isinstance(comment.text, str) and comment.text:
                    new_text, n = apply_rules(comment.text, rules)
                    if n:
                        comment.text = new_text
                        total += n

        # 姓と名を別の列に入れた表・長い名前を下のセルに続けた表（「鈴木」「一郎」）
        total += _mask_split_over_cells(ws, rules)

        # 印刷ヘッダー/フッター（画面のセルには出ないが文字列として保存される）
        for group_name in _HF_GROUPS:
            group = getattr(ws, group_name, None)
            if group is None:
                continue
            for part_name in _HF_PARTS:
                part = getattr(group, part_name, None)
                text = getattr(part, "text", None)
                if isinstance(text, str) and text:
                    new_text, n = _mask_hf_text(text, rules)
                    if n:
                        part.text = new_text
                        total += n

    # シート名（「〇〇工業_台帳」のように客先名が入ることがある）。新しい名前は最初に決めてある
    for ws in wb.worksheets:
        if ws.title in renamed_sheets:
            ws.title = renamed_sheets[ws.title]
    total += rename_count

    # 名前はマスクした後のもので知らせる（画面の警告にも客先名を出さない）
    hidden_places = _xlsx_hidden_places(wb)
    if hidden_places:
        _warn("画面に見えない所に値があります: " + "、".join(hidden_places) + "。中の値もマスクの対象ですが、"
              "見て確認できないので、マスクする値の入力し忘れが無いか候補の一覧で確かめてください")

    wb.save(str(output_path))
    wb.close()
    wb_cached.close()

    # 図形・テキストボックスは openpyxl の保存で失われるため、原本から戻す
    total += _restore_xlsx_drawings(input_path, output_path, rules)

    # 埋め込みファイル（Excel に貼った Word 文書等）は openpyxl の保存で消える。
    # 漏れはしないが欠落なので、黙って消さずに知らせる
    import zipfile
    with zipfile.ZipFile(input_path) as zin, zipfile.ZipFile(output_path) as zout:
        kept = set(zout.namelist())
        for name in zin.namelist():
            if name.startswith("xl/embeddings/") and not name.endswith("/") and name not in kept:
                _warn(f"Excel に埋め込まれたファイルは保存時に取り除かれました（マスクではなく欠落）: {name}。"
                      "必要なら元のファイルを別途マスクしてください")

    # 選択されたロゴ・写真を塗りつぶす（図形の復元後に行う。復元で画像が
    # 原本のものに戻るため、先に塗っても上書きされてしまう）
    blacked, failed = _blacken_xlsx_images(output_path, image_parts)
    total += blacked
    for part in failed:
        _warn(f"画像を塗りつぶせませんでした（対応していない形式）: {part}")
    # トリミングで隠した部分を画像から切り取る（表示で隠すだけで画像には残っている）。
    # 塗りつぶしの後に行う（選んだ画像の名前のまま塗るため）
    _apply_ooxml_image_crops(output_path)

    # 作成者・会社名等の文書プロパティは保存後にZIPを直接書き換える
    total += _mask_ooxml_properties(output_path, rules)

    # リンク先（書式パターンも適用する。全パートの掃除では使わないため）
    total += _mask_ooxml_links_and_fields(output_path, rules)

    # ファイル一覧のプレビュー画像（1ページ目を描いたもの）
    _blacken_ooxml_thumbnail(output_path)
    _drop_ooxml_printer_settings(output_path)
    _drop_ooxml_image_layers(output_path)
    _blacken_stale_renderings(output_path)
    _warn_ooxml_ink(output_path)
    _empty_opaque_ooxml_parts(output_path)

    # グラフの見出し・図形の文字（DrawingML の段落。書式の切れ目で分かれた値）
    total += _mask_drawingml_paragraphs(output_path, "xl/", rules)

    # 名前を変えたシートを参照する所（グラフ・数式・名前の定義・入力規則・リンク先・ピボットの元データ）を
    # 新しい名前に付け替える（107周目。書式パターンで変えた・同名を避けて連番を付けた・31文字で切った名前は、
    # 全パートの掃除では付け替わらず、古い名前が残って参照も壊れていた）
    _rename_xlsx_sheet_refs(output_path, renamed_sheets)
    # 入力規則・条件付き書式の式の中の文字（"090-…,他" のような一覧）に書式パターンも当てる
    total += _mask_xlsx_rule_formula_strings(output_path, rules)
    # 最後に全パートを掃除する（個別処理が知らない場所に残った値を消す）
    _strip_local_paths(output_path)
    total += _mask_ooxml_vector_images(output_path, rules)
    _strip_ooxml_image_metadata(output_path)
    total += _sweep_ooxml_literals(output_path, rules)
    # 置き換えたシート名を参照する数式に引用符を付ける（付けないと数式エラーになる）
    _quote_masked_sheet_refs(output_path)
    _fix_masked_defined_names(output_path)
    # Excelは読み込んで保存し直すので、ライブラリが扱えない部品は黙って落ちる。欠落を知らせる
    _warn_dropped_ooxml_parts(input_path, output_path)
    _warn_xlsx_lost_details(input_path, output_path)
    return total


def audit_xlsx(source, literal_texts: list[str] | None = None,
               regex_rules: list[MaskRule] | None = None,
               generalize: bool = False) -> list[dict]:
    """マスク済みXLSXを再スキャンし、対象文字列・形式・パターンが残っているセルを返す。

    戻り値: [{"location": "シート名!セル位置" (数式セルは末尾に(数式)), "hits": [検出内容, ...]}, ...]
    """
    literals, gen_pats = _build_audit_matchers(literal_texts, generalize)

    flagged = []
    for sheet_name, coord, raw_val, is_formula in _iter_xlsx_all_texts(source):
        hits = _collect_hits(raw_val, literals, gen_pats, regex_rules)
        if hits:
            loc = f"{sheet_name}!{coord}" + ("(数式)" if is_formula else "")
            flagged.append({"location": loc, "hits": sorted(set(hits))})
    flagged += _audit_ooxml_parts(source, literals, gen_pats)
    flagged += _audit_xlsx_formula_texts(source, regex_rules)
    flagged += _audit_ooxml_human_attrs(source, regex_rules)
    flagged += _audit_chart_caches(source, regex_rules)
    flagged += _audit_custom_data(source, regex_rules)
    return flagged


# ---------- PPTX ----------
# スライドの文字はすべて DrawingML の段落(a:p)にある。スライド本体だけでなく、
# ノート・スライドマスター/レイアウト（全スライドに出るフッター等）・グラフ・
# SmartArt も同じ形なので、ppt/ 配下の全XMLパートの段落を同じ方法で処理する。
# グラフの元データは埋め込みExcel（ppt/embeddings/*.xlsx）にあり、グラフを
# 編集すると全部見えるため、中身を同じルールで再帰的にマスクする。

_A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
_P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _replace_across_shapes(root, rules: list[MaskRule]) -> int:
    """並べた2つのテキストボックス・図形に分けて入れた値（「鈴木」「一郎」。128周目）を置き換える。
    同じ入れ物の中の図形を、ファイルの中の順と、画面の並び（上→下・左→右）の順の両方で見て、
    続く2つの図形の文字をつないで値そのもののルールだけを照合する（表のセル・段落をまたぐ場合と同じ）"""
    literal_rules = [r for r in rules if r.literal]
    if not literal_rules:
        return 0
    p_tag, off_tag = f"{{{_A_NS}}}p", f"{{{_A_NS}}}off"

    def nodes(sp):
        out = []
        for body in sp:
            if _local_name(body.tag) == "txBody":
                for para in body.iter(p_tag):
                    out += _drawingml_paragraph_nodes(para)
        return out

    def pos(sp):
        for off in sp.iter(off_tag):
            try:
                return int(off.get("y", "0")), int(off.get("x", "0"))
            except ValueError:
                break
        return 0, 0

    total = 0
    for tree in root.iter():
        if not isinstance(tree.tag, str) or _local_name(tree.tag) not in ("spTree", "grpSp", "wsDr"):
            continue
        # Excel の図形（xdr:wsDr）は、置き場所（xdr:twoCellAnchor 等）の中に図形がある
        kids = [k for c in tree for k in c] if _local_name(tree.tag) == "wsDr" else list(tree)
        shapes = [c for c in kids if isinstance(c.tag, str) and _local_name(c.tag) == "sp" and nodes(c)]
        if len(shapes) < 2:
            continue
        orders = [shapes, sorted(shapes, key=pos)]
        done = set()
        for order in orders:
            for a, b in zip(order, order[1:]):
                if (id(a), id(b)) in done:
                    continue
                done.add((id(a), id(b)))
                na, nb = nodes(a), nodes(b)
                if na and nb:
                    total += _replace_in_text_nodes(na + nb, literal_rules, preserve_space=False)
    return total


def _drawingml_paragraph_nodes(p_element) -> list:
    """DrawingML段落の文字要素(a:t)。a:r と a:fld（日付・スライド番号等）の中にある。
    数式（a14:m の中の m:t）の文字も並べて照合する"""
    return list(p_element.iter(f"{{{_A_NS}}}t", _M_T))


def _embedded_office_kind(name: str, data: bytes) -> str | None:
    """埋め込みパートがOffice文書なら拡張子(.xlsx/.docx/.pptx)を返す"""
    import io
    import zipfile
    if data[:2] != b"PK":
        return None
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            names = set(z.namelist())
    except zipfile.BadZipFile:
        return None
    if "xl/workbook.xml" in names:
        return ".xlsx"
    if "word/document.xml" in names:
        return ".docx"
    if "ppt/presentation.xml" in names:
        return ".pptx"
    return None


def _mask_embedded(name: str, data: bytes, rules: list[MaskRule]) -> tuple[bytes, int]:
    """埋め込みオブジェクトをマスクする。Office文書は再帰的に、それ以外は空にして警告"""
    import tempfile
    kind = _embedded_office_kind(name, data)
    if kind:
        tmp = Path(tempfile.mkdtemp())
        src, dst = tmp / ("in" + kind), tmp / ("out" + kind)
        src.write_bytes(data)
        try:
            func = {".xlsx": mask_xlsx, ".docx": mask_docx, ".pptx": mask_pptx}[kind]
            authors = _collect_author_names(src)  # 埋め込みにも作成者名が入る（process_file を通らない）
            if authors:
                rules = list(rules) + _literal_rules(authors, "《作成者》")
                _warn(f"埋め込み文書（{name.rsplit('/', 1)[-1]}）の作成者名（{len(authors)}件）を《作成者》に置き換えました")
            n = func(src, dst, rules)
            return dst.read_bytes(), n
        except Exception as e:
            _warn(f"埋め込み文書をマスクできなかったため空にしました: {name} ({e})")
            return b"", 0
        finally:
            shutil.rmtree(tmp, ignore_errors=True)
    _warn(f"埋め込みオブジェクトは中身をマスクできないため空にしました: {name}。"
          "表示用の画像が残る場合は画像の黒塗りで選んでください")
    return b"", 0


def _rel_targets_in(parts: dict, part: str) -> dict[str, str]:
    """ZIPを読み込んだ辞書から、パートの関連付け（rId → ZIP内パス）を返す"""
    import posixpath
    from lxml import etree
    d, base = posixpath.split(part)
    data = parts.get(posixpath.join(d, "_rels", base + ".rels"))
    if not data:
        return {}
    try:
        root = etree.fromstring(data)
    except etree.XMLSyntaxError:
        return {}
    out = {}
    for rel in root:
        if rel.get("TargetMode") == "External":
            continue
        target = rel.get("Target") or ""
        out[rel.get("Id")] = (target.lstrip("/") if target.startswith("/")
                              else posixpath.normpath(posixpath.join(d, target)))
    return out


# 埋め込みオブジェクトを包む要素（Word: w:object、PowerPoint: p:graphicFrame）
_OLE_CONTAINERS = {"object", "graphicFrame"}
_OLE_MARKERS = {"OLEObject", "oleObj"}


def _ole_preview_images(parts: dict) -> list[str]:
    """埋め込みオブジェクトの表示用画像（中身の表や図をそのまま描いた画像）のパス"""
    from lxml import etree
    found = []
    for name, data in parts.items():
        if not name.endswith(".xml") or "/_rels/" in name:
            continue
        if b"OLEObject" not in data and b"oleObj" not in data:
            continue
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            continue
        rels = None
        for marker in root.iter():
            if not isinstance(marker.tag, str) or etree.QName(marker).localname not in _OLE_MARKERS:
                continue
            box = marker
            while box.getparent() is not None and etree.QName(box).localname not in _OLE_CONTAINERS:
                box = box.getparent()
            if etree.QName(box).localname not in _OLE_CONTAINERS:
                box = marker.getparent()
            if rels is None:
                rels = _rel_targets_in(parts, name)
            for el in box.iter():
                if not isinstance(el.tag, str):
                    continue
                for key, val in el.attrib.items():
                    if key.startswith("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"):
                        target = rels.get(val)
                        if target and "/media/" in target and target not in found:
                            found.append(target)
    return found


def _mask_ooxml_embedded_objects(path: Path, prefix: str, rules: list[MaskRule]) -> int:
    """埋め込みファイル（prefix 配下）の中身をマスクし、表示用画像を黒塗りする"""
    import zipfile
    try:
        with zipfile.ZipFile(path) as z:
            infos = z.infolist()
            parts = {i.filename: z.read(i.filename) for i in infos}
    except (zipfile.BadZipFile, OSError):
        return 0
    total = 0
    changed = False
    for name in list(parts):
        if name.startswith(prefix) and not name.endswith("/") and parts[name]:
            parts[name], n = _mask_embedded(name, parts[name], rules)
            total += n
            changed = True
    if changed:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info in infos:
                z.writestr(info, parts[info.filename])
    # 表示用画像は中身と同じ内容（表の文字等）が写っている。中身をマスクしても
    # 画像は古いままなので、選ばれていなくても黒塗りする
    previews = _ole_preview_images(parts)
    if previews:
        blacked, failed = _blacken_xlsx_images(path, previews)
        total += blacked
        if blacked:
            _warn(f"埋め込みオブジェクトの表示用の画像（{blacked}件）は、中身と同じ内容が写っているため黒塗りしました。"
                  "ダブルクリックで開くと、マスク済みの中身が表示されます")
        for part in failed:
            _warn(f"埋め込みオブジェクトの表示用の画像を塗りつぶせませんでした（対応していない形式）: {part}")
    return total


_PPTX_AV_SUFFIXES = (".mp4", ".m4v", ".mov", ".wmv", ".avi", ".mpg", ".mpeg",
                     ".mp3", ".m4a", ".wav", ".wma", ".aac")


def _mask_drawingml_paragraphs(path: Path, prefix: str, rules: list[MaskRule]) -> int:
    """保存済みのWord/Excelの、グラフ・図形・SmartArt 等の DrawingML の段落（a:p）を照合する。
    書式の切れ目で文字が分かれる（グラフの見出しの一部だけ太字 等）ので、段落の文字をつないで照合する
    （PowerPoint と同じ扱い）。全パートの掃除は値がそのまま並んでいないと消せない"""
    import zipfile
    from lxml import etree
    with zipfile.ZipFile(path) as z:
        items = [(info, z.read(info.filename)) for info in z.infolist()]
    total, changed = 0, False
    new_items = []
    marker = f"{{{_A_NS}}}p".encode()
    for info, data in items:
        name = info.filename
        if (name.startswith(prefix) and name.endswith(".xml") and "/_rels/" not in name
                and b"drawingml/2006/main" in data):
            try:
                root = etree.fromstring(data)
            except etree.XMLSyntaxError:
                root = None
            if root is not None:
                n = 0
                for p in root.iter(marker.decode()):
                    nodes = _drawingml_paragraph_nodes(p)
                    if nodes:
                        n += _replace_in_text_nodes(nodes, rules, preserve_space=False)
                n += _replace_across_paragraphs(root, marker.decode(), _drawingml_paragraph_nodes, rules,
                                                preserve_space=False)
                n += _replace_across_shapes(root, rules)
                if n:
                    data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
                    total += n
                    changed = True
        new_items.append((info, data))
    if changed:
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in new_items:
                z.writestr(info, data)
    return total


def _pptx_hidden_places(parts: dict, pictures: bool = False) -> list[str]:
    """文字のある見えない場所（非表示のスライド・隠した図形・スライドの外に置いた図形）。
    pictures=True なら、文字ではなく画像のある見えない場所"""
    from lxml import etree
    p_ns, a_ns = _OOXML_P_NS, _A_NS
    try:
        pres = etree.fromstring(parts["ppt/presentation.xml"])
        size = pres.find(f"{{{p_ns}}}sldSz")
        cx, cy = int(size.get("cx")), int(size.get("cy"))
        rels = etree.fromstring(parts["ppt/_rels/presentation.xml.rels"])
    except (KeyError, etree.XMLSyntaxError, TypeError, ValueError, AttributeError):
        return []
    r_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    targets = {r.get("Id"): r.get("Target") for r in rels}
    order = [targets.get(e.get(f"{{{r_ns}}}id")) for e in pres.iter(f"{{{p_ns}}}sldId")]
    hidden_slides, hidden_shapes, off_slide, tiny = [], set(), set(), set()
    for no, target in enumerate(order, 1):
        name = "ppt/" + (target or "").lstrip("/").replace("../", "")
        data = parts.get(name) or parts.get((target or "").lstrip("/"))
        if not data:
            continue
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            continue

        def has_text(el):
            if pictures:  # 画像（写真・スクリーンショット。中の文字は自動ではマスクされない）
                return any(True for _ in el.iter(f"{{{a_ns}}}blip"))
            return any((t.text or "").strip() for t in el.iter(f"{{{a_ns}}}t"))

        if root.get("show") in ("0", "false") and has_text(root):
            hidden_slides.append(no)
            continue
        for sp in root.iter(f"{{{p_ns}}}sp", f"{{{p_ns}}}grpSp", f"{{{p_ns}}}graphicFrame", f"{{{p_ns}}}pic"):
            nv = next((c for c in sp.iter(f"{{{p_ns}}}cNvPr")), None)
            if nv is not None and nv.get("hidden") in ("1", "true") and has_text(sp):
                hidden_shapes.add(no)
                continue
            off = sp.find(f"{{{p_ns}}}spPr/{{{a_ns}}}xfrm/{{{a_ns}}}off")
            ext = sp.find(f"{{{p_ns}}}spPr/{{{a_ns}}}xfrm/{{{a_ns}}}ext")
            if off is None or ext is None or not has_text(sp):
                continue
            try:
                x, y = int(off.get("x")), int(off.get("y"))
                w, h = int(ext.get("cx")), int(ext.get("cy"))
            except (TypeError, ValueError):
                continue
            if x >= cx or y >= cy or x + w <= 0 or y + h <= 0:
                off_slide.add(no)
        if not pictures:  # 1pt 以下の文字（a:rPr の sz は 1/100 pt 単位。105周目）
            for run in root.iter(f"{{{a_ns}}}r"):
                rpr = run.find(f"{{{a_ns}}}rPr")
                t = run.find(f"{{{a_ns}}}t")
                try:
                    small = rpr is not None and int(rpr.get("sz") or "1000") <= 100
                except ValueError:
                    small = False
                if small and t is not None and (t.text or "").strip():
                    tiny.add(no)
    out = []
    if hidden_slides:
        out.append("非表示のスライド（スライド " + _page_list(hidden_slides) + "）")
    if hidden_shapes:
        out.append("隠した図形（オブジェクトの選択と表示で非表示。スライド " + _page_list(sorted(hidden_shapes)) + "）")
    if off_slide:
        out.append("スライドの外に置いた図形（スライド " + _page_list(sorted(off_slide)) + "）")
    if tiny:
        out.append("1pt 以下の極めて小さい文字（スライド " + _page_list(sorted(tiny)) + "）")
    return out


def mask_pptx(input_path: Path, output_path: Path, rules: list[MaskRule],
              image_parts: list[str] | None = None) -> int:
    import zipfile
    from lxml import etree

    with zipfile.ZipFile(input_path) as z:
        infos = z.infolist()
        parts = {i.filename: z.read(i.filename) for i in infos}

    hidden_places = _pptx_hidden_places(parts)
    if hidden_places:
        _warn("画面に見えない所に文字があります: " + "、".join(hidden_places) + "。中の文字もマスクの対象ですが、"
              "スライドショー・PDF・印刷に出ず見て確認できないので、マスクする値の入力し忘れが無いか候補の一覧で確かめてください")
    hidden_pics = _pptx_hidden_places(parts, pictures=True)
    if hidden_pics:
        _warn("画面に見えない所に画像があります: " + "、".join(hidden_pics).replace("図形", "図形・画像") +
              "。画像の中の文字は自動ではマスクされず、スライドショー・PDF・印刷にも出ないので見落としやすいです。"
              "見せられない内容があれば、その画像を選んで塗りつぶしてください")

    total = 0
    for name in list(parts):
        data = parts[name]
        if not (name.startswith("ppt/") and name.endswith(".xml")) or "/_rels/" in name:
            continue
        try:
            root = etree.fromstring(data)
        except etree.XMLSyntaxError:
            continue
        n = 0
        for p in root.iter(f"{{{_A_NS}}}p"):
            nodes = _drawingml_paragraph_nodes(p)
            if nodes:
                n += _replace_in_text_nodes(nodes, rules, preserve_space=False)
        n += _replace_across_paragraphs(root, f"{{{_A_NS}}}p", _drawingml_paragraph_nodes, rules,
                                        preserve_space=False)
        n += _replace_across_table_cells(root, _A_NS, ("txBody", "p"), _drawingml_paragraph_nodes, rules,
                                         preserve_space=False)
        n += _replace_across_shapes(root, rules)
        if n:
            parts[name] = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            total += n

    with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as z:
        for info in infos:
            z.writestr(info, parts[info.filename])

    # 埋め込みファイル（グラフの元データ・Excel表等）の中身と表示用画像
    total += _mask_ooxml_embedded_objects(output_path, "ppt/embeddings/", rules)

    # 選択された画像を塗りつぶす
    blacked, failed = _blacken_xlsx_images(output_path, image_parts)
    total += blacked
    for part in failed:
        _warn(f"画像を塗りつぶせませんでした（対応していない形式）: {part}")
    # トリミングで隠した部分を画像から切り取る（表示で隠すだけで画像には残っている）。
    # 塗りつぶしの後に行う（選んだ画像の名前のまま塗るため）
    _apply_ooxml_image_crops(output_path)

    # 動画・音声は中身（映像・話し声）をマスクできない。残ることを知らせる
    for name in parts:
        if name.startswith("ppt/media/") and name.lower().endswith(_PPTX_AV_SUFFIXES):
            _warn(f"動画・音声はマスクできないためそのまま残っています: {name}。"
                  "内容を確認し、必要なら元ファイルで削除してください")

    # コメント（旧形式 p:text）の本文とリンク先は書式パターンも適用する（全パートの掃除では
    # 値そのものしか消えないため）。コメント作成者・その他は全パートの掃除で消える
    total += _mask_ooxml_links_and_fields(output_path, rules)
    total += _mask_ooxml_properties(output_path, rules)
    _blacken_ooxml_thumbnail(output_path)
    _drop_ooxml_printer_settings(output_path)
    _drop_ooxml_image_layers(output_path)
    _blacken_stale_renderings(output_path)
    _warn_ooxml_ink(output_path)
    _empty_opaque_ooxml_parts(output_path)
    _strip_local_paths(output_path)
    total += _mask_ooxml_vector_images(output_path, rules)
    _strip_ooxml_image_metadata(output_path)
    total += _sweep_ooxml_literals(output_path, rules)
    _quote_masked_sheet_refs(output_path)  # グラフが参照する埋め込みExcelのシート名
    return total


def _pptx_slide_order(z) -> list[str]:
    """スライドのパートを表示順で返す（presentation.xml の並び）"""
    names = set(z.namelist())
    rels = _parse_rels(_read_part(z, "ppt/_rels/presentation.xml.rels") or "")
    pres = _read_part(z, "ppt/presentation.xml") or ""
    order = []
    for rid in re.findall(r'<p:sldId\b[^>]*\br:id="([^"]+)"', pres):
        if rid in rels:
            part = _resolve_part("ppt/presentation.xml", rels[rid][1])
            if part in names:
                order.append(part)
    if not order:
        order = sorted((n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                       key=lambda n: int(re.search(r"(\d+)", n.rsplit("/", 1)[1]).group(1)))
    return order


def _iter_pptx_texts(source):
    """PPTXの全テキストを (場所の説明, 文字列) で列挙する（検査・候補検出用）"""
    import io
    import zipfile
    from lxml import etree
    if hasattr(source, "seek"):
        source.seek(0)
    try:
        z = zipfile.ZipFile(source)
    except (zipfile.BadZipFile, OSError):
        return
    with z:
        names = z.namelist()
        labels = {}
        for i, slide in enumerate(_pptx_slide_order(z), 1):
            labels[slide] = f"スライド{i}"
            rels = _parse_rels(_read_part(z, _rels_path_of(slide)) or "")
            for _, (rtype, target) in rels.items():
                part = _resolve_part(slide, target)
                if rtype.endswith("/notesSlide"):
                    labels[part] = f"ノート{i}"
                elif rtype.endswith("/chart"):
                    labels[part] = f"スライド{i} グラフ"
                elif rtype.endswith("/comments"):
                    labels[part] = f"スライド{i} コメント"

        def label_of(name):
            if name in labels:
                return labels[name]
            if "/comments/" in name or "comment" in name.lower():
                return f"コメント({name})"
            if "slideMaster" in name or "slideLayout" in name:
                return f"マスター・レイアウト({name})"
            return f"内部データ({name})"

        ordered = [n for n in labels if n in names] + sorted(n for n in names if n not in labels)
        for name in ordered:
            data = z.read(name)
            if name.startswith("ppt/embeddings/"):
                kind = _embedded_office_kind(name, data)
                inner = {".xlsx": lambda b: ((f"{s}!{c}", v) for s, c, v, _ in _iter_xlsx_all_texts(b)),
                         ".docx": _iter_docx_texts, ".pptx": _iter_pptx_texts}.get(kind)
                if inner:
                    for where, text in inner(io.BytesIO(data)):
                        yield f"埋め込み({name.rsplit('/', 1)[-1]}) {where}", text
                continue
            if not (name.startswith("ppt/") and name.endswith(".xml")) or "/_rels/" in name:
                continue
            try:
                root = etree.fromstring(data)
            except etree.XMLSyntaxError:
                continue
            where = label_of(name)
            for k, p in enumerate(root.iter(f"{{{_A_NS}}}p"), 1):
                text = "".join(t.text or "" for t in _drawingml_paragraph_nodes(p))
                if text.strip():
                    yield f"{where} 段落{k}", text
            # 旧形式コメントの本文と、コメント作成者
            for el in root.iter(f"{{{_P_NS}}}text"):
                if (el.text or "").strip():
                    yield where, el.text
            for el in root.iter():
                if _local_name(el.tag) in ("cmAuthor", "author"):
                    for key in ("name", "initials", "userId"):
                        val = el.get(key)
                        if val and val.strip():
                            yield "コメント作成者", val
            # グラフの系列名・項目名のキャッシュ（c:v）
            for el in root.iter("{http://schemas.openxmlformats.org/drawingml/2006/chart}v"):
                if (el.text or "").strip():
                    yield f"{where} データ", el.text
    yield from _iter_ooxml_link_texts(source)
    yield from _iter_ooxml_property_texts(source)


def extract_pptx_text(source) -> str:
    return "\n".join(text for _, text in _iter_pptx_texts(source))


def scan_pptx_candidates(source, extra_patterns: list[dict] | None = None) -> list[dict]:
    found = scan_text_candidates(extract_pptx_text(source), extra_patterns)
    # 表の見出しが「担当」「客先」の列の値も候補にする
    try:
        from pptx import Presentation
        if hasattr(source, "seek"):
            source.seek(0)
        have = {f["value"] for f in found}
        for slide in Presentation(source).slides:
            for shape in slide.shapes:
                if getattr(shape, "has_table", False) and shape.has_table:
                    rows = [[cell.text for cell in row.cells] for row in shape.table.rows]
                    found += [f for f in table_column_candidates(rows) if f["value"] not in have]
                    have = {f["value"] for f in found}
    except Exception:
        pass
    return found


def audit_pptx(source, literal_texts: list[str] | None = None,
               regex_rules: list[MaskRule] | None = None,
               generalize: bool = False) -> list[dict]:
    literals, gen_pats = _build_audit_matchers(literal_texts, generalize)
    flagged = []
    for where, text in _iter_pptx_texts(source):
        hits = _collect_hits(text, literals, gen_pats, regex_rules)
        if hits:
            flagged.append({"location": where, "hits": sorted(set(hits))})
    flagged += _audit_ooxml_parts(source, literals, gen_pats)
    flagged += _audit_ooxml_human_attrs(source, regex_rules)
    flagged += _audit_chart_caches(source, regex_rules)
    flagged += _audit_custom_data(source, regex_rules)
    return flagged


# ---------- ディスパッチ ----------

TEXT_SUFFIXES = {".txt", ".md", ".csv", ".log", ".ini", ".json", ".xml", ".html", ".htm"}

# 旧形式は Microsoft Office で新形式に変換してから処理する（legacy_office.py）
from legacy_office import LEGACY_TO_MODERN, LegacyConversionError, convert_legacy_bytes

# 画像ファイル単体は画面で囲んだ範囲を黒塗りし、埋め込み情報を取り除く（image_mask.py）
from image_mask import IMAGE_SUFFIXES, ImageNotSupported, audit_image, mask_image

SUPPORTED_SUFFIXES = ({".pdf", ".docx", ".xlsx", ".pptx"} | TEXT_SUFFIXES | set(LEGACY_TO_MODERN)
                      | IMAGE_SUFFIXES)
SUPPORTED_LABEL = "PDF・DOCX・XLSX・PPTX・旧形式(DOC/XLS/PPT)・画像(PNG/JPEG等)・テキスト"


def is_supported(filename: str) -> bool:
    suffix = Path(filename).suffix.lower()
    return suffix in SUPPORTED_SUFFIXES or suffix == ""


def output_suffix(filename: str) -> str:
    """出力ファイルの拡張子。旧形式は変換後の新形式で出力する"""
    suffix = Path(filename).suffix.lower()
    return LEGACY_TO_MODERN.get(suffix, suffix)


_CFB_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def reject_locked(filename: str, raw: bytes) -> None:
    """パスワードで保護されたファイルは中身を読めない。分かる言葉で止める
    （以前はPDFが「document closed or encrypted」というエラーになっていた）"""
    suffix = Path(filename).suffix.lower()
    if suffix == ".pdf":
        try:
            import fitz
            doc = fitz.open(stream=raw, filetype="pdf")
            locked = doc.needs_pass
            doc.close()
        except Exception:  # noqa: BLE001 壊れたPDF等は別の所で扱う
            return
        if locked:
            raise UnsupportedFormatError(
                "このPDFは開くときにパスワードが必要なため、処理できません。"
                "パスワードを入れて開き、パスワードを外して保存し直したPDFを選んでください")
    elif suffix in (".docx", ".xlsx", ".pptx") and raw[:8] == _CFB_MAGIC:
        raise UnsupportedFormatError(
            "このOfficeファイルはパスワードで保護（暗号化）されているため、処理できません。"
            "Officeで開いて［ファイル］→［情報］→［文書の保護］からパスワードを外し、"
            "保存し直したものを選んでください")


def as_modern(filename: str, raw: bytes) -> tuple[str, bytes]:
    """旧形式なら新形式に変換した (ファイル名, 内容) を、そうでなければそのまま返す。
    変換できなければ LegacyConversionError（UnsupportedFormatError の一種として扱う）。
    パスワードで保護されたファイルも UnsupportedFormatError"""
    reject_locked(filename, raw)
    suffix = Path(filename).suffix.lower()
    if suffix not in LEGACY_TO_MODERN:
        return filename, raw
    try:
        data = convert_legacy_bytes(raw, filename)
    except LegacyConversionError as e:
        raise UnsupportedFormatError(str(e)) from e
    return str(Path(filename).with_suffix(LEGACY_TO_MODERN[suffix])), data


# ---------- 作成者名 ----------
# Office の作成者・最終更新者・コメント/変更履歴の作成者、PDF の作成者・注釈の作成者には
# Windows のユーザー名やローマ字の氏名（suzuki.ichiro / Ichiro Suzuki）が自動で入る。
# 自動検出の候補に出ないため、値として入力しない限り残っていた。作成者欄から名前を集め、
# ファイル全体で消す（Excel のメモ本文の先頭「Ichiro Suzuki:」等も消える）。
_GENERIC_AUTHORS = {"user", "users", "admin", "administrator", "owner", "author", "unknown", "guest",
                    "windows user", "microsoft office user", "office user", "作成者", "ユーザー", "pc",
                    "windows ユーザー"}
_AUTHOR_ATTR = re.compile(r'\s(?:\w+:)?(?:author|userName)="([^"]+)"')
# displayName は Excel の人（xl/persons/）のものだけ。表（xl/tables/）の displayName は表の名前で、
# 人の名前として集めると「T1」等がファイル全体で《作成者》に置き換わっていた（132周目）
_AUTHOR_DISPLAY_ATTR = re.compile(r'<(?:\w+:)?person\b[^>]*?\sdisplayName="([^"]+)"')
# 名前を name 属性に持つ要素。chgData は PowerPoint の共同編集の変更履歴（ppt/changesInfos/）、
# userInfo は Excel の共有ブックの利用者一覧
_AUTHOR_NAME_ATTR = re.compile(r'<(?:\w+:)?(?:cmAuthor|author|person|chgData|userInfo)\b[^>]*?\sname="([^"]+)"')
_AUTHOR_ELEM = re.compile(r"<(?:\w+:)?(?:creator|lastModifiedBy|author)(?:\s[^>]*)?(?<!/)>([^<]+)</")
_USER_ID_ATTR = re.compile(r'\s(?:\w+:)?userId="([^"]+)"')
_CUSTOM_PERSON_PROP = re.compile(
    r'<property\b[^>]*\sname="_(?:AuthorEmail|AuthorEmailDisplayName)"[^>]*>\s*<vt:\w+>([^<]+)</vt:\w+>')
_EMAIL = re.compile(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}")


_HTML_AUTHOR_ELEM = re.compile(r"<o:(?:Author|LastAuthor)>([^<]+)</o:(?:Author|LastAuthor)>")
_HTML_AUTHOR_META = re.compile(
    r"""<meta\s+(?=[^>]*\bname\s*=\s*["']?author["']?)[^>]*\bcontent\s*=\s*(["'])([^"']*)\1""", re.I)


def _usable_author(name: str) -> str | None:
    name = name.strip()
    if len(name) < 2 or name.isdigit() or name.casefold() in _GENERIC_AUTHORS:
        return None
    return name


def _collect_author_names(path: Path) -> list[str]:
    """作成者欄（文書情報・コメント・変更履歴・注釈）に入っている名前を集める"""
    import html as _html
    import zipfile
    names: set[str] = set()
    suffix = path.suffix.lower()
    try:
        if suffix in _MARKUP_SUFFIXES:
            # Word・Excel が書き出した HTML の文書情報（o:Author 等）と、<meta name="author">
            text = _decode_text_bytes(path.read_bytes())
            names.update(_html.unescape(m) for m in _HTML_AUTHOR_ELEM.findall(text))
            names.update(_html.unescape(m[1]) for m in _HTML_AUTHOR_META.findall(text))
        elif suffix == ".pdf":
            import fitz
            doc = fitz.open(str(path))
            names.add(doc.metadata.get("author") or "")
            xmp = doc.get_xml_metadata() or ""
            for block in re.findall(r"<dc:creator>(.*?)</dc:creator>", xmp, re.S):
                names.update(_html.unescape(t) for t in re.findall(r"<rdf:li[^>]*>([^<]*)</rdf:li>", block))
            for page in doc:
                for annot in page.annots() or []:
                    names.add(annot.info.get("title") or "")
            doc.close()
        else:
            with zipfile.ZipFile(path) as z:
                for name in z.namelist():
                    if not name.endswith(".xml"):
                        continue
                    xml = z.read(name).decode("utf-8", "ignore")
                    if name == "docProps/core.xml" or any(k in xml for k in (
                            "author", "displayName", "chgData", "userName", "userInfo", "Author")):
                        for pat in (_AUTHOR_ATTR, _AUTHOR_NAME_ATTR, _AUTHOR_ELEM, _AUTHOR_DISPLAY_ATTR):
                            names.update(_html.unescape(m) for m in pat.findall(xml))
                    for uid in _USER_ID_ATTR.findall(xml):
                        names.update(_EMAIL.findall(_html.unescape(uid)))
                    if name == "docProps/app.xml":
                        # 「管理者」（プロパティの詳細）は人の名前
                        names.update(_html.unescape(m) for m in re.findall(r"<Manager>([^<]+)</Manager>", xml))
                    if name == "docProps/custom.xml":
                        # Outlook で添付して送ったときに付く、送った人のメールアドレスと表示名
                        for m in _CUSTOM_PERSON_PROP.finditer(xml):
                            names.add(_html.unescape(m.group(1)))
                        # 秘密度ラベルを付けた人（MSIP_Label_…_Owner）等。値に入ったメールアドレスは人を指す
                        for val in re.findall(r"<vt:\w+>([^<]+)</vt:\w+>", xml):
                            names.update(_EMAIL.findall(_html.unescape(val)))
                    if name.startswith("customXml/") and "UserInfo" in xml:
                        # SharePoint のライブラリの「人」の列（表示名とログイン名）
                        for block in re.findall(r"<(?:\w+:)?UserInfo\b.*?</(?:\w+:)?UserInfo>", xml, re.S):
                            names.update(_html.unescape(t) for t in re.findall(
                                r"<(?:\w+:)?DisplayName>([^<]+)</", block))
                            for acc in re.findall(r"<(?:\w+:)?AccountName>([^<]+)</", block):
                                names.update(_EMAIL.findall(_html.unescape(acc)))
    except Exception:  # noqa: BLE001 読めない場合は各形式の処理側でエラー・警告になる
        return []
    return sorted({n for n in (_usable_author(x) for x in names) if n}, key=len, reverse=True)


def _clear_pdf_creator_fields(path: Path):
    """PDFの作成アプリ欄（「Microsoft Word - ○○様_仕様書.docx」と元のファイル名が入る）と
    XMP（文書情報の写し。作成者・作成アプリを別に持つ）を取り除く"""
    import fitz
    doc = fitz.open(str(path))
    md = dict(doc.metadata or {})
    if not (md.get("creator") or doc.get_xml_metadata()):
        doc.close()
        return
    md["creator"] = ""
    doc.set_metadata({k: v for k, v in md.items() if k in (
        "author", "producer", "creator", "title", "format", "encryption", "creationDate",
        "modDate", "subject", "keywords", "trapped")} | {"creator": ""})
    doc.del_xml_metadata()
    tmp = path.with_suffix(".tmp.pdf")
    doc.save(str(tmp), garbage=3, deflate=True)
    doc.close()
    tmp.replace(path)


def _normalize_zip_bytes(data: bytes) -> bytes:
    """ZIP を、部品の中身だけで作り直す。ZIP そのものの注釈（全体・部品ごと）と付加情報（extra）には
    文字を自由に入れられ、元の ZIP の情報を引き継いで書き直すと残っていた（99周目）。
    部品の日時も揃える（編集した日時が分かるため）。中の ZIP（埋め込んだ Office 文書）も同じく作り直す"""
    import io
    import zipfile
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            items = [(i.filename, z.read(i.filename)) for i in z.infolist()]
    except (zipfile.BadZipFile, OSError, RuntimeError):
        return data
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, body in items:
            if body[:4] == b"PK\x03\x04":
                body = _normalize_zip_bytes(body)
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o600 << 16
            z.writestr(info, body)
    return buf.getvalue()


def _drop_ooxml_signatures(input_path: Path, output_path: Path) -> None:
    """デジタル署名（_xmlsignatures/。署名者の証明書＝名前・会社名・メールアドレス、署名のコメント）を
    取り除く（115周目）。マスクで中身が変わると署名はどのみち無効になり、証明書の中の名前は Base64 の中の
    さまざまな文字コードで入るので、書き換えて残すより取り除く。Excel は保存し直しで黙って消えていた"""
    import zipfile
    try:
        with zipfile.ZipFile(input_path) as z:
            had = any(n.startswith("_xmlsignatures/") for n in z.namelist())
        with zipfile.ZipFile(output_path) as z:
            infos = z.infolist()
            parts = {i.filename: z.read(i.filename) for i in infos}
    except (zipfile.BadZipFile, OSError):
        return
    drop = {n for n in parts if n.startswith("_xmlsignatures/")}
    if drop:
        rels = parts.get("_rels/.rels", b"").decode("utf-8", "replace")
        rels = re.sub(r'<Relationship\b[^>]*digital-signature[^>]*/>', "", rels)
        parts["_rels/.rels"] = rels.encode("utf-8")
        ct = parts.get("[Content_Types].xml", b"").decode("utf-8", "replace")
        ct = re.sub(r'<Override\b[^>]*PartName="/_xmlsignatures/[^"]*"[^>]*/>', "", ct)
        ct = re.sub(r'<Default\b[^>]*digital-signature[^>]*/>', "", ct)
        parts["[Content_Types].xml"] = ct.encode("utf-8")
        with zipfile.ZipFile(output_path, "w", zipfile.ZIP_DEFLATED) as z:
            for info in infos:
                if info.filename not in drop:
                    z.writestr(info, parts[info.filename])
    if had:
        _warn("デジタル署名（署名者の証明書＝名前・会社名・メールアドレス、署名のコメント）を取り除きました"
              "（マスクで中身が変わると署名はどのみち無効になるため）。マスクではなく欠落です")


def _normalize_ooxml_zip(path: Path) -> None:
    data = path.read_bytes()
    new = _normalize_zip_bytes(data)
    if new != data:
        path.write_bytes(new)


def process_file(input_path: Path, output_path: Path, rules: list[MaskRule], image_xrefs: list[int] | None = None, regions: list[dict] | None = None, line_texts: list[str] | None = None, generalize: bool = False, image_parts: list[str] | None = None) -> list[str]:
    """1ファイルをマスクする。戻り値は処理中の警告（マスクできなかった箇所等）。
    非対応形式は UnsupportedFormatError（コピーもしない）。"""
    suffix = input_path.suffix.lower()
    if not is_supported(input_path.name):
        raise UnsupportedFormatError(
            f"このファイル形式（{suffix}）には対応していないため処理できません。"
            f"対応形式: {SUPPORTED_LABEL}")
    if suffix in LEGACY_TO_MODERN:
        return _process_legacy(input_path, output_path, rules, image_parts)
    if suffix in (".pdf", ".docx", ".xlsx", ".pptx"):
        reject_locked(input_path.name, input_path.read_bytes())
    _reset_warnings()
    if suffix in (".pdf", ".docx", ".xlsx", ".pptx") or suffix in _MARKUP_SUFFIXES:
        authors = _collect_author_names(input_path)
        if authors:
            rules = list(rules) + _literal_rules(authors, "《作成者》")
            if suffix == ".pdf":
                line_texts = list(line_texts or []) + [a for a in authors if a not in (line_texts or [])]
            _warn(f"作成者・更新者・コメントの作成者に入っていた名前（{len(authors)}件）を、"
                  "ファイル全体で《作成者》に置き換えました")
    if suffix == ".pdf":
        count = mask_pdf(input_path, output_path, rules, image_xrefs, regions, line_texts, generalize)
        _clear_pdf_creator_fields(output_path)
        _strip_pdf_image_metadata(output_path)
        print(f"  [PDF ]  {count:4d}箇所 黒塗り  → {output_path.name}")
    elif suffix == ".docx":
        count = mask_docx(input_path, output_path, rules, image_parts)
        print(f"  [DOCX]  {count:4d}箇所 ラベル置換 → {output_path.name}")
    elif suffix == ".xlsx":
        count = mask_xlsx(input_path, output_path, rules, image_parts)
        print(f"  [XLSX]  {count:4d}箇所 ラベル置換 → {output_path.name}")
    elif suffix == ".pptx":
        count = mask_pptx(input_path, output_path, rules, image_parts)
        print(f"  [PPTX]  {count:4d}箇所 ラベル置換 → {output_path.name}")
    elif suffix in IMAGE_SUFFIXES:
        try:
            count, image_warnings = mask_image(input_path, output_path, regions)
        except ImageNotSupported as e:
            raise UnsupportedFormatError(str(e)) from e
        for w in image_warnings:
            _warn(w)
        print(f"  [IMG ]  {count:4d}範囲 黒塗り  → {output_path.name}")
    else:
        count = mask_text_file(input_path, output_path, rules)
        print(f"  [TEXT]  {count:4d}箇所 ラベル置換 → {output_path.name}")
    if suffix in (".docx", ".xlsx", ".pptx"):
        _drop_ooxml_signatures(input_path, output_path)
        _normalize_ooxml_zip(output_path)  # ZIP そのものの注釈・付加情報を残さない
    return collected_warnings()


def _process_legacy(input_path: Path, output_path: Path, rules: list[MaskRule],
                    image_parts: list[str] | None) -> list[str]:
    """旧形式: Microsoft Office で新形式に変換してからマスクする。出力は新形式"""
    import tempfile
    suffix = input_path.suffix.lower()
    modern = LEGACY_TO_MODERN[suffix]
    name, data = as_modern(input_path.name, input_path.read_bytes())
    if output_path.suffix.lower() != modern:
        output_path = output_path.with_suffix(modern)
    with tempfile.TemporaryDirectory() as tmp:
        converted = Path(tmp) / ("converted" + modern)
        converted.write_bytes(data)
        warnings = process_file(converted, output_path, rules, image_parts=image_parts)
    return [f"旧形式（{suffix}）を Microsoft Office で {modern} に変換してからマスクしました。"
            f"出力は {modern} 形式です"] + warnings


def _process_cli(f: Path, out: Path, rules: list[MaskRule]):
    try:
        process_file(f, out, rules)
    except UnsupportedFormatError as e:
        # 未マスクの原本を出力先に置かない（フォルダごと社外に渡されると漏れる）
        print(f"  [SKIP]  処理できないため出力しません: {f.name}（{e}）")


# ---------- メイン ----------

def main():
    parser = argparse.ArgumentParser(
        description="マスクツール: 機密情報を隠蔽して共有可能なファイルを生成する",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("input", help="入力ファイルまたはフォルダ")
    parser.add_argument("--config", required=True, help="マスク設定ファイル (YAML)")
    parser.add_argument("--output", help="出力先ファイル/フォルダ（省略時は自動命名）")
    parser.add_argument(
        "--suffix", default="_masked",
        help="出力ファイルに付加するサフィックス（デフォルト: _masked）"
    )
    args = parser.parse_args()

    rules = load_rules(args.config)
    if not rules:
        print("警告: マスクルールが0件です。mask_config.yaml を確認してください。")
        return

    print(f"マスクルール: {len(rules)}件 読み込み完了")

    input_path = Path(args.input)
    if not input_path.exists():
        sys.exit(f"エラー: 入力パスが見つかりません: {input_path}")

    if input_path.is_dir():
        output_dir = Path(args.output) if args.output else input_path.parent / (input_path.name + args.suffix)
        output_dir.mkdir(parents=True, exist_ok=True)
        files = sorted(f for f in input_path.rglob("*") if f.is_file())
        print(f"フォルダ処理: {len(files)}ファイル → {output_dir}/")
        for f in files:
            rel = f.relative_to(input_path)
            out = (output_dir / rel).with_suffix(output_suffix(f.name))
            out.parent.mkdir(parents=True, exist_ok=True)
            _process_cli(f, out, rules)
    else:
        if args.output:
            output_path = Path(args.output)
        else:
            output_path = input_path.parent / (input_path.stem + args.suffix + output_suffix(input_path.name))
        _process_cli(input_path, output_path, rules)

    print("完了")


if __name__ == "__main__":
    main()
