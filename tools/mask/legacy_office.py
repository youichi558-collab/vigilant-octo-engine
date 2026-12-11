"""旧形式（.doc / .xls / .ppt）を Microsoft Office で新形式に変換する。

旧形式は独自のバイナリ形式で、中の文字を安全に書き換える手段がない。そこで Windows の
Microsoft Office（Word / Excel / PowerPoint）を PowerShell から自動操作して新形式
（.docx / .xlsx / .pptx）に保存し直し、その後は新形式と同じマスク処理にかける。
出力も新形式になる。

変換時の安全策:
- マクロを動かさない（AutomationSecurity = 強制無効）。読み取り専用で開き、外部リンクを更新しない
- パスワード付きの Word / Excel はダミーのパスワードを渡して即エラーにする（入力待ちで固まらない）。
  PowerPoint は開く命令にパスワードを渡せないため、暗号化の印を事前に調べて変換しない
- PowerPoint は1台に1つしか起動しないので、利用者が開いているプレゼンがあれば終了させない
- 保存時に Office が「最終更新者」へ操作した人の名前を書き込むため、
  「個人情報を削除」(RemovePersonalInformation) を有効にして保存する
- ファイルのパスはスクリプトに埋め込まず環境変数で渡す（パス中の記号で命令が変わらない）
"""
import hashlib
import os
import subprocess
import tempfile
import threading
from collections import OrderedDict
from pathlib import Path

LEGACY_TO_MODERN = {".doc": ".docx", ".xls": ".xlsx", ".ppt": ".pptx"}

# 変換にかける時間の上限（秒）。Office がダイアログを出して止まった場合に備える
CONVERT_TIMEOUT = 180

# Word / Excel のパスワード付きファイルを、入力待ちにせず即エラーにするためのダミー
_DUMMY_PASSWORD = "__mask_tool_no_password__"


class LegacyConversionError(Exception):
    """旧形式を変換できなかった（Office が無い・パスワード付き・時間切れ等）"""


def modern_suffix(filename: str) -> str | None:
    """旧形式なら対応する新形式の拡張子、そうでなければ None"""
    return LEGACY_TO_MODERN.get(Path(filename).suffix.lower())


_COMMON_PROLOGUE = r"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
function Fail([string]$code, [string]$msg) { [Console]::Error.WriteLine("$code|$msg"); exit 1 }
"""

# Documents.Open(FileName, ConfirmConversions, ReadOnly, AddToRecentFiles, PasswordDocument)
_WORD_SCRIPT = _COMMON_PROLOGUE + r"""
$app = $null; $doc = $null
try {
  try { $app = New-Object -ComObject Word.Application } catch { Fail 'NO_OFFICE' 'Word' }
  $app.Visible = $false
  $app.DisplayAlerts = 0
  $app.AutomationSecurity = 3
  try {
    $doc = $app.Documents.Open($env:MASK_SRC, $false, $true, $false, '__PASSWORD__')
  } catch { Fail 'OPEN' $_.Exception.Message }
  $doc.RemovePersonalInformation = $true
  $doc.SaveAs2($env:MASK_DST, 16)
} catch { Fail 'CONVERT' $_.Exception.Message }
finally {
  if ($doc) { try { $doc.Close(0) } catch {} }
  if ($app) { try { $app.Quit(0) } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
}
""".replace("__PASSWORD__", _DUMMY_PASSWORD)

# Workbooks.Open(Filename, UpdateLinks, ReadOnly, Format, Password, WriteResPassword, IgnoreReadOnlyRecommended)
_EXCEL_SCRIPT = _COMMON_PROLOGUE + r"""
$app = $null; $wb = $null
$missing = [Reflection.Missing]::Value
try {
  try { $app = New-Object -ComObject Excel.Application } catch { Fail 'NO_OFFICE' 'Excel' }
  $app.Visible = $false
  $app.DisplayAlerts = $false
  $app.AskToUpdateLinks = $false
  $app.EnableEvents = $false
  $app.AutomationSecurity = 3
  try {
    $wb = $app.Workbooks.Open($env:MASK_SRC, 0, $true, $missing, '__PASSWORD__', $missing, $true)
  } catch { Fail 'OPEN' $_.Exception.Message }
  $wb.RemovePersonalInformation = $true
  $wb.SaveAs($env:MASK_DST, 51)
} catch { Fail 'CONVERT' $_.Exception.Message }
finally {
  if ($wb) { try { $wb.Close($false) } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($wb) }
  if ($app) { try { $app.Quit() } catch {}; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
  [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
""".replace("__PASSWORD__", _DUMMY_PASSWORD)

# Presentations.Open(FileName, ReadOnly, Untitled, WithWindow)。msoTrue = -1, msoFalse = 0
_POWERPOINT_SCRIPT = _COMMON_PROLOGUE + r"""
$app = $null; $pres = $null; $userHadOpen = 0
try {
  try { $app = New-Object -ComObject PowerPoint.Application } catch { Fail 'NO_OFFICE' 'PowerPoint' }
  $userHadOpen = $app.Presentations.Count
  $app.DisplayAlerts = 1
  $app.AutomationSecurity = 3
  try {
    $pres = $app.Presentations.Open($env:MASK_SRC, -1, 0, 0)
  } catch { Fail 'OPEN' $_.Exception.Message }
  $pres.RemovePersonalInformation = -1
  $pres.SaveAs($env:MASK_DST, 24)
} catch { Fail 'CONVERT' $_.Exception.Message }
finally {
  if ($pres) { try { $pres.Close() } catch {} }
  if ($app) {
    if ($userHadOpen -eq 0 -and $app.Presentations.Count -eq 0) { try { $app.Quit() } catch {} }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
  }
}
"""

OFFICE_SCRIPTS = {".doc": _WORD_SCRIPT, ".xls": _EXCEL_SCRIPT, ".ppt": _POWERPOINT_SCRIPT}
_APP_NAMES = {".doc": "Word", ".xls": "Excel", ".ppt": "PowerPoint"}

# 暗号化された .ppt に含まれるストリーム名（OLEのディレクトリにUTF-16で書かれる）
_PPT_ENCRYPTED_MARK = "EncryptedSummary".encode("utf-16-le")


def convert_with_office(src: Path, dst: Path) -> None:
    """Microsoft Office で src（旧形式）を dst（新形式）に保存する"""
    suffix = src.suffix.lower()
    app = _APP_NAMES[suffix]
    if os.name != "nt":
        raise LegacyConversionError(
            f"旧形式（{suffix}）の変換には Windows の Microsoft Office（{app}）が必要です")
    env = dict(os.environ, MASK_SRC=str(src.resolve()), MASK_DST=str(dst.resolve()))
    try:
        result = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
             "-Command", OFFICE_SCRIPTS[suffix]],
            env=env, capture_output=True, timeout=CONVERT_TIMEOUT)
    except FileNotFoundError:
        raise LegacyConversionError("PowerShell が見つからないため旧形式を変換できません")
    except subprocess.TimeoutExpired:
        raise LegacyConversionError(
            f"{app} での変換が {CONVERT_TIMEOUT} 秒以内に終わりませんでした。"
            f"{app} が確認画面を表示している可能性があります。{app} の画面を確認してください")
    err = result.stderr.decode("utf-8", "replace").strip()
    if result.returncode != 0 or not dst.exists():
        code, _, msg = err.partition("|")
        if code == "NO_OFFICE":
            raise LegacyConversionError(
                f"Microsoft Office（{app}）が見つからないため、旧形式（{suffix}）を変換できません")
        if code == "OPEN":
            raise LegacyConversionError(
                f"{app} でファイルを開けませんでした（パスワード付き・破損の可能性）: {msg}")
        raise LegacyConversionError(f"{app} での変換に失敗しました: {msg or err or result.returncode}")


# 変換方法（テストではここを差し替える）
_converter = convert_with_office


def set_converter(func):
    """変換方法を差し替える。戻り値は元の変換方法（テストで元に戻すため）"""
    global _converter
    previous, _converter = _converter, func
    return previous


# 同じファイルを候補検出・画像一覧・マスク実行で何度も変換しないよう、内容のハッシュで覚えておく。
# 変換結果が毎回同じだと保証されないため、画面で選んだ画像の場所（ZIP内のパス）を
# マスク実行時の変換結果と一致させる意味もある。
_CACHE_SIZE = 4
_cache: "OrderedDict[str, bytes]" = OrderedDict()
# 画面はファイルを選んだ時点で「候補検出」と「画像一覧」を同時に送る。
# Office は同時に複数の変換を走らせると衝突しやすく、同じファイルを二重に
# 変換するのも無駄なので、変換は1件ずつにして結果を共有する。
_lock = threading.Lock()


def convert_legacy_bytes(raw: bytes, filename: str) -> bytes:
    """旧形式のファイル内容を新形式のファイル内容に変換して返す"""
    suffix = Path(filename).suffix.lower()
    modern = LEGACY_TO_MODERN[suffix]
    if suffix == ".ppt" and _PPT_ENCRYPTED_MARK in raw:
        raise LegacyConversionError("パスワード付きの .ppt は変換できません。パスワードを外してから処理してください")
    key = hashlib.sha256(suffix.encode() + raw).hexdigest()
    with _lock:
        if key in _cache:
            _cache.move_to_end(key)
            return _cache[key]
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / ("input" + suffix)
            dst = Path(tmp) / ("converted" + modern)
            src.write_bytes(raw)
            try:
                _converter(src, dst)
            except LegacyConversionError:
                raise
            except Exception as e:  # 想定外の失敗も「変換できない」として画面に出す
                raise LegacyConversionError(f"{suffix} の変換に失敗しました: {e}") from e
            if not dst.exists():
                raise LegacyConversionError(f"変換結果のファイルが作られませんでした（{suffix} → {modern}）")
            data = dst.read_bytes()
        _cache[key] = data
        while len(_cache) > _CACHE_SIZE:
            _cache.popitem(last=False)
        return data


def clear_cache():
    _cache.clear()
