"""画像ファイル単体（PNG・JPEG等）のマスク。

- 画面で囲んだ範囲を黒く塗る。画像の中の文字は読めない（OCRなし）ので、
  自動検出もマスク後検査もしない。その旨を必ず警告で知らせる。
- 撮影日時・GPS位置・作成者・コメント・XMP・PNGのテキスト・ICCプロファイル・
  EXIF内の縮小画像（元画像がそのまま写っている）・ファイル末尾の余分なデータは、
  画素だけを新しい画像に写して保存し直すことで、すべて取り除く。
- スマホ写真は縦横を EXIF の向き情報で指定している。画面に見えた向きに回してから
  塗り、向き情報は消す（画面で囲んだ座標と、塗る位置がずれないようにする）。
"""
from __future__ import annotations

import io
import math
from pathlib import Path

IMAGE_SUFFIXES = {".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff", ".webp"}

PREVIEW_MAX_SIDE = 1600

NO_OCR_WARNING = ("画像の中の文字は自動では検出・検査できません。黒塗りした範囲と、"
                  "ほかに隠すべき文字が写っていないかを目視で確認してください")
NO_REGION_WARNING = ("黒塗りする範囲が指定されていません。画像は元のままで、"
                     "埋め込み情報（撮影日時・位置情報・作成者等）だけを取り除きました")

_SAVE_FORMAT = {".png": "PNG", ".jpg": "JPEG", ".jpeg": "JPEG", ".bmp": "BMP", ".gif": "GIF",
                ".tif": "TIFF", ".tiff": "TIFF", ".webp": "WEBP"}

# 画素以外の情報のうち、内容を持ち得るもの（Pillow の info のキー）
_INFO_KINDS = {
    "exif": "EXIF（撮影日時・位置情報・作成者等）",
    "xmp": "XMP",
    "XML:com.adobe.xmp": "XMP",
    "comment": "コメント",
    "icc_profile": "ICCプロファイル",
    "photoshop": "IPTC/Photoshop情報",
    "Description": "説明", "Author": "作成者", "Comment": "コメント", "Title": "タイトル",
    "Copyright": "著作権", "Software": "ソフトウェア", "Source": "作成元",
}
# TIFFで内容を持ち得るタグ
_TIFF_TEXT_TAGS = {269: "文書名", 270: "説明", 285: "ページ名", 305: "ソフトウェア", 306: "日時",
                   315: "作成者", 316: "作成PC", 33432: "著作権", 700: "XMP", 33723: "IPTC",
                   34377: "Photoshop情報", 34665: "EXIF", 34853: "位置情報(GPS)", 37510: "ユーザーコメント"}


class ImageNotSupported(Exception):
    """この画像は処理できない（アニメーション・複数ページ・壊れている等）"""


def _open(raw: bytes):
    from PIL import Image, ImageOps
    try:
        im = Image.open(io.BytesIO(raw))
        im.load()
    except Exception as e:  # noqa: BLE001
        raise ImageNotSupported(f"画像として読み込めませんでした（{e}）") from e
    notes = []
    frames = getattr(im, "n_frames", 1)
    if frames > 1:
        if im.format == "MPO":
            # スマホの JPEG に付く2枚目以降（深度マップ・別アングル等）。1枚目だけ残す
            im.seek(0)
            notes.append(f"JPEG に含まれていた2枚目以降の画像（{frames - 1}枚: 深度マップ等）は取り除きました")
        else:
            raise ImageNotSupported(
                f"複数ページ・アニメーションの画像（{frames}コマ）には対応していません。"
                "1枚ずつの画像に分けてから処理してください")
    kinds = []
    for key, label in _INFO_KINDS.items():
        if im.info.get(key) and label not in kinds:
            kinds.append(label)
    if getattr(im, "text", None):
        kinds.append("PNGのテキスト")
    tags = getattr(im, "tag_v2", None)
    if tags:
        kinds += [label for tag, label in _TIFF_TEXT_TAGS.items() if tag in tags and label not in kinds]
    oriented = ImageOps.exif_transpose(im) or im
    return oriented, kinds, notes


def _working_copy(im):
    """画素だけを持つ新しい画像（info・EXIF 等は一切引き継がない）"""
    from PIL import Image
    has_alpha = im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info)
    if im.mode in ("RGB", "L"):
        work = im
    elif has_alpha:
        work = im.convert("RGBA")
    else:
        try:
            work = im.convert("RGB")
        except Exception:  # noqa: BLE001
            work = im.convert("L").convert("RGB")
    clean = Image.frombytes(work.mode, work.size, work.tobytes())
    if clean.mode == "RGBA":
        # 完全に透明な画素の下に残った色も消す（見えないが中身は残っている）
        alpha = clean.getchannel("A").point(lambda v: 255 if v else 0)
        clean = Image.composite(clean, Image.new("RGBA", clean.size, (0, 0, 0, 0)), alpha)
    return clean


def _fill(mode):
    return {"RGB": (0, 0, 0), "RGBA": (0, 0, 0, 255), "L": 0}.get(mode, 0)


def image_size(raw: bytes) -> tuple[int, int]:
    """画面に見える向きでの大きさ（幅, 高さ）"""
    im, _, _ = _open(raw)
    return im.size


def render_image_preview(raw: bytes) -> dict:
    """画面の範囲選択用のプレビュー。座標は実際の画素（向きを直した後）で返す"""
    import base64
    im, _, _ = _open(raw)
    w, h = im.size
    view = _working_copy(im)
    scale = min(1.0, PREVIEW_MAX_SIDE / max(w, h))
    if scale < 1.0:
        view = view.resize((max(1, round(w * scale)), max(1, round(h * scale))))
    buf = io.BytesIO()
    if view.mode == "RGBA":
        view.save(buf, "PNG")
        mime = "png"
    else:
        view.convert("RGB").save(buf, "JPEG", quality=85)
        mime = "jpeg"
    return {"page": 0, "pdf_width": w, "pdf_height": h,
            "image": f"data:image/{mime};base64,{base64.b64encode(buf.getvalue()).decode()}"}


def mask_image(src: Path, dst: Path, regions: list[dict] | None) -> tuple[int, list[str]]:
    """範囲を黒塗りし、埋め込み情報を除いて保存する。戻り値は (塗った範囲の数, 警告)"""
    from PIL import ImageDraw
    suffix = Path(dst).suffix.lower()
    im, kinds, warnings = _open(Path(src).read_bytes())
    work = _working_copy(im)
    w, h = work.size
    draw = ImageDraw.Draw(work)
    count = 0
    for r in regions or []:
        try:
            x0, y0, x1, y1 = (float(r[k]) for k in ("x0", "y0", "x1", "y1"))
        except (KeyError, TypeError, ValueError):
            continue
        x0, x1 = sorted((x0, x1))
        y0, y1 = sorted((y0, y1))
        # 端数は外側へ広げる（塗り残しより塗りすぎを選ぶ）
        x0, y0 = max(0, math.floor(x0)), max(0, math.floor(y0))
        x1, y1 = min(w - 1, math.ceil(x1)), min(h - 1, math.ceil(y1))
        if x1 < x0 or y1 < y0:
            continue
        draw.rectangle([x0, y0, x1, y1], fill=_fill(work.mode))
        count += 1

    fmt = _SAVE_FORMAT.get(suffix, "PNG")
    out = work
    kw: dict = {}
    if fmt == "JPEG":
        out = work.convert("RGB") if work.mode == "RGBA" else work
        kw = {"quality": 95}
    elif fmt == "WEBP":
        kw = {"quality": 95}
    out.save(dst, fmt, **kw)

    if not regions or count == 0:
        warnings.append(NO_REGION_WARNING)
    if kinds:
        warnings.append("画像の埋め込み情報を取り除きました: " + "、".join(kinds))
    warnings.append(NO_OCR_WARNING)
    return count, warnings


def audit_image(raw: bytes, literal_texts: list[str] | None = None) -> list[dict]:
    """マスク後の画像に埋め込み情報や入力値が残っていないか調べる（画像の中の文字は調べられない）"""
    flagged = []
    try:
        _, kinds, _ = _open(raw)
    except ImageNotSupported as e:
        return [{"location": "画像", "hits": [str(e)]}]
    if kinds:
        flagged.append({"location": "埋め込み情報", "hits": kinds})
    hits = []
    for t in literal_texts or []:
        t = t.strip()
        if not t:
            continue
        forms = [t.encode("utf-8"), t.encode("utf-16-le"), t.encode("utf-16-be")]
        try:
            forms.append(t.encode("cp932"))
        except UnicodeEncodeError:
            pass
        if any(f in raw for f in forms):
            hits.append(t)
    if hits:
        flagged.append({"location": "内部データ", "hits": hits})
    return flagged
