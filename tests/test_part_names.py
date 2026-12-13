"""Office 文書の中の部品の名前（ZIP 内のファイル名）に値が入っている場合（32周目）。

Office 自身は image1.png のような名前を付けるが、他のソフトが作った文書では、貼った画像の
元のファイル名（瑞穂野ケミカル_ロゴ.png）がそのまま部品の名前になることがある。
部品の名前は残り、参照（.rels）の方だけが書き換わって画像が切れていた。
"""
import io
import zipfile

import pytest

from builders import png_bytes
from leak_check import ooxml_leaks
from mask_tool import process_file
from app import build_literal_rules

VALUES = ["瑞穂野ケミカル"]
NEW = "瑞穂野ケミカル_ロゴ.png"


def _rename_media(path, old_prefix):
    zin = zipfile.ZipFile(path)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        old = next(n for n in zin.namelist() if n.startswith(old_prefix))
        old_base = old.rsplit("/", 1)[1]
        for it in zin.infolist():
            data = zin.read(it.filename)
            name = it.filename.rsplit("/", 1)[0] + "/" + NEW if it.filename == old else it.filename
            if name.endswith(".rels") or name == "[Content_Types].xml":
                data = data.replace(old_base.encode(), NEW.encode())
            zout.writestr(name, data)
    path.write_bytes(buf.getvalue())


def _pptx(path):
    from pptx import Presentation
    from pptx.util import Inches
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    s.shapes.add_picture(io.BytesIO(png_bytes()), Inches(1), Inches(1))
    prs.save(path)
    _rename_media(path, "ppt/media/")


def _docx(path):
    import docx
    d = docx.Document()
    d.add_paragraph("hello")
    d.add_picture(io.BytesIO(png_bytes()))
    d.save(path)
    _rename_media(path, "word/media/")


@pytest.mark.parametrize("kind,make", [("pptx", _pptx), ("docx", _docx)])
def test_part_name_with_value(tmp_path, kind, make):
    src = tmp_path / f"in.{kind}"
    make(src)
    assert any("部品名" in k for k in ooxml_leaks(src, VALUES)), "前提: 部品名に値が入っている"
    out = tmp_path / f"out.{kind}"
    process_file(src, out, build_literal_rules([(v, "《マスク》") for v in VALUES]))
    assert ooxml_leaks(out, VALUES) == {}
    # 画像が切れていない（参照先の部品がある）
    z = zipfile.ZipFile(out)
    names = set(z.namelist())
    media = [n for n in names if "/media/" in n]
    assert len(media) == 1, names
    rels = "".join(z.read(n).decode() for n in names if n.endswith(".rels"))
    assert media[0].rsplit("/", 1)[1] in rels, "参照と部品の名前がずれた"
    if kind == "pptx":
        from pptx import Presentation
        pic = Presentation(out).slides[0].shapes[0]
        assert pic.image.blob[:4] == b"\x89PNG"
    else:
        import docx
        d = docx.Document(out)
        blobs = [r.target_part.blob for r in d.part.rels.values() if "image" in r.reltype]
        assert blobs and blobs[0][:4] == b"\x89PNG"
