"""画面の各経路は、アップロードされた原本（客先名などが入っている）やマスク済みファイルを
システムの一時フォルダーに残さない。

確かめ方: 一時フォルダーの場所をテスト用の空のフォルダーに差し替え、応答の後に何も残っていないことを見る
（mkdtemp に限らず、一時ファイルのどの作り方でも残れば落ちる）"""
import io
import os
import tempfile

import pytest

import app as app_module
from builders import make_docx, make_pdf, make_pptx, make_xlsx, png_bytes
from mask_tool import UnsupportedFormatError


def make_txt(path, secrets):
    path.write_text("客先 " + " ".join(secrets.values()), encoding="utf-8")
    return path


def make_png(path, secrets):
    path.write_bytes(png_bytes())
    return path


MAKERS = [(make_docx, "in.docx"), (make_xlsx, "in.xlsx"), (make_pptx, "in.pptx"),
          (make_pdf, "in.pdf"), (make_txt, "in.txt"), (make_png, "in.png")]


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


class TmpRoot:
    def __init__(self, path, made):
        self.path, self.made = path, made


@pytest.fixture
def tmp_root(tmp_path, monkeypatch):
    """一時フォルダーの場所。ここに作られたものを覚えておく（消した後でも「作った」ことは分かる）"""
    root = tmp_path / "system_tmp"
    root.mkdir()
    monkeypatch.setattr(tempfile, "tempdir", str(root))
    made = []
    real = tempfile.mkdtemp
    monkeypatch.setattr(tempfile, "mkdtemp", lambda *a, **k: made.append(real(*a, **k)) or made[-1])
    return TmpRoot(root, made)


def post(path, src, form=None):
    data = dict(form or {})
    data["file"] = (io.BytesIO(src.read_bytes()), src.name)
    return app_module.app.test_client().post(path, data=data, content_type="multipart/form-data")


def left(root):
    return sorted(os.listdir(root.path))


@pytest.mark.parametrize("maker,name", MAKERS)
def test_process_leaves_no_temp_files(tmp_path, tmp_root, secrets, secret_map, maker, name):
    """/process は、原本の写し（input.*）とマスク済みファイル（output.*）を残さない。検査も済んでいる"""
    src = maker(tmp_path / name, secret_map)
    resp = post("/process", src, {"val_0": secrets[0]})
    assert resp.status_code == 200 and len(resp.data) > 0
    assert "X-Mask-Audit" in resp.headers and "X-Mask-Audit-Error" not in resp.headers
    assert left(tmp_root) == []
    assert not any(os.path.exists(d) for d in tmp_root.made)


def test_process_restorable_leaves_no_temp_files(tmp_path, tmp_root, secrets, secret_map):
    """番号付きの目印（元に戻せる形）でも残さない"""
    src = make_docx(tmp_path / "in.docx", secret_map)
    resp = post("/process", src, {"val_0": secrets[0], "restorable": "on"})
    assert resp.status_code == 200 and "X-Mask-Table" in resp.headers
    assert left(tmp_root) == []


@pytest.mark.parametrize("error,status", [(UnsupportedFormatError("だめ"), 400), (RuntimeError("boom"), 500)])
def test_process_error_leaves_no_temp_files(tmp_path, tmp_root, monkeypatch, secrets, secret_map, error, status):
    """処理が失敗して 400/500 で返るときも、保存済みの原本の写しを残さない"""
    def fail(*a, **k):
        raise error
    monkeypatch.setattr(app_module, "process_file", fail)
    src = make_docx(tmp_path / "in.docx", secret_map)
    resp = post("/process", src, {"val_0": secrets[0]})
    assert resp.status_code == status
    assert tmp_root.made, "原本を保存する前に返っている（この確かめになっていない）"
    assert left(tmp_root) == []


@pytest.mark.parametrize("name,target", [("in.docx", "audit_file"), ("in.pdf", "audit_pdf")])
def test_process_audit_error_leaves_no_temp_files(tmp_path, tmp_root, monkeypatch, secrets, secret_map, name, target):
    """マスク後検査が例外で失敗したときも残さない（ファイルは返り、検査できなかったことが伝わる）"""
    def fail(*a, **k):
        raise RuntimeError("boom")
    monkeypatch.setattr(app_module, target, fail)
    maker = make_pdf if name.endswith(".pdf") else make_docx
    src = maker(tmp_path / name, secret_map)
    resp = post("/process", src, {"val_0": secrets[0]})
    assert resp.status_code == 200 and len(resp.data) > 0
    assert "X-Mask-Audit-Error" in resp.headers
    assert left(tmp_root) == []


def test_process_rejected_before_saving_leaves_no_temp_files(tmp_path, tmp_root, secrets):
    """非対応の形式・ルールなしで早く返る経路でも残さない"""
    odt = tmp_path / "a.odt"
    odt.write_bytes(secrets[0].encode("utf-8"))
    assert post("/process", odt, {"val_0": secrets[0]}).status_code == 400
    txt = tmp_path / "a.txt"
    txt.write_text(secrets[0], encoding="utf-8")
    assert post("/process", txt).status_code == 400
    assert left(tmp_root) == []


# 画面が実際に送る組み合わせ（templates/index.html: ページ表示は PDF・画像、画像一覧は PDF・Office、候補検出は全形式）
PREVIEWS = ([("/scan_candidates", m, n) for m, n in MAKERS]
            + [("/render_pages", m, n) for m, n in MAKERS if n.endswith((".pdf", ".png"))]
            + [("/extract_images", m, n) for m, n in MAKERS if not n.endswith((".txt", ".png"))])


@pytest.mark.parametrize("route,maker,name", PREVIEWS)
def test_preview_routes_leave_no_temp_files(tmp_path, tmp_root, secret_map, route, maker, name):
    """マスク前の下調べ（ページ表示・候補検出・画像一覧）も原本の写しを残さない"""
    src = maker(tmp_path / name, secret_map)
    resp = post(route, src)
    assert resp.status_code == 200 and "error" not in resp.get_json()
    assert left(tmp_root) == []
