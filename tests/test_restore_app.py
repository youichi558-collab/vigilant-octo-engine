"""画面(Flask)の「あとで元に戻せるようにする」と /restore"""
import base64
import io
import json
import urllib.parse

import docx
import openpyxl
import pytest

from builders import make_docx, make_pdf, make_xlsx
from leak_check import ooxml_leaks
from restore_helpers import TOKEN, all_text


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def process(client, path, secrets, **form):
    data = {f"val_{i}": s for i, s in enumerate(secrets)}
    data.update(form)
    data["file"] = (io.BytesIO(path.read_bytes()), path.name)
    return client.post("/process", data=data, content_type="multipart/form-data")


def header_json(resp, name):
    return json.loads(base64.b64decode(resp.headers[name]).decode())


def filename_of(resp):
    cd = resp.headers["Content-Disposition"]
    return urllib.parse.unquote(cd.split("filename*=UTF-8''")[1]) if "filename*=" in cd else cd.split("filename=")[1]


def restore(client, original, edited, table, names=("原本.docx", "編集後.docx", "対応表.json")):
    data = {}
    for key, content, name in zip(("original", "edited", "table"), (original, edited, table), names):
        if content is not None:
            data[key] = (io.BytesIO(content), name)
    return client.post("/restore", data=data, content_type="multipart/form-data")


def test_process_without_option_has_no_table(client, tmp_path, secrets, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    resp = process(client, src, secrets)
    assert resp.status_code == 200
    assert "X-Mask-Table" not in resp.headers and "X-Mask-Table-Name" not in resp.headers
    (tmp_path / "out.docx").write_bytes(resp.data)
    assert not TOKEN.search(all_text(tmp_path / "out.docx"))


@pytest.mark.parametrize("maker,name", [(make_docx, "納入仕様書.docx"), (make_xlsx, "台帳.xlsx")])
def test_process_restorable_returns_table_once(client, tmp_path, secrets, secret_map, maker, name):
    src = maker(tmp_path / name, secret_map)
    resp = process(client, src, secrets, restorable="on")
    assert resp.status_code == 200
    assert header_json(resp, "X-Mask-Audit") == []
    out = tmp_path / ("out" + src.suffix)
    out.write_bytes(resp.data)
    assert not ooxml_leaks(out, secrets)
    masked_name = filename_of(resp)
    table_name = base64.b64decode(resp.headers["X-Mask-Table-Name"]).decode()
    assert table_name == masked_name.rsplit(".", 1)[0] + "_対応表（社外に出さない）.json"
    got = client.get("/restore_table/" + resp.headers["X-Mask-Table"])
    assert got.status_code == 200 and filename_of(got) == table_name
    table = json.loads(got.data.decode("utf-8"))
    assert table["masked_file"] == masked_name and table["original_file"] == name
    assert {e["original"] for e in table["entries"].values()} >= set(secrets)
    # 対応表の中身はマスク済みファイルに入っていない
    assert not any(e["original"] in all_text(out) for e in table["entries"].values())
    assert client.get("/restore_table/" + resp.headers["X-Mask-Table"]).status_code == 404
    assert client.get("/restore_table/nothing").status_code == 404


def test_process_restorable_pdf_has_no_table(client, tmp_path, secrets, secret_map):
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    resp = process(client, src, secrets, restorable="on")
    assert resp.status_code == 200 and "X-Mask-Table" not in resp.headers
    assert any("元に戻せません" in w for w in header_json(resp, "X-Mask-Warnings"))


def test_restore_roundtrip(client, tmp_path, secrets, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    resp = process(client, src, secrets, restorable="on")
    table = client.get("/restore_table/" + resp.headers["X-Mask-Table"]).data
    back = restore(client, src.read_bytes(), resp.data, table, ("in.docx", filename_of(resp), "t.json"))
    assert back.status_code == 200
    name = filename_of(back)
    assert name.startswith("元に戻した_") and name.endswith(".docx")
    report = header_json(back, "X-Restore-Report")
    assert report["problems"] == [] and report["restored"] > 5
    assert not any("名前が" in n and "違います" in n for n in report["notes"])
    (tmp_path / "r.docx").write_bytes(back.data)
    assert [p.text for p in docx.Document(tmp_path / "r.docx").paragraphs] == \
           [p.text for p in docx.Document(src).paragraphs]


def test_restore_xlsx_roundtrip(client, tmp_path, secrets, secret_map):
    src = make_xlsx(tmp_path / "in.xlsx", secret_map)
    resp = process(client, src, secrets, restorable="on")
    table = client.get("/restore_table/" + resp.headers["X-Mask-Table"]).data
    back = restore(client, src.read_bytes(), resp.data, table, ("in.xlsx", filename_of(resp), "t.json"))
    assert back.status_code == 200 and filename_of(back).endswith(".xlsx")
    report = header_json(back, "X-Restore-Report")
    assert report["problems"] == [] and report["cells_restored"] == 1
    (tmp_path / "r.xlsx").write_bytes(back.data)
    a, b = openpyxl.load_workbook(src), openpyxl.load_workbook(tmp_path / "r.xlsx")
    assert a.sheetnames == b.sheetnames and a.worksheets[0]["D1"].value == b.worksheets[0]["D1"].value


def test_restore_name_mismatch_is_note_only(client, tmp_path, secrets, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    resp = process(client, src, secrets, restorable="on")
    table = client.get("/restore_table/" + resp.headers["X-Mask-Table"]).data
    back = restore(client, src.read_bytes(), resp.data, table, ("別名.docx", "協力会社から戻り.docx", "t.json"))
    assert back.status_code == 200
    notes = header_json(back, "X-Restore-Report")["notes"]
    assert any("原本のファイル名" in n for n in notes) and any("編集後のファイル名" in n for n in notes)


def test_restore_errors(client, tmp_path, secrets, secret_map):
    src = make_docx(tmp_path / "in.docx", secret_map)
    resp = process(client, src, secrets, restorable="on")
    table = client.get("/restore_table/" + resp.headers["X-Mask-Table"]).data
    r = restore(client, src.read_bytes(), resp.data, None)
    assert r.status_code == 400 and "対応表" in r.get_json()["error"]
    r = restore(client, None, resp.data, table)
    assert r.status_code == 400 and "原本" in r.get_json()["error"]
    r = restore(client, src.read_bytes(), resp.data, b"{broken")
    assert r.status_code == 400 and "対応表として読めません" in r.get_json()["error"]
    r = restore(client, src.read_bytes(), b"%PDF-1.4", table, ("a.docx", "b.pdf", "t.json"))
    assert r.status_code == 400 and "Word" in r.get_json()["error"]
    r = restore(client, src.read_bytes(), b"broken", table)
    assert r.status_code == 400 and "開けません" in r.get_json()["error"]
    # 原本と編集後を取り違えた（原本には目印が無い）: 止めずに、戻した所が 0 と分かる
    r = restore(client, resp.data, src.read_bytes(), table)
    assert r.status_code == 200 and header_json(r, "X-Restore-Report")["restored"] == 0
    assert "1つも見つかりませんでした" in header_json(r, "X-Restore-Report")["problems"][0]
