"""行間が詰まった PDF で、黒塗りが上下の行の文字まで消さないこと

ブラウザで印刷した PDF（通販の領収書のフッター等）は行間が狭く、文字の枠（字体の高さ）が上下の行と重なる。
黒塗りの範囲を文字の枠＋余白で作ると、隣の行の同じ横位置の文字まで取り除かれ、
「パーソナライズド広告規約」が「パ　　約」のように欠けていた（黒い四角は出ないので、欠落に気づきにくい）。
"""
import io
import json

import fitz
import pytest

from leak_check import pdf_leaks

SECRET = "瑞穂野ケミカル"
ABOVE = "利用規約 パーソナライズド広告規約 各種規約"
BELOW = "特定商取引法に基づく表示 プライバシー規約 ヘルプ"


@pytest.fixture
def client():
    from app import app
    app.config["TESTING"] = True
    return app.test_client()


def build(path, gap, middle):
    doc = fitz.open()
    page = doc.new_page()
    for i, text in enumerate([ABOVE, middle, BELOW]):
        page.insert_text((40, 100 + gap * i), text, fontname="japan", fontsize=9)
    doc.save(path)
    return path


# 値の渡し方ごとに黒塗りの範囲の作り方が違う: 入力欄＝文字の検索、PDF の候補（行）＝分かれた文字をつなぐ方（余白1つき）
def page_line(raw):
    """画面で PDF の行にチェックを付けたときに送られる形: 行の文字と、行の範囲（candidate_regions）。
    以前のテストは candidate_texts だけを送っていて、範囲の経路（囲んだ範囲と同じ塗り方）を通っていなかった"""
    import mask_tool
    line = [x for x in mask_tool.extract_page_text_candidates(raw, 0) if SECRET in x["text"]][0]
    x0, y0, x1, y1 = line["bbox"]
    return {"candidate_texts": json.dumps([line["text"]]),
            "candidate_regions": json.dumps([{"page": 0, "x0": x0, "y0": y0, "x1": x1, "y1": y1, "allPages": False}])}


HOW = {"field": lambda raw: {"literal_values": SECRET},
       "page_candidate": lambda raw: {"candidate_texts": json.dumps([SECRET])},
       "page_line": page_line,
       "scan_candidate": lambda raw: {"auto_scan_candidates": json.dumps([{"value": SECRET, "label": "会社名"}])}}


@pytest.mark.parametrize("how", list(HOW))
@pytest.mark.parametrize("gap", [9, 10, 10.8, 11, 12])
@pytest.mark.parametrize("middle", [f"(c) 1996-2026, {SECRET} またはその関連会社", f"{SECRET}株式会社"],
                         ids=["part_of_line", "whole_line"])
def test_neighbor_lines_are_kept(client, tmp_path, gap, middle, how):
    src = build(tmp_path / "in.pdf", gap, middle)
    resp = client.post("/process", data={**HOW[how](src.read_bytes()), "file": (io.BytesIO(src.read_bytes()), "in.pdf")},
                       content_type="multipart/form-data")
    assert resp.status_code == 200, resp.get_data(as_text=True)
    out = tmp_path / "out.pdf"
    out.write_bytes(resp.data)
    assert not pdf_leaks(out, [SECRET, "瑞穂野", "ケミカル"])
    text = fitz.open(out)[0].get_text()
    assert ABOVE in text and BELOW in text, text
