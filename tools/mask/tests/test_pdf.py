"""PDF: 黒塗り（文字が本当に消えていること）・画像・範囲指定・文書情報"""
import fitz
import pytest

from builders import make_pdf
from leak_check import pdf_leaks
from mask_tool import mask_pdf


@pytest.fixture
def secret_map(secrets):
    return dict(zip(("company", "person", "phone", "equip"), secrets))


def test_no_leak_with_rules(tmp_path, rules, secrets, secret_map):
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    assert pdf_leaks(src, secrets), "前提: 入力には機密値が入っている"
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, rules)
    assert pdf_leaks(out, secrets) == {}


def test_no_leak_with_candidate_texts_only(tmp_path, secrets, secret_map):
    """画面で候補をチェックした場合（文字単位照合のみ・ルールなし）"""
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, [], line_texts=secrets)
    assert pdf_leaks(out, secrets) == {}


def test_other_text_kept(tmp_path, rules, secret_map):
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, rules)
    with fitz.open(str(out)) as doc:
        text = doc[0].get_text()
    assert "納入先" in text and "御中" in text


def test_split_text_objects(tmp_path, secrets):
    """1つの値が複数のテキストオブジェクトに分かれている場合"""
    path = tmp_path / "in.pdf"
    doc = fitz.open()
    page = doc.new_page()
    page.insert_text((72, 72), "EQ-2024", fontname="helv", fontsize=11)
    x = 72 + fitz.get_text_length("EQ-2024", fontname="helv", fontsize=11)
    page.insert_text((x, 72), "-0815", fontname="helv", fontsize=11)
    doc.save(str(path))
    doc.close()
    out = tmp_path / "out.pdf"
    mask_pdf(path, out, [], line_texts=["EQ-2024-0815"])
    assert pdf_leaks(out, ["EQ-2024-0815", "0815"]) == {}


def test_selected_image_removed(tmp_path, rules, secret_map):
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    with fitz.open(str(src)) as doc:
        xrefs = [img[0] for img in doc[0].get_images()]
    assert xrefs
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, rules, image_xrefs=xrefs)
    with fitz.open(str(out)) as doc:
        page = doc[0]
        for img in page.get_images():
            pix = fitz.Pixmap(doc, img[0])
            if pix.n - pix.alpha >= 3:
                pix = fitz.Pixmap(fitz.csRGB, pix)
            samples = set(pix.samples[i:i + 3] for i in range(0, len(pix.samples), pix.n))
            assert samples <= {b"\x00\x00\x00", b"\xff\xff\xff"}, "元の画素が残っている"


def test_region_on_all_pages(tmp_path, secret_map):
    """範囲指定（全ページ）。範囲内の文字は抽出もできなくなる"""
    src = make_pdf(tmp_path / "in.pdf", secret_map, with_image=False)
    out = tmp_path / "out.pdf"
    region = {"page": 0, "allPages": True, "x0": 0, "y0": 50, "x1": 600, "y1": 80,
              "pdfW": 595, "pdfH": 842}
    mask_pdf(src, out, [], regions=[region])
    with fitz.open(str(out)) as doc:
        assert secret_map["company"] not in doc[0].get_text()
        assert secret_map["company"] not in doc[1].get_text()
        assert "担当" in doc[0].get_text()  # 範囲外は残る


@pytest.mark.xfail(strict=True, reason="未対応: XMPメタデータをマスクしない（文書情報のみ対応）")
def test_xmp_metadata(tmp_path, rules, secrets, secret_map):
    """XMPメタデータ（文書情報と別に保存され、ビューアによってはこちらを表示する）"""
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    with fitz.open(str(src)) as doc:
        doc.set_xml_metadata(
            '<?xpacket begin="" id="W5M0MpCehiHzreSzNTczkc9d"?>'
            '<x:xmpmeta xmlns:x="adobe:ns:meta/"><rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">'
            '<rdf:Description xmlns:dc="http://purl.org/dc/elements/1.1/">'
            f'<dc:creator><rdf:Seq><rdf:li>{secrets[1]}</rdf:li></rdf:Seq></dc:creator>'
            '</rdf:Description></rdf:RDF></x:xmpmeta><?xpacket end="w"?>')
        doc.saveIncr()
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, rules)
    assert pdf_leaks(out, secrets) == {}


@pytest.mark.xfail(strict=True, reason="未対応: しおり（目次）をマスクしない")
def test_bookmarks(tmp_path, rules, secrets, secret_map):
    """しおり（目次）"""
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    with fitz.open(str(src)) as doc:
        doc.set_toc([[1, f"{secrets[0]} 向け仕様", 1]])
        doc.saveIncr()
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, rules)
    assert pdf_leaks(out, secrets) == {}


@pytest.mark.xfail(strict=True, reason="未対応: 注釈（付箋コメント・作成者名）をマスクしない")
def test_annotations(tmp_path, rules, secrets, secret_map):
    """注釈（付箋コメント・作成者名）"""
    src = make_pdf(tmp_path / "in.pdf", secret_map)
    with fitz.open(str(src)) as doc:
        annot = doc[1].add_text_annot((300, 300), f"{secrets[0]} に確認")
        annot.set_info(title=secrets[1])
        annot.update()
        doc.saveIncr()
    out = tmp_path / "out.pdf"
    mask_pdf(src, out, rules)
    assert pdf_leaks(out, secrets) == {}
