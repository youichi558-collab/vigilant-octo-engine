"""ピボットテーブルの元データ（pivotCache の s v="…"）・項目名等に入った電話番号等（書式パターン）（109周目）。
属性の値なので全パートの掃除（値そのものだけ）では残り、マスク後検査も見ていなかった。"""
import sys
import zipfile
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from app import build_literal_rules, build_pattern_rules, parse_config  # noqa: E402
from leak_check import ooxml_leaks  # noqa: E402
from mask_tool import audit_file, process_file  # noqa: E402

ROOT = Path(__file__).resolve().parent.parent
CFG = parse_config(ROOT / "mask_config.yaml")
PATTERNS = build_pattern_rules({f"pat_{i}": "on" for i in range(len(CFG["pattern_rules"]))}, CFG["pattern_rules"])
PHONE = "090-8765-4321"


def _make(path, val):
    wb=openpyxl.Workbook(); ws=wb.active; ws.title="Data"
    ws["A1"]="tel"; ws["A2"]=val; ws["B1"]="n"; ws["B2"]=1
    wb.create_sheet("Pivot"); wb.save(path)
    z=zipfile.ZipFile(path); parts={n:z.read(n) for n in z.namelist()}; z.close()
    M='xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    parts["xl/pivotCache/pivotCacheDefinition1.xml"]=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheDefinition {M} r:id="rId1" refreshOnLoad="1" recordCount="1"><cacheSource type="worksheet"><worksheetSource ref="A1:B2" sheet="Data"/></cacheSource><cacheFields count="2"><cacheField name="tel" numFmtId="0"><sharedItems count="1"><s v="{val}"/></sharedItems></cacheField><cacheField name="n" numFmtId="0"><sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="1"/></cacheField></cacheFields></pivotCacheDefinition>'.encode()
    parts["xl/pivotCache/pivotCacheRecords1.xml"]=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotCacheRecords {M} count="1"><r><x v="0"/><n v="1"/></r></pivotCacheRecords>'.encode()
    parts["xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"]=b'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>'
    parts["xl/pivotTables/pivotTable1.xml"]=f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><pivotTableDefinition {M} name="PT1" cacheId="1" dataCaption="値" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" updatedVersion="6" minRefreshableVersion="3" createdVersion="6" indent="0" outline="1" outlineData="1"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/><pivotFields count="2"><pivotField axis="axisRow" showAll="0"><items count="2"><item x="0"/><item t="default"/></items></pivotField><pivotField dataField="1" showAll="0"/></pivotFields><rowFields count="1"><field x="0"/></rowFields><rowItems count="1"><i><x/></i></rowItems><colItems count="1"><i/></colItems><dataFields count="1"><dataField name="合計 / n" fld="1" baseField="0" baseItem="0"/></dataFields></pivotTableDefinition>'.encode()
    parts["xl/pivotTables/_rels/pivotTable1.xml.rels"]=b'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="../pivotCache/pivotCacheDefinition1.xml"/></Relationships>'
    parts["xl/worksheets/_rels/sheet2.xml.rels"]=b'<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable" Target="../pivotTables/pivotTable1.xml"/></Relationships>'
    wbx=parts["xl/workbook.xml"].decode()
    wbx=wbx.replace("</workbook>",'<pivotCaches><pivotCache xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" cacheId="1" r:id="rId99"/></pivotCaches></workbook>')
    if 'xmlns:r=' not in wbx: wbx=wbx.replace("<workbook ",'<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ',1)
    parts["xl/workbook.xml"]=wbx.encode()
    rel=parts["xl/_rels/workbook.xml.rels"].decode().replace("</Relationships>",'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>')
    parts["xl/_rels/workbook.xml.rels"]=rel.encode()
    ct=parts["[Content_Types].xml"].decode().replace("</Types>",'<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/><Override PartName="/xl/pivotTables/pivotTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml"/></Types>')
    parts["[Content_Types].xml"]=ct.encode()
    with zipfile.ZipFile(path,"w") as o:
        for n,b in parts.items(): o.writestr(n,b)
    openpyxl.load_workbook(path)  # check readable
    return path


def test_pattern_values_in_pivot_cache_are_masked(tmp_path):
    src = _make(tmp_path / "in.xlsx", PHONE)
    found = [h["location"] for h in audit_file("in.xlsx", src.read_bytes(), [], PATTERNS)]
    assert any(f.startswith("ピボットテーブル") for f in found), found
    out = tmp_path / "out.xlsx"
    process_file(src, out, PATTERNS)
    assert not ooxml_leaks(out, [PHONE])
    assert audit_file("out.xlsx", out.read_bytes(), [], PATTERNS) == []
    openpyxl.load_workbook(out)  # 開ける


def test_literal_values_in_pivot_cache_are_masked(tmp_path):
    src = _make(tmp_path / "in.xlsx", "鈴木一郎")
    out = tmp_path / "out.xlsx"
    process_file(src, out, build_literal_rules([("鈴木一郎", "《マスク》")]))
    assert not ooxml_leaks(out, ["鈴木一郎"])
