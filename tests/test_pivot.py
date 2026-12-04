"""피벗 캐시 처리: 원본 데이터 사본(records)을 지우고 항목 목록을 바꾸는지."""
import io
import zipfile

from samples import make_sample
from test_engine import all_text, auto_config
from xlsxmasker.engine import process

DEF = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1" refreshOnLoad="0" recordCount="4">
<cacheSource type="worksheet"><worksheetSource ref="A3:N7" sheet="명단"/></cacheSource>
<cacheFields count="2">
<cacheField name="성명" numFmtId="0"><sharedItems count="4"><s v="홍길동"/><s v="김철수"/><s v="남궁민수"/><s v="이영희"/></sharedItems></cacheField>
<cacheField name="금액" numFmtId="0"><sharedItems containsNumber="1" minValue="1" maxValue="9"/></cacheField>
</cacheFields></pivotCacheDefinition>"""
REC = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheRecords xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="1"><r><x v="0"/><n v="150000"/></r><r><s v="010-1234-5678"/></r></pivotCacheRecords>"""
DEF_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheRecords" Target="pivotCacheRecords1.xml"/></Relationships>"""


def with_pivot(data: bytes) -> bytes:
    zin = zipfile.ZipFile(io.BytesIO(data))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        for n in zin.namelist():
            b = zin.read(n)
            if n == "xl/_rels/workbook.xml.rels":
                b = b.replace(b"</Relationships>", b'<Relationship Id="rIdP1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition" Target="pivotCache/pivotCacheDefinition1.xml"/></Relationships>')
            if n == "[Content_Types].xml":
                b = b.replace(b"</Types>", b'<Override PartName="/xl/pivotCache/pivotCacheDefinition1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"/><Override PartName="/xl/pivotCache/pivotCacheRecords1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml"/></Types>')
            z.writestr(n, b)
        z.writestr("xl/pivotCache/pivotCacheDefinition1.xml", DEF)
        z.writestr("xl/pivotCache/pivotCacheRecords1.xml", REC)
        z.writestr("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels", DEF_RELS)
    return out.getvalue()


def test_pivot_cache_cleaned():
    data = with_pivot(make_sample())
    cfg, _ = auto_config(data)
    r = process(data, cfg)
    z = zipfile.ZipFile(io.BytesIO(r.output))
    names = z.namelist()
    assert "xl/pivotCache/pivotCacheRecords1.xml" not in names
    assert "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels" not in names
    d = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode()
    assert 'refreshOnLoad="1"' in d and 'saveData="0"' in d and "r:id" not in d
    assert 'v="홍*동"' in d and "홍길동" not in d
    assert "pivotCacheRecords1" not in z.read("[Content_Types].xml").decode()
    assert "010-1234-5678" not in all_text(r.output)
    assert r.stats["pivot_caches"] == 1
