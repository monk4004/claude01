"""LibreOffice로 다시 저장한 파일(공유 문자열·차트 캐시·수식 계산값 포함)로 검증.

LibreOffice가 없으면 건너뜀. 결과 파일을 LibreOffice가 실제로 열 수 있는지도 확인한다.
"""
import io
import shutil
import subprocess
import zipfile

import openpyxl
import pytest

from samples import ALL_PII, make_sample
from test_engine import all_text, auto_config
from xlsxmasker.engine import process
from xlsxmasker.verify import verify

SOFFICE = shutil.which("soffice")
pytestmark = pytest.mark.skipif(not SOFFICE, reason="LibreOffice 없음")


def convert(src, outdir, fmt):
    subprocess.run([SOFFICE, "--headless", "--calc", "--convert-to", fmt, "--outdir", str(outdir), str(src)],
                   check=True, capture_output=True, timeout=180)


@pytest.fixture(scope="module")
def lo_sample(tmp_path_factory):
    d = tmp_path_factory.mktemp("lo")
    (d / "in").mkdir()
    src = d / "in" / "sample.xlsx"
    src.write_bytes(make_sample())
    convert(src, d, "xlsx:Calc MS Excel 2007 XML")
    return (d / "sample.xlsx").read_bytes(), d


def test_lo_file_has_caches(lo_sample):
    data, _ = lo_sample
    names = zipfile.ZipFile(io.BytesIO(data)).namelist()
    assert "xl/sharedStrings.xml" in names
    assert "홍길동 고객님" in all_text(data)  # 수식 계산값
    assert "<c:v>홍길동</c:v>" in all_text(data)  # 차트 캐시


def test_lo_masked_clean_and_opens(lo_sample, tmp_path):
    data, _ = lo_sample
    cfg, _ = auto_config(data)
    r = process(data, cfg)
    text = all_text(r.output)
    for v in ALL_PII:
        assert v not in text, v
    assert "홍길동 고객님" not in text
    assert r.stats["chart_texts"] == 4 and r.stats["formula_caches"] == 4
    assert verify(r.output, r.originals)["count"] == 0
    # 결과를 LibreOffice가 열어서 수식을 다시 계산할 수 있는지
    out = tmp_path / "out.xlsx"
    out.write_bytes(r.output)
    convert(out, tmp_path / "re", "xlsx:Calc MS Excel 2007 XML")
    wb = openpyxl.load_workbook(tmp_path / "re" / "out.xlsx", data_only=True)
    ws = wb["명단"]
    assert ws["A4"].value == "홍*동"
    assert ws["O4"].value == "홍*동 고객님"  # 다시 계산된 값
    assert ws["N4"].value == 150000
