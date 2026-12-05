import io
import zipfile
from pathlib import Path
from urllib.parse import unquote

from samples import VBA_MARKER, make_sample, make_xlsm_sample
from test_app import client, upload  # noqa: F401
from test_engine import auto_config
from xlsxmasker.cli import main as cli_main
from xlsxmasker.engine import process
from xlsxmasker.xlsx_io import macro_enabled, workbook_ext

BASE = "http://127.0.0.1:5000"


def parts(data):
    z = zipfile.ZipFile(io.BytesIO(data))
    return {n: z.read(n) for n in z.namelist()}


def test_detect():
    assert workbook_ext(make_xlsm_sample()) == ".xlsm"
    assert workbook_ext(make_sample()) == ".xlsx"
    assert not macro_enabled(b"not a zip")


def test_macro_kept_after_masking():
    data = make_xlsm_sample()
    r = process(data, auto_config(data)[0])
    p = parts(r.output)
    assert p["xl/vbaProject.bin"] == VBA_MARKER
    assert b"macroEnabled" in p["[Content_Types].xml"]
    assert b"vbaProject" in p["xl/_rels/workbook.xml.rels"]


def name_of(resp):
    return unquote(resp.headers["Content-Disposition"].split("UTF-8''", 1)[1])


def test_web_result_is_xlsm(client):  # noqa: F811
    j = upload(client, make_xlsm_sample(), name="매크로.xlsm").get_json()
    cols = {c["key"]: {"action": c["action"], "category": c["category"]}
            for s in j["analysis"]["sheets"] for c in s["columns"] if c["action"] != "keep"}
    cols[next(iter(cols))]["action"] = "pseudo"
    r = client.post(f"/api/job/{j['job']}/process", json={"config": {"columns": cols}, "map_password": "pw"},
                    base_url=BASE)
    assert r.status_code == 200
    out = client.get(f"/api/job/{j['job']}/download/result", base_url=BASE)
    assert name_of(out) == "매크로_가림.xlsm"
    assert out.mimetype == "application/vnd.ms-excel.sheet.macroEnabled.12"
    assert parts(out.data)["xl/vbaProject.bin"] == VBA_MARKER
    mp = client.get(f"/api/job/{j['job']}/download/mapping", base_url=BASE)
    assert name_of(mp) == "매크로_대응표.xlsx"
    rs = client.post("/api/restore", data={"file": (io.BytesIO(out.data), "매크로_가림.xlsm"),
                                           "mapping": (io.BytesIO(mp.data), "매크로_대응표.xlsx"),
                                           "map_password": "pw"},
                     content_type="multipart/form-data", base_url=BASE)
    assert rs.status_code == 200
    assert name_of(rs) == "매크로_가림_복원.xlsm"
    assert parts(rs.data)["xl/vbaProject.bin"] == VBA_MARKER


def test_cli_keeps_xlsm(tmp_path: Path):
    src = tmp_path / "매크로.xlsm"
    src.write_bytes(make_xlsm_sample())
    cli_main(["mask", str(src)])
    out = tmp_path / "매크로_가림.xlsm"
    assert out.exists()
    assert parts(out.read_bytes())["xl/vbaProject.bin"] == VBA_MARKER
