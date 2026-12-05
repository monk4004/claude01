import io

import openpyxl
import pytest

from samples import make_sample
from xlsxmasker.app import create_app


@pytest.fixture()
def client():
    app = create_app()
    app.config["TESTING"] = True
    return app.test_client()


def upload(client, data, name="명단.xlsx", password=None):
    form = {"file": (io.BytesIO(data), name)}
    if password:
        form["password"] = password
    return client.post("/api/upload", data=form, content_type="multipart/form-data",
                       base_url="http://127.0.0.1:5000")


def test_full_flow(client):
    r = upload(client, make_sample())
    assert r.status_code == 200
    j = r.get_json()
    cols = {}
    for s in j["analysis"]["sheets"]:
        for c in s["columns"]:
            if c["action"] != "keep":
                cols[c["key"]] = {"action": "pseudo" if c["category"] == "name" else c["action"],
                                  "category": c["category"]}
    base = "http://127.0.0.1:5000"
    p = client.post(f"/api/job/{j['job']}/preview", json={"config": {"columns": cols}}, base_url=base)
    sheets = p.get_json()["sheets"]
    assert sheets[0]["rows"][0]["cells"][0] == ["홍길동", "성명001"]

    bad = client.post(f"/api/job/{j['job']}/process", json={"config": {"columns": cols}}, base_url=base)
    assert bad.status_code == 400  # 대응표 암호 필요

    r = client.post(f"/api/job/{j['job']}/process", json={"config": {"columns": cols}, "map_password": "pw"},
                    base_url=base)
    res = r.get_json()
    assert res["verify"]["count"] == 0 and res["has_mapping"]
    out = client.get(f"/api/job/{j['job']}/download/result", base_url=base)
    assert out.status_code == 200
    mp = client.get(f"/api/job/{j['job']}/download/mapping", base_url=base)

    rr = client.post("/api/restore", data={
        "file": (io.BytesIO(out.data), "명단_가림.xlsx"),
        "mapping": (io.BytesIO(mp.data), "map.xlsx"),
        "map_password": "pw",
    }, content_type="multipart/form-data", base_url=base)
    assert rr.status_code == 200
    ws = openpyxl.load_workbook(io.BytesIO(rr.data))["명단"]
    assert ws["A4"].value == "홍길동"
    assert ws["B4"].value == "010-1234-5678"  # 마스킹한 열도 대응표로 되돌림


def test_rejects_foreign_host(client):
    r = client.get("/", base_url="http://evil.example.com")
    assert r.status_code == 403
    assert client.get("/", base_url="http://127.0.0.1:5000").status_code == 200


def test_password_prompt(client):
    from xlsxmasker.xlsx_io import encrypt_xlsx

    enc = encrypt_xlsx(make_sample(), "pw")
    r = upload(client, enc)
    assert r.status_code == 401 and r.get_json()["need_password"]
    assert upload(client, enc, password="pw").status_code == 200


def test_rejects_non_xlsx(client):
    r = upload(client, b"hello", name="a.csv")
    assert r.status_code == 400
