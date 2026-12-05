import io
import unicodedata
from pathlib import Path
from urllib.parse import unquote

from samples import make_sample
from test_app import client, upload  # noqa: F401  (fixture 재사용)
from xlsxmasker.names import out_filename, out_path, safe_stem

NFD = unicodedata.normalize("NFD", "고객명단")


def test_mac_nfd_name_becomes_nfc():
    assert NFD != "고객명단"
    assert out_filename(NFD + ".xlsx", "가림") == "고객명단_가림.xlsx"
    assert unicodedata.is_normalized("NFC", out_filename(NFD + ".xlsx", "가림"))


def test_strips_path_and_windows_bad_chars():
    assert safe_stem(r"C:\Users\kim\바탕 화면\명단.xlsx") == "명단"
    assert safe_stem("/Users/kim/명단.xlsx") == "명단"
    assert safe_stem('a<b>c:d"e|f?g*.xlsx') == "a_b_c_d_e_f_g_"
    assert safe_stem("명단. .xlsx") == "명단"


def test_reserved_and_empty_names():
    assert safe_stem("CON.xlsx") == "_CON"
    assert safe_stem("nul.backup.xlsx") == "_nul.backup"
    assert safe_stem(".xlsx") == ".xlsx"  # 점으로 시작하는 이름은 그대로 둠
    assert safe_stem("") == "파일"
    assert safe_stem("???.xlsx") == "___"


def test_keeps_inner_dots_and_long_names():
    assert safe_stem("2024.03.명단.xlsx") == "2024.03.명단"
    assert len(safe_stem("가" * 400 + ".xlsx")) == 150


def test_cli_out_path_same_folder():
    p = out_path(Path("/tmp/data") / (NFD + ".xlsx"), "가명대응표")
    assert p == Path("/tmp/data/고객명단_가명대응표.xlsx")


def test_web_download_name_is_nfc(client):  # noqa: F811
    r = upload(client, make_sample(), name=NFD + ".xlsx")
    j = r.get_json()
    assert j["filename"] == "고객명단.xlsx"
    jid = j["job"]
    cols = {c["key"]: {"action": c["action"], "category": c["category"]}
            for s in j["analysis"]["sheets"] for c in s["columns"]}
    r = client.post(f"/api/job/{jid}/process", json={"config": {"columns": cols}, "map_password": "pw"},
                    base_url="http://127.0.0.1:5000")
    assert r.status_code == 200, r.get_json()
    r = client.get(f"/api/job/{jid}/download/result", base_url="http://127.0.0.1:5000")
    cd = r.headers["Content-Disposition"]
    name = unquote(cd.split("UTF-8''", 1)[1])
    assert name == "고객명단_가림.xlsx"
    assert unicodedata.is_normalized("NFC", name)
