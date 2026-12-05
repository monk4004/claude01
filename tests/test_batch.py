"""여러 엑셀 한꺼번에 가리기, 엑셀 대응표로 LLM이 쓴 한글 문서 되돌리기."""
import io
import zipfile

import openpyxl
import pytest

from hwpx_samples import build, para
from xlsxmasker import batch, hwpx
from xlsxmasker.app import create_app
from xlsxmasker.pseudo import load_mapping, restore

BASE = "http://127.0.0.1:5000"


def book(rows, headers=("성명", "휴대폰", "금액"), title="명단") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = title
    ws.append(list(headers))
    for r in rows:
        ws.append(list(r))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


JAN = book([("홍길동", "010-1234-5678", 100), ("김철수", "010-9876-5432", 200)])
FEB = book([("이영희", "010-5555-0000", 300), ("홍길동", "010-1234-5678", 400)])
# 열 순서가 다른 3월 파일
MAR = book([(500, "010-2222-3333", "박민수"), (600, "010-9876-5432", "김철수")], headers=("금액", "휴대폰", "성명"))
CONFIG = {"columns": {"0:A": {"action": "pseudo", "category": "name"},
                      "0:B": {"action": "mask", "category": "phone"}}}


def cells(data):
    ws = openpyxl.load_workbook(io.BytesIO(data)).active
    return [[c.value for c in row] for row in ws.iter_rows()]


def test_batch_same_pseudonyms_and_reordered_columns():
    br = batch.process_batch([("1월.xlsx", JAN), ("2월.xlsx", FEB), ("3월.xlsx", MAR)], CONFIG)
    s = br.summary()
    assert [f["out_name"] for f in s] == ["1월_가림.xlsx", "2월_가림.xlsx", "3월_가림.xlsx"]
    assert all(f["ok"] for f in s), s
    jan, feb, mar = (cells(f.output) for f in br.files)
    assert jan[1][:2] == ["성명001", "010-****-56**"]
    assert feb[2][0] == "성명001"  # 2월의 홍길동도 같은 가명
    assert mar[2][2] == "성명002" and mar[1][2] == "성명004"  # 3월: 성명이 C열이어도 찾음
    assert mar[1][1] == "010-****-33**"
    assert jan[1][2] == 100  # 가리지 않는 열은 그대로
    # 대응표 하나로 각 파일 되돌리기 (마스킹 기록은 파일별로 골라 씀)
    mapping = load_mapping(br.pseudo.to_xlsx("pw"), "pw")
    assert {m.file for m in mapping.masks} == {"1월_가림.xlsx", "2월_가림.xlsx", "3월_가림.xlsx"}
    for f, orig in zip(br.files, (JAN, FEB, MAR)):
        out, _ = restore(f.output, None, mapping, filename=f.out_name)
        assert cells(out) == cells(orig)


def test_batch_reports_missing_column():
    other = book([("홍길동", 1)], headers=("이름이다른열", "금액"))
    s = batch.process_batch([("1월.xlsx", JAN), ("이상한.xlsx", other)], CONFIG).summary()
    assert not s[1]["ok"] and s[1]["missing"]
    assert batch.check_files(JAN, [("이상한.xlsx", other), ("2월.xlsx", FEB)])[1]["ok"]


def test_old_mapping_without_file_column_still_loads():
    from xlsxmasker.engine import process
    r = process(JAN, CONFIG)
    mapping = load_mapping(r.pseudo.to_xlsx("pw"), "pw")
    assert mapping.masks and all(m.file == "" for m in mapping.masks)
    out, n = restore(r.output, None, mapping, filename="아무이름.xlsx")
    assert cells(out) == cells(JAN)


def test_llm_written_hwpx_restored_with_excel_mapping():
    """가린 엑셀을 LLM에 주고 한글 보고서를 받은 뒤, 엑셀 대응표로 되돌림."""
    br = batch.process_batch([("1월.xlsx", JAN), ("2월.xlsx", FEB)], CONFIG)
    mapping = load_mapping(br.pseudo.to_xlsx("pw"), "pw")
    report = build([para("1월 보고: 성명001님(010-****-56**)은 두 달 연속 이용했고, 성명002님은 1월만 이용."),
                    para("성명003님 신규 등록. 성명0010 같은 글자는 가명이 아님.")], creator="작성자", prv_text="보고")
    out, n, skipped = hwpx.restore(report, mapping)
    texts = [p.text for p in hwpx.Document(hwpx.HwpxPackage(out)).paras]
    assert any("홍길동님(010-1234-5678)은 두 달 연속" in t and "김철수님은 1월만" in t for t in texts)
    assert any(t.startswith("이영희님 신규 등록. 성명0010") for t in texts)
    assert n == 4 and skipped == 0


def test_ambiguous_excel_mask_left_alone():
    two = book([("홍길동", "010-1111-5678"), ("홍기동", "010-2222-5679")], headers=("성명", "휴대폰"))
    from xlsxmasker.engine import process
    r = process(two, {"columns": {"0:A": {"action": "mask", "category": "name"}}})
    mapping = load_mapping(r.pseudo.to_xlsx("pw"), "pw")
    out, n, skipped = hwpx.restore(build([para("홍*동 님께 연락")]), mapping)
    assert n == 0 and skipped == 1


@pytest.fixture()
def client():
    app = create_app()
    app.config["TESTING"] = True
    return app.test_client()


def test_web_batch_flow(client):
    form = {"file": [(io.BytesIO(JAN), "1월.xlsx"), (io.BytesIO(FEB), "2월.xlsx"), (io.BytesIO(MAR), "3월.xlsx")]}
    j = client.post("/api/upload", data=form, content_type="multipart/form-data", base_url=BASE).get_json()
    assert j["filename"] == "1월.xlsx" and [b["name"] for b in j["batch"]] == ["2월.xlsx", "3월.xlsx"]
    assert all(b["ok"] for b in j["batch"])
    p = client.post(f"/api/job/{j['job']}/process", json={"config": CONFIG, "map_password": "pw"},
                    base_url=BASE).get_json()
    assert len(p["batch"]) == 3 and p["verify"]["count"] == 0 and p["has_mapping"]
    z = client.get(f"/api/job/{j['job']}/download/result", base_url=BASE)
    assert "_%EC%99%B82%EA%B0%9C_%EA%B0%80%EB%A6%BC.zip" in z.headers["Content-Disposition"]  # 1월_외2개_가림.zip
    names = zipfile.ZipFile(io.BytesIO(z.data)).namelist()
    assert names == ["1월_가림.xlsx", "2월_가림.xlsx", "3월_가림.xlsx"]
    mp = client.get(f"/api/job/{j['job']}/download/mapping", base_url=BASE).data
    feb_masked = zipfile.ZipFile(io.BytesIO(z.data)).read("2월_가림.xlsx")
    rr = client.post("/api/restore", data={"file": (io.BytesIO(feb_masked), "2월_가림.xlsx"),
                                           "mapping": (io.BytesIO(mp), "1월_대응표.xlsx"), "map_password": "pw"},
                     content_type="multipart/form-data", base_url=BASE)
    assert cells(rr.data) == cells(FEB)
    # 엑셀과 한글을 섞어 올리면 거절
    bad = client.post("/api/upload", data={"file": [(io.BytesIO(JAN), "1월.xlsx"), (io.BytesIO(b"x"), "a.hwpx")]},
                      content_type="multipart/form-data", base_url=BASE)
    assert bad.status_code == 400
