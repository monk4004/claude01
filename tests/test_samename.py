"""동명이인 구분: 이름 + 기준 열(생년월일·전화·주소 등)로 사람마다 다른 가명."""
import io

import openpyxl

from test_batch import book, cells
from xlsxmasker import batch
from xlsxmasker.engine import process
from xlsxmasker.pseudo import load_mapping, restore

H = ("성명", "생년월일", "주소", "메모")
ROWS = [("홍길동", "1980-01-01", "서울", ""),
        ("홍길동", "1992-05-05", "부산", ""),
        ("홍길동", "1980.01.01", "서울", "")]  # 1행과 같은 사람 (표기만 다름)
CFG = {"columns": {"0:A": {"action": "pseudo", "category": "name"},
                   "0:B": {"action": "mask", "category": "birth"}}}


def test_without_option_same_name_same_pseudonym():
    r = process(book(ROWS, H), CFG)
    assert [row[0] for row in cells(r.output)[1:]] == ["성명001"] * 3


def test_distinct_by_birth():
    r = process(book(ROWS, H), CFG | {"distinct": {"0": ["B"]}})
    got = cells(r.output)
    assert [row[0] for row in got[1:]] == ["성명001", "성명002", "성명001"]
    mp = r.pseudo.to_xlsx(None)
    ws = openpyxl.load_workbook(io.BytesIO(mp))["가명대응표"]
    assert ws.cell(1, 6).value == "구분 값"
    assert ws.cell(3, 6).value == "생년월일 1992-05-05"
    # 되돌리기
    back, n = restore(r.output, None, load_mapping(mp, None))
    assert [row[0] for row in cells(back)[1:]] == ["홍길동"] * 3


def test_distinct_multiple_columns():
    r = process(book(ROWS, H), CFG | {"distinct": {"0": ["B", "C"]}})
    assert [row[0] for row in cells(r.output)[1:]] == ["성명001", "성명002", "성명001"]


def test_distinct_in_batch_by_header():
    a = book(ROWS[:2], H)
    b = book([("서울", "1992-05-05", "홍길동", "")], ("주소", "생년월일", "성명", "메모"))
    cfg = CFG | {"distinct": {"0": ["B"]}}
    br = batch.process_batch([("a.xlsx", a), ("b.xlsx", b)], cfg)
    assert all(f["ok"] for f in br.summary()), br.summary()
    assert cells(br.files[1].output)[1][2] == "성명002"  # 다른 파일의 같은 사람 = 같은 가명


def test_hidden_name_masked_when_ambiguous():
    wb = openpyxl.load_workbook(io.BytesIO(book(ROWS, H)))
    wb.active["D2"].comment = openpyxl.comments.Comment("홍길동", "x")
    buf = io.BytesIO()
    wb.save(buf)
    r = process(buf.getvalue(), CFG | {"distinct": {"0": ["B"]}, "options": {"comments": "mask"}})
    c = openpyxl.load_workbook(io.BytesIO(r.output)).active["D2"].comment
    assert c is not None and "홍길동" not in c.text and "성명00" not in c.text, c and c.text
