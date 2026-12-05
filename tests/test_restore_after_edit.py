"""가린 파일을 다른 도구(LLM 등)가 고친 뒤에도 대응표로 되돌릴 수 있는지."""
import io

import openpyxl

from samples import HEADERS, PEOPLE, make_sample
from test_engine import auto_config
from xlsxmasker.engine import process
from xlsxmasker.pseudo import load_mapping, restore

HEADER_ROW = 3


def masked_with_map():
    data = make_sample()
    cfg, _ = auto_config(data)
    for k, v in cfg["columns"].items():
        if v["category"] == "name":
            v["action"] = "pseudo"
    r = process(data, cfg)
    return r.output, load_mapping(r.pseudo.to_xlsx("pw"), "pw")


def edit(data, fn):
    wb = openpyxl.load_workbook(io.BytesIO(data))
    fn(wb["명단"])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def column_values(data, header):
    ws = openpyxl.load_workbook(io.BytesIO(data))["명단"]
    col = next(c.column for c in ws[HEADER_ROW] if c.value == header)
    return [ws.cell(r, col).value for r in range(HEADER_ROW + 1, HEADER_ROW + 1 + len(PEOPLE))]


def test_masks_and_pseudonyms_restore_without_edits():
    out, mapping = masked_with_map()
    data, n = restore(out, None, mapping)
    assert column_values(data, "성명") == [p[0] for p in PEOPLE]
    assert column_values(data, "휴대폰") == [p[1] for p in PEOPLE]
    assert column_values(data, "나이") == [p[9] for p in PEOPLE]  # 숫자로 되돌아옴
    assert column_values(data, "비고")[0] == PEOPLE[0][12]  # 문장 속 가리기


def test_restore_after_inserting_columns():
    out, mapping = masked_with_map()

    def f(ws):
        ws.insert_cols(1, 2)  # 앞에 열 두 개 추가 → 모든 열이 오른쪽으로 이동
        ws.cell(HEADER_ROW, 1, "번호")
    data, _ = restore(edit(out, f), None, mapping)
    assert column_values(data, "성명") == [p[0] for p in PEOPLE]
    assert column_values(data, "휴대폰") == [p[1] for p in PEOPLE]
    assert column_values(data, "주민등록번호") == [p[2] for p in PEOPLE]
    assert column_values(data, "나이") == [p[9] for p in PEOPLE]


def test_restore_after_sorting_rows_and_adding_formulas_and_text():
    out, mapping = masked_with_map()

    def f(ws):
        first, last = HEADER_ROW + 1, HEADER_ROW + len(PEOPLE)
        rows = [[c.value for c in ws[r]] for r in range(first, last + 1)]
        for i, vals in enumerate(reversed(rows)):  # 행 순서 뒤집기
            for j, v in enumerate(vals, 1):
                ws.cell(first + i, j, v)
        ws.cell(HEADER_ROW, 20, "메모")
        ws.cell(first, 20, "성명001님께 다시 연락")
        ws.cell(first + 1, 20, '=IF(A5="성명002","확인","")')
        ws.cell(first + 2, 20, "=A4")  # 수식은 지우지 않아야 함
    data, _ = restore(edit(out, f), None, mapping)
    names = [p[0] for p in PEOPLE]
    assert column_values(data, "성명") == list(reversed(names))
    assert column_values(data, "휴대폰") == list(reversed([p[1] for p in PEOPLE]))
    assert column_values(data, "주민등록번호") == list(reversed([p[2] for p in PEOPLE]))
    memo = column_values(data, "메모")
    assert memo[0] == "홍길동님께 다시 연락"
    assert memo[1] == '=IF(A5="김철수","확인","")'
    assert memo[2] == "=A4"


def test_mapping_has_mask_sheet_and_needs_password():
    data = make_sample()
    cfg, _ = auto_config(data)
    r = process(data, cfg)
    assert r.pseudo.has_any and not r.pseudo.entries  # 마스킹만 해도 대응표가 생김
    wb = openpyxl.load_workbook(io.BytesIO(r.pseudo.to_xlsx(None)))
    assert "마스킹대응표" in wb.sheetnames
    assert set(HEADERS[:2]) <= {row[1] for row in wb["마스킹대응표"].iter_rows(min_row=2, values_only=True)}
