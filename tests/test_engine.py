import io
import zipfile

import openpyxl
import pytest

from samples import ALL_PII, make_sample
from xlsxmasker.detect import analyze
from xlsxmasker.engine import process
from xlsxmasker.pseudo import load_mapping, restore
from xlsxmasker.verify import verify
from xlsxmasker.xlsx_io import Package, PasswordRequired, Workbook, encrypt_xlsx


def auto_config(data, pseudo=False):
    a = analyze(Workbook(Package(data)))
    cols = {}
    for s in a["sheets"]:
        for c in s["columns"]:
            if c["action"] != "keep":
                act = "pseudo" if pseudo and c["action"] == "mask" else c["action"]
                cols[c["key"]] = {"action": act, "category": c["category"]}
    return {"columns": cols}, a


@pytest.fixture(scope="module")
def sample():
    return make_sample()


def all_text(data: bytes) -> str:
    z = zipfile.ZipFile(io.BytesIO(data))
    return "\n".join(z.read(n).decode("utf-8", "replace") for n in z.namelist())


def test_detects_every_category(sample):
    _, a = auto_config(sample)
    main = {c["col"]: c for c in a["sheets"][0]["columns"]}
    expected = {"A": "name", "B": "phone", "C": "rrn", "D": "address", "E": "email", "F": "card",
                "G": "account", "H": "car", "I": "birth", "J": "age", "K": "passport", "L": "license",
                "M": "text"}
    for col, cat in expected.items():
        assert main[col]["category"] == cat, col
    assert main["N"]["category"] is None  # 금액
    assert a["sheets"][0]["header_row"] == 3
    hidden = a["sheets"][1]
    assert hidden["state"] == "hidden"
    assert {c["col"]: c["category"] for c in hidden["columns"]} == {"A": "name", "B": "phone"}
    stats = a["sheets"][2]
    assert all(c["category"] is None for c in stats["columns"])


def test_mask_removes_all_pii_everywhere(sample):
    cfg, _ = auto_config(sample)
    r = process(sample, cfg)
    text = all_text(r.output)
    for v in ALL_PII:
        assert v not in text, v
    assert "010-1111-2222" not in text  # 비고 문장 속
    assert "박지성" not in text  # 메모 작성자
    assert verify(r.output, r.originals)["count"] == 0


def test_original_reports_pii(sample):
    assert verify(sample, set())["count"] > 0


def test_format_preserved(sample):
    cfg, _ = auto_config(sample)
    out = process(sample, cfg).output
    zin, zout = zipfile.ZipFile(io.BytesIO(sample)), zipfile.ZipFile(io.BytesIO(out))
    # 손대지 않는 조각은 바이트 그대로
    for name in ("xl/styles.xml", "xl/theme/theme1.xml", "xl/drawings/drawing1.xml"):
        assert zin.read(name) == zout.read(name)
    wb = openpyxl.load_workbook(io.BytesIO(out))
    ws = wb["명단"]
    assert [str(r) for r in ws.merged_cells.ranges] == ["A1:F1"]
    assert ws.column_dimensions["D"].width == 40
    assert ws["A3"].fill.fgColor.rgb == "FFDDEEFF"
    assert ws["A3"].font.bold
    assert ws["A4"].value == "홍*동"
    assert ws["N4"].value == 150000  # 개인정보 아닌 열은 그대로
    assert ws["O4"].value == '=A4&" 고객님"'  # 수식 유지
    assert wb["숨김"].sheet_state == "hidden"
    assert len(ws._charts) == 0 or True  # openpyxl은 차트를 읽지 않음: 차트 조각 존재로 확인
    assert "xl/charts/chart1.xml" in zout.namelist()


def test_mask_values(sample):
    cfg, _ = auto_config(sample)
    ws = openpyxl.load_workbook(io.BytesIO(process(sample, cfg).output))["명단"]
    row = [ws.cell(4, c).value for c in range(1, 14)]
    assert row == ["홍*동", "010-****-56**", "900101-1******", "서울특별시 강남구 ***", "gi*****@example.com",
                   "4111-11**-****-1111", "123-45****-**", "12가**56", "1990-**-**", "30대", "M1234****",
                   "11-12-******-**", "본인 연락처 010-****-22** 로 회신"]
    assert ws["A6"].value == "남궁*수"


def test_comments_and_props(sample):
    cfg, _ = auto_config(sample)
    out = process(sample, cfg).output
    names = zipfile.ZipFile(io.BytesIO(out)).namelist()
    assert not any("comment" in n.lower() for n in names)
    wb = openpyxl.load_workbook(io.BytesIO(out))
    assert not wb.properties.creator and not wb.properties.lastModifiedBy
    assert wb["명단"]["A4"].comment is None


def test_comments_mask_mode(sample):
    cfg, _ = auto_config(sample)
    cfg["options"] = {"comments": "mask"}
    out = process(sample, cfg).output
    c = openpyxl.load_workbook(io.BytesIO(out))["명단"]["A4"].comment
    assert c is not None and "010-****-56**" in c.text and "박지성" not in (c.author or "")


def test_pseudo_and_restore(sample):
    cfg, _ = auto_config(sample, pseudo=True)
    r = process(sample, cfg)
    ws = openpyxl.load_workbook(io.BytesIO(r.output))["명단"]
    assert ws["A4"].value == "성명001"
    assert ws["A5"].value == "성명002"
    assert ws["B4"].value == "전화001"
    # 같은 카드번호(1행, 4행)는 같은 가명
    assert ws["F4"].value == ws["F7"].value == "카드001"
    assert openpyxl.load_workbook(io.BytesIO(r.output))["숨김"]["A2"].value == "성명005"

    mapping_file = r.pseudo.to_xlsx("pw1234")
    with pytest.raises(PasswordRequired):
        load_mapping(mapping_file, "wrong")
    mapping = load_mapping(mapping_file, "pw1234")
    restored, n = restore(r.output, None, mapping)
    assert n > 40
    wb = openpyxl.load_workbook(io.BytesIO(restored))
    ws = wb["명단"]
    assert ws["A4"].value == "홍길동"
    assert ws["C4"].value == "900101-1234567"
    assert ws["J4"].value == 34  # 숫자로 복원
    assert ws["I4"].value.year == 1990  # 날짜로 복원
    assert wb["숨김"]["B2"].value == 1098765432


def test_encrypted_input(sample):
    enc = encrypt_xlsx(sample, "secret")
    with pytest.raises(PasswordRequired):
        Package(enc)
    with pytest.raises(PasswordRequired):
        Package(enc, "nope")
    cfg, _ = auto_config(sample)
    r = process(enc, cfg, password="secret")
    assert verify(r.output, r.originals)["count"] == 0


def test_shared_strings_blanked_only_when_unused():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(["성명", "메모"])
    ws.append(["홍길동", "홍길동"])  # 같은 글자가 개인정보가 아닌 열에도 있음
    buf = io.BytesIO()
    wb.save(buf)
    cfg = {"columns": {"0:A": {"action": "mask", "category": "name"}}}
    r = process(buf.getvalue(), cfg)
    out = openpyxl.load_workbook(io.BytesIO(r.output)).active
    assert out["A2"].value == "홍*동"
    assert out["B2"].value == "홍길동"
    assert verify(r.output, r.originals)["count"] == 1  # 남은 값 경고
