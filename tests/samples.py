"""테스트용 가짜 개인정보 엑셀 만들기 (실제 사람 정보 아님)."""
from __future__ import annotations

import io
from datetime import date

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Border, Font, PatternFill, Side

PEOPLE = [
    # 성명, 휴대폰, 주민번호, 주소, 이메일, 카드, 계좌, 차량, 생년월일, 나이, 여권, 면허, 비고, 금액
    ("홍길동", "010-1234-5678", "900101-1234567", "서울특별시 강남구 테헤란로 123", "gildong@example.com",
     "4111-1111-1111-1111", "123-456789-01", "12가3456", date(1990, 1, 1), 34, "M12345678",
     "11-12-123456-12", "본인 연락처 010-1111-2222 로 회신", 150000),
    ("김철수", "010-9876-5432", "850505-2345678", "경기도 성남시 분당구 정자로 1", "chulsoo@example.co.kr",
     "5555-5555-5555-4444", "110-123-456789", "123나4567", date(1985, 5, 5), 39, "M123A4567",
     "12-34-567890-11", "특이사항 없음", 98000),
    ("남궁민수", "02-345-6789", "010203-3456789", "부산광역시 해운대구 우동 55", "minsu@test.org",
     "4012-8888-8888-1881", "3333-01-1234567", "서울12다3456", date(2001, 2, 3), 23, "S98765432",
     "13-01-111111-22", "", 230000),
    ("이영희", "010-5555-0000", "920815-2123456", "대전광역시 유성구 대학로 99", "younghee@example.com",
     "4111-1111-1111-1111", "1002-345-678901", "45라6789", date(1992, 8, 15), 32, "M00011122",
     "21-02-222222-33", "주민번호 920815-2123456 확인함", 50000),
]
HEADERS = ["성명", "휴대폰", "주민등록번호", "주소", "이메일", "카드번호", "계좌번호", "차량번호",
           "생년월일", "나이", "여권번호", "운전면허번호", "비고", "금액"]

ALL_PII = set()
for p in PEOPLE:
    for v in p[:8] + p[10:12]:
        ALL_PII.add(str(v))


def make_sample(path=None) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "명단"
    ws["A1"] = "고객 명단 (테스트용 가짜 데이터)"
    ws.merge_cells("A1:F1")
    ws["A1"].font = Font(bold=True, size=14)
    ws.append([])
    ws.append(HEADERS)  # 3행이 제목 행
    thin = Side(style="thin")
    for c in ws[3]:
        c.fill = PatternFill("solid", fgColor="FFDDEEFF")
        c.border = Border(top=thin, bottom=thin, left=thin, right=thin)
        c.font = Font(bold=True)
    for p in PEOPLE:
        ws.append(list(p))
    for r in range(4, 4 + len(PEOPLE)):
        ws.cell(r, 9).number_format = "yyyy-mm-dd"
        ws.cell(r, 15, f'=A{r}&" 고객님"')  # 이름을 참조하는 수식
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["D"].width = 40
    ws["A4"].comment = Comment("VIP 고객, 연락처 010-1234-5678", "담당자 박지성")
    ws["E4"].hyperlink = "mailto:gildong@example.com"

    chart = BarChart()
    chart.add_data(Reference(ws, min_col=14, min_row=3, max_row=3 + len(PEOPLE)), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=1, min_row=4, max_row=3 + len(PEOPLE)))
    ws.add_chart(chart, "Q3")

    hidden = wb.create_sheet("숨김")
    hidden.sheet_state = "hidden"
    hidden.append(["이름", "연락처"])
    hidden.append(["박영수", 1098765432])  # 숫자로 저장된 휴대폰 (앞 0 빠짐)
    hidden.append(["최민지", 1033334444])

    other = wb.create_sheet("통계")
    other.append(["지역", "인원"])
    other.append(["서울", 10])
    other.append(["부산", 5])

    wb.properties.creator = "홍길동"
    wb.properties.lastModifiedBy = "김철수"
    buf = io.BytesIO()
    wb.save(buf)
    data = buf.getvalue()
    if path:
        with open(path, "wb") as f:
            f.write(data)
    return data


if __name__ == "__main__":
    import sys

    make_sample(sys.argv[1] if len(sys.argv) > 1 else "sample.xlsx")


VBA_MARKER = b"FAKE-VBA-PROJECT-BINARY"


def make_xlsm_sample() -> bytes:
    """make_sample()을 매크로 포함 통합 문서(xlsm)로 바꾼 것. vbaProject.bin은 가짜 내용."""
    import re
    import zipfile

    src = zipfile.ZipFile(io.BytesIO(make_sample()))
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "[Content_Types].xml":
                data = data.replace(b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                                    b"application/vnd.ms-excel.sheet.macroEnabled.main+xml")
                data = data.replace(b"</Types>", b'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
            elif info.filename == "xl/_rels/workbook.xml.rels":
                data = re.sub(rb"</Relationships>", b'<Relationship Id="rIdVBA" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/></Relationships>', data)
            zf.writestr(info, data)
        zf.writestr("xl/vbaProject.bin", VBA_MARKER)
    return out.getvalue()
