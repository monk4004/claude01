"""가명처리, 대응표 저장, 복원."""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import datetime

from .xlsx_io import Package, Workbook, encrypt_xlsx

DIGIT_CATS = {"phone", "rrn", "card", "account", "license"}
MAP_SHEET = "가명대응표"
MAP_HEADERS = ["항목", "가명", "원래 값", "원래 형식", "처음 나온 위치"]


def normalize(category: str, text: str) -> str:
    t = str(text).strip()
    if category in DIGIT_CATS:
        return re.sub(r"\D", "", t) or t
    if category == "email":
        return t.lower()
    return re.sub(r"\s+", " ", t)


@dataclass
class Entry:
    prefix: str
    pseudonym: str
    original: str
    kind: str
    first_at: str


@dataclass
class Pseudonymizer:
    """같은 접두어 안에서 같은 값은 항상 같은 가명."""
    entries: list[Entry] = field(default_factory=list)
    _index: dict = field(default_factory=dict)
    _counter: dict = field(default_factory=dict)

    def get(self, prefix: str, category: str, text: str, kind: str, where: str) -> str:
        key = (prefix, normalize(category, text))
        if key in self._index:
            return self._index[key].pseudonym
        n = self._counter.get(prefix, 0) + 1
        self._counter[prefix] = n
        e = Entry(prefix, f"{prefix}{n:03d}", text, kind, where)
        self._index[key] = e
        self.entries.append(e)
        return e.pseudonym

    def to_xlsx(self, password: str | None) -> bytes:
        from openpyxl import Workbook as OWB
        from openpyxl.styles import Font

        wb = OWB()
        ws = wb.active
        ws.title = MAP_SHEET
        ws.append(MAP_HEADERS)
        for c in ws[1]:
            c.font = Font(bold=True)
        for e in self.entries:
            ws.append([e.prefix, e.pseudonym, e.original, e.kind, e.first_at])
            ws.cell(ws.max_row, 3).number_format = "@"
        for col, width in zip("ABCDE", (12, 14, 36, 10, 24)):
            ws.column_dimensions[col].width = width
        buf = io.BytesIO()
        wb.save(buf)
        data = buf.getvalue()
        return encrypt_xlsx(data, password) if password else data


def load_mapping(data: bytes, password: str | None) -> dict[str, tuple[str, str]]:
    """대응표 → {가명: (원래 값, 원래 형식)}"""
    wb = Workbook(Package(data, password))
    sheet = next((s for s in wb.sheets if s.name == MAP_SHEET), wb.sheets[0] if wb.sheets else None)
    if sheet is None:
        raise ValueError("대응표 시트를 찾을 수 없습니다.")
    rows: dict[int, dict[int, str]] = {}
    for c in sheet.cells:
        rows.setdefault(c.row, {})[c.col] = c.text
    header = rows.get(1, {})
    if [header.get(i, "") for i in range(1, 4)] != MAP_HEADERS[:3]:
        raise ValueError("가명 대응표 형식이 아닙니다.")
    out = {}
    for r in sorted(rows):
        if r == 1:
            continue
        row = rows[r]
        if row.get(2):
            out[row[2]] = (row.get(3, ""), row.get(4, "str"))
    return out


def restore(data: bytes, password: str | None, mapping: dict[str, tuple[str, str]]) -> tuple[bytes, int]:
    """가명을 원래 값으로 되돌림. (결과, 되돌린 셀 수)"""
    pkg = Package(data, password)
    wb = Workbook(pkg)
    n = 0
    for sheet in wb.sheets:
        for cell in sheet.cells:
            if cell.kind == "str" and cell.text in mapping:
                original, kind = mapping[cell.text]
                if kind == "num" and re.fullmatch(r"-?\d+(\.\d+)?", original):
                    wb.set_number(sheet, cell, original)
                elif kind == "date" and re.fullmatch(r"\d{4}-\d{2}-\d{2}", original):
                    serial = (datetime.strptime(original, "%Y-%m-%d") - datetime(1899, 12, 30)).days
                    wb.set_number(sheet, cell, str(serial))
                else:
                    wb.set_text(sheet, cell, original)
                n += 1
    if n:
        wb.force_recalc()
    return pkg.save(), n
