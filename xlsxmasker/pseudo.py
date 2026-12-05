"""가명처리, 대응표 저장, 복원."""
from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import datetime

from .xlsx_io import M, Package, Workbook, encrypt_xlsx, split_ref

DIGIT_CATS = {"phone", "rrn", "card", "account", "license"}
MAP_SHEET = "가명대응표"
MAP_HEADERS = ["항목", "가명", "원래 값", "원래 형식", "처음 나온 위치"]
MAP_DISTINCT_HEADER = "구분 값"  # 동명이인 구분을 켰을 때만 붙는 6번째 열
MASK_SHEET = "마스킹대응표"
MASK_HEADERS = ["시트", "열 제목", "원래 열", "행", "바뀐 값", "원래 값", "원래 형식", "처리"]
MASK_FILE_HEADER = "파일"  # 여러 파일을 한꺼번에 가린 대응표에만 붙는 9번째 열
DOC_MASK_SHEET = "문서마스킹대응표"
DOC_MASK_HEADERS = ["순서", "위치", "바뀐 값", "원래 값", "항목", "처리"]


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
    distinct: str = ""  # 동명이인 구분에 쓴 값 (예: '생년월일 800101')


@dataclass
class MaskEntry:
    """마스킹·비우기·문장 속 가리기로 바뀐 셀 하나. 열 제목과 행으로 다시 찾는다."""
    sheet: str
    header: str
    col: str
    row: int
    masked: str
    original: str
    kind: str
    action: str
    file: str = ""  # 여러 파일을 한꺼번에 가렸을 때 어느 결과 파일인지


@dataclass
class DocMaskEntry:
    """한글 문서에서 마스킹·지우기로 바뀐 글자 하나. 문서에 나온 순서로 다시 맞춘다."""
    order: int
    where: str
    masked: str
    original: str
    category: str
    action: str


@dataclass
class Pseudonymizer:
    """같은 접두어 안에서 같은 값은 항상 같은 가명. 마스킹한 셀도 함께 기록."""
    entries: list[Entry] = field(default_factory=list)
    masks: list[MaskEntry] = field(default_factory=list)
    doc_masks: list[DocMaskEntry] = field(default_factory=list)
    current_file: str = ""  # 일괄 처리 중인 결과 파일 이름 (마스킹 기록에 남김)
    _index: dict = field(default_factory=dict)
    _counter: dict = field(default_factory=dict)

    def get(self, prefix: str, category: str, text: str, kind: str, where: str,
            distinct: tuple[tuple[str, str, str], ...] = ()) -> str:
        """distinct: 동명이인 구분용 (열 제목, 항목, 값) 묶음. 이름이 같아도 이 값이 다르면 다른 가명."""
        key = (prefix, normalize(category, text),
               tuple(normalize("phone" if c == "birth" else c, v) for _, c, v in distinct if str(v).strip()))
        if key in self._index:
            return self._index[key].pseudonym
        n = self._counter.get(prefix, 0) + 1
        self._counter[prefix] = n
        label = " · ".join(f"{h} {v}" for h, _, v in distinct if str(v).strip())
        e = Entry(prefix, f"{prefix}{n:03d}", text, kind, where, label)
        self._index[key] = e
        self.entries.append(e)
        return e.pseudonym

    def record_mask(self, sheet: str, header: str, col: str, row: int, masked: str, original: str,
                    kind: str, action: str) -> None:
        self.masks.append(MaskEntry(sheet, header, col, row, masked, original, kind, action, self.current_file))

    def record_doc_mask(self, entry: DocMaskEntry) -> None:
        self.doc_masks.append(entry)

    @property
    def has_any(self) -> bool:
        return bool(self.entries or self.masks or self.doc_masks)

    def to_xlsx(self, password: str | None) -> bytes:
        from openpyxl import Workbook as OWB
        from openpyxl.styles import Font

        wb = OWB()
        ws = wb.active
        ws.title = MAP_SHEET
        with_distinct = any(e.distinct for e in self.entries)
        ws.append(MAP_HEADERS + ([MAP_DISTINCT_HEADER] if with_distinct else []))
        for c in ws[1]:
            c.font = Font(bold=True)
        for e in self.entries:
            ws.append([e.prefix, e.pseudonym, e.original, e.kind, e.first_at] + ([e.distinct] if with_distinct else []))
            ws.cell(ws.max_row, 3).number_format = "@"
        for col, width in zip("ABCDEF", (12, 14, 36, 10, 24, 36)):
            ws.column_dimensions[col].width = width
        if self.masks:
            ms = wb.create_sheet(MASK_SHEET)
            with_file = any(m.file for m in self.masks)
            ms.append(MASK_HEADERS + ([MASK_FILE_HEADER] if with_file else []))
            for c in ms[1]:
                c.font = Font(bold=True)
            for m in self.masks:
                ms.append([m.sheet, m.header, m.col, m.row, m.masked, m.original, m.kind, m.action]
                          + ([m.file] if with_file else []))
                for ci in (2, 5, 6):
                    ms.cell(ms.max_row, ci).number_format = "@"
            for col, width in zip("ABCDEFGH", (12, 16, 8, 6, 28, 36, 10, 10)):
                ms.column_dimensions[col].width = width
        if self.doc_masks:
            ds = wb.create_sheet(DOC_MASK_SHEET)
            ds.append(DOC_MASK_HEADERS)
            for c in ds[1]:
                c.font = Font(bold=True)
            for m in self.doc_masks:
                ds.append([m.order, m.where, m.masked, m.original, m.category, m.action])
                for ci in (3, 4):
                    ds.cell(ds.max_row, ci).number_format = "@"
            for col, width in zip("ABCDEF", (6, 22, 28, 36, 10, 8)):
                ds.column_dimensions[col].width = width
        buf = io.BytesIO()
        wb.save(buf)
        data = buf.getvalue()
        return encrypt_xlsx(data, password) if password else data


class MapData(dict):
    """{가명: (원래 값, 원래 형식)} + 마스킹 기록(masks)."""

    def __init__(self, *a, masks: list[MaskEntry] | None = None, doc_masks: list[DocMaskEntry] | None = None,
                 **kw):
        super().__init__(*a, **kw)
        self.masks = masks or []
        self.doc_masks = doc_masks or []


def _rows(sheet) -> dict[int, dict[int, str]]:
    rows: dict[int, dict[int, str]] = {}
    for c in sheet.cells:
        rows.setdefault(c.row, {})[c.col] = c.text
    return rows


def load_mapping(data: bytes, password: str | None) -> MapData:
    """대응표 → {가명: (원래 값, 원래 형식)}, .masks에 마스킹 기록"""
    wb = Workbook(Package(data, password))
    masks = []
    ms = next((s for s in wb.sheets if s.name == MASK_SHEET), None)
    if ms is not None:
        mrows = _rows(ms)
        if [mrows.get(1, {}).get(i, "") for i in range(1, 9)] != MASK_HEADERS:
            raise ValueError("마스킹 대응표 형식이 아닙니다.")
        for r in sorted(mrows):
            if r == 1:
                continue
            g = [mrows[r].get(i, "") for i in range(1, 10)]
            try:
                masks.append(MaskEntry(g[0], g[1], g[2], int(float(g[3])), g[4], g[5], g[6] or "str", g[7], g[8]))
            except ValueError:
                continue
    doc_masks = []
    ds = next((s for s in wb.sheets if s.name == DOC_MASK_SHEET), None)
    if ds is not None:
        drows = _rows(ds)
        if [drows.get(1, {}).get(i, "") for i in range(1, 7)] != DOC_MASK_HEADERS:
            raise ValueError("문서 마스킹 대응표 형식이 아닙니다.")
        for r in sorted(drows):
            if r == 1:
                continue
            g = [drows[r].get(i, "") for i in range(1, 7)]
            try:
                doc_masks.append(DocMaskEntry(int(float(g[0])), g[1], g[2], g[3], g[4], g[5]))
            except ValueError:
                continue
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
    return MapData(out, masks=masks, doc_masks=doc_masks)


def _pattern(mapping: dict) -> re.Pattern | None:
    """가명이 문장 속에 섞여 있어도 찾되, '성명001'이 '성명0012'의 일부로 잡히지 않게."""
    if not mapping:
        return None
    names = sorted(mapping, key=len, reverse=True)
    return re.compile(r"(?<![0-9A-Za-z가-힣])(?:%s)(?![0-9])" % "|".join(map(re.escape, names)))


_FORMULA_STR = re.compile(r'"((?:[^"]|"")*)"')


def _set_typed(wb, sheet, cell, original: str, kind: str) -> None:
    if kind == "num" and re.fullmatch(r"-?\d+(\.\d+)?", original):
        wb.set_number(sheet, cell, original)
    elif kind == "date" and re.fullmatch(r"\d{4}-\d{2}-\d{2}", original):
        serial = (datetime.strptime(original, "%Y-%m-%d") - datetime(1899, 12, 30)).days
        wb.set_number(sheet, cell, str(serial))
    else:
        wb.set_text(sheet, cell, original)


def _find_header_col(sheet, header: str, max_row: int = 30) -> int | None:
    if not header.strip():
        return None
    for c in sheet.cells:
        if c.row <= max_row and not c.has_formula and c.text.strip() == header.strip():
            return c.col
    return None


def _restore_masks(wb, masks: list[MaskEntry]) -> int:
    """마스킹 기록으로 되돌림.

    1) 열 제목으로 지금 열 위치를 찾고(열이 옮겨져도 됨), 같은 행의 값이 기록된 '바뀐 값'과
       같으면 되돌린다.
    2) 행 순서가 바뀌어 1)에서 못 찾은 값은, 그 열에서 '바뀐 값'이 하나의 원래 값에만
       대응할 때(예: 010-****-56**가 한 사람뿐) 같은 값을 찾아 되돌린다.
    """
    if not masks:
        return 0
    n = 0
    by_sheet: dict[str, list[MaskEntry]] = {}
    for m in masks:
        by_sheet.setdefault(m.sheet, []).append(m)
    for sheet in wb.sheets:
        entries = by_sheet.get(sheet.name)
        if not entries:
            continue
        cells = {(c.row, c.col): c for c in sheet.cells}
        done: set[tuple[int, int]] = set()
        groups: dict[tuple[str, str], list[MaskEntry]] = {}
        for m in entries:
            groups.setdefault((m.header, m.col), []).append(m)
        for (header, col), group in groups.items():
            ci = _find_header_col(sheet, header)
            if ci is None:
                try:
                    _, ci = split_ref(f"{col}1")
                except ValueError:
                    continue
            left = []
            for m in group:
                c = cells.get((m.row, ci))
                if c is not None and not c.has_formula and (c.row, c.col) not in done and (
                        c.text == m.masked or (m.masked == "" and c.kind == "empty")):
                    _set_typed(wb, sheet, c, m.original, m.kind)
                    done.add((c.row, c.col))
                    n += 1
                elif m.masked:
                    left.append(m)
            if not left:
                continue
            originals: dict[str, set[str]] = {}
            for m in group:
                if m.masked:
                    originals.setdefault(m.masked, set()).add(m.original)
            for masked in {m.masked for m in left}:
                if len(originals[masked]) != 1:
                    continue  # 같은 모양으로 가려진 값이 여럿이라 누구인지 알 수 없음
                (orig,) = originals[masked]
                kind = next(m.kind for m in left if m.masked == masked)
                for c in sheet.cells:
                    if c.col == ci and (c.row, c.col) not in done and not c.has_formula and c.text == masked:
                        _set_typed(wb, sheet, c, orig, kind)
                        done.add((c.row, c.col))
                        n += 1
    return n


def _stem(name: str) -> str:
    from .names import nfc
    stem = nfc(re.split(r"[\\/]", name or "")[-1]).rsplit(".", 1)[0]
    return re.sub(r"(_복원)+$", "", stem)


def masks_for_file(masks: list[MaskEntry], filename: str | None) -> list[MaskEntry]:
    """여러 파일을 한꺼번에 가린 대응표에서 이 파일의 마스킹 기록만 고름.

    결과 파일 이름(명단_가림.xlsx)으로 맞추고, 이름을 바꿔 맞는 것이 없으면 전부 씀
    (그래도 셀의 '바뀐 값'이 같아야 되돌리므로 다른 파일 기록이 잘못 들어갈 일은 적음)."""
    if not filename or not any(m.file for m in masks):
        return masks
    stem = _stem(filename)
    mine = [m for m in masks if m.file and _stem(m.file) == stem]
    return mine or masks


def restore(data: bytes, password: str | None, mapping: dict[str, tuple[str, str]],
            filename: str | None = None) -> tuple[bytes, int]:
    """가명을 원래 값으로 되돌림. (결과, 되돌린 셀 수)

    위치가 아니라 가명 글자 자체로 찾으므로, 가명처리 후 다른 도구(LLM 등)가 열을
    옮기거나 행을 정렬하거나 수식·VBA를 추가해도 되돌릴 수 있다.
    - 셀 전체가 가명이면 원래 값과 형식(숫자·날짜)으로 되돌림
    - 문장 속에 섞인 가명은 그 부분만 되돌림 (예: '성명001님 연락' → '홍길동님 연락')
    - 수식은 지우지 않고, 수식 안의 문자열("성명001")만 되돌린 뒤 열 때 다시 계산
    - 매크로(vbaProject.bin)는 그대로 보존 (매크로 코드 안의 글자는 바꾸지 않음)
    """
    pkg = Package(data, password)
    wb = Workbook(pkg)
    pat = _pattern(mapping)
    n = _restore_masks(wb, masks_for_file(getattr(mapping, "masks", []), filename))
    if pat is None:
        if n:
            wb.force_recalc()
        return pkg.save(), n
    sub = lambda m: mapping[m.group(0)][0]  # noqa: E731
    for sheet in wb.sheets:
        for cell in list(sheet.cells):
            if cell.has_formula:
                f = cell.el.find(M + "f")
                if f is not None and f.text and pat.search(f.text):
                    new = _FORMULA_STR.sub(
                        lambda m: '"' + pat.sub(lambda x: sub(x).replace('"', '""'), m.group(1)) + '"', f.text)
                    if new != f.text:
                        f.text = new
                        pkg.touch(sheet.part)
                        n += 1
                continue
            if cell.kind != "str":
                continue
            if cell.text in mapping:
                _set_typed(wb, sheet, cell, *mapping[cell.text])
                n += 1
            elif pat.search(cell.text):
                wb.set_text(sheet, cell, pat.sub(sub, cell.text))
                n += 1
    if n:
        wb.force_recalc()
    return pkg.save(), n
