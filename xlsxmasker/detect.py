"""시트·열마다 개인정보 항목을 추천."""
from __future__ import annotations

from collections import defaultdict
from dataclasses import asdict, dataclass

from .patterns import CATEGORIES, STRONG, find_in_text, header_category, value_matches
from .rules import mask_in_text, mask_value
from .xlsx_io import Sheet, Workbook, col_letter

SAMPLE_LIMIT = 400  # 열마다 검사할 최대 값 수 (수천 행 이하 파일이면 충분)


@dataclass
class ColumnSuggestion:
    sheet: int
    col: str
    header: str
    filled: int
    category: str | None  # None = 개인정보 아님, "text" = 문장 속 일부
    action: str  # mask, pseudo, clear, keep, partial
    confidence: str  # high, medium, low, none
    ratio: float
    reason: str
    samples: list[tuple[str, str]]  # (원본, 마스킹 결과) 미리보기

    def key(self) -> str:
        return f"{self.sheet}:{self.col}"


def find_header_row(sheet: Sheet) -> int:
    """앞쪽 20행 중 글자 셀이 가장 많은 행 (2개 이상). 없으면 0 (제목 행 없음)."""
    counts: dict[int, int] = defaultdict(int)
    for c in sheet.cells:
        if c.row <= 20 and c.kind == "str" and c.text.strip():
            counts[c.row] += 1
    best, best_n = 0, 1
    for row in sorted(counts):
        if counts[row] > best_n:
            best, best_n = row, counts[row]
    return best


def columns_of(sheet: Sheet, header_row: int):
    headers: dict[int, str] = {}
    values: dict[int, list] = defaultdict(list)
    for c in sheet.cells:
        if c.row == header_row:
            headers[c.col] = c.text.strip()
        elif c.row > header_row and c.text.strip():
            values[c.col].append(c)
    return headers, values


def _score(category: str, header_hit: bool, ratio: float) -> str:
    if category in STRONG:
        if ratio >= 0.6 or (header_hit and ratio >= 0.3):
            return "high"
        if header_hit or ratio >= 0.2:
            return "medium"
        return "none"
    if header_hit and ratio >= 0.5:
        return "high"
    if header_hit:
        return "medium"
    if category in ("name", "address") and ratio >= 0.8:
        return "medium"
    return "none"


RANK = {"high": 3, "medium": 2, "low": 1, "none": 0}


def suggest_column(sheet: Sheet, col: int, header: str, cells: list) -> ColumnSuggestion:
    sample = cells[:SAMPLE_LIMIT]
    n = len(sample)
    hcat = header_category(header)
    best = (None, "none", 0.0)
    for cat in CATEGORIES:
        if n:
            hits = sum(1 for c in sample if value_matches(cat, c.text, c.kind))
            ratio = hits / n
        else:
            ratio = 0.0
        conf = _score(cat, hcat == cat, ratio)
        if (RANK[conf], ratio, hcat == cat) > (RANK[best[1]], best[2], hcat == best[0]):
            best = (cat, conf, ratio)
    cat, conf, ratio = best
    letter = col_letter(col)
    if conf != "none":
        why = []
        if hcat == cat:
            why.append(f"열 제목 '{header}'")
        if ratio:
            why.append(f"값 {ratio:.0%}가 {CATEGORIES[cat]} 모양")
        samples = [(c.text, mask_value(cat, c.text)) for c in sample[:3]]
        return ColumnSuggestion(sheet.index, letter, header, len(cells), cat, "mask", conf, round(ratio, 3),
                                ", ".join(why) or "열 제목", samples)
    # 문장 속 개인정보 (비고 등)
    text_hits = [c for c in sample if c.kind == "str" and find_in_text(c.text)]
    if text_hits:
        ratio = len(text_hits) / n
        samples = [(c.text, mask_in_text(c.text)[0]) for c in text_hits[:3]]
        return ColumnSuggestion(sheet.index, letter, header, len(cells), "text", "partial", "medium",
                                round(ratio, 3), f"문장 속 개인정보 {len(text_hits)}건 발견", samples)
    return ColumnSuggestion(sheet.index, letter, header, len(cells), None, "keep", "none", 0.0, "", [])


def analyze(wb: Workbook, header_rows: dict | None = None) -> dict:
    """header_rows: {시트번호(str): 제목 행} 로 자동 판단을 덮어씀."""
    header_rows = {str(k): int(v) for k, v in (header_rows or {}).items()}
    sheets = []
    for sheet in wb.sheets:
        header_row = header_rows.get(str(sheet.index), find_header_row(sheet))
        headers, values = columns_of(sheet, header_row)
        cols = sorted(set(headers) | set(values))
        suggestions = [suggest_column(sheet, c, headers.get(c, ""), values.get(c, [])) for c in cols]
        max_row = max((c.row for c in sheet.cells), default=0)
        sheets.append({
            "index": sheet.index,
            "name": sheet.name,
            "state": sheet.state,
            "header_row": header_row,
            "rows": max_row,
            "columns": [asdict(s) | {"key": s.key()} for s in suggestions],
        })
    return {"sheets": sheets}
