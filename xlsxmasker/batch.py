"""같은 형식의 엑셀 여러 개를 한꺼번에 가리기.

첫 파일에서 고른 열·처리 방법을 나머지 파일에 그대로 적용한다. 열은 위치가 아니라
'시트 이름 + 열 제목'으로 찾으므로, 파일마다 열 순서가 조금 달라도 같은 제목의 열을 가린다.
가명표는 모든 파일이 함께 써서 같은 사람은 어느 파일에서든 같은 가명이 된다. 대응표는 하나.
"""
from __future__ import annotations

import io
import zipfile
from dataclasses import dataclass, field

from .detect import find_header_row
from .engine import process
from .names import out_filename
from .pseudo import Pseudonymizer
from .verify import verify
from .xlsx_io import Package, Workbook, col_letter, workbook_ext

MAX_FILES = 100


def _headers(sheet, header_row: int) -> dict[str, str]:
    return {col_letter(c.col): c.text.strip() for c in sheet.cells if c.row == header_row}


def _plan(first: bytes, config: dict) -> list[dict]:
    """첫 파일 설정을 '시트 이름·번호, 제목 행, 열 제목, 열 글자' 목록으로 바꿈."""
    wb = Workbook(Package(first))
    hr_override = {str(k): int(v) for k, v in (config.get("header_rows") or {}).items()}
    plan = []
    for key, spec in (config.get("columns") or {}).items():
        if spec.get("action", "keep") == "keep":
            continue
        idx, col = key.split(":")
        sheet = next((s for s in wb.sheets if str(s.index) == idx), None)
        if sheet is None:
            continue
        hr = hr_override.get(idx, find_header_row(sheet))
        plan.append({"sheet": sheet.name, "index": idx, "header_row": hr, "col": col,
                     "header": _headers(sheet, hr).get(col, ""), "spec": spec})
    # 동명이인 구분 기준 열도 열 제목으로 옮긴다
    for idx, dcols in (config.get("distinct") or {}).items():
        sheet = next((s for s in wb.sheets if str(s.index) == str(idx)), None)
        if sheet is None:
            continue
        hr = hr_override.get(str(idx), find_header_row(sheet))
        heads = _headers(sheet, hr)
        for col in dcols:
            plan.append({"sheet": sheet.name, "index": str(idx), "header_row": hr, "col": col,
                         "header": heads.get(col, ""), "distinct": True})
    return plan


def map_config(plan: list[dict], data: bytes, config: dict) -> tuple[dict, list[str]]:
    """다른 파일에 맞춘 설정과 찾지 못한 열 목록."""
    wb = Workbook(Package(data))
    columns, header_rows, distinct, missing = {}, {}, {}, []
    for p in plan:
        sheet = next((s for s in wb.sheets if s.name == p["sheet"]), None) or \
            next((s for s in wb.sheets if str(s.index) == p["index"]), None)
        if sheet is None:
            missing.append(f"시트 ‘{p['sheet']}’")
            continue
        hr = p["header_row"]
        heads = _headers(sheet, hr)
        if p["header"] and heads.get(p["col"]) != p["header"]:
            # 제목 행이 한두 줄 밀렸거나 열 순서가 바뀐 경우
            alt = find_header_row(sheet)
            for row in dict.fromkeys([hr, alt]):
                found = next((c for c, h in _headers(sheet, row).items() if h == p["header"]), None)
                if found:
                    hr, col = row, found
                    break
            else:
                missing.append(f"{p['sheet']}의 ‘{p['header']}’ 열")
                continue
        else:
            col = p["col"]
        if p.get("distinct"):
            distinct.setdefault(str(sheet.index), []).append(col)
            continue
        header_rows[str(sheet.index)] = hr
        columns[f"{sheet.index}:{col}"] = p["spec"]
    cfg = {"columns": columns, "header_rows": header_rows, "options": config.get("options") or {}}
    if distinct:
        cfg["distinct"] = distinct
    return cfg, missing


def check_files(first: bytes, others: list[tuple[str, bytes]]) -> list[dict]:
    """올린 직후: 첫 파일과 시트·열 제목이 얼마나 같은지 미리 알려 줌."""
    wb1 = Workbook(Package(first))
    sig1 = {s.name: set(_headers(s, find_header_row(s)).values()) - {""} for s in wb1.sheets}
    out = []
    for name, data in others:
        try:
            wb = Workbook(Package(data))
        except Exception as e:  # 손상된 파일 등
            out.append({"name": name, "ok": False, "note": f"열 수 없음: {e}"})
            continue
        sig = {s.name: set(_headers(s, find_header_row(s)).values()) - {""} for s in wb.sheets}
        rows = sum(max((c.row for c in s.cells), default=0) for s in wb.sheets)
        same = [n for n in sig1 if n in sig and sig1[n] and len(sig1[n] & sig[n]) >= max(1, len(sig1[n]) // 2)]
        ok = bool(same) or not any(sig1.values())
        out.append({"name": name, "ok": ok, "rows": rows,
                    "note": "" if ok else "첫 파일과 형식이 다름"})
    return out


@dataclass
class FileResult:
    name: str
    out_name: str
    output: bytes | None
    cells: int = 0
    left: int = 0
    missing: list = field(default_factory=list)
    error: str = ""


@dataclass
class BatchResult:
    files: list[FileResult]
    pseudo: Pseudonymizer

    def zip_bytes(self) -> bytes:
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for f in self.files:
                if f.output:
                    zf.writestr(f.out_name, f.output)
        return buf.getvalue()

    def summary(self) -> list[dict]:
        return [{"name": f.name, "out_name": f.out_name, "cells": f.cells, "left": f.left, "missing": f.missing,
                 "error": f.error, "ok": bool(f.output) and not f.missing and not f.left} for f in self.files]


def process_batch(files: list[tuple[str, bytes]], config: dict) -> BatchResult:
    """files[0]이 설정을 고른 기준 파일."""
    plan = _plan(files[0][1], config)
    pseudo = Pseudonymizer()
    results = []
    used = set()
    for i, (name, data) in enumerate(files):
        out_name = out_filename(name, "가림", workbook_ext(data))
        while out_name in used:  # 같은 이름의 파일을 두 번 올린 경우
            stem, ext = out_name.rsplit(".", 1)
            out_name = f"{stem}_{len(used)}.{ext}"
        used.add(out_name)
        try:
            cfg, missing = (config, []) if i == 0 else map_config(plan, data, config)
            pseudo.current_file = out_name
            r = process(data, cfg, pseudo=pseudo)
            v = verify(r.output, r.originals)
            results.append(FileResult(name, out_name, r.output, r.stats["cells"], v["count"], missing))
        except Exception as e:
            results.append(FileResult(name, out_name, None, error=str(e)))
    pseudo.current_file = ""
    return BatchResult(results, pseudo)


__all__ = ["process_batch", "check_files", "map_config", "BatchResult"]
