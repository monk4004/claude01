"""설정대로 개인정보를 가리고 숨은 정보까지 정리."""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from lxml import etree

from .detect import find_header_row
from .patterns import CATEGORIES, find_in_text
from .pseudo import Pseudonymizer
from .rules import mask_in_text, mask_value
from .xlsx_io import (M, NS, R_ID, REL_COMMENTS, REL_HYPERLINK, REL_PERSON, REL_PIVOT_DEF, REL_PIVOT_REC,
                      REL_THREADED, REL_VML, Package, Workbook, col_letter)

DEFAULT_OPTIONS = {
    "comments": "delete",  # delete | mask
    "doc_props": True,
    "formula_cache": True,
    "pivot": True,
    "charts": True,
    "hyperlinks": True,
}
ACTIONS = {"mask", "pseudo", "clear", "keep", "partial"}


@dataclass
class Result:
    output: bytes
    pseudo: Pseudonymizer
    originals: set[str]
    stats: dict = field(default_factory=dict)
    preview: dict = field(default_factory=dict)


class Sanitizer:
    """셀 밖(차트·피벗·메모 등)에 복사된 개인정보를 바꿈."""

    def __init__(self, replacements: dict[str, str]):
        self.replacements = replacements
        # 부분 일치로 찾을 원래 값 (너무 짧은 값은 엉뚱한 글자를 바꾸므로 제외)
        self.long_originals = sorted((o for o in replacements if len(o) >= 3), key=len, reverse=True)

    def __call__(self, s: str | None) -> str | None:
        if not s:
            return s
        if s in self.replacements:
            return self.replacements[s]
        out = s
        for o in self.long_originals:
            if o in out:
                out = out.replace(o, self.replacements[o] or "***")
        out, _ = mask_in_text(out)
        return out


def _resolve_columns(config: dict) -> dict[str, dict]:
    cols = {}
    for key, spec in (config.get("columns") or {}).items():
        action = spec.get("action", "keep")
        if action not in ACTIONS:
            raise ValueError(f"알 수 없는 처리 방식: {action}")
        if action == "keep":
            continue
        cat = spec.get("category") or "generic"
        cols[key] = {
            "action": action,
            "category": cat,
            "prefix": (spec.get("prefix") or CATEGORIES.get(cat, "값")).strip() or "값",
        }
    return cols


def process(data: bytes, config: dict, password: str | None = None, preview_rows: int = 0,
            pseudo: Pseudonymizer | None = None) -> Result:
    """pseudo를 넘기면 여러 파일에 같은 가명표를 씀 (같은 사람 = 같은 가명)."""
    pkg = Package(data, password)
    wb = Workbook(pkg)
    cols = _resolve_columns(config)
    opts = DEFAULT_OPTIONS | (config.get("options") or {})
    header_override = {str(k): int(v) for k, v in (config.get("header_rows") or {}).items()}
    pseudo = pseudo if pseudo is not None else Pseudonymizer()
    replacements: dict[str, str] = {}
    stats = {"cells": 0, "by_column": {}, "formula_caches": 0, "comments": 0, "pivot_caches": 0,
             "chart_texts": 0, "doc_props": 0, "hyperlinks": 0, "shared_strings_blanked": 0}
    preview: dict[str, list] = {}
    distinct_cfg = {str(k): [str(c) for c in v] for k, v in (config.get("distinct") or {}).items() if v}
    ambiguous: dict[str, str] = {}

    # 1) 셀 값
    for sheet in wb.sheets:
        header_row = header_override.get(str(sheet.index), find_header_row(sheet))
        headers = {c.col: c.text for c in sheet.cells if c.row == header_row}
        # 동명이인 구분: 이름(성명 항목) 가명에 같은 행의 기준 열 값을 함께 씀. 바꾸기 전 원래 값으로.
        dcols = distinct_cfg.get(str(sheet.index), [])
        row_vals: dict[tuple[int, str], str] = {}
        if dcols:
            row_vals = {(c.row, col_letter(c.col)): c.text for c in sheet.cells
                        if c.row > header_row and col_letter(c.col) in dcols}
        hdr_l = {col_letter(k): v.strip() for k, v in headers.items()}
        dcats = {d: (cols.get(f"{sheet.index}:{d}") or {}).get("category", "generic") for d in dcols}
        sheet_prev = []
        for cell in sheet.cells:
            if cell.row <= header_row or not cell.text.strip() or cell.kind in ("bool", "err"):
                continue
            key = f"{sheet.index}:{col_letter(cell.col)}"
            spec = cols.get(key)
            if not spec:
                continue
            orig = cell.text
            act = spec["action"]
            if act == "mask":
                new = mask_value(spec["category"], orig)
            elif act == "pseudo":
                distinct = ()
                if dcols and spec["category"] == "name":
                    cl = col_letter(cell.col)
                    distinct = tuple((hdr_l.get(d) or d, dcats[d], row_vals.get((cell.row, d), ""))
                                     for d in dcols if d != cl)
                new = pseudo.get(spec["prefix"], spec["category"], orig, cell.kind,
                                 f"{pseudo.current_file + ' ' if pseudo.current_file else ''}{sheet.name}!{cell.ref}",
                                 distinct)
            elif act == "partial":
                new, n = mask_in_text(orig)
                if not n:
                    continue
            else:  # clear
                new = ""
            if act != "pseudo":
                pseudo.record_mask(sheet.name, headers.get(cell.col, ""), col_letter(cell.col), cell.row,
                                   new, orig, cell.kind, act)
            if new == "":
                wb.clear(sheet, cell)
            else:
                wb.set_text(sheet, cell, new)
            if orig in replacements and replacements[orig] != new and act == "pseudo":
                ambiguous[orig] = spec["category"]  # 동명이인: 숨은 곳의 이름은 어느 가명인지 몰라 마스킹
            replacements[orig] = new
            stats["cells"] += 1
            stats["by_column"][key] = stats["by_column"].get(key, 0) + 1
            if preview_rows and len(sheet_prev) < preview_rows * 4:
                sheet_prev.append({"ref": cell.ref, "row": cell.row, "col": col_letter(cell.col),
                                   "before": orig, "after": new})
        if sheet_prev:
            preview[str(sheet.index)] = sheet_prev

    for o, cat in ambiguous.items():
        replacements[o] = mask_value(cat, o)
    sanitize = Sanitizer(replacements)
    originals = set(replacements)

    # 2) 수식의 마지막 계산값
    if opts["formula_cache"]:
        for sheet in wb.sheets:
            for cell in sheet.cells:
                if not cell.has_formula or not cell.text:
                    continue
                if sanitize(cell.text) != cell.text:
                    v = cell.el.find(M + "v")
                    if v is not None:
                        cell.el.remove(v)
                        pkg.touch(sheet.part)
                        stats["formula_caches"] += 1
    if stats["cells"] or stats["formula_caches"]:
        wb.force_recalc()

    # 3) 숨은 곳들
    stats["comments"] = _comments(pkg, wb, opts["comments"], sanitize)
    if opts["pivot"]:
        stats["pivot_caches"] = _pivots(pkg, wb, sanitize)
    if opts["charts"]:
        stats["chart_texts"] = _drawing_texts(pkg, sanitize)
    if opts["doc_props"]:
        stats["doc_props"] = _doc_props(pkg, sanitize)
    if opts["hyperlinks"]:
        stats["hyperlinks"] = _hyperlinks(pkg, wb, sanitize)

    # 4) 아무 셀도 쓰지 않는 공유 문자열(원래 값) 비우기
    stats["shared_strings_blanked"] = wb.blank_unused_shared_strings()
    return Result(pkg.save(), pseudo, originals, stats, preview)


# ---------------- 메모 ----------------
_VML_SHAPE = re.compile(r"<v:shape\b.*?</v:shape>", re.S)


def _comments(pkg: Package, wb: Workbook, mode: str, sanitize) -> int:
    count = 0
    for sheet in wb.sheets:
        for rel in pkg.rels(sheet.part):
            if rel.external or rel.target not in pkg.parts:
                continue
            if rel.type == REL_COMMENTS:
                root = pkg.xml(rel.target)
                comments = root.findall(f".//{M}comment")
                count += len(comments)
                if mode == "delete":
                    pkg.remove_rel(sheet.part, rel)
                    pkg.remove_part(rel.target)
                else:
                    for a in root.iter(M + "author"):
                        a.text = "작성자"
                    for t in root.iter(M + "t"):
                        t.text = sanitize(t.text)
                    pkg.touch(rel.target)
            elif rel.type == REL_THREADED:
                if mode == "delete":
                    pkg.remove_rel(sheet.part, rel)
                    pkg.remove_part(rel.target)
                else:
                    root = pkg.xml(rel.target)
                    for t in root.iter("{%s}text" % NS["tc"]):
                        t.text = sanitize(t.text)
                    pkg.touch(rel.target)
        if mode == "delete":
            _remove_note_shapes(pkg, sheet)
    wb_part = pkg.workbook_part
    for rel in pkg.rels(wb_part):
        if rel.type == REL_PERSON and rel.target in pkg.parts:
            if mode == "delete":
                pkg.remove_rel(wb_part, rel)
                pkg.remove_part(rel.target)
            else:
                root = pkg.xml(rel.target)
                for i, p in enumerate(root.iter("{%s}person" % NS["tc"]), 1):
                    p.set("displayName", f"사용자{i}")
                    for attr in ("userId", "providerId"):
                        p.attrib.pop(attr, None)
                pkg.touch(rel.target)
    return count


def _remove_note_shapes(pkg: Package, sheet) -> None:
    root = pkg.xml(sheet.part)
    ld = root.find(M + "legacyDrawing")
    if ld is None:
        return
    rid = ld.get(R_ID)
    rel = next((r for r in pkg.rels(sheet.part) if r.id == rid and r.type == REL_VML), None)
    if rel is None or rel.target not in pkg.parts:
        return
    text = pkg.parts[rel.target].decode("utf-8", errors="replace")
    new = _VML_SHAPE.sub(lambda m: "" if 'ObjectType="Note"' in m.group() else m.group(), text)
    if not re.search(r"<v:shape[\s>]", new):
        root.remove(ld)
        pkg.touch(sheet.part)
        pkg.remove_rel(sheet.part, rel)
        pkg.remove_part(rel.target)
    elif new != text:
        pkg.parts[rel.target] = new.encode("utf-8")


# ---------------- 피벗 ----------------
def _pivots(pkg: Package, wb: Workbook, sanitize) -> int:
    n = 0
    for rel in pkg.rels(pkg.workbook_part):
        if rel.type != REL_PIVOT_DEF or rel.target not in pkg.parts:
            continue
        part = rel.target
        root = pkg.xml(part)
        for parent in root.iter(M + "sharedItems", M + "groupItems"):
            seen = set()
            for s in parent.findall(M + "s"):
                v = s.get("v")
                new = sanitize(v) if v else v
                if new in seen:
                    k = 2
                    while f"{new} ({k})" in seen:
                        k += 1
                    new = f"{new} ({k})"
                seen.add(new)
                if new != v:
                    s.set("v", new)
        # 원본 데이터 사본(records)은 지우고, 열 때 원본 표에서 새로 만들게 함
        for r in pkg.rels(part):
            if r.type == REL_PIVOT_REC:
                pkg.remove_rel(part, r)
                pkg.remove_part(r.target)
        root.attrib.pop(R_ID, None)
        root.set("saveData", "0")
        root.set("refreshOnLoad", "1")
        pkg.touch(part)
        n += 1
    return n


# ---------------- 차트·도형 글자 ----------------
_CHART = re.compile(r"^xl/(charts/chart|drawings/drawing|charts/chartEx)\d*\.xml$")


def _drawing_texts(pkg: Package, sanitize) -> int:
    n = 0
    for name in list(pkg.parts):
        if not _CHART.match(name):
            continue
        root = pkg.xml(name)
        changed = False
        for el in root.iter():
            if not isinstance(el.tag, str) or el.text is None:
                continue
            local = etree.QName(el).localname
            if local not in ("v", "t"):
                continue
            new = sanitize(el.text)
            if new != el.text:
                el.text = new
                changed = True
                n += 1
        if changed:
            pkg.touch(name)
    return n


# ---------------- 문서 속성 ----------------
def _doc_props(pkg: Package, sanitize) -> int:
    n = 0
    core = "docProps/core.xml"
    if core in pkg.parts:
        root = pkg.xml(core)
        for tag in ("{%s}creator" % NS["dc"], "{%s}lastModifiedBy" % NS["cp"]):
            for el in root.iter(tag):
                if el.text:
                    el.text = ""
                    n += 1
        for tag in ("title", "subject", "description"):
            for el in root.iter("{%s}%s" % (NS["dc"], tag)):
                new = sanitize(el.text)
                if new != el.text:
                    el.text = new
                    n += 1
        for el in root.iter("{%s}keywords" % NS["cp"]):
            new = sanitize(el.text)
            if new != el.text:
                el.text = new
                n += 1
        pkg.touch(core)
    app = "docProps/app.xml"
    if app in pkg.parts:
        root = pkg.xml(app)
        for tag in ("Company", "Manager"):
            for el in root.iter("{%s}%s" % (NS["ep"], tag)):
                if el.text:
                    el.text = ""
                    n += 1
        pkg.touch(app)
    custom = "docProps/custom.xml"
    if custom in pkg.parts:
        root = pkg.xml(custom)
        for el in root.iter():
            if isinstance(el.tag, str) and el.text and len(el) == 0:
                new = sanitize(el.text)
                if new != el.text:
                    el.text = new
                    n += 1
        pkg.touch(custom)
    return n


# ---------------- 하이퍼링크 ----------------
def _hyperlinks(pkg: Package, wb: Workbook, sanitize) -> int:
    n = 0
    for sheet in wb.sheets:
        for rel in pkg.rels(sheet.part):
            if rel.type == REL_HYPERLINK and rel.external:
                target = rel.el.get("Target", "")
                if target.lower().startswith("mailto:"):
                    new = "mailto:" + (mask_value("email", target[7:].split("?")[0]))
                else:
                    new = sanitize(target)
                if new != target:
                    rel.el.set("Target", new)
                    pkg.touch(pkg.rels_name(sheet.part))
                    n += 1
        root = pkg.xml(sheet.part)
        hl = root.find(M + "hyperlinks")
        if hl is not None:
            for h in hl.findall(M + "hyperlink"):
                for attr in ("display", "tooltip"):
                    v = h.get(attr)
                    if v and sanitize(v) != v:
                        h.set(attr, sanitize(v))
                        pkg.touch(sheet.part)
                        n += 1
    return n


__all__ = ["process", "Result", "DEFAULT_OPTIONS", "find_in_text"]
