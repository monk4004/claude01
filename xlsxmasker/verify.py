"""결과 파일을 처음부터 다시 열어 남은 개인정보를 찾음."""
from __future__ import annotations

import re

from lxml import etree

from .patterns import CATEGORIES, find_in_text
from .rules import mask_value
from .xlsx_io import M, Package, Workbook

MAX_FINDINGS = 300
_SKIP_PARTS = re.compile(r"^(xl/styles\.xml|xl/theme/|\[Content_Types\]\.xml|xl/sharedStrings\.xml$)")


def _preview(cat: str, text: str) -> str:
    return mask_value(cat, text) if cat in CATEGORIES else mask_value("name", text)


def verify(data: bytes, originals: set[str] | None = None, password: str | None = None) -> dict:
    """{'findings': [{'where', 'ref', 'category', 'preview'}], 'truncated': bool}"""
    originals = {o for o in (originals or set()) if len(o.strip()) >= 2}
    long_originals = [o for o in originals if len(o) >= 3]
    pkg = Package(data, password)
    wb = Workbook(pkg)
    findings: list[dict] = []

    def add(where, ref, cat, text):
        if len(findings) < MAX_FINDINGS + 1:
            findings.append({"where": where, "ref": ref, "category": cat,
                             "label": CATEGORIES.get(cat, "원래 값"), "preview": _preview(cat, text)})

    sheet_parts = set()
    for sheet in wb.sheets:
        sheet_parts.add(sheet.part)
        for cell in sheet.cells:
            t = cell.text
            if not t or cell.kind not in ("str", "num"):
                continue
            if t in originals:
                add(sheet.name, cell.ref, "original", t)
                continue
            for cat, s, e in find_in_text(t):
                add(sheet.name, cell.ref, cat, t[s:e])
        # 시트 XML 안의 다른 글자 (머리글·바닥글, 데이터 유효성 목록 등)
        root = pkg.xml(sheet.part)
        for tag in ("headerFooter", "dataValidations"):
            el = root.find(M + tag)
            if el is None:
                continue
            for text in el.itertext():
                for cat, s, e in find_in_text(text):
                    add(sheet.name, tag, cat, text[s:e])

    # 셀 밖의 모든 XML 조각
    for name in pkg.text_parts():
        if name in sheet_parts or _SKIP_PARTS.match(name):
            continue
        raw = pkg.parts[name]
        try:
            root = etree.fromstring(raw, etree.XMLParser(resolve_entities=False, no_network=True, recover=True,
                                                         huge_tree=True))
            texts = list(root.itertext()) if root is not None else []
            if root is not None:
                for el in root.iter():
                    if isinstance(el.tag, str):
                        texts.extend(v for k, v in el.attrib.items() if k in ("v", "name", "displayName", "Target"))
        except etree.XMLSyntaxError:
            texts = [raw.decode("utf-8", errors="replace")]
        for text in texts:
            if not text or not text.strip():
                continue
            hit = False
            if text in originals or any(o in text for o in long_originals):
                add(name, "", "original", text if text in originals else next(o for o in long_originals if o in text))
                hit = True
            if not hit:
                for cat, s, e in find_in_text(text):
                    add(name, "", cat, text[s:e])
    truncated = len(findings) > MAX_FINDINGS
    return {"findings": findings[:MAX_FINDINGS], "truncated": truncated, "count": len(findings[:MAX_FINDINGS])}
