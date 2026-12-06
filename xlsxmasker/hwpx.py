"""한글 문서(HWPX) 개인정보 찾기·가리기·되돌리기.

HWPX는 xlsx처럼 zip 안에 XML 조각이 들어 있는 형식이다. 글자는 문단(hp:p) → 글자 묶음(hp:run)
→ 글자(hp:t)에 들어 있으므로, 글자만 바꾸고 나머지 XML(서식·표·그림)은 그대로 둔다.

- 한 문단의 글자를 이어 붙여 찾는다. 글자 모양이 중간에 바뀌어 010-1234-까지와 5678이 다른
  묶음에 나뉘어 있어도 찾는다.
- 표 안, 머리말·꼬리말, 각주·미주, 메모, 글상자, 숨은 설명, 변경 추적으로 지운 글자도 문단이므로
  함께 찾는다.
- 문단 밖에 남는 곳(문서 정보, 미리보기 그림·글자, 링크 주소, 메모·변경 추적 작성자)은 따로 정리한다.
- HWP(바이너리, 한글 2010 이전 기본 형식)는 지원하지 않는다.
"""
from __future__ import annotations

import io
import re
import struct
import zipfile
import zlib
from dataclasses import dataclass, field

from lxml import etree

from .patterns import CATEGORIES, HEADER_KEYWORDS, STRONG, find_in_text, header_category, looks_like_name, \
    value_matches
from .pseudo import DocMaskEntry, Pseudonymizer
from .rules import mask_value

HWPX_MIME = "application/hwp+zip"
HWPX_DOWNLOAD_MIME = "application/haansofthwpx"
MAX_FINDINGS = 300

DEFAULT_HWPX_OPTIONS = {
    "memos": "delete",       # delete | mask
    "doc_props": True,       # 지은이·마지막 저장한 사람 등
    "preview": True,         # 미리보기 그림·글자
    "track_authors": True,   # 변경 추적 작성자 이름
    "hyperlinks": True,      # 링크 주소
}
ACTIONS = {"mask", "pseudo", "clear"}

WHERE_LABEL = {
    "body": "본문", "cell": "표", "caption": "표·그림 제목", "text_box": "글상자", "header": "머리말",
    "footer": "꼬리말", "footnote": "각주", "endnote": "미주", "memo": "메모", "hidden_comment": "숨은 설명",
    "master_page": "바탕쪽",
}
OBJECT_TAGS = {"tbl", "pic", "equation", "ole", "chart", "video", "textart", "line", "rect", "ellipse", "arc",
               "polygon", "curve", "connectLine", "container"}
# 글자 사이를 띄우는 요소 (이어 붙이면 다른 낱말이 붙어 버림)
_SPACE_TAGS = {"tab", "lineBreak", "nbSpace", "fwSpace", "hyphen"}
_PARSER = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True, remove_blank_text=False)


class NotHwpx(Exception):
    pass


class HwpBinary(NotHwpx):
    pass


def _local(el) -> str:
    tag = el.tag if isinstance(el.tag, str) else ""
    return tag.rsplit("}", 1)[-1]


def is_hwp_binary(data: bytes) -> bool:
    return data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" or data[:17] == b"HWP Document File"


def is_hwpx(data: bytes) -> bool:
    if data[:2] != b"PK":
        return False
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
        names = set(zf.namelist())
        if "mimetype" in names and zf.read("mimetype").strip() == HWPX_MIME.encode():
            return True
        return "Contents/content.hpf" in names
    except zipfile.BadZipFile:
        return False


HWP_GUIDE = ("HWP 파일은 지원하지 않습니다. 한글에서 [파일 → 다른 이름으로 저장하기] → "
             "‘한글 표준 문서(*.hwpx)’로 저장 후 사용하세요.")


# ───────────────────────── 압축 파일 ─────────────────────────
class HwpxPackage:
    """hwpx 안의 조각들. 저장할 때 원래 순서와 압축 방식을 지킨다 (mimetype은 맨 앞, 압축 안 함)."""

    def __init__(self, data: bytes):
        if is_hwp_binary(data):
            raise HwpBinary(HWP_GUIDE)
        try:
            zf = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile as e:
            raise NotHwpx("한글 문서(hwpx)가 아니거나 손상된 파일입니다.") from e
        self.order: list[str] = []
        self.infos: dict[str, zipfile.ZipInfo] = {}
        self.parts: dict[str, bytes] = {}
        for info in zf.infolist():
            if info.is_dir():
                continue
            self.order.append(info.filename)
            self.infos[info.filename] = info
            self.parts[info.filename] = zf.read(info)
        if "Contents/content.hpf" not in self.parts and not any(n.startswith("Contents/section") for n in self.parts):
            raise NotHwpx("한글 문서(hwpx)가 아니거나 손상된 파일입니다.")
        manifest = self.parts.get("META-INF/manifest.xml", b"")
        if b"encryption-data" in manifest:
            raise NotHwpx("암호가 걸린 한글 문서입니다. 한글에서 [보안 → 문서 암호 변경/해제]로 암호를 푼 뒤 "
                          "사용하세요.")
        self._xml: dict[str, etree._Element] = {}
        self.dirty: set[str] = set()

    def xml(self, name: str) -> etree._Element:
        if name not in self._xml:
            self._xml[name] = etree.fromstring(self.parts[name], _PARSER)
        return self._xml[name]

    def touch(self, name: str) -> None:
        self.dirty.add(name)

    def set_bytes(self, name: str, data: bytes) -> None:
        self.parts[name] = data
        self._xml.pop(name, None)
        self.dirty.discard(name)

    def text_parts(self) -> list[str]:
        """문단이 들어 있는 조각: 구역(section)과 바탕쪽(masterpage)을 문서 순서대로."""
        def num(n):
            m = re.search(r"(\d+)\.xml$", n)
            return int(m.group(1)) if m else 0
        secs = sorted((n for n in self.parts if re.match(r"Contents/section\d+\.xml$", n)), key=num)
        masters = sorted((n for n in self.parts if re.match(r"Contents/masterpage\d+\.xml$", n)), key=num)
        return secs + masters

    def save(self) -> bytes:
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w") as zf:
            order = sorted(self.order, key=lambda n: n != "mimetype")
            for name in order:
                if name not in self.parts:
                    continue
                data = self.parts[name]
                if name in self.dirty and name in self._xml:
                    data = etree.tostring(self._xml[name], xml_declaration=True, encoding="UTF-8", standalone=True)
                old = self.infos[name]
                info = zipfile.ZipInfo(name, date_time=old.date_time)
                info.compress_type = zipfile.ZIP_STORED if name == "mimetype" else (
                    old.compress_type if old.compress_type in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED)
                    else zipfile.ZIP_DEFLATED)
                info.external_attr = old.external_attr
                zf.writestr(info, data)
        return out.getvalue()


# ───────────────────────── 문단 ─────────────────────────
@dataclass
class Para:
    part: str
    el: etree._Element
    where: str
    table: int | None = None
    row: int | None = None
    col: int | None = None
    body_no: int | None = None
    text: str = ""
    segs: list = field(default_factory=list)  # (시작, 끝, 요소, "text"|"tail")

    @property
    def label(self) -> str:
        if self.where == "cell":
            return f"표 {self.table} · {self.row + 1}행 {self.col + 1}열"
        if self.where == "body" and self.body_no:
            return f"본문 {self.body_no}번째 문단"
        return WHERE_LABEL.get(self.where, "본문")

    def build(self) -> None:
        """문단 바로 아래 글자 묶음의 글자를 이어 붙임. 표·그림 같은 개체 자리는 줄바꿈으로 띄움."""
        buf: list[str] = []
        pos = 0
        segs = []

        def add(node, attr, s):
            nonlocal pos
            if s:
                segs.append((pos, pos + len(s), node, attr))
                buf.append(s)
                pos += len(s)

        def gap(ch):
            nonlocal pos
            buf.append(ch)
            pos += len(ch)

        for run in self.el:
            if _local(run) != "run":
                continue
            for ch in run:
                name = _local(ch)
                if name == "t":
                    add(ch, "text", ch.text)
                    for sub in ch:
                        if _local(sub) in _SPACE_TAGS:
                            gap(" ")
                        add(sub, "tail", sub.tail)
                elif name in OBJECT_TAGS:
                    gap("\n")
        self.text = "".join(buf)
        self.segs = segs

    def apply(self, edits: list[tuple[int, int, str]]) -> None:
        """edits: 겹치지 않는 (시작, 끝, 바꿀 글자). 여러 묶음에 걸친 값은 첫 묶음에 새 글자를 넣고
        나머지 묶음에서는 해당 글자를 지운다 (서식은 그대로)."""
        if not edits:
            return
        edits = sorted(edits)
        owner = {}
        for i, (s, e, _r) in enumerate(edits):
            for j, (a, b, _n, _t) in enumerate(self.segs):
                if b > s and a < e:
                    owner[i] = j
                    break
        for j, (a, b, node, attr) in enumerate(self.segs):
            mine = [(i, s, e, r) for i, (s, e, r) in enumerate(edits) if i in owner and e > a and s < b]
            if not mine:
                continue
            out, p = [], a
            for i, s, e, r in mine:
                lo = max(s, a)
                if p < lo:
                    out.append(self.text[p:lo])
                if owner[i] == j:
                    out.append(r)
                p = max(p, min(e, b))
            out.append(self.text[p:b])
            new = "".join(out)
            if attr == "text":
                node.text = new
            else:
                node.tail = new
        # 글자 수가 바뀌면 한글이 저장해 둔 줄 나눔 정보(linesegarray)가 어긋나므로 지워서 다시 계산하게 함
        for child in list(self.el):
            if _local(child) == "linesegarray":
                self.el.remove(child)
        self.build()


class Document:
    def __init__(self, pkg: HwpxPackage):
        self.pkg = pkg
        self.paras: list[Para] = []
        self.tables: dict[int, dict[tuple[int, int], dict]] = {}
        self.counts = {"memo_fields": 0, "track_changes": 0, "hyperlinks": 0}
        self._table_no = 0
        self._body_no = 0
        for part in pkg.text_parts():
            root = pkg.xml(part)
            base = "master_page" if "masterpage" in part else "body"
            self._walk(part, root, {"where": base}, top=(base == "body"))
        for p in self.paras:
            p.build()
            if p.where == "cell":
                cell = self.tables[p.table].setdefault((p.row, p.col), {"text": [], "span": 1})
                cell["text"].append(p.text)
        for t in self.tables.values():
            for cell in t.values():
                cell["text"] = "\n".join(cell["text"]).strip()

    def _walk(self, part, node, ctx, top=False, cell_span=None):
        for child in node:
            name = _local(child)
            if name == "p":
                body_no = None
                if top:
                    self._body_no += 1
                    body_no = self._body_no
                self.paras.append(Para(part, child, ctx["where"], ctx.get("table"), ctx.get("row"), ctx.get("col"),
                                       body_no))
                self._walk(part, child, ctx)
            elif name == "fieldBegin":
                ftype = child.get("type")
                if ftype == "MEMO":
                    self.counts["memo_fields"] += 1
                    for sub in child:
                        if _local(sub) == "subList":
                            self._walk(part, sub, ctx | {"where": "memo"})
                elif ftype == "HYPERLINK":
                    self.counts["hyperlinks"] += 1
            elif name == "tbl":
                self._table_no += 1
                tno = self._table_no
                self.tables[tno] = {}
                for sec in child:
                    sname = _local(sec)
                    if sname == "tr":
                        for tc in sec:
                            if _local(tc) != "tc":
                                continue
                            addr = next((n for n in tc if _local(n) == "cellAddr"), None)
                            span = next((n for n in tc if _local(n) == "cellSpan"), None)
                            row = int(addr.get("rowAddr", 0)) if addr is not None else 0
                            col = int(addr.get("colAddr", 0)) if addr is not None else 0
                            cspan = int(span.get("colSpan", 1)) if span is not None else 1
                            self.tables[tno].setdefault((row, col), {"text": [], "span": cspan})
                            self._walk(part, tc, ctx | {"where": "cell", "table": tno, "row": row, "col": col})
                    elif sname == "caption":
                        self._walk(part, sec, ctx | {"where": "caption"})
                    else:
                        self._walk(part, sec, ctx)
            elif name == "caption":
                self._walk(part, child, ctx | {"where": "caption"})
            elif name == "drawText":
                self._walk(part, child, ctx | {"where": "text_box"})
            elif name in ("header", "footer"):
                self._walk(part, child, ctx | {"where": name})
            elif name in ("footNote", "endNote"):
                self._walk(part, child, ctx | {"where": "footnote" if name == "footNote" else "endnote"})
            elif name == "memogroup":
                self._walk(part, child, ctx | {"where": "memo"})
            elif name == "hiddenComment":
                self._walk(part, child, ctx | {"where": "hidden_comment"})
            else:
                if name in ("deleteBegin", "insertBegin"):
                    self.counts["track_changes"] += 1
                self._walk(part, child, ctx)


# ───────────────────────── 찾기 ─────────────────────────
_KO_LABELS = sorted({w for cat, ws in HEADER_KEYWORDS.items() for w in ws if re.fullmatch(r"[가-힣]{2,}", w)},
                    key=len, reverse=True)
_LABEL_RE = re.compile(r"(?P<label>" + "|".join(_KO_LABELS) + r")\s*(?:\([^)]{0,10}\))?\s*[:：]\s*(?P<val>.+)")
# 숫자로 된 값은 쌍점 없이 '계좌 110-123-456789'처럼 써도 찾음
_LABEL_NUM_RE = re.compile(r"(?P<label>계좌번호|계좌|통장|생년월일|생일|나이|연령)\s+(?P<val>[\d만].+)")
# 사람을 가리키는 낱말 바로 뒤의 이름 ('담당자 홍길동', '신청인 김영희')
_LABEL_NAME_RE = re.compile(r"(?<![가-힣])(?P<label>성명|이름|성함|신청인|대표자|보호자|담당자|수령인|예금주)\s+(?P<val>[가-힣]{2,5}.*)")
_VALUE_RE = {
    "name": re.compile(r"^([가-힣]{2,5})(?![가-힣])"),
    "birth": re.compile(r"^((?:19|20)\d{2}\s?[-./년]\s?\d{1,2}\s?[-./월]\s?\d{1,2}\s?일?|(?:19|20)\d{6}|\d{6})(?!\d)"),
    "age": re.compile(r"^((?:만\s?)?\d{1,3}\s?(?:세|살))"),
    "account": re.compile(r"^(\d[\d-]{8,}\d)(?!\d)"),
}
# '신청인 정보', '보호자 연락처'처럼 사람 낱말 뒤에 흔히 오는 낱말 (이름이 아님)
_NOT_NAME_WORDS = {"정보", "명단", "현황", "목록", "서명", "확인", "기재", "작성", "등록", "변경", "정정", "대리",
                   "동의", "본인", "인적", "사항", "관계", "구분", "번호", "명의", "직인", "날인", "제출", "신청",
                   "선정", "교육", "지정", "자격", "요건", "외", "등", "전원", "모두", "각각", "부재", "미상", "성명"}
_ADDR_HINT = re.compile(r"(?:시|도|군|구|읍|면|동|리|로|길)(?:\s|\d|$)")
_ADDR_STOP = re.compile(r"\s{2,}|\s*/\s*|\s*[,，]\s*(?=\S+\s*[:：])|\s+(?=\S{2,6}\s*[:：])")


def extract_value(cat: str, text: str) -> str | None:
    """표 칸이나 '성명: 홍길동'의 값 부분에서 실제 개인정보만 떼어 냄."""
    t = text.strip()
    if not t or header_category(t) == cat and len(t) <= 12:
        return None
    if cat in STRONG:
        hits = find_in_text(t)
        return t[hits[0][1]:hits[0][2]] if hits else (t if value_matches(cat, t) else None)
    if cat == "name":
        m = re.match(r"^([A-Z][a-z]+(?: [A-Z][a-z]+){1,2})\b", t)
        if m:
            return m.group(1)
        m = _VALUE_RE["name"].match(t)
        if not m or m.group(1) in _NOT_NAME_WORDS or header_category(m.group(1)):
            return None
        return m.group(1) if looks_like_name(m.group(1)) else None
    if cat == "address":
        v = _ADDR_STOP.split(t, 1)[0].strip().split("\n")[0].strip()
        return v if len(v) >= 5 and (_ADDR_HINT.search(v) or value_matches("address", v)) else None
    if cat in _VALUE_RE:
        m = _VALUE_RE[cat].match(t)
        if not m:
            return None
        v = m.group(1).strip()
        if cat == "birth" and not value_matches("birth", re.sub(r"\s", "", v).rstrip("일").replace("년", "-")
                                                .replace("월", "-")) and not value_matches("birth", v):
            return None
        return v
    return None


def _is_label(text: str) -> str | None:
    t = re.sub(r"[\s:：()（）*※]", "", text)
    if not t or len(t) > 10:
        return None
    return header_category(t)


@dataclass
class Item:
    category: str
    value: str
    source: str  # pattern | table | label | name | user
    places: list = field(default_factory=list)  # (문단 번호, 위치, 문맥 앞, 문맥 뒤)

    @property
    def key(self) -> str:
        return f"{self.category}\x1f{self.value}"


def _boundary(cat: str, value: str) -> tuple[str, str]:
    if cat == "name" or (re.fullmatch(r"[가-힣]+", value) and len(value) <= 3):
        return r"(?<![가-힣A-Za-z])", ""
    if re.match(r"\d", value) or re.search(r"\d$", value):
        return r"(?<!\d)", r"(?!\d)"
    return "", ""


def compile_values(values: list[tuple[str, str]]) -> re.Pattern | None:
    """(항목, 값) 목록 → 긴 값부터 찾는 정규식. 그룹 이름으로 어느 값인지 알 수 있게 순서 번호를 씀."""
    if not values:
        return None
    alts = []
    for i, (cat, v) in sorted(enumerate(values), key=lambda x: -len(x[1][1])):
        pre, post = _boundary(cat, v)
        alts.append(f"(?P<v{i}>{pre}{re.escape(v)}{post})")
    return re.compile("|".join(alts))


def _find_all(pat: re.Pattern, text: str):
    for m in pat.finditer(text):
        yield int(m.lastgroup[1:]), m.start(), m.end()


def analyze_doc(doc: Document) -> dict:
    found: dict[str, Item] = {}

    def add(cat, value, source):
        value = value.strip()
        if len(value) < 2:
            return
        it = Item(cat, value, source)
        found.setdefault(it.key, it)

    # 1) 모양으로 확실한 것 (주민번호·전화·이메일·카드 등)
    for p in doc.paras:
        for cat, s, e in find_in_text(p.text):
            add(cat, p.text[s:e], "pattern")
        # 2) '성명: 홍길동' 같은 글
        for line in p.text.split("\n"):
            for m in [*_LABEL_RE.finditer(line), *_LABEL_NUM_RE.finditer(line), *_LABEL_NAME_RE.finditer(line)]:
                cat = header_category(m.group("label"))
                if cat and cat not in STRONG:
                    v = extract_value(cat, m.group("val"))
                    if v:
                        add(cat, v, "label")
    # 3) 표: 제목 칸 오른쪽 칸, 제목 줄 아래 칸
    for table in doc.tables.values():
        labels = {rc: _is_label(c["text"]) for rc, c in table.items()}
        row_labels: dict[int, int] = {}
        for (r, _c), cat in labels.items():
            if cat:
                row_labels[r] = row_labels.get(r, 0) + 1
        for (r, c), cat in labels.items():
            if not cat:
                continue
            right = table.get((r, c + table[(r, c)]["span"]))
            if right and not labels.get((r, c + table[(r, c)]["span"])):
                v = extract_value(cat, right["text"])
                if v:
                    add(cat, v, "table")
            if row_labels.get(r, 0) >= 2:
                rr = r + 1
                while (rr, c) in table and not labels.get((rr, c)):
                    v = extract_value(cat, table[(rr, c)]["text"])
                    if v:
                        add(cat, v, "table")
                    rr += 1
    # 4) 찾은 값이 문서의 다른 곳(본문 문장 등)에 또 나오는지
    items = list(found.values())
    locate(doc, items)
    items = [it for it in items if it.places]
    items.sort(key=lambda it: (list(CATEGORIES).index(it.category) if it.category in CATEGORIES else 99,
                               it.places[0][0]))
    return {"items": [item_json(it) for it in items], "summary": summary(doc)}


def locate(doc: Document, items: list[Item]) -> None:
    pat = compile_values([(it.category, it.value) for it in items])
    if pat is None:
        return
    for pi, p in enumerate(doc.paras):
        for idx, s, e in _find_all(pat, p.text):
            items[idx].places.append((pi, p.label, p.text[max(0, s - 18):s].replace("\n", " "),
                                      p.text[e:e + 18].replace("\n", " ")))


def item_json(it: Item) -> dict:
    labels = []
    for _pi, lab, _b, _a in it.places:
        if lab not in labels:
            labels.append(lab)
    first = it.places[0]
    return {
        "key": it.key, "category": it.category, "value": it.value, "source": it.source,
        "count": len(it.places), "places": labels[:12], "more_places": max(0, len(labels) - 12),
        "context": [first[2], first[3]], "masked": mask_value(it.category, it.value),
    }


def summary(doc: Document) -> dict:
    by = {}
    for p in doc.paras:
        if p.text.strip():
            by[p.where] = by.get(p.where, 0) + 1
    pkg = doc.pkg
    images = [n for n in pkg.parts if n.startswith("BinData/") and
              re.search(r"\.(png|jpe?g|bmp|gif|tiff?|wmf|emf)$", n, re.I)]
    oles = [n for n in pkg.parts if n.startswith("BinData/") and re.search(r"\.(ole|bin)$", n, re.I)]
    meta = _meta_people(pkg)
    return {
        "paragraphs": by.get("body", 0), "tables": len(doc.tables), "places": by,
        "memos": max(doc.counts["memo_fields"], 1 if by.get("memo") else 0),
        "track_changes": doc.counts["track_changes"], "hyperlinks": doc.counts["hyperlinks"],
        "images": len(images), "oles": len(oles),
        "preview_image": "Preview/PrvImage.png" in pkg.parts, "preview_text": "Preview/PrvText.txt" in pkg.parts,
        "authors": [mask_value("name", a) if looks_like_name(a) else a[:1] + "***" for a in meta][:4],
        "track_authors": len(_track_authors(pkg)),
    }


def analyze(data: bytes) -> dict:
    return analyze_doc(Document(HwpxPackage(data)))


def find_term(data: bytes, value: str, category: str) -> dict | None:
    """사용자가 직접 넣은 낱말을 문서에서 찾음."""
    doc = Document(HwpxPackage(data))
    it = Item(category, value.strip(), "user")
    if len(it.value) < 1:
        return None
    locate(doc, [it])
    if not it.places:
        return None
    return item_json(it)


# ───────────────────────── 가리기 ─────────────────────────
@dataclass
class HwpxResult:
    output: bytes
    pseudo: Pseudonymizer
    originals: set[str]
    stats: dict
    preview: list


class _Replacer:
    def __init__(self, items: list[dict], pseudo: Pseudonymizer):
        self.items = []
        for it in items:
            act = it.get("action", "mask")
            if act == "keep":
                continue
            if act not in ACTIONS:
                raise ValueError(f"알 수 없는 처리 방식: {act}")
            v = str(it.get("value", "")).strip()
            if not v:
                continue
            cat = it.get("category") or "generic"
            prefix = (it.get("prefix") or CATEGORIES.get(cat, "값")).strip() or "값"
            self.items.append((cat, v, act, prefix))
        self.pat = compile_values([(c, v) for c, v, _a, _p in self.items])
        self.pseudo = pseudo
        self.replacements: dict[str, str] = {}

    def new_value(self, idx: int, where: str) -> str:
        cat, v, act, prefix = self.items[idx]
        if act == "mask":
            new = mask_value(cat, v)
        elif act == "pseudo":
            new = self.pseudo.get(prefix, cat, v, "str", where)
        else:
            new = ""
        self.replacements[v] = new
        return new


def process(data: bytes, config: dict, preview_limit: int = 0) -> HwpxResult:
    pkg = HwpxPackage(data)
    doc = Document(pkg)
    opts = DEFAULT_HWPX_OPTIONS | (config.get("options") or {})
    pseudo = Pseudonymizer()
    rep = _Replacer(config.get("items") or [], pseudo)
    stats = {"texts": 0, "paragraphs": 0, "memos": 0, "doc_props": 0, "preview": 0, "track_authors": 0,
             "hyperlinks": 0, "by_where": {}}
    preview = []
    order = 0
    memo_delete = opts["memos"] == "delete"

    # 1) 문단 글자
    if rep.pat is not None:
        for p in doc.paras:
            if memo_delete and p.where == "memo":
                continue
            edits = []
            for idx, s, e in _find_all(rep.pat, p.text):
                cat, v, act, _pf = rep.items[idx]
                new = rep.new_value(idx, p.label)
                edits.append((s, e, new))
                if act != "pseudo":
                    order += 1
                    pseudo.record_doc_mask(DocMaskEntry(order, p.label, new, p.text[s:e], cat, act))
            if not edits:
                continue
            before = p.text
            p.apply(edits)
            pkg.touch(p.part)
            stats["texts"] += len(edits)
            stats["paragraphs"] += 1
            stats["by_where"][p.where] = stats["by_where"].get(p.where, 0) + len(edits)
            if preview_limit and len(preview) < preview_limit:
                spans, after_spans, delta = [], [], 0
                for s, e, r in sorted(edits):
                    spans.append((s, e))
                    after_spans.append((s + delta, s + delta + len(r)))
                    delta += len(r) - (e - s)
                preview.append({"where": p.label, "kind": p.where, "before": before, "after": p.text,
                                "spans": spans, "after_spans": after_spans})

    from .engine import Sanitizer
    sanitize = Sanitizer(rep.replacements)

    # 본문 밖(링크·문서 정보·미리보기)에서 바꾼 글자는 통째로 기록해 두었다가 되돌릴 때 씀
    part_log: list[tuple[str, str, str]] = []

    def recording(where: str):
        def fn(s):
            new = sanitize(s)
            if s and new != s:
                part_log.append((where, new, s))
            return new
        return fn

    # 2) 메모
    stats["memos"] = _memos(pkg, doc, memo_delete, sanitize)
    # 3) 링크 주소 등 누름틀 설정값
    if opts["hyperlinks"]:
        stats["hyperlinks"] = _field_params(pkg, recording(PART_WHERE["field"]))
    # 4) 문서 정보
    if opts["doc_props"]:
        stats["doc_props"] = _doc_props(pkg, recording(PART_WHERE["meta"]))
    # 5) 변경 추적 작성자
    if opts["track_authors"]:
        stats["track_authors"] = _scrub_track_authors(pkg)
    # 6) 미리보기
    if opts["preview"]:
        stats["preview"] = _preview(pkg, doc, recording(PART_WHERE["preview"]))
    for where, new, orig in part_log:
        order += 1
        pseudo.record_doc_mask(DocMaskEntry(order, where, new, orig, "text", PART_ACTION))
    return HwpxResult(pkg.save(), pseudo, set(rep.replacements), stats, preview)


# 본문 밖 글자 기록: 대응표 '문서 마스킹' 시트에 처리 방식 PART_ACTION으로 남김 (본문 순서 맞추기에는 안 씀)
PART_ACTION = "part"
PART_WHERE = {"field": "링크·누름틀 설정", "meta": "문서 정보", "preview": "미리보기 글자"}


def _memos(pkg: HwpxPackage, doc: Document, delete: bool, sanitize) -> int:
    n = 0
    for part in pkg.text_parts():
        root = pkg.xml(part)
        memo_ids = set()
        for fb in list(root.iter("{*}fieldBegin")):
            if fb.get("type") != "MEMO":
                continue
            n += 1
            memo_ids.add(fb.get("id"))
            if delete:
                ctrl = fb.getparent()
                ctrl.remove(fb)
                if len(ctrl) == 0 and _local(ctrl) == "ctrl":
                    ctrl.getparent().remove(ctrl)
            else:
                for sp in fb.iter("{*}stringParam"):
                    if sp.get("name") == "Author":
                        sp.text = None
                    elif sp.get("name") == "Command" and sp.text and sp.text.startswith("MEMO/"):
                        bits = sp.text.split("/")
                        if len(bits) > 5:
                            bits[5] = ""
                            sp.text = "/".join(bits)
                for t in fb.iter("{*}t"):
                    if t.text:
                        t.text = sanitize(t.text)
            pkg.touch(part)
        if delete:
            for fe in list(root.iter("{*}fieldEnd")):
                if fe.get("beginIDRef") in memo_ids:
                    ctrl = fe.getparent()
                    ctrl.remove(fe)
                    if len(ctrl) == 0 and _local(ctrl) == "ctrl":
                        ctrl.getparent().remove(ctrl)
            for mg in list(root.iter("{*}memogroup")):
                n += sum(1 for m in mg if _local(m) == "memo")
                mg.getparent().remove(mg)
                pkg.touch(part)
        else:
            for memo in root.iter("{*}memo"):
                for attr in ("author", "Author"):
                    if memo.get(attr):
                        memo.set(attr, "")
                        pkg.touch(part)
    return n


def _field_params(pkg: HwpxPackage, sanitize) -> int:
    n = 0
    for part in pkg.text_parts():
        root = pkg.xml(part)
        for fb in root.iter("{*}fieldBegin"):
            if fb.get("type") == "MEMO":
                continue
            for sp in fb.iter("{*}stringParam"):
                v = sp.text
                if not v:
                    continue
                new = re.sub(r"mailto\\?:([^;\s]+)",
                             lambda m: m.group(0)[:m.start(1) - m.start(0)] + mask_value("email", m.group(1).split("?")[0]),
                             v, flags=re.I)
                new = sanitize(new)
                if new != v:
                    sp.text = new
                    pkg.touch(part)
                    n += 1
    return n


_META_PEOPLE = {"creator", "lastsaveby"}
_META_TEXT = {"title", "subject", "description", "keyword"}


def _meta_people(pkg: HwpxPackage) -> list[str]:
    out = []
    if "Contents/content.hpf" not in pkg.parts:
        return out
    root = pkg.xml("Contents/content.hpf")
    for el in root.iter("{*}meta"):
        if el.get("name", "").lower() in _META_PEOPLE and el.text and el.text.strip():
            if el.text.strip() not in out:
                out.append(el.text.strip())
    for el in root.iter("{*}creator"):
        if el.text and el.text.strip() and el.text.strip() not in out:
            out.append(el.text.strip())
    return out


def _doc_props(pkg: HwpxPackage, sanitize) -> int:
    n = 0
    name = "Contents/content.hpf"
    if name in pkg.parts:
        root = pkg.xml(name)
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            local = _local(el).lower()
            key = el.get("name", "").lower() if local == "meta" else local
            if key in _META_PEOPLE or local == "creator":
                if el.text and el.text.strip():
                    el.text = ""
                    n += 1
            elif key in _META_TEXT and el.text:
                new = sanitize(el.text)
                if new != el.text:
                    el.text = new
                    n += 1
        pkg.touch(name)
    # 연결 문서 경로 (C:\Users\홍길동\... 처럼 사용자 이름이 남는 경우)
    if "Contents/header.xml" in pkg.parts:
        root = pkg.xml("Contents/header.xml")
        for el in root.iter("{*}linkinfo"):
            if el.get("path"):
                el.set("path", "")
                pkg.touch("Contents/header.xml")
                n += 1
    return n


def _track_authors(pkg: HwpxPackage) -> list:
    if "Contents/header.xml" not in pkg.parts:
        return []
    return [el for el in pkg.xml("Contents/header.xml").iter("{*}trackChangeAuthor") if el.get("name")]


def _scrub_track_authors(pkg: HwpxPackage) -> int:
    els = _track_authors(pkg)
    for i, el in enumerate(els, 1):
        el.set("name", f"작성자{i}")
    if els:
        pkg.touch("Contents/header.xml")
    return len(els)


def blank_png(width: int, height: int) -> bytes:
    width, height = max(1, min(width, 2000)), max(1, min(height, 3000))
    raw = (b"\x00" + b"\xff" * width) * height

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 0, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def _decode_text(raw: bytes) -> tuple[str, str]:
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16"), "utf-16"
    try:
        return raw.decode("utf-8"), "utf-8"
    except UnicodeDecodeError:
        return raw.decode("cp949", errors="replace"), "cp949"


def _preview(pkg: HwpxPackage, doc: Document, sanitize) -> int:
    n = 0
    name = "Preview/PrvText.txt"
    if name in pkg.parts:
        text, enc = _decode_text(pkg.parts[name])
        new = "\r\n".join(sanitize(line) or "" for line in text.split("\r\n"))
        if new != text:
            pkg.set_bytes(name, new.encode(enc))
            n += 1
    name = "Preview/PrvImage.png"
    if name in pkg.parts:
        raw = pkg.parts[name]
        w, h = 210, 297
        if raw[:8] == b"\x89PNG\r\n\x1a\n" and raw[12:16] == b"IHDR":
            w, h = struct.unpack(">II", raw[16:24])
        pkg.set_bytes(name, blank_png(w, h))
        n += 1
    return n


# ───────────────────────── 다시 검사 ─────────────────────────
def verify(data: bytes, originals: set[str] | None = None) -> dict:
    originals = {o for o in (originals or set()) if len(o.strip()) >= 2}
    pkg = HwpxPackage(data)
    doc = Document(pkg)
    findings: list[dict] = []

    def add(where, cat, text):
        if len(findings) <= MAX_FINDINGS:
            findings.append({"where": where, "ref": "", "category": cat, "label": CATEGORIES.get(cat, "원래 값"),
                             "preview": mask_value(cat if cat in CATEGORIES else "name", text)})

    opat = compile_values([("generic", o) for o in originals])
    for p in doc.paras:
        hit_spans = []
        if opat is not None:
            for idx, s, e in _find_all(opat, p.text):
                add(p.label, "original", p.text[s:e])
                hit_spans.append((s, e))
        for cat, s, e in find_in_text(p.text):
            if not any(a <= s < b for a, b in hit_spans):
                add(p.label, cat, p.text[s:e])
    long_originals = [o for o in originals if len(o) >= 3]
    other = {"Contents/content.hpf": "문서 정보", "Preview/PrvText.txt": "미리보기 글자",
             "Contents/header.xml": "문서 설정"}
    for name in list(other) + pkg.text_parts():
        if name not in pkg.parts:
            continue
        if name.endswith(".txt"):
            texts = [_decode_text(pkg.parts[name])[0]]
        else:
            root = pkg.xml(name)
            texts = []
            if name in other:
                texts = [t for t in root.itertext()]
            for el in root.iter("{*}stringParam", "{*}trackChangeAuthor", "{*}linkinfo"):
                texts.extend([el.text or "", el.get("name") or "" if _local(el) == "trackChangeAuthor" else "",
                              el.get("path") or ""])
        label = other.get(name, "누름틀·링크 설정")
        for text in texts:
            if not text or not text.strip():
                continue
            o = next((o for o in long_originals if o in text), None)
            if o or text.strip() in originals:
                add(label, "original", o or text.strip())
                continue
            for cat, s, e in find_in_text(text):
                add(label, cat, text[s:e])
    truncated = len(findings) > MAX_FINDINGS
    return {"findings": findings[:MAX_FINDINGS], "truncated": truncated, "count": len(findings[:MAX_FINDINGS])}


# ───────────────────────── 되돌리기 ─────────────────────────
def restore(data: bytes, mapping) -> tuple[bytes, int, int]:
    """가명(성명001)은 글자 그대로 찾아 되돌리고, 마스킹(홍*동)은 문서 순서대로 기록과 맞춰 되돌린다.
    (결과, 되돌린 곳 수, 누구 것인지 몰라 남긴 곳 수)

    - 문장이 고쳐지거나 문단·표가 옮겨져도 가명은 찾아서 되돌린다.
    - 마스킹된 값은 같은 모양이 하나의 원래 값에만 대응하면 어디서든 되돌린다. 같은 모양이 여러
      원래 값에 대응하면(홍*동 = 홍길동, 홍기동) 문서에 나온 순서대로 맞춘다.
    - 엑셀 대응표도 쓸 수 있다: 가린 엑셀을 보고 LLM이 새로 쓴 한글 문서 속 가명을 되돌린다.
      엑셀에서 *로 가린 값은 하나의 원래 값에만 대응할 때만 되돌린다 (순서를 알 수 없으므로).
    - 지운(비운) 글자는 자리가 남지 않아 되돌릴 수 없다.
    """
    pkg = HwpxPackage(data)
    doc = Document(pkg)
    queues: dict[str, list[str]] = {}
    origins: dict[str, set[str]] = {}
    parts: dict[str, list[str]] = {}  # 본문 밖에서 통째로 바뀐 글자 → 원래 글자 (나온 순서)
    for m in sorted(getattr(mapping, "doc_masks", []), key=lambda m: m.order):
        if m.action == PART_ACTION:
            parts.setdefault(m.masked, []).append(m.original)
            continue
        if not m.masked:
            continue
        queues.setdefault(m.masked, []).append(m.original)
        origins.setdefault(m.masked, set()).add(m.original)
    sheet_origins: dict[str, set[str]] = {}
    for m in getattr(mapping, "masks", []):
        if m.masked and "*" in m.masked and m.masked not in queues:
            sheet_origins.setdefault(m.masked, set()).add(m.original)
    values: list[tuple[str, str, str]] = []  # (종류, 찾을 글자, 고정 원래 값)
    for pseudo_name, (orig, _kind) in mapping.items():
        values.append(("pseudo", pseudo_name, orig))
    for masked in queues:
        values.append(("mask", masked, ""))
    for masked, origs in sheet_origins.items():
        values.append(("sheet", masked, next(iter(origs)) if len(origs) == 1 else ""))
    if not values and not parts:
        return pkg.save(), 0, 0
    alts = ["(?!)"]
    for i, (kind, v, _o) in sorted(enumerate(values), key=lambda x: -len(x[1][1])):
        if kind == "pseudo":
            alts.append(f"(?P<v{i}>(?<![0-9A-Za-z가-힣]){re.escape(v)}(?![0-9]))")
        else:
            alts.append(f"(?P<v{i}>{re.escape(v)})")
    pat = re.compile("|".join(alts))
    n = skipped = 0
    for p in doc.paras:
        edits = []
        for idx, s, e in _find_all(pat, p.text):
            kind, v, orig = values[idx]
            if kind == "mask":
                q = queues[v]
                if q:
                    orig = q.pop(0)
                elif len(origins[v]) == 1:
                    orig = next(iter(origins[v]))
                else:
                    skipped += 1
                    continue
            elif kind == "sheet" and not orig:
                skipped += 1
                continue
            edits.append((s, e, orig))
        if edits:
            p.apply(edits)
            pkg.touch(p.part)
            n += len(edits)

    # 본문 밖: 기록된 글자와 통째로 같으면 원래 글자로, 아니면(누가 고친 경우) 가명과
    # 원래 값이 하나뿐인 마스킹만 되돌림
    def fix(s: str | None) -> str | None:
        nonlocal n
        if not s:
            return s
        q = parts.get(s)
        if q:
            n += 1
            return q.pop(0) if len(q) > 1 else q[0]

        def one(m):
            nonlocal n
            kind, v, orig = values[int(m.lastgroup[1:])]
            if kind == "mask":
                if len(origins[v]) != 1:
                    return m.group()
                orig = next(iter(origins[v]))
            if not orig:
                return m.group()
            n += 1
            return orig
        return pat.sub(one, s) if values else s

    name = "Contents/content.hpf"
    if name in pkg.parts:
        root = pkg.xml(name)
        for el in root.iter():
            if not isinstance(el.tag, str) or not el.text:
                continue
            local = _local(el).lower()
            key = el.get("name", "").lower() if local == "meta" else local
            if key in _META_TEXT:
                new = fix(el.text)
                if new != el.text:
                    el.text = new
                    pkg.touch(name)
    for part in pkg.text_parts():
        root = pkg.xml(part)
        for fb in root.iter("{*}fieldBegin"):
            if fb.get("type") == "MEMO":
                continue
            for sp in fb.iter("{*}stringParam"):
                new = fix(sp.text)
                if new != sp.text:
                    sp.text = new
                    pkg.touch(part)
    name = "Preview/PrvText.txt"
    if name in pkg.parts:
        text, enc = _decode_text(pkg.parts[name])
        new = "\r\n".join(fix(line) or "" for line in text.split("\r\n"))
        if new != text:
            pkg.set_bytes(name, new.encode(enc))
    return pkg.save(), n, skipped
