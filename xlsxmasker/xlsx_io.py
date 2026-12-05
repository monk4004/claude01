"""xlsx 내부 XML을 직접 읽고 고치는 모듈.

openpyxl로 다시 저장하면 차트·도형·일부 서식이 사라질 수 있으므로,
셀 값과 개인정보가 든 부분만 고치고 나머지 파일 조각은 바이트 그대로 둔다.
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile
from dataclasses import dataclass, field
from datetime import datetime, timedelta

from lxml import etree

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "dc": "http://purl.org/dc/elements/1.1/",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "tc": "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
}
M = "{%s}" % NS["m"]
R_ID = "{%s}id" % NS["r"]
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
REL_SHEET = REL + "worksheet"
REL_SST = REL + "sharedStrings"
REL_STYLES = REL + "styles"
REL_COMMENTS = REL + "comments"
REL_VML = REL + "vmlDrawing"
REL_CALC = REL + "calcChain"
REL_PIVOT_DEF = REL + "pivotCacheDefinition"
REL_PIVOT_REC = REL + "pivotCacheRecords"
REL_HYPERLINK = REL + "hyperlink"
REL_THREADED = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
REL_PERSON = "http://schemas.microsoft.com/office/2017/10/relationships/person"

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


class PasswordRequired(Exception):
    """암호가 걸린 파일인데 암호가 없거나 틀림."""


class NotXlsx(Exception):
    pass


def col_letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


_REF = re.compile(r"^([A-Z]+)(\d+)$")


def split_ref(ref: str) -> tuple[int, int]:
    m = _REF.match(ref)
    if not m:
        raise ValueError(ref)
    return int(m.group(2)), col_index(m.group(1))


def decrypt_if_needed(data: bytes, password: str | None) -> tuple[bytes, bool]:
    """암호 걸린 xlsx면 풀어서 돌려줌. (데이터, 암호였는지)"""
    if data[:8] != OLE_MAGIC:
        return data, False
    import msoffcrypto

    try:
        f = msoffcrypto.OfficeFile(io.BytesIO(data))
        if not f.is_encrypted():
            raise NotXlsx("xls(옛 엑셀) 형식은 지원하지 않습니다. 엑셀에서 xlsx로 저장한 뒤 사용하세요.")
    except NotXlsx:
        raise
    except Exception as e:  # 옛 xls 등
        raise NotXlsx("xlsx 파일이 아닙니다. (xls는 엑셀에서 xlsx로 저장한 뒤 사용하세요)") from e
    if not password:
        raise PasswordRequired("암호가 걸린 파일입니다. 암호를 입력하세요.")
    out = io.BytesIO()
    try:
        f.load_key(password=password)
        f.decrypt(out)
    except Exception as e:
        raise PasswordRequired("암호가 맞지 않습니다.") from e
    return out.getvalue(), True


def encrypt_xlsx(data: bytes, password: str) -> bytes:
    from msoffcrypto.format.ooxml import OOXMLFile

    out = io.BytesIO()
    OOXMLFile(io.BytesIO(data)).encrypt(password, out)
    return out.getvalue()


def excel_serial_to_date(v: float) -> datetime:
    return datetime(1899, 12, 30) + timedelta(days=float(v))


def format_number(v: str) -> str:
    """엑셀 숫자값을 사람이 보는 글자로 (1012345678.0 → 1012345678)."""
    try:
        f = float(v)
    except ValueError:
        return v
    if f.is_integer() and abs(f) < 1e16:
        return str(int(f))
    return repr(f)


@dataclass
class Rel:
    id: str
    type: str
    target: str  # 패키지 안 절대 경로(앞 / 없음) 또는 외부 주소
    external: bool
    el: etree._Element


@dataclass
class CellInfo:
    el: etree._Element
    row: int
    col: int
    text: str
    kind: str  # str, num, date, bool, err, empty
    has_formula: bool

    @property
    def ref(self) -> str:
        return f"{col_letter(self.col)}{self.row}"


@dataclass
class Sheet:
    index: int
    name: str
    part: str
    state: str  # visible, hidden, veryHidden
    cells: list[CellInfo] = field(default_factory=list)


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
XLSM_MIME = "application/vnd.ms-excel.sheet.macroEnabled.12"


def macro_enabled(data: bytes) -> bool:
    """매크로 포함 통합 문서(xlsm)인지. 암호가 걸려 있거나 읽을 수 없으면 False."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as zf:
            ct = zf.read("[Content_Types].xml")
    except (zipfile.BadZipFile, KeyError):
        return False
    return b"macroEnabled" in ct


def workbook_ext(data: bytes) -> str:
    return ".xlsm" if macro_enabled(data) else ".xlsx"


class Package:
    """xlsx 압축 파일 안의 조각들."""

    def __init__(self, data: bytes, password: str | None = None):
        data, self.was_encrypted = decrypt_if_needed(data, password)
        try:
            zf = zipfile.ZipFile(io.BytesIO(data))
        except zipfile.BadZipFile as e:
            raise NotXlsx("xlsx 파일이 아니거나 손상된 파일입니다.") from e
        self.parts: dict[str, bytes] = {}
        self.infos: dict[str, zipfile.ZipInfo] = {}
        for info in zf.infolist():
            if info.is_dir():
                continue
            self.parts[info.filename] = zf.read(info)
            self.infos[info.filename] = info
        if "xl/workbook.xml" not in self.parts and "[Content_Types].xml" in self.parts:
            # 표준 경로가 아니면 _rels/.rels에서 찾음
            pass
        self._xml: dict[str, etree._Element] = {}
        self.dirty: set[str] = set()
        self.workbook_part = self._find_workbook_part()

    # ---------- 조각 읽기/쓰기 ----------
    def _find_workbook_part(self) -> str:
        for rel in self.rels(""):
            if rel.type.endswith("/officeDocument"):
                return rel.target
        if "xl/workbook.xml" in self.parts:
            return "xl/workbook.xml"
        raise NotXlsx("엑셀 통합 문서를 찾을 수 없습니다.")

    def xml(self, name: str) -> etree._Element:
        if name not in self._xml:
            parser = etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True,
                                     remove_blank_text=False)
            self._xml[name] = etree.fromstring(self.parts[name], parser)
        return self._xml[name]

    def touch(self, name: str) -> None:
        self.dirty.add(name)

    def remove_part(self, name: str) -> None:
        self.parts.pop(name, None)
        self._xml.pop(name, None)
        self.dirty.discard(name)
        rels = self.rels_name(name)
        if rels in self.parts:
            self.parts.pop(rels, None)
            self._xml.pop(rels, None)
            self.dirty.discard(rels)
        ct = self.xml("[Content_Types].xml")
        for ov in ct.findall("{%s}Override" % NS["ct"]):
            if ov.get("PartName", "").lstrip("/") == name:
                ct.remove(ov)
                self.touch("[Content_Types].xml")

    def save(self) -> bytes:
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zf:
            order = sorted(self.parts, key=lambda n: (n != "[Content_Types].xml",))
            for name in order:
                data = self.parts[name]
                if name in self.dirty and name in self._xml:
                    data = etree.tostring(self._xml[name], xml_declaration=True, encoding="UTF-8",
                                          standalone=True)
                zf.writestr(name, data, compress_type=zipfile.ZIP_DEFLATED)
        return out.getvalue()

    # ---------- 관계(rels) ----------
    @staticmethod
    def rels_name(part: str) -> str:
        d, b = posixpath.split(part)
        return posixpath.join(d, "_rels", b + ".rels") if part else "_rels/.rels"

    def rels(self, part: str) -> list[Rel]:
        name = self.rels_name(part)
        if name not in self.parts:
            return []
        root = self.xml(name)
        base = posixpath.dirname(part)
        out = []
        for el in root.findall("{%s}Relationship" % NS["pr"]):
            target = el.get("Target", "")
            external = el.get("TargetMode") == "External"
            if not external:
                if target.startswith("/"):
                    target = target.lstrip("/")
                else:
                    target = posixpath.normpath(posixpath.join(base, target))
            out.append(Rel(el.get("Id"), el.get("Type", ""), target, external, el))
        return out

    def remove_rel(self, part: str, rel: Rel) -> None:
        name = self.rels_name(part)
        root = self.xml(name)
        root.remove(rel.el)
        self.touch(name)
        if len(root) == 0 and part:
            # 남은 관계가 없으면 관계 파일도 지움
            self.parts.pop(name, None)
            self._xml.pop(name, None)
            self.dirty.discard(name)

    def text_parts(self):
        for name in self.parts:
            if name.endswith((".xml", ".rels", ".vml")):
                yield name


class Workbook:
    """셀 값 읽기와 쓰기."""

    def __init__(self, pkg: Package):
        self.pkg = pkg
        wb_part = pkg.workbook_part
        self.wb_root = pkg.xml(wb_part)
        self.wb_rels = {r.id: r for r in pkg.rels(wb_part)}
        self.sst_part = next((r.target for r in self.wb_rels.values() if r.type == REL_SST), None)
        self.shared: list[str] = []
        self.sst_root = None
        if self.sst_part and self.sst_part in pkg.parts:
            self.sst_root = pkg.xml(self.sst_part)
            for si in self.sst_root.findall(M + "si"):
                self.shared.append(self._si_text(si))
        self.date_styles = self._date_styles()
        self.sheets: list[Sheet] = []
        sheets_el = self.wb_root.find(M + "sheets")
        for i, sh in enumerate(sheets_el.findall(M + "sheet") if sheets_el is not None else []):
            rel = self.wb_rels.get(sh.get(R_ID))
            if not rel or rel.type != REL_SHEET or rel.target not in pkg.parts:
                continue  # 차트 시트 등
            sheet = Sheet(i, sh.get("name", f"Sheet{i+1}"), rel.target, sh.get("state", "visible"))
            self._load_cells(sheet)
            self.sheets.append(sheet)

    @staticmethod
    def _si_text(si) -> str:
        parts = []
        for el in si.iter(M + "t"):
            # 일본어 읽기(rPh) 안의 글자는 제외
            p = el.getparent()
            if p is not None and p.tag == M + "rPh":
                continue
            parts.append(el.text or "")
        return "".join(parts)

    def _date_styles(self) -> set[int]:
        styles = next((r.target for r in self.wb_rels.values() if r.type == REL_STYLES), None)
        if not styles or styles not in self.pkg.parts:
            return set()
        root = self.pkg.xml(styles)
        custom = {}
        nf = root.find(M + "numFmts")
        if nf is not None:
            for f in nf.findall(M + "numFmt"):
                custom[int(f.get("numFmtId", "0"))] = f.get("formatCode", "")
        builtin_dates = set(range(14, 23)) | set(range(27, 37)) | {45, 46, 47} | set(range(50, 59))
        out = set()
        xfs = root.find(M + "cellXfs")
        if xfs is None:
            return out
        for i, xf in enumerate(xfs.findall(M + "xf")):
            fid = int(xf.get("numFmtId", "0"))
            if fid in builtin_dates:
                out.add(i)
            elif fid in custom:
                code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", custom[fid]).lower()
                if re.search(r"[yd]", code) or ("m" in code and "h" not in code and "s" not in code
                                                and "0" not in code and "#" not in code):
                    out.add(i)
        return out

    def _load_cells(self, sheet: Sheet) -> None:
        root = self.pkg.xml(sheet.part)
        sd = root.find(M + "sheetData")
        if sd is None:
            return
        row_no = 0
        for row in sd.findall(M + "row"):
            row_no = int(row.get("r", row_no + 1))
            col_no = 0
            for c in row.findall(M + "c"):
                ref = c.get("r")
                if ref:
                    row_no_c, col_no = split_ref(ref)
                else:
                    col_no += 1
                    row_no_c = row_no
                    c.set("r", f"{col_letter(col_no)}{row_no}")
                    self.pkg.touch(sheet.part)
                text, kind = self.cell_value(c)
                sheet.cells.append(CellInfo(c, row_no_c, col_no, text, kind, c.find(M + "f") is not None))

    def cell_value(self, c) -> tuple[str, str]:
        t = c.get("t", "n")
        v = c.find(M + "v")
        vt = v.text if v is not None and v.text is not None else None
        if t == "s":
            try:
                return self.shared[int(vt)], "str"
            except (TypeError, ValueError, IndexError):
                return "", "empty"
        if t == "inlineStr":
            is_ = c.find(M + "is")
            return (self._si_text(is_) if is_ is not None else ""), "str"
        if vt is None:
            return "", "empty"
        if t == "str":
            return vt, "str"
        if t == "b":
            return vt, "bool"
        if t == "e":
            return vt, "err"
        if t == "d":
            return vt[:10], "date"
        # 숫자
        style = int(c.get("s", "0"))
        if style in self.date_styles:
            try:
                return excel_serial_to_date(float(vt)).strftime("%Y-%m-%d"), "date"
            except (ValueError, OverflowError):
                pass
        return format_number(vt), "num"

    # ---------- 쓰기 ----------
    def _drop_formula(self, cell: CellInfo, sheet: Sheet) -> None:
        f = cell.el.find(M + "f")
        if f is None:
            return
        if f.get("t") == "shared" and f.get("ref"):
            # 공유 수식의 기준 셀이면, 같은 공유 수식을 쓰는 셀들은 마지막 계산값으로 고정
            si = f.get("si")
            for other in sheet.cells:
                of = other.el.find(M + "f")
                if other is not cell and of is not None and of.get("t") == "shared" and of.get("si") == si:
                    other.el.remove(of)
                    other.has_formula = False
        cell.el.remove(f)
        cell.has_formula = False

    def set_text(self, sheet: Sheet, cell: CellInfo, text: str) -> None:
        el = cell.el
        self._drop_formula(cell, sheet)
        for tag in ("v", "is"):
            for x in el.findall(M + tag):
                el.remove(x)
        el.set("t", "inlineStr")
        is_ = etree.Element(M + "is")
        t = etree.SubElement(is_, M + "t")
        t.text = text
        if text != text.strip():
            t.set(XML_SPACE, "preserve")
        el.insert(0, is_)
        cell.text, cell.kind = text, "str"
        self.pkg.touch(sheet.part)

    def set_number(self, sheet: Sheet, cell: CellInfo, value: str) -> None:
        el = cell.el
        self._drop_formula(cell, sheet)
        for tag in ("v", "is"):
            for x in el.findall(M + tag):
                el.remove(x)
        if "t" in el.attrib:
            del el.attrib["t"]
        v = etree.Element(M + "v")
        v.text = value
        el.insert(0, v)
        cell.text, cell.kind = format_number(value), "num"
        self.pkg.touch(sheet.part)

    def clear(self, sheet: Sheet, cell: CellInfo) -> None:
        el = cell.el
        self._drop_formula(cell, sheet)
        for tag in ("v", "is"):
            for x in el.findall(M + tag):
                el.remove(x)
        if "t" in el.attrib:
            del el.attrib["t"]
        cell.text, cell.kind = "", "empty"
        self.pkg.touch(sheet.part)

    def blank_unused_shared_strings(self) -> int:
        """어느 셀도 쓰지 않게 된 공유 문자열(원래 개인정보)을 비움. 비운 개수."""
        if self.sst_root is None:
            return 0
        used: set[int] = set()
        refs = 0
        for sheet in self.sheets:
            for c in self.pkg.xml(sheet.part).iter(M + "c"):
                if c.get("t") == "s":
                    v = c.find(M + "v")
                    if v is not None and v.text and v.text.strip().isdigit():
                        used.add(int(v.text))
                        refs += 1
        blanked = 0
        for i, si in enumerate(self.sst_root.findall(M + "si")):
            if i in used or (len(si) == 1 and si[0].tag == M + "t" and not (si[0].text or "")):
                continue
            for ch in list(si):
                si.remove(ch)
            etree.SubElement(si, M + "t")
            self.shared[i] = ""
            blanked += 1
        self.sst_root.set("count", str(refs))
        self.pkg.touch(self.sst_part)
        return blanked

    def force_recalc(self) -> None:
        """calcChain 제거 + 열 때 전체 다시 계산."""
        wb_part = self.pkg.workbook_part
        for rel in list(self.wb_rels.values()):
            if rel.type == REL_CALC:
                self.pkg.remove_rel(wb_part, rel)
                self.pkg.remove_part(rel.target)
                del self.wb_rels[rel.id]
        calc = self.wb_root.find(M + "calcPr")
        if calc is None:
            calc = etree.Element(M + "calcPr")
            before = ["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews",
                      "sheets", "functionGroups", "externalReferences", "definedNames"]
            idx = 0
            for i, ch in enumerate(self.wb_root):
                if isinstance(ch.tag, str) and ch.tag.replace(M, "") in before:
                    idx = i + 1
            self.wb_root.insert(idx, calc)
        calc.set("fullCalcOnLoad", "1")
        self.pkg.touch(wb_part)
