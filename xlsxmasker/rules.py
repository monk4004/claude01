"""마스킹 규칙 (행정안전부 가이드 기준 기본값)."""
from __future__ import annotations

import re

from .patterns import COMPOUND_SURNAMES, find_in_text

STAR = "*"


def _mask_digit_positions(text: str, keep_head: int, keep_tail: int) -> str:
    """숫자만 세어 앞 keep_head개, 뒤 keep_tail개를 남기고 나머지 숫자를 *로. 하이픈 등은 유지."""
    idx = [i for i, ch in enumerate(text) if ch.isdigit()]
    n = len(idx)
    if n == 0:
        return text
    if keep_head + keep_tail >= n:
        # 너무 짧으면 절반은 가림
        keep_tail = 0
        keep_head = min(keep_head, n // 2)
    hide = set(idx[keep_head:n - keep_tail])
    return "".join(STAR if i in hide else ch for i, ch in enumerate(text))


def mask_name(t: str) -> str:
    t = t.strip()
    if not t:
        return t
    if re.search(r"[A-Za-z]", t):
        # 영문 이름: 단어마다 첫 글자만 남김
        return " ".join(w[0] + STAR * (len(w) - 1) if len(w) > 1 else w for w in t.split())
    n = len(t)
    if n == 1:
        return STAR
    if n == 2:
        return t[0] + STAR
    head = 2 if t.startswith(COMPOUND_SURNAMES) and n >= 4 else 1
    return t[:head] + STAR * (n - head - 1) + t[-1]


def mask_phone(t: str) -> str:
    digits = re.sub(r"\D", "", t)
    if digits.startswith("82") and len(digits) >= 11:
        head = 4 if digits[2:4] == "10" or digits[2:3] == "1" else 3
    elif digits.startswith("02"):
        head = 2
    elif digits.startswith("1") and len(digits) in (9, 10):
        head = 2  # 숫자 셀로 저장돼 0이 빠진 번호
    elif len(digits) == 8:
        head = 0  # 1588-1234 같은 대표번호: 뒤 4자리만 남김
    else:
        head = 3
    # 가운데 국번과 마지막 두 자리를 가림: 010-1234-5678 → 010-****-56**
    idx = [i for i, ch in enumerate(t) if ch.isdigit()]
    if len(idx) < head + 4:
        return _mask_digit_positions(t, head, 2)
    hide = set(idx[head:len(idx) - 4]) | set(idx[-2:])
    return "".join(STAR if i in hide else ch for i, ch in enumerate(t))


def mask_rrn(t: str) -> str:
    return _mask_digit_positions(t, 7, 0)


_ADDR_UNIT = re.compile(r"(특별시|광역시|특별자치시|특별자치도|도|시|군|구)$")


def mask_address(t: str) -> str:
    toks = t.split()
    kept = []
    for tok in toks[:3]:
        if _ADDR_UNIT.search(tok) or (not kept and tok in ("서울", "부산", "대구", "인천", "광주", "대전", "울산", "세종", "제주")):
            kept.append(tok)
        else:
            break
    if not kept:
        kept = toks[:1]
    if len(kept) == len(toks):
        return " ".join(kept[:-1] + [STAR * 3]) if len(kept) > 1 else t[:2] + STAR * 3
    return " ".join(kept) + " " + STAR * 3


def mask_email(t: str) -> str:
    t = t.strip()
    if "@" not in t:
        return mask_generic(t)
    local, domain = t.split("@", 1)
    keep = 2 if len(local) > 3 else 1
    return local[:keep] + STAR * max(len(local) - keep, 3) + "@" + domain


def mask_card(t: str) -> str:
    return _mask_digit_positions(t, 6, 4)


def mask_account(t: str) -> str:
    digits = len(re.sub(r"\D", "", t))
    tail = 6 if digits > 8 else max(digits // 2, 1)
    return _mask_digit_positions(t, digits - tail, 0)


def mask_car(t: str) -> str:
    # 마지막 4자리 숫자 중 가운데 2자리 (12가3456 → 12가**56)
    m = re.search(r"(\d{2})(\d{2})\s*$", t)
    if not m:
        return mask_generic(t)
    return t[:m.start(1)] + STAR * 2 + t[m.end(1):]


def mask_birth(t: str) -> str:
    digits = re.sub(r"\D", "", t)
    if len(digits) == 6:
        return _mask_digit_positions(t, 2, 0)
    return _mask_digit_positions(t, 4, 0)


def mask_age(t: str) -> str:
    digits = re.sub(r"\D", "", t)
    if not digits:
        return mask_generic(t)
    return f"{int(digits) // 10 * 10}대"


def mask_half(t: str) -> str:
    """여권·면허번호: 앞쪽 절반만 남김."""
    chars = [i for i, ch in enumerate(t) if ch.isalnum()]
    keep = (len(chars) + 1) // 2
    hide = set(chars[keep:])
    return "".join(STAR if i in hide else ch for i, ch in enumerate(t))


def mask_license(t: str) -> str:
    return _mask_digit_positions(t, 4, 0)


def mask_generic(t: str) -> str:
    t = str(t)
    if len(t) <= 1:
        return STAR
    return t[0] + STAR * (len(t) - 1)


MASKERS = {
    "name": mask_name,
    "phone": mask_phone,
    "rrn": mask_rrn,
    "address": mask_address,
    "email": mask_email,
    "card": mask_card,
    "account": mask_account,
    "car": mask_car,
    "birth": mask_birth,
    "age": mask_age,
    "passport": mask_half,
    "license": mask_license,
}


def mask_value(category: str, text: str) -> str:
    if not str(text).strip():
        return text
    fn = MASKERS.get(category, mask_generic)
    return fn(str(text))


def mask_in_text(text: str) -> tuple[str, int]:
    """문장 속에서 찾은 개인정보만 가림. (결과, 바꾼 개수)"""
    hits = find_in_text(text)
    if not hits:
        return text, 0
    out, pos = [], 0
    for cat, s, e in hits:
        out.append(text[pos:s])
        out.append(mask_value(cat, text[s:e]))
        pos = e
    out.append(text[pos:])
    return "".join(out), len(hits)
