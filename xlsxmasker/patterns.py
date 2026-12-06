"""개인정보 항목 정의: 열 제목 단어, 값 패턴, 문장 속 패턴."""
from __future__ import annotations

import re
from datetime import date

# 항목 코드 → 화면 표시 이름 (가명 접두어 기본값으로도 사용)
CATEGORIES = {
    "name": "성명",
    "phone": "전화",
    "rrn": "주민번호",
    "address": "주소",
    "email": "이메일",
    "card": "카드",
    "account": "계좌",
    "car": "차량",
    "birth": "생년월일",
    "age": "나이",
    "passport": "여권",
    "license": "면허",
}

# 값 모양만으로도 꽤 확실한 항목 / 열 제목이 있어야 믿을 수 있는 항목
STRONG = {"rrn", "phone", "email", "card", "car", "passport", "license"}
WEAK = {"name", "address", "account", "birth", "age"}

# 열 제목 단어 (공백 제거·소문자 후 포함 여부로 비교). 앞에 있을수록 우선.
HEADER_KEYWORDS: dict[str, list[str]] = {
    "rrn": ["주민등록번호", "주민번호", "외국인등록번호", "등록번호", "주민", "rrn", "ssn"],
    "phone": ["휴대폰", "휴대전화", "핸드폰", "연락처", "전화", "tel", "phone", "mobile", "hp"],
    "email": ["이메일", "전자우편", "메일", "email", "e-mail", "mail"],
    "card": ["카드번호", "카드", "card"],
    "account": ["계좌번호", "계좌", "통장", "account"],
    "car": ["차량번호", "차번호", "차량", "자동차번호", "번호판"],
    "passport": ["여권번호", "여권", "passport"],
    "license": ["운전면허번호", "면허번호", "운전면허", "면허", "license"],
    "birth": ["생년월일", "생일", "출생일", "birth", "dob"],
    "age": ["나이", "연령", "만나이", "age"],
    "address": ["주소", "거주지", "소재지", "address", "addr"],
    "name": ["성명", "이름", "성함", "고객명", "환자명", "학생명", "직원명", "회원명", "신청인",
             "대표자", "보호자", "담당자", "수령인", "예금주", "name"],
}
# 이 단어가 들어간 제목은 이름 열로 보지 않음 (예: 업체명, 상품명)
NAME_EXCLUDE = ["업체", "회사", "상품", "제품", "기관", "부서", "학교", "시설", "파일", "품명",
                "과목", "건물", "단체", "법인", "상호", "프로그램", "사업", "지역", "지점"]

SIDO = ("서울|부산|대구|인천|광주|대전|울산|세종|경기|강원|충북|충남|전북|전남|경북|경남|제주|"
        "충청북|충청남|전라북|전라남|경상북|경상남|충청|전라|경상")

SURNAMES = set(
    "김이박최정강조윤장임한오서신권황안송류유전홍고문양손배백허남심노하곽성차주우구민진나지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모탁국어은편용예봉경"
)
COMPOUND_SURNAMES = ("남궁", "황보", "제갈", "선우", "독고", "사공", "서문", "동방")

_SEP = r"[-\s.]?"

VALUE_PATTERNS: dict[str, re.Pattern] = {
    "rrn": re.compile(r"^\d{6}\s?-?\s?[1-8]\d{6}$"),
    "phone": re.compile(
        r"^(?:\+?82[-\s]?)?(?:01[016789]" + _SEP + r"\d{3,4}" + _SEP + r"\d{4}"
        r"|0(?:2|[3-6][1-5]|70|50\d?)" + _SEP + r"\d{3,4}" + _SEP + r"\d{4}"
        r"|1[5-9]\d{2}-\d{4})$"
    ),
    "email": re.compile(r"^[\w.+-]+@[\w-]+(?:\.[\w-]+)+$"),
    "card": re.compile(r"^(?:\d{4}[-\s]?\d{4}[-\s]?\d{4}[-\s]?\d{3,4}|\d{4}[-\s]?\d{6}[-\s]?\d{5})$"),
    "account": re.compile(r"^(?:\d{2,6}(?:-\d{1,8}){1,4}|\d{10,14})$"),
    "car": re.compile(r"^(?:(?:" + SIDO + r")\s?)?\d{2,3}\s?[가-힣]\s?\d{4}$"),
    "passport": re.compile(r"^[MSROGDTmsrogdt]\d{8}$|^[MSROGDTmsrogdt]\d{3}[A-Za-z]\d{4}$"),
    "license": re.compile(r"^(?:\d{2}|" + SIDO + r")\s?-?\s?\d{2}\s?-?\s?\d{6}\s?-?\s?\d{2}$"),
    "birth": re.compile(
        r"^(?:(?:19|20)\d{2}\s?[-./년]\s?\d{1,2}\s?[-./월]\s?\d{1,2}\s?일?\.?|(?:19|20)\d{6}|\d{6})$"
    ),
    "age": re.compile(r"^\d{1,3}\s?(?:세|살)?$"),
    "address": re.compile(r"^(?:" + SIDO + r")\S*\s+\S+"),
    "name": re.compile(r"^[가-힣]{2,5}$"),
}

# 문장 속에서 찾을 때 쓰는 패턴 (앞뒤가 숫자가 아니어야 함)
_NB = r"(?<![\d])"
_NA = r"(?![\d])"
TEXT_PATTERNS: dict[str, re.Pattern] = {
    "rrn": re.compile(_NB + r"\d{6}\s?-\s?[1-8]\d{6}" + _NA + "|" + _NB + r"\d{6}[1-8]\d{6}" + _NA),
    "phone": re.compile(
        _NB + r"(?:01[016789]" + _SEP + r"\d{3,4}" + _SEP + r"\d{4}"
        r"|0(?:2|[3-6][1-5]|70)[-.]\d{3,4}[-.]\d{4})" + _NA
    ),
    "email": re.compile(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+"),
    "card": re.compile(_NB + r"\d{4}[-\s]\d{4}[-\s]\d{4}[-\s]\d{3,4}" + _NA + "|" + _NB + r"\d{15,16}" + _NA),
    "passport": re.compile(r"(?<![A-Za-z0-9])[MSROGDT]\d{8}(?![A-Za-z0-9])|(?<![A-Za-z0-9])[MSROGDT]\d{3}[A-Z]\d{4}(?![A-Za-z0-9])"),
    "license": re.compile(_NB + r"\d{2}-\d{2}-\d{6}-\d{2}" + _NA),
    "car": re.compile(r"(?<![\d가-힣])\d{2,3}[가-힣]\s?\d{4}" + _NA),
    # 계좌번호는 모양만으로는 다른 번호와 구분이 안 되므로 앞에 계좌·은행 낱말이 있을 때만 (번호 부분만 가림)
    "account": re.compile(
        r"(?:계좌|통장|입금|송금|이체|예금주|환불|은행|뱅크|국민|신한|우리|하나|농협|기업|제일|씨티|새마을|신협|우체국|수협|산업)"
        r"[^\d\n]{0,12}?(?<![\d-])(\d{2,6}(?:-\d{1,8}){1,4}|\d{10,14})(?![\d-])"
    ),
}
# 계좌번호로 볼 숫자 개수 (그룹이 있는 패턴은 그룹 부분만 개인정보로 봄)
ACCOUNT_DIGITS = (10, 16)


def luhn_ok(digits: str) -> bool:
    total = 0
    for i, ch in enumerate(reversed(digits)):
        d = int(ch)
        if i % 2 == 1:
            d *= 2
            if d > 9:
                d -= 9
        total += d
    return total % 10 == 0


def rrn_date_ok(digits: str) -> bool:
    """주민·외국인등록번호 앞 6자리가 실제 날짜인지 확인 (검증식은 2020.10 이후 번호에 안 맞으므로 쓰지 않음)."""
    if len(digits) < 7:
        return False
    yy, mm, dd, g = int(digits[0:2]), int(digits[2:4]), int(digits[4:6]), digits[6]
    century = {"1": 1900, "2": 1900, "5": 1900, "6": 1900, "3": 2000, "4": 2000, "7": 2000, "8": 2000}.get(g)
    if century is None:
        return False
    try:
        date(century + yy, mm, dd)
    except ValueError:
        return False
    return True


# 성씨로 시작하지만 이름이 아닌 흔한 낱말
NOT_NAMES = {"서울", "부산", "대구", "인천", "광주", "대전", "울산", "세종", "경기", "강원", "충북", "충남",
             "전북", "전남", "경북", "경남", "제주", "합계", "소계", "총계", "남자", "여자", "남성", "여성",
             "기타", "없음", "해당", "해당없음", "미정", "미상", "정상", "완료", "진행", "진행중", "대기", "보류",
             "승인", "반려", "취소", "신규", "변경", "유지", "확인", "미확인", "본인", "가족", "배우자", "부모",
             "자녀", "장남", "장녀", "차남", "차녀", "조부", "조모", "이상", "이하", "오전", "오후", "주간",
             "야간", "평일", "주말", "월요일", "화요일", "수요일", "목요일", "금요일", "토요일", "일요일"}


def looks_like_name(text: str) -> bool:
    t = text.strip()
    if t in NOT_NAMES or not VALUE_PATTERNS["name"].match(t):
        return False
    if t.startswith(COMPOUND_SURNAMES):
        return 3 <= len(t) <= 5
    return t[0] in SURNAMES and 2 <= len(t) <= 4


def value_matches(category: str, text: str, kind: str = "str") -> bool:
    """셀 값 하나가 해당 항목의 모양인지."""
    t = text.strip()
    if not t:
        return False
    if category == "name":
        return looks_like_name(t)
    if category == "birth" and kind == "date":
        return True
    if category == "phone" and kind == "num":
        # 숫자로 저장돼 앞의 0이 빠진 휴대폰 번호 (1012345678)
        return bool(re.fullmatch(r"1[016789]\d{7,8}", t)) or bool(VALUE_PATTERNS["phone"].match(t))
    pat = VALUE_PATTERNS.get(category)
    if not pat or not pat.match(t):
        return False
    digits = re.sub(r"\D", "", t)
    if category == "rrn":
        return rrn_date_ok(digits)
    if category == "card":
        return luhn_ok(digits)
    if category == "age":
        return 0 < int(digits) < 130
    if category == "birth" and len(digits) == 6:
        return 1 <= int(digits[2:4]) <= 12 and 1 <= int(digits[4:6]) <= 31
    return True


def header_category(header: str) -> str | None:
    """열 제목으로 항목 추정."""
    h = re.sub(r"\s+", "", str(header or "")).lower()
    if not h:
        return None
    for cat, words in HEADER_KEYWORDS.items():
        for w in words:
            if w in h:
                if cat == "name" and any(x in h for x in NAME_EXCLUDE):
                    break
                if cat == "phone" and w == "hp" and len(h) > 4:
                    continue
                if cat == "rrn" and w == "등록번호" and not any(x in h for x in ("주민", "외국인")):
                    continue
                return cat
    return None


def find_in_text(text: str) -> list[tuple[str, int, int]]:
    """문장 속 개인정보 위치 [(항목, 시작, 끝)]. 겹치면 먼저 찾은 것을 우선."""
    found: list[tuple[str, int, int]] = []
    taken: list[tuple[int, int]] = []
    for cat, pat in TEXT_PATTERNS.items():
        for m in pat.finditer(text):
            g = m.lastindex or 0
            s, e = m.span(g)
            if any(not (e <= a or s >= b) for a, b in taken):
                continue
            digits = re.sub(r"\D", "", m.group(g))
            if cat == "rrn" and not rrn_date_ok(digits):
                continue
            if cat == "card" and not luhn_ok(digits):
                continue
            if cat == "account" and not ACCOUNT_DIGITS[0] <= len(digits) <= ACCOUNT_DIGITS[1]:
                continue
            found.append((cat, s, e))
            taken.append((s, e))
    found.sort(key=lambda x: x[1])
    return found
