import pytest

from xlsxmasker.patterns import find_in_text, header_category, value_matches
from xlsxmasker.rules import mask_in_text, mask_value


@pytest.mark.parametrize("cat,src,expected", [
    ("name", "홍길동", "홍*동"),
    ("name", "김철", "김*"),
    ("name", "남궁민수", "남궁*수"),
    ("name", "John Smith", "J*** S****"),
    ("phone", "010-1234-5678", "010-****-56**"),
    ("phone", "01012345678", "010****56**"),
    ("phone", "02-345-6789", "02-***-67**"),
    ("phone", "031-123-4567", "031-***-45**"),
    ("rrn", "900101-1234567", "900101-1******"),
    ("rrn", "9001011234567", "9001011******"),
    ("address", "서울특별시 강남구 테헤란로 123", "서울특별시 강남구 ***"),
    ("address", "경기도 성남시 분당구 정자로 1", "경기도 성남시 분당구 ***"),
    ("email", "gildong@example.com", "gi*****@example.com"),
    ("email", "ab@x.kr", "a***@x.kr"),
    ("card", "1234-5678-9012-3456", "1234-56**-****-3456"),
    ("account", "123-456789-01", "123-45****-**"),
    ("car", "12가3456", "12가**56"),
    ("car", "서울12다3456", "서울12다**56"),
    ("birth", "1990-01-01", "1990-**-**"),
    ("birth", "900101", "90****"),
    ("age", "34", "30대"),
    ("age", "7세", "0대"),
    ("passport", "M12345678", "M1234****"),
    ("license", "11-12-123456-12", "11-12-******-**"),
])
def test_mask(cat, src, expected):
    assert mask_value(cat, src) == expected


def test_value_patterns():
    assert value_matches("rrn", "900101-1234567")
    assert not value_matches("rrn", "901301-1234567")  # 13월
    assert value_matches("card", "4111-1111-1111-1111")
    assert not value_matches("card", "1234-5678-9012-3456")  # Luhn 불일치
    assert value_matches("phone", "1012345678", "num")
    assert value_matches("name", "남궁민수")
    assert not value_matches("name", "서울")  # 흔한 성씨 아님
    assert value_matches("car", "123가4567")
    assert value_matches("passport", "M123A4567")


def test_headers():
    assert header_category("성 명") == "name"
    assert header_category("업체명") is None
    assert header_category("휴대폰 번호") == "phone"
    assert header_category("주민등록번호") == "rrn"
    assert header_category("사업자등록번호") is None
    assert header_category("E-mail") == "email"


def test_text():
    t = "홍길동(010-1234-5678, 900101-1234567) gildong@example.com"
    cats = [c for c, _, _ in find_in_text(t)]
    assert cats == ["phone", "rrn", "email"]
    out, n = mask_in_text(t)
    assert n == 3
    assert "010-****-56**" in out and "900101-1******" in out and "gi*****@example.com" in out
    assert mask_in_text("주문번호 2024123456789")[1] == 0  # 날짜가 아닌 13자리는 주민번호 아님


def test_account_in_text():
    # 앞에 계좌·은행 낱말이 있을 때만, 번호 부분만 가림
    out, n = mask_in_text("환불 계좌: 신한 177-98-380851 / 국민은행 123456789012로 입금")
    assert n == 2 and "신한 177-98-******" in out and "국민은행 123456******로" in out
    assert [c for c, _, _ in find_in_text("계좌 110-123-456789")] == ["account"]
    # 낱말이 없거나 숫자가 적으면 계좌로 보지 않음
    assert mask_in_text("주문번호 2026-123456-7890")[1] == 0
    assert mask_in_text("입금일 2026-01-05 처리")[1] == 0
    # 카드·전화가 먼저
    assert [c for c, _, _ in find_in_text("하나카드 4074-0775-2684-6333")] == ["card"]
    assert [c for c, _, _ in find_in_text("계좌 연락처 010-1234-5678")] == ["phone"]
