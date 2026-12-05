"""테스트용 가짜 개인정보 한글 문서(hwpx) 만들기 (실제 사람 정보 아님).

한글이 저장하는 구조를 따라 표, 머리말·꼬리말, 각주, 메모(MEMO 누름틀), 변경 추적으로 지운 글자,
링크(HYPERLINK 누름틀), 숨은 설명, 문서 정보, 미리보기 글자·그림을 넣는다.
"""
from __future__ import annotations

import io
import struct
import zipfile
import zlib
from xml.sax.saxutils import escape

NS = ('xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app" xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph" '
      'xmlns:hs="http://www.hancom.co.kr/hwpml/2011/section" xmlns:hc="http://www.hancom.co.kr/hwpml/2011/core" '
      'xmlns:hh="http://www.hancom.co.kr/hwpml/2011/head" xmlns:hpf="http://www.hancom.co.kr/schema/2011/hpf" '
      'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:opf="http://www.idpf.org/2007/opf/"')
DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'

_pid = 0


def _p(inner: str) -> str:
    global _pid
    _pid += 1
    return f'<hp:p id="{_pid}" paraPrIDRef="0" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">{inner}</hp:p>'


def run(text: str = "", inner: str = "") -> str:
    t = f"<hp:t>{escape(text)}</hp:t>" if text else ""
    return f'<hp:run charPrIDRef="0">{inner}{t}</hp:run>'


def para(*texts: str) -> str:
    return _p("".join(run(t) for t in texts))


def sublist(*paras: str) -> str:
    return ('<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="TOP" linkListIDRef="0" '
            f'linkListNextIDRef="0" textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{"".join(paras)}</hp:subList>')


def table(rows: list[list[str]]) -> str:
    trs = []
    for r, row in enumerate(rows):
        tcs = []
        for c, text in enumerate(row):
            tcs.append(f'<hp:tc name="" header="0" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="1">'
                       f'{sublist(para(text))}<hp:cellAddr colAddr="{c}" rowAddr="{r}"/>'
                       f'<hp:cellSpan colSpan="1" rowSpan="1"/><hp:cellSz width="5000" height="1000"/>'
                       f'<hp:cellMargin left="510" right="510" top="141" bottom="141"/></hp:tc>')
        trs.append(f"<hp:tr>{''.join(tcs)}</hp:tr>")
    tbl = (f'<hp:tbl id="{len(rows)}0" zOrder="0" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" pageBreak="CELL" '
           f'repeatHeader="1" rowCnt="{len(rows)}" colCnt="{len(rows[0])}" cellSpacing="0" borderFillIDRef="1" noAdjust="0">'
           f'<hp:sz width="20000" widthRelTo="ABSOLUTE" height="3000" heightRelTo="ABSOLUTE" protect="0"/>'
           f'{"".join(trs)}</hp:tbl>')
    return _p(run(inner=tbl))


def png(w=4, h=6, value=0x10) -> bytes:
    raw = (b"\x00" + bytes([value]) * w) * h

    def chunk(t, d):
        return struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 0, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def build(body: list[str], creator="홍길동", prv_text="", track_author="김담당", extra_parts=None) -> bytes:
    global _pid
    first = _p(
        '<hp:run charPrIDRef="0"><hp:secPr id="" textDirection="HORIZONTAL"/>'
        '<hp:ctrl><hp:header id="1" applyPageType="BOTH">' + sublist(para("담당자 홍길동 (내선 1234)")) + '</hp:header></hp:ctrl>'
        '<hp:ctrl><hp:footer id="2" applyPageType="BOTH">' + sublist(para("문의 010-2222-3333")) + '</hp:footer></hp:ctrl>'
        '</hp:run>' + run("개인정보 테스트 문서")
    )
    section = f'{DECL}<hs:sec {NS}>{first}{"".join(body)}</hs:sec>'
    hpf = (f'{DECL}<opf:package {NS} version="" unique-identifier="" id=""><opf:metadata><opf:title>홍길동 상담 기록</opf:title>'
           f'<opf:language>ko</opf:language><opf:meta name="creator" content="text">{escape(creator)}</opf:meta>'
           f'<opf:meta name="lastsaveby" content="text">{escape(creator)}</opf:meta>'
           f'<opf:meta name="description" content="text">연락처 010-1234-5678</opf:meta></opf:metadata>'
           '<opf:manifest><opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>'
           '<opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/></opf:manifest>'
           '<opf:spine><opf:itemref idref="header" linear="yes"/><opf:itemref idref="section0" linear="yes"/></opf:spine></opf:package>')
    header = (f'{DECL}<hh:head {NS} version="1.4" secCnt="1"><hh:refList>'
              f'<hh:trackChangeAuthors itemCnt="1"><hh:trackChangeAuthor name="{escape(track_author)}" mark="1" id="1"/>'
              '</hh:trackChangeAuthors></hh:refList><hh:docOption><hh:linkinfo path="C:\\Users\\hong\\문서" pageInherit="0" '
              'footnoteInherit="0"/></hh:docOption></hh:head>')
    parts = {
        "mimetype": b"application/hwp+zip",
        "version.xml": f'{DECL}<ha:HCFVersion xmlns:ha="http://www.hancom.co.kr/hwpml/2011/version" major="5" minor="1"/>'.encode(),
        "Contents/header.xml": header.encode(),
        "Contents/section0.xml": section.encode(),
        "Preview/PrvText.txt": (prv_text or "개인정보 테스트 문서\r\n성명: 홍길동 / 연락처 010-1234-5678\r\n").encode(),
        "Preview/PrvImage.png": png(),
        "settings.xml": f'{DECL}<ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app"/>'.encode(),
        "META-INF/container.xml": (f'{DECL}<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container">'
                                   '<ocf:rootfiles><ocf:rootfile full-path="Contents/content.hpf" '
                                   'media-type="application/hwpml-package+xml"/></ocf:rootfiles></ocf:container>').encode(),
        "META-INF/manifest.xml": f'{DECL}<odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>'.encode(),
        "Contents/content.hpf": hpf.encode(),
    }
    parts.update(extra_parts or {})
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as zf:
        for name, data in parts.items():
            zf.writestr(name, data, compress_type=zipfile.ZIP_STORED if name == "mimetype" else zipfile.ZIP_DEFLATED)
    _pid = 0
    return out.getvalue()


def memo(text: str, author="이감사") -> str:
    fb = ('<hp:fieldBegin id="77" type="MEMO" name="" editable="1" dirty="0" zorder="1" fieldid="625763685" metaTag="">'
          '<hp:parameters cnt="3" name=""><hp:stringParam name="Command">MEMO/65535/1/0/0/' + escape(author) + '/\\;;</hp:stringParam>'
          f'<hp:stringParam name="Author">{escape(author)}</hp:stringParam><hp:stringParam name="ID">memo1</hp:stringParam>'
          f'</hp:parameters>{sublist(para(text))}</hp:fieldBegin>')
    return (f'<hp:run charPrIDRef="0"><hp:ctrl>{fb}</hp:ctrl></hp:run>' + run("메모 단 글")
            + '<hp:run charPrIDRef="0"><hp:ctrl><hp:fieldEnd beginIDRef="77" fieldid="625763685"/></hp:ctrl></hp:run>')


def hyperlink(text: str, url: str) -> str:
    fb = ('<hp:fieldBegin id="88" type="HYPERLINK" name="" editable="0" dirty="0" zorder="2" fieldid="627272811" metaTag="">'
          f'<hp:parameters cnt="1" name=""><hp:stringParam name="Command">{escape(url)};1;0;0;</hp:stringParam>'
          '</hp:parameters></hp:fieldBegin>')
    return (f'<hp:run charPrIDRef="0"><hp:ctrl>{fb}</hp:ctrl></hp:run>' + run(text)
            + '<hp:run charPrIDRef="0"><hp:ctrl><hp:fieldEnd beginIDRef="88" fieldid="627272811"/></hp:ctrl></hp:run>')


def make_sample() -> bytes:
    body = [
        para("1. 신청인 정보"),
        table([["성명", "홍길동", "생년월일", "1990.01.01"],
               ["주민등록번호", "900101-1234567", "연락처", "010-1234-5678"],
               ["주소", "서울특별시 강남구 테헤란로 123", "이메일", "gildong@example.com"]]),
        para("2. 가족 명단"),
        table([["이름", "관계", "휴대폰"],
               ["김영희", "배우자", "010-9876-5432"],
               ["홍철수", "자녀", "010-5555-0000"]]),
        # 글자 모양이 바뀌어 번호가 두 묶음으로 나뉜 경우
        para("상담 내용: 홍길동 씨가 ", "010-1234-", "5678로 연락 요청함. 보호자 성명: 이순자"),
        _p(run("주소: 부산광역시 해운대구 우동 55  담당: 박담당")),
        _p(run("각주 달린 글") + '<hp:run charPrIDRef="0"><hp:ctrl><hp:footNote number="1">'
           + sublist(para("본인 확인: 주민번호 850505-2345678")) + '</hp:footNote></hp:ctrl></hp:run>'),
        _p(memo("보호자 이순자 010-7777-8888 통화")),
        # 변경 추적으로 지운 글자 (화면에는 안 보여도 파일에 남음)
        _p('<hp:run charPrIDRef="0"><hp:deleteBegin Id="1" TcId="1" paraend="0"/><hp:t>계좌 110-123-456789</hp:t>'
           '<hp:deleteEnd Id="1" TcId="1" paraend="0"/></hp:run>' + run("(삭제됨)")),
        _p(hyperlink("메일 보내기", "mailto:gildong@example.com")),
        _p(run("숨은 설명 있음") + '<hp:run charPrIDRef="0"><hp:ctrl><hp:hiddenComment>'
           + sublist(para("작성자 메모: 홍길동 차량 12가3456")) + '</hp:hiddenComment></hp:ctrl></hp:run>'),
        _p('<hp:run charPrIDRef="0"><hp:t>탭<hp:tab width="4000" leader="0" type="1"/>홍길동 다음 글</hp:t></hp:run>'),
    ]
    return build(body)
