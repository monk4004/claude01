"""한글 문서(hwpx) 찾기·가리기·되돌리기."""
import io
import zipfile

import pytest

from hwpx_samples import build, make_sample, para, run, _p
from xlsxmasker import hwpx
from xlsxmasker.app import create_app
from xlsxmasker.pseudo import load_mapping

BASE = "http://127.0.0.1:5000"


def _items(data, action="mask", pseudo_names=False):
    a = hwpx.analyze(data)
    return [{"category": i["category"], "value": i["value"],
             "action": "pseudo" if pseudo_names and i["category"] == "name" else action} for i in a["items"]]


def _texts(data):
    return [p.text for p in hwpx.Document(hwpx.HwpxPackage(data)).paras]


def test_finds_everywhere():
    a = hwpx.analyze(make_sample())
    found = {(i["category"], i["value"]): i for i in a["items"]}
    # 표 제목 칸 옆, 제목 줄 아래, '성명:' 글, 모양
    for key in [("name", "홍길동"), ("name", "김영희"), ("name", "홍철수"), ("name", "이순자"),
                ("rrn", "900101-1234567"), ("rrn", "850505-2345678"), ("phone", "010-2222-3333"),
                ("address", "서울특별시 강남구 테헤란로 123"), ("address", "부산광역시 해운대구 우동 55"),
                ("email", "gildong@example.com"), ("birth", "1990.01.01"), ("account", "110-123-456789"),
                ("car", "12가3456"), ("phone", "010-7777-8888")]:
        assert key in found, key
    places = set(found[("name", "홍길동")]["places"])
    assert {"머리말", "표 1 · 1행 2열", "숨은 설명"} <= places
    assert found[("phone", "010-2222-3333")]["places"] == ["꼬리말"]
    assert found[("rrn", "850505-2345678")]["places"] == ["각주"]
    assert found[("phone", "010-7777-8888")]["places"] == ["메모"]
    sm = a["summary"]
    assert sm["tables"] == 2 and sm["memos"] == 1 and sm["track_changes"] == 1 and sm["hyperlinks"] == 1
    assert sm["authors"] == ["홍*동"]
    # 표의 제목 낱말 자체는 개인정보로 잡지 않음
    assert ("name", "관계") not in found and ("phone", "휴대폰") not in found
    assert ("name", "정보") not in found  # "1. 신청인 정보"


def test_mask_everything_and_verify():
    data = make_sample()
    r = hwpx.process(data, {"items": _items(data)})
    assert hwpx.verify(r.output, r.originals)["count"] == 0
    z = zipfile.ZipFile(io.BytesIO(r.output))
    # mimetype은 맨 앞, 압축하지 않음 (한글이 파일을 알아보는 조건)
    assert z.infolist()[0].filename == "mimetype" and z.infolist()[0].compress_type == zipfile.ZIP_STORED
    sec = z.read("Contents/section0.xml").decode()
    for v in ("홍길동", "010-1234-5678", "900101-1234567", "이순자", "12가3456", "110-123-456789"):
        assert v not in sec, v
    # 글자 모양이 나뉜 번호도 가려지고, 묶음(서식)은 그대로
    assert "<hp:t>010-****-56**</hp:t>" in sec
    assert '<hp:tab width="4000"' in sec  # 탭 같은 요소도 그대로
    # 메모는 삭제(필드 시작·끝 모두)
    assert 'type="MEMO"' not in sec and 'beginIDRef="77"' not in sec and "이감사" not in sec
    # 문서 정보·미리보기·변경 추적 작성자·연결 경로
    hpf = z.read("Contents/content.hpf").decode()
    assert "홍길동" not in hpf and "010-1234-5678" not in hpf
    prv = z.read("Preview/PrvText.txt").decode()
    assert "홍길동" not in prv and "010-****-56**" in prv
    assert z.read("Preview/PrvImage.png") != make_sample()[:0] and z.read("Preview/PrvImage.png").startswith(b"\x89PNG")
    head = z.read("Contents/header.xml").decode()
    assert "김담당" not in head and "작성자1" in head and "hong" not in head
    # 링크 주소
    assert "mailto:gi*****@example.com" in sec


def test_memo_keep_mode_and_options_off():
    data = make_sample()
    r = hwpx.process(data, {"items": _items(data), "options": {"memos": "mask", "doc_props": False, "preview": False,
                                                               "track_authors": False}})
    z = zipfile.ZipFile(io.BytesIO(r.output))
    sec = z.read("Contents/section0.xml").decode()
    assert 'type="MEMO"' in sec and "010-****-88**" in sec and "이감사" not in sec
    assert "홍길동" in z.read("Contents/content.hpf").decode()
    assert "김담당" in z.read("Contents/header.xml").decode()
    assert z.read("Preview/PrvImage.png") == zipfile.ZipFile(io.BytesIO(data)).read("Preview/PrvImage.png")


def test_pseudo_restore_roundtrip():
    data = make_sample()
    r = hwpx.process(data, {"items": _items(data, pseudo_names=True), "options": {"memos": "mask"}})
    texts = _texts(r.output)
    assert any("성명001 씨가 010-****-56**로" in t for t in texts)
    mapping = load_mapping(r.pseudo.to_xlsx("암호"), "암호")
    assert mapping["성명001"][0] == "홍길동" and len(mapping.doc_masks) > 5
    out, n, _ = hwpx.restore(r.output, mapping)
    assert n > 10
    assert _texts(out) == _texts(data)


def test_restore_after_llm_edit():
    """LLM이 문장을 고치고 문단 순서를 바꿔도 가명은 되돌림."""
    body = [para("담당자 홍길동 연락처 010-1234-5678"), para("성명: 김영희"), para("참고: 홍길동 재방문")]
    data = build(body)
    r = hwpx.process(data, {"items": _items(data, pseudo_names=True)})
    pkg = hwpx.HwpxPackage(r.output)
    sec = pkg.parts["Contents/section0.xml"].decode()
    assert "참고: 성명001 재방문" in sec
    sec = sec.replace("참고: 성명001 재방문", "요약: 성명002님과 성명001님 모두 재방문 예정")
    pkg.parts["Contents/section0.xml"] = sec.encode()
    edited = pkg.save()
    out, _, _ = hwpx.restore(edited, load_mapping(r.pseudo.to_xlsx("pw"), "pw"))
    texts = _texts(out)
    assert any("김영희님과 홍길동님 모두 재방문" in t for t in texts)
    assert any("010-1234-5678" in t for t in texts)


def test_ambiguous_masks_restore_in_order():
    body = [para("성명: 홍길동"), para("성명: 홍기동"), para("홍길동, 홍기동 순서")]
    data = build(body)
    items = [{"category": "name", "value": v, "action": "mask"} for v in ("홍길동", "홍기동")]
    r = hwpx.process(data, {"items": items})
    assert any("홍*동, 홍*동 순서" in t for t in _texts(r.output))
    out, _, _ = hwpx.restore(r.output, load_mapping(r.pseudo.to_xlsx("pw"), "pw"))
    assert _texts(out) == _texts(data)


def test_clear_and_find_term():
    data = build([para("담당: 박담당 / 사번 A1234")])
    item = hwpx.find_term(data, "A1234", "generic")
    assert item and item["count"] == 1
    assert hwpx.find_term(data, "없는말", "generic") is None
    r = hwpx.process(data, {"items": [{"category": "generic", "value": "A1234", "action": "clear"},
                                      {"category": "name", "value": "박담당", "action": "mask"}]})
    assert any(t == "담당: 박*당 / 사번 " for t in _texts(r.output))


def test_short_name_not_inside_word():
    # 이름 뒤에는 조사(씨·님·은·가)가 붙으므로 뒤는 열어 두고, 앞에 한글이 붙은 경우(고이수)만 뺌
    data = build([para("이수 씨와 고이수 씨"), para("성명: 이수")])
    item = hwpx.find_term(data, "이수", "name")
    assert item["count"] == 2


def test_lineseg_removed_on_change():
    body = [_p(run("연락처 010-1234-5678") + '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0"/></hp:linesegarray>'),
            _p(run("바뀌지 않는 문장") + '<hp:linesegarray><hp:lineseg textpos="0" vertpos="100"/></hp:linesegarray>')]
    data = build(body)
    r = hwpx.process(data, {"items": _items(data)})
    sec = zipfile.ZipFile(io.BytesIO(r.output)).read("Contents/section0.xml").decode()
    assert sec.count("linesegarray") == 2  # 바뀐 문단 것만 지움 (여는·닫는 태그 2개 = 1개 남음)


def test_hwp_binary_rejected():
    with pytest.raises(hwpx.HwpBinary):
        hwpx.HwpxPackage(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100)


@pytest.fixture()
def client():
    app = create_app()
    app.config["TESTING"] = True
    return app.test_client()


def _upload(client, data, name):
    return client.post("/api/upload", data={"file": (io.BytesIO(data), name)}, content_type="multipart/form-data",
                       base_url=BASE)


def test_web_flow(client):
    assert "hwp" in _upload(client, b"\xd0\xcf\x11\xe0junk", "옛문서.hwp").get_json()["error"].lower()
    r = _upload(client, make_sample(), "상담기록.hwpx")
    j = r.get_json()
    assert r.status_code == 200 and j["doc"] == "hwpx"
    jid = j["job"]
    items = [{"category": i["category"], "value": i["value"], "action": "pseudo" if i["category"] == "name" else "mask"}
             for i in j["analysis"]["items"]]
    f = client.post(f"/api/job/{jid}/find", json={"value": "박담당", "category": "name"}, base_url=BASE)
    assert f.status_code == 200 and f.get_json()["item"]["masked"] == "박*당"
    items.append({"category": "name", "value": "박담당", "action": "mask"})
    pv = client.post(f"/api/job/{jid}/preview", json={"config": {"items": items}}, base_url=BASE).get_json()
    first = pv["paras"][0]
    assert first["where"] == "머리말" and "성명001" in first["after"]
    s, e = first["after_spans"][0]
    assert first["after"][s:e] == "성명001"
    assert client.post(f"/api/job/{jid}/process", json={"config": {"items": items}}, base_url=BASE).status_code == 400
    p = client.post(f"/api/job/{jid}/process", json={"config": {"items": items}, "map_password": "pw"},
                    base_url=BASE).get_json()
    assert p["verify"]["count"] == 0 and p["has_mapping"]
    res = client.get(f"/api/job/{jid}/download/result", base_url=BASE)
    assert "%EC%83%81%EB%8B%B4%EA%B8%B0%EB%A1%9D_%EA%B0%80%EB%A6%BC.hwpx" in res.headers["Content-Disposition"]
    mp = client.get(f"/api/job/{jid}/download/mapping", base_url=BASE)
    rr = client.post("/api/restore", data={"file": (io.BytesIO(res.data), "상담기록_가림.hwpx"),
                                           "mapping": (io.BytesIO(mp.data), "상담기록_대응표.xlsx"),
                                           "map_password": "pw"}, content_type="multipart/form-data", base_url=BASE)
    assert rr.status_code == 200 and int(rr.headers["X-Restored-Cells"]) > 10
    assert ".hwpx" in rr.headers["Content-Disposition"]
    assert _texts(rr.data)[1] == "담당자 홍길동 (내선 1234)"


def test_account_in_sentence_is_masked():
    data = build([para("환불 계좌: 신한 177-98-380851 입니다")])
    found = {(i["category"], i["value"]) for i in hwpx.analyze(data)["items"]}
    assert ("account", "177-98-380851") in found
    r = hwpx.process(data, {"items": _items(data)})
    assert "177-98-380851" not in zipfile.ZipFile(io.BytesIO(r.output)).read("Contents/section0.xml").decode()
    assert hwpx.verify(r.output, r.originals)["count"] == 0


def test_restore_outside_body():
    """문서 제목·설명, 링크 주소, 미리보기 글자도 원래대로 (지은이·메모처럼 지운 것은 제외)."""
    data = make_sample()
    r = hwpx.process(data, {"items": _items(data, pseudo_names=True), "options": {"memos": "mask"}})
    mapping = load_mapping(r.pseudo.to_xlsx("pw"), "pw")
    out, _, _ = hwpx.restore(r.output, mapping)
    a, b, m = (zipfile.ZipFile(io.BytesIO(x)) for x in (data, out, r.output))
    assert "mailto:gildong@example.com" not in m.read("Contents/section0.xml").decode()
    assert "mailto:gildong@example.com" in b.read("Contents/section0.xml").decode()
    for part in ("Preview/PrvText.txt",):
        assert m.read(part) != a.read(part) and b.read(part) == a.read(part)
    hpf = b.read("Contents/content.hpf").decode()
    assert "홍길동 상담 기록" in hpf and "연락처 010-1234-5678" in hpf
    # 본문 밖 기록은 화면의 '마스킹' 개수와 본문 순서 맞추기에 섞이지 않음
    assert any(d.action == hwpx.PART_ACTION for d in mapping.doc_masks)
    assert _texts(out) == _texts(data)
