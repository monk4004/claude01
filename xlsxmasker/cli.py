"""명령줄 사용법.

  python -m xlsxmasker                         웹 화면 실행
  python -m xlsxmasker analyze 명단.xlsx         열마다 추천 보기
  python -m xlsxmasker mask 명단.xlsx [--pseudo] [--map-password 암호] [--password 원본암호]
  python -m xlsxmasker restore 결과.xlsx 대응표.xlsx --map-password 암호

한글 문서(.hwpx)도 같은 명령으로 쓸 수 있습니다. (.hwp는 한글에서 hwpx로 저장한 뒤 사용)
"""
from __future__ import annotations

import argparse
import getpass
import json
import sys
from pathlib import Path

from . import hwpx
from .detect import analyze
from .engine import process
from .names import out_path
from .patterns import CATEGORIES
from .pseudo import load_mapping, restore
from .verify import verify
from .xlsx_io import Package, Workbook, decrypt_if_needed, workbook_ext


def _auto_config(data: bytes, password: str | None, pseudo: bool) -> tuple[dict, dict]:
    report = analyze(Workbook(Package(data, password)))
    cols = {}
    for s in report["sheets"]:
        for c in s["columns"]:
            if c["action"] == "keep":
                continue
            action = c["action"]
            if pseudo and action == "mask" and c["confidence"] == "high":
                action = "pseudo"
            cols[c["key"]] = {"action": action, "category": c["category"]}
    return {"columns": cols}, report


def out_name(src: Path, suffix: str, ext: str = ".xlsx") -> Path:
    return out_path(src, suffix, ext)


def _is_hwpx_path(path: str) -> bool:
    low = path.lower()
    if low.endswith(".hwp"):
        raise hwpx.NotHwpx(hwpx.HWP_GUIDE)
    return low.endswith(".hwpx")


def _hwpx_auto_config(data: bytes, pseudo: bool) -> tuple[dict, dict]:
    report = hwpx.analyze(data)
    items = [{"category": it["category"], "value": it["value"],
              "action": "pseudo" if pseudo and it["category"] == "name" else "mask"} for it in report["items"]]
    return {"items": items}, report


def cmd_analyze_hwpx(a) -> int:
    report = hwpx.analyze(Path(a.file).read_bytes())
    if a.json:
        print(json.dumps(report, ensure_ascii=False, indent=1))
        return 0
    for it in report["items"]:
        where = ", ".join(it["places"][:3]) + (" 외" if len(it["places"]) > 3 else "")
        print(f"  {CATEGORIES.get(it['category'], '기타'):<6} {it['value']:<24} → {it['masked']:<24} {it['count']}곳 ({where})")
    return 0


def cmd_mask_hwpx(a) -> int:
    src = Path(a.file)
    data = src.read_bytes()
    config, _ = _hwpx_auto_config(data, a.pseudo)
    if a.config:
        config = json.loads(Path(a.config).read_text(encoding="utf-8"))
    result = hwpx.process(data, config)
    out = Path(a.out) if a.out else out_name(src, "가림", ".hwpx")
    out.write_bytes(result.output)
    print(f"저장: {out}  (바꾼 글자 {result.stats['texts']}곳)")
    if result.pseudo.has_any:
        pw = a.map_password
        if not pw and sys.stdin.isatty():
            pw = getpass.getpass("되돌리기용 대응표 암호 (그냥 Enter면 대응표를 만들지 않음): ")
        if pw:
            map_path = out_name(src, "대응표")
            map_path.write_bytes(result.pseudo.to_xlsx(pw))
            print(f"대응표: {map_path}  (암호를 잃어버리면 되돌릴 수 없습니다)")
    v = hwpx.verify(result.output, result.originals)
    if v["findings"]:
        print(f"⚠ 남은 개인정보 의심 {v['count']}건:")
        for f in v["findings"][:30]:
            print(f"   {f['where']} {f['label']} {f['preview']}")
        return 2
    print("재검사: 남은 개인정보 없음")
    return 0


def cmd_analyze(a) -> int:
    if _is_hwpx_path(a.file):
        return cmd_analyze_hwpx(a)
    data = Path(a.file).read_bytes()
    report = analyze(Workbook(Package(data, a.password)))
    if a.json:
        print(json.dumps(report, ensure_ascii=False, indent=1))
        return 0
    for s in report["sheets"]:
        hidden = " (숨김)" if s["state"] != "visible" else ""
        print(f"[{s['name']}{hidden}] 제목 행: {s['header_row'] or '없음'}")
        for c in s["columns"]:
            if c["category"] is None:
                continue
            label = CATEGORIES.get(c["category"], "문장 속 개인정보")
            ex = f"  예) {c['samples'][0][1]}" if c["samples"] else ""
            print(f"  {c['col']:>3} {c['header'] or '(제목 없음)':<12} → {label} [{c['confidence']}] {c['reason']}{ex}")
    return 0


def cmd_mask(a) -> int:
    if _is_hwpx_path(a.file):
        return cmd_mask_hwpx(a)
    src = Path(a.file)
    data = src.read_bytes()
    config, _ = _auto_config(data, a.password, a.pseudo)
    if a.config:
        config = json.loads(Path(a.config).read_text(encoding="utf-8"))
    result = process(data, config, a.password)
    ext = workbook_ext(decrypt_if_needed(data, a.password)[0])
    out = Path(a.out) if a.out else out_name(src, "가림", ext)
    out.write_bytes(result.output)
    print(f"저장: {out}  (바꾼 셀 {result.stats['cells']}개)")
    if result.pseudo.has_any:
        pw = a.map_password
        if not pw and sys.stdin.isatty():
            pw = getpass.getpass("되돌리기용 대응표 암호 (그냥 Enter면 대응표를 만들지 않음): ")
        if pw:
            map_path = out_name(src, "대응표")
            map_path.write_bytes(result.pseudo.to_xlsx(pw))
            print(f"대응표: {map_path}  (가명 {len(result.pseudo.entries)}개, 마스킹 {len(result.pseudo.masks)}칸."
                  " 암호를 잃어버리면 되돌릴 수 없습니다)")
        else:
            print("대응표를 만들지 않았습니다. 나중에 되돌리려면 --map-password를 주세요.")
    v = verify(result.output, result.originals)
    if v["findings"]:
        print(f"⚠ 남은 개인정보 의심 {v['count']}건:")
        for f in v["findings"][:30]:
            print(f"   {f['where']} {f['ref']} {f['label']} {f['preview']}")
        return 2
    print("재검사: 남은 개인정보 없음")
    return 0


def cmd_restore(a) -> int:
    pw = a.map_password or getpass.getpass("대응표 암호: ")
    mapping = load_mapping(Path(a.mapping).read_bytes(), pw)
    src = Path(a.file)
    if _is_hwpx_path(a.file):
        data, n, skipped = hwpx.restore(src.read_bytes(), mapping)
        out = Path(a.out) if a.out else out_name(src, "복원", ".hwpx")
        out.write_bytes(data)
        print(f"저장: {out}  (되돌린 곳 {n}개)")
        if skipped:
            print(f"⚠ 같은 모양으로 가려져 누구 것인지 알 수 없는 값 {skipped}곳은 그대로 두었습니다. "
                  "LLM에 넘길 파일은 마스킹 대신 가명을 쓰세요.")
        return 0
    data, n = restore(Path(a.file).read_bytes(), a.password, mapping, filename=src.name)
    out = Path(a.out) if a.out else out_name(src, "복원", workbook_ext(data))
    out.write_bytes(data)
    print(f"저장: {out}  (되돌린 셀 {n}개)")
    return 0


def main(argv=None) -> int:
    p = argparse.ArgumentParser(prog="xlsxmasker", description="엑셀·한글(hwpx) 개인정보 가리기")
    sub = p.add_subparsers(dest="cmd")
    s = sub.add_parser("analyze", help="열마다 개인정보 추천 보기")
    s.add_argument("file")
    s.add_argument("--password")
    s.add_argument("--json", action="store_true")
    s = sub.add_parser("mask", help="자동 추천대로 가리기")
    s.add_argument("file")
    s.add_argument("--password", help="원본 파일 열기 암호")
    s.add_argument("--pseudo", action="store_true", help="확신 높은 열은 가명처리")
    s.add_argument("--map-password", help="대응표 암호")
    s.add_argument("--config", help="열별 설정 JSON")
    s.add_argument("--out")
    s = sub.add_parser("restore", help="가명을 원래 값으로 되돌리기")
    s.add_argument("file")
    s.add_argument("mapping")
    s.add_argument("--map-password")
    s.add_argument("--password")
    s.add_argument("--out")
    s = sub.add_parser("web", help="웹 화면 실행")
    s.add_argument("--port", type=int, default=0)
    s.add_argument("--no-browser", action="store_true")
    a = p.parse_args(argv)
    try:
        if a.cmd == "analyze":
            return cmd_analyze(a)
        if a.cmd == "mask":
            return cmd_mask(a)
        if a.cmd == "restore":
            return cmd_restore(a)
    except Exception as e:  # 사용자에게는 짧은 메시지
        print(f"오류: {e}", file=sys.stderr)
        return 1
    from .app import run

    run(port=getattr(a, "port", 0), open_browser=not getattr(a, "no_browser", False))
    return 0
