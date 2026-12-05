"""빌드된 실행 파일을 실제로 띄워 보는 점검.

  python packaging/smoke_test.py dist/XlsxMasker(.exe)

1) 명령줄 mask(가명+대응표 암호)와 restore가 동작하는지
2) 웹 서버가 뜨고 화면(index.html)과 업로드 API가 응답하는지
"""
from __future__ import annotations

import json
import socket
import subprocess
import sys
import tempfile
import time
import unicodedata
import urllib.request
import uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tests"))
from samples import make_sample  # noqa: E402

import openpyxl  # noqa: E402


def run(exe, *args):
    r = subprocess.run([str(exe), *map(str, args)], capture_output=True, timeout=120,
                       encoding="utf-8", errors="replace")
    print("$", Path(exe).name, *args, "->", r.returncode)
    print(r.stdout.strip()[-800:], r.stderr.strip()[-800:], sep="\n")
    if r.returncode:
        raise SystemExit(f"실패: {args[0]}")
    return r


def cli_check(exe, tmp: Path):
    src = tmp / (unicodedata.normalize("NFD", "고객명단") + ".xlsx")  # 맥에서 온 이름
    src.write_bytes(make_sample())
    run(exe, "analyze", src)
    run(exe, "mask", src, "--pseudo", "--map-password", "pw")
    out, mp = tmp / "고객명단_가림.xlsx", tmp / "고객명단_가명대응표.xlsx"
    assert out.exists() and mp.exists(), sorted(p.name for p in tmp.iterdir())
    run(exe, "restore", out, mp, "--map-password", "pw")
    wb = openpyxl.load_workbook(tmp / "고객명단_가림_복원.xlsx")
    values = {c.value for ws in wb.worksheets for row in ws.iter_rows() for c in row}
    assert "홍길동" in values, "복원 결과에 원래 이름이 없음"
    print("명령줄 점검 통과")


def free_port():
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def multipart(name: str, data: bytes):
    b = uuid.uuid4().hex
    body = (f"--{b}\r\nContent-Disposition: form-data; name=\"file\"; filename=\"{name}\"\r\n"
            "Content-Type: application/octet-stream\r\n\r\n").encode() + data + f"\r\n--{b}--\r\n".encode()
    return body, f"multipart/form-data; boundary={b}"


def web_check(exe):
    port = free_port()
    proc = subprocess.Popen([str(exe), "web", "--no-browser", "--port", str(port)])
    base = f"http://127.0.0.1:{port}"
    try:
        for _ in range(60):
            try:
                html = urllib.request.urlopen(base + "/", timeout=2).read().decode("utf-8")
                break
            except OSError:
                time.sleep(1)
        else:
            raise SystemExit("웹 서버가 60초 안에 뜨지 않음")
        assert "<html" in html.lower(), html[:200]
        body, ctype = multipart("명단.xlsx", make_sample())
        req = urllib.request.Request(base + "/api/upload", data=body, headers={"Content-Type": ctype})
        j = json.loads(urllib.request.urlopen(req, timeout=30).read())
        assert j["job"] and j["analysis"]["sheets"], j
        print("웹 점검 통과")
    finally:
        proc.terminate()
        proc.wait(timeout=10)


def main():
    # CI(Windows)의 파이프 출력은 cp1252라 한글 경로를 찍으면 깨지므로 UTF-8로 고정
    for stream in (sys.stdout, sys.stderr):
        stream.reconfigure(encoding="utf-8", errors="replace")
    exe = Path(sys.argv[1]).resolve()
    with tempfile.TemporaryDirectory() as t:
        cli_check(exe, Path(t))
    web_check(exe)
    print("모든 점검 통과")


if __name__ == "__main__":
    main()
