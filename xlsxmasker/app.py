"""로컬 웹 화면 (127.0.0.1에서만 열림)."""
from __future__ import annotations

import io
import os
import socket
import sys
import threading
import time
import uuid
import webbrowser
from pathlib import Path
from urllib.parse import quote

from flask import Flask, abort, jsonify, request, send_file

from . import batch, hwpx
from .detect import analyze, find_header_row
from .engine import DEFAULT_OPTIONS, process
from .names import nfc, out_filename, safe_stem
from .patterns import CATEGORIES
from .pseudo import load_mapping, restore
from .verify import verify
from .xlsx_io import (XLSM_MIME, XLSX_MIME, NotXlsx, Package, PasswordRequired, Workbook, col_letter,
                      decrypt_if_needed, encrypt_xlsx, workbook_ext)

MAX_FILE = 50 * 1024 * 1024
MAX_UPLOAD = 300 * 1024 * 1024  # 여러 파일을 한꺼번에 올릴 때 합계
PREVIEW_ROWS = 15


def _static_dir() -> Path:
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    p = base / "static"
    return p if p.exists() else base / "xlsxmasker" / "static"


class Jobs:
    def __init__(self):
        self.items: dict[str, dict] = {}
        self.lock = threading.Lock()

    def add(self, job: dict) -> str:
        jid = uuid.uuid4().hex
        with self.lock:
            # 오래된 작업 정리 (메모리에만 있으므로 최근 10개만 유지)
            while len(self.items) >= 10:
                self.items.pop(next(iter(self.items)))
            self.items[jid] = job
        return jid

    def get(self, jid: str) -> dict:
        job = self.items.get(jid)
        if job is None:
            abort(404)
        return job


def create_app(lifecycle: "Lifecycle | None" = None) -> Flask:
    app = Flask(__name__, static_folder=None)
    app.config["MAX_CONTENT_LENGTH"] = MAX_UPLOAD
    jobs = Jobs()
    app.jobs = jobs

    @app.before_request
    def only_local():
        # 다른 사이트가 이 PC의 서버에 접근하지 못하게 (DNS rebinding 방지)
        host = (request.host or "").split(":")[0]
        if host not in ("127.0.0.1", "localhost"):
            abort(403)
        if request.method == "POST":
            origin = request.headers.get("Origin")
            if origin and origin.split("://", 1)[-1].split(":")[0] not in ("127.0.0.1", "localhost"):
                abort(403)

    @app.errorhandler(PasswordRequired)
    def _pw(e):
        return jsonify(error=str(e), need_password=True), 401

    @app.errorhandler(NotXlsx)
    def _notxlsx(e):
        return jsonify(error=str(e)), 400

    @app.errorhandler(hwpx.NotHwpx)
    def _nothwpx(e):
        return jsonify(error=str(e)), 400

    @app.errorhandler(413)
    def _too_big(e):
        return jsonify(error="파일이 너무 큽니다 (파일 하나 50MB, 한꺼번에 올릴 때 합계 300MB까지)."), 413

    @app.get("/")
    def index():
        html = (_static_dir() / "index.html").read_text(encoding="utf-8")
        return html, 200, {"Content-Type": "text/html; charset=utf-8", "Cache-Control": "no-store"}

    @app.get("/api/meta")
    def meta():
        return jsonify(categories=CATEGORIES, category_order=list(CATEGORIES), options=DEFAULT_OPTIONS,
                       hwpx_options=hwpx.DEFAULT_HWPX_OPTIONS)

    @app.post("/api/heartbeat")
    def heartbeat():
        if lifecycle:
            lifecycle.beat(request.args.get("tab", "-"))
        return jsonify(ok=True)

    @app.post("/api/bye")
    def bye():
        if lifecycle:
            lifecycle.bye(request.args.get("tab", "-"))
        return "", 204

    if lifecycle:
        @app.before_request
        def _busy_start():
            with lifecycle.lock:
                lifecycle.busy += 1

        @app.teardown_request
        def _busy_end(_exc):
            with lifecycle.lock:
                lifecycle.busy -= 1

    @app.post("/api/upload")
    def upload():
        files = [x for x in request.files.getlist("file") if x and x.filename]
        if not files:
            return jsonify(error="파일을 선택하세요."), 400
        for x in files:
            x.stream.seek(0, 2)
            size = x.stream.tell()
            x.stream.seek(0)
            if size > MAX_FILE:
                return jsonify(error=f"{nfc(x.filename)}: 파일이 너무 큽니다 (최대 50MB)."), 413
        if len(files) > 1:
            return _upload_batch(files)
        f = files[0]
        lower = f.filename.lower()
        if lower.endswith(".hwp"):
            return jsonify(error=hwpx.HWP_GUIDE, doc="hwp"), 400
        if lower.endswith(".hwpx"):
            data = f.read()
            if not hwpx.is_hwpx(data):
                raise hwpx.NotHwpx(hwpx.HWP_GUIDE if hwpx.is_hwp_binary(data) else
                                   "한글 문서(hwpx)가 아니거나 손상된 파일입니다.")
            report = hwpx.analyze(data)
            name = nfc(f.filename)
            jid = jobs.add({"name": name, "data": data, "doc": "hwpx", "encrypted": False, "result": None})
            return jsonify(job=jid, filename=name, doc="hwpx", encrypted=False, analysis=report)
        if not lower.endswith((".xlsx", ".xlsm")):
            return jsonify(error="엑셀(xlsx·xlsm)과 한글(hwpx) 파일만 지원합니다. "
                                 "(xls·csv는 엑셀에서 xlsx로 저장한 뒤 사용하세요)"), 400
        raw = f.read()
        data, encrypted = decrypt_if_needed(raw, request.form.get("password") or None)
        wb = Workbook(Package(data))
        report = analyze(wb)
        name = nfc(f.filename)
        jid = jobs.add({"name": name, "data": data, "encrypted": encrypted, "result": None})
        return jsonify(job=jid, filename=name, doc="xlsx", encrypted=encrypted, analysis=report)

    def _upload_batch(files):
        """같은 형식의 엑셀 여러 개: 첫 파일로 검사·설정하고 나머지에 같은 설정을 적용."""
        if len(files) > batch.MAX_FILES:
            return jsonify(error=f"한 번에 {batch.MAX_FILES}개까지 올릴 수 있습니다."), 400
        bad = [x.filename for x in files if not x.filename.lower().endswith((".xlsx", ".xlsm"))]
        if bad:
            return jsonify(error="여러 파일 한꺼번에 가리기는 엑셀(xlsx·xlsm) 파일만 됩니다. "
                                 f"빼야 할 파일: {', '.join(nfc(b) for b in bad[:5])}"), 400
        password = request.form.get("password") or None
        loaded, encrypted = [], False
        for x in files:
            try:
                data, enc = decrypt_if_needed(x.read(), password)
            except PasswordRequired as e:
                return jsonify(error=f"{nfc(x.filename)}: {e}", need_password=True), 401
            encrypted = encrypted or enc
            loaded.append((nfc(x.filename), data))
        report = analyze(Workbook(Package(loaded[0][1])))
        checks = batch.check_files(loaded[0][1], loaded[1:])
        jid = jobs.add({"name": loaded[0][0], "data": loaded[0][1], "batch": loaded[1:], "encrypted": encrypted,
                        "result": None})
        return jsonify(job=jid, filename=loaded[0][0], doc="xlsx", encrypted=encrypted, analysis=report,
                       batch=checks)

    @app.post("/api/job/<jid>/find")
    def find_term(jid):
        """한글 문서: 사용자가 직접 넣은 낱말이 문서 어디에 나오는지."""
        job = jobs.get(jid)
        body = request.get_json(force=True) or {}
        value = str(body.get("value") or "").strip()
        if len(value) < 2:
            return jsonify(error="두 글자 이상 입력하세요."), 400
        item = hwpx.find_term(job["data"], value, body.get("category") or "generic")
        if item is None:
            return jsonify(error=f"문서에서 ‘{value}’을(를) 찾지 못했습니다."), 404
        return jsonify(item=item)

    @app.post("/api/job/<jid>/analyze")
    def reanalyze(jid):
        job = jobs.get(jid)
        body = request.get_json(force=True) or {}
        return jsonify(analysis=analyze(Workbook(Package(job["data"])), body.get("header_rows")))

    @app.post("/api/job/<jid>/preview")
    def preview(jid):
        job = jobs.get(jid)
        config = (request.get_json(force=True) or {}).get("config") or {}
        if job.get("doc") == "hwpx":
            result = hwpx.process(job["data"], config, preview_limit=60)
            return jsonify(paras=result.preview, stats=result.stats)
        result = process(job["data"], config)
        return jsonify(sheets=_side_by_side(job["data"], result.output, config), stats=result.stats)

    @app.post("/api/job/<jid>/process")
    def run_process(jid):
        job = jobs.get(jid)
        body = request.get_json(force=True) or {}
        config = body.get("config") or {}
        if job.get("doc") == "hwpx":
            result = hwpx.process(job["data"], config)
            if result.pseudo.has_any and not body.get("map_password"):
                return jsonify(error="되돌리기용 대응표에 걸 암호를 입력하세요."), 400
            report = hwpx.verify(result.output, result.originals)
            mapping = result.pseudo.to_xlsx(body["map_password"]) if result.pseudo.has_any else None
            job["result"] = {"output": result.output, "mapping": mapping}
            return jsonify(stats=result.stats, verify=report, has_mapping=mapping is not None,
                           pseudonyms=len(result.pseudo.entries), masked=sum(m.action != hwpx.PART_ACTION for m in result.pseudo.doc_masks))
        if job.get("batch"):
            br = batch.process_batch([(job["name"], job["data"]), *job["batch"]], config)
            if br.pseudo.has_any and not body.get("map_password"):
                return jsonify(error="되돌리기용 대응표에 걸 암호를 입력하세요."), 400
            if body.get("result_password"):
                for fr in br.files:
                    if fr.output:
                        fr.output = encrypt_xlsx(fr.output, body["result_password"])
            mapping = br.pseudo.to_xlsx(body["map_password"]) if br.pseudo.has_any else None
            job["result"] = {"zip": br.zip_bytes(), "mapping": mapping}
            files = br.summary()
            left = sum(f["left"] for f in files)
            return jsonify(batch=files, stats={"cells": sum(f["cells"] for f in files)},
                           verify={"count": left, "findings": [], "truncated": False},
                           has_mapping=mapping is not None, pseudonyms=len(br.pseudo.entries),
                           masked=len(br.pseudo.masks))
        result = process(job["data"], config)
        if result.pseudo.has_any and not body.get("map_password"):
            return jsonify(error="되돌리기용 대응표에 걸 암호를 입력하세요."), 400
        report = verify(result.output, result.originals)
        output = result.output
        if body.get("result_password"):
            output = encrypt_xlsx(output, body["result_password"])
        mapping = result.pseudo.to_xlsx(body["map_password"]) if result.pseudo.has_any else None
        job["result"] = {"output": output, "mapping": mapping}
        return jsonify(stats=result.stats, verify=report, has_mapping=mapping is not None,
                       pseudonyms=len(result.pseudo.entries), masked=len(result.pseudo.masks))

    @app.get("/api/job/<jid>/download/<kind>")
    def download(jid, kind):
        job = jobs.get(jid)
        res = job.get("result") or {}
        if kind == "result" and res.get("zip"):
            n = len(job["batch"])
            return _send(res["zip"], f"{safe_stem(job['name'])}_외{n}개_가림.zip")
        if kind == "result" and res.get("output"):
            ext = ".hwpx" if job.get("doc") == "hwpx" else workbook_ext(job["data"])
            return _send(res["output"], out_filename(job["name"], "가림", ext))
        if kind == "mapping" and res.get("mapping"):
            return _send(res["mapping"], out_filename(job["name"], "대응표"))
        abort(404)

    @app.post("/api/job/<jid>/close")
    def close_job(jid):
        jobs.items.pop(jid, None)
        return jsonify(ok=True)

    @app.post("/api/restore")
    def api_restore():
        f = request.files.get("file")
        m = request.files.get("mapping")
        if not f or not m:
            return jsonify(error="가린 파일과 대응표를 모두 선택하세요."), 400
        try:
            mapping = load_mapping(m.read(), request.form.get("map_password") or None)
        except PasswordRequired as e:
            return jsonify(error=f"대응표: {e}", need_password=True), 401
        except ValueError as e:
            return jsonify(error=str(e)), 400
        raw = f.read()
        if f.filename.lower().endswith(".hwp"):
            return jsonify(error=hwpx.HWP_GUIDE), 400
        if hwpx.is_hwpx(raw):
            data, n, skipped = hwpx.restore(raw, mapping)
            resp = _send(data, out_filename(f.filename, "복원", ".hwpx"))
            resp.headers["X-Restored-Cells"] = str(n)
            resp.headers["X-Restore-Skipped"] = str(skipped)
            return resp
        data, n = restore(raw, request.form.get("password") or None, mapping, filename=nfc(f.filename))
        resp = _send(data, out_filename(f.filename, "복원", workbook_ext(data)))
        resp.headers["X-Restored-Cells"] = str(n)
        return resp

    return app


def _send(data: bytes, filename: str):
    lower = filename.lower()
    mime = (XLSM_MIME if lower.endswith(".xlsm") else hwpx.HWPX_DOWNLOAD_MIME if lower.endswith(".hwpx")
            else "application/zip" if lower.endswith(".zip") else XLSX_MIME)
    resp = send_file(io.BytesIO(data), mimetype=mime, as_attachment=True, download_name=filename)
    resp.headers["Content-Disposition"] = f"attachment; filename*=UTF-8''{quote(filename)}"
    return resp


def _side_by_side(before: bytes, after: bytes, config: dict) -> list[dict]:
    """설정한 열만 원본/결과를 앞쪽 몇 행 나란히."""
    wb_b, wb_a = Workbook(Package(before)), Workbook(Package(after))
    header_override = {str(k): int(v) for k, v in (config.get("header_rows") or {}).items()}
    keys = {k for k, v in (config.get("columns") or {}).items() if v.get("action", "keep") != "keep"}
    out = []
    for sb, sa in zip(wb_b.sheets, wb_a.sheets):
        cols = sorted({k.split(":")[1] for k in keys if k.split(":")[0] == str(sb.index)},
                      key=lambda c: (len(c), c))
        if not cols:
            continue
        hr = header_override.get(str(sb.index), find_header_row(sb))
        after_map = {c.ref: c.text for c in sa.cells}
        grid: dict[int, dict[str, tuple[str, str]]] = {}
        headers = {}
        for c in sb.cells:
            letter = col_letter(c.col)
            if letter not in cols:
                continue
            if c.row == hr:
                headers[letter] = c.text
            elif hr < c.row <= hr + PREVIEW_ROWS:
                grid.setdefault(c.row, {})[letter] = (c.text, after_map.get(c.ref, ""))
        out.append({
            "index": sb.index, "name": sb.name, "cols": cols, "headers": [headers.get(c, "") for c in cols],
            "rows": [{"row": r, "cells": [grid[r].get(c, ("", "")) for c in cols]} for r in sorted(grid)],
        })
    return out


class Lifecycle:
    """브라우저 탭이 모두 닫히면 프로그램 종료.

    - 탭은 열려 있는 동안 신호(beat)를 보내고, 닫힐 때 작별 신호(bye)를 보낸다.
    - 작별 신호 뒤 grace초 안에 다른 탭(새로 고침 포함)의 신호가 없으면 종료.
    - 숨겨진 탭은 브라우저가 타이머를 1분에 한 번 정도로 늦추므로, 작별 신호 없이
      조용해진 경우는 silence초(기본 5분)를 기다린다.
    - PC가 절전 모드에서 깨어난 직후에는 기다린 시간을 새로 센다.
    """

    def __init__(self, silence: float = 300.0, grace: float = 5.0, clock=time.monotonic):
        self.silence = silence
        self.grace = grace
        self.clock = clock
        self.tabs: dict[str, float] = {}
        self.bye_at: float | None = None
        self.busy = 0
        self.lock = threading.Lock()

    def beat(self, tab: str = "-"):
        with self.lock:
            self.tabs[tab] = self.clock()
            self.bye_at = None

    def bye(self, tab: str = "-"):
        with self.lock:
            self.tabs.pop(tab, None)
            if not self.tabs:
                self.bye_at = self.clock()

    def resume(self):
        """절전 등으로 시간이 건너뛰었을 때: 열린 탭을 방금 신호 보낸 것으로 본다."""
        with self.lock:
            now = self.clock()
            self.tabs = {t: now for t in self.tabs}

    def should_exit(self) -> bool:
        with self.lock:
            if self.busy:
                return False
            now = self.clock()
            if self.bye_at is not None and not self.tabs:
                return now - self.bye_at > self.grace
            if self.tabs:
                return all(now - t > self.silence for t in self.tabs.values())
            return False  # 아직 아무 탭도 열리지 않음

    def watch(self, tick: float = 2.0):
        last = time.monotonic()
        while True:
            time.sleep(tick)
            now = time.monotonic()
            if now - last > tick * 10:  # 절전에서 깨어남
                self.resume()
            last = now
            if self.should_exit():
                print("브라우저 탭이 모두 닫혀 프로그램을 종료합니다.")
                os._exit(0)


def _free_port() -> int:
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def run(port: int = 0, open_browser: bool = True) -> None:
    port = port or _free_port()
    life = Lifecycle()
    app = create_app(life)
    threading.Thread(target=life.watch, daemon=True).start()
    url = f"http://127.0.0.1:{port}/"
    print(f"엑셀 개인정보 가리기: {url}  (이 창을 닫거나 브라우저 탭을 닫으면 종료됩니다)")
    if open_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()
    app.run(host="127.0.0.1", port=port, debug=False, use_reloader=False, threaded=True)
