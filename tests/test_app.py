"""v0.6 앱: 끌어다 놓기 자료함 · 검색+미리 보기 화면 · 보안(이 PC 브라우저만) · 바로가기 실행."""
import contextlib
import io
import json
import os
import shutil
import struct
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from http.server import HTTPServer
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
FS = ROOT / "fixtures" / "folder_sample"
XLSX = FS / "2026-11_쿠키" / "쿠키경도_원자료_20261127.xlsx"
PPTX = FS / "랩미팅" / "261201_랩미팅_연구자1.pptx"
OP = urllib.request.build_opener(urllib.request.ProxyHandler({}))


@pytest.fixture
def demo(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace.cli import main
    from labtrace.db import Home
    with contextlib.redirect_stdout(io.StringIO()):
        main(["--home", str(tmp_path / "h"), "demo"])
    yield Home(tmp_path / "h")
    for root, dirs, files in os.walk(tmp_path):
        os.chmod(root, 0o755)
        for f in files:
            os.chmod(os.path.join(root, f), 0o644)


@pytest.fixture
def empty(tmp_path):
    from labtrace.db import Home
    return Home(tmp_path / "e")


@contextlib.contextmanager
def server(home):
    from labtrace import web
    web.H.home = home
    srv = HTTPServer(("127.0.0.1", 0), web.H)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    try:
        yield f"http://127.0.0.1:{srv.server_port}"
    finally:
        srv.shutdown()
        srv.server_close()


def req(url, data=None, headers=None, method=None):
    r = urllib.request.Request(url, data=data, headers=headers or {}, method=method)
    try:
        with OP.open(r) as resp:
            return resp.status, resp.read()
    except urllib.error.HTTPError as e:
        return e.code, e.read()


# ---------------------------------------------------------------- 자료함(끌어다 놓기)
def test_upload_copies_and_indexes_immediately(empty):
    from labtrace import library, search
    r = library.store_upload(empty, "쿠키/쿠키경도_원자료_20261127.xlsx", XLSX.read_bytes(), mtime=1764200000)
    assert r["status"] == "추가됨" and r["chunks"] > 0
    saved = empty.path / "library" / "미분류" / "쿠키" / "쿠키경도_원자료_20261127.xlsx"
    assert saved.read_bytes() == XLSX.read_bytes() and int(saved.stat().st_mtime) == 1764200000
    hits = search.search(empty, "프로브")["results"]
    assert hits and hits[0]["kind"] == "엑셀" and hits[0]["file_id"] == r["file_id"]
    assert library.stats(empty)["indexed"] == 1


def test_upload_same_name_rules(empty):
    from labtrace import library
    assert library.store_upload(empty, "a.pptx", PPTX.read_bytes())["status"] == "추가됨"
    assert library.store_upload(empty, "a.pptx", PPTX.read_bytes())["status"] == "이미 있음"
    other = (FS / "2026-11_겔" / "겔강도_TA_261120.xlsx").read_bytes()
    r = library.store_upload(empty, "a.xlsx", XLSX.read_bytes())
    r2 = library.store_upload(empty, "a.xlsx", other)            # 같은 이름·다른 내용 → 둘 다 보존
    assert r["status"] == "추가됨" and r2["status"] == "이름 바꿔 추가됨" and r2["file"] == "a (2).xlsx"
    assert library.store_upload(empty, "a.xlsx", other)["status"] == "이미 있음"


@pytest.mark.parametrize("name", ["../evil.xlsx", "..\\..\\evil.xlsx", "C:/Windows/evil.xlsx", "a/../../evil.xlsx"])
def test_upload_path_traversal_refused(empty, name):
    from labtrace import library
    with pytest.raises(ValueError):
        library.store_upload(empty, name, XLSX.read_bytes())
    assert not (empty.path.parent / "evil.xlsx").exists()


def test_upload_unsupported_and_lock_and_broken(empty):
    from labtrace import library
    assert library.store_upload(empty, "메모.hwp", b"x")["status"] == "미지원"
    assert library.store_upload(empty, "README.md", b"x")["status"] == "미지원"
    assert library.store_upload(empty, "~$쿠키.xlsx", b"x")["status"] == "건너뜀"
    r = library.store_upload(empty, "깨짐.xlsx", b"not a zip")
    assert r["status"] == "읽기 실패"
    assert not list((empty.path / "library").rglob("*.hwp"))


def test_upload_links_experiment(demo):
    from labtrace import library, search
    r = library.store_upload(demo, "겔_추가.xlsx", (FS / "2026-11_겔" / "겔강도_TA_261120.xlsx").read_bytes(), exp="gel")
    assert r["folder"] == "gel"
    assert any(d["exp"] == "gel" and "겔_추가" in d["where"] for d in search.search(demo, "g", exp="gel", limit=500)["results"])
    with pytest.raises(ValueError):
        library.store_upload(demo, "x.xlsx", XLSX.read_bytes(), exp="../x")


# ---------------------------------------------------------------- 미리 보기
def test_preview_xlsx_highlights_row(empty):
    from labtrace import library, preview
    r = library.store_upload(empty, "c.xlsx", XLSX.read_bytes())
    p = preview.render(empty, {"t": "file", "id": str(r["file_id"]), "loc": "시트 '원자료' · 3행", "q": "m2"})
    assert p["title"] == "c.xlsx" and "open" in p["actions"]
    assert "id=pv-target" in p["html"] and "<mark>m2</mark>" in p["html"] and "sheet-tab" in p["html"]
    p2 = preview.render(empty, {"t": "file", "id": str(r["file_id"]), "sheet": "요약"})
    assert "sheet-tab on' data-sheet='요약'" in p2["html"]


def test_preview_pptx_slide_and_notes(empty):
    from labtrace import library, preview
    r = library.store_upload(empty, "m.pptx", PPTX.read_bytes())
    h = preview.render(empty, {"t": "file", "id": str(r["file_id"]), "loc": "슬라이드 2 발표자 노트", "q": "재확인"})["html"]
    assert h.count("class='slide'") >= 2 and "slide-wrap target" in h and "발표자 노트" in h
    assert "<mark>재확인</mark>" in h and "<table>" in h and "단순 재현" in h


def test_preview_missing_file_is_flagged(empty):
    from labtrace import library, preview
    r = library.store_upload(empty, "m.pptx", PPTX.read_bytes())
    (empty.path / "library" / "미분류" / "m.pptx").unlink()
    assert "원래 위치에 없습니다" in preview.render(empty, {"t": "file", "id": str(r["file_id"])})["html"]


def test_preview_internal_records(demo):
    from labtrace import preview
    rep = preview.render(demo, {"t": "report", "v": "v2", "el": "data.corrections", "slide": "3"})
    assert "/files/drafts/v2/report.html#data.corrections" in rep["html"] and "슬라이드 3" in rep["html"]
    rows = preview.render(demo, {"t": "rows", "v": "v2", "row": "m2"})["html"]
    assert "id=pv-target" in rows and "batch_id A2→A1" in rows
    ex = preview.render(demo, {"t": "exp", "exp": "cookie", "task": "T1"})["html"]
    assert "id=pv-target" in ex and "오븐 예열 지연" in ex


# ---------------------------------------------------------------- 화면용 질문 처리
def test_ask_list_items_have_file_name_date_location_preview(demo):
    from labtrace import app
    r = app.ask(demo, "m2 어디 있었지")
    assert r["mode"] == "list" and r["interp"]["tool"] == "find"
    xl = next(i for i in r["items"] if i["badge"] == "XLSX")
    assert xl["title"] == "쿠키경도_원자료_20261127.xlsx" and xl["date"] == "2026-11-27" and "3행" in xl["loc"]
    assert xl["pv"].startswith("t=file&id=")
    assert any(i["badge"] == "측정표" and "t=rows" in i["pv"] for i in r["items"])


def test_ask_where_to_fix_lists_places(demo):
    from labtrace import app
    r = app.ask(demo, "m2 고치면 어디 바뀌어?")
    assert r["mode"] == "list" and r["interp"]["tool"] == "where_to_fix"
    assert any(i["badge"] == "보고서" and "slide=" in i["pv"] for i in r["items"])
    assert any(i["badge"] in ("XLSX", "PPTX") and i["confidence"] for i in r["items"])


def test_ask_brief_and_clarify(demo):
    from labtrace import app
    b = app.ask(demo, "쿠키 실험 정리해줘")
    assert b["mode"] == "text" and "<h2>" in b["html"] and "쿠키" in b["plain"]
    assert app.ask(demo, "실험 정리해줘")["mode"] == "clarify"


def test_recent_items(demo):
    from labtrace import app
    items = app.recent_items(demo)
    assert {i["badge"] for i in items} == {"XLSX", "PPTX", "PDF"} and all(i["pv"].startswith("t=file") for i in items)


# ---------------------------------------------------------------- 웹 API · 보안
def test_main_page_and_api(demo):
    with server(demo) as base:
        code, body = req(base + "/")
        assert code == 200 and "자료 추가" in body.decode() and "drop" in body.decode()
        assert json.loads(req(base + "/api/ping")[1])["app"] == "labtrace"
        st = json.loads(req(base + "/api/state")[1])
        assert {e["id"] for e in st["exps"]} == {"cookie", "gel"}
        r = json.loads(req(base + "/api/ask?q=" + urllib.parse.quote("프로브 교체"))[1])
        it = r["items"][0]
        pv = json.loads(req(base + "/api/preview?" + it["pv"])[1])
        assert pv["html"]


def test_upload_via_http(empty):
    with server(empty) as base:
        code, body = req(base + "/api/upload", data=PPTX.read_bytes(), method="POST",
                         headers={"X-Labtrace": "1", "X-Filename": urllib.parse.quote("랩미팅/발표.pptx"), "X-Mtime": "1764500000"})
        r = json.loads(body)
        assert code == 200 and r["status"] == "추가됨" and r["file"] == "랩미팅/발표.pptx"
        code, body = req(base + "/api/upload", data=b"x", method="POST",
                         headers={"X-Labtrace": "1", "X-Filename": urllib.parse.quote("../../x.pptx")})
        assert json.loads(body)["status"] == "미지원"


def test_security_rejects_other_sites(demo):
    with server(demo) as base:
        port = base.rsplit(":", 1)[1]
        assert req(base + "/api/state", headers={"Host": f"evil.example:{port}"})[0] == 403        # DNS 리바인딩
        assert req(base + "/api/upload", data=b"x", method="POST", headers={"X-Filename": "a.xlsx"})[0] == 403  # 사용자 지정 헤더 없음
        assert req(base + "/api/shutdown", data=b"", method="POST",
                   headers={"X-Labtrace": "1", "Origin": "https://evil.example"})[0] == 403
        assert req(base + "/approve", data=b"vid=v2&by=x&confirm=1", method="POST",
                   headers={"Origin": "https://evil.example"})[0] == 403
        assert req(base + "/api/ping")[0] == 200   # 서버는 그대로 살아 있음


def test_open_file_only_indexed_ids(demo, monkeypatch):
    from labtrace import app
    calls = []
    monkeypatch.setattr(app, "open_path", lambda p, reveal=False: calls.append((p, reveal)))
    fid = demo.one("SELECT id FROM ext_files WHERE relpath LIKE '%.pptx' AND status='색인됨'")["id"]
    with server(demo) as base:
        h = {"X-Labtrace": "1", "Content-Type": "application/json"}
        assert req(base + "/api/open", json.dumps({"id": fid, "reveal": True}).encode(), h, "POST")[0] == 200
        assert req(base + "/api/open", json.dumps({"id": 99999}).encode(), h, "POST")[0] == 404
    assert len(calls) == 1 and calls[0][0].endswith(".pptx") and calls[0][1] is True


def test_shutdown_endpoint(empty):
    from labtrace import web
    web.H.home = empty
    srv = HTTPServer(("127.0.0.1", 0), web.H)
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    assert req(f"http://127.0.0.1:{srv.server_port}/api/shutdown", b"", {"X-Labtrace": "1"}, "POST")[0] == 200
    t.join(5)
    assert not t.is_alive()
    srv.server_close()


# ---------------------------------------------------------------- 바로가기 · 실행기
def test_default_home_avoids_synced_documents(monkeypatch, tmp_path):
    from labtrace import launcher
    monkeypatch.delenv("LABTRACE_HOME", raising=False)
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setenv("LOCALAPPDATA", str(tmp_path / "Local"))
    assert launcher.default_home() == tmp_path / "Local" / "labtrace"
    monkeypatch.setenv("LABTRACE_HOME", str(tmp_path / "x"))
    assert launcher.default_home() == tmp_path / "x"


def test_icon_is_valid_ico_with_png(tmp_path):
    from labtrace.launcher import make_icon
    b = make_icon(tmp_path / "i.ico").read_bytes()
    assert struct.unpack("<HHH", b[:6]) == (0, 1, 1) and b[22:30] == b"\x89PNG\r\n\x1a\n"


def test_shortcut_script_quotes_paths():
    from labtrace.launcher import shortcut_script
    s = shortcut_script(r"C:\Users\O'Neil\pythonw.exe", '-m labtrace app', r"C:\lab trace", r"C:\x\labtrace.ico")
    assert r"'C:\Users\O''Neil\pythonw.exe'" in s and "Ctrl+Alt+L" in s and "'Programs'" in s and "'Desktop'" in s


def test_install_refused_off_windows(tmp_path, monkeypatch):
    from labtrace.cli import main
    monkeypatch.setattr(sys, "platform", "linux")
    assert main(["--home", str(tmp_path / "h"), "install"]) == 1


def test_run_app_reuses_running_instance(tmp_path, monkeypatch):
    from labtrace import launcher
    monkeypatch.setenv("LABTRACE_NO_WINDOW", "1")
    import socket
    s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
    t = threading.Thread(target=launcher.run_app, args=(tmp_path / "h", port, False), daemon=True)
    with contextlib.redirect_stdout(io.StringIO()):
        t.start()
        for _ in range(50):
            if launcher.ping(port):
                break
            time.sleep(0.05)
        assert launcher.ping(port)["app"] == "labtrace"
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            assert launcher.run_app(tmp_path / "h", port, window=True) == 0   # 두 번째 실행: 창만 열고 끝
        assert "이미 켜져 있음" in out.getvalue()
    req(f"http://127.0.0.1:{port}/api/shutdown", b"", {"X-Labtrace": "1"}, "POST")
    t.join(5)


def test_cli_default_home_from_env(tmp_path, monkeypatch, capsys):
    from labtrace.cli import main
    monkeypatch.setenv("LABTRACE_HOME", str(tmp_path / "envhome"))
    main(["ask", "실험", "목록"])
    assert (tmp_path / "envhome" / "labtrace.db").exists()


def test_windows_launchers_ascii_crlf():
    for n in ("install_windows.bat", "run_labtrace.bat", "run_demo.bat"):
        b = (ROOT / n).read_bytes()
        assert b.isascii() and b.count(b"\n") == b.count(b"\r\n"), n
    assert b"labtrace install --launch" in (ROOT / "install_windows.bat").read_bytes()


def test_toast_has_close_button_and_keeps_failures():
    from labtrace.app import APP_HTML
    assert 'id="toast-x"' in APP_HTML and "closeToast" in APP_HTML and "Escape" in APP_HTML
    assert "!lines.some(l=>l[2]==='no')" in APP_HTML   # 실패가 있으면 자동으로 닫지 않음


def test_run_app_replaces_old_version(tmp_path, monkeypatch):
    """예전 버전이 켜져 있으면 창만 여는 대신, 끄고 새 버전으로 다시 켠다(설치 후 옛 화면이 뜨던 문제)."""
    from labtrace import launcher, web
    from labtrace.db import Home
    monkeypatch.setenv("LABTRACE_NO_WINDOW", "1")

    class Old(web.H):
        def _api_get(self, path, q):
            if path == "/api/ping":
                return self._json({"app": "labtrace", "version": "0.6.0"})
            return super()._api_get(path, q)

    Old.home = Home(tmp_path / "old")
    import socket
    s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
    old = HTTPServer(("127.0.0.1", port), Old)
    def old_main():  # 실제 예전 버전처럼: 종료 요청을 받으면 소켓을 닫고 끝남
        old.serve_forever()
        old.server_close()
    to = threading.Thread(target=old_main, daemon=True)
    to.start()
    assert launcher.ping(port)["version"] == "0.6.0"
    t = threading.Thread(target=launcher.run_app, args=(tmp_path / "h", port, False), daemon=True)
    with contextlib.redirect_stdout(io.StringIO()) as out:
        t.start()
        for _ in range(100):
            info = launcher.ping(port)
            if info and info.get("version") == web.__version__:
                break
            time.sleep(0.05)
    info = launcher.ping(port)
    assert info["version"] == web.__version__ and info["root"] == web.CODE_ROOT
    assert not to.is_alive()
    req(f"http://127.0.0.1:{port}/api/shutdown", b"", {"X-Labtrace": "1"}, "POST")
    t.join(5)


def test_fast_start_does_not_probe_free_ports(tmp_path, monkeypatch):
    """빠른 시작: 빈 포트에는 '누구냐' 연결을 시도하지 않는다(Windows에서 빈 포트 연결 시도는 느림)."""
    from labtrace import launcher
    monkeypatch.setenv("LABTRACE_NO_WINDOW", "1")
    calls = []
    real_ping = launcher.ping
    monkeypatch.setattr(launcher, "ping", lambda p, timeout=0.6: calls.append(p) or real_ping(p, timeout))
    import socket
    s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
    t = threading.Thread(target=launcher.run_app, args=(tmp_path / "h", port, False), daemon=True)
    with contextlib.redirect_stdout(io.StringIO()):
        t.start()
        for _ in range(100):
            if real_ping(port):
                break
            time.sleep(0.05)
    assert calls == []
    req(f"http://127.0.0.1:{port}/api/shutdown", b"", {"X-Labtrace": "1"}, "POST")
    t.join(5)


def test_port_used_by_other_program_moves_to_next(tmp_path, monkeypatch):
    from labtrace import launcher
    monkeypatch.setenv("LABTRACE_NO_WINDOW", "1")
    import socket
    other = socket.socket(); other.bind(("127.0.0.1", 0)); other.listen(1)   # labtrace가 아닌 프로그램
    p1 = other.getsockname()[1]
    s = socket.socket(); s.bind(("127.0.0.1", 0)); p2 = s.getsockname()[1]; s.close()
    monkeypatch.setattr(launcher, "PORTS", [p1, p2])
    t = threading.Thread(target=launcher.run_app, args=(tmp_path / "h", None, False), daemon=True)
    with contextlib.redirect_stdout(io.StringIO()):
        t.start()
        for _ in range(100):
            if launcher.ping(p2, 0.2):
                break
            time.sleep(0.05)
    assert launcher.ping(p2)["app"] == "labtrace"
    other.close()
    req(f"http://127.0.0.1:{p2}/api/shutdown", b"", {"X-Labtrace": "1"}, "POST")
    t.join(5)


def test_upload_indexes_only_new_file_and_rescan_keeps_all(empty, monkeypatch):
    from labtrace import folder_index, library
    for i in range(5):
        library.store_upload(empty, f"f{i}.pptx", PPTX.read_bytes())
    reads = []
    real = folder_index.read_pptx
    monkeypatch.setattr(folder_index, "read_pptx", lambda p: reads.append(p.name) or real(p))
    library.store_upload(empty, "new.pptx", PPTX.read_bytes())
    assert reads == ["new.pptx"]                       # 기존 5개는 다시 읽지 않음
    rep = folder_index.scan(empty)                      # 전체 다시 색인해도 기록이 '삭제됨'이 되지 않음
    assert rep["removed"] == [] and rep["unchanged"] == 6
    assert {r["status"] for r in empty.q("SELECT status FROM ext_files")} == {"색인됨"}
