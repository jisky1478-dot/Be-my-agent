"""v0.5 PC 로컬 에이전트: 한국어 질문 해석 · 로컬 LLM 보조(localhost만) · 외부 연결 없음."""
import contextlib
import io
import ipaddress
import json
import socket
import threading
import urllib.parse
import urllib.request
from datetime import date
from http.server import BaseHTTPRequestHandler, HTTPServer

import pytest

ON = date(2026, 12, 7)


@pytest.fixture
def demo(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace.cli import main
    from labtrace.db import Home
    with contextlib.redirect_stdout(io.StringIO()):
        main(["--home", str(tmp_path / "h"), "demo"])
    h = Home(tmp_path / "h")
    yield h
    import os
    for root, dirs, files in os.walk(tmp_path):
        os.chmod(root, 0o755)
        for f in files:
            os.chmod(os.path.join(root, f), 0o644)


def _agent(h, **kw):
    from labtrace.agent import Agent
    return Agent(h, settings={"llm": {"enabled": False}, "log_questions": True}, **kw)


# ---------------------------------------------------------------- 규칙 기반 해석
CASES = [
    ("m2 어디 있었지?", "find", None),
    ("m2 고치면 어디 바뀌어?", "where_to_fix", None),
    ("m2 배치를 A1로 바꾸면 결과 어떻게 돼?", "preview_correction", None),
    ("이번 주 일정 정리해줘", "brief_schedule", None),
    ("다음 주 마감 뭐 있어?", "brief_schedule", None),
    ("쿠키 실험 정리해줘", "brief_experiment", "cookie"),
    ("겔 실험 현황", "brief_experiment", "gel"),
    ("실험 목록 보여줘", "list_experiments", None),
    ("프로브 교체 언제였지", "find", None),
    ("랩미팅 PPT에서 재확인 찾아줘", "find", None),
]


@pytest.mark.parametrize("q,tool,exp", CASES)
def test_parse_table(demo, q, tool, exp):
    from labtrace.agent import build_vocab, parse
    it = parse(q, build_vocab(demo), ON)
    assert it.tool == tool, (q, it)
    if exp:
        assert it.args.get("experiment") == exp


def test_function_words_removed(demo):
    from labtrace.agent import build_vocab, parse
    vb = build_vocab(demo)
    assert parse("프로브 교체 언제였지", vb, ON).args["query"] == "프로브 교체"
    assert parse("배치 간 변동 추정 불가라고 썼던 곳", vb, ON).args["query"] == "배치 간 변동 추정 불가"


def test_ppt_hint_sets_kinds(demo):
    from labtrace.agent import build_vocab, parse
    it = parse("랩미팅 PPT에서 재확인 찾아줘", build_vocab(demo), ON)
    assert "PPT" in it.args["kinds"]


def test_ambiguous_brief_asks_back(demo):
    from labtrace.agent import build_vocab, parse
    it = parse("실험 정리해줘", build_vocab(demo), ON)
    assert it.clarify and "cookie" in it.clarify and "gel" in it.clarify


def test_help_and_empty(demo):
    a = _agent(demo)
    assert "할 수 있는" in a.ask("도움말").render()


# ---------------------------------------------------------------- 실행 결과
def test_find_answer_shows_tool_output(demo):
    ans = _agent(demo).ask("m2 어디 있었지?", ON)
    out = ans.render()
    assert out.startswith("🔎 해석: find") and "m2" in out and ans.structured["count"] > 0


def test_partial_match_fallback_is_labelled(demo):
    ans = _agent(demo).ask("B3 늦게 나왔던 이유가 뭐였지?", ON)
    out = ans.render()
    assert "부분 일치" in out and "오븐 예열 지연" in out


def test_quote_ending_query_finds_limit_sentence(demo):
    out = _agent(demo).ask("배치 간 변동 추정 불가라고 썼던 곳", ON).render()
    assert "추정 불가" in out and "한계" in out


def test_preview_resolves_latest_version_and_saves_nothing(demo):
    from labtrace import versions
    before = [v["id"] for v in versions.list_versions(demo)]
    out = _agent(demo).ask("m4 배치를 A1로 바꾸면?", ON).render()
    assert "기준: v1(최신 승인본)" in out
    assert [v["id"] for v in versions.list_versions(demo)] == before


def test_schedule_brief(demo):
    out = _agent(demo).ask("이번 주 일정 정리해줘", ON).render()
    assert "brief_schedule" in out and "2026-12-07" in out


def test_question_log_and_opt_out(demo):
    from labtrace.agent import Agent
    log = demo.path / "agent_log.jsonl"
    _agent(demo).ask("m2 어디 있었지?", ON)
    rec = json.loads(log.read_text("utf-8").splitlines()[-1])
    assert rec["tool"] == "find" and rec["q"] == "m2 어디 있었지?"
    n = len(log.read_text("utf-8").splitlines())
    Agent(demo, settings={"llm": {"enabled": False}, "log_questions": False}).ask("m2 어디", ON)
    assert len(log.read_text("utf-8").splitlines()) == n


def test_allow_scope(demo):
    from labtrace.agent import Agent
    a = Agent(demo, allow=["gel"], settings={"llm": {"enabled": False}, "log_questions": False})
    out = a.ask("m2 어디 있었지?", ON).render()
    assert "cookie" not in out


# ---------------------------------------------------------------- 로컬 LLM: localhost만
@pytest.mark.parametrize("url", ["https://api.example.com", "http://192.168.0.10:11434", "http://10.0.0.1",
                                 "ftp://127.0.0.1", "http://localhost.evil.com:11434"])
def test_non_local_urls_refused(demo, url):
    from labtrace.agent import LocalLLM, LocalOnlyError, load_settings, save_settings
    with pytest.raises(LocalOnlyError):
        LocalLLM(url, "m")
    s = load_settings(demo)
    s["llm"]["url"] = url
    with pytest.raises(LocalOnlyError):
        save_settings(demo, s)


def test_cli_llm_refuses_remote_url(demo, capsys):
    from labtrace.cli import main
    rc = main(["--home", str(demo.path), "llm", "--ollama", "x", "--url", "https://api.example.com"])
    assert rc != 0
    assert not (demo.path / "settings.json").exists()


class _FakeLLM(BaseHTTPRequestHandler):
    reply = None
    seen = []

    def do_POST(self):
        body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        type(self).seen.append((self.path, body))
        data = json.dumps(type(self).reply(self.path)).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, *a):
        pass


@contextlib.contextmanager
def fake_llm(reply):
    H = type("H", (_FakeLLM,), {"reply": staticmethod(reply), "seen": []})
    srv = HTTPServer(("127.0.0.1", 0), H)
    t = threading.Thread(target=srv.serve_forever, daemon=True)
    t.start()
    try:
        yield f"http://127.0.0.1:{srv.server_port}", H
    finally:
        srv.shutdown()


def test_ollama_fallback_only_when_rules_weak(demo):
    from labtrace.agent import LocalLLM
    reply = lambda p: {"message": {"tool_calls": [{"function": {"name": "find", "arguments": {"query": "프로브"}}}]}}
    with fake_llm(reply) as (url, H):
        a = _agent(demo, llm=LocalLLM(url, "fake", "ollama"))
        a.ask("m2 어디 있었지?", ON)          # 규칙으로 충분 → LLM 호출 없음
        assert H.seen == []
        ans = a.ask("그 장비 갈았던 날 기록 좀", ON)  # 규칙 결과 0건 → LLM이 도구만 고름
        assert H.seen and H.seen[0][0] == "/api/chat"
        assert ans.intent.source.startswith("로컬 LLM") and "프로브" in ans.render()


def test_openai_compatible_fallback_string_args(demo):
    from labtrace.agent import LocalLLM
    reply = lambda p: {"choices": [{"message": {"tool_calls": [{"function": {
        "name": "brief_experiment", "arguments": json.dumps({"experiment": "gel"})}}]}}]}
    with fake_llm(reply) as (url, H):
        ans = _agent(demo, llm=LocalLLM(url, "fake", "openai")).ask("실험 정리해줘", ON)  # 모호 → LLM
        assert H.seen[0][0] == "/v1/chat/completions"
        assert ans.intent.tool == "brief_experiment" and "겔" in ans.text


def test_llm_garbage_is_ignored(demo):
    from labtrace.agent import LocalLLM
    reply = lambda p: {"message": {"tool_calls": [{"function": {"name": "delete_everything", "arguments": {}}}]}}
    with fake_llm(reply) as (url, H):
        ans = _agent(demo, llm=LocalLLM(url, "fake")).ask("그 장비 갈았던 날 기록 좀", ON)
        assert ans.intent.tool == "find" and ans.intent.source == "규칙"


def test_llm_down_reports_failure(demo):
    from labtrace.agent import LocalLLM
    s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
    ans = _agent(demo, llm=LocalLLM(f"http://127.0.0.1:{port}", "x", timeout=2)).ask("그 장비 갈았던 날 기록 좀", ON)
    assert "로컬 LLM 연결 실패" in ans.text


# ---------------------------------------------------------------- 네트워크 격리
def test_no_non_loopback_connections(tmp_path, monkeypatch):
    """데모 구축 · 폴더 색인 · 질문 처리 · 웹 화면 전 과정에서 루프백 외 연결 시도가 없어야 한다."""
    attempts = []
    real = socket.socket.connect

    def guard(self, addr):
        host = addr[0] if isinstance(addr, tuple) else addr
        try:
            ok = ipaddress.ip_address(host).is_loopback
        except ValueError:
            ok = host == "localhost"
        if not ok:
            attempts.append(addr)
            raise OSError(f"외부 연결 차단(테스트): {addr}")
        return real(self, addr)

    monkeypatch.setattr(socket.socket, "connect", guard)
    real_gai = socket.getaddrinfo

    def gai(host, *a, **k):
        if host not in ("127.0.0.1", "localhost", "::1"):
            attempts.append(("DNS", host))
            raise OSError(f"DNS 조회 차단(테스트): {host}")
        return real_gai(host, *a, **k)

    monkeypatch.setattr(socket, "getaddrinfo", gai)
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace.cli import main
    from labtrace.db import Home
    with contextlib.redirect_stdout(io.StringIO()):
        main(["--home", str(tmp_path / "h"), "demo"])
        h = Home(tmp_path / "h")
        a = _agent(h)
        for q in [c[0] for c in CASES] + ["B3 늦게 나왔던 이유가 뭐였지?"]:
            a.ask(q, ON)
        main(["--home", str(h.path), "index"])
    from labtrace import web
    web.H.home = h
    srv = HTTPServer(("127.0.0.1", 0), web.H)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    try:
        op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        base = f"http://127.0.0.1:{srv.server_port}"
        r = op.open(urllib.request.Request(base + "/ask", data="q=m2+어디".encode(), method="POST"))
        page = r.read().decode()
        assert "m2" in page and "🔎 해석" in page   # 303 → /agent 로 따라가서 대화가 보임
        from pathlib import Path
        pptx = Path(__file__).resolve().parent.parent / "fixtures/folder_sample/랩미팅/261201_랩미팅_연구자1.pptx"
        r = op.open(urllib.request.Request(base + "/api/upload", data=pptx.read_bytes(), method="POST",
                                           headers={"X-Labtrace": "1", "X-Filename": "drop.pptx"}))
        assert json.loads(r.read())["status"] == "추가됨"
        r = json.loads(op.open(base + "/api/ask?q=" + urllib.parse.quote("재확인")).read())
        for it in r["items"]:
            op.open(base + "/api/preview?" + it["pv"]).read()
    finally:
        srv.shutdown()
    assert attempts == []


# ---------------------------------------------------------------- 기타
def test_tz_fallback_without_tzdata(monkeypatch):
    import builtins
    import importlib
    import labtrace.util as u
    real_import = builtins.__import__

    def fake(name, *a, **k):
        if name == "zoneinfo":
            raise ImportError("no tzdata")
        return real_import(name, *a, **k)

    monkeypatch.setattr(builtins, "__import__", fake)
    m = importlib.reload(u)
    try:
        from datetime import datetime, timedelta
        assert m.TZ.utcoffset(datetime(2026, 7, 1)) == timedelta(hours=9)
    finally:
        monkeypatch.setattr(builtins, "__import__", real_import)
        importlib.reload(u)


def test_cli_ask_one_shot(demo, capsys):
    from labtrace.cli import main
    main(["--home", str(demo.path), "ask", "쿠키", "실험", "정리해줘", "--today", "2026-12-07"])
    out = capsys.readouterr().out
    assert "brief_experiment" in out and "쿠키" in out


def test_serve_opens_browser_after_bind_and_handles_busy_port(demo, monkeypatch):
    import time
    import webbrowser
    from labtrace import web
    opened = []
    monkeypatch.setattr(webbrowser, "open", lambda url: opened.append(url))
    busy = socket.socket(); busy.bind(("127.0.0.1", 0)); busy.listen(1); port = busy.getsockname()[1]
    try:
        with contextlib.redirect_stdout(io.StringIO()) as out:
            assert web.serve(demo, port, open_browser=True) == 1   # 이미 사용 중 → 안내 후 종료(브라우저는 기존 주소로)
        assert "이미 켜져" in out.getvalue() and opened == [f"http://127.0.0.1:{port}/"]
    finally:
        busy.close()
    opened.clear()
    s = socket.socket(); s.bind(("127.0.0.1", 0)); port = s.getsockname()[1]; s.close()
    t = threading.Thread(target=lambda: web.serve(demo, port, open_browser=True), daemon=True)
    with contextlib.redirect_stdout(io.StringIO()):
        t.start()
        for _ in range(50):
            if opened:
                break
            time.sleep(0.05)
    assert opened == [f"http://127.0.0.1:{port}/"]
    op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    assert "labtrace" in op.open(opened[0]).read().decode()


def test_empty_home_agent_page_explains_next_step(tmp_path):
    from labtrace.db import Home
    from labtrace.web import agent_page
    assert "run_demo.bat" in agent_page(Home(tmp_path / "empty"))


def test_windows_launchers_are_ascii_crlf():
    from pathlib import Path
    root = Path(__file__).resolve().parent.parent
    for n in ("run_labtrace.bat", "run_demo.bat"):
        b = (root / n).read_bytes()
        assert b.isascii() and b"\r\n" in b and b.count(b"\n") == b.count(b"\r\n"), n
