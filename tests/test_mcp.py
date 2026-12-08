"""MCP 서버 시험: 프로토콜 · 읽기 전용 · 노출 범위 · 저장 안 함 · stdout 순수성 · (선택) 공식 SDK 상호운용."""
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path

import pytest

from labtrace import folder_index, locate
from labtrace.mcp_server import TOOLS, Server

from conftest import FX, ROOT

WRITE_NAMES = {"approve", "propose", "correct", "exclude", "import", "publish", "render", "delete", "task_update",
               "interpret", "create", "index"}


@pytest.fixture
def lab2(tmp_path, scenario):
    """쿠키(v1·v2) + 겔(g1) + 폴더 3개(쿠키·겔 연결, 랩미팅 미연결)."""
    import json as _j
    from labtrace import schedule, versions
    from labtrace.rawstore import import_raw
    h = scenario
    versions.set_design(h, "gel", _j.loads((FX / "design_gel.json").read_text("utf-8")), "연구자1")
    schedule.load_tasks(h, "gel", _j.loads((FX / "tasks_gel.json").read_text("utf-8")))
    versions.create(h, "gel", "g1", import_raw(h, FX / "gel_strength.csv", "연구자1"), "연구자1")
    versions.approve(h, "g1", "연구자1", confirm=True)
    d = tmp_path / "lab"
    shutil.copytree(FX / "folder_sample", d)
    folder_index.add_source(h, d / "2026-11_쿠키", "cookie")
    folder_index.add_source(h, d / "2026-11_겔", "gel")
    folder_index.add_source(h, d / "랩미팅")
    folder_index.scan(h)
    return h


def rpc(srv, method, params=None, id=1):
    m = {"jsonrpc": "2.0", "id": id, "method": method}
    if params is not None:
        m["params"] = params
    return srv.handle(m)


def call(srv, name, args):
    return rpc(srv, "tools/call", {"name": name, "arguments": args})["result"]


def test_initialize_negotiation(lab2):
    srv = Server(lab2)
    r = rpc(srv, "initialize", {"protocolVersion": "2025-06-18", "capabilities": {}, "clientInfo": {"name": "x", "version": "1"}})
    assert r["result"]["protocolVersion"] == "2025-06-18"
    assert r["result"]["capabilities"] == {"tools": {"listChanged": False}}
    assert "모델 제공자" in r["result"]["instructions"]                     # 외부 전달 고지
    r = rpc(srv, "initialize", {"protocolVersion": "1999-01-01"})
    assert r["result"]["protocolVersion"] == "2025-11-25"


def test_only_read_only_tools(lab2):
    tools = rpc(Server(lab2), "tools/list")["result"]["tools"]
    assert {t["name"] for t in tools} == {"gather_evidence", "find", "where_to_fix", "preview_correction", "brief_experiment", "brief_schedule", "list_experiments", "audit_numbers"}
    for t in tools:
        assert t["annotations"]["readOnlyHint"] is True and t["annotations"]["destructiveHint"] is False
        assert t["name"] not in WRITE_NAMES
        assert t["inputSchema"]["type"] == "object"


def test_protocol_errors(lab2):
    srv = Server(lab2)
    assert rpc(srv, "nope")["error"]["code"] == -32601
    assert srv.handle({"jsonrpc": "2.0", "method": "notifications/initialized"}) is None
    assert srv.handle({"jsonrpc": "2.0", "method": "nope"}) is None              # 알림에는 응답하지 않음
    assert rpc(srv, "tools/call", {"name": "approve", "arguments": {}})["error"]["code"] == -32602
    assert rpc(srv, "tools/call", {"name": "find", "arguments": {}})["error"]["code"] == -32602
    assert rpc(srv, "tools/call", {"name": "find", "arguments": {"query": "x", "rm": 1}})["error"]["code"] == -32602
    assert rpc(srv, "ping")["result"] == {}
    r = call(srv, "where_to_fix", {})
    assert r["isError"] is True                                                  # 도구 오류는 결과로


def test_find_and_where_results(lab2):
    srv = Server(lab2)
    r = call(srv, "find", {"query": "재확인"})
    assert not r["isError"] and "슬라이드 2 발표자 노트" in r["content"][0]["text"]
    assert r["structuredContent"]["count"] == 1
    r = call(srv, "where_to_fix", {"row": "m2"})
    t = r["content"][0]["text"]
    assert "〔직접〕" in t and "〔추정〕" in t


def test_scope_enforcement(lab2):
    srv = Server(lab2, allow_exps=["cookie"])
    r = call(srv, "find", {"query": "강도", "limit": 100})
    assert {d["exp"] for d in r["structuredContent"]["results"]} <= {"cookie"}
    assert call(srv, "brief_experiment", {"experiment": "gel"})["isError"] is True
    assert call(srv, "find", {"query": "x", "experiment": "gel"})["isError"] is True
    assert call(srv, "preview_correction", {"version": "g1", "exclude": ["g1"]})["isError"] is True
    assert "한천" not in call(srv, "brief_schedule", {"week": "this", "today": "2026-12-07"})["content"][0]["text"]
    assert [x["id"] for x in call(srv, "list_experiments", {})["structuredContent"]["experiments"]] == ["cookie"]
    # 실험에 연결되지 않은 폴더(랩미팅)는 기본 비노출, 옵션으로 노출
    assert call(srv, "find", {"query": "재확인"})["structuredContent"]["count"] == 0
    srv2 = Server(lab2, allow_exps=["cookie"], include_unlinked=True)
    assert call(srv2, "find", {"query": "재확인"})["structuredContent"]["count"] == 1
    w = call(srv, "where_to_fix", {"batch": "C10-2"})["structuredContent"]
    assert w["hits"] == [] and w["external"] == []


def test_preview_saves_nothing(lab2):
    n = lab2.one("SELECT COUNT(*) c FROM versions")["c"]
    files = sorted(str(p) for p in lab2.path.rglob("*") if p.is_file() and p.name != "labtrace.db")
    r = call(Server(lab2), "preview_correction", {"version": "v1", "set": [{"row": "m2", "field": "batch_id", "value": "A1"}]})
    assert "count.A" in r["structuredContent"]["flagged"] and "count.B" not in r["structuredContent"]["flagged"]
    assert lab2.one("SELECT COUNT(*) c FROM versions")["c"] == n
    assert sorted(str(p) for p in lab2.path.rglob("*") if p.is_file() and p.name != "labtrace.db") == files
    assert call(Server(lab2), "brief_experiment", {"experiment": "cookie"})["isError"] is False
    assert not list((lab2.path / "briefs").iterdir())                            # MCP 정리는 파일을 쓰지 않음


def test_confidence_tiers(lab2):
    ext = locate.locate(lab2, row="m2")["external"]
    assert ext and {d["confidence"] for d in ext} == {"추정"}
    ext = locate.locate(lab2, formulation="A")["external"]
    assert ext and all(d["confidence"] == "모호" for d in ext)


def test_ambiguous_when_id_in_two_experiments(lab2, tmp_path):
    """같은 ID(T3 아님, 측정 ID)가 두 실험에 있으면 폴더 파일 일치는 '모호'."""
    from labtrace import versions
    from labtrace.rawstore import import_raw
    p = tmp_path / "dup.csv"
    p.write_text("measurement_id,formulation,batch_id,value,unit\nm2,C05,C05-9,100,g\n")
    versions.create(lab2, "gel", "g2", import_raw(lab2, p, "연구자1"), "연구자1")
    ext = locate.locate(lab2, row="m2")["external"]
    assert ext and {d["confidence"] for d in ext} == {"모호"}


def test_stdio_subprocess_stdout_is_pure_json(lab2):
    msgs = [{"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": {"protocolVersion": "2025-11-25"}},
            {"jsonrpc": "2.0", "method": "notifications/initialized"},
            {"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {"name": "brief_experiment", "arguments": {"experiment": "cookie"}}}]
    inp = "\n".join(json.dumps(m, ensure_ascii=False) for m in msgs) + "\nnot json\n"
    p = subprocess.run([sys.executable, "-m", "labtrace", "--home", str(lab2.path), "mcp-serve"], input=inp,
                       capture_output=True, text=True, cwd=ROOT, env={**os.environ}, timeout=60)
    lines = [json.loads(x) for x in p.stdout.splitlines()]                       # 모든 줄이 JSON
    assert [x.get("id") for x in lines] == [1, 2, None]
    assert lines[2]["error"]["code"] == -32700
    assert "\n" not in p.stdout.splitlines()[1]
    assert "모델 제공자" in p.stderr                                             # 고지는 stderr로


@pytest.mark.skipif(not os.environ.get("LABTRACE_MCP_PYTHON"), reason="공식 MCP SDK가 설치된 python 경로를 LABTRACE_MCP_PYTHON에 지정하면 실행")
def test_interop_with_official_sdk_client(lab2):
    p = subprocess.run([os.environ["LABTRACE_MCP_PYTHON"], str(ROOT / "tests" / "mcp_interop_client.py"), str(ROOT),
                        str(lab2.path), "--allow-exp", "cookie"], capture_output=True, text=True, timeout=120)
    assert p.returncode == 0, p.stderr[-2000:]
    out = json.loads(p.stdout.strip().splitlines()[-1])
    assert out["server"] == "labtrace" and out["protocol"] == "2025-11-25" and out["all_read_only"]
    assert "count.A" in out["preview_flagged"]
    assert out["gel_error"] is True
    assert out["find_error"] is False
