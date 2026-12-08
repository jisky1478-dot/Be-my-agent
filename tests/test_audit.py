"""숫자 대조(교차 검증) — 엑셀·PPT 속 숫자 ↔ 승인본/초안 계산값."""
import contextlib
import io
import os
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent


@pytest.fixture
def demo(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace.cli import main
    from labtrace.db import Home
    with contextlib.redirect_stdout(io.StringIO()):
        main(["--home", str(tmp_path / "h"), "demo"])
    yield Home(tmp_path / "h")
    for root, dirs, files in os.walk(tmp_path):  # 승인본 산출물은 읽기 전용 → 정리 가능하게
        os.chmod(root, 0o755)
        for f in files:
            os.chmod(os.path.join(root, f), 0o644)


def _by(res, status):
    return [x for x in res["items"] if x["status"] == status]


def test_planted_transcription_error_is_flagged(demo):
    from labtrace import audit
    res = audit.audit(demo)
    bad = _by(res, "불일치")
    assert len(bad) == 1
    b = bad[0]
    assert b["file"].endswith("쿠키경도_정리본_20261130.xlsx") and "5행" in b["loc"]
    assert b["ext"] == "16" and b["approved"] == 15 and b["what"] == "m4 경도"


def test_values_that_change_in_pending_draft(demo):
    from labtrace import audit
    res = audit.audit(demo, "cookie")
    ch = {(Path(x["file"]).name, x["what"]) for x in _by(res, "초안에서 바뀜")}
    assert ("261201_랩미팅_연구자1.pptx", "A 독립 배치 수") in ch      # v1: 3 → v2: 1
    assert ("261201_랩미팅_연구자1.pptx", "A 배치 간 SD") in ch        # v1: 2.0 → v2: 추정 불가
    assert ("쿠키경도_원자료_20261127.xlsx", "m2 제조 배치") in ch
    ok = {(Path(x["file"]).name, x["what"]) for x in _by(res, "일치")}
    assert ("261201_랩미팅_연구자1.pptx", "A 평균") in ok             # 12.0 = 12 (두 버전 모두)
    assert ("261201_랩미팅_연구자1.pptx", "B 측정 수") in ok


def test_chart_values_match_gel(demo):
    from labtrace import audit
    res = audit.audit(demo, "gel")
    assert res["summary"]["불일치"] == 0 and res["summary"]["초안에서 바뀜"] == 0
    chart = [x for x in res["items"] if x["column"].startswith("차트")]
    assert {x["what"] for x in chart} == {"C05 평균", "C10 평균"}
    assert all(x["status"] == "일치" for x in chart)


def test_display_precision_tolerance():
    from labtrace.audit import _same
    assert _same("12.0", 12.04, "mean") and not _same("12.0", 12.06, "mean")
    assert _same("12", 12.4, "mean") and not _same("12", 12.6, "mean")
    assert _same("183.5", 183.5, "mean")
    assert not _same("3", 3.4, "n_batches")            # 개수는 정확히
    assert not _same("2.0", None, "between_sd")        # 추정 불가와는 같다고 하지 않음
    assert _same("A1", "A1", "batch_id") and not _same("A2", "A1", "batch_id")


def test_draft_only_number_detected(demo):
    """승인 전 초안 숫자가 발표에 먼저 들어간 경우 → '초안과 일치'."""
    from labtrace import audit
    from labtrace.audit import _judge
    ref = {"approved": {"id": "v1", "f": {("group", "A", "n_batches"): 3}},
           "draft": {"id": "v2", "f": {("group", "A", "n_batches"): 1}}}
    assert _judge(ref, ("group", "A", "n_batches"), "1")[0] == "초안과 일치"
    assert _judge(ref, ("group", "A", "n_batches"), "2")[0] == "불일치"
    assert _judge(ref, ("group", "A", "n_batches"), "3")[0] == "초안에서 바뀜"


def test_audit_reads_only(demo):
    """대조는 어떤 파일도, 버전도 바꾸지 않는다."""
    from labtrace import audit
    from labtrace.library import file_record
    files = [file_record(demo, r["id"])["full"] for r in demo.q("SELECT id FROM ext_files WHERE status='색인됨'")]
    before = {p: Path(p).read_bytes() for p in files}
    vers = [dict(r) for r in demo.q("SELECT * FROM versions ORDER BY id")]
    audit.audit(demo)
    assert {p: Path(p).read_bytes() for p in files} == before
    assert [dict(r) for r in demo.q("SELECT * FROM versions ORDER BY id")] == vers


def test_agent_intent_and_app_list(demo):
    from labtrace import agent, app
    vb = agent.build_vocab(demo)
    for q in ["숫자 맞는지 확인해줘", "PPT 숫자 대조", "교차 검증 해줘", "불일치 점검"]:
        assert agent.parse(q, vb).tool == "audit_numbers", q
    assert agent.parse("쿠키 실험 숫자 대조", vb).args == {"experiment": "cookie"}
    assert agent.parse("m2 어디 있었지?", vb).tool == "find"
    assert agent.parse("m2 잘못됐는데 어디 고쳐야 해?", vb).tool == "where_to_fix"
    r = app.ask(demo, "숫자 맞는지 확인해줘")
    assert r["mode"] == "list" and r["audit"]["불일치"] == 1
    first = r["items"][0]
    assert first["group"] == "불일치" and first["role"].startswith("⚠") and "t=file" in first["pv"]


def test_mcp_tool_respects_allow(demo):
    from labtrace.mcp_server import Server
    s = Server(demo, allow_exps=["gel"])
    res = s.call({"name": "audit_numbers", "arguments": {}})
    assert not res.get("isError")
    st = res["structuredContent"]
    assert st["experiments"] == ["gel"] and all(x["exp"] == "gel" for x in st["items"])
    bad = s.call({"name": "audit_numbers", "arguments": {"experiment": "cookie"}})
    assert bad.get("isError")
