"""정체성 시험: 다시 찾기 · 고칠 곳 찾기 · 즉시 정리 (연구자의 시간 단축)."""
import json
import os
import threading
import urllib.parse
import urllib.request
from datetime import date

import pytest

from labtrace import brief, impact, locate, schedule, search, versions
from labtrace.rawstore import import_raw

from conftest import FX


@pytest.fixture
def lab(scenario):
    """쿠키(v1 승인 + v2 초안) + 겔(g1 승인) 두 실험."""
    h = scenario
    versions.set_design(h, "gel", json.loads((FX / "design_gel.json").read_text("utf-8")), "연구자1")
    schedule.load_tasks(h, "gel", json.loads((FX / "tasks_gel.json").read_text("utf-8")))
    raw = import_raw(h, FX / "gel_strength.csv", "연구자1")
    versions.create(h, "gel", "g1", raw, "연구자1")
    versions.approve(h, "g1", "연구자1", confirm=True)
    return h


# ---------- ① 다시 찾기 ----------

def test_find_row_across_versions_with_location(lab):
    res = search.search(lab, "m2")
    rows = [d for d in res["results"] if d["kind"] == "측정행" and d["row_ref"] == "m2"]
    assert {tuple(d["versions"]) for d in rows} == {("v1",), ("v2",)}   # 배치가 달라 별개 결과
    # m3 행도 정정 사유('m2·m3도 …')로 함께 찾아진다 — 하지만 정확 일치(m2)가 먼저
    first_row = next(d for d in res["results"] if d["kind"] == "측정행")
    assert first_row["row_ref"] == "m2"
    assert all(d["where"] == "원본 줄 3" for d in rows)
    assert res["results"][0]["kind"] in ("측정행", "문장")
    roles = {d["versions"][0]: d["role"] for d in rows}
    assert roles == {"v1": "최신 승인본", "v2": "초안(검토 전)"}


def test_find_merges_identical_content_across_versions(lab):
    res = search.search(lab, "m5")
    rows = [d for d in res["results"] if d["kind"] == "측정행"]
    assert len(rows) == 1 and rows[0]["versions"] == ["v1", "v2"]


def test_find_sentence_points_to_report_and_slide(lab):
    res = search.search(lab, "배치 간 변동 추정 불가")
    assert res["count"] >= 1
    d = res["results"][0]
    assert d["kind"] == "문장" and d["versions"] == ["v2"] and "슬라이드 4" in d["where"]
    assert d["path"].startswith("drafts/v2/report.html#limit.var.A")


def test_find_across_experiments_and_filters(lab):
    assert {d["exp"] for d in search.search(lab, "측정", limit=500)["results"]} >= {"gel", "cookie"}
    only = search.search(lab, "강도", exp="gel")
    assert {d["exp"] for d in only["results"]} == {"gel"}
    tasks = search.search(lab, "지연", kinds=["작업"])
    assert {d["exp"] for d in tasks["results"]} == {"cookie", "gel"}
    assert all(d["kind"] == "작업" for d in tasks["results"])
    assert search.search(lab, "프로브", since="2026-12-01", kinds=["작업"])["count"] == 0


def test_find_reason_of_correction(lab):
    res = search.search(lab, "반복 측정", kinds=["버전"])
    assert [d["versions"] for d in res["results"]] == [["v2"]]


def test_find_survives_tampered_raw(lab):
    p = lab.path / lab.one("SELECT stored_path FROM raw_files WHERE filename='gel_strength.csv'")["stored_path"]
    os.chmod(p, 0o644); p.write_text("tampered")
    res = search.search(lab, "검증 실패")
    assert any(d["exp"] == "gel" for d in res["results"])


# ---------- ② 고칠 곳 찾기 ----------

def test_where_row_lists_dependent_places_only(lab):
    res = locate.locate(lab, row="m2")
    v1 = next(h for h in res["hits"] if h["version"] == "v1")
    ids = {e["id"] for e in v1["elements"]}
    assert {"count.A", "mean.A", "fig.caption", "limit.var.A", "interp.main"} <= ids
    assert not ids & {"count.B", "mean.B", "limit.var.B", "design.question", "data.status"}
    assert v1["slides"] == [3, 4, 5] and v1["role"] == "최신 승인본"
    assert v1["files"]["exists"]
    assert all(h["experiment"] == "cookie" for h in res["hits"])


def test_where_batch(lab):
    res = locate.locate(lab, batch="C10-2")
    assert [h["version"] for h in res["hits"]] == ["g1"]
    ids = {e["id"] for e in res["hits"][0]["elements"]}
    assert "mean.C10" in ids and "mean.C05" not in ids


def test_whatif_matches_real_proposal_and_saves_nothing(lab):
    n_versions = lab.one("SELECT COUNT(*) c FROM versions")["c"]
    files_before = sorted(str(p) for p in lab.path.rglob("*") if p.is_file())
    im_hypo = impact.whatif(lab, "v1", corrections=[("m2", "batch_id", "A1"), ("m3", "batch_id", "A1")])
    assert lab.one("SELECT COUNT(*) c FROM versions")["c"] == n_versions
    assert sorted(str(p) for p in lab.path.rglob("*") if p.is_file()) == files_before
    im_real = impact.compute(lab, "v1", "v2")
    flag = lambda im: {e["id"] for e in im["elements"] if e["status"] != "영향 없음" and e["id"] != "data.corrections"}
    assert flag(im_hypo) == flag(im_real)


# ---------- ③ 즉시 정리 ----------

def test_experiment_brief(lab):
    b = brief.experiment_brief(lab, "cookie", date(2026, 12, 7))
    md = b["markdown"]
    assert "최신 승인본: v1" in md and "초안(검토 전): v2" in md
    assert "[직접 관찰] A: 평균 12.0 N · 독립 배치 3개 · 측정 3회" in md       # 승인본 기준 수치
    assert "A 독립 배치 수: 3 → 1" in md and "A 배치 간 SD: 2.0 → 추정 불가" in md
    assert "값은 같지만 근거" in md and "A 평균" in md
    assert "⚠기한 경과" in md and "T3" in md and "M1 랩미팅 발표 2026-12-08" in md
    assert "[연구자 해석]" in md
    assert "published/v1/deck.pptx" in md
    assert "유의하" not in md
    f = brief.save(lab, b)
    assert open(f["md"], encoding="utf-8").read().startswith("## 쿠키 경도 비교")


def test_brief_labels_draft_numbers_when_no_approval(home):
    raw = import_raw(home, FX / "cookie_hardness_v1.csv", "연구자1")
    versions.create(home, "cookie", "v1", raw, "연구자1")
    md = brief.experiment_brief(home, "cookie", date(2026, 12, 7))["markdown"]
    assert "승인본 없음" in md and "⚠초안·미승인 수치" in md


def test_brief_incomplete_experiment_says_what_is_missing(home):
    raw = import_raw(home, FX / "cookie_hardness_dirty.csv", "연구자1")
    versions.create(home, "cookie", "d1", raw, "연구자1")
    md = brief.experiment_brief(home, "cookie", date(2026, 12, 7))["markdown"]
    assert "결과 미확정" in md and "m7" in md and "보류 행 3개 처리" in md


def test_schedule_brief_week(lab):
    st, en = brief.week_range(date(2026, 12, 7), "this")
    assert (st, en) == (date(2026, 12, 7), date(2026, 12, 13))
    md = brief.schedule_brief(lab, st, en, date(2026, 12, 7))["markdown"]
    assert "쿠키 경도 비교" in md and "한천 겔 강도" in md
    assert "📅회의 M1 랩미팅 발표" in md and "📅회의 M1 중간 보고" in md
    assert "T3 데이터 검토·승인(v1)" in md and "기한 경과" in md     # 기간 밖이어도 기한 경과는 포함
    assert "배치 제조(A1–B3)" not in md                                # 완료·기간 밖 작업은 제외


def test_task_ids_isolated_per_experiment(lab):
    schedule.update_task(lab, "gel", "T3", "연구자1", status="진행")
    assert next(t for t in schedule.list_tasks(lab, "cookie") if t["id"] == "T3")["name"] == "데이터 검토·승인(v1)"
    assert next(t for t in schedule.list_tasks(lab, "gel") if t["id"] == "T3")["status"] == "진행"
    schedule.run_notifications(lab, date(2026, 12, 9))
    keys = [n["dedupe_key"] for n in schedule.open_notifications(lab)]
    assert any(k.startswith("cookie:") for k in keys) and any(k.startswith("gel:") for k in keys)


def test_web_routes(lab):
    from http.server import HTTPServer
    from labtrace.web import H
    H.home = lab
    srv = HTTPServer(("127.0.0.1", 0), H)
    th = threading.Thread(target=srv.serve_forever, daemon=True); th.start()
    base = f"http://127.0.0.1:{srv.server_port}"
    try:
        for path in ["/", "/exp/cookie", "/versions", "/version/v2", "/impact?base=v1&new=v2",
                     "/search?q=" + urllib.parse.quote("m2"), "/brief?exp=cookie", "/brief?week=this", "/where?row=m2", "/sources"]:
            with urllib.request.urlopen(base + path) as r:
                assert r.status == 200, path
                body = r.read().decode("utf-8")
                assert "오류" not in body[:300], path
    finally:
        srv.shutdown()
