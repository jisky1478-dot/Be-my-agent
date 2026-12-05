"""추가 실패 시험: 단위 없음·빈칸·무단 제외·중복 알림·원본 변조/삭제·미완료 주간."""
import os
from datetime import date

import pytest

from labtrace import schedule, versions
from labtrace.rawstore import VerificationError, import_raw, verify_raw

from conftest import FX


@pytest.fixture
def dirty(home):
    raw = import_raw(home, FX / "cookie_hardness_dirty.csv", "연구자1")
    versions.create(home, "cookie", "d1", raw, "연구자1")
    return home


def _row(ctx, ref):
    return next(r for r in ctx["rows"] if r["row_ref"] == ref)


def test_unitless_row_not_silently_included(dirty):
    ctx = versions.context(dirty, "d1")
    r = _row(ctx, "m7")
    assert r["status"] == "held_out" and "missing_unit" in r["issues"]
    assert "m7" not in [p["row_ref"] for p in ctx["result"]["groups"]["B"]["points"]]
    assert any(h["row_ref"] == "m7" and "단위 없음" in h["issues"] for h in ctx["result"]["held_out"])


def test_blank_is_not_zero(dirty):
    ctx = versions.context(dirty, "d1")
    r = _row(ctx, "m8")
    assert r["value_num"] is None and r["status"] == "held_out"
    assert 0.0 not in [p["value"] for g in ctx["result"]["groups"].values() for p in g["points"]]


def test_no_exclusion_without_user_and_blocks_approval(dirty):
    ctx = versions.context(dirty, "d1")
    assert not ctx["result"]["excluded"]                 # 아무것도 자동 제외 안 됨
    assert {h["row_ref"] for h in ctx["result"]["held_out"]} == {"m7", "m8", "m9"}
    assert not ctx["result"]["complete"]
    with pytest.raises(versions.ApprovalError):
        versions.approve(dirty, "d1", "연구자1", confirm=True)
    with pytest.raises(ValueError):                       # 사유 없는 제외 거부
        versions.add_exclusion(dirty, "d1", "m8", "", "연구자1")
    # 연구자가 사유와 함께 처리하면 승인 가능
    versions.add_correction(dirty, "d1", "m7", "unit", "N", "측정기 기본 단위 N 확인", "연구자1")
    versions.add_exclusion(dirty, "d1", "m8", "측정 실패(기록지 확인)", "연구자1")
    versions.add_exclusion(dirty, "d1", "m9", "배치 라벨 분실", "연구자1")
    ctx = versions.context(dirty, "d1")
    assert ctx["result"]["complete"] and len(ctx["result"]["excluded"]) == 2
    versions.approve(dirty, "d1", "연구자1", confirm=True)


def test_duplicate_candidate_flagged_not_removed(dirty):
    ctx = versions.context(dirty, "d1")
    assert {n["row_ref"] for n in ctx["result"]["notes"]} == {"m5", "m10"}
    assert _row(ctx, "m10")["status"] == "included"


def test_incomplete_week_still_outputs_missing_and_decisions(dirty):
    d = versions.render_draft(dirty, "d1")
    html = (d / "report.html").read_text("utf-8")
    assert "결과 미확정" in html and "없는 것" in html and "결정 요청" in html
    assert not (d / "figure1.svg").exists()
    from pptx import Presentation
    assert len(Presentation(str(d / "deck.pptx")).slides) == 5


def test_no_duplicate_notifications_and_stale_cleared(home):
    on = date(2026, 12, 7)
    a = schedule.run_notifications(home, on)
    b = schedule.run_notifications(home, on)
    assert len(a["created"]) == 1 and b["created"] == [] and len(b["open"]) == 1
    n_rows = home.one("SELECT COUNT(*) c FROM notifications")["c"]
    assert n_rows == 1
    # 기한 변경 → 낡은 알림 해제, 새 조건이면 새 알림 1개
    schedule.update_task(home, "cookie", "T3", "연구자1", planned_end="2026-12-07")
    c = schedule.run_notifications(home, on)
    assert len(c["resolved"]) == 1 and len(c["created"]) == 1 and len(c["open"]) == 1
    # 완료 → 해제
    schedule.update_task(home, "cookie", "T3", "연구자1", status="완료", actual_end="2026-12-07")
    d = schedule.run_notifications(home, on)
    assert d["open"] == [] and len(d["resolved"]) == 1


def test_overdue_is_not_done(home):
    t = next(t for t in schedule.list_tasks(home) if t["id"] == "T3")
    assert schedule.display_status(t, date(2026, 12, 7)) == "진행 (기한 경과)"


def test_no_notification_when_not_affecting_meeting(home):
    assert schedule.run_notifications(home, date(2026, 12, 1))["open"] == []  # 기한 전·회의 멀음


def test_raw_changed_or_missing_is_verification_failure(home):
    raw = import_raw(home, FX / "cookie_hardness_v1.csv", "연구자1")
    versions.create(home, "cookie", "v1", raw, "연구자1")
    p = home.path / home.one("SELECT stored_path FROM raw_files WHERE id=?", (raw,))["stored_path"]
    assert os.stat(p).st_mode & 0o222 == 0                 # 읽기 전용
    os.chmod(p, 0o644)
    p.write_text(p.read_text() + "m11,A,A1,99,N\n")
    v = verify_raw(home, raw)
    assert v["status"] == "검증 실패" and "바뀜" in v["reason"]
    with pytest.raises(VerificationError):
        versions.context(home, "v1")
    p.unlink()
    v = verify_raw(home, raw)
    assert v["status"] == "검증 실패" and "없어짐" in v["reason"]
    with pytest.raises(versions.ApprovalError):
        versions.approve(home, "v1", "연구자1", confirm=True)


def test_reproduce_fails_if_raw_tampered_after_approval(home):
    raw = import_raw(home, FX / "cookie_hardness_v1.csv", "연구자1")
    versions.create(home, "cookie", "v1", raw, "연구자1")
    versions.approve(home, "v1", "연구자1", confirm=True)
    p = home.path / home.one("SELECT stored_path FROM raw_files WHERE id=?", (raw,))["stored_path"]
    os.chmod(p, 0o644); p.write_text("tampered")
    assert versions.reproduce(home, "v1")["status"] == "검증 실패"


def test_design_card_questions():
    from labtrace.design import check
    qs = check({"question": "q", "groups": ["A", "B"], "response": {"name": "경도"},
                "planned_batches": [{"batch_id": "A1", "formulation": "A", "production_date": "d1"},
                                    {"batch_id": "B1", "formulation": "B", "production_date": "d2"}]})
    s = " ".join(qs)
    assert "독립 실험 단위" in s and "단위가 없습니다" in s and "뒤섞여" in s and "추정할 수 없습니다" in s


def test_experimental_unit_missing_not_inferred(home):
    d = versions.get_design(home, "cookie"); d["experimental_unit"] = None
    versions.set_design(home, "cookie", d, "연구자1")
    raw = import_raw(home, FX / "cookie_hardness_v1.csv", "연구자1")
    versions.create(home, "cookie", "u1", raw, "연구자1")
    txt = " ".join(e["text"] for e in versions.context(home, "u1")["elements"])
    assert "실험 단위 미확정" in txt and "표본수(n)는 정의하지 않음" in txt


def test_wrong_format_rejected(home, tmp_path):
    from labtrace.dataset import FormatError
    p = tmp_path / "bad.csv"; p.write_text("m1,A,A1,10\n")
    raw = import_raw(home, p, "연구자1")
    versions.create(home, "cookie", "b1", raw, "연구자1")
    with pytest.raises(FormatError):
        versions.context(home, "b1")
