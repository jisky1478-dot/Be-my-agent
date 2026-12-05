"""명령줄 인터페이스. 예: python -m labtrace --home labhome demo"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import date
from pathlib import Path

from . import design as design_mod, impact, schedule, versions
from .db import Home
from .rawstore import import_raw, verify_raw

ROOT = Path(__file__).resolve().parent.parent


def _p(obj):
    print(json.dumps(obj, ensure_ascii=False, indent=2) if not isinstance(obj, str) else obj)


def cmd_demo(home: Home, args):
    """고정 합격 시험 시나리오: v1 승인·발행 → v2 정정 초안 → 영향 지도."""
    fx = ROOT / "fixtures"
    versions.set_design(home, json.loads((fx / "design.json").read_text("utf-8")), "연구자1")
    schedule.load_tasks(home, json.loads((fx / "tasks.json").read_text("utf-8")))
    raw = import_raw(home, fx / "cookie_hardness_v1.csv", "연구자1")
    versions.create(home, "v1", raw, "연구자1")
    versions.set_interpretation(home, "v1", "main", "B의 경도가 A보다 높은 경향으로 보인다(합성 데이터, 연구자 해석).", "연구자1")
    print("설계 점검:", design_mod.check(versions.get_design(home)) or "질문 없음")
    print("알림:", [n["message"] for n in schedule.run_notifications(home, date(2026, 12, 7))["open"]])
    out = versions.approve(home, "v1", by="연구자1(데모 시나리오 승인)", confirm=True)
    print("v1 승인·발행:", out)
    versions.propose(home, "v1", "v2", by="연구자1",
                     reason="m2·m3도 A1의 반복 측정이었음을 연구자가 확인",
                     corrections=[("m2", "batch_id", "A1"), ("m3", "batch_id", "A1")])
    print("v2 초안:", versions.render_draft(home, "v2"))
    im = impact.compute(home, "v1", "v2")
    (home.path / "impact_v1_v2.json").write_text(json.dumps(im, ensure_ascii=False, indent=2), "utf-8")
    print(impact.to_text(im))


def main(argv=None):
    ap = argparse.ArgumentParser(prog="labtrace", description="연구실 실험·보고 추적 시제품(로컬 단일 사용자)")
    ap.add_argument("--home", default="labhome", help="작업 폴더(DB·원본·산출물)")
    sp = ap.add_subparsers(dest="cmd", required=True)
    sp.add_parser("demo", help="합격 시험 시나리오 실행")
    s = sp.add_parser("design", help="설계 카드 등록/점검"); s.add_argument("json", nargs="?"); s.add_argument("--by", default="연구자")
    s = sp.add_parser("tasks", help="진행표 등록/보기"); s.add_argument("json", nargs="?")
    s = sp.add_parser("task-update"); s.add_argument("id"); s.add_argument("--by", required=True)
    for f in ("status", "actual_start", "actual_end", "planned_end", "deviation"):
        s.add_argument(f"--{f.replace('_', '-')}", dest=f)
    s = sp.add_parser("notify", help="알림 갱신(중복 없음)"); s.add_argument("--today")
    s = sp.add_parser("import", help="CSV 원본 반입(읽기 전용 사본)"); s.add_argument("csv"); s.add_argument("--by", required=True)
    s = sp.add_parser("create", help="분석 버전 초안 생성"); s.add_argument("id"); s.add_argument("--raw", required=True); s.add_argument("--by", required=True)
    s = sp.add_parser("show", help="버전 결과·이슈"); s.add_argument("id")
    s = sp.add_parser("correct", help="초안 행 정정(사유 필수)"); s.add_argument("id"); s.add_argument("row")
    s.add_argument("field"); s.add_argument("to"); s.add_argument("--reason", required=True); s.add_argument("--by", required=True)
    s = sp.add_parser("exclude", help="초안 행 제외(사유 필수)"); s.add_argument("id"); s.add_argument("row")
    s.add_argument("--reason", required=True); s.add_argument("--by", required=True)
    s = sp.add_parser("interpret", help="연구자 해석/가설 입력"); s.add_argument("id"); s.add_argument("text")
    s.add_argument("--by", required=True); s.add_argument("--key", default="main"); s.add_argument("--label", default="연구자 해석")
    s = sp.add_parser("render", help="초안 산출물 생성"); s.add_argument("id")
    s = sp.add_parser("approve", help="연구자 승인→발행"); s.add_argument("id"); s.add_argument("--by", required=True); s.add_argument("--yes", action="store_true")
    s = sp.add_parser("propose", help="정정 초안 새 버전"); s.add_argument("base"); s.add_argument("new")
    s.add_argument("--by", required=True); s.add_argument("--reason", required=True)
    s.add_argument("--set", action="append", default=[], help="row.field=value 예: m2.batch_id=A1")
    s.add_argument("--exclude", action="append", default=[])
    s = sp.add_parser("impact", help="수정 영향 지도"); s.add_argument("base"); s.add_argument("new"); s.add_argument("--json", action="store_true")
    s = sp.add_parser("verify", help="원본·승인본 무결성")
    s = sp.add_parser("reproduce", help="승인본 재현 검증"); s.add_argument("id")
    s = sp.add_parser("serve", help="웹 UI"); s.add_argument("--port", type=int, default=8765)
    a = ap.parse_args(argv)
    home = Home(a.home)
    try:
        if a.cmd == "demo":
            cmd_demo(home, a)
        elif a.cmd == "design":
            if a.json:
                versions.set_design(home, json.loads(Path(a.json).read_text("utf-8")), a.by)
            _p({"design": versions.get_design(home), "questions": design_mod.check(versions.get_design(home))})
        elif a.cmd == "tasks":
            if a.json:
                schedule.load_tasks(home, json.loads(Path(a.json).read_text("utf-8")))
            for t in schedule.list_tasks(home):
                print(f"{t['id']:4} {t['name']:16} 예정 {t['planned_start']}~{t['planned_end']} 실제 {t['actual_start'] or '—'}~{t['actual_end'] or '—'} "
                      f"{schedule.display_status(t)} 선행 {','.join(t['predecessors']) or '—'} 담당 {t['assignee']}")
        elif a.cmd == "task-update":
            ch = {k: getattr(a, k) for k in ("status", "actual_start", "actual_end", "planned_end", "deviation") if getattr(a, k) is not None}
            schedule.update_task(home, a.id, a.by, **ch)
            _p(schedule.run_notifications(home))
        elif a.cmd == "notify":
            _p(schedule.run_notifications(home, date.fromisoformat(a.today) if a.today else None))
        elif a.cmd == "import":
            print(import_raw(home, a.csv, a.by))
        elif a.cmd == "create":
            versions.create(home, a.id, a.raw, a.by); print(f"{a.id} 초안 생성")
        elif a.cmd == "show":
            ctx = versions.context(home, a.id)
            r = ctx["result"]
            _p({"status": ctx["version"]["status"], "blocking": r["held_out"], "notes": r["notes"], "excluded": r["excluded"],
                "groups": {g: {k: v[k] for k in ("n_batches", "n_meas", "mean", "between_sd", "between_sd_status")} for g, v in r["groups"].items()}})
        elif a.cmd == "correct":
            versions.add_correction(home, a.id, a.row, a.field, a.to, a.reason, a.by)
        elif a.cmd == "exclude":
            versions.add_exclusion(home, a.id, a.row, a.reason, a.by)
        elif a.cmd == "interpret":
            versions.set_interpretation(home, a.id, a.key, a.text, a.by, a.label)
        elif a.cmd == "render":
            print(versions.render_draft(home, a.id))
        elif a.cmd == "approve":
            print(versions.approve(home, a.id, a.by, confirm=a.yes))
        elif a.cmd == "propose":
            corr = []
            for s_ in a.set:
                lhs, val = s_.split("=", 1); row, field = lhs.rsplit(".", 1); corr.append((row, field, val))
            versions.propose(home, a.base, a.new, a.by, a.reason, corr, a.exclude)
            print(f"{a.new} 초안 생성(검토 전)")
        elif a.cmd == "impact":
            im = impact.compute(home, a.base, a.new)
            _p(im if a.json else impact.to_text(im))
        elif a.cmd == "verify":
            ok = True
            for r in home.q("SELECT id FROM raw_files"):
                v = verify_raw(home, r["id"]); ok &= v["ok"]; print(f"원본 {r['id']}: {v['status']} {v['reason']}")
            for v in versions.list_versions(home):
                if v["status"] == "approved":
                    p = versions.verify_published(home, v["id"]); ok &= p["ok"]; print(f"승인본 {v['id']}: {p['status']} {p['reason']}")
            return 0 if ok else 2
        elif a.cmd == "reproduce":
            r = versions.reproduce(home, a.id); _p(r); return 0 if r["ok"] else 2
        elif a.cmd == "serve":
            from .web import serve
            serve(home, a.port)
    except (versions.ApprovalError, ValueError, KeyError) as e:
        print(f"거부됨: {e}", file=sys.stderr)
        return 1
    except Exception as e:  # VerificationError 등
        if e.__class__.__name__ == "VerificationError":
            print(str(e), file=sys.stderr); return 2
        raise
    return 0
