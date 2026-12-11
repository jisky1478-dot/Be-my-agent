"""배포·심사용 합성 데모 데이터 프리로드 모듈.

서버 기동 시 홈 디렉터리가 비어 있으면 두 실험(cookie: v1 승인 → v2 정정 초안, gel: g1 승인)과
폴더 자료(엑셀 원자료 · 랩미팅 PPT · 실험 노트/발표 PDF)를 멱등(idempotent)하게 구축·색인한다.
심사위원이 엔드포인트에 처음 접속하거나 재시작된 컨테이너에 요청을 보내도 항상 동일한 데모 상태가 준비된다.
"""
from __future__ import annotations

import json
import os
import shutil
from pathlib import Path

from . import experiments, folder_index, schedule, versions
from .db import Home
from .rawstore import import_raw
from .util import today

DEMO_DEFAULT_NOW = "2026-12-07T10:00:00"


def find_fixtures() -> Path:
    """설치 형태(editable, 컨테이너 /app/fixtures, 현재 작업 디렉터리)에 관계없이 fixtures 경로를 찾는다."""
    candidates = []
    if os.environ.get("LABTRACE_FIXTURES"):
        candidates.append(Path(os.environ["LABTRACE_FIXTURES"]))
    candidates.append(Path(__file__).resolve().parent.parent / "fixtures")
    candidates.append(Path.cwd() / "fixtures")
    for p in candidates:
        if (p / "design.json").is_file():
            return p.resolve()
    raise FileNotFoundError(
        "합성 데모 자료(fixtures/)를 찾을 수 없습니다. LABTRACE_FIXTURES 환경변수나 저장소 루트에서 실행하세요."
    )


def ensure_demo(home: Home, pin_demo_clock: bool = True) -> dict:
    """홈에 데모 데이터가 없으면 구축·색인하고, 이미 있으면 건너뛴다(멱등).

    pin_demo_clock=True 이고 LABTRACE_NOW가 설정되지 않은 경우, 심사 기간(12/15~12/18)에도
    기획서·시연 영상과 동일한 주간 일정/브리핑 결과가 재현되도록 기준 시각(2026-12-07T10:00:00)을 기본 고정한다.
    """
    if pin_demo_clock and not os.environ.get("LABTRACE_NOW"):
        os.environ["LABTRACE_NOW"] = DEMO_DEFAULT_NOW

    existing = {e["id"] for e in experiments.list_experiments(home)}
    if {"cookie", "gel"} <= existing:
        stats = home.one("SELECT COUNT(*) AS n FROM ext_files WHERE status='색인됨'")
        return {"created": False, "experiments": sorted(existing), "indexed_files": stats["n"] or 0}

    fx = find_fixtures()
    load = lambda name: json.loads((fx / name).read_text("utf-8"))

    # 실험 1: 쿠키 경도 (v1 승인·발행 → v2 정정 초안)
    if "cookie" not in existing:
        versions.set_design(home, "cookie", load("design.json"), "연구자1")
        schedule.load_tasks(home, "cookie", load("tasks.json"))
        raw1 = import_raw(home, fx / "cookie_hardness_v1.csv", "연구자1")
        versions.create(home, "cookie", "v1", raw1, "연구자1")
        versions.set_interpretation(
            home, "v1", "main", "B의 경도가 A보다 높은 경향으로 보인다(합성 데이터, 연구자 해석).", "연구자1"
        )
        versions.approve(home, "v1", by="연구자1(데모 시나리오 승인)", confirm=True)
        versions.propose(
            home, "v1", "v2", by="연구자1",
            reason="m2·m3도 A1의 반복 측정이었음을 연구자가 확인",
            corrections=[("m2", "batch_id", "A1"), ("m3", "batch_id", "A1")],
        )
        versions.render_draft(home, "v2")

    # 실험 2: 한천 겔 강도 (g1 승인·발행)
    if "gel" not in existing:
        versions.set_design(home, "gel", load("design_gel.json"), "연구자1")
        schedule.load_tasks(home, "gel", load("tasks_gel.json"))
        raw2 = import_raw(home, fx / "gel_strength.csv", "연구자1")
        versions.create(home, "gel", "g1", raw2, "연구자1")
        versions.approve(home, "g1", by="연구자1(데모 시나리오 승인)", confirm=True)

    schedule.run_notifications(home, today())

    # 폴더 자료(엑셀·PPT·PDF): 컨테이너 볼륨/권한 제약이 없도록 홈 내부 library/_demo 에 복사 후 색인
    demo_lib = home.path / "library" / "_demo"
    if not demo_lib.exists():
        shutil.copytree(fx / "folder_sample", demo_lib)
    if not (demo_lib / "PDF자료").exists():
        shutil.copytree(fx / "pdf" / "demo", demo_lib / "PDF자료")
    summ = demo_lib / "2026-11_쿠키" / "쿠키경도_정리본_20261203.xlsx"  # 숫자 대조 데모: m4 옮겨 적기 오류(합성)
    if not summ.exists() and (fx / "audit_demo" / summ.name).exists():
        shutil.copy2(fx / "audit_demo" / summ.name, summ)

    folder_index.add_source(home, demo_lib / "2026-11_쿠키", "cookie", managed=True)
    folder_index.add_source(home, demo_lib / "2026-11_겔", "gel", managed=True)
    folder_index.add_source(home, demo_lib / "랩미팅", None, managed=True)
    folder_index.add_source(home, demo_lib / "PDF자료", None, managed=True)
    rep = folder_index.scan(home)

    stats = home.one("SELECT COUNT(*) AS n FROM ext_files WHERE status='색인됨'")
    return {
        "created": True,
        "experiments": [e["id"] for e in experiments.list_experiments(home)],
        "indexed_files": stats["n"] or 0,
        "scan_report": rep,
    }
