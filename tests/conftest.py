import json
import os
import sys
from pathlib import Path

import pytest

# 기본 테스트는 오피스 엔진(LibreOffice) 변환을 끈다: 테스트마다 백그라운드 변환 프로세스가 뜨지 않게.
# 렌더링 자체는 tests/test_render.py가 엔진을 켜고 따로 검증한다.
os.environ.setdefault("LABTRACE_RENDERER", "off")

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
FX = ROOT / "fixtures"


@pytest.fixture
def home(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace import schedule, versions
    from labtrace.db import Home
    h = Home(tmp_path / "home")
    versions.set_design(h, "cookie", json.loads((FX / "design.json").read_text("utf-8")), "연구자1")
    schedule.load_tasks(h, "cookie", json.loads((FX / "tasks.json").read_text("utf-8")))
    yield h
    # 읽기 전용 산출물 정리 가능하게
    for root, dirs, files in os.walk(h.path):
        os.chmod(root, 0o755)
        for f in files:
            os.chmod(os.path.join(root, f), 0o644)


@pytest.fixture
def scenario(home):
    """v1 승인·발행 → v2 정정 초안"""
    from labtrace import versions
    from labtrace.rawstore import import_raw
    raw = import_raw(home, FX / "cookie_hardness_v1.csv", "연구자1")
    versions.create(home, "cookie", "v1", raw, "연구자1")
    versions.set_interpretation(home, "v1", "main", "B의 경도가 A보다 높은 경향으로 보인다.", "연구자1")
    versions.approve(home, "v1", "연구자1", confirm=True)
    versions.propose(home, "v1", "v2", "연구자1", "m2·m3도 A1의 반복 측정이었음을 연구자가 확인",
                     corrections=[("m2", "batch_id", "A1"), ("m3", "batch_id", "A1")])
    return home
