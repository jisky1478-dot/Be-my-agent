"""캘린더 API · 구간 내용 정리(문서 요지·날짜 기준·확인할 점) 검증 (v0.9)."""
import pytest

from conftest import FX


@pytest.fixture
def lib(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace import folder_index
    from labtrace.db import Home
    h = Home(tmp_path / "h")
    sid = folder_index.add_source(h, FX / "folder_sample")
    folder_index.scan(h, sid)
    pdf_sid = folder_index.add_source(h, FX / "pdf" / "demo")
    folder_index.scan(h, pdf_sid)
    return h


def test_date_basis():
    from labtrace.folder_index import date_basis
    assert date_basis("a/쿠키_20261127.xlsx") == "파일명" and date_basis("261201_랩미팅.pptx") == "파일명"
    assert date_basis("깨진파일.xlsx") == "수정일" and date_basis("x_20261340.pdf") == "수정일"


def test_calendar_month_and_day(lib):
    from labtrace import app
    c = app.calendar_month(lib, {"ym": "2026-11"})
    assert c["ym"] == "2026-11" and c["n_days"] == 30 and c["first_weekday"] == 6   # 2026-11-01은 일요일
    assert c["days"]["2026-11-18"]["kinds"] == {"PDF": 1}
    assert c["days"]["2026-11-27"]["kinds"] == {"엑셀": 1}
    assert "2026-11" in c["months"]
    d = app.day_files(lib, {"from": "2026-11-16", "to": "2026-11-30"})
    names = [x["title"] for x in d["items"]]
    assert "실험노트_한천겔_20261118.pdf" in names and "쿠키경도_원자료_20261127.xlsx" in names
    assert all("날짜 기준: 파일명" in x["loc"] for x in d["items"])
    with pytest.raises(ValueError):
        app.day_files(lib, {"date": "2026/11/18"})


def test_calendar_shows_unreadable_and_mtime_based(lib):
    from labtrace import app
    from datetime import datetime
    from labtrace.util import TZ
    broken = lib.one("SELECT date_hint FROM ext_files WHERE relpath LIKE '%깨진파일.xlsx'")["date_hint"]
    c = app.calendar_month(lib, {"ym": broken[:7]})
    assert c["days"][broken]["bad"] >= 1           # 읽지 못한 파일도 숨기지 않음
    items = app.day_files(lib, {"date": broken})["items"]
    bad = [x for x in items if x["title"] == "깨진파일.xlsx"][0]
    assert bad["pv"] == "" and "읽지 못함" in bad["role"] and "수정일" in bad["loc"]


def test_period_digest_structure(lib):
    from datetime import date
    from labtrace import brief
    b = brief.period_content_brief(lib, date(2026, 11, 1), date(2026, 12, 31))
    md = b["markdown"]
    assert "**한눈에 보기**" in md and "## 1. 날짜별 흐름과 문서 요지" in md
    assert "### 2026-11-18 (수)" in md and "### 2026-12-01 (화)" in md
    # PPT: 슬라이드 제목 흐름, 엑셀: 코드가 계산한 숫자 열 통계, PDF: 신호어 문장 원문 발췌
    assert "흐름: 랩미팅 2026-12-01 → 쿠키 경도 결과" in md
    assert "[계산] 경도(N): 10~19 (평균 14.5, n=6)" in md
    assert "프로브 교체" in md and "“" in md
    assert "여러 문서에 함께 나온 주제" in md
    assert "## 확인할 점" in md and "깨진파일.xlsx(읽기 실패)" in md
    assert "AI가 새로 쓴 요약이 아닙니다" in md
    assert all(c["role"].startswith("날짜 기준:") for c in b["citations"])


def test_period_numbering_has_no_gaps_with_keyword(lib):
    from datetime import date
    from labtrace import brief
    md = brief.period_content_brief(lib, date(2026, 11, 1), date(2026, 12, 31), query="프로브")["markdown"]
    heads = [ln for ln in md.splitlines() if ln[:3] in ("## ",) and ln[3:4].isdigit()]
    assert [h.split(".")[0] for h in heads] == [f"## {i}" for i in range(1, len(heads) + 1)]


def test_key_sentences_prefer_cues_and_skip_number_dumps():
    from labtrace import digest
    chunks = [{"loc": "4쪽", "text": "0 50 100 150 200 250 300 350 400 겔 강도(g)"},
              {"loc": "2쪽", "text": "표지입니다 · 측정 중 프로브 교체 후 기준선이 흔들려 재측정하였다."}]
    ks = digest.key_sentences(chunks, [], 3)
    assert ks == [("2쪽", "측정 중 프로브 교체 후 기준선이 흔들려 재측정하였다.")]


def test_excel_digest_stats():
    from labtrace import digest
    d = digest.excel_digest([
        {"loc": "시트 'A' · 1행(열 이름)", "text": "ID | 값(N)"},
        {"loc": "시트 'A' · 2행", "text": "ID: m1 | 값(N): 10"},
        {"loc": "시트 'A' · 3행", "text": "ID: m2 | 값(N): 1,000"},
    ])
    st = d["sheets"][0]["stats"][0]
    assert d["sheets"][0]["rows"] == 2 and st["col"] == "값(N)" and st["min"] == 10 and st["max"] == 1000
