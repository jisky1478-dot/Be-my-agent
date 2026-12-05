"""기존 폴더 색인(엑셀 원자료·랩미팅 PPT) 시험. 원본 fixture는 tmp로 복사해서 쓴다."""
import hashlib
import os
import shutil
import time
from datetime import date

import pytest

from labtrace import brief, folder_index, locate, search
from labtrace.folder_index import read_pptx, read_xlsx, search_chunks

from conftest import FX

SAMPLE = FX / "folder_sample"
COOKIE_X = "2026-11_쿠키/쿠키경도_원자료_20261127.xlsx"
GEL_X = "2026-11_겔/겔강도_TA_261120.xlsx"
PPT = "랩미팅/261201_랩미팅_연구자1.pptx"


def snapshot(folder):
    return {p.relative_to(folder).as_posix(): (hashlib.sha256(p.read_bytes()).hexdigest(), p.stat().st_mtime)
            for p in folder.rglob("*") if p.is_file()}


@pytest.fixture
def folder(tmp_path):
    d = tmp_path / "연구실폴더"
    shutil.copytree(SAMPLE, d)
    return d


@pytest.fixture
def indexed(home, folder):
    folder_index.add_source(home, folder, "cookie")
    rep = folder_index.scan(home)
    return home, folder, rep


def test_xlsx_parsing_dates_formulas_headers():
    ch = read_xlsx(SAMPLE / COOKIE_X)
    assert ch[0]["loc"] == "시트 '원자료' · 1행(열 이름)"
    assert ch[2] == {"loc": "시트 '원자료' · 3행",
                     "text": "측정ID: m2 | 배합: A | 제조배치: A2 | 경도(N): 12 | 측정일: 2026-11-27"}
    summary = [c["text"] for c in ch if "요약" in c["loc"]]
    assert "배합: A | 평균 경도(N): 12 | 측정 수: 3" in summary          # 수식 캐시값


def test_formula_without_cached_value_is_not_guessed(tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook(); ws = wb.active
    ws.append(["x", "평균"]); ws.append([1, "=AVERAGE(A2:A2)"])
    p = tmp_path / "f.xlsx"; wb.save(p)                                   # openpyxl은 계산값을 저장하지 않음
    texts = " ".join(c["text"] for c in read_xlsx(p))
    assert "(수식 =AVERAGE(A2:A2), 계산값 없음)" in texts


def test_pptx_parsing_table_notes_chart():
    ch = {c["loc"]: c["text"] for c in read_pptx(SAMPLE / PPT)}
    assert "표: A | 12.0 | 3 | 3" in ch["슬라이드 2 '쿠키 경도 결과'"]
    assert ch["슬라이드 2 발표자 노트"].startswith("m2 값 재확인 필요")
    assert "계열 겔 강도(g): 183.5, 339.75" in ch["슬라이드 4 '겔 강도 농도별'"]


def test_scan_report_and_statuses(indexed):
    home, folder, rep = indexed
    assert sorted(rep["new"]) == sorted([COOKIE_X, GEL_X, PPT])
    assert rep["unsupported"] == ["랩미팅/2019_옛발표.ppt"]
    assert len(rep["failed"]) == 1 and "깨진파일.xlsx" in rep["failed"][0]
    assert rep["skipped"] == 1                                            # ~$ 잠금 파일
    st = {f["relpath"]: f["status"] for f in folder_index.list_sources(home)[0]["files"]}
    assert st["랩미팅/2019_옛발표.ppt"] == "미지원 형식" and st["2026-11_겔/깨진파일.xlsx"] == "읽기 실패"


def test_source_folder_is_never_modified(home, folder):
    before = snapshot(folder)
    folder_index.add_source(home, folder)
    folder_index.scan(home); folder_index.scan(home)
    search.search(home, "m2"); locate.locate(home, row="m2")
    assert snapshot(folder) == before


def test_find_in_folder_files_with_location_and_date(indexed):
    home, folder, _ = indexed
    r = search.search(home, "재확인")
    d = r["results"][0]
    assert d["kind"] == "PPT" and d["where"] == f"{PPT} · 슬라이드 2 발표자 노트"
    assert d["path"] == str(folder / PPT) and d["role"] == "폴더 자료"
    rows = search.search(home, "m2", kinds=["엑셀"])["results"]
    assert [x["where"] for x in rows] == [f"{COOKIE_X} · 시트 '원자료' · 3행"]
    assert search.search(home, "프로브", kinds=["엑셀"], since="2026-11-25")["count"] == 1   # 파일명 날짜 20261127
    assert search.search(home, "프로브", kinds=["엑셀"], until="2026-11-21")["count"] == 1   # 261120
    assert search.search(home, "쿠키경도", kinds=["엑셀"])["count"] >= 1                     # 파일 이름으로도 찾음


def test_incremental_rescan_changed_and_removed(indexed):
    home, folder, _ = indexed
    rep = folder_index.scan(home)
    assert rep["new"] == [] and rep["updated"] == [] and rep["unchanged"] == 5
    shutil.copyfile(folder / GEL_X, folder / COOKIE_X)                   # 내용 변경
    os.utime(folder / COOKIE_X, (time.time() + 5, time.time() + 5))
    (folder / PPT).unlink()                                               # 삭제
    rep = folder_index.scan(home)
    assert rep["updated"] == [COOKIE_X] and rep["removed"] == [PPT]
    assert search.search(home, "m2", kinds=["엑셀"])["count"] == 0
    assert search.search(home, "재확인", kinds=["PPT"])["count"] == 0      # 삭제된 파일은 검색 제외
    files = {f["relpath"]: f for f in folder_index.list_sources(home)[0]["files"]}
    assert files[PPT]["status"] == "삭제됨"                                 # 기록은 보존


def test_stale_result_is_flagged_without_rescan(indexed):
    home, folder, _ = indexed
    p = folder / COOKIE_X
    os.utime(p, (time.time() + 60, time.time() + 60))
    d = search.search(home, "m2", kinds=["엑셀"])["results"][0]
    assert "⚠색인 후 변경됨" in d["role"]
    p.unlink()
    d = search.search(home, "m2", kinds=["엑셀"])["results"][0]
    assert "⚠파일 없음" in d["role"]


def test_where_includes_folder_files_as_manual_fix(scenario, folder):
    folder_index.add_source(scenario, folder, "cookie")
    folder_index.scan(scenario)
    res = locate.locate(scenario, row="m2")
    wh = {d["where"] for d in res["external"]}
    assert f"{PPT} · 슬라이드 2 발표자 노트" in wh
    assert f"{COOKIE_X} · 시트 '원자료' · 3행" in wh
    assert "자동 갱신되지 않습니다" in locate.to_text(res)


def test_exact_token_match(home):
    folder_index.init(home)
    home.x("INSERT INTO sources(id,path) VALUES(99,'/nonexistent')")
    home.x("INSERT INTO ext_files(id,source_id,relpath,kind,size,mtime,status,date_hint) VALUES(99,99,'x.xlsx','엑셀',0,0,'색인됨','2026-01-01')")
    for i, t in enumerate(["측정ID: m20 | 값 1", "측정ID: m2 | 값 2"]):
        home.x("INSERT INTO ext_chunks VALUES(99,?,?,?,?)", (i, f"행 {i}", t, t.lower()))
    assert [d["text"] for d in search_chunks(home, ["m2"], exact_tokens=True)] == ["측정ID: m2 | 값 2"]
    assert len(search_chunks(home, ["m2"])) == 2


def test_brief_lists_linked_folder_files(indexed):
    home, folder, _ = indexed
    md = brief.experiment_brief(home, "cookie", date(2026, 12, 7))["markdown"]
    assert "관련 폴더 자료" in md and PPT in md and "미지원 형식" in md


def test_refuses_home_folder(home):
    with pytest.raises(ValueError):
        folder_index.add_source(home, home.path / "published")
