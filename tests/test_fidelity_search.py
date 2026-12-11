"""v0.9.4: 원본 그대로 보이기(엑셀 숫자 서식) · 큰 시트 빠른 미리 보기 · 띄어쓰기/단위 기호 검색 · 색인 DB 크기."""
import os
from datetime import date
from pathlib import Path

import pytest

openpyxl = pytest.importorskip("openpyxl")


@pytest.fixture
def home(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace.db import Home
    return Home(tmp_path / "h")


def _xlsx(path, rows, fmts=None):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "원자료"
    for r in rows:
        ws.append(r)
    for (rr, cc), f in (fmts or {}).items():
        ws.cell(rr, cc).number_format = f
    wb.save(path)
    return path


@pytest.mark.parametrize("raw,code,shown", [
    ("12", "0.0", "12.0"), ("3.14159", "0.00", "3.14"), ("0.153", "0.0%", "15.3%"), ("0.5", "0%", "50%"),
    ("1234567", "#,##0", "1,234,567"), ("1234.5", "#,##0.00", "1,234.50"), ("15", "General", "15"),
    ("0.375", "General", "0.375"), ("12345", "0.00E+00", "1.23E+04"), ("16.25", '0.0"N"', "16.3N"),
    ("-3", "#,##0;(#,##0)", "(3)"), ("7", "[Red]0.00", "7.00"),
])
def test_number_format_like_excel(raw, code, shown):
    from labtrace.folder_index import _apply_numfmt
    assert _apply_numfmt(raw, code) == shown


def test_unknown_format_falls_back_to_value():
    from labtrace.folder_index import _apply_numfmt
    assert _apply_numfmt("0.375", "# ?/?") in ("0.375", "0")   # 분수 등 모르는 형식은 꾸며내지 않음
    assert _apply_numfmt("abc", "0.0") == "abc"


def test_indexed_and_preview_text_uses_display_format(home, tmp_path):
    from labtrace import library, preview
    p = _xlsx(tmp_path / "f.xlsx", [["항목", "값"], ["평균 경도", 12], ["수율", 0.153]], {(2, 2): "0.0", (3, 2): "0.0%"})
    r = library.store_upload(home, "f.xlsx", p.read_bytes())
    texts = [x["text"] for x in home.q("SELECT text FROM ext_chunks WHERE file_id=?", (r["file_id"],))]
    assert "항목: 평균 경도 | 값: 12.0" in texts and "항목: 수율 | 값: 15.3%" in texts
    html = preview.render(home, {"t": "file", "id": str(r["file_id"]), "loc": "시트 '원자료' · 3행"})["html"]
    assert ">15.3%<" in html and ">12.0<" in html


def test_big_sheet_preview_jumps_and_pins_header(home, tmp_path):
    from labtrace import library, preview
    rows = [["측정ID", "경도(N)"]] + [[f"S{i:05d}", i % 30] for i in range(1, 5001)]
    p = _xlsx(tmp_path / "big.xlsx", rows)
    r = library.store_upload(home, "big.xlsx", p.read_bytes())
    html = preview.render(home, {"t": "file", "id": str(r["file_id"]), "loc": "시트 '원자료' · 4001행"})["html"]
    assert "S04000" in html and "id=pv-target" in html
    assert "측정ID" in html                       # 열 이름 줄 고정
    assert "S00010" not in html                   # 앞쪽 행은 건너뜀
    assert "생략" in html and "아래쪽 행 더 있음" in html


def test_spacing_insensitive_search_excel_and_pptx(home, tmp_path):
    from labtrace import library, search
    p = _xlsx(tmp_path / "n.xlsx", [["ID", "비고"], ["m1", "프로브 교체 후 재측정"]])
    library.store_upload(home, "n.xlsx", p.read_bytes())
    assert search.search(home, "프로브교체")["count"] == 1
    assert search.search(home, "프로브 교체")["count"] == 1


def test_unit_symbol_kept_in_query():
    from labtrace.agent import _tokens
    assert "4.2%" in _tokens("이수율 4.2% 찾아줘") and "150℃" in _tokens("압출 150℃")
    assert _tokens("대체육.")[0] == "대체육"


def test_partial_match_prefers_rare_word(home, tmp_path):
    """흔한 단어만 맞은 결과보다 드문 단어(4.2%)가 맞은 결과가 위."""
    from labtrace import library
    from labtrace.search import search_partial
    rows = [["ID", "비고"]] + [[f"x{i}", "겔 강도 측정"] for i in range(50)] + [["x99", "이수 4.2%로 낮음"]]
    p = _xlsx(tmp_path / "r.xlsx", rows)
    library.store_upload(home, "r.xlsx", p.read_bytes())
    res = search_partial(home, ["겔", "4.2%"], min_match=1)
    assert "x99" in res["results"][0]["text"]


def test_index_does_not_duplicate_body(home, tmp_path):
    """색인 보조 글에는 파일명·위치만(본문을 소문자로 또 저장하지 않음) → DB 크기 절감."""
    from labtrace import library
    p = _xlsx(tmp_path / "d.xlsx", [["ID", "비고"], ["m1", "Probe 교체"]])
    r = library.store_upload(home, "d.xlsx", p.read_bytes())
    row = home.one("SELECT text, text_lower FROM ext_chunks WHERE file_id=? AND text LIKE '%Probe%'", (r["file_id"],))
    assert "probe" not in row["text_lower"] and "d.xlsx" in row["text_lower"]
    from labtrace import search
    assert search.search(home, "probe 교체")["count"] == 1      # 대소문자 무시는 검색 때 처리
