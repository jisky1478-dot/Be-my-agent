"""PPTX '원본 모양' 렌더링 · 업로드 동시성 · 빠른 PDF 경로 검증 (v0.9)."""
import io
import json
import shutil
import threading
import urllib.request

import pytest

from conftest import FX

PPTX = FX / "folder_sample" / "랩미팅" / "261201_랩미팅_연구자1.pptx"
HAS_SOFFICE = bool(shutil.which("soffice") or shutil.which("libreoffice"))


@pytest.fixture
def empty(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace.db import Home
    return Home(tmp_path / "h")


def _hidden_deck(path):
    from pptx import Presentation
    from pptx.util import Inches
    p = Presentation()
    for i in range(3):
        s = p.slides.add_slide(p.slide_layouts[5])
        s.shapes.title.text = f"제목 {i + 1}"
        t = s.shapes.add_table(3, 3, Inches(1), Inches(2), Inches(6), Inches(2)).table
        t.cell(2, 1).merge(t.cell(2, 2))
        t.cell(2, 1).text = "병합"
    p.slides[1]._element.set("show", "0")      # 숨긴 슬라이드
    p.save(path)


def test_simple_view_table_merge_and_no_clip(empty, tmp_path):
    """엔진이 없어도(단순 재현) 표 병합·열 너비가 반영되고, 엔진 없음이 화면에 고지된다."""
    from labtrace import preview
    d = tmp_path / "d.pptx"
    _hidden_deck(d)
    h = preview.render_pptx(d, "", ["병합"], home=empty)     # conftest: LABTRACE_RENDERER=off
    assert "변환 엔진" in h and "단순 재현" in h
    assert "colspan=2" in h and "<colgroup>" in h and "<mark>병합</mark>" in h
    assert "숨긴 슬라이드" in h


@pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice 없음")
def test_rendered_original_view_maps_hidden_slides(empty, tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_RENDERER", "libreoffice")
    from labtrace import preview, render
    d = tmp_path / "숨김 포함.pptx"
    _hidden_deck(d)
    before = d.read_bytes()
    h = preview.render_pptx(d, "슬라이드 3", [], home=empty, wait=180)
    assert d.read_bytes() == before                      # 원본은 읽기만
    assert "원본 모양" in h and "글자·검색어 강조" in h and "LibreOffice" in h
    sha = render.sha256_file(d)
    assert render.cached_pdf(empty, sha) and render.page_count(render.cached_pdf(empty, sha)) == 2
    # 슬라이드 1 → 1쪽, 슬라이드 2(숨김) → 이미지 없음, 슬라이드 3 → 2쪽
    assert f"/api/slide?sha={sha}&n=1" in h and f"/api/slide?sha={sha}&n=2" in h and f"n=3" not in h
    assert "숨긴 슬라이드는 원본 렌더링에 포함되지 않습니다" in h
    if render.find_pdftoppm():
        img = render.slide_image(empty, sha, 2)
        assert img and img.read_bytes()[:2] == b"\xff\xd8"   # JPEG
    assert render.slide_image(empty, "../../etc", 1) is None and render.cached_pdf(empty, "x" * 64) is None


@pytest.mark.skipif(not HAS_SOFFICE, reason="LibreOffice 없음")
def test_upload_prerenders_in_background_and_endpoint_serves(empty, monkeypatch):
    monkeypatch.setenv("LABTRACE_RENDERER", "libreoffice")
    from labtrace import library, render, web
    r = library.store_upload(empty, "랩미팅.pptx", PPTX.read_bytes())
    assert r["status"] == "추가됨" and "full" not in r and "kind" not in r
    sha = render.sha256_file(PPTX)
    _, pdf, st = render.ensure_pdf(empty, PPTX, sha, wait=180)
    assert st == "ok" and pdf.exists()
    srv = web.ThreadingHTTPServer(("127.0.0.1", 0), web.H)
    web.H.home = empty
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    try:
        op = urllib.request.build_opener(urllib.request.ProxyHandler({}))
        with op.open(f"{base}/api/slidepdf?sha={sha}") as resp:
            assert resp.headers["Content-Type"] == "application/pdf" and resp.read(4) == b"%PDF"
        with pytest.raises(urllib.error.HTTPError):
            op.open(f"{base}/api/slidepdf?sha=../../labtrace.db")
    finally:
        srv.shutdown()


def test_concurrent_uploads_same_new_folder(empty):
    """여러 파일을 동시에 받아도(3개 병렬 전송) 자료함 등록 경쟁·이름 충돌 없이 모두 저장된다."""
    from labtrace import library
    data = PPTX.read_bytes()
    out, errs = [], []

    def go(i):
        try:
            out.append(library.store_upload(empty, f"폴더/발표{i}.pptx", data, exp="newexp"))
        except Exception as e:   # pragma: no cover - 실패 시 원인 표시
            errs.append(repr(e))
    ts = [threading.Thread(target=go, args=(i,)) for i in range(6)]
    [t.start() for t in ts]
    [t.join() for t in ts]
    assert not errs and len(out) == 6 and all(r["status"] == "추가됨" for r in out)
    assert empty.one("SELECT COUNT(*) AS n FROM sources")["n"] == 1


def test_uploaded_bytes_identical(empty):
    """'원본 그대로': 자료함 사본은 보낸 바이트와 똑같다(수정 시각도 보존)."""
    from labtrace import library
    data = PPTX.read_bytes()
    r = library.store_upload(empty, "a/원본.pptx", data, mtime=1795000000)
    p = library.lib_dir(empty) / "미분류" / "a" / "원본.pptx"
    assert r["status"] == "추가됨" and p.read_bytes() == data and int(p.stat().st_mtime) == 1795000000


@pytest.mark.skipif(not shutil.which("pdftotext"), reason="pdftotext 없음")
def test_pdf_fast_path_matches_pypdf_search(monkeypatch):
    """pdftotext 경로와 pypdf 경로가 같은 쪽에서 같은 핵심어를 찾는다."""
    from labtrace import folder_index
    pdf = FX / "pdf" / "demo" / "실험노트_한천겔_20261118.pdf"
    monkeypatch.setattr(folder_index, "FAST_PDF_MIN_PAGES", 0)     # 작은 파일에도 빠른 경로를 강제
    fast = folder_index.read_pdf(pdf)
    monkeypatch.setenv("LABTRACE_PDF_ENGINE", "pypdf")
    slow = folder_index.read_pdf(pdf)
    norm = lambda cs: {c["loc"] for c in cs if "프로브" in c["text"].replace(" ", "")}
    assert norm(fast) == norm(slow) == {"1쪽", "2쪽"}


def test_small_pdf_uses_pypdf_for_natural_spacing():
    """작은 PDF는 pypdf로 읽어 '11월 20일'처럼 자연스러운 띄어쓰기를 유지한다."""
    from labtrace import folder_index
    pdf = FX / "pdf" / "demo" / "실험노트_한천겔_20261118.pdf"
    assert any("11월 20일" in c["text"] for c in folder_index.read_pdf(pdf))


def test_tidy_ko_spacing_only_fixes_font_boundary_gaps():
    """pdftotext·pypdf 7.x가 글꼴 경계에 넣는 공백만 되돌리고, 원래 띄어 쓴 곳은 그대로 둔다."""
    from labtrace.folder_index import tidy_ko_spacing as t
    assert t("11 월 20 일 측정, 4 °C 에서 24 시간 보관") == "11월 20일 측정, 4 °C에서 24시간 보관"
    assert t("SD 2.0 N ( 배치 3 개 )") == "SD 2.0 N (배치 3개)"
    assert t("겔 강도 (g) · 2 쪽: 결과") == "겔 강도(g) · 2쪽: 결과"
    for keep in ("G2 배치 3번 시료", "TA.XT 텍스처 분석기", "3 번째 시료", "1.5% 겔", "결과 (Fig. 2) 참고"):
        assert t(keep) == keep


@pytest.mark.skipif(not shutil.which("pdftotext"), reason="pdftotext 없음")
def test_pdftotext_text_matches_pypdf_after_tidy(monkeypatch):
    """빠른 경로(pdftotext)로 읽어도 보이는 글이 pypdf와 같은 띄어쓰기가 된다."""
    from labtrace import folder_index
    pdf = FX / "pdf" / "demo" / "실험노트_한천겔_20261118.pdf"
    monkeypatch.setattr(folder_index, "FAST_PDF_MIN_PAGES", 0)
    assert any("11월 20일" in c["text"] for c in folder_index.read_pdf(pdf))
