"""v0.7 PDF: 쪽 단위 읽기 · 끌어다 놓기 · 검색 · 해당 쪽 미리 보기 · 스캔본/잠긴 PDF 처리."""
import contextlib
import io
import json
import os
import threading
import urllib.error
import urllib.parse
import urllib.request
from http.server import HTTPServer
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parent.parent
PDF = ROOT / "fixtures" / "pdf"
NOTE = PDF / "demo" / "실험노트_한천겔_20261118.pdf"
DECK = PDF / "demo" / "261201_랩미팅_연구자1.pdf"
SCAN = PDF / "edge" / "스캔본_이미지만.pdf"
LOCKED = PDF / "edge" / "잠긴_보고서.pdf"
OP = urllib.request.build_opener(urllib.request.ProxyHandler({}))


@pytest.fixture
def empty(tmp_path):
    from labtrace.db import Home
    return Home(tmp_path / "e")


def test_read_pdf_pages_korean():
    from labtrace.folder_index import read_pdf
    ch = read_pdf(NOTE)
    assert [c["loc"] for c in ch] == ["1쪽", "2쪽", "3쪽"]
    assert "프로브 교체" in ch[1]["text"] and "젤란검" in ch[2]["text"]


def test_long_page_is_split(tmp_path, monkeypatch):
    from labtrace import folder_index
    monkeypatch.setattr(folder_index, "PDF_CHUNK", 40)
    ch = folder_index.read_pdf(NOTE)
    assert len(ch) > 3 and all(c["loc"].endswith("쪽") for c in ch)


def test_upload_pdf_then_search_and_spacing(empty):
    from labtrace import library, search
    r = library.store_upload(empty, "노트/실험노트_한천겔_20261118.pdf", NOTE.read_bytes())
    assert r["status"] == "추가됨" and r["chunks"] == 3
    hits = search.search(empty, "프로브 교체")["results"]
    assert hits[0]["kind"] == "PDF" and hits[0]["loc"] == "2쪽" and hits[0]["date"] == "2026-11-18"
    library.store_upload(empty, "발표.pdf", DECK.read_bytes())
    # PPT에서 내보낸 PDF는 '연구자 1'처럼 공백이 끼지만, 붙여 쓴 검색어로도 찾는다
    assert any(d["file"] == "발표.pdf" for d in search.search(empty, "연구자1")["results"])
    assert search.search(empty, "젤란검", kinds=["PDF"])["count"] == 1
    assert search.search(empty, "젤란검", kinds=["엑셀"])["count"] == 0


def test_scanned_and_locked_pdf_are_reported_not_hidden(empty):
    from labtrace import library
    s = library.store_upload(empty, "스캔.pdf", SCAN.read_bytes())
    assert s["status"] == "글자 없음" and "OCR" in s["message"]
    k = library.store_upload(empty, "잠김.pdf", LOCKED.read_bytes())
    assert k["status"] == "읽기 실패" and "암호" in k["message"]
    assert library.store_upload(empty, "깨짐.pdf", b"%PDF-1.4 garbage")["status"] == "읽기 실패"


def test_folder_scan_reports_pdf_edges(empty):
    from labtrace import folder_index
    folder_index.add_source(empty, PDF / "edge")
    rep = folder_index.scan(empty)
    assert len(rep["failed"]) == 2 and rep["new"] == []
    st = {r["relpath"]: r["status"] for r in empty.q("SELECT relpath, status FROM ext_files")}
    assert st == {"스캔본_이미지만.pdf": "글자 없음", "잠긴_보고서.pdf": "읽기 실패"}


def test_agent_pdf_hint(empty):
    from labtrace.agent import build_vocab, parse
    it = parse("논문 PDF에서 젤란검 찾아줘", build_vocab(empty))
    assert it.tool == "find" and it.args["kinds"] == ["PDF"] and it.args["query"] == "젤란검"


def test_preview_pdf_opens_matching_page(empty):
    from labtrace import library, preview
    r = library.store_upload(empty, "n.pdf", NOTE.read_bytes())
    p = preview.render(empty, {"t": "file", "id": str(r["file_id"]), "loc": "2쪽", "q": "프로브"})
    assert f"/api/file?id={r['file_id']}#page=2&" in p["html"] and "전체 3쪽" in p["html"]
    assert "<mark>프로브</mark>" in p["html"] and "open" in p["actions"]


def test_app_items_badge_and_snippet(empty, monkeypatch):
    from labtrace import app, folder_index, library
    monkeypatch.setattr(folder_index, "PDF_CHUNK", 5000)
    library.store_upload(empty, "n.pdf", NOTE.read_bytes())
    r = app.ask(empty, "젤란검 찾아줘")
    it = r["items"][0]
    assert it["badge"] == "PDF" and it["group"] == "PDF" and it["loc"] == "3쪽" and "젤란검" in it["text"]
    long = "가" * 300 + " 젤란검 " + "나" * 300
    assert app._snippet(long, "젤란검").startswith("…") and "젤란검" in app._snippet(long, "젤란검")


def test_api_file_serves_only_indexed_pdf(empty):
    from labtrace import library, web
    r = library.store_upload(empty, "n.pdf", NOTE.read_bytes())
    x = library.store_upload(empty, "c.xlsx", (ROOT / "fixtures/folder_sample/2026-11_쿠키/쿠키경도_원자료_20261127.xlsx").read_bytes())
    web.H.home = empty
    srv = HTTPServer(("127.0.0.1", 0), web.H)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_port}"
    try:
        with OP.open(f"{base}/api/file?id={r['file_id']}") as resp:
            assert resp.headers["Content-Type"] == "application/pdf" and resp.read() == NOTE.read_bytes()
        for bad in (x["file_id"], 99999):
            with pytest.raises(urllib.error.HTTPError) as e:
                OP.open(f"{base}/api/file?id={bad}")
            assert e.value.code == 404
        rq = urllib.request.Request(f"{base}/api/file?id={r['file_id']}", headers={"Host": "evil.example"})
        with pytest.raises(urllib.error.HTTPError) as e:
            OP.open(rq)
        assert e.value.code == 403
    finally:
        srv.shutdown()
        srv.server_close()


def test_demo_includes_pdf(tmp_path, monkeypatch):
    monkeypatch.setenv("LABTRACE_NOW", "2026-12-07T10:00:00")
    from labtrace import search
    from labtrace.cli import main
    from labtrace.db import Home
    with contextlib.redirect_stdout(io.StringIO()):
        main(["--home", str(tmp_path / "h"), "demo"])
    h = Home(tmp_path / "h")
    hits = search.search(h, "프로브 교체")["results"]
    assert any(d["kind"] == "PDF" and d["loc"] == "2쪽" for d in hits)
    for root, dirs, files in os.walk(tmp_path):
        os.chmod(root, 0o755)
        for f in files:
            os.chmod(os.path.join(root, f), 0o644)
