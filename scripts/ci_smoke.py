"""CI 스모크 시험: 이 개발 환경에서 못 한 확인(Docker 이미지·Windows)을 GitHub Actions에서 실제로 실행한다.

사용
  python scripts/ci_smoke.py --url http://127.0.0.1:8000 --expect render   # Docker 컨테이너(오피스 포함)
  python scripts/ci_smoke.py --url http://127.0.0.1:8000 --expect simple   # Docker 컨테이너(WITH_OFFICE=0)
  python scripts/ci_smoke.py --local                                       # 이 PC에서 서버를 켜고 한글 이름 파일 업로드
  python scripts/ci_smoke.py --local --render                              # + 원본 모양 렌더링(LibreOffice 자동 찾기)

각 확인은 '확인 ✓ / 실패 ✗' 한 줄로 찍고, 하나라도 실패하면 종료 코드 1. GitHub 요약에도 남긴다.
"""
from __future__ import annotations

import argparse
import re
import json
import os
import sys
import tempfile
import threading
import time
import urllib.parse
import urllib.request
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
FX = ROOT / "fixtures"
OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))
RESULTS: list[tuple[bool, str]] = []


def check(ok: bool, what: str, detail: str = "") -> bool:
    RESULTS.append((bool(ok), what))
    print(f"{'확인 ✓' if ok else '실패 ✗'} {what}" + (f" — {detail}" if detail else ""), flush=True)
    return bool(ok)


def get(url: str, timeout=120):
    with OPENER.open(url, timeout=timeout) as r:
        return r.status, r.headers, r.read()


def get_json(url: str, timeout=120):
    return json.loads(get(url, timeout)[2].decode("utf-8"))


def upload(base: str, name: str, data: bytes, exp: str = "") -> dict:
    # 브라우저의 encodeURIComponent와 같은 규칙으로 파일 이름을 보낸다
    req = urllib.request.Request(base + "/api/upload", data=data, method="POST", headers={
        "X-Labtrace": "1", "Content-Type": "application/octet-stream",
        "X-Filename": urllib.parse.quote(name, safe="-_.!~*'()"), "X-Mtime": "1795000000", "X-Exp": exp})
    with OPENER.open(req, timeout=300) as r:
        return json.loads(r.read().decode("utf-8"))


def fresh_copy(src: Path, tag: str) -> bytes:
    """같은 PPT라도 바이트가 같으면 캐시가 쓰인다 → zip 주석만 바꾼 사본으로 '처음 보는 파일' 변환을 시험한다."""
    import io
    import zipfile
    out = io.BytesIO()
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
        for it in zin.infolist():
            zout.writestr(it, zin.read(it.filename))
        zout.comment = f"labtrace-ci {tag} {time.time()}".encode()
    return out.getvalue()


def ppt_preview(base: str, file_id: int, wait_s: int = 240) -> str:
    """원본 모양 변환이 끝날 때까지(최대 wait_s) 미리 보기를 다시 요청한다."""
    t0 = time.time()
    while True:
        p = get_json(f"{base}/api/preview?t=file&id={file_id}", timeout=300)
        if not p.get("pending") or time.time() - t0 > wait_s:
            return p["html"]
        time.sleep(3)


def check_render(base: str, html: str, expect: str) -> None:
    import re
    if expect == "render":
        check("원본 모양" in html and "글자·검색어 강조" in html, "PPT 미리 보기가 '원본 모양' 탭으로 열림",
              "" if "원본 모양" in html else re.sub(r"<[^>]+>", " ", html)[:300])
        m = re.search(r"/api/slide\?sha=([0-9a-f]{64})&n=1", html)
        if m:
            st, hd, body = get(f"{base}/api/slide?sha={m.group(1)}&n=1")
            check(st == 200 and body[:2] == b"\xff\xd8", "슬라이드 1 이미지(JPEG) 응답", f"{len(body)} bytes")
        else:
            m = re.search(r"/api/slidepdf\?sha=([0-9a-f]{64})", html)
            check(bool(m), "슬라이드 이미지 또는 PDF 보기 주소가 들어 있음")
            if m:
                st, hd, body = get(f"{base}/api/slidepdf?sha={m.group(1)}")
                check(st == 200 and body[:4] == b"%PDF", "변환된 슬라이드 PDF 응답(pdftoppm 없음 → PDF 보기)", f"{len(body)} bytes")
        eng = "PowerPoint" if "PowerPoint로 변환" in html else "LibreOffice" if "LibreOffice로 그린" in html else "?"
        check(eng != "?", "변환 엔진 표시", eng)
    else:
        check("변환 엔진" in html and "단순 재현" in html, "오피스 없는 이미지: 단순 재현 + 엔진 없음 고지")


def run_url(base: str, expect: str) -> None:
    for _ in range(60):
        try:
            h = get_json(base + "/health", timeout=5)
            break
        except Exception:
            time.sleep(2)
    else:
        check(False, "/health 응답")
        return
    check(h.get("status") == "ok" and h.get("indexed_files", 0) >= 4, "/health 응답·데모 색인", json.dumps(h, ensure_ascii=False))
    st = get_json(base + "/api/state")
    check(st.get("version") == h.get("version"), "화면 버전 = 패키지 버전", st.get("version", ""))
    demo_sha = ""
    rec = get_json(base + "/api/recent")["items"]
    ppt = [x for x in rec if x["badge"] == "PPTX"]
    if check(bool(ppt), "데모 PPT가 자료함에 있음"):
        fid = int(urllib.parse.parse_qs(ppt[0]["pv"])["id"][0])
        t0 = time.time()
        html = ppt_preview(base, fid)
        check_render(base, html, expect)
        demo_sha = (re.search(r"sha=([0-9a-f]{64})", html) or [None, ""])[1]
        print(f"   (미리 보기 응답 {time.time() - t0:.1f}초 — 빌드 때 미리 변환했으면 1초 미만이어야 함)")
    cal = get_json(base + "/api/calendar?ym=2026-11")
    check(cal["days"].get("2026-11-18", {}).get("kinds") == {"PDF": 1}, "캘린더 API(2026-11-18 PDF 1)")
    per = get_json(base + "/api/period?from=2026-11-01&to=2026-12-31")
    check("날짜별 흐름과 문서 요지" in per["plain"], "구간 정리 API")
    up = upload(base, "CI_한글_업로드_20261205.pptx",
                fresh_copy(FX / "folder_sample" / "랩미팅" / "261201_랩미팅_연구자1.pptx", "url"))
    check(up.get("status") in ("추가됨", "이미 있음"), "컨테이너에 한글 이름 PPT 업로드", json.dumps(up, ensure_ascii=False))
    if up.get("file_id"):
        t0 = time.time()
        html2 = ppt_preview(base, up["file_id"])
        check_render(base, html2, expect)
        if expect == "render":
            new_sha = (re.search(r"sha=([0-9a-f]{64})", html2) or [None, ""])[1]
            check(bool(new_sha) and new_sha != demo_sha, "새 파일은 캐시가 아닌 새 변환으로 열림(데모와 다른 해시)",
                  f"{demo_sha[:8]} → {new_sha[:8]}")
        print(f"   (처음 보는 파일의 실행 중 변환·미리 보기 {time.time() - t0:.1f}초)")
    body = json.dumps({"jsonrpc": "2.0", "id": 1, "method": "tools/list"}).encode()
    req = urllib.request.Request(base + "/mcp", data=body, method="POST",
                                 headers={"Content-Type": "application/json", "Accept": "application/json, text/event-stream"})
    with OPENER.open(req, timeout=30) as r:
        tools = json.loads(r.read().decode("utf-8"))["result"]["tools"]
    check(len(tools) >= 7 and tools[0]["name"] == "gather_evidence", "MCP tools/list(근거 모으기 포함)", f"{len(tools)}개")
    body = json.dumps({"jsonrpc": "2.0", "id": 2, "method": "tools/call", "params": {
        "name": "gather_evidence", "arguments": {"question": "프로브 교체는 왜 했어?"}}}).encode()
    req = urllib.request.Request(base + "/mcp", data=body, method="POST",
                                 headers={"Content-Type": "application/json", "Accept": "application/json, text/event-stream"})
    with OPENER.open(req, timeout=30) as r:
        res = json.loads(r.read().decode("utf-8"))["result"]
    txt = res["content"][0]["text"]
    check(not res.get("isError") and "[E1]" in txt and "답변 규칙" not in txt and "프로브 교체" in txt,
          "MCP gather_evidence: 번호 붙은 근거(지시문 없음)", f"{res.get('structuredContent', {}).get('count')}건")


def run_local(render: bool) -> None:
    os.environ.setdefault("LABTRACE_NOW", "2026-12-07T10:00:00")
    if not render:
        os.environ["LABTRACE_RENDERER"] = "off"
    from labtrace import render as rmod, web
    from labtrace.db import Home
    if render:
        exe = rmod.find_soffice()
        check(bool(exe), "LibreOffice 자동 찾기(PATH에 없어도 Program Files에서)", str(exe))
        check(rmod.engine() in ("LibreOffice", "PowerPoint"), "사용할 변환 엔진", str(rmod.engine()))
    td = tempfile.mkdtemp(prefix="labtrace_ci_")
    home = Home(Path(td) / "홈 폴더")          # 한글·공백이 든 홈 경로
    web.H.home = home
    srv = web.ThreadingHTTPServer(("127.0.0.1", 0), web.H)
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    base = f"http://127.0.0.1:{srv.server_address[1]}"
    try:
        files = {
            "보고서 폴더/랩미팅 발표_최종본(수정) 20261201.pptx": FX / "folder_sample" / "랩미팅" / "261201_랩미팅_연구자1.pptx",
            "보고서 폴더/실험노트_한천겔_20261118.pdf": FX / "pdf" / "demo" / "실험노트_한천겔_20261118.pdf",
            "보고서 폴더/쿠키 경도 원자료.xlsx": FX / "folder_sample" / "2026-11_쿠키" / "쿠키경도_원자료_20261127.xlsx",
        }
        ids = {}
        for name, src in files.items():
            data = src.read_bytes()
            r = upload(base, name, data)
            ok = r.get("status") == "추가됨"
            stored = Path(home.path) / "library" / "미분류" / Path(name)
            check(ok and stored.exists() and stored.read_bytes() == data, f"한글 이름 업로드·바이트 동일: {name}",
                  json.dumps(r, ensure_ascii=False))
            ids[name] = r.get("file_id")
        a = get_json(base + "/api/ask?q=" + urllib.parse.quote("재확인"))
        check(a.get("mode") == "list" and any("랩미팅 발표_최종본" in x["title"] for x in a.get("items", [])),
              "한글 이름 파일이 검색됨")
        d = get_json(base + "/api/day?date=2026-12-01")
        check(any("수정" not in x["loc"] for x in d["items"]), "파일 이름의 날짜로 캘린더 분류(2026-12-01)")
        pptx_id = ids["보고서 폴더/랩미팅 발표_최종본(수정) 20261201.pptx"]
        html = ppt_preview(base, pptx_id)
        check_render(base, html, "render" if render else "simple")
    finally:
        srv.shutdown()


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--url")
    ap.add_argument("--expect", choices=["render", "simple"], default="render")
    ap.add_argument("--local", action="store_true")
    ap.add_argument("--render", action="store_true")
    a = ap.parse_args()
    if a.url:
        run_url(a.url.rstrip("/"), a.expect)
    elif a.local:
        run_local(a.render)
    else:
        ap.error("--url 또는 --local")
    bad = [w for ok, w in RESULTS if not ok]
    summary = os.environ.get("GITHUB_STEP_SUMMARY")
    if summary:
        with open(summary, "a", encoding="utf-8") as f:
            f.write("\n".join(f"- {'✅' if ok else '❌'} {w}" for ok, w in RESULTS) + "\n")
    print(f"\n결과: {len(RESULTS) - len(bad)}/{len(RESULTS)} 통과" + (f" · 실패: {bad}" if bad else ""))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main())
