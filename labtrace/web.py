"""간단한 로컬 웹 UI (표준 라이브러리 http.server). 127.0.0.1에서만 연다.
화면: 개요(설계 카드·질문·진행표·알림) / 버전 상세 / 영향 지도 / 산출물 파일.
승인은 이름 입력 + 확인 체크가 있어야만 된다."""
from __future__ import annotations

import json
import mimetypes
import urllib.parse
from pathlib import Path
from html import escape
from http.server import BaseHTTPRequestHandler, HTTPServer, ThreadingHTTPServer

from . import brief as brief_mod, design as design_mod, experiments, folder_index, impact, locate, schedule, search, versions
from .rawstore import verify_raw

from . import __version__  # noqa: E402  (화면에 표시하는 버전을 패키지 버전과 하나로 맞춤)
CODE_ROOT = str(Path(__file__).resolve().parent)

CSS = """body{font-family:'Malgun Gothic',sans-serif;max-width:1100px;margin:1.5em auto;padding:0 1em;color:#222}
table{border-collapse:collapse;width:100%}td,th{border:1px solid #ddd;padding:.3em .5em;font-size:.9em;vertical-align:top}
.hit{background:#fff1d6}.ok{color:#666}.bad{color:#b00;font-weight:bold}.good{color:#2e6b3a}
.old{text-decoration:line-through;color:#999}.new{color:#000}nav a{margin-right:1em}code{font-size:.85em}"""


def page(title, body):
    return (f"<!DOCTYPE html><html lang='ko'><head><meta charset='utf-8'><title>{escape(title)}</title><style>{CSS}</style></head>"
            f"<body><nav><a href='/'><b>← 검색 화면</b></a><a href='/agent'>대화</a><a href='/overview'>개요</a><a href='/versions'>버전</a><a href='/brief?week=this'>이번 주 일정 정리</a><a href='/sources'>폴더 색인</a>"
            f"<form action='/search' style='display:inline'><input name='q' placeholder='자료 찾기: m2, A1, 겔 강도…' size='30'> <button>찾기</button></form>"
            f"</nav><h1>{escape(title)}</h1>{body}</body></html>")


def overview(home):
    b = ["<h2>실험</h2><table><tr><th>실험</th><th>질문</th><th>최신 승인본</th><th>초안</th><th>즉시 정리</th></tr>"]
    for e in experiments.list_experiments(home):
        d = versions.get_design(home, e["id"])
        lv = versions.latest(home, e["id"])
        b.append(f"<tr><td><a href='/exp/{escape(e['id'])}'>{escape(e['title'])}</a><br><code>{escape(e['id'])}</code></td>"
                 f"<td>{escape(d.get('question', ''))}</td><td>{lv['approved']['id'] if lv['approved'] else '—'}</td>"
                 f"<td>{lv['draft']['id'] if lv['draft'] else '—'}</td><td><a href='/brief?exp={escape(e['id'])}'>정리하기</a></td></tr>")
    b.append("</table><h2>알림(앱 내부)</h2><ul>")
    b += [f"<li>{escape(n['message'])}</li>" for n in schedule.open_notifications(home)] or ["<li>없음</li>"]
    b.append("</ul><form method='post' action='/notify'><button>알림 갱신</button></form>")
    b.append("<h2>어디를 고쳐야 하나</h2><form action='/where'>측정행 <input name='row' size='6'> 또는 배치 <input name='batch' size='6'> "
             "<button>위치 찾기</button></form>")
    return page("연구 자료 개요", "".join(b))


def exp_page(home, exp):
    d = versions.get_design(home, exp)
    qs = design_mod.check(d)
    b = [f"<p><a href='/brief?exp={escape(exp)}'>▶ 이 실험 즉시 정리</a></p><h2>설계 카드</h2><table>"]
    for k, label in design_mod.FIELDS:
        b.append(f"<tr><th>{label}</th><td><code>{escape(str(d.get(k, '')))}</code></td></tr>")
    b.append("</table><h3>설계 점검 질문</h3><ul>" + ("".join(f"<li>{escape(q)}</li>" for q in qs) or "<li>없음</li>") + "</ul>")
    b.append("<h2>진행표</h2><table><tr><th>ID</th><th>작업</th><th>담당</th><th>예정</th><th>실제</th><th>상태</th><th>일탈</th><th>선행</th></tr>")
    for t in schedule.list_tasks(home, exp):
        st = schedule.display_status(t)
        b.append(f"<tr><td>{t['id']}</td><td>{escape(t['name'])}</td><td>{escape(t['assignee'] or '')}</td>"
                 f"<td>{t['planned_start']}~{t['planned_end']}</td><td>{t['actual_start'] or '—'}~{t['actual_end'] or '—'}</td>"
                 f"<td class='{'bad' if '경과' in st else ''}'>{escape(st)}</td><td>{escape(t['deviation'])}</td><td>{','.join(t['predecessors'])}</td></tr>")
    b.append("</table>")
    return page(experiments.get(home, exp)["title"], "".join(b))


def search_page(home, q):
    if not q.strip():
        return page("자료 찾기", "<p>검색어를 입력하세요.</p>")
    res = search.search(home, q, limit=100)
    b = [f"<p>{res['count']}건 · {res['elapsed_ms']} ms</p><table><tr><th>종류</th><th>실험/버전</th><th>위치</th><th>내용</th></tr>"]
    for d in res["results"]:
        if d["kind"] in ("엑셀", "PPT", "PDF"):
            link = f"<br><small><code>{escape(d['path'])}</code></small>"
        else:
            link = f"<br><a href='/files/{escape(d['path'].split('#')[0])}'>열기</a>" if d.get("path") else ""
        lab = f"[{escape(d['label'])}] " if d.get("label") else ""
        b.append(f"<tr><td>{d['kind']}</td><td>{escape(d['exp'])}/{escape(','.join(d['versions']))}<br><small>{escape(d.get('role', ''))}</small></td>"
                 f"<td>{escape(d['where'])}{link}</td><td>{lab}{escape(d['text'][:200])}</td></tr>")
    return page(f"자료 찾기: {q}", "".join(b) + "</table>")


def brief_page(home, q, save_files: bool = True):
    on = versions.today()
    if q.get("week"):
        st, en = brief_mod.week_range(on, q["week"])
        b = brief_mod.schedule_brief(home, st, en, on)
    else:
        b = brief_mod.experiment_brief(home, q["exp"], on)
    saved_note = "메모리 계산(읽기 전용)"
    if save_files:
        f = brief_mod.save(home, b)
        saved_note = f"저장: <code>{escape(f['md'])}</code>"
    html = brief_mod.md_to_html(b["markdown"], "정리")
    body = html[html.index("<body>") + 6:html.index("</body>")]
    return page("즉시 정리", f"<p>소요 {b['elapsed_ms']} ms · {saved_note}</p>"
                f"<h3>복사용 텍스트</h3><textarea rows='14' style='width:100%'>{escape(b['markdown'])}</textarea>{body}")


def sources_page(home):
    b = ["<p>원본 폴더의 파일은 읽기만 합니다. 바뀐 파일만 다시 읽습니다.</p>"
         "<form method='post' action='/rescan'><button>모든 폴더 다시 색인</button></form>"
         "<p>새 폴더 등록은 CLI: <code>python -m labtrace index &lt;폴더&gt; --link-exp &lt;실험&gt;</code></p>"]
    for src in folder_index.list_sources(home):
        b.append(f"<h2>{escape(src['path'])}</h2><p>실험 {escape(src['experiment_id'] or '—')} · 마지막 색인 {escape(src['last_scan_at'] or '')}</p>"
                 "<table><tr><th>상태</th><th>종류</th><th>날짜</th><th>파일</th><th>조각</th><th>메모</th></tr>")
        for f in src["files"]:
            cls = "" if f["status"] == "색인됨" else "bad"
            b.append(f"<tr><td class='{cls}'>{escape(f['status'])}</td><td>{escape(f['kind'])}</td><td>{escape(f['date_hint'] or '')}</td>"
                     f"<td>{escape(f['relpath'])}</td><td>{f['n_chunks'] or 0}</td><td>{escape(f['message'] or '')}</td></tr>")
        b.append("</table>")
    return page("폴더 색인", "".join(b))


def where_page(home, q):
    res = locate.locate(home, row=q.get("row") or None, batch=q.get("batch") or None)
    b = []
    for h in res["hits"]:
        b.append(f"<h2>{escape(h['experiment'])} / {escape(h['version'])} ({escape(h['role'])})</h2>"
                 f"<p>슬라이드 {', '.join(map(str, h['slides'])) or '—'} · 보고서 {escape(' / '.join(h['sections']))}</p><ul>")
        b += [f"<li>[{escape(e['label'])}] <code>{e['id']}</code> {escape(e['text'])}</li>" for e in h["elements"]]
        b.append("</ul>")
    if res.get("external"):
        b.append(f"<h2>폴더 자료 {len(res['external'])}곳</h2><p class='bad'>labtrace가 만든 파일이 아니므로 자동 갱신되지 않습니다. 직접 확인·수정하세요.</p><ul>")
        b += [f"<li>[{escape(d['kind'])}] {escape(d['where'])} {escape(d['role'].removeprefix('폴더 자료'))}<br><small>{escape(d['text'][:160])}</small><br><code>{escape(d['path'])}</code></li>"
              for d in res["external"]]
        b.append("</ul>")
    return page("어디를 고쳐야 하나", "".join(b) or "<p>해당 자료가 쓰인 곳이 없습니다.</p>")


def version_list(home):
    b = ["<table><tr><th>버전</th><th>상태</th><th>상위</th><th>사유</th><th>원본 검증</th><th>산출물</th><th>영향</th></tr>"]
    for v in versions.list_versions(home):
        ver = verify_raw(home, v["raw_file_id"])
        folder = "published" if v["status"] == "approved" else "drafts"
        imp = f"<a href='/impact?base={v['parent_id']}&new={v['id']}'>{v['parent_id']}→{v['id']}</a>" if v["parent_id"] else ""
        b.append(f"<tr><td><a href='/version/{v['id']}'>{v['id']}</a></td><td>{'승인본' if v['status']=='approved' else '초안(검토 전)'}</td>"
                 f"<td>{v['parent_id'] or ''}</td><td>{escape(v['change_reason'])}</td>"
                 f"<td class='{'good' if ver['ok'] else 'bad'}'>{ver['status']} {escape(ver['reason'])}</td>"
                 f"<td><a href='/files/{folder}/{v['id']}/report.html'>보고서</a> · <a href='/files/{folder}/{v['id']}/deck.pptx'>PPTX</a></td><td>{imp}</td></tr>")
    return page("분석 버전", "".join(b) + "</table>")


def version_detail(home, vid):
    try:
        ctx = versions.context(home, vid)
    except Exception as e:
        return page(f"버전 {vid}", f"<p class='bad'>{escape(str(e))}</p>")
    v, r = ctx["version"], ctx["result"]
    b = [f"<p>상태: <b>{'승인본' if v['status']=='approved' else '초안(검토 전)'}</b> · 원본 sha256 <code>{ctx['provenance']['원본 sha256'][:16]}…</code></p>"]
    b.append("<h2>행 상태</h2><table><tr><th>row</th><th>배합</th><th>배치</th><th>값</th><th>단위</th><th>상태</th><th>표시</th><th>정정</th></tr>")
    for row in ctx["rows"]:
        st = {"included": "포함", "held_out": "보류(승인 차단)", "excluded": "제외"}[row["status"]]
        from .dataset import ISSUE_TEXT
        b.append(f"<tr class='{'hit' if row['status']!='included' or row['issues'] else ''}'><td>{escape(row['row_ref'])}</td>"
                 f"<td>{escape(str(row['formulation']))}</td><td>{escape(str(row['batch_id']))}</td><td>{escape(str(row['value']))}</td>"
                 f"<td>{escape(str(row['unit']))}</td><td>{st}</td><td>{escape(', '.join(ISSUE_TEXT[i] for i in row['issues']))}</td>"
                 f"<td>{escape('; '.join(c['field']+': '+str(c['from'])+'→'+str(c['to'])+' ('+c['reason']+')' for c in row['changes']))}</td></tr>")
    b.append("</table><h2>문서 요소</h2><ul>")
    b += [f"<li>[{escape(e['label'])}] {escape(e['text'])} <code>{e['id']}</code></li>" for e in ctx["elements"] if not e["id"].startswith("fig.bar.")]
    b.append("</ul>")
    if v["status"] == "draft":
        b.append(f"""<h2>승인</h2><p>승인하면 이 버전의 보고서·덱이 읽기 전용으로 발행됩니다. 보류 행 {r['blocking_count']}개.</p>
<form method='post' action='/approve'><input type='hidden' name='vid' value='{escape(vid)}'>
승인자 이름 <input name='by' required> <label><input type='checkbox' name='confirm' value='1' required> 내용을 검토했고 승인합니다</label>
<button>승인·발행</button></form>""")
    return page(f"버전 {vid}", "".join(b))


CHAT: list = []  # (질문, 답) — 서버 실행 동안 메모리에만


def agent_page(home, remote: bool = False):
    from .agent import load_settings
    st = load_settings(home)["llm"]
    kind = "원격 LLM" if st.get("allow_remote") else "로컬 LLM"
    mode = f"{kind} 보조: {escape(st['model'])} @ {escape(st['url'])}" if st.get("enabled") and st.get("model") else "규칙 기반(언어모델 없음)"
    where_note = "데모 서버 모드" if remote else "<b>이 PC 안에서만</b> 처리"
    b = [f"<p>{where_note} · 모드: {mode}. 예시는 '도움말'.</p>",
         "<form method='post' action='/ask'><input name='q' size='70' autofocus placeholder='예: m2 어디 있었지? / 쿠키 실험 정리해줘 / 이번 주 일정'> "
         "<button>묻기</button></form>"]
    if not experiments.list_experiments(home) and not folder_index.list_sources(home):
        b.append("<p class='bad'>아직 등록된 자료가 없습니다. 시험해 보려면 창을 닫고 <b>run_demo.bat</b>(합성 데이터)을 실행하세요. "
                 "실제 폴더는 <code>python -m labtrace --home labhome index \"폴더 경로\" --link-exp 실험ID</code>로 색인합니다.</p>")
    for q, a in reversed(CHAT[-20:]):
        b.append(f"<div style='margin-top:1.2em'><b>질문</b> {escape(q)}<pre style='white-space:pre-wrap;background:#f6f6f6;padding:.6em'>{escape(a)}</pre></div>")
    return page("labtrace 에이전트", "".join(b))


class H(BaseHTTPRequestHandler):
    home = None
    remote = False
    readonly_web = False
    mcp_server = None
    api_key = None
    mcp_only = False        # 원격 배포: /mcp와 /health만 열고 웹 화면·파일 내려받기 경로는 모두 닫는다
    cors_origins = None
    MAX_UPLOAD = 300 * 1024 * 1024

    def _get_mcp(self):
        if self.mcp_server is not None:
            return self.mcp_server
        from .mcp_server import Server
        return Server(self.home)

    def _send_mcp(self, body: bytes = b""):
        from .mcp_server import handle_http_mcp
        code, hdrs, data = handle_http_mcp(self._get_mcp(), self.command, self.headers, body,
                                           api_key=self.api_key, cors_origins=self.cors_origins)
        self.send_response(code)
        for k, v in hdrs.items():
            self.send_header(k, v)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        if data:
            self.wfile.write(data)

    # --- 보안: 로컬 기본 모드에서는 이 PC의 브라우저 탭에서 온 요청만 받는다(DNS 리바인딩·CSRF 차단)
    def _origins(self):
        port = self.server.server_address[1]
        return {f"127.0.0.1:{port}", f"localhost:{port}"}

    def _guard(self, post=False) -> bool:
        if not self.remote:
            if self.headers.get("Host", "") not in self._origins():
                self._send("허용되지 않은 주소", "text/plain; charset=utf-8", 403)
                return False
            origin = self.headers.get("Origin")
            if post and origin and urllib.parse.urlparse(origin).netloc not in self._origins():
                self._send("다른 사이트에서 온 요청은 받지 않습니다", "text/plain; charset=utf-8", 403)
                return False
        if post and self.path.startswith("/api/") and self.headers.get("X-Labtrace") != "1":
            self._send("잘못된 요청", "text/plain; charset=utf-8", 403)
            return False
        return True

    def _json(self, obj, code=200):
        self._send(json.dumps(obj, ensure_ascii=False, default=str), "application/json; charset=utf-8", code)

    def _api_get(self, path, q):
        from . import app, preview
        if path == "/api/ping":
            info = {"app": "labtrace", "version": __version__}
            if not self.remote:   # 원격에서는 서버 내부 경로를 알리지 않는다
                info["root"] = CODE_ROOT
            return self._json(info)
        if path == "/api/state":
            return self._json(app.state(self.home, remote=bool(self.remote), readonly=bool(self.readonly_web)))
        if path == "/api/ask":
            return self._json(app.ask(self.home, q.get("q", "")))
        if path == "/api/period":
            return self._json(app.period_summary(self.home, q))
        if path == "/api/whatif":
            return self._json(app.whatif_sim(self.home, q))
        if path == "/api/preview":
            return self._json(preview.render(self.home, q))
        if path == "/api/file":   # 색인된 PDF만 (브라우저 내장 PDF 보기용)
            from . import library
            rec = library.file_record(self.home, int(q["id"]))
            if not rec or rec["kind"] != "PDF" or not Path(rec["full"]).is_file():
                return self._json({"error": "없음"}, 404)
            data = Path(rec["full"]).read_bytes()
            self.send_response(200)
            self.send_header("Content-Type", "application/pdf")
            self.send_header("Content-Length", str(len(data)))
            self.send_header("Content-Disposition", "inline")
            self.send_header("X-Content-Type-Options", "nosniff")
            self.end_headers()
            self.wfile.write(data)
            return
        if path == "/api/recent":
            return self._json({"items": app.recent_items(self.home)})
        if path == "/api/calendar":
            return self._json(app.calendar_month(self.home, q))
        if path == "/api/day":
            return self._json(app.day_files(self.home, q))
        if path in ("/api/slide", "/api/slidepdf"):   # PPTX 원본 모양 렌더링 캐시(내용 해시로만 접근)
            from . import render
            sha = q.get("sha", "")
            if path == "/api/slide":
                try:
                    img = render.slide_image(self.home, sha, int(q.get("n", "1")))
                except ValueError:
                    img = None
                if not img:
                    return self._json({"error": "없음"}, 404)
                return self._send_file(img, "image/jpeg", cache=True)
            pdf = render.cached_pdf(self.home, sha)
            if not pdf:
                return self._json({"error": "없음"}, 404)
            return self._send_file(pdf, "application/pdf", cache=True)
        return self._json({"error": "없음"}, 404)

    def _api_post(self, path):
        from . import app, library
        n = int(self.headers.get("Content-Length", 0) or 0)
        if path == "/api/upload":
            if self.readonly_web:
                if n > 0:
                    self.rfile.read(min(n, 65536))
                return self._json({"status": "미지원", "file": "", "message": "데모 읽기 전용 모드에서는 자료 추가가 비활성화되어 있습니다"}, 403)
            if n > self.MAX_UPLOAD:
                return self._json({"status": "미지원", "file": "", "message": "파일이 너무 큽니다"}, 413)
            data = self.rfile.read(n)
            rel = urllib.parse.unquote(self.headers.get("X-Filename", ""))
            mt = self.headers.get("X-Mtime")
            try:
                r = library.store_upload(self.home, rel, data, float(mt) if mt else None, self.headers.get("X-Exp") or None)
            except ValueError as e:
                r = {"status": "미지원", "file": rel, "message": str(e)}
            return self._json(r)
        body = json.loads(self.rfile.read(n) or b"{}") if n else {}
        if self.remote and path in ("/api/open", "/api/open-library", "/api/shutdown"):
            return self._json({"ok": False, "error": "원격 서버 모드에서는 지원하지 않는 기능입니다"}, 403)
        if path == "/api/open":
            rec = library.file_record(self.home, int(body["id"]))
            if not rec or not Path(rec["full"]).exists():
                return self._json({"ok": False, "error": "파일이 없습니다"}, 404)
            app.open_path(rec["full"], bool(body.get("reveal")))
            return self._json({"ok": True})
        if path == "/api/open-library":
            app.open_path(str(library.lib_dir(self.home)))
            return self._json({"ok": True})
        if path == "/api/shutdown":
            import threading
            self._json({"ok": True})
            threading.Thread(target=self.server.shutdown, daemon=True).start()
            return
        return self._json({"error": "없음"}, 404)

    def _send_file(self, p: Path, ctype: str, cache: bool = False):
        data = Path(p).read_bytes()
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self._security_headers(ctype)
        # 내용 해시가 주소에 들어 있으므로 바뀌지 않는다 → 브라우저 캐시 허용(같은 슬라이드를 다시 받지 않음)
        self.send_header("Cache-Control", "private, max-age=86400" if cache else "no-store")
        self.end_headers()
        self.wfile.write(data)

    def _security_headers(self, ctype=""):
        """모든 응답 공통 보안 헤더: 형식 추측 금지, 다른 사이트 안에 끼워 넣기 금지, 참조 주소 전달 금지."""
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "SAMEORIGIN")
        self.send_header("Referrer-Policy", "no-referrer")
        if ctype.startswith("text/html"):
            self.send_header("Content-Security-Policy",
                             "frame-ancestors 'self'; base-uri 'none'; form-action 'self'; object-src 'self'")

    def _send(self, body, ctype="text/html; charset=utf-8", code=200):
        data = body if isinstance(body, bytes) else body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")  # 새 버전 설치 후 예전 화면이 남지 않게
        self._security_headers(ctype)
        self.end_headers()
        self.wfile.write(data)

    def _closed(self):
        """MCP 전용 배포에서 닫힌 경로: 무엇이 있는지도 알리지 않는다."""
        self._send("없음", "text/plain; charset=utf-8", 404)

    def _err_text(self, e) -> str:
        """원격에서는 예외 내용(서버 경로·내부 구조)을 그대로 돌려주지 않는다."""
        return "요청을 처리하지 못했습니다" if self.remote else f"{type(e).__name__}: {e}"

    def _mcp_body_or_reject(self):
        try:
            n = int(self.headers.get("Content-Length", 0) or 0)
        except ValueError:
            n = -1
        from .mcp_server import MAX_HTTP_BODY
        if n < 0 or n > MAX_HTTP_BODY:
            self.send_response(413)
            self.send_header("Content-Length", "0")
            self.send_header("Connection", "close")
            self.end_headers()
            self.close_connection = True
            return None
        return self.rfile.read(n) if n > 0 else b""

    def do_OPTIONS(self):
        upath = urllib.parse.urlparse(self.path).path.rstrip("/") or "/"
        if upath == "/mcp" or (self.remote and upath == "/"):
            return self._send_mcp(b"")
        self.send_response(404)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_DELETE(self):
        upath = urllib.parse.urlparse(self.path).path.rstrip("/") or "/"
        if upath == "/mcp" or (self.remote and upath == "/"):
            return self._send_mcp(b"")
        self.send_response(404)
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        upath = u.path.rstrip("/") or "/"
        if upath in ("/health", "/healthz", "/readyz"):
            from . import library
            if self.mcp_only:   # 원격 MCP 전용: 자료 목록·개수는 알리지 않는다
                return self._json({"status": "ok", "app": "labtrace", "version": __version__})
            return self._json({
                "status": "ok",
                "app": "labtrace",
                "version": __version__,
                "remote": bool(self.remote),
                "experiments": [e["id"] for e in experiments.list_experiments(self.home)],
                "indexed_files": library.stats(self.home)["indexed"],
            })
        if upath == "/mcp":
            return self._send_mcp(b"")
        if self.mcp_only:
            return self._closed()
        if not self._guard():
            return
        q = dict(urllib.parse.parse_qsl(u.query))
        try:
            if u.path.startswith("/api/"):
                return self._api_get(u.path, q)
            if u.path == "/":
                from .app import APP_HTML
                return self._send(APP_HTML)
            if u.path == "/agent":
                return self._send(agent_page(self.home, remote=bool(self.remote)))
            if u.path == "/overview":
                return self._send(overview(self.home))
            if u.path.startswith("/exp/"):
                return self._send(exp_page(self.home, u.path.split("/")[-1]))
            if u.path == "/search":
                return self._send(search_page(self.home, q.get("q", "")))
            if u.path == "/brief":
                return self._send(brief_page(self.home, q, save_files=not self.readonly_web))
            if u.path == "/where":
                return self._send(where_page(self.home, q))
            if u.path == "/sources":
                return self._send(sources_page(self.home))
            if u.path == "/versions":
                return self._send(version_list(self.home))
            if u.path.startswith("/version/"):
                return self._send(version_detail(self.home, u.path.split("/")[-1]))
            if u.path == "/impact":
                return self._send(page("수정 영향 지도", impact.to_html(impact.compute(self.home, q["base"], q["new"]))))
            if u.path.startswith("/files/"):
                parts = u.path.split("/")[2:]
                if len(parts) != 3 or parts[0] not in ("published", "drafts") or any(p in ("", ".", "..") for p in parts):
                    return self._send("잘못된 경로", code=400)
                p = self.home.path.joinpath(*parts)
                if not p.is_file():
                    return self._send("없음", code=404)
                return self._send(p.read_bytes(), mimetypes.guess_type(p.name)[0] or "application/octet-stream")
        except Exception as e:
            if u.path.startswith("/api/"):
                return self._json({"error": self._err_text(e)}, 400)
            return self._send(page("오류", f"<p class='bad'>{escape(self._err_text(e) if self.remote else str(e))}</p>"), code=400)
        self._send("없음", code=404)

    def do_POST(self):
        upath = urllib.parse.urlparse(self.path).path.rstrip("/") or "/"
        ctype = (self.headers.get("Content-Type") or "").lower()
        if upath == "/mcp" or (self.remote and upath == "/" and "application/json" in ctype):
            body = self._mcp_body_or_reject()
            if body is None:
                return
            return self._send_mcp(body)
        if self.mcp_only:
            return self._closed()
        if not self._guard(post=True):
            return
        if self.path.startswith("/api/"):
            try:
                return self._api_post(self.path)
            except Exception as e:
                return self._json({"error": self._err_text(e)}, 400)
        n = int(self.headers.get("Content-Length", 0))
        form = dict(urllib.parse.parse_qsl(self.rfile.read(n).decode("utf-8")))
        if self.readonly_web and self.path in ("/approve", "/rescan", "/notify"):
            return self._send(page("읽기 전용 모드", "<p class='bad'>데모 읽기 전용 모드에서는 상태를 변경할 수 없습니다.</p>"), code=403)
        try:
            if self.path == "/ask":
                from .agent import Agent
                q = form.get("q", "").strip()
                if q:
                    settings = None
                    if self.readonly_web:
                        from .agent import load_settings
                        settings = load_settings(self.home)
                        settings["log_questions"] = False
                    CHAT.append((q, Agent(self.home, settings=settings).ask(q).render()))
                self.send_response(303)
                self.send_header("Location", "/agent")
                self.end_headers()
                return
            if self.path == "/approve":
                versions.approve(self.home, form["vid"], form.get("by", ""), confirm=form.get("confirm") == "1")
                body = page("승인 완료", f"<p>{escape(form['vid'])} 발행됨. <a href='/versions'>버전 목록</a></p>")
            elif self.path == "/rescan":
                r = folder_index.scan(self.home)
                body = page("다시 색인", f"<p>새 {len(r['new'])} · 갱신 {len(r['updated'])} · 변경 없음 {r['unchanged']} · 사라짐 {len(r['removed'])} · "
                                     f"실패 {len(r['failed'])} ({r['elapsed_ms']} ms). <a href='/sources'>돌아가기</a></p>")
            elif self.path == "/notify":
                schedule.run_notifications(self.home)
                body = page("알림 갱신", "<p>갱신됨(중복 생성 없음). <a href='/'>돌아가기</a></p>")
            else:
                return self._send("없음", code=404)
            self._send(body)
        except Exception as e:
            self._send(page("거부됨", f"<p class='bad'>{escape(self._err_text(e) if self.remote else str(e))}</p>"), code=400)

    def log_message(self, *a):
        pass


def make_cloud_handler(home, readonly_web: bool = False, allow_exps=None,
                       include_unlinked: bool = False, api_key: str | None = None,
                       mcp_only: bool = False, cors_origins=None):
    """원격·컨테이너 배포용 HTTP 핸들러 서브클래스를 생성한다(기본 H 클래스 전역 상태를 오염시키지 않음)."""
    from .mcp_server import Server
    srv_mcp = Server(home, allow_exps, include_unlinked)
    return type("CloudH", (H,), {
        "home": home,
        "remote": True,
        "readonly_web": readonly_web or mcp_only,
        "mcp_server": srv_mcp,
        "api_key": api_key,
        "mcp_only": mcp_only,
        "cors_origins": cors_origins,
    })


def serve_cloud(home, host: str = "0.0.0.0", port: int = 8000, readonly_web: bool = False,
                allow_exps=None, include_unlinked: bool = False, api_key: str | None = None,
                mcp_only: bool = False, cors_origins=None):
    """Be My Agent 빌더·클라우드 배포용 통합 서버(Streamable HTTP MCP `/mcp` + 웹 탐색기 `/` + `/health`).
    mcp_only=True이면 웹 탐색기·파일 내려받기 경로를 모두 닫고 /mcp·/health만 연다(데이터 반출 통로 최소화)."""
    from http.server import ThreadingHTTPServer
    handler = make_cloud_handler(home, readonly_web=readonly_web, allow_exps=allow_exps,
                                 include_unlinked=include_unlinked, api_key=api_key,
                                 mcp_only=mcp_only, cors_origins=cors_origins)
    srv = ThreadingHTTPServer((host, port), handler)
    mode = "닫힘(MCP 전용)" if mcp_only else ("읽기 전용" if readonly_web else "자료 추가 허용")
    auth = "켜짐" if api_key else "꺼짐"
    print(f"labtrace 배포 서버 시작: http://{host}:{port}/  |  MCP: http://{host}:{port}/mcp  |  웹: {mode}  |  MCP 인증: {auth}", flush=True)
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        srv.server_close()
    return 0


def serve(home, port=8765, open_browser=False):
    import threading
    import webbrowser
    url = f"http://127.0.0.1:{port}/"
    H.home = home
    try:
        srv = ThreadingHTTPServer(("127.0.0.1", port), H)   # 큰 파일 업로드 중에도 미리 보기·검색이 막히지 않게
    except OSError as e:  # 포트 사용 중: 이미 켜져 있을 가능성이 큼
        print(f"포트 {port}을(를) 열 수 없습니다({e}). labtrace가 이미 켜져 있다면 브라우저에서 {url} 을 여세요. "
              f"다른 프로그램이 쓰고 있다면 --port 8766 처럼 바꾸세요.")
        if open_browser:
            webbrowser.open(url)
        return 1
    print(f"{url}  (이 PC에서만 접속 가능 · 이 창을 닫거나 Ctrl+C로 종료)", flush=True)
    if open_browser:  # 서버가 포트를 연 뒤에 브라우저를 연다
        threading.Timer(0.3, webbrowser.open, [url]).start()
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        pass
    return 0
