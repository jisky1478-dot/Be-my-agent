"""간단한 로컬 웹 UI (표준 라이브러리 http.server). 127.0.0.1에서만 연다.
화면: 개요(설계 카드·질문·진행표·알림) / 버전 상세 / 영향 지도 / 산출물 파일.
승인은 이름 입력 + 확인 체크가 있어야만 된다."""
from __future__ import annotations

import mimetypes
import urllib.parse
from html import escape
from http.server import BaseHTTPRequestHandler, HTTPServer

from . import design as design_mod, impact, schedule, versions
from .rawstore import verify_raw

CSS = """body{font-family:'Malgun Gothic',sans-serif;max-width:1100px;margin:1.5em auto;padding:0 1em;color:#222}
table{border-collapse:collapse;width:100%}td,th{border:1px solid #ddd;padding:.3em .5em;font-size:.9em;vertical-align:top}
.hit{background:#fff1d6}.ok{color:#666}.bad{color:#b00;font-weight:bold}.good{color:#2e6b3a}
.old{text-decoration:line-through;color:#999}.new{color:#000}nav a{margin-right:1em}code{font-size:.85em}"""


def page(title, body):
    return (f"<!DOCTYPE html><html lang='ko'><head><meta charset='utf-8'><title>{escape(title)}</title><style>{CSS}</style></head>"
            f"<body><nav><a href='/'>개요</a><a href='/versions'>버전</a></nav><h1>{escape(title)}</h1>{body}</body></html>")


def overview(home):
    d = versions.get_design(home)
    qs = design_mod.check(d)
    b = ["<h2>설계 카드</h2><table>"]
    for k, label in design_mod.FIELDS:
        b.append(f"<tr><th>{label}</th><td><code>{escape(str(d.get(k, '')))}</code></td></tr>")
    b.append("</table><h3>설계 점검 질문</h3><ul>" + ("".join(f"<li>{escape(q)}</li>" for q in qs) or "<li>없음</li>") + "</ul>")
    b.append("<h2>진행표</h2><table><tr><th>ID</th><th>작업</th><th>담당</th><th>예정</th><th>실제</th><th>상태</th><th>일탈</th><th>선행</th></tr>")
    for t in schedule.list_tasks(home):
        st = schedule.display_status(t)
        b.append(f"<tr><td>{t['id']}</td><td>{escape(t['name'])}</td><td>{escape(t['assignee'] or '')}</td>"
                 f"<td>{t['planned_start']}~{t['planned_end']}</td><td>{t['actual_start'] or '—'}~{t['actual_end'] or '—'}</td>"
                 f"<td class='{'bad' if '경과' in st else ''}'>{escape(st)}</td><td>{escape(t['deviation'])}</td><td>{','.join(t['predecessors'])}</td></tr>")
    b.append("</table><h2>알림(앱 내부)</h2><ul>")
    b += [f"<li>{escape(n['message'])}</li>" for n in schedule.open_notifications(home)] or ["<li>없음</li>"]
    b.append("</ul><form method='post' action='/notify'><button>알림 갱신</button></form>")
    return page("연구 진행 개요", "".join(b))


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


class H(BaseHTTPRequestHandler):
    home = None

    def _send(self, body, ctype="text/html; charset=utf-8", code=200):
        data = body if isinstance(body, bytes) else body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        u = urllib.parse.urlparse(self.path)
        q = dict(urllib.parse.parse_qsl(u.query))
        try:
            if u.path == "/":
                return self._send(overview(self.home))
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
            return self._send(page("오류", f"<p class='bad'>{escape(str(e))}</p>"), code=400)
        self._send("없음", code=404)

    def do_POST(self):
        n = int(self.headers.get("Content-Length", 0))
        form = dict(urllib.parse.parse_qsl(self.rfile.read(n).decode("utf-8")))
        try:
            if self.path == "/approve":
                versions.approve(self.home, form["vid"], form.get("by", ""), confirm=form.get("confirm") == "1")
                body = page("승인 완료", f"<p>{escape(form['vid'])} 발행됨. <a href='/versions'>버전 목록</a></p>")
            elif self.path == "/notify":
                schedule.run_notifications(self.home)
                body = page("알림 갱신", "<p>갱신됨(중복 생성 없음). <a href='/'>돌아가기</a></p>")
            else:
                return self._send("없음", code=404)
            self._send(body)
        except Exception as e:
            self._send(page("거부됨", f"<p class='bad'>{escape(str(e))}</p>"), code=400)

    def log_message(self, *a):
        pass


def serve(home, port=8765):
    H.home = home
    srv = HTTPServer(("127.0.0.1", port), H)
    print(f"http://127.0.0.1:{port}/  (Ctrl+C로 종료)")
    srv.serve_forever()
