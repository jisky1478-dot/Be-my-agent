"""메인 화면(검색 + 미리 보기 + 끌어다 놓기)과 JSON API. web.H가 경로를 넘겨준다.

화면 구성: 위 검색창(한국어 질문) · 빠른 실행 버튼 · 왼쪽 결과 목록(파일명·날짜·위치·내용) · 오른쪽 파일 화면.
"""
from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import urllib.parse
from html import escape
from pathlib import Path

from . import experiments, library, locate as locate_mod, versions
from .brief import md_to_html

BADGE = {"엑셀": "XLSX", "PPT": "PPTX", "PDF": "PDF", "문장": "보고서", "버전": "보고서", "측정행": "측정표", "원본": "원본",
         "작업": "일정", "알림": "일정", "실험": "설계", "설계": "설계"}
GROUP = {"XLSX": "엑셀", "PPTX": "PPT", "PDF": "PDF", "보고서": "보고서·슬라이드", "측정표": "측정값", "원본": "측정값",
         "일정": "일정", "설계": "설계"}


def _titles(home):
    return {e["id"]: e["title"] for e in experiments.list_experiments(home)}


def _pv(**kw) -> str:
    return urllib.parse.urlencode({k: v for k, v in kw.items() if v not in (None, "")})


def _snippet(text: str, query: str, width: int = 160) -> str:
    """긴 글(PDF 쪽 등)은 검색어가 처음 나오는 부분을 중심으로 잘라 보여 준다."""
    if len(text) <= width:
        return text
    low = text.lower()
    pos = min((low.find(t.lower()) for t in query.split() if t and low.find(t.lower()) >= 0), default=0)
    start = max(0, pos - width // 3)
    end = min(len(text), start + width)
    return ("…" if start else "") + text[start:end] + ("…" if end < len(text) else "")


def to_items(home, results: list[dict], query: str = "") -> list[dict]:
    T = _titles(home)
    out = []
    for d in results:
        k = d["kind"]
        badge = BADGE.get(k, k)
        et = T.get(d["exp"], d["exp"])
        vers = d.get("versions") or ([d["version"]] if d.get("version") else [])
        v0 = vers[0] if vers else d.get("version")
        loc = d["where"]
        if k in ("엑셀", "PPT", "PDF"):
            title = Path(d.get("file") or d["where"]).name
            loc = d.get("loc", "")
            if " · 부분 일치" in d["where"]:
                loc += " ·" + d["where"].split(" ·", 1)[1].split("부분 일치", 1)[0] + "부분 일치" + d["where"].split("부분 일치", 1)[1]
            pv = _pv(t="file", id=d.get("file_id"), loc=d.get("loc", ""), q=query)
        elif k == "문장":
            m = re.search(r"슬라이드 (\d+)", d["where"])
            title = f"{et} — 보고서 {','.join(vers)}"
            pv = _pv(t="report", v=v0, el=d.get("element"), slide=m.group(1) if m else None, q=query)
        elif k == "버전":
            title = f"{et} — 버전 {d.get('version')}"
            pv = _pv(t="report", v=d.get("version"), q=query)
        elif k == "측정행":
            title = f"{et} — 측정표 {','.join(vers)}"
            loc = f"{d.get('row_ref', '')} · {d['where']}"
            pv = _pv(t="rows", v=v0, row=d.get("row_ref"), q=query)
        elif k == "원본":
            title = f"{et} — 원본 측정 파일"
            pv = _pv(t="raw", id=d["text"].split()[0], q=query)
        elif k in ("작업", "알림"):
            title = f"{et} — 진행표"
            m = re.search(r"진행표 (\S+)", d["where"])
            pv = _pv(t="exp", exp=d["exp"], task=m.group(1) if m else None, q=query)
        else:
            title = f"{et} — 설계 카드"
            pv = _pv(t="exp", exp=d["exp"], q=query)
        role = (d.get("role") or "").strip()
        out.append({"badge": badge, "group": GROUP.get(badge, "기타"), "title": title, "date": d.get("date") or "",
                    "loc": loc, "exp": et if d["exp"] not in ("폴더", "—") else "",
                    "text": _snippet(d["text"], query), "role": role.removeprefix("폴더 자료").strip() if k in ("엑셀", "PPT", "PDF") else role,
                    "label": d.get("label", ""), "confidence": d.get("confidence", ""), "pv": pv})
    return out


def locate_items(home, res: dict, query: str = "") -> list[dict]:
    T = _titles(home)
    out = []
    for h in res["hits"]:
        et = T.get(h["experiment"], h["experiment"])
        for r in h["rows"]:
            out.append({"badge": "측정표", "group": "측정값", "title": f"{et} — 측정표 {h['version']}", "date": "",
                        "loc": f"{r['row_ref']} · 원본 줄 {r['line']}", "role": h["role"], "confidence": "직접",
                        "text": f"배합 {r['formulation']} · 배치 {r['batch_id']} · {r['value']} {r['unit']}",
                        "exp": et, "label": "", "pv": _pv(t="rows", v=h["version"], row=r["row_ref"], q=query)})
        for e in h["elements"]:
            loc = e["section"] + (f" · 슬라이드 {e['slide']}" if e["slide"] else "")
            out.append({"badge": "보고서", "group": "보고서·슬라이드", "title": f"{et} — 보고서 {h['version']}", "date": "",
                        "loc": loc, "role": h["role"], "confidence": e["confidence"], "text": e["text"], "exp": et,
                        "label": e["label"],
                        "pv": _pv(t="report", v=h["version"], el=e["id"], slide=e["slide"], q=query)})
    ext = to_items(home, res.get("external") or [], query)
    for it, d in zip(ext, res.get("external") or []):
        it["confidence"] = d.get("confidence", "")
    return out + ext


AUDIT_ROLE = {"불일치": "⚠ 불일치", "초안에서 바뀜": "초안에서 바뀜", "초안과 일치": "⚠ 승인 전 초안 값", "일치": "일치 ✓ 승인본"}


def audit_items(res: dict) -> list[dict]:
    out = []
    for x in res["items"]:
        out.append({"badge": BADGE.get(x["kind"], x["kind"]), "group": x["status"], "title": Path(x["file"]).name,
                    "date": x["date"], "loc": f"{x['loc']} · {x['what']}", "exp": x["exp_title"],
                    "text": x["message"], "role": AUDIT_ROLE[x["status"]], "label": f"파일 값 {x['ext']}",
                    "confidence": "", "pv": _pv(t="file", id=x["file_id"], loc=x["loc"], q=x["ext"])})
    return out


def _md_inner(md: str) -> str:
    html = md_to_html(md, "")
    return html.split("<body>", 1)[1].rsplit("</body>", 1)[0]


def ask(home, q: str) -> dict:
    from .agent import Agent
    ans = Agent(home).ask(q)
    it = ans.intent
    from .agent import TOOL_KO
    shown = {k: v for k, v in it.args.items() if not k.startswith("_")}
    interp = {"tool": it.tool, "tool_ko": TOOL_KO.get(it.tool, it.tool or ""), "args": shown, "source": it.source,
              "note": it.note}
    if it.clarify:
        return {"mode": "clarify", "interp": interp, "message": it.clarify}
    if it.tool in (None, "help"):
        return {"mode": "help", "interp": interp, "text": ans.render()}
    if ans.is_error:
        return {"mode": "text", "interp": interp, "title": "처리하지 못했습니다", "html": f"<pre>{escape(ans.text)}</pre>",
                "plain": ans.text}
    terms = shown.get("query") or " ".join(str(v) for v in shown.values() if isinstance(v, str))
    if it.tool == "find":
        res = (ans.structured or {}).get("results", [])
        return {"mode": "list", "interp": interp, "items": to_items(home, res, terms),
                "partial": bool((ans.structured or {}).get("partial")), "count": (ans.structured or {}).get("count", 0)}
    if it.tool == "where_to_fix":
        return {"mode": "list", "interp": interp, "items": locate_items(home, ans.structured or {"hits": []}, terms),
                "count": None, "summary": ans.text.splitlines()[0]}
    if it.tool == "audit_numbers":
        from . import audit
        res = audit.audit(home, shown.get("experiment"), include_ok=True)
        return {"mode": "list", "interp": interp, "items": audit_items(res), "count": len(res["items"]),
                "summary": audit.to_text(res).splitlines()[0], "audit": res["summary"]}
    if it.tool in ("brief_experiment", "brief_schedule"):
        return {"mode": "text", "interp": interp, "title": "즉시 정리", "html": _md_inner(ans.text), "plain": ans.text}
    return {"mode": "text", "interp": interp, "title": TOOL_KO.get(it.tool, it.tool),
            "html": f"<pre>{escape(ans.text)}</pre>", "plain": ans.text}


def recent_items(home, limit=30) -> list[dict]:
    T = _titles(home)
    out = []
    for r in library.recent(home, limit):
        out.append({"badge": {"엑셀": "XLSX", "PPT": "PPTX"}.get(r["kind"], r["kind"]), "group": r["kind"], "title": Path(r["relpath"]).name,
                    "date": r["date_hint"] or "", "loc": f"{r['n_chunks']}개 조각 색인 · 추가 {str(r['scanned_at'])[:16].replace('T', ' ')}",
                    "text": r["relpath"], "exp": T.get(r["experiment_id"], r["experiment_id"] or ""), "role": "",
                    "label": "", "confidence": "", "pv": _pv(t="file", id=r["id"])})
    return out


def state(home) -> dict:
    from .agent import load_settings
    st = load_settings(home)["llm"]
    return {"exps": [{"id": e["id"], "title": e["title"]} for e in experiments.list_experiments(home)],
            "stats": library.stats(home),
            "version": __import__("labtrace.web", fromlist=["__version__"]).__version__,
            "mode": f"로컬 LLM 보조({st['model']})" if st.get("enabled") and st.get("model") else "규칙 기반"}


def open_path(path: str, reveal: bool = False):
    """이 PC에서 파일을 연결 프로그램(엑셀·파워포인트)으로 열거나, 탐색기에서 위치를 보여 준다."""
    p = str(path)
    if sys.platform.startswith("win"):
        if reveal:
            subprocess.Popen(["explorer", "/select,", p])
        else:
            os.startfile(p)  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", "-R", p] if reveal else ["open", p])
    else:
        subprocess.Popen(["xdg-open", str(Path(p).parent) if reveal else p])


APP_HTML = r"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>labtrace — 연구 자료 에이전트</title>
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='7' fill='%230f5e57'/%3E%3Ccircle cx='14' cy='14' r='7' fill='none' stroke='white' stroke-width='3'/%3E%3Cpath d='M19 19l6 6' stroke='white' stroke-width='3.4' stroke-linecap='round'/%3E%3C/svg%3E">
<style>
:root{--bg:#f4f3ef;--panel:#fff;--ink:#1c2228;--muted:#69737d;--line:#e3e1da;--acc:#0f5e57;--acc2:#e6f0ee;--hl:#fff1c2;
--xl:#1d6f42;--pp:#c4502a;--rp:#2d5b9a;--ms:#6b4fa0;--sc:#a8771b;--ds:#56636f;--radius:10px}
*{box-sizing:border-box}html,body{height:100%;margin:0}
body{font-family:Pretendard,"Malgun Gothic","Apple SD Gothic Neo","Noto Sans KR",system-ui,sans-serif;background:var(--bg);color:var(--ink);
display:grid;grid-template-rows:auto auto 1fr auto;font-size:14px}
button{font:inherit;cursor:pointer}
.top{display:flex;align-items:center;gap:16px;padding:12px 20px;background:var(--panel);border-bottom:1px solid var(--line)}
.brand{display:flex;align-items:center;gap:9px;white-space:nowrap}.brand b{font-size:17px;letter-spacing:-.2px}
.brand span{color:var(--muted);font-size:12.5px}
#askf{flex:1;display:flex;max-width:860px;position:relative}
#q{flex:1;font:inherit;font-size:16px;padding:11px 16px 11px 42px;border:1.5px solid var(--line);border-radius:12px 0 0 12px;outline:none;background:#fbfbf9}
#q:focus{border-color:var(--acc);background:#fff;box-shadow:0 0 0 4px rgba(15,94,87,.10)}
#askf .ico{position:absolute;left:14px;top:50%;transform:translateY(-50%);opacity:.45}
#askf button{border:0;background:var(--acc);color:#fff;padding:0 22px;border-radius:0 12px 12px 0;font-weight:600}
.tools{display:flex;gap:8px;margin-left:auto}
.btn{border:1px solid var(--line);background:#fff;border-radius:9px;padding:8px 13px;color:var(--ink)}
.btn:hover{border-color:#c9c6bc;background:#faf9f6}.btn.pri{background:var(--acc);border-color:var(--acc);color:#fff}
.btn.icon{padding:8px 10px}
.chips{display:flex;gap:8px;padding:10px 20px;flex-wrap:wrap;align-items:center;border-bottom:1px solid var(--line);background:#faf9f6}
.chips .lbl{color:var(--muted);font-size:12.5px;margin-right:2px}
.chip{border:1px solid var(--line);background:#fff;border-radius:999px;padding:5px 12px;font-size:13px}
.chip:hover{border-color:var(--acc);color:var(--acc)}
main{display:grid;grid-template-columns:minmax(340px,38%) 1fr;min-height:0}
main.textmode{grid-template-columns:1fr}main.textmode #left{display:none}
#left{border-right:1px solid var(--line);display:flex;flex-direction:column;min-height:0;background:#fbfaf7}
#interp{padding:12px 16px 4px;color:var(--muted);font-size:12.5px;line-height:1.5}
#interp b{color:var(--ink)}#interp .src{display:inline-block;background:#eceae3;border-radius:5px;padding:0 6px;margin-left:4px;font-size:11.5px}
#filters{display:flex;gap:6px;padding:8px 16px;flex-wrap:wrap}
.flt{border:1px solid var(--line);background:#fff;border-radius:7px;padding:3px 9px;font-size:12.5px;color:var(--muted)}
.flt.on{background:var(--ink);color:#fff;border-color:var(--ink)}
#results{list-style:none;margin:0;padding:4px 10px 16px;overflow:auto;flex:1}
.item{display:grid;grid-template-columns:52px 1fr;gap:10px;padding:11px 10px;border-radius:var(--radius);cursor:pointer;border:1px solid transparent;margin-bottom:3px}
.item:hover{background:#fff;border-color:var(--line)}
.item.sel{background:#fff;border-color:var(--acc);box-shadow:0 1px 0 rgba(0,0,0,.03),inset 3px 0 0 var(--acc)}
.badge{font-size:10.5px;font-weight:700;letter-spacing:.3px;border-radius:6px;height:38px;display:flex;align-items:center;justify-content:center;color:#fff}
.b-XLSX{background:var(--xl)}.b-PDF{background:#a8322a}.b-PPTX{background:var(--pp)}.b-보고서{background:var(--rp)}.b-측정표,.b-원본{background:var(--ms)}
.b-일정{background:var(--sc)}.b-설계{background:var(--ds)}
.it-top{display:flex;gap:8px;align-items:baseline}
.it-title{font-weight:650;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;flex:1}
.it-date{color:var(--muted);font-size:12px;font-variant-numeric:tabular-nums;white-space:nowrap}
.it-loc{color:var(--acc);font-size:12.5px;margin:2px 0 3px}
.it-text{color:#3d464f;font-size:13px;line-height:1.45;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.tags{margin-top:5px;display:flex;gap:5px;flex-wrap:wrap}
.tag{font-size:11px;border-radius:5px;padding:1px 6px;background:#efede6;color:#4f5861}
.tag.warn{background:#fde8e4;color:#9b2d1f}.tag.ok{background:var(--acc2);color:var(--acc)}.tag.draft{background:#fff3d6;color:#8a5a00}
.audit-sum{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-top:6px}.as{font-weight:600;font-size:12px;border-radius:6px;padding:2px 8px}
.as.bad{background:#fde8e4;color:#9b2d1f}.as.dr{background:#fff3d6;color:#8a5a00}.as.ok{background:var(--acc2);color:var(--acc)}.as-n{font-size:12px;color:#6b737b}
mark{background:var(--hl);color:inherit;border-radius:2px;padding:0 1px}
#right{display:flex;flex-direction:column;min-height:0;background:var(--panel)}
#pv-head{display:flex;align-items:center;gap:12px;padding:12px 18px;border-bottom:1px solid var(--line);min-height:58px}
#pv-head .t{font-weight:700;font-size:15px}#pv-head .s{color:var(--muted);font-size:12.5px}
#pv-head .acts{margin-left:auto;display:flex;gap:6px}
#pv-body{flex:1;overflow:auto;padding:18px;background:#eeede8}
.pv-note{background:#fff8e0;border:1px solid #f0dfa6;color:#6b5300;border-radius:8px;padding:7px 11px;font-size:12.5px;margin-bottom:10px}
.xl{background:#fff;border:1px solid #d7d5cf;border-radius:6px;overflow:hidden}
.xl-grid{overflow:auto;max-height:calc(100vh - 270px)}
.xl table{border-collapse:collapse;font-size:12.5px;font-family:Calibri,"Malgun Gothic",sans-serif}
.xl th,.xl td{border:1px solid #e1e1e1;padding:3px 8px;white-space:nowrap;max-width:320px;overflow:hidden;text-overflow:ellipsis}
.xl th{background:#f3f3f1;color:#666;font-weight:500;position:sticky;top:0;z-index:1}
.xl tr th:first-child{position:sticky;left:0;z-index:2;text-align:right;min-width:42px}
.xl th.corner{z-index:3}.xl td.num{text-align:right;font-variant-numeric:tabular-nums}
.xl tr.hit td{background:#fff4cc}.xl tr.hit th{background:#f5c542;color:#000}
.xl-tabs{display:flex;gap:2px;padding:4px 6px;background:#f3f3f1;border-top:1px solid #ddd}
.sheet-tab{border:0;background:transparent;padding:4px 12px;font-size:12.5px;border-radius:4px 4px 0 0;color:#555}
.sheet-tab.on{background:#fff;color:var(--xl);font-weight:700;box-shadow:inset 0 -2px 0 var(--xl)}
.deck{max-width:min(1000px,calc((100vh - 340px) * 1.78));margin:0 auto}
.slide-wrap{margin:0 0 22px}.slide-wrap figcaption{font-size:12px;color:var(--muted);margin:0 0 5px}
.slide-wrap.target figcaption{color:var(--pp);font-weight:700}
.slide{position:relative;width:100%;background:#fff;container-type:inline-size;box-shadow:0 2px 10px rgba(0,0,0,.12);border-radius:3px;overflow:hidden}
.slide-wrap.target .slide{outline:3px solid #f5a35c;outline-offset:3px}
.sh{position:absolute;overflow:hidden}.sh img,img.sh{object-fit:contain}
.tx{line-height:1.2;padding:.4cqw .8cqw;font-family:"Malgun Gothic",Calibri,sans-serif;color:#222}.tx p{margin:0 0 .25em}
.tbl table{width:100%;height:100%;border-collapse:collapse}.tbl td,.tbl th{border:1px solid #9bb;padding:.2em .4em;text-align:left}
.tbl th{background:#dfe9ee}
.pv-chart{width:100%;height:100%}.pv-img-x,.pv-chart-x{display:flex;align-items:center;justify-content:center;background:#f1f1f1;color:#888;font-size:11px;border:1px dashed #bbb}
.notes{background:#fff;border:1px solid var(--line);border-top:0;padding:8px 12px;font-size:12.5px;color:#444}
.pv-tabs{display:flex;gap:4px;margin-bottom:10px}.pv-tab{border:1px solid var(--line);background:#fff;border-radius:7px;padding:5px 12px}
.pv-tab.on{background:var(--ink);color:#fff;border-color:var(--ink)}
.pdf-text p{margin:.2em 0;line-height:1.6}.pv-frame{width:100%;height:calc(100vh - 250px);border:1px solid var(--line);background:#fff;border-radius:6px}
.doc{background:#fff;border-radius:8px;padding:18px 22px;border:1px solid var(--line)}
table.plain{border-collapse:collapse;width:100%;font-size:13px;margin-bottom:12px}
table.plain td,table.plain th{border:1px solid var(--line);padding:5px 8px;text-align:left;vertical-align:top}
table.plain th{background:#f6f5f1;font-weight:600}table.plain tr.hit td{background:#fff4cc}
.answer{max-width:860px;margin:0 auto;background:#fff;border:1px solid var(--line);border-radius:12px;padding:26px 32px;line-height:1.65}
.answer h2{font-size:16px;margin:20px 0 6px;color:var(--acc)}.answer pre{white-space:pre-wrap;font-family:inherit;margin:0}
.welcome{max-width:640px;margin:7vh auto 0;text-align:center;color:var(--muted)}
.welcome h2{color:var(--ink);font-size:21px;margin:14px 0 8px}
.drop-card{border:2px dashed #bfc9c5;border-radius:16px;padding:34px 24px;background:#fbfbf9;margin-top:22px}
.drop-card .big{font-size:15px;color:var(--ink);font-weight:600}
.empty{padding:28px 18px;color:var(--muted);text-align:center;line-height:1.6}
footer{display:flex;gap:14px;align-items:center;padding:7px 20px;border-top:1px solid var(--line);background:var(--panel);font-size:12px;color:var(--muted)}
footer .lock{color:var(--acc);font-weight:600}footer a{color:var(--muted);cursor:pointer;text-decoration:underline}
#drop{position:fixed;inset:0;background:rgba(15,94,87,.88);display:none;align-items:center;justify-content:center;z-index:50;color:#fff}
#drop.on{display:flex}#drop .box{border:3px dashed rgba(255,255,255,.75);border-radius:22px;padding:56px 80px;text-align:center}
#drop .box b{font-size:24px;display:block;margin-bottom:8px}
.pop{position:fixed;right:20px;top:64px;width:360px;background:#fff;border:1px solid var(--line);border-radius:14px;box-shadow:0 12px 40px rgba(0,0,0,.16);padding:16px;z-index:40;display:none}
.pop.on{display:block}.pop h4{margin:0 0 10px;font-size:14px}.pop select{width:100%;padding:7px;border-radius:8px;border:1px solid var(--line);font:inherit;margin:4px 0 12px}
.pop .row{display:flex;gap:8px}.pop .row .btn{flex:1}
.pop .hint{font-size:12px;color:var(--muted);line-height:1.5;margin-top:10px}
#toast{position:fixed;right:20px;bottom:44px;width:380px;max-height:50vh;overflow:auto;background:#1f2a30;color:#e9eef0;border-radius:12px;padding:12px 14px;font-size:12.5px;display:none;z-index:60;box-shadow:0 10px 30px rgba(0,0,0,.25)}
#toast.on{display:block}#toast .x{position:sticky;float:right;top:0;margin:-4px -6px 0 8px;width:26px;height:26px;border:0;border-radius:7px;background:rgba(255,255,255,.1);color:#e9eef0;font-size:13px;line-height:26px;padding:0}
#toast .x:hover{background:rgba(255,255,255,.25)}#toast .ln{display:flex;gap:8px;padding:2px 0}#toast .st{min-width:74px;font-weight:700}
#toast .ok{color:#7fd6a8}#toast .no{color:#ffb4a2}#toast .sk{color:#b6c2c8}
.kbd{font-size:11px;border:1px solid #d5d2c8;border-bottom-width:2px;border-radius:4px;padding:0 5px;background:#fff;color:#555}
</style></head><body>
<header class="top">
  <div class="brand"><svg width="26" height="26" viewBox="0 0 32 32"><rect width="32" height="32" rx="7" fill="#0f5e57"/><circle cx="14" cy="14" r="7" fill="none" stroke="#fff" stroke-width="3"/><path d="M19 19l6 6" stroke="#fff" stroke-width="3.4" stroke-linecap="round"/></svg>
  <b>labtrace</b><span>연구 자료 에이전트</span></div>
  <form id="askf" autocomplete="off"><svg class="ico" width="18" height="18" viewBox="0 0 24 24"><circle cx="10" cy="10" r="7" fill="none" stroke="#000" stroke-width="2"/><path d="M15 15l6 6" stroke="#000" stroke-width="2"/></svg>
  <input id="q" placeholder="무엇을 찾을까요?  예) m2 어디 있었지 · 프로브 교체 언제였지 · 쿠키 실험 정리해줘" autofocus><button>찾기</button></form>
  <div class="tools"><button class="btn pri" id="b-add">＋ 자료 추가</button><button class="btn" id="b-recent">최근 자료</button>
  <button class="btn icon" id="b-quit" title="에이전트 종료">⏻</button></div>
</header>
<div class="chips" id="chips"><span class="lbl">바로 정리</span></div>
<main id="main">
  <section id="left"><div id="interp"></div><div id="filters"></div><ol id="results"></ol></section>
  <section id="right"><div id="pv-head"></div><div id="pv-body"></div></section>
</main>
<footer><span class="lock">🔒 이 PC 안에서만 처리</span><span id="f-stats"></span><span id="f-mode"></span>
<span style="margin-left:auto"><span class="kbd">Ctrl</span>+<span class="kbd">K</span> 검색창 · <span class="kbd">↑</span><span class="kbd">↓</span> 결과 이동 · <a id="f-lib">자료함 폴더 열기</a></span></footer>
<div id="drop"><div class="box"><b>여기에 놓으면 자료함에 추가됩니다</b>엑셀(.xlsx) · PPT(.pptx) · PDF · 폴더째 가능 — 원본은 그대로 두고 이 PC 안에 복사합니다<div id="drop-exp" style="margin-top:12px;opacity:.9"></div></div></div>
<div class="pop" id="pop"><h4>자료 추가</h4>
  <label style="font-size:12.5px;color:#69737d">어느 실험 자료인가요? (선택)</label><select id="sel-exp"></select>
  <div class="row"><button class="btn" id="b-files">파일 선택</button><button class="btn" id="b-dir">폴더 선택</button></div>
  <div class="hint">엑셀·PPT·PDF를 넣을 수 있습니다. 탐색기에서 파일·폴더를 <b>이 창 아무 곳에나 끌어다 놓으세요.</b><br>원본은 옮기지 않고 이 PC의 자료함에 복사한 뒤 바로 검색할 수 있게 만듭니다.</div></div>
<div id="toast"></div>
<input type="file" id="in-files" multiple accept=".xlsx,.xlsm,.pptx,.pdf" hidden><input type="file" id="in-dir" webkitdirectory multiple hidden>
<script>
const $=s=>document.querySelector(s), H={'X-Labtrace':'1'};
let ITEMS=[], SEL=-1, FILTER='전체', STATE={exps:[]}, LASTQ='';
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
function mark(s,q){let h=esc(s);(q||'').split(/\s+/).filter(t=>t.length>0).sort((a,b)=>b.length-a.length).forEach(t=>{
  h=h.replace(new RegExp(esc(t).replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'gi'),m=>'<mark>'+m+'</mark>')});return h}
async function api(path,opt){const r=await fetch(path,opt);if(!r.ok)throw new Error(await r.text());return r.json()}
async function loadState(){STATE=await api('/api/state');const s=STATE.stats;
  $('#f-stats').textContent=`자료함 파일 ${s.indexed}개`+(s.last?` · 마지막 추가 ${s.last.slice(0,16).replace('T',' ')}`:'');
  $('#f-mode').textContent='해석: '+STATE.mode+' · 버전 v'+STATE.version;
  const opts='<option value="">연결 안 함(미분류)</option>'+STATE.exps.map(e=>`<option value="${esc(e.id)}">${esc(e.title)}</option>`).join('');
  $('#sel-exp').innerHTML=opts;
  const c=$('#chips');c.querySelectorAll('.chip').forEach(x=>x.remove());
  const add=(t,q)=>{const b=document.createElement('button');b.className='chip';b.textContent=t;b.onclick=()=>run(q);c.appendChild(b)};
  add('이번 주 일정','이번 주 일정 정리해줘');add('다음 주 마감','다음 주 일정 정리해줘');add('지난 주 일정','지난 주 일정 정리해줘');
  STATE.exps.forEach(e=>add(e.title+' 정리',e.title+' 실험 정리해줘'));add('숫자 대조','숫자 맞는지 확인해줘');add('실험 목록','실험 목록 보여줘');add('도움말','도움말')}
function setMain(text){$('#main').classList.toggle('textmode',!!text)}
function interp(i,extra){if(!i){$('#interp').innerHTML='';return}
  const a=Object.entries(i.args||{}).filter(([k,v])=>k!=='limit'&&v!==''&&v!=null).map(([k,v])=>`${esc(k)}=${esc(Array.isArray(v)?v.join(','):(typeof v==='object'?JSON.stringify(v):v))}`).join(' · ');
  $('#interp').innerHTML=`🔎 이렇게 이해했어요: <b>${esc(i.tool_ko)}</b>${a?' — '+a:''}<span class="src">${esc(i.source)}</span>${i.note?'<br>'+esc(i.note):''}${extra||''}`}
function filters(){const g={};ITEMS.forEach(x=>g[x.group]=(g[x.group]||0)+1);const ks=Object.keys(g);
  if(ks.length<2){$('#filters').innerHTML='';return}
  $('#filters').innerHTML=['전체',...ks].map(k=>`<button class="flt${k===FILTER?' on':''}" data-k="${esc(k)}">${esc(k)} ${k==='전체'?ITEMS.length:g[k]}</button>`).join('');
  $('#filters').querySelectorAll('.flt').forEach(b=>b.onclick=()=>{FILTER=b.dataset.k;filters();list()})}
function tags(x){const t=[];if(x.exp)t.push(`<span class="tag">${esc(x.exp)}</span>`);
  if(x.role)t.push(`<span class="tag ${/승인본$/.test(x.role)&&!/이전/.test(x.role)?'ok':/초안/.test(x.role)?'draft':/⚠|이전/.test(x.role)?'warn':''}">${esc(x.role)}</span>`);
  if(x.label)t.push(`<span class="tag">${esc(x.label)}</span>`);if(x.confidence)t.push(`<span class="tag ${x.confidence==='모호'?'warn':''}">신뢰: ${esc(x.confidence)}</span>`);
  return t.length?`<div class="tags">${t.join('')}</div>`:''}
function visible(){return ITEMS.map((x,i)=>[x,i]).filter(([x])=>FILTER==='전체'||x.group===FILTER)}
function list(empty){const v=visible();
  $('#results').innerHTML=v.length?v.map(([x,i])=>`<li class="item${i===SEL?' sel':''}" data-i="${i}"><div class="badge b-${esc(x.badge)}">${esc(x.badge)}</div>
  <div><div class="it-top"><div class="it-title" title="${esc(x.title)}">${esc(x.title)}</div><div class="it-date">${esc(x.date)}</div></div>
  <div class="it-loc">${esc(x.loc)}</div><div class="it-text">${mark(x.text,LASTQ)}</div>${tags(x)}</div></li>`).join(''):`<div class="empty">${empty||'결과가 없습니다.'}</div>`;
  $('#results').querySelectorAll('.item').forEach(li=>li.onclick=()=>pick(+li.dataset.i))}
async function pick(i,extra){SEL=i;document.querySelectorAll('.item').forEach(li=>li.classList.toggle('sel',+li.dataset.i===i));
  const li=document.querySelector(`.item[data-i="${i}"]`);if(li)li.scrollIntoView({block:'nearest'});
  const x=ITEMS[i];if(!x)return;$('#pv-head').innerHTML=`<div><div class="t">${esc(x.title)}</div><div class="s">불러오는 중…</div></div>`;
  $('#pv-body').innerHTML='';const p=await api('/api/preview?'+x.pv+(extra||''));showPreview(p,x)}
function showPreview(p,x){const acts=(p.actions||[]).includes('open')?`<div class="acts"><button class="btn" id="a-open">원본 열기</button><button class="btn" id="a-rev">폴더에서 보기</button></div>`:'';
  $('#pv-head').innerHTML=`<div><div class="t">${esc(p.title)}</div><div class="s">${esc(p.sub||'')}</div></div>${acts}`;
  $('#pv-body').innerHTML=p.html;
  if(acts){$('#a-open').onclick=()=>openFile(p.file_id,false);$('#a-rev').onclick=()=>openFile(p.file_id,true)}
  $('#pv-body').querySelectorAll('.sheet-tab').forEach(b=>b.onclick=()=>pick(SEL,'&sheet='+encodeURIComponent(b.dataset.sheet)));
  $('#pv-body').querySelectorAll('.pv-tab').forEach(b=>b.onclick=()=>{$('#pv-body').querySelectorAll('.pv-tab').forEach(t=>t.classList.toggle('on',t===b));
    $('#pv-body').querySelectorAll('.pv-pane').forEach(p=>p.hidden=p.dataset.i!==b.dataset.i)});
  const f=$('#pv-body').querySelector('iframe');if(f)f.onload=()=>{try{const d=f.contentDocument,st=d.createElement('style');
    st.textContent='.el:target,.hl{background:#fff1c2!important;outline:2px solid #e3b400;border-radius:4px}body{padding:0 12px}';d.head.appendChild(st);
    const t=f.dataset.el&&d.getElementById(f.dataset.el);if(t){t.classList.add('hl');t.scrollIntoView({block:'center'})}}catch(e){}};
  const t=[...$('#pv-body').querySelectorAll('#pv-target')].find(e=>e.offsetParent!==null);
  if(t)setTimeout(()=>t.scrollIntoView({block:t.classList.contains('slide-wrap')?'start':'center'}),30)}
async function openFile(id,reveal){try{await api('/api/open',{method:'POST',headers:{...H,'Content-Type':'application/json'},body:JSON.stringify({id,reveal})})}catch(e){toast([['오류',String(e.message||e),'no']])}}
function rightMsg(title,html){$('#pv-head').innerHTML=`<div><div class="t">${esc(title)}</div></div>`;$('#pv-body').innerHTML=html}
async function run(q){q=(q||'').trim();if(!q)return;$('#q').value=q;LASTQ='';setMain(false);
  $('#results').innerHTML='<div class="empty">찾는 중…</div>';let r;
  try{r=await api('/api/ask?q='+encodeURIComponent(q))}catch(e){rightMsg('오류',`<div class="pv-note">${esc(e.message)}</div>`);return}
  FILTER='전체';SEL=-1;ITEMS=[];interp(r.interp);
  if(r.mode==='list'){ITEMS=r.items;LASTQ=(r.interp.args&&r.interp.args.query)||q;filters();
    list('찾지 못했습니다. 다른 표현·약어·ID로 다시 물어보세요.');if(ITEMS.length)pick(0);
    else rightMsg('결과 없음','<div class="welcome"><p>파일명·측정 ID·장비명처럼 자료에 실제로 적힌 단어로 찾아보세요.</p></div>');
    if(r.partial)interp(r.interp,'<br><b>⚠ 모든 단어가 들어간 자료가 없어, 일부 단어만 맞는 결과를 보여 줍니다.</b>');
    if(r.audit){const a=r.audit;interp(r.interp,`<div class="audit-sum"><span class="as bad">불일치 ${a['불일치']}</span><span class="as dr">초안에서 바뀜 ${a['초안에서 바뀜']}</span><span class="as dr">초안과 일치 ${a['초안과 일치']}</span><span class="as ok">일치 ${a['일치']}</span><span class="as-n">엑셀·PPT의 표·차트·측정 행 숫자를 승인본/초안 계산값과 표시 자릿수 기준으로 맞대어 봤습니다. 파일은 고치지 않습니다.</span></div>`)}
    return}
  setMain(true);$('#filters').innerHTML='';
  if(r.mode==='text'){$('#pv-head').innerHTML=`<div><div class="t">${esc(r.title)}</div><div class="s">${esc(r.interp.tool_ko)} · ${esc(r.interp.source)}</div></div><div class="acts"><button class="btn" id="a-copy">복사</button><button class="btn" id="a-print">인쇄</button></div>`;
    $('#pv-body').innerHTML=`<div class="answer">${r.html}</div>`;$('#a-copy').onclick=async()=>{await navigator.clipboard.writeText(r.plain);$('#a-copy').textContent='복사됨 ✓'};
    $('#a-print').onclick=()=>{const w=window.open('');w.document.write('<meta charset=utf-8><body style="font-family:Malgun Gothic;max-width:800px;margin:2em auto;line-height:1.6">'+r.html);w.print()};return}
  if(r.mode==='clarify'){rightMsg('조금 더 알려 주세요',`<div class="answer"><p>❓ ${esc(r.message)}</p></div>`);return}
  rightMsg('사용법',`<div class="answer"><pre>${esc(r.text)}</pre></div>`)}
async function recent(){setMain(false);interp(null);FILTER='전체';LASTQ='';const r=await api('/api/recent');ITEMS=r.items;filters();
  $('#interp').innerHTML='최근 추가한 자료';list('아직 추가한 자료가 없습니다. 엑셀·PPT·PDF를 이 창에 끌어다 놓으세요.');if(ITEMS.length)pick(0);else welcome()}
function welcome(){setMain(false);rightMsg('시작하기',`<div class="welcome"><svg width="54" height="54" viewBox="0 0 32 32"><rect width="32" height="32" rx="7" fill="#0f5e57"/><circle cx="14" cy="14" r="7" fill="none" stroke="#fff" stroke-width="3"/><path d="M19 19l6 6" stroke="#fff" stroke-width="3.4" stroke-linecap="round"/></svg>
  <h2>예전 자료를 바로 찾고, 바로 정리합니다</h2><p>위 검색창에 평소 말투로 물어보세요. 결과를 누르면 이 자리에 그 파일 화면이 열립니다.</p>
  <div class="drop-card"><div class="big">📂 엑셀·PPT·PDF 파일이나 폴더를 이 창에 끌어다 놓으세요</div><p>원본은 그대로 두고, 이 PC 안의 자료함에 복사해 바로 검색할 수 있게 만듭니다.</p>
  <button class="btn pri" onclick="$('#pop').classList.add('on')">＋ 자료 추가</button></div></div>`)}
// ---------------- 업로드(끌어다 놓기)
function closeToast(){const t=$('#toast');clearTimeout(t._h);t.classList.remove('on')}
function toast(lines,keep){const t=$('#toast');
  t.innerHTML=`<button class="x" id="toast-x" title="닫기 (Esc)" aria-label="알림 닫기">✕</button>`+
    lines.map(([s,m,c])=>`<div class="ln"><span class="st ${c}">${esc(s)}</span><span>${esc(m)}</span></div>`).join('');
  $('#toast-x').onclick=closeToast;t.classList.add('on');clearTimeout(t._h);
  // 모두 성공이면 8초 뒤 자동으로 닫고, 실패가 하나라도 있으면 읽을 수 있게 직접 닫을 때까지 둔다
  if(!keep&&!lines.some(l=>l[2]==='no'))t._h=setTimeout(closeToast,8000)}
async function walk(entry,path,out){if(entry.isFile){await new Promise(r=>entry.file(f=>{out.push([f,path+f.name]);r()},()=>r()));return}
  if(entry.isDirectory){const rd=entry.createReader();let batch;do{batch=await new Promise(r=>rd.readEntries(r,()=>r([])));
    for(const e of batch)await walk(e,path+entry.name+'/',out)}while(batch.length)}}
async function upload(pairs){const exp=$('#sel-exp').value;if(!pairs.length)return;const log=[];let ok=0;
  for(let i=0;i<pairs.length;i++){const [f,rel]=pairs[i];toast([['추가 중',`${i+1}/${pairs.length} ${rel}`,'sk'],...log.slice(-12)],true);
    try{const r=await api('/api/upload',{method:'POST',body:f,headers:{...H,'X-Filename':encodeURIComponent(rel),'X-Mtime':String(Math.floor(f.lastModified/1000)),'X-Exp':exp}});
      const good=['추가됨','이름 바꿔 추가됨','이미 있음'].includes(r.status);if(good)ok++;
      log.push([r.status,r.file+(r.message?' — '+r.message:''),good?'ok':r.status==='건너뜀'?'sk':'no'])}
    catch(e){log.push(['실패',rel+' — '+(e.message||e),'no'])}}
  toast([['완료',`${pairs.length}개 중 ${ok}개 검색 가능`,'ok'],...log.slice(-14)]);await loadState();if(LASTQ)run($('#q').value);else recent()}
let dragN=0;
addEventListener('dragenter',e=>{if([...e.dataTransfer.types].includes('Files')){dragN++;$('#drop').classList.add('on');
  const s=$('#sel-exp');$('#drop-exp').textContent='연결할 실험: '+(s.selectedOptions[0]?s.selectedOptions[0].text:'미분류')+'  (자료 추가 버튼에서 변경)'}});
addEventListener('dragleave',e=>{if(--dragN<=0){dragN=0;$('#drop').classList.remove('on')}});
addEventListener('dragover',e=>e.preventDefault());
addEventListener('drop',async e=>{e.preventDefault();dragN=0;$('#drop').classList.remove('on');const out=[];
  const its=[...e.dataTransfer.items].map(i=>i.webkitGetAsEntry&&i.webkitGetAsEntry()).filter(Boolean);
  if(its.length){for(const en of its)await walk(en,'',out)}else{[...e.dataTransfer.files].forEach(f=>out.push([f,f.name]))}
  upload(out)});
$('#b-add').onclick=e=>{e.stopPropagation();$('#pop').classList.toggle('on')};
document.addEventListener('click',e=>{if(!$('#pop').contains(e.target)&&e.target!==$('#b-add'))$('#pop').classList.remove('on')});
$('#b-files').onclick=()=>$('#in-files').click();$('#b-dir').onclick=()=>$('#in-dir').click();
$('#in-files').onchange=e=>{upload([...e.target.files].map(f=>[f,f.name]));e.target.value='';$('#pop').classList.remove('on')};
$('#in-dir').onchange=e=>{upload([...e.target.files].map(f=>[f,f.webkitRelativePath||f.name]));e.target.value='';$('#pop').classList.remove('on')};
// ---------------- 기타
$('#askf').onsubmit=e=>{e.preventDefault();run($('#q').value)};
$('#b-recent').onclick=recent;
$('#f-lib').onclick=()=>api('/api/open-library',{method:'POST',headers:H}).catch(e=>toast([['오류',e.message,'no']]));
$('#b-quit').onclick=async()=>{if(!confirm('에이전트를 끌까요? (다시 켜려면 바탕화면 아이콘)'))return;try{await api('/api/shutdown',{method:'POST',headers:H})}catch(e){}
  document.body.innerHTML='<div class="welcome"><h2>labtrace를 껐습니다</h2><p>이 창을 닫아도 됩니다. 다시 켜려면 바탕화면의 labtrace 아이콘을 누르세요.</p></div>'};
addEventListener('keydown',e=>{if(e.key==='Escape'&&$('#toast').classList.contains('on')){closeToast();return}
  if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='k'){e.preventDefault();$('#q').focus();$('#q').select();return}
  if(document.activeElement===$('#q')&&!['ArrowDown','ArrowUp'].includes(e.key))return;const v=visible().map(([,i])=>i);if(!v.length)return;
  const k=v.indexOf(SEL);if(e.key==='ArrowDown'){e.preventDefault();pick(v[Math.min(v.length-1,k+1)])}
  if(e.key==='ArrowUp'){e.preventDefault();pick(v[Math.max(0,k-1)])}});
(async()=>{await loadState();const u=new URLSearchParams(location.search);if(u.get('q'))run(u.get('q'));
  else if(STATE.stats.indexed)recent();else{interp(null);list('검색 결과가 여기에 나옵니다.');welcome()}})();
</script></body></html>"""
