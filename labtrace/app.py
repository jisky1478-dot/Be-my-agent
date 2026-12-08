"""웹 애플리케이션 백엔드 어댑터 및 통합 에이전트 UI (v0.8).

구성:
- 상단 내비게이션: [labtrace 로고(홈)] · [홈] [에이전트 대화] [구간 내용 정리] [영향·시뮬레이션] [자료함] · [＋ 자료 추가]
- 워크스페이스: 좌측 에이전트 작업/대화 영역 + 우측 실시간 근거 파일 뷰어(엑셀 행·PPT 슬라이드·PDF 쪽·보고서 문장 강조)
"""
from __future__ import annotations

import json
import os
import re
import subprocess
import sys
import urllib.parse
from datetime import date
from html import escape
from pathlib import Path

from . import brief as brief_mod, experiments, impact, library, locate as locate_mod, search, versions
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


def _exp_citations(home, exp_id: str) -> list[dict]:
    """실험 정리 결과에 연결할 대표 근거 카드 목록."""
    out = []
    try:
        e = experiments.get(home, exp_id)
        lv = versions.latest(home, exp_id)
        for v, role in ((lv["approved"], "최신 승인본"), (lv["draft"], "초안(검토 전)")):
            if v:
                out.append({
                    "badge": "보고서",
                    "group": "보고서·슬라이드",
                    "title": f"{e['title']} — 보고서 {v['id']}",
                    "date": (v.get("approved_at") or v.get("created_at") or "")[:10],
                    "loc": f"버전 {v['id']}",
                    "exp": e["title"],
                    "text": v.get("change_reason") or "분석 보고서 및 발표 슬라이드",
                    "role": role,
                    "label": "",
                    "confidence": "직접",
                    "pv": _pv(t="report", v=v["id"]),
                })
        rows = home.q(
            "SELECT f.*, s.experiment_id FROM ext_files f JOIN sources s ON s.id=f.source_id "
            "WHERE f.status='색인됨' AND s.experiment_id=? ORDER BY f.date_hint DESC LIMIT 4",
            (exp_id,),
        )
        for r in rows:
            badge = {"엑셀": "XLSX", "PPT": "PPTX", "PDF": "PDF"}.get(r["kind"], r["kind"])
            out.append({
                "badge": badge,
                "group": GROUP.get(badge, "기타"),
                "title": Path(r["relpath"]).name,
                "date": r["date_hint"] or "",
                "loc": f"{r['n_chunks'] or 0}개 조각 색인",
                "exp": e["title"],
                "text": r["relpath"],
                "role": "연결 문서",
                "label": "",
                "confidence": "",
                "pv": _pv(t="file", id=r["id"]),
            })
    except Exception:
        pass
    return out


def ask(home, q: str) -> dict:
    from .agent import Agent, TOOL_KO
    ans = Agent(home).ask(q)
    it = ans.intent
    shown = {k: v for k, v in it.args.items() if not k.startswith("_")}
    tool_ko = "구간 내용 종합 정리" if (it.tool == "brief_schedule" and shown.get("include_content")) else TOOL_KO.get(it.tool, it.tool or "")
    interp = {"tool": it.tool, "tool_ko": tool_ko, "args": shown, "source": it.source, "note": it.note}
    if it.clarify:
        return {"mode": "clarify", "interp": interp, "message": it.clarify}
    if it.tool in (None, "help"):
        return {"mode": "help", "interp": interp, "text": ans.render()}
    if ans.is_error:
        return {"mode": "text", "interp": interp, "title": "처리하지 못했습니다", "html": f"<pre>{escape(ans.text)}</pre>",
                "plain": ans.text, "citations": []}
    terms = shown.get("query") or " ".join(str(v) for v in shown.values() if isinstance(v, str))
    if it.tool == "find":
        res = (ans.structured or {}).get("results", [])
        items = to_items(home, res, terms)
        groups: dict[str, int] = {}
        for x in items:
            groups[x["group"]] = groups.get(x["group"], 0) + 1
        g_txt = ", ".join(f"{k} {v}건" for k, v in groups.items())
        summary = (
            f"요청하신 조건으로 총 {(ans.structured or {}).get('count', len(items))}건({g_txt})의 근거 기록을 찾았습니다. "
            "아래 출처 카드를 클릭하면 오른쪽 화면에서 해당 엑셀 행·슬라이드·PDF 쪽이 바로 열립니다."
            if items else "일치하는 기록을 찾지 못했습니다. 핵심 단어나 측정 ID로 다시 질문해 보세요."
        )
        return {"mode": "list", "interp": interp, "items": items, "agent_summary": summary,
                "partial": bool((ans.structured or {}).get("partial")), "count": (ans.structured or {}).get("count", 0)}
    if it.tool == "where_to_fix":
        items = locate_items(home, ans.structured or {"hits": []}, terms)
        direct_n = sum(1 for x in items if x.get("confidence") == "직접")
        ext_n = len(items) - direct_n
        first_line = ans.text.splitlines()[0] if ans.text else ""
        summary = f"{first_line} — 자동 추적 대상(보고서·슬라이드) {direct_n}곳, 직접 열어 확인해야 할 외부 문서 {ext_n}곳입니다."
        return {"mode": "list", "interp": interp, "items": items, "count": len(items),
                "summary": first_line, "agent_summary": summary}
    if it.tool == "audit_numbers":
        from . import audit
        res = audit.audit(home, shown.get("experiment"), include_ok=True)
        sm = res["summary"]
        need = sm["불일치"] + sm["초안에서 바뀜"] + sm["초안과 일치"]
        summary = (f"엑셀·PPT {res['files_checked']}개 파일의 표·차트·측정 행 숫자 {len(res['items'])}개를 승인본/초안 계산값과 "
                   f"표시 자릿수 기준으로 대조했습니다. 확인할 곳 {need}곳(불일치 {sm['불일치']} · 초안에서 바뀜 {sm['초안에서 바뀜']} · "
                   f"초안과 일치 {sm['초안과 일치']}), 일치 {sm['일치']}곳. 파일은 고치지 않았습니다.")
        return {"mode": "list", "interp": interp, "items": audit_items(res), "count": len(res["items"]),
                "summary": audit.to_text(res).splitlines()[0], "agent_summary": summary, "audit": sm}
    if it.tool in ("brief_experiment", "brief_schedule"):
        cits = (ans.structured or {}).get("citations") or []
        if it.tool == "brief_experiment" and shown.get("experiment"):
            cits = _exp_citations(home, shown["experiment"])
        title = "구간 내용 종합 정리" if shown.get("include_content") else "즉시 정리 리포트"
        return {"mode": "text", "interp": interp, "title": title, "html": _md_inner(ans.text),
                "plain": ans.text, "citations": cits}
    cits = []
    if it.tool == "preview_correction" and shown.get("version"):
        ver = shown["version"]
        for fid in (ans.structured or {}).get("flagged", [])[:8]:
            cits.append({
                "badge": "보고서",
                "group": "보고서·슬라이드",
                "title": f"기준 버전 {ver} — 재검토 요소",
                "date": "",
                "loc": fid,
                "exp": "",
                "text": f"가정 정정 시 영향 받는 문서 요소 ({fid})",
                "role": "시뮬레이션 대상",
                "label": "",
                "confidence": "직접",
                "pv": _pv(t="report", v=ver, el=fid),
            })
    return {"mode": "text", "interp": interp, "title": tool_ko or it.tool,
            "html": f"<pre>{escape(ans.text)}</pre>", "plain": ans.text, "citations": cits}


def period_summary(home, q: dict) -> dict:
    """구간 내용 종합 정리 전용 API (/api/period)."""
    bounds = brief_mod.date_bounds(home)
    st = date.fromisoformat(q.get("from") or bounds["min"])
    en = date.fromisoformat(q.get("to") or bounds["max"])
    b = brief_mod.period_content_brief(
        home, st, en,
        query=(q.get("q") or "").strip() or None,
        exp=(q.get("exp") or "").strip() or None,
    )
    return {
        "title": f"구간 내용 종합 정리 ({b['start']} ~ {b['end']})",
        "start": b["start"],
        "end": b["end"],
        "doc_count": b["doc_count"],
        "exp_count": b["exp_count"],
        "task_count": b["task_count"],
        "elapsed_ms": b["elapsed_ms"],
        "html": _md_inner(b["markdown"]),
        "plain": b["markdown"],
        "citations": b["citations"],
    }


def whatif_sim(home, q: dict) -> dict:
    """수정 영향 위치 추적 및 저장 없는 가정 시뮬레이션 API (/api/whatif)."""
    action = q.get("action", "where")
    if action == "preview":
        ver = (q.get("version") or "").strip()
        row = (q.get("row") or "").strip()
        op = (q.get("op") or "set").strip()
        field = (q.get("field") or "batch_id").strip()
        val = (q.get("value") or "").strip()
        if not ver or not row:
            raise ValueError("기준 버전과 측정행 ID를 선택해 주세요.")
        corr = [(row, field, val)] if op == "set" else []
        excl = [row] if op == "exclude" else []
        if op == "set" and not val:
            raise ValueError("변경할 새 값을 입력해 주세요.")
        from .claims import SECTIONS
        v_rec = versions.get_version(home, ver)
        exp_title = _titles(home).get(v_rec["experiment_id"], v_rec["experiment_id"])
        im = impact.whatif(home, ver, corr, excl)
        txt = "※ 가정 미리 보기 — 실제 DB와 승인본 파일은 전혀 변경되지 않았습니다.\n\n" + impact.to_text(im)
        flagged = [e for e in im["elements"] if e["status"] != "영향 없음"]
        cits = []
        for e in flagged:
            if e["id"].startswith("fig.bar."):
                continue
            sec_name = SECTIONS.get(e["section"], e["section"])
            cits.append({
                "badge": "보고서",
                "group": "보고서·슬라이드",
                "title": f"버전 {ver} — {sec_name}",
                "date": "",
                "loc": f"{e['id']}" + (f" · 슬라이드 {e['slide']}" if e.get("slide") else ""),
                "exp": exp_title,
                "text": f"[{e['status']}] {e.get('text_new') or e.get('text_base') or ''}",
                "role": "; ".join(e.get("reasons") or [])[:80],
                "label": e.get("label", ""),
                "confidence": "직접",
                "pv": _pv(t="report", v=ver, el=e["id"], slide=e.get("slide")),
            })
        return {
            "action": "preview",
            "version": ver,
            "flagged_count": len(flagged),
            "html": f"<pre>{escape(txt)}</pre>",
            "plain": txt,
            "citations": cits,
        }

    row = (q.get("row") or "").strip() or None
    batch = (q.get("batch") or "").strip() or None
    form = (q.get("formulation") or "").strip() or None
    if not (row or batch or form):
        raise ValueError("측정행 ID, 배치 ID, 배합 중 하나를 선택하거나 입력해 주세요.")
    res = locate_mod.locate(home, row=row, batch=batch, formulation=form)
    term = row or batch or form or ""
    items = locate_items(home, res, term)
    direct_n = sum(1 for x in items if x.get("confidence") == "직접")
    ext_n = len(items) - direct_n
    return {
        "action": "where",
        "target": term,
        "direct_count": direct_n,
        "external_count": ext_n,
        "summary": f"'{term}' 변경 시 영향 범위: 보고서·슬라이드 직접 연결 {direct_n}곳 · 외부 파일 확인 필요 {ext_n}곳",
        "items": items,
    }


def recent_items(home, limit=30) -> list[dict]:
    T = _titles(home)
    out = []
    for r in library.recent(home, limit):
        badge = {"엑셀": "XLSX", "PPT": "PPTX"}.get(r["kind"], r["kind"])
        out.append({"badge": badge, "group": GROUP.get(badge, r["kind"]), "title": Path(r["relpath"]).name,
                    "date": r["date_hint"] or "", "loc": f"{r['n_chunks']}개 조각 색인 · 추가 {str(r['scanned_at'])[:16].replace('T', ' ')}",
                    "text": r["relpath"], "exp": T.get(r["experiment_id"], r["experiment_id"] or ""), "role": "",
                    "label": "", "confidence": "", "pv": _pv(t="file", id=r["id"])})
    return out


def state(home, remote: bool = False, readonly: bool = False) -> dict:
    from .agent import load_settings
    st = load_settings(home)["llm"]
    kind = "원격 LLM" if st.get("allow_remote") else "로컬 LLM"
    exps_out = []
    vers_out = []
    rows_set, batches_set, forms_set = [], [], []
    for e in experiments.list_experiments(home):
        d = versions.get_design(home, e["id"])
        lv = versions.latest(home, e["id"])
        is_demo = "합성 시나리오" in str(d.get("question", "")) or "가상" in str(d.get("owner", ""))
        exps_out.append({
            "id": e["id"],
            "title": e["title"],
            "question": d.get("question", ""),
            "approved": lv["approved"]["id"] if lv["approved"] else None,
            "draft": lv["draft"]["id"] if lv["draft"] else None,
            "is_demo": is_demo,
        })
        for v in versions.list_versions(home, e["id"]):
            vers_out.append({"id": v["id"], "exp": e["id"], "title": e["title"], "status": v["status"]})
            try:
                v_rows = versions.context(home, v["id"])["rows"]
                for r in v_rows:
                    if r["row_ref"] and r["row_ref"] not in rows_set:
                        rows_set.append(r["row_ref"])
                    if r["batch_id"] and r["batch_id"] not in batches_set:
                        batches_set.append(r["batch_id"])
                    if r["formulation"] and r["formulation"] not in forms_set:
                        forms_set.append(r["formulation"])
            except Exception:
                pass
    return {
        "exps": exps_out,
        "stats": library.stats(home),
        "bounds": brief_mod.date_bounds(home),
        "catalog": {"versions": vers_out, "rows": rows_set, "batches": batches_set, "forms": forms_set},
        "version": __import__("labtrace.web", fromlist=["__version__"]).__version__,
        "remote": remote,
        "readonly": readonly,
        "mode": f"{kind} 보조({st['model']})" if st.get("enabled") and st.get("model") else "결정적 규칙 엔진",
    }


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
<meta name="description" content="labtrace — 연구·품질 문서 추적, 구간 내용 종합 정리, 정정 영향 시뮬레이션 AI 에이전트">
<title>labtrace — 연구·문서 추적 에이전트</title>
<link rel="icon" href="data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 32 32'%3E%3Crect width='32' height='32' rx='8' fill='%230d655d'/%3E%3Ccircle cx='14' cy='14' r='6.5' fill='none' stroke='white' stroke-width='2.8'/%3E%3Cpath d='M19 19l5.5 5.5' stroke='white' stroke-width='3' stroke-linecap='round'/%3E%3C/svg%3E">
<style>
:root{
  --bg:#f4f6f8;--surface:#ffffff;--subtle:#f8fafc;--subtle2:#eef2f6;
  --ink:#0f172a;--ink2:#334155;--muted:#64748b;
  --line:#e2e8f0;--line-strong:#cbd5e1;
  --acc:#0d655d;--acc-hover:#094d47;--acc-soft:#e6f4f1;--acc-border:#99d5cf;
  --hl:#fef08a;--warn-bg:#fef2f2;--warn-ink:#991b1b;--warn-line:#fecaca;
  --draft-bg:#fffbeb;--draft-ink:#92400e;
  --radius:12px;--radius-sm:8px;
  --shadow-sm:0 1px 2px rgba(15,23,42,.05);
  --shadow-md:0 8px 24px rgba(15,23,42,.08);
}
*{box-sizing:border-box}
[hidden]{display:none!important}
html,body{height:100%;margin:0}
body{
  font-family:Pretendard,"Apple SD Gothic Neo","Malgun Gothic","Noto Sans KR",system-ui,-apple-system,sans-serif;
  background:var(--bg);color:var(--ink);font-size:14px;line-height:1.5;
  display:grid;grid-template-rows:58px 1fr 34px;overflow:hidden;
}
button,input,select,textarea{font:inherit}
button{cursor:pointer;transition:background .15s,border-color .15s,color .15s,box-shadow .15s}

/* 상단 내비게이션 바 */
.topbar{
  display:flex;align-items:center;gap:16px;padding:0 20px;
  background:var(--surface);border-bottom:1px solid var(--line);z-index:20;
}
.brand-btn{
  display:flex;align-items:center;gap:10px;border:0;background:transparent;padding:6px 8px;
  border-radius:var(--radius-sm);color:var(--ink);text-align:left;white-space:nowrap;
}
.brand-btn:hover{background:var(--subtle)}
.brand-btn h1{font-size:16px;font-weight:750;margin:0;letter-spacing:-.3px}
.brand-btn span{font-size:12px;color:var(--muted);font-weight:500}
.nav-tabs{display:flex;align-items:center;gap:4px;background:var(--subtle);padding:4px;border-radius:10px;border:1px solid var(--line)}
.nav-tab{
  border:0;background:transparent;color:var(--ink2);padding:6px 13px;border-radius:7px;
  font-size:13.5px;font-weight:600;display:flex;align-items:center;gap:6px;white-space:nowrap;
}
.nav-tab:hover{color:var(--ink);background:rgba(255,255,255,.65)}
.nav-tab.on{background:var(--surface);color:var(--acc);box-shadow:var(--shadow-sm)}
.nav-count{font-size:11px;background:var(--subtle2);color:var(--ink2);padding:1px 6px;border-radius:999px;font-weight:700}
.nav-tab.on .nav-count{background:var(--acc-soft);color:var(--acc)}
.top-actions{margin-left:auto;display:flex;align-items:center;gap:8px}
.btn{
  border:1px solid var(--line);background:var(--surface);color:var(--ink2);
  border-radius:var(--radius-sm);padding:7px 13px;font-size:13px;font-weight:600;
  display:inline-flex;align-items:center;gap:6px;white-space:nowrap;
}
.btn:hover{border-color:var(--line-strong);background:var(--subtle);color:var(--ink)}
.btn.pri{background:var(--acc);border-color:var(--acc);color:#fff}
.btn.pri:hover{background:var(--acc-hover);border-color:var(--acc-hover);color:#fff}
.btn.ghost{border-color:transparent;background:transparent;color:var(--muted)}
.btn.ghost:hover{background:var(--subtle);color:var(--ink)}
.btn.sm{padding:5px 10px;font-size:12px}

/* 전체 워크스페이스 레이아웃 */
#app-shell{min-height:0;overflow:hidden;display:flex;flex-direction:column}
.view{display:none;height:100%;min-height:0}
.view.on{display:flex}

/* 홈(시작 화면) */
#view-home{overflow:auto;flex-direction:column;align-items:center;padding:32px 24px 48px}
.home-wrap{width:100%;max-width:1040px}
.hero-box{
  background:var(--surface);border:1px solid var(--line);border-radius:16px;
  padding:28px 32px;box-shadow:var(--shadow-sm);margin-bottom:20px;
}
.hero-top{display:flex;align-items:flex-start;justify-content:space-between;gap:16px;margin-bottom:18px}
.hero-top h2{margin:0 0 6px;font-size:22px;letter-spacing:-.4px;color:var(--ink)}
.hero-top p{margin:0;color:var(--muted);font-size:14px}
.hero-form{display:flex;gap:10px}
.hero-input-wrap{flex:1;position:relative}
.hero-input-wrap svg{position:absolute;left:15px;top:50%;transform:translateY(-50%);color:var(--muted)}
.hero-input{
  width:100%;padding:13px 16px 13px 44px;font-size:15px;border:1.5px solid var(--line-strong);
  border-radius:11px;background:var(--subtle);color:var(--ink);outline:none;transition:border-color .15s,background .15s,box-shadow .15s;
}
.hero-input:focus{background:var(--surface);border-color:var(--acc);box-shadow:0 0 0 4px rgba(13,101,93,.10)}
.hero-examples{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-top:12px;font-size:12.5px;color:var(--muted)}
.ex-pill{
  border:1px solid var(--line);background:var(--surface);color:var(--ink2);
  border-radius:999px;padding:4px 11px;font-size:12px;
}
.ex-pill:hover{border-color:var(--acc);color:var(--acc);background:var(--acc-soft)}

.workflow-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:14px;margin-bottom:22px}
.audit-sum{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:6px 0}.as{font-weight:600;font-size:12px;border-radius:6px;padding:2px 8px}
.as.bad{background:#fde8e4;color:#9b2d1f}.as.dr{background:#fff3d6;color:#8a5a00}.as.ok{background:#dcfce7;color:#166534}
.wf-card{
  background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:20px;
  display:flex;flex-direction:column;justify-content:space-between;gap:14px;box-shadow:var(--shadow-sm);
}
.wf-card:hover{border-color:var(--acc-border)}
.wf-card h3{margin:0 0 6px;font-size:15.5px;color:var(--ink);letter-spacing:-.2px}
.wf-card p{margin:0;font-size:13px;color:var(--muted);line-height:1.55}
.wf-foot{display:flex;align-items:center;justify-content:space-between;padding-top:6px}

.home-Split{display:grid;grid-template-columns:1.15fr .85fr;gap:16px}
.panel-card{background:var(--surface);border:1px solid var(--line);border-radius:14px;padding:18px 20px;box-shadow:var(--shadow-sm)}
.panel-head{display:flex;align-items:center;justify-content:space-between;margin-bottom:12px}
.panel-head h3{margin:0;font-size:14.5px;font-weight:700}
.demo-banner{
  background:var(--acc-soft);border:1px solid var(--acc-border);color:var(--acc-hover);
  border-radius:10px;padding:10px 14px;font-size:12.5px;margin-bottom:18px;
  display:flex;align-items:center;justify-content:space-between;gap:12px;
}
.mini-list{list-style:none;margin:0;padding:0;display:flex;flex-direction:column;gap:6px}
.mini-row{
  display:flex;align-items:center;gap:10px;padding:8px 10px;border-radius:9px;
  border:1px solid transparent;cursor:pointer;background:var(--subtle);
}
.mini-row:hover{background:var(--surface);border-color:var(--line-strong)}
.mini-title{font-weight:600;font-size:13px;flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.mini-meta{font-size:12px;color:var(--muted);white-space:nowrap}

/* 좌우 분할 워크스페이스 (대화 · 구간정리 · 시뮬레이션 · 자료함 공통) */
#view-workspace{width:100%;display:none;grid-template-columns:minmax(390px,45%) 1fr;min-height:0}
#view-workspace.on{display:grid}
#view-workspace.wide{grid-template-columns:1fr}
#view-workspace.wide #right-pane{display:none}
#left-pane{
  border-right:1px solid var(--line);background:var(--surface);
  display:flex;flex-direction:column;min-height:0;overflow:hidden;
}
.pane-section{display:none;flex-direction:column;height:100%;min-height:0}
.pane-section.on{display:flex}
.sec-head{
  padding:14px 18px;border-bottom:1px solid var(--line);background:var(--surface);
  display:flex;align-items:center;justify-content:space-between;gap:10px;
}
.sec-head h2{margin:0;font-size:15.5px;font-weight:700;letter-spacing:-.2px}
.sec-head p{margin:2px 0 0;font-size:12px;color:var(--muted)}

/* 1) 에이전트 대화 탭 */
#chat-feed{flex:1;overflow:auto;padding:18px;display:flex;flex-direction:column;gap:16px;background:var(--subtle)}
.msg-user{
  align-self:flex-end;max-width:85%;background:var(--acc);color:#fff;
  padding:10px 15px;border-radius:14px 14px 3px 14px;font-size:14px;box-shadow:var(--shadow-sm);
}
.msg-agent{
  align-self:stretch;background:var(--surface);border:1px solid var(--line);
  border-radius:14px;padding:16px 18px;box-shadow:var(--shadow-sm);
}
.trace-bar{
  display:flex;align-items:center;flex-wrap:wrap;gap:6px;padding-bottom:10px;margin-bottom:10px;
  border-bottom:1px solid var(--subtle2);font-size:12px;color:var(--muted);
}
.trace-badge{
  background:var(--acc-soft);color:var(--acc);font-weight:700;padding:2px 8px;border-radius:6px;font-size:11.5px;
}
.trace-src{background:var(--subtle2);color:var(--ink2);padding:2px 7px;border-radius:5px;font-size:11px}
.agent-body{font-size:13.8px;line-height:1.65;color:var(--ink)}
.agent-body h2{font-size:15.5px;margin:14px 0 6px;color:var(--ink)}
.agent-body h3{font-size:14px;margin:12px 0 4px;color:var(--acc)}
.agent-body p{margin:6px 0}
.agent-body li{margin:3px 0}
.agent-body pre{white-space:pre-wrap;font-family:inherit;background:var(--subtle);padding:12px;border-radius:8px;border:1px solid var(--line);margin:6px 0;font-size:13px}
.cit-box{margin-top:12px;padding-top:10px;border-top:1px dashed var(--line)}
.cit-lbl{font-size:12px;font-weight:700;color:var(--ink2);margin-bottom:7px;display:flex;align-items:center;justify-content:space-between}
.cit-list{display:flex;flex-direction:column;gap:6px}
.chat-form{
  padding:12px 16px;border-top:1px solid var(--line);background:var(--surface);
  display:flex;gap:8px;align-items:center;
}
.chat-input{
  flex:1;padding:10px 14px;border:1.5px solid var(--line-strong);border-radius:10px;
  outline:none;font-size:14px;background:var(--subtle);
}
.chat-input:focus{background:var(--surface);border-color:var(--acc);box-shadow:0 0 0 3px rgba(13,101,93,.10)}

/* 2) 구간 내용 정리 탭 & 3) 영향 시뮬레이션 탭 폼 */
.form-card{padding:14px 18px;border-bottom:1px solid var(--line);background:var(--subtle);display:flex;flex-direction:column;gap:10px}
.preset-row{display:flex;flex-wrap:wrap;gap:5px;align-items:center}
.field-row{display:grid;grid-template-columns:1fr 1fr;gap:8px}
.field-group{display:flex;flex-direction:column;gap:4px}
.field-group label{font-size:11.5px;font-weight:650;color:var(--ink2)}
.inp{
  padding:7px 10px;border:1px solid var(--line-strong);border-radius:8px;
  background:var(--surface);color:var(--ink);font-size:13px;outline:none;width:100%;
}
.inp:focus{border-color:var(--acc)}
.scroll-out{flex:1;overflow:auto;padding:18px;background:var(--surface)}
.seg-switch{display:grid;grid-template-columns:1fr 1fr;gap:4px;background:var(--subtle2);padding:3px;border-radius:9px}
.seg-btn{border:0;background:transparent;padding:7px 10px;border-radius:7px;font-size:12.5px;font-weight:650;color:var(--ink2)}
.seg-btn.on{background:var(--surface);color:var(--acc);box-shadow:var(--shadow-sm)}

/* 4) 자료함·결과 리스트 아이템 */
.search-bar{padding:12px 16px;border-bottom:1px solid var(--line);display:flex;gap:8px;background:var(--subtle)}
#filters{display:flex;gap:5px;padding:8px 16px;flex-wrap:wrap;border-bottom:1px solid var(--line);background:var(--surface)}
.flt{border:1px solid var(--line);background:var(--surface);border-radius:999px;padding:3px 10px;font-size:12px;color:var(--muted);font-weight:600}
.flt.on{background:var(--ink);color:#fff;border-color:var(--ink)}
.res-list{list-style:none;margin:0;padding:10px 12px 20px;overflow:auto;flex:1;display:flex;flex-direction:column;gap:6px}
.item{
  display:grid;grid-template-columns:50px 1fr;gap:10px;padding:10px 11px;border-radius:10px;
  cursor:pointer;border:1px solid var(--line);background:var(--surface);transition:border-color .12s,background .12s;
}
.item:hover{border-color:var(--line-strong);background:var(--subtle)}
.item.sel{border-color:var(--acc);background:var(--acc-soft);box-shadow:inset 3px 0 0 var(--acc)}
.badge{
  font-size:10.5px;font-weight:750;letter-spacing:.2px;border-radius:7px;height:34px;
  display:flex;align-items:center;justify-content:center;
}
.b-XLSX{background:#dcfce7;color:#166534}.b-PDF{background:#fee2e2;color:#991b1b}.b-PPTX{background:#ffedd5;color:#9a3412}
.b-보고서{background:#dbeafe;color:#1e40af}.b-측정표,.b-원본{background:#ede9fe;color:#5b21b6}
.b-일정{background:#fef3c7;color:#92400e}.b-설계{background:#e2e8f0;color:#334155}
.it-top{display:flex;gap:8px;align-items:baseline}
.it-title{font-weight:650;font-size:13.2px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;flex:1;color:var(--ink)}
.it-date{color:var(--muted);font-size:11.5px;font-variant-numeric:tabular-nums;white-space:nowrap}
.it-loc{color:var(--acc);font-size:12px;font-weight:600;margin:2px 0}
.it-text{color:var(--ink2);font-size:12.5px;line-height:1.45;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.tags{margin-top:5px;display:flex;gap:5px;flex-wrap:wrap}
.tag{font-size:11px;border-radius:5px;padding:1px 6px;background:var(--subtle2);color:var(--ink2);font-weight:500}
.tag.warn{background:var(--warn-bg);color:var(--warn-ink)}.tag.ok{background:#dcfce7;color:#166534}.tag.draft{background:var(--draft-bg);color:var(--draft-ink)}
mark{background:var(--hl);color:inherit;border-radius:2px;padding:0 2px}

/* 우측 실시간 파일 미리보기 영역 (Evidence Inspector) */
#right-pane{display:flex;flex-direction:column;min-height:0;background:var(--subtle)}
#pv-head{
  display:flex;align-items:center;gap:12px;padding:10px 18px;border-bottom:1px solid var(--line);
  background:var(--surface);min-height:54px;
}
#pv-head .t{font-weight:700;font-size:14.5px;color:var(--ink)}
#pv-head .s{color:var(--muted);font-size:12px}
#pv-head .acts{margin-left:auto;display:flex;gap:6px}
#pv-body{flex:1;overflow:auto;padding:18px;background:#eef1f5}
.pv-empty{
  height:100%;display:flex;flex-direction:column;align-items:center;justify-content:center;
  color:var(--muted);text-align:center;padding:32px;
}
.pv-note{background:var(--draft-bg);border:1px solid #fde68a;color:var(--draft-ink);border-radius:8px;padding:8px 12px;font-size:12.5px;margin-bottom:10px}
.xl{background:#fff;border:1px solid var(--line-strong);border-radius:8px;overflow:hidden;box-shadow:var(--shadow-sm)}
.xl-grid{overflow:auto;max-height:calc(100vh - 220px)}
.xl table{border-collapse:collapse;font-size:12.5px;font-family:Calibri,"Malgun Gothic",sans-serif}
.xl th,.xl td{border:1px solid #e2e8f0;padding:4px 9px;white-space:nowrap;max-width:320px;overflow:hidden;text-overflow:ellipsis}
.xl th{background:#f8fafc;color:#64748b;font-weight:600;position:sticky;top:0;z-index:1}
.xl tr th:first-child{position:sticky;left:0;z-index:2;text-align:right;min-width:42px}
.xl th.corner{z-index:3}.xl td.num{text-align:right;font-variant-numeric:tabular-nums}
.xl tr.hit td{background:#fef9c3}.xl tr.hit th{background:#facc15;color:#000}
.xl-tabs{display:flex;gap:2px;padding:5px 8px;background:#f8fafc;border-top:1px solid var(--line)}
.sheet-tab{border:0;background:transparent;padding:4px 12px;font-size:12.5px;border-radius:5px;color:var(--ink2)}
.sheet-tab.on{background:#fff;color:#166534;font-weight:700;box-shadow:var(--shadow-sm)}
.deck{max-width:min(1000px,calc((100vh - 260px) * 1.78));margin:0 auto}
.slide-wrap{margin:0 0 22px}.slide-wrap figcaption{font-size:12px;color:var(--muted);margin:0 0 5px}
.slide-wrap.target figcaption{color:#9a3412;font-weight:700}
.slide{position:relative;width:100%;background:#fff;container-type:inline-size;box-shadow:var(--shadow-md);border-radius:6px;overflow:hidden}
.slide-wrap.target .slide{outline:3px solid #fb923c;outline-offset:3px}
.sh{position:absolute;overflow:hidden}.sh img,img.sh{object-fit:contain}
.tx{line-height:1.2;padding:.4cqw .8cqw;font-family:"Malgun Gothic",Calibri,sans-serif;color:#222}.tx p{margin:0 0 .25em}
.tbl table{width:100%;height:100%;border-collapse:collapse}.tbl td,.tbl th{border:1px solid #94a3b8;padding:.2em .4em;text-align:left}
.tbl th{background:#e2e8f0}
.pv-chart{width:100%;height:100%}.pv-img-x,.pv-chart-x{display:flex;align-items:center;justify-content:center;background:#f1f5f9;color:#64748b;font-size:11px;border:1px dashed #cbd5e1}
.notes{background:#fff;border:1px solid var(--line);border-top:0;padding:9px 13px;font-size:12.5px;color:var(--ink2);border-radius:0 0 6px 6px}
.pv-tabs{display:flex;gap:5px;margin-bottom:10px}.pv-tab{border:1px solid var(--line);background:#fff;border-radius:7px;padding:5px 12px;font-size:12.5px;font-weight:600}
.pv-tab.on{background:var(--ink);color:#fff;border-color:var(--ink)}
.pdf-text p{margin:.25em 0;line-height:1.65}.pv-frame{width:100%;height:calc(100vh - 210px);border:1px solid var(--line);background:#fff;border-radius:8px}
.doc{background:#fff;border-radius:10px;padding:20px 24px;border:1px solid var(--line);box-shadow:var(--shadow-sm)}
table.plain{border-collapse:collapse;width:100%;font-size:13px;margin-bottom:12px}
table.plain td,table.plain th{border:1px solid var(--line);padding:6px 9px;text-align:left;vertical-align:top}
table.plain th{background:var(--subtle);font-weight:650}table.plain tr.hit td{background:#fef9c3}
.empty{padding:32px 18px;color:var(--muted);text-align:center;line-height:1.6;font-size:13px}

/* 하단 상태바 · 모달 · 토스트 · 드롭존 */
footer{
  display:flex;gap:14px;align-items:center;padding:0 20px;border-top:1px solid var(--line);
  background:var(--surface);font-size:12px;color:var(--muted);
}
footer .lock{color:var(--acc);font-weight:650}
footer a{color:var(--ink2);cursor:pointer;text-decoration:underline}
#drop{
  position:fixed;inset:0;background:rgba(13,101,93,.90);display:none;
  align-items:center;justify-content:center;z-index:50;color:#fff;
}
#drop.on{display:flex}
#drop .box{border:2.5px dashed rgba(255,255,255,.8);border-radius:20px;padding:52px 72px;text-align:center}
#drop .box b{font-size:22px;display:block;margin-bottom:8px}
.pop{
  position:fixed;right:20px;top:64px;width:370px;background:var(--surface);border:1px solid var(--line);
  border-radius:14px;box-shadow:var(--shadow-md);padding:18px;z-index:40;display:none;
}
.pop.on{display:block}.pop h4{margin:0 0 10px;font-size:15px}
.pop select{width:100%;padding:8px 10px;border-radius:8px;border:1px solid var(--line-strong);margin:5px 0 12px}
.pop .row{display:flex;gap:8px}.pop .row .btn{flex:1;justify-content:center}
.pop .hint{font-size:12px;color:var(--muted);line-height:1.55;margin-top:12px}
#toast{
  position:fixed;right:20px;bottom:44px;width:390px;max-height:50vh;overflow:auto;
  background:#0f172a;color:#f1f5f9;border-radius:12px;padding:12px 14px;font-size:12.5px;
  display:none;z-index:60;box-shadow:var(--shadow-md);
}
#toast.on{display:block}
#toast .x{position:sticky;float:right;top:0;margin:-4px -6px 0 8px;width:26px;height:26px;border:0;border-radius:7px;background:rgba(255,255,255,.12);color:#f1f5f9;font-size:13px;line-height:26px;padding:0}
#toast .x:hover{background:rgba(255,255,255,.25)}
#toast .ln{display:flex;gap:8px;padding:2px 0}#toast .st{min-width:78px;font-weight:700}
#toast .ok{color:#6ee7b7}#toast .no{color:#fca5a5}#toast .sk{color:#94a3b8}
.kbd{font-size:11px;border:1px solid var(--line-strong);border-bottom-width:2px;border-radius:4px;padding:0 5px;background:var(--subtle);color:var(--ink2)}

@media (max-width:960px){
  .workflow-grid,.home-Split{grid-template-columns:1fr}
  #view-workspace.on{grid-template-columns:1fr}
  #right-pane{border-top:1px solid var(--line)}
}
</style></head><body>

<header class="topbar">
  <button type="button" class="brand-btn" id="btn-home" title="처음 화면(홈)으로 이동">
    <svg width="28" height="28" viewBox="0 0 32 32"><rect width="32" height="32" rx="8" fill="#0d655d"/><circle cx="14" cy="14" r="6.5" fill="none" stroke="#fff" stroke-width="2.8"/><path d="M19 19l5.5 5.5" stroke="#fff" stroke-width="3" stroke-linecap="round"/></svg>
    <div><h1>labtrace</h1><span>연구·문서 추적 에이전트</span></div>
  </button>

  <nav class="nav-tabs" aria-label="주요 기능 전환">
    <button type="button" class="nav-tab on" data-view="home" id="tab-home">홈</button>
    <button type="button" class="nav-tab" data-view="agent" id="tab-agent">에이전트 대화</button>
    <button type="button" class="nav-tab" data-view="period" id="tab-period">구간 내용 정리</button>
    <button type="button" class="nav-tab" data-view="impact" id="tab-impact">영향 · 시뮬레이션</button>
    <button type="button" class="nav-tab" data-view="library" id="tab-library">자료함 <span class="nav-count" id="nav-file-cnt">0</span></button>
  </nav>

  <div class="top-actions">
    <button type="button" class="btn sm" id="btn-toggle-wide" hidden>미리보기 접기</button>
    <button type="button" class="btn pri" id="b-add">＋ 자료 추가</button>
    <button type="button" class="btn ghost" id="b-quit" title="로컬 서버 종료">⏻</button>
  </div>
</header>

<div id="app-shell">
  <!-- 1. 홈(시작 화면) -->
  <section class="view on" id="view-home">
    <div class="home-wrap">
      <div id="demo-banner-slot"></div>

      <div class="hero-box">
        <div class="hero-top">
          <div>
            <h2>무엇을 분석하거나 정리할까요?</h2>
            <p>엑셀 원자료·발표 PPT·실험노트 PDF에서 근거 위치를 찾고, 날짜 구간별 내용 요약과 데이터 수정 영향 시뮬레이션까지 수행합니다.</p>
          </div>
        </div>
        <form class="hero-form" id="hero-form" autocomplete="off">
          <div class="hero-input-wrap">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><path d="M20 20l-4.2-4.2"/></svg>
            <input class="hero-input" id="hero-q" placeholder="에이전트에게 요청하세요 — 예) 11월 자료 내용 정리해줘 · 프로브 교체 기록 찾아줘 · m2 오류 어디 고쳐야 해?">
          </div>
          <button type="submit" class="btn pri" style="padding:0 22px;font-size:14.5px">에이전트 실행</button>
        </form>
        <div class="hero-examples">
          <span>예시 요청:</span>
          <button type="button" class="ex-pill" data-ask="2026-11-16 ~ 2026-12-01 자료 내용 종합 정리해줘">기간별 문서·수치 종합 정리</button>
          <button type="button" class="ex-pill" data-ask="프로브 교체 기록 어디 있었지?">PDF·엑셀 통합 근거 검색</button>
          <button type="button" class="ex-pill" data-ask="m2 잘못됐는데 어디 고쳐야 해?">데이터 오류 수정 위치 추적</button>
          <button type="button" class="ex-pill" data-ask="m2 배치를 A1로 바꾸면 뭐가 바뀌어?">저장 없는 정정 시뮬레이션</button>
          <button type="button" class="ex-pill" data-ask="숫자 맞는지 확인해줘">엑셀·PPT 숫자 대조</button>
        </div>
      </div>

      <div class="workflow-grid">
        <div class="wf-card">
          <div>
            <h3>📅 구간별 내용 종합 정리</h3>
            <p>시작일~종료일 구간 동안 작성된 PDF 실험노트, 발표 PPT, 엑셀 원자료 본문과 특이사항(지연·정정)을 한 번에 요약합니다.</p>
          </div>
          <div class="wf-foot">
            <span style="font-size:12px;color:var(--muted)" id="home-range-hint">날짜 구간 선택</span>
            <button type="button" class="btn sm pri" onclick="switchView('period')">구간 정리 열기 →</button>
          </div>
        </div>

        <div class="wf-card">
          <div>
            <h3>🧭 오류 영향 · 정정 시뮬레이션</h3>
            <p>특정 측정값·배치가 쓰인 보고서 문장·슬라이드·외부 파일을 추적하고, 값을 고쳤을 때 바뀌는 수치를 저장 없이 미리 계산합니다.</p>
          </div>
          <div class="wf-foot">
            <span style="font-size:12px;color:var(--muted)">원본 변경 없음(What-if)</span>
            <button type="button" class="btn sm" onclick="switchView('impact')">시뮬레이터 열기 →</button>
          </div>
        </div>

        <div class="wf-card">
          <div>
            <h3>📂 내 연구·업무 자료 추가</h3>
            <p>엑셀(.xlsx), 파워포인트(.pptx), PDF 파일이나 폴더를 이 창 아무 곳에나 끌어다 놓으면 행·슬라이드·쪽 단위로 즉시 색인됩니다.</p>
          </div>
          <div class="wf-foot">
            <span style="font-size:12px;color:var(--muted)" id="home-file-hint">원본 읽기 전용 보존</span>
            <button type="button" class="btn sm" data-open-upload="1" onclick="openUploadPop(event)">＋ 파일·폴더 추가</button>
          </div>
        </div>
      </div>

      <div class="home-Split">
        <div class="panel-card">
          <div class="panel-head">
            <h3>최근 등록·색인된 문서</h3>
            <button type="button" class="btn sm ghost" onclick="switchView('library')">전체 자료함 보기 →</button>
          </div>
          <ul class="mini-list" id="home-recent-list"></ul>
        </div>

        <div class="panel-card">
          <div class="panel-head">
            <h3>등록된 분석 프로젝트</h3>
            <span style="font-size:12px;color:var(--muted)" id="home-exp-cnt"></span>
          </div>
          <ul class="mini-list" id="home-exp-list"></ul>
        </div>
      </div>
    </div>
  </section>

  <!-- 2. 분할 워크스페이스 (에이전트 대화 / 구간 정리 / 영향 시뮬레이션 / 자료함) -->
  <section class="view" id="view-workspace">
    <aside id="left-pane">
      <!-- (A) 에이전트 대화 -->
      <div class="pane-section" id="sec-agent">
        <div class="sec-head">
          <div>
            <h2>에이전트 대화</h2>
            <p>질문 의도에 맞춰 검색·구간 요약·영향 추적·정정 시뮬레이션을 수행합니다.</p>
          </div>
          <div style="display:flex;gap:6px">
            <button type="button" class="btn sm ghost" id="btn-clear-chat">대화 비우기</button>
            <button type="button" class="btn sm" onclick="switchView('home')">← 홈</button>
          </div>
        </div>
        <div id="chat-feed"></div>
        <form class="chat-form" id="chat-form" autocomplete="off">
          <input class="chat-input" id="chat-q" placeholder="질문이나 지시를 입력하세요 (예: 11월 내용 정리해줘 / m2 고치면 어디 바뀌어?)">
          <button type="submit" class="btn pri">보내기</button>
        </form>
      </div>

      <!-- (B) 구간 내용 정리 -->
      <div class="pane-section" id="sec-period">
        <div class="sec-head">
          <div>
            <h2>구간 내용 종합 정리</h2>
            <p>선택한 기간의 문서(PDF·PPT·엑셀) 본문, 실험 결과, 지연·특이사항을 종합합니다.</p>
          </div>
          <button type="button" class="btn sm" onclick="switchView('home')">← 홈</button>
        </div>
        <form class="form-card" id="period-form">
          <div class="preset-row">
            <span style="font-size:11.5px;color:var(--muted);font-weight:600;margin-right:4px">빠른 구간:</span>
            <button type="button" class="btn sm" data-range="all">전체 기간</button>
            <button type="button" class="btn sm" data-range="30d">최근 30일</button>
            <button type="button" class="btn sm" data-range="14d">최근 14일</button>
            <button type="button" class="btn sm" data-range="nov">11월 전체</button>
            <button type="button" class="btn sm" data-range="week">이번 주</button>
          </div>
          <div class="field-row">
            <div class="field-group"><label for="p-from">시작일</label><input type="date" class="inp" id="p-from" required></div>
            <div class="field-group"><label for="p-to">종료일</label><input type="date" class="inp" id="p-to" required></div>
          </div>
          <div class="field-row">
            <div class="field-group"><label for="p-exp">프로젝트 범위</label><select class="inp" id="p-exp"></select></div>
            <div class="field-group"><label for="p-q">주제·키워드 필터 (선택)</label><input class="inp" id="p-q" placeholder="예: 프로브, 경도, 재확인 (비우면 전체)"></div>
          </div>
          <button type="submit" class="btn pri" style="justify-content:center">구간 내용 종합 정리 생성</button>
        </form>
        <div class="scroll-out" id="period-out">
          <div class="empty">위에서 날짜 구간을 선택하고 <b>[구간 내용 종합 정리 생성]</b>을 누르면 문서별 핵심 내용과 실험 요약이 여기에 생성됩니다.</div>
        </div>
      </div>

      <!-- (C) 영향 · 시뮬레이션 -->
      <div class="pane-section" id="sec-impact">
        <div class="sec-head">
          <div>
            <h2>오류 영향 추적 · 정정 시뮬레이션</h2>
            <p>원본 데이터와 승인본을 건드리지 않고 영향 범위와 수치 변화를 검증합니다.</p>
          </div>
          <button type="button" class="btn sm" onclick="switchView('home')">← 홈</button>
        </div>
        <div class="form-card">
          <div class="seg-switch">
            <button type="button" class="seg-btn on" id="im-tab-where">① 어디를 고쳐야 하나 (위치 추적)</button>
            <button type="button" class="seg-btn" id="im-tab-prev">② 가정 정정 시뮬레이션 (What-if)</button>
          </div>

          <form id="where-form" style="display:flex;flex-direction:column;gap:8px">
            <div class="field-row">
              <div class="field-group">
                <label for="w-kind">추적 기준</label>
                <select class="inp" id="w-kind">
                  <option value="row">측정행 ID (예: m2)</option>
                  <option value="batch">제조 배치 ID (예: A2, C10-2)</option>
                  <option value="formulation">배합·조건 (예: A, C10)</option>
                </select>
              </div>
              <div class="field-group">
                <label for="w-val">대상 선택 또는 직접 입력</label>
                <input class="inp" id="w-val" list="w-datalist" placeholder="예: m2" required>
                <datalist id="w-datalist"></datalist>
              </div>
            </div>
            <button type="submit" class="btn pri" style="justify-content:center">연결된 보고서·슬라이드·외부 파일 찾기</button>
          </form>

          <form id="sim-form" style="display:none;flex-direction:column;gap:8px">
            <div class="field-row">
              <div class="field-group"><label for="s-ver">기준 버전</label><select class="inp" id="s-ver"></select></div>
              <div class="field-group"><label for="s-row">대상 측정행 ID</label><input class="inp" id="s-row" list="s-row-list" placeholder="예: m2" required><datalist id="s-row-list"></datalist></div>
            </div>
            <div class="field-row">
              <div class="field-group">
                <label for="s-op">가정 작업</label>
                <select class="inp" id="s-op">
                  <option value="batch_id">배치(batch_id) 변경</option>
                  <option value="value">측정값(value) 변경</option>
                  <option value="formulation">배합(formulation) 변경</option>
                  <option value="exclude">해당 측정행 제외</option>
                </select>
              </div>
              <div class="field-group" id="s-val-wrap"><label for="s-val">새 값</label><input class="inp" id="s-val" placeholder="예: A1"></div>
            </div>
            <button type="submit" class="btn pri" style="justify-content:center">저장 없이 결과 변화 시뮬레이션</button>
          </form>
        </div>
        <div class="scroll-out" id="impact-out">
          <div class="empty">측정행(예: <code>m2</code>)이나 배치를 선택해 실행하면 영향 받는 슬라이드·보고서 문장과 수동 수정 대상 파일이 표시됩니다.</div>
        </div>
      </div>

      <!-- (D) 자료함 검색·목록 -->
      <div class="pane-section" id="sec-library">
        <div class="sec-head">
          <div>
            <h2>자료함 · 통합 검색</h2>
            <p>등록된 엑셀·PPT·PDF와 실험 기록을 검색하고 오른쪽에서 원본을 확인합니다.</p>
          </div>
          <button type="button" class="btn sm" onclick="switchView('home')">← 홈</button>
        </div>
        <form class="search-bar" id="askf" autocomplete="off">
          <input class="inp" id="q" placeholder="키워드·파일명·측정 ID 검색 (비우고 최근 자료 보기 가능)">
          <button type="submit" class="btn pri">검색</button>
          <button type="button" class="btn" id="b-recent">전체 최근</button>
        </form>
        <div id="interp" style="padding:6px 16px;font-size:12px;color:var(--muted);border-bottom:1px solid var(--line);display:none"></div>
        <div id="filters"></div>
        <ol class="res-list" id="results"></ol>
      </div>
    </aside>

    <!-- 우측 실시간 파일·근거 뷰어 -->
    <section id="right-pane">
      <div id="pv-head">
        <div>
          <div class="t">근거 문서 미리보기</div>
          <div class="s">왼쪽에서 출처 카드나 문서를 선택하면 해당 행·슬라이드·쪽이 열립니다.</div>
        </div>
      </div>
      <div id="pv-body">
        <div class="pv-empty">
          <svg width="42" height="42" viewBox="0 0 24 24" fill="none" stroke="#94a3b8" stroke-width="1.6"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="8" y1="13" x2="16" y2="13"/><line x1="8" y1="17" x2="13" y2="17"/></svg>
          <p style="margin:12px 0 4px;font-weight:650;color:var(--ink2)">선택된 문서가 없습니다</p>
          <p style="margin:0;font-size:12.5px">에이전트 답변의 근거 출처나 자료함 항목을 클릭하면<br>엑셀 시트 행·PPT 슬라이드·PDF 해당 쪽을 바로 보여줍니다.</p>
        </div>
      </div>
    </section>
  </section>
</div>

<footer>
  <span class="lock" id="f-lock">🔒 원본 읽기 전용 · 결정적 근거 추적</span>
  <span id="f-stats"></span>
  <span id="f-mode"></span>
  <span style="margin-left:auto;display:flex;gap:12px;align-items:center">
    <span><span class="kbd">Ctrl</span>+<span class="kbd">K</span> 빠른 질문</span>
    <a id="f-lib">자료함 폴더 열기</a>
  </span>
</footer>

<div id="drop"><div class="box"><b>여기에 놓으면 자료함에 추가됩니다</b>엑셀(.xlsx) · PPT(.pptx) · PDF · 폴더째 가능 — 원본은 건드리지 않고 복사본을 즉시 색인합니다<div id="drop-exp" style="margin-top:12px;opacity:.9"></div></div></div>

<div class="pop" id="pop">
  <h4>자료 추가 (엑셀 · PPT · PDF)</h4>
  <label style="font-size:12px;color:var(--muted);font-weight:600">연결할 실험 프로젝트 (선택)</label>
  <select id="sel-exp"></select>
  <div class="row">
    <label for="in-files" class="btn pri" id="b-files" role="button" tabindex="0">파일 선택</label>
    <label for="in-dir" class="btn" id="b-dir" role="button" tabindex="0">폴더째 선택</label>
  </div>
  <div class="hint">탐색기에서 파일이나 폴더를 <b>이 화면 아무 곳에나 끌어다 놓아도</b> 바로 추가됩니다. 추가 즉시 본문·표·발표자 노트·쪽 번호가 색인되어 에이전트가 활용합니다.</div>
</div>

<div id="toast"></div>
<input type="file" id="in-files" multiple accept=".xlsx,.xlsm,.pptx,.pdf" style="position:fixed;left:-9999px;top:-9999px;width:1px;height:1px;opacity:0">
<input type="file" id="in-dir" webkitdirectory multiple style="position:fixed;left:-9999px;top:-9999px;width:1px;height:1px;opacity:0">

<script>
const $=s=>document.querySelector(s), $$=s=>[...document.querySelectorAll(s)], H={'X-Labtrace':'1'};
let VIEW='home', ITEMS=[], SEL=-1, FILTER='전체', STATE={exps:[],bounds:{},catalog:{versions:[],rows:[],batches:[],forms:[]}}, LASTQ='', CHAT_LOG=[];
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
function mark(s,q){let h=esc(s);(q||'').split(/\s+/).filter(t=>t.length>0).sort((a,b)=>b.length-a.length).forEach(t=>{
  h=h.replace(new RegExp(esc(t).replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'gi'),m=>'<mark>'+m+'</mark>')});return h}
async function api(path,opt){const r=await fetch(path,opt);if(!r.ok)throw new Error(await r.text());return r.json()}

/* 화면 전환 (홈 버튼 · 상단 탭) */
function setWide(w){
  $('#view-workspace').classList.toggle('wide',!!w);
  const tb=$('#btn-toggle-wide');
  if(tb)tb.textContent=w?'미리보기 펼치기':'미리보기 접기';
}
function switchView(v){
  VIEW=v;
  $$('.nav-tab').forEach(b=>b.classList.toggle('on',b.dataset.view===v));
  const isHome=(v==='home');
  $('#view-home').classList.toggle('on',isHome);
  $('#view-workspace').classList.toggle('on',!isHome);
  $('#btn-toggle-wide').hidden=isHome;
  if(!isHome){
    ['agent','period','impact','library'].forEach(k=>$('#sec-'+k).classList.toggle('on',k===v));
  }
  if(v==='agent'){renderChat();setTimeout(()=>$('#chat-q').focus(),30)}
  if(v==='library'&&!ITEMS.length)recent();
}
$('#btn-home').onclick=()=>switchView('home');
$$('.nav-tab').forEach(b=>b.onclick=()=>switchView(b.dataset.view));
$('#btn-toggle-wide').onclick=()=>setWide(!$('#view-workspace').classList.contains('wide'));

/* 초기 상태 및 홈 대시보드 렌더링 */
async function loadState(){
  STATE=await api('/api/state');
  const s=STATE.stats||{indexed:0};
  $('#nav-file-cnt').textContent=s.indexed||0;
  $('#f-stats').textContent=`색인 문서 ${s.indexed||0}개 · 프로젝트 ${(STATE.exps||[]).length}개`;
  $('#f-mode').textContent=`엔진: ${STATE.mode} · v${STATE.version}`;
  if(STATE.remote){$('#b-quit').hidden=true;$('#f-lib').hidden=true;$('#f-lock').textContent='☁ 클라우드 에이전트 모드 (원본 무결성 검증)'}
  if(STATE.readonly){$('#b-add').hidden=true;$('#f-lock').textContent='☁ 읽기 전용 데모 모드'}
  else{$('#b-add').hidden=false}

  const opts='<option value="">연결 안 함 (공통/미분류 문서)</option>'+(STATE.exps||[]).map(e=>`<option value="${esc(e.id)}">${esc(e.title)} (${esc(e.id)})</option>`).join('');
  $('#sel-exp').innerHTML=opts;
  $('#p-exp').innerHTML='<option value="">전체 프로젝트 + 공통 문서</option>'+(STATE.exps||[]).map(e=>`<option value="${esc(e.id)}">${esc(e.title)} (${esc(e.id)})</option>`).join('');

  const b=STATE.bounds||{};
  if(b.min&&!$('#p-from').value)$('#p-from').value=b.min;
  if(b.max&&!$('#p-to').value)$('#p-to').value=b.max;
  if(b.min&&b.max)$('#home-range-hint').textContent=`기록 범위: ${b.min} ~ ${b.max}`;
  $('#home-file-hint').textContent=`현재 ${s.indexed||0}개 문서 색인됨`;

  /* 시뮬레이터 드롭다운 채우기 */
  const cat=STATE.catalog||{versions:[],rows:[],batches:[],forms:[]};
  $('#s-ver').innerHTML=cat.versions.length?cat.versions.map(v=>`<option value="${esc(v.id)}">${esc(v.id)} — ${esc(v.title)} (${v.status==='approved'?'승인본':'초안'})</option>`).join(''):'<option value="">등록된 버전 없음</option>';
  $('#s-row-list').innerHTML=cat.rows.map(r=>`<option value="${esc(r)}">`).join('');
  syncWhereDatalist();

  /* 홈 화면: 샘플 안내 배너 + 최근 문서 + 프로젝트 목록 */
  const hasDemo=(STATE.exps||[]).some(e=>e.is_demo);
  $('#demo-banner-slot').innerHTML=hasDemo?`<div class="demo-banner">
    <span>💡 <b>체험용 샘플 데이터</b>(엑셀·PPT·PDF 5종 및 실험 2건)가 미리 준비되어 있어 바로 기능을 시험해 볼 수 있습니다. 우측 상단 <b>[＋ 자료 추가]</b>로 내 문서를 올리면 즉시 함께 색인됩니다.</span>
  </div>`:'';

  const rec=await api('/api/recent');
  const rl=$('#home-recent-list');
  rl.innerHTML=(rec.items||[]).slice(0,5).map((x,idx)=>`<li class="mini-row" data-pv="${esc(x.pv)}" data-title="${esc(x.title)}">
    <span class="badge b-${esc(x.badge)}" style="width:44px;height:26px;font-size:10px">${esc(x.badge)}</span>
    <span class="mini-title">${esc(x.title)}</span>
    <span class="mini-meta">${esc(x.date||'')}</span>
  </li>`).join('')||'<li class="empty" style="padding:16px">아직 추가된 문서가 없습니다. [＋ 자료 추가]로 문서를 등록해 보세요.</li>';
  rl.querySelectorAll('.mini-row').forEach(li=>li.onclick=async()=>{
    ITEMS=rec.items;FILTER='전체';LASTQ='';switchView('library');filters();list();
    const idx=rec.items.findIndex(it=>it.pv===li.dataset.pv);
    pick(idx>=0?idx:0);
  });

  $('#home-exp-cnt').textContent=`${(STATE.exps||[]).length}개`;
  const el=$('#home-exp-list');
  el.innerHTML=(STATE.exps||[]).map(e=>`<li class="mini-row" style="cursor:default">
    <div style="flex:1;min-width:0">
      <div style="display:flex;align-items:center;gap:6px">
        <b style="font-size:13.2px">${esc(e.title)}</b>
        <code style="font-size:11px;color:var(--muted)">${esc(e.id)}</code>
        ${e.is_demo?'<span class="tag">샘플</span>':''}
      </div>
      <div style="font-size:12px;color:var(--muted);margin-top:2px">
        승인본: <b>${esc(e.approved||'없음')}</b>${e.draft?` · 정정 초안: <b style="color:var(--draft-ink)">${esc(e.draft)}</b>`:''}
      </div>
    </div>
    <button type="button" class="btn sm" data-brief="${esc(e.title)}">종합 브리핑</button>
  </li>`).join('')||'<li class="empty" style="padding:16px">등록된 실험 프로젝트가 없습니다.</li>';
  el.querySelectorAll('[data-brief]').forEach(b=>b.onclick=()=>askAgent(b.dataset.brief+' 실험 정리해줘'));
}

/* 공통 근거 카드 HTML */
function tags(x){const t=[];if(x.exp)t.push(`<span class="tag">${esc(x.exp)}</span>`);
  if(x.role)t.push(`<span class="tag ${/승인본$/.test(x.role)&&!/이전/.test(x.role)?'ok':/초안/.test(x.role)?'draft':/⚠|이전/.test(x.role)?'warn':''}">${esc(x.role)}</span>`);
  if(x.label)t.push(`<span class="tag">${esc(x.label)}</span>`);if(x.confidence)t.push(`<span class="tag ${x.confidence==='모호'?'warn':''}">신뢰: ${esc(x.confidence)}</span>`);
  return t.length?`<div class="tags">${t.join('')}</div>`:''}

function renderCitationCards(cits,q){
  if(!cits||!cits.length)return '';
  return `<div class="cit-box">
    <div class="cit-lbl"><span>📎 연결된 근거 자료 (${cits.length}건 · 클릭하면 오른쪽에 열림)</span></div>
    <div class="cit-list">${cits.slice(0,12).map((x,i)=>`<div class="item cit-item" data-badge="${esc(x.badge)}" data-pv="${esc(x.pv)}" data-title="${esc(x.title)}">
      <div class="badge b-${esc(x.badge)}">${esc(x.badge)}</div>
      <div><div class="it-top"><div class="it-title">${esc(x.title)}</div><div class="it-date">${esc(x.date||'')}</div></div>
      <div class="it-loc">${esc(x.loc||'')}</div><div class="it-text">${mark(x.text||'',q||'')}</div>${tags(x)}</div>
    </div>`).join('')}</div>
  </div>`;
}

function bindCitationClicks(container){
  container.querySelectorAll('.cit-item').forEach(card=>{
    card.onclick=async()=>{
      container.querySelectorAll('.cit-item').forEach(c=>c.classList.toggle('sel',c===card));
      setWide(false);
      await openPreviewByPv(card.dataset.pv,card.dataset.title);
    };
  });
}

function autoPickBestCitation(container){
  const all=[...container.querySelectorAll('.cit-item')];
  if(!all.length)return;
  const preferred=all.find(c=>['PPTX','XLSX','보고서','측정표'].includes(c.dataset.badge))||all[0];
  preferred.click();
}

async function openPreviewByPv(pv,fallbackTitle,extra){
  if(!pv)return;
  $('#pv-head').innerHTML=`<div><div class="t">${esc(fallbackTitle||'문서 불러오는 중')}</div><div class="s">불러오는 중…</div></div>`;
  $('#pv-body').innerHTML='';
  const p=await api('/api/preview?'+pv+(extra||''));
  showPreview(p,pv);
}

function showPreview(p,basePv){
  const canOpen=!STATE.remote&&(p.actions||[]).includes('open');
  const acts=`<div class="acts">
    ${canOpen?`<button type="button" class="btn sm" id="a-open">원본 열기</button><button type="button" class="btn sm" id="a-rev">폴더 보기</button>`:''}
    <button type="button" class="btn sm ghost" id="pv-collapse">접기</button>
  </div>`;
  $('#pv-head').innerHTML=`<div><div class="t">${esc(p.title)}</div><div class="s">${esc(p.sub||'')}</div></div>${acts}`;
  $('#pv-body').innerHTML=p.html;
  $('#pv-collapse').onclick=()=>setWide(true);
  if(canOpen){$('#a-open').onclick=()=>openFile(p.file_id,false);$('#a-rev').onclick=()=>openFile(p.file_id,true)}
  $('#pv-body').querySelectorAll('.sheet-tab').forEach(b=>b.onclick=()=>openPreviewByPv(basePv,p.title,'&sheet='+encodeURIComponent(b.dataset.sheet)));
  $('#pv-body').querySelectorAll('.pv-tab').forEach(b=>b.onclick=()=>{$('#pv-body').querySelectorAll('.pv-tab').forEach(t=>t.classList.toggle('on',t===b));
    $('#pv-body').querySelectorAll('.pv-pane').forEach(pn=>pn.hidden=pn.dataset.i!==b.dataset.i)});
  const f=$('#pv-body').querySelector('iframe');if(f)f.onload=()=>{try{const d=f.contentDocument,st=d.createElement('style');
    st.textContent='.el:target,.hl{background:#fef08a!important;outline:2px solid #eab308;border-radius:4px}body{padding:0 12px}';d.head.appendChild(st);
    const t=f.dataset.el&&d.getElementById(f.dataset.el);if(t){t.classList.add('hl');t.scrollIntoView({block:'center'})}}catch(e){}};
  const t=[...$('#pv-body').querySelectorAll('#pv-target')].find(e=>e.offsetParent!==null);
  if(t)setTimeout(()=>t.scrollIntoView({block:t.classList.contains('slide-wrap')?'start':'center'}),30);
}
async function openFile(id,reveal){try{await api('/api/open',{method:'POST',headers:{...H,'Content-Type':'application/json'},body:JSON.stringify({id,reveal})})}catch(e){toast([['오류',String(e.message||e),'no']])}}

/* ---------------- (A) 에이전트 대화 기능 ---------------- */
function renderChat(){
  const feed=$('#chat-feed');
  if(!CHAT_LOG.length){
    feed.innerHTML=`<div class="msg-agent">
      <div class="agent-body">
        <h3 style="margin-top:0">안녕하세요, 연구·문서 추적 에이전트 labtrace입니다.</h3>
        <p>단순 키워드 검색뿐 아니라 아래 작업을 자연어로 지시하실 수 있습니다.</p>
        <ul>
          <li><b>기간별 내용 종합 정리</b>: <code>"11월 자료 내용 정리해줘"</code>, <code>"2026-11-16~2026-12-01 내용 요약해줘"</code></li>
          <li><b>근거 위치 검색</b>: <code>"프로브 교체 언제였지?"</code>, <code>"랩미팅 PPT에서 재확인 찾아줘"</code></li>
          <li><b>오류 수정 범위 추적</b>: <code>"m2 잘못됐는데 어디 고쳐야 해?"</code></li>
          <li><b>저장 없는 정정 시뮬레이션</b>: <code>"m2 배치를 A1로 바꾸면 결과가 어떻게 돼?"</code></li>
        </ul>
      </div>
      <div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:10px">
        <button type="button" class="ex-pill" data-q="2026-11-16 ~ 2026-12-01 자료 내용 종합 정리해줘">2026-11-16 ~ 12-01 내용 정리</button>
        <button type="button" class="ex-pill" data-q="프로브 교체 기록 찾아줘">프로브 교체 근거 찾기</button>
        <button type="button" class="ex-pill" data-q="m2 고치면 어디 바뀌어?">m2 수정 영향 범위</button>
        <button type="button" class="ex-pill" data-q="m2 배치를 A1로 바꾸면?">m2→A1 시뮬레이션</button>
      </div>
    </div>`;
    feed.querySelectorAll('[data-q]').forEach(b=>b.onclick=()=>askAgent(b.dataset.q));
    return;
  }
  feed.innerHTML=CHAT_LOG.map((m,idx)=>{
    if(m.role==='user')return `<div class="msg-user">${esc(m.text)}</div>`;
    const i=m.interp||{};
    const argStr=Object.entries(i.args||{}).filter(([k,v])=>k!=='limit'&&v!==''&&v!=null).map(([k,v])=>`${esc(k)}=${esc(typeof v==='object'?JSON.stringify(v):v)}`).join(' · ');
    return `<div class="msg-agent" data-turn="${idx}">
      <div class="trace-bar">
        <span class="trace-badge">⚡ ${esc(i.tool_ko||'에이전트 응답')}</span>
        ${argStr?`<span>${argStr}</span>`:''}
        ${i.source?`<span class="trace-src">${esc(i.source)}</span>`:''}
        ${m.plain?`<button type="button" class="btn sm ghost copy-btn" data-idx="${idx}" style="margin-left:auto;padding:2px 8px">복사</button>`:''}
      </div>
      <div class="agent-body">${m.bodyHtml}</div>
      ${renderCitationCards(m.citations,m.query)}
    </div>`;
  }).join('');
  feed.querySelectorAll('.copy-btn').forEach(b=>b.onclick=async()=>{
    const m=CHAT_LOG[+b.dataset.idx];if(m&&m.plain){await navigator.clipboard.writeText(m.plain);b.textContent='복사됨 ✓'}
  });
  bindCitationClicks(feed);
  const lastEl=feed.lastElementChild;
  if(lastEl)lastEl.scrollIntoView({block:'start'});
}

async function askAgent(q){
  q=(q||'').trim();if(!q)return;
  switchView('agent');
  CHAT_LOG.push({role:'user',text:q});
  renderChat();
  let r;
  try{r=await api('/api/ask?q='+encodeURIComponent(q))}
  catch(e){CHAT_LOG.push({role:'agent',interp:{tool_ko:'오류'},bodyHtml:`<p style="color:var(--warn-ink)">${esc(e.message)}</p>`,citations:[]});renderChat();return}
  let bodyHtml='', plain='', cits=[];
  const qTerm=(r.interp&&r.interp.args&&r.interp.args.query)||q;
  if(r.mode==='list'){
    cits=r.items||[];
    bodyHtml=`<p>${esc(r.agent_summary||r.summary||'관련 근거를 찾았습니다.')}</p>`+
      (r.audit?`<div class="audit-sum"><span class="as bad">불일치 ${r.audit['불일치']}</span><span class="as dr">초안에서 바뀜 ${r.audit['초안에서 바뀜']}</span><span class="as dr">초안과 일치 ${r.audit['초안과 일치']}</span><span class="as ok">일치 ${r.audit['일치']}</span></div><p style="font-size:12px;color:var(--muted)">불일치 = 옮겨 적다 틀렸을 수 있음 · 초안에서 바뀜 = 초안 승인 뒤 고칠 곳(원자료는 그대로) · 카드를 누르면 그 셀·슬라이드가 열립니다. 전체 목록은 [자료함]에서 같은 질문으로 볼 수 있습니다.</p>`:'')+
      (r.partial?'<p style="color:var(--draft-ink);font-size:12.5px">⚠ 모든 단어가 일치하는 문서가 없어 부분 일치 결과를 포함했습니다.</p>':'');
    plain=(r.agent_summary||'')+'\n'+cits.map(c=>`- [${c.badge}] ${c.title} (${c.loc}): ${c.text}`).join('\n');
  }else if(r.mode==='text'){
    bodyHtml=r.html;plain=r.plain;cits=r.citations||[];
  }else if(r.mode==='clarify'){
    bodyHtml=`<p>❓ ${esc(r.message)}</p>`;plain=r.message;
  }else{
    bodyHtml=`<pre>${esc(r.text||'')}</pre>`;plain=r.text||'';
  }
  CHAT_LOG.push({role:'agent',interp:r.interp,bodyHtml,plain,citations:cits,query:qTerm});
  renderChat();
  const lastCard=[...$('#chat-feed').querySelectorAll('.msg-agent')].pop();
  if(lastCard)autoPickBestCitation(lastCard);
}

$('#hero-form').onsubmit=e=>{e.preventDefault();const v=$('#hero-q').value;if(v.trim()){$('#hero-q').value='';askAgent(v)}};
$$('[data-ask]').forEach(b=>b.onclick=()=>askAgent(b.dataset.ask));
$('#chat-form').onsubmit=e=>{e.preventDefault();const v=$('#chat-q').value;if(v.trim()){$('#chat-q').value='';askAgent(v)}};
$('#btn-clear-chat').onclick=()=>{CHAT_LOG=[];renderChat()};

/* ---------------- (B) 구간 내용 종합 정리 기능 ---------------- */
function shiftDays(iso,delta){
  const d=new Date(iso+'T00:00:00');d.setDate(d.getDate()+delta);
  return d.toISOString().slice(0,10);
}
$$('[data-range]').forEach(b=>b.onclick=()=>{
  const td=(STATE.bounds&&STATE.bounds.today)||new Date().toISOString().slice(0,10);
  const k=b.dataset.range;
  if(k==='all'){$('#p-from').value=STATE.bounds.min||td;$('#p-to').value=STATE.bounds.max||td}
  else if(k==='30d'){$('#p-from').value=shiftDays(td,-30);$('#p-to').value=td}
  else if(k==='14d'){$('#p-from').value=shiftDays(td,-14);$('#p-to').value=td}
  else if(k==='nov'){const y=td.slice(0,4);$('#p-from').value=`${y}-11-01`;$('#p-to').value=`${y}-11-30`}
  else if(k==='week'){const d=new Date(td+'T00:00:00');const wd=(d.getDay()+6)%7;const m=shiftDays(td,-wd);$('#p-from').value=m;$('#p-to').value=shiftDays(m,6)}
});
$('#period-form').onsubmit=async e=>{
  e.preventDefault();
  const out=$('#period-out');
  out.innerHTML='<div class="empty">구간 내 문서·실험·일정 내용을 분석하고 있습니다…</div>';
  const qs=new URLSearchParams({from:$('#p-from').value,to:$('#p-to').value,exp:$('#p-exp').value,q:$('#p-q').value});
  try{
    const r=await api('/api/period?'+qs.toString());
    out.innerHTML=`<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px">
        <span style="font-size:12px;color:var(--muted)">분석 완료 (${r.elapsed_ms} ms) · 문서 ${r.doc_count}건 · 실험 ${r.exp_count}건 · 일정 ${r.task_count}건</span>
        <div style="display:flex;gap:6px">
          <button type="button" class="btn sm" id="p-copy">리포트 복사</button>
          <button type="button" class="btn sm" id="p-print">인쇄 / PDF</button>
        </div>
      </div>
      <div class="agent-body doc">${r.html}</div>
      ${renderCitationCards(r.citations,$('#p-q').value)}`;
    $('#p-copy').onclick=async()=>{await navigator.clipboard.writeText(r.plain);$('#p-copy').textContent='복사됨 ✓'};
    $('#p-print').onclick=()=>{const w=window.open('');w.document.write('<meta charset=utf-8><body style="font-family:Malgun Gothic;max-width:820px;margin:2em auto;line-height:1.65">'+r.html);w.print()};
    bindCitationClicks(out);
    autoPickBestCitation(out);
  }catch(err){out.innerHTML=`<div class="pv-note">${esc(err.message)}</div>`}
};

/* ---------------- (C) 오류 영향 추적 · 정정 시뮬레이션 ---------------- */
function syncWhereDatalist(){
  const k=$('#w-kind').value, cat=STATE.catalog||{rows:[],batches:[],forms:[]};
  const arr=k==='row'?cat.rows:k==='batch'?cat.batches:cat.forms;
  $('#w-datalist').innerHTML=(arr||[]).map(v=>`<option value="${esc(v)}">`).join('');
  if(arr&&arr.length&&!$('#w-val').value)$('#w-val').value=arr[0];
}
$('#w-kind').onchange=()=>{$('#w-val').value='';syncWhereDatalist()};
$('#im-tab-where').onclick=()=>{$('#im-tab-where').classList.add('on');$('#im-tab-prev').classList.remove('on');$('#where-form').style.display='flex';$('#sim-form').style.display='none'};
$('#im-tab-prev').onclick=()=>{$('#im-tab-prev').classList.add('on');$('#im-tab-where').classList.remove('on');$('#sim-form').style.display='flex';$('#where-form').style.display='none'};
$('#s-op').onchange=()=>{$('#s-val-wrap').style.display=$('#s-op').value==='exclude'?'none':'flex'};

$('#where-form').onsubmit=async e=>{
  e.preventDefault();
  const out=$('#impact-out');out.innerHTML='<div class="empty">영향 범위를 추적하는 중…</div>';
  const qs=new URLSearchParams({action:'where',[$('#w-kind').value]:$('#w-val').value});
  try{
    const r=await api('/api/whatif?'+qs.toString());
    out.innerHTML=`<div class="pv-note" style="background:var(--acc-soft);border-color:var(--acc-border);color:var(--acc-hover)"><b>${esc(r.summary)}</b></div>
      ${renderCitationCards(r.items,$('#w-val').value)||'<div class="empty">연결된 문서나 슬라이드가 없습니다.</div>'}`;
    bindCitationClicks(out);
    autoPickBestCitation(out);
  }catch(err){out.innerHTML=`<div class="pv-note">${esc(err.message)}</div>`}
};

$('#sim-form').onsubmit=async e=>{
  e.preventDefault();
  const out=$('#impact-out');out.innerHTML='<div class="empty">저장 없이 정정 영향을 계산하는 중…</div>';
  const op=$('#s-op').value;
  const qs=new URLSearchParams({action:'preview',version:$('#s-ver').value,row:$('#s-row').value,op:op==='exclude'?'exclude':'set',field:op,value:$('#s-val').value});
  try{
    const r=await api('/api/whatif?'+qs.toString());
    out.innerHTML=`<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:8px">
        <span class="tag draft">재검토 필요 요소 ${r.flagged_count}개 · 원본 변경 0건</span>
        <button type="button" class="btn sm" id="s-copy">결과 복사</button>
      </div>
      <div class="agent-body">${r.html}</div>
      ${renderCitationCards(r.citations,$('#s-row').value)}`;
    $('#s-copy').onclick=async()=>{await navigator.clipboard.writeText(r.plain);$('#s-copy').textContent='복사됨 ✓'};
    bindCitationClicks(out);
    autoPickBestCitation(out);
  }catch(err){out.innerHTML=`<div class="pv-note">${esc(err.message)}</div>`}
};

/* ---------------- (D) 자료함 · 통합 검색 ---------------- */
function filters(){const g={};ITEMS.forEach(x=>g[x.group]=(g[x.group]||0)+1);const ks=Object.keys(g);
  if(ks.length<2){$('#filters').innerHTML='';return}
  $('#filters').innerHTML=['전체',...ks].map(k=>`<button type="button" class="flt${k===FILTER?' on':''}" data-k="${esc(k)}">${esc(k)} ${k==='전체'?ITEMS.length:g[k]}</button>`).join('');
  $('#filters').querySelectorAll('.flt').forEach(b=>b.onclick=()=>{FILTER=b.dataset.k;filters();list()})}
function visible(){return ITEMS.map((x,i)=>[x,i]).filter(([x])=>FILTER==='전체'||x.group===FILTER)}
function list(empty){const v=visible();
  $('#results').innerHTML=v.length?v.map(([x,i])=>`<li class="item${i===SEL?' sel':''}" data-i="${i}"><div class="badge b-${esc(x.badge)}">${esc(x.badge)}</div>
  <div><div class="it-top"><div class="it-title" title="${esc(x.title)}">${esc(x.title)}</div><div class="it-date">${esc(x.date)}</div></div>
  <div class="it-loc">${esc(x.loc)}</div><div class="it-text">${mark(x.text,LASTQ)}</div>${tags(x)}</div></li>`).join(''):`<div class="empty">${empty||'결과가 없습니다.'}</div>`;
  $('#results').querySelectorAll('.item').forEach(li=>li.onclick=()=>pick(+li.dataset.i))}
async function pick(i,extra){SEL=i;$$('#results .item').forEach(li=>li.classList.toggle('sel',+li.dataset.i===i));
  const li=$(`#results .item[data-i="${i}"]`);if(li)li.scrollIntoView({block:'nearest'});
  const x=ITEMS[i];if(!x)return;
  setWide(false);
  await openPreviewByPv(x.pv,x.title,extra)}

async function runLibrarySearch(q){
  q=(q||'').trim();if(!q){recent();return}
  switchView('library');$('#q').value=q;LASTQ=q;
  $('#results').innerHTML='<div class="empty">검색 중…</div>';
  try{
    const r=await api('/api/ask?q='+encodeURIComponent(q));
    if(r.mode!=='list'){askAgent(q);return}
    FILTER='전체';SEL=-1;ITEMS=r.items||[];LASTQ=(r.interp&&r.interp.args&&r.interp.args.query)||q;
    $('#interp').style.display='block';
    $('#interp').innerHTML=r.audit?`🔢 숫자 대조 ${ITEMS.length}건<div class="audit-sum"><span class="as bad">불일치 ${r.audit['불일치']}</span><span class="as dr">초안에서 바뀜 ${r.audit['초안에서 바뀜']}</span><span class="as dr">초안과 일치 ${r.audit['초안과 일치']}</span><span class="as ok">일치 ${r.audit['일치']}</span></div>`
      :`🔎 검색 결과 ${ITEMS.length}건`+(r.partial?' · <b>일부 단어 일치 포함</b>':'');
    filters();list('일치하는 문서가 없습니다.');
    if(ITEMS.length)pick(0);
  }catch(e){$('#results').innerHTML=`<div class="empty">${esc(e.message)}</div>`}
}
async function recent(){
  FILTER='전체';LASTQ='';$('#interp').style.display='block';$('#interp').textContent='최근 등록·색인된 전체 문서';
  const r=await api('/api/recent');ITEMS=r.items||[];filters();
  list('아직 추가한 자료가 없습니다. 우측 상단 [＋ 자료 추가] 또는 드래그 앤 드롭으로 문서를 넣어보세요.');
  if(ITEMS.length&&VIEW==='library')pick(0);
}
$('#askf').onsubmit=e=>{e.preventDefault();runLibrarySearch($('#q').value)};
$('#b-recent').onclick=recent;

/* ---------------- 업로드(끌어다 놓기 · 자료 추가 팝오버) ---------------- */
function openUploadPop(e){if(e){e.preventDefault();e.stopPropagation();}$('#pop').classList.toggle('on')}
function closeToast(){const t=$('#toast');clearTimeout(t._h);t.classList.remove('on')}
function toast(lines,keep){const t=$('#toast');
  t.innerHTML=`<button class="x" id="toast-x" title="닫기 (Esc)" aria-label="알림 닫기">✕</button>`+
    lines.map(([s,m,c])=>`<div class="ln"><span class="st ${c}">${esc(s)}</span><span>${esc(m)}</span></div>`).join('');
  $('#toast-x').onclick=closeToast;t.classList.add('on');clearTimeout(t._h);
  if(!keep&&!lines.some(l=>l[2]==='no'))t._h=setTimeout(closeToast,8000)}
async function walk(entry,path,out){if(entry.isFile){await new Promise(r=>entry.file(f=>{out.push([f,path+f.name]);r()},()=>r()));return}
  if(entry.isDirectory){const rd=entry.createReader();let batch;do{batch=await new Promise(r=>rd.readEntries(r,()=>r([])));
    for(const e of batch)await walk(e,path+entry.name+'/',out)}while(batch.length)}}
async function upload(pairs){const exp=$('#sel-exp').value;if(!pairs.length)return;const log=[];let ok=0;
  for(let i=0;i<pairs.length;i++){const [f,rel]=pairs[i];toast([['추가 중',`${i+1}/${pairs.length} ${rel}`,'sk'],...log.slice(-12)],true);
    try{const buf=await f.arrayBuffer();
      const r=await api('/api/upload',{method:'POST',body:buf,headers:{...H,'Content-Type':'application/octet-stream','X-Filename':encodeURIComponent(rel),'X-Mtime':String(Math.floor((f.lastModified||Date.now())/1000)),'X-Exp':exp}});
      const good=['추가됨','이름 바꿔 추가됨','이미 있음'].includes(r.status);if(good)ok++;
      log.push([r.status,r.file+(r.message?' — '+r.message:''),good?'ok':r.status==='건너뜀'?'sk':'no'])}
    catch(e){log.push(['실패',rel+' — '+(e.message||e),'no'])}}
  toast([['완료',`${pairs.length}개 중 ${ok}개 색인 완료`,'ok'],...log.slice(-14)]);
  await loadState();
  if(ok>0){switchView('library');await recent()}}
let dragN=0;
addEventListener('dragenter',e=>{if(!STATE.readonly&&[...e.dataTransfer.types].includes('Files')){dragN++;$('#drop').classList.add('on');
  const s=$('#sel-exp');$('#drop-exp').textContent='연결 프로젝트: '+(s.selectedOptions[0]?s.selectedOptions[0].text:'공통/미분류')}});
addEventListener('dragleave',e=>{if(--dragN<=0){dragN=0;$('#drop').classList.remove('on')}});
addEventListener('dragover',e=>e.preventDefault());
addEventListener('drop',async e=>{e.preventDefault();dragN=0;$('#drop').classList.remove('on');if(STATE.readonly)return;const out=[];
  const its=[...e.dataTransfer.items].map(i=>i.webkitGetAsEntry&&i.webkitGetAsEntry()).filter(Boolean);
  if(its.length){for(const en of its)await walk(en,'',out)}else{[...e.dataTransfer.files].forEach(f=>out.push([f,f.name]))}
  upload(out)});
$('#b-add').onclick=openUploadPop;
document.addEventListener('click',e=>{if(!$('#pop').contains(e.target)&&!e.target.closest('#b-add,[data-open-upload]'))$('#pop').classList.remove('on')});
$('#in-files').onchange=e=>{upload([...e.target.files].map(f=>[f,f.name]));e.target.value='';$('#pop').classList.remove('on')};
$('#in-dir').onchange=e=>{upload([...e.target.files].map(f=>[f,f.webkitRelativePath||f.name]));e.target.value='';$('#pop').classList.remove('on')};

/* ---------------- 단축키 및 기타 제어 ---------------- */
$('#f-lib').onclick=()=>api('/api/open-library',{method:'POST',headers:H}).catch(e=>toast([['오류',e.message,'no']]));
$('#b-quit').onclick=async()=>{if(!confirm('로컬 에이전트 서버를 종료할까요?'))return;try{await api('/api/shutdown',{method:'POST',headers:H})}catch(e){}
  document.body.innerHTML='<div style="max-width:520px;margin:15vh auto;text-align:center"><h2>labtrace를 종료했습니다</h2><p style="color:#64748b">이 브라우저 탭을 닫아도 됩니다.</p></div>'};
addEventListener('keydown',e=>{
  if(e.key==='Escape'&&$('#toast').classList.contains('on')){closeToast();return}
  if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='k'){e.preventDefault();
    if(VIEW==='home'){$('#hero-q').focus();$('#hero-q').select()}else{switchView('agent');$('#chat-q').focus();$('#chat-q').select()}return}
  if(VIEW==='library'&&document.activeElement!==$('#q')){
    const v=visible().map(([,i])=>i);if(!v.length)return;const k=v.indexOf(SEL);
    if(e.key==='ArrowDown'){e.preventDefault();pick(v[Math.min(v.length-1,k+1)])}
    if(e.key==='ArrowUp'){e.preventDefault();pick(v[Math.max(0,k-1)])}
  }
});

(async()=>{
  await loadState();
  const u=new URLSearchParams(location.search);
  if(u.get('q'))askAgent(u.get('q'));
})();
</script></body></html>"""
