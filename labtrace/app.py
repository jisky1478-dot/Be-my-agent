"""웹 애플리케이션 백엔드 어댑터 및 통합 에이전트 UI (v0.8).

구성:
- 상단 내비게이션: [labtrace 로고(홈)] · [홈] [에이전트 대화] [캘린더·구간 정리] [자료함] · [＋ 자료 추가]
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
                # where = '파일 · 위치 · 부분 일치 …' — 위치는 loc에 이미 있으므로 '부분 일치 …'만 덧붙인다(중복 표기 방지)
                loc += " · 부분 일치" + d["where"].split("부분 일치", 1)[1]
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


def _ok_exp_filter(exp):
    return (lambda e: True) if not exp else (lambda e: e == exp)


def calendar_month(home, q: dict) -> dict:
    """캘린더 한 달치: 날짜별 문서 수(유형별)·날짜 기준(파일명/수정일)·일정(마감·회의). /api/calendar"""
    import calendar as _cal
    from . import folder_index
    folder_index.init(home)
    exp = (q.get("exp") or "").strip() or None
    ok = _ok_exp_filter(exp)
    files = [r for r in home.q(
        "SELECT f.id, f.relpath, f.kind, f.status, f.date_hint, s.experiment_id FROM ext_files f JOIN sources s ON s.id=f.source_id "
        "WHERE f.status!='삭제됨' AND f.date_hint!=''") if ok(r["experiment_id"])]
    months = sorted({r["date_hint"][:7] for r in files})
    ym = (q.get("ym") or "").strip()
    if not re.fullmatch(r"\d{4}-\d{2}", ym):
        ym = months[-1] if months else brief_mod.today().isoformat()[:7]
    y, m = int(ym[:4]), int(ym[5:])
    days: dict[str, dict] = {}

    def day(d):
        return days.setdefault(d, {"n": 0, "kinds": {}, "mtime": 0, "bad": 0, "events": []})
    for r in files:
        if not r["date_hint"].startswith(ym):
            continue
        d = day(r["date_hint"])
        if r["status"] != "색인됨":
            d["bad"] += 1
            continue
        d["n"] += 1
        d["kinds"][r["kind"]] = d["kinds"].get(r["kind"], 0) + 1
        if folder_index.date_basis(r["relpath"]) == "수정일":
            d["mtime"] += 1
    T = _titles(home)
    for e in experiments.list_experiments(home):
        if not ok(e["id"]):
            continue
        from .schedule import list_tasks
        for t in list_tasks(home, e["id"]):
            if t["kind"] == "meeting" and (t["planned_start"] or "").startswith(ym):
                day(t["planned_start"])["events"].append(f"회의: {t['name']}")
            elif (t["planned_end"] or "").startswith(ym):
                day(t["planned_end"])["events"].append(f"마감: {t['name']} ({T.get(e['id'], e['id'])})")
    return {"ym": ym, "year": y, "month": m, "first_weekday": _cal.monthrange(y, m)[0], "n_days": _cal.monthrange(y, m)[1],
            "days": days, "months": months, "today": brief_mod.today().isoformat()}


def day_files(home, q: dict) -> dict:
    """선택한 날짜(또는 기간)의 파일 목록. 읽지 못한 파일도 숨기지 않고 함께 보여 준다. /api/day"""
    from . import folder_index
    folder_index.init(home)
    st = (q.get("from") or q.get("date") or "").strip()
    en = (q.get("to") or st).strip()
    if not (re.fullmatch(r"\d{4}-\d{2}-\d{2}", st) and re.fullmatch(r"\d{4}-\d{2}-\d{2}", en)):
        raise ValueError("날짜 형식은 YYYY-MM-DD 입니다.")
    if st > en:
        st, en = en, st
    ok = _ok_exp_filter((q.get("exp") or "").strip() or None)
    T = _titles(home)
    items = []
    for r in home.q("SELECT f.*, s.experiment_id FROM ext_files f JOIN sources s ON s.id=f.source_id "
                    "WHERE f.status!='삭제됨' AND f.date_hint>=? AND f.date_hint<=? ORDER BY f.date_hint, f.relpath", (st, en)):
        if not ok(r["experiment_id"]):
            continue
        badge = {"엑셀": "XLSX", "PPT": "PPTX", "PDF": "PDF"}.get(r["kind"], r["kind"])
        basis = folder_index.date_basis(r["relpath"])
        good = r["status"] == "색인됨"
        items.append({"badge": badge, "group": GROUP.get(badge, "기타"), "title": Path(r["relpath"]).name,
                      "date": r["date_hint"], "loc": (f"{r['n_chunks'] or 0}개 조각 색인" if good else r["status"]) + f" · 날짜 기준: {basis}",
                      "text": r["relpath"] if good else (r["message"] or r["status"]), "exp": T.get(r["experiment_id"], r["experiment_id"] or ""),
                      "role": "" if good else "⚠ 내용 읽지 못함", "label": "", "confidence": "",
                      "pv": _pv(t="file", id=r["id"]) if good else ""})
    return {"from": st, "to": en, "items": items}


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
<meta name="description" content="labtrace — 엑셀·PPT·PDF 문서를 찾고, 캘린더로 날짜별로 보고, 기간 내용을 정리하는 문서 에이전트">
<title>labtrace — 내 문서 찾기·정리 에이전트</title>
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
/* 캘린더 */
#cal-scroll{padding:14px 16px;display:flex;flex-direction:column;gap:12px;background:var(--subtle)}
.cal-card{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:12px;box-shadow:var(--shadow-sm)}
.cal-top{display:flex;align-items:center;gap:6px;margin-bottom:6px}
.cal-title{border:0;background:none;font-size:16px;font-weight:750;color:var(--ink);padding:4px 8px;border-radius:8px;cursor:pointer}
.cal-title:hover{background:var(--acc-soft);color:var(--acc-hover)}
.cal-exp{margin-left:auto;max-width:210px;padding:5px 8px;font-size:12px}
.cal-months{display:flex;flex-wrap:wrap;gap:4px;align-items:center;font-size:11.5px;color:var(--muted);margin-bottom:8px}
.mchip{border:1px solid var(--line);background:#fff;border-radius:999px;padding:2px 9px;font-size:11.5px;cursor:pointer}
.mchip.on{background:var(--ink);color:#fff;border-color:var(--ink)}
.cal-grid{display:grid;grid-template-columns:repeat(7,1fr);gap:3px}
.cal-wd{text-align:center;font-size:11.5px;font-weight:700;color:var(--muted);padding:3px 0}.cal-wd.we{color:#b45309}
.cal-cell{min-height:62px;border:1px solid var(--line);border-radius:8px;background:#fff;padding:4px 5px;text-align:left;display:flex;flex-direction:column;gap:3px;cursor:pointer;font:inherit;color:inherit}
.cal-cell.blank{border:0;background:none;cursor:default}
.cal-cell:hover{border-color:var(--acc-border)}
.cal-cell.has{background:#f8fffd}
.cal-cell .dn{font-size:12px;font-weight:650;color:var(--ink2);display:flex;align-items:center;gap:3px}
.cal-cell.we .dn{color:#b45309}
.cal-cell.today .dn::after{content:'오늘';font-size:9.5px;background:var(--acc);color:#fff;border-radius:4px;padding:0 4px;margin-left:auto}
.cal-cell .mt{font-style:normal;font-size:10px;color:#a16207}.cal-cell .ev-mark,.cal-legend .ev-mark{font-style:normal;color:#7c3aed;font-size:9px}
.cal-cell .kcs{display:flex;flex-wrap:wrap;gap:2px}
.kc{font-size:10px;line-height:15px;border-radius:4px;padding:0 4px;font-weight:650;white-space:nowrap}
.k-PPT{background:#ffedd5;color:#9a3412}.k-PDF{background:#fee2e2;color:#991b1b}.k-엑셀{background:#dcfce7;color:#166534}.k-bad{background:#e2e8f0;color:#475569}
.cal-cell.sel{background:var(--acc-soft);border-color:var(--acc-border)}
.cal-cell.edge{outline:2px solid var(--acc);outline-offset:-1px}
.cal-cell.armed{box-shadow:0 0 0 3px rgba(13,101,93,.18)}
.cal-legend{display:flex;flex-wrap:wrap;gap:10px;font-size:11px;color:var(--muted);margin-top:8px;align-items:center}
.cal-legend .dot{display:inline-block;width:10px;height:10px;border-radius:3px;margin-right:4px;vertical-align:-1px}
.cal-mt{margin-left:auto}
.cal-sel{border:1px solid var(--line);border-radius:12px}
.cal-sel .field-row{grid-template-columns:1fr 1fr 1.2fr}
.cal-hint{font-size:12px;color:var(--muted);margin-bottom:4px}
#period-out{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:14px 16px}
.agent-body li.sub{color:var(--ink2)}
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
.slide-wrap{margin:0 0 22px;scroll-margin-top:52px}.slide-wrap figcaption{font-size:12px;color:var(--muted);margin:0 0 5px}
.slide-wrap.target figcaption{color:#9a3412;font-weight:700}
.slide{position:relative;width:100%;background:#fff;container-type:inline-size;box-shadow:var(--shadow-md);border-radius:6px;overflow:hidden}
.slide-wrap.target .slide{outline:3px solid #fb923c;outline-offset:3px}
.sh{position:absolute}.sh.pic{overflow:hidden}.sh img,img.sh{object-fit:contain}
.slide.rendered{background:#fff}.slide.rendered img{width:100%;height:100%;display:block;object-fit:contain}
.deck-tabs{display:flex;gap:5px;margin:-18px auto 10px;padding:12px 0 6px;position:sticky;top:-18px;z-index:5;background:#eef1f5;max-width:min(1000px,calc((100vh - 260px) * 1.78))}.deck-tab{border:1px solid var(--line);background:#fff;border-radius:999px;padding:4px 12px;font-size:12px;font-weight:600;color:var(--ink2)}.deck-tab.on{background:var(--acc);color:#fff;border-color:var(--acc)}
.tx{line-height:1.2;padding:.4cqw .8cqw;font-family:"Malgun Gothic",Calibri,sans-serif;color:#222}.tx p{margin:0 0 .25em}
.tbl table{width:100%;height:100%;border-collapse:collapse;table-layout:fixed}.tbl td,.tbl th{border:1px solid #fff;padding:.15em .4em;text-align:left;vertical-align:middle;overflow-wrap:anywhere;font-weight:400}
.tbl th{font-weight:700}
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
#toast .up-head{display:flex;flex-wrap:wrap;gap:4px 10px;align-items:baseline;padding-right:30px}#toast .up-head span{color:#94a3b8;font-size:12px}
#toast .bar{height:8px;background:rgba(255,255,255,.14);border-radius:999px;overflow:hidden;margin:8px 0 6px}#toast .bar i{display:block;height:100%;background:#34d399;transition:width .25s}
#toast .ok{color:#6ee7b7}#toast .no{color:#fca5a5}#toast .sk{color:#94a3b8}
.kbd{font-size:11px;border:1px solid var(--line-strong);border-bottom-width:2px;border-radius:4px;padding:0 5px;background:var(--subtle);color:var(--ink2)}

@media (max-width:960px){
  .workflow-grid,.home-Split{grid-template-columns:1fr}
  #view-workspace.on{grid-template-columns:1fr}
  #right-pane{border-top:1px solid var(--line)}
}
</style>
<style id="grok-theme">
.audit-sum{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin:8px 0}.as{font-weight:600;font-size:12px;border-radius:999px;padding:3px 10px;border:1px solid transparent}
.as.bad{background:rgba(248,113,113,.14);color:#fca5a5;border-color:rgba(248,113,113,.35)}.as.dr{background:rgba(251,191,36,.12);color:#fcd34d;border-color:rgba(251,191,36,.3)}
.as.ok{background:rgba(74,222,128,.12);color:#86efac;border-color:rgba(74,222,128,.3)}.audit-note{font-size:12px;color:var(--muted)}
/* v0.9.1 대화형 다크 테마 — 검은 배경 · 가운데 큰 둥근 입력창 · 칩 · 카드 없는 답변.
   기존 규칙 뒤에 덮어쓰는 방식(아이디·클래스·문구는 그대로). 문서 미리 보기(.xl .slide .doc)는 원본 충실도를 위해 밝게 둔다. */
:root{
  --bg:#0b0b0c;--surface:#141416;--subtle:#1a1a1d;--subtle2:#232327;
  --ink:#f2f2f3;--ink2:#c7c7cc;--muted:#8e8e95;
  --line:#26262a;--line-strong:#3a3a40;
  --acc:#f2f2f3;--acc-hover:#ffffff;--acc-soft:rgba(255,255,255,.07);--acc-border:#4a4a52;
  --hl:#facc15;--warn-bg:rgba(239,68,68,.12);--warn-ink:#fca5a5;--warn-line:rgba(239,68,68,.35);
  --draft-bg:rgba(245,158,11,.12);--draft-ink:#fcd34d;
  --radius:16px;--radius-sm:10px;
  --shadow-sm:none;--shadow-md:0 12px 40px rgba(0,0,0,.55);
  color-scheme:dark;
}
body{background:var(--bg);color:var(--ink);-webkit-font-smoothing:antialiased}
::selection{background:rgba(255,255,255,.22)}
*{scrollbar-color:#3a3a40 transparent}
:focus-visible{outline:2px solid #f2f2f3;outline-offset:2px}
.hero-input:focus-visible,.chat-input:focus-visible,.inp:focus-visible{outline:none}
/* 상단 바: 배경과 하나로 */
.topbar{background:var(--bg);border-bottom:1px solid transparent}
.brand-btn svg rect{fill:#f2f2f3}.brand-btn svg circle,.brand-btn svg path{stroke:#0b0b0c}
.brand-btn:hover{background:var(--subtle)}
.nav-tabs{background:transparent;border:0;gap:2px}
.nav-tab{color:var(--muted);border-radius:999px;padding:7px 14px}
.nav-tab:hover{color:var(--ink);background:var(--subtle)}
.nav-tab.on{background:var(--subtle2);color:var(--ink);box-shadow:none}
.nav-tab.on .nav-count,.nav-count{background:var(--line-strong);color:var(--ink)}
/* 버튼: 주 버튼은 흰 바탕·검은 글자 */
.btn{background:transparent;border-color:var(--line-strong);color:var(--ink2);border-radius:999px}
.btn:hover{background:var(--subtle2);border-color:var(--acc-border);color:var(--ink)}
.btn.pri{background:#f2f2f3;border-color:#f2f2f3;color:#0b0b0c}
.btn.pri:hover{background:#fff;border-color:#fff;color:#000}
.btn.ghost{border-color:transparent}
/* 홈: 가운데 정렬된 큰 질문 + 알약 모양 입력창 */
#view-home{padding-top:6vh}
.hero-box{background:transparent;border:0;box-shadow:none;padding:12px 0 8px;max-width:780px;margin:0 auto 28px}
.hero-top{justify-content:center;text-align:center;margin-bottom:26px}
.hero-top h2{font-size:34px;font-weight:650;letter-spacing:-.8px;margin-bottom:10px}
.hero-top>div{min-width:0;width:100%}
.hero-top p{font-size:14.5px;color:var(--muted);max-width:620px;margin:0 auto}
.hero-top p b{color:var(--ink2);font-weight:600}
.hero-form{position:relative;gap:0;align-items:center;background:var(--surface);border:1px solid var(--line-strong);
  border-radius:30px;padding:6px 6px 6px 0;transition:border-color .15s,box-shadow .15s}
.hero-form:focus-within{border-color:#5a5a62;box-shadow:0 0 0 4px rgba(255,255,255,.04)}
.hero-input-wrap svg{color:var(--muted);left:20px}
.hero-input{background:transparent!important;border:0!important;box-shadow:none!important;padding:14px 14px 14px 50px;font-size:16px;color:var(--ink)}
.hero-input::placeholder,.chat-input::placeholder,.inp::placeholder{color:#6f6f76}
.send-btn{flex:none;width:44px;height:44px;padding:0!important;border-radius:50%!important;justify-content:center}
.send-btn svg{display:block}
.hero-examples{justify-content:center;margin-top:16px;gap:8px}
.hero-examples>span{display:none}
.ex-pill{background:transparent;border:1px solid var(--line-strong);color:var(--ink2);padding:7px 14px;font-size:12.5px}
.ex-pill:hover{background:var(--subtle2);border-color:var(--acc-border);color:var(--ink)}
.demo-banner{background:var(--subtle);border:1px solid var(--line);color:var(--ink2);border-radius:14px;max-width:780px;margin:0 auto 18px}
.demo-banner b{color:var(--ink)}
.wf-card,.panel-card{background:var(--surface);border:1px solid var(--line);box-shadow:none;border-radius:18px}
.wf-card:hover{border-color:var(--line-strong)}
.wf-card p{color:var(--muted)}
.mini-row{background:var(--subtle);border-color:transparent}
.mini-row:hover{background:var(--subtle2);border-color:var(--line-strong)}
/* 워크스페이스 */
#left-pane{background:var(--bg);border-right:1px solid var(--line)}
.sec-head{background:var(--bg);border-bottom:1px solid var(--line)}
#chat-feed{background:var(--bg);padding:22px 20px;gap:20px}
.msg-user{background:var(--subtle2);color:var(--ink);border-radius:22px;padding:11px 16px;box-shadow:none;max-width:80%}
.msg-agent{background:transparent;border:0;box-shadow:none;padding:2px 2px 0;border-radius:0}
.trace-bar{border-bottom:1px solid var(--line)}
.trace-badge{background:var(--subtle2);color:var(--ink)}
.trace-src{background:var(--subtle);color:var(--muted)}
.agent-body{font-size:14.5px;line-height:1.75}
.agent-body h3{color:var(--ink)}
.agent-body pre{background:var(--surface);border-color:var(--line)}
.cit-box{border-top:1px solid var(--line)}
.chat-form{background:var(--bg);border-top:0;padding:10px 16px 16px}
.chat-form{position:relative}
.chat-input{background:var(--surface);border:1px solid var(--line-strong);border-radius:26px;padding:13px 18px;font-size:14.5px;color:var(--ink)}
.chat-input:focus{background:var(--surface);border-color:#5a5a62;box-shadow:0 0 0 4px rgba(255,255,255,.04)}
.form-card,.search-bar,#filters,#cal-scroll{background:var(--bg);border-color:var(--line)}
.inp{background:var(--surface);border-color:var(--line-strong);color:var(--ink);border-radius:10px}
.inp:focus{border-color:#5a5a62}
input[type=date]::-webkit-calendar-picker-indicator{filter:invert(.85)}
.scroll-out,#period-out{background:var(--bg)}
#period-out{border-color:var(--line)}
.cal-card{background:var(--surface);border-color:var(--line)}
.cal-title:hover{background:var(--subtle2);color:var(--ink)}
.mchip{background:transparent;border-color:var(--line-strong);color:var(--ink2)}
.mchip.on{background:#f2f2f3;color:#0b0b0c;border-color:#f2f2f3}
.cal-cell{background:var(--subtle);border-color:var(--line)}
.cal-cell.has{background:#17191b}
.cal-cell:hover{border-color:var(--acc-border)}
.cal-cell.sel{background:rgba(255,255,255,.10);border-color:#6a6a72}
.cal-cell.edge{outline-color:#f2f2f3}
.cal-cell.today .dn::after{background:#f2f2f3;color:#0b0b0c}
.cal-cell .dn{color:var(--ink2)}
.cal-wd.we,.cal-cell.we .dn{color:#fbbf24}
.cal-cell .mt{color:#fcd34d}.cal-cell .ev-mark,.cal-legend .ev-mark{color:#c4b5fd}
.k-PPT{background:rgba(249,115,22,.18);color:#fdba74}.k-PDF{background:rgba(239,68,68,.18);color:#fca5a5}
.k-엑셀{background:rgba(34,197,94,.18);color:#86efac}.k-bad{background:var(--subtle2);color:var(--muted)}
.seg-switch{background:var(--subtle)}.seg-btn.on{background:var(--subtle2);color:var(--ink)}
.flt{background:transparent;border-color:var(--line-strong);color:var(--muted)}
.flt.on{background:#f2f2f3;color:#0b0b0c;border-color:#f2f2f3}
.item{background:var(--surface);border-color:var(--line);border-radius:14px}
.item:hover{background:var(--subtle);border-color:var(--line-strong)}
.item.sel{background:var(--subtle2);border-color:#6a6a72;box-shadow:inset 3px 0 0 #f2f2f3}
.it-loc{color:#d4d4d8}
.b-XLSX{background:rgba(34,197,94,.16);color:#86efac}.b-PDF{background:rgba(239,68,68,.16);color:#fca5a5}
.b-PPTX{background:rgba(249,115,22,.16);color:#fdba74}.b-보고서{background:rgba(59,130,246,.18);color:#93c5fd}
.b-측정표,.b-원본{background:rgba(139,92,246,.18);color:#c4b5fd}.b-일정{background:rgba(245,158,11,.16);color:#fcd34d}
.b-설계{background:var(--subtle2);color:var(--ink2)}
.tag{background:var(--subtle2);color:var(--ink2)}.tag.ok{background:rgba(34,197,94,.16);color:#86efac}
mark{background:var(--hl);color:#111}
/* 오른쪽 근거 뷰어: 어두운 바탕 위 밝은 문서 */
#right-pane{background:#0f0f11}
#pv-head{background:var(--bg);border-bottom:1px solid var(--line)}
#pv-body{background:#0f0f11}
.pv-empty svg{stroke:#55555c}
.pv-note{border-color:rgba(245,158,11,.35)}
.deck-tabs{background:#0f0f11}
.deck-tab,.pv-tab{background:transparent;border-color:var(--line-strong);color:var(--ink2)}
.deck-tab.on,.pv-tab.on{background:#f2f2f3;color:#0b0b0c;border-color:#f2f2f3}
.slide-wrap figcaption{color:var(--muted)}
.slide-wrap.target figcaption{color:#fdba74}
.notes{background:#1a1a1d;color:var(--ink2);border-color:var(--line)}
.pdf-text{color:var(--ink)}
table.plain td,table.plain th{border-color:var(--line)}table.plain th{background:var(--subtle)}
table.plain tr.hit td{background:rgba(250,204,21,.18)}
.doc table.plain td,.doc table.plain th{border-color:#e2e8f0}.doc table.plain th{background:#f8fafc}
.doc{color:#0f172a}
.xl{color:#0f172a}  /* 흰 엑셀 격자 안 글자가 다크 테마의 밝은 글자색을 물려받아 안 보이던 문제 */
/* 하단 · 팝업 · 알림 */
footer{background:var(--bg);border-top:1px solid var(--line);color:var(--muted)}
footer .lock{color:var(--ink2)}
#drop{background:rgba(0,0,0,.86)}
.pop{background:var(--surface);border-color:var(--line-strong)}
.pop select{background:var(--subtle);color:var(--ink);border-color:var(--line-strong)}
#toast{background:#1c1c1f;border:1px solid var(--line-strong);color:var(--ink)}
.kbd{background:var(--subtle);border-color:var(--line-strong);color:var(--ink2)}
.empty{color:var(--muted)}
@media (max-width:640px){
  body{grid-template-rows:auto 1fr auto;grid-template-columns:minmax(0,1fr)}
  .topbar>*{min-width:0}
  .topbar{flex-wrap:wrap;gap:6px;padding:8px 12px}
  .brand-btn span{display:none}
  .nav-tabs{order:3;width:100%;overflow-x:auto}
  .hero-top h2{font-size:26px}
  #view-home{padding:20px 14px 32px}
  #right-pane{max-height:60vh}
  .pop{right:12px;left:12px;width:auto}
  #toast{left:12px;right:12px;width:auto}
  footer{flex-wrap:wrap;padding:6px 12px;gap:6px}
  footer>span:last-child{display:none!important}
  .nav-tabs{scrollbar-width:none}
  .hero-input{font-size:15px;text-overflow:ellipsis}
}
</style></head><body>

<header class="topbar">
  <button type="button" class="brand-btn" id="btn-home" title="처음 화면(홈)으로 이동">
    <svg width="28" height="28" viewBox="0 0 32 32"><rect width="32" height="32" rx="8" fill="#0d655d"/><circle cx="14" cy="14" r="6.5" fill="none" stroke="#fff" stroke-width="2.8"/><path d="M19 19l5.5 5.5" stroke="#fff" stroke-width="3" stroke-linecap="round"/></svg>
    <div><h1>labtrace</h1><span>내 문서 찾기·정리 에이전트</span></div>
  </button>

  <nav class="nav-tabs" aria-label="주요 기능 전환">
    <button type="button" class="nav-tab on" data-view="home" id="tab-home">홈</button>
    <button type="button" class="nav-tab" data-view="agent" id="tab-agent">에이전트 대화</button>
    <button type="button" class="nav-tab" data-view="calendar" id="tab-calendar">캘린더 · 구간 정리</button>
    <button type="button" class="nav-tab" data-view="library" id="tab-library">자료함 <span class="nav-count" id="nav-file-cnt">0</span></button>
  </nav>

  <div class="top-actions">
    <button type="button" class="btn sm" id="btn-toggle-wide" hidden>미리보기 접기</button>
    <button type="button" class="btn pri" id="b-add">＋ 자료 추가</button>
    <button type="button" class="btn ghost" id="b-quit" title="로컬 서버 종료" aria-label="로컬 서버 종료">⏻</button>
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
            <p>흩어진 엑셀·PPT·PDF에서 원하는 내용이 <b>어느 파일 몇 번째 행·슬라이드·쪽</b>에 있는지 찾고, 캘린더로 날짜별 문서를 보며 기간 내용을 정리합니다.</p>
          </div>
        </div>
        <form class="hero-form" id="hero-form" autocomplete="off">
          <div class="hero-input-wrap">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><path d="M20 20l-4.2-4.2"/></svg>
            <input class="hero-input" id="hero-q" placeholder="에이전트에게 요청하세요 — 예) 11월 자료 내용 정리해줘 · 프로브 교체 기록 찾아줘">
          </div>
          <button type="submit" class="btn pri send-btn" aria-label="에이전트 실행" title="에이전트 실행 (Enter)"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M12 19V5"/><path d="M5 12l7-7 7 7"/></svg></button>
        </form>
        <div class="hero-examples">
          <span>예시 요청:</span>
          <button type="button" class="ex-pill" data-ask="2026-11-16 ~ 2026-12-01 자료 내용 종합 정리해줘">기간별 문서·수치 종합 정리</button>
          <button type="button" class="ex-pill" data-ask="프로브 교체 기록 어디 있었지?">PDF·엑셀 통합 근거 검색</button>
          <button type="button" class="ex-pill" data-ask="랩미팅 PPT에서 재확인 찾아줘">PPT 슬라이드·발표자 노트 검색</button>
          <button type="button" class="ex-pill" data-ask="이번 주 일정 정리해줘">이번 주 일정 정리</button>
          <button type="button" class="ex-pill" data-ask="숫자 맞는지 확인해줘">엑셀·PPT 숫자 대조</button>
        </div>
      </div>

      <div class="workflow-grid">
        <div class="wf-card">
          <div>
            <h3>📅 캘린더로 날짜별 문서 보기</h3>
            <p>파일 이름의 날짜(없으면 수정일)로 문서를 달력에 놓습니다. 날짜를 누르면 그날 파일이, 기간을 고르면 그 기간의 내용 정리가 나옵니다.</p>
          </div>
          <div class="wf-foot">
            <span style="font-size:12px;color:var(--muted)" id="home-range-hint">날짜 구간 선택</span>
            <button type="button" class="btn sm pri" onclick="switchView('calendar')">캘린더 열기 →</button>
          </div>
        </div>

        <div class="wf-card">
          <div>
            <h3>🔎 근거 위치까지 찾기</h3>
            <p>단어 하나로 모든 문서를 한 번에 찾고, 엑셀은 해당 행, PPT는 원본 모양 슬라이드, PDF는 해당 쪽을 오른쪽에 바로 엽니다.</p>
          </div>
          <div class="wf-foot">
            <span style="font-size:12px;color:var(--muted)">원본은 읽기만 합니다</span>
            <button type="button" class="btn sm" onclick="switchView('library')">자료함 검색 →</button>
          </div>
        </div>

        <div class="wf-card">
          <div>
            <h3>📂 내 자료 추가</h3>
            <p>엑셀(.xlsx)·파워포인트(.pptx)·PDF 파일이나 폴더를 이 창에 끌어다 놓으면 원본 그대로 복사해 행·슬라이드·쪽 단위로 색인합니다. 진행률(%)이 표시됩니다.</p>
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
            <h3>프로젝트</h3>
            <span style="font-size:12px;color:var(--muted)" id="home-exp-cnt"></span>
          </div>
          <ul class="mini-list" id="home-exp-list"></ul>
        </div>
      </div>
    </div>
  </section>

  <!-- 2. 분할 워크스페이스 (에이전트 대화 / 캘린더·구간 정리 / 자료함) -->
  <section class="view" id="view-workspace">
    <aside id="left-pane">
      <!-- (A) 에이전트 대화 -->
      <div class="pane-section" id="sec-agent">
        <div class="sec-head">
          <div>
            <h2>에이전트 대화</h2>
            <p>질문 의도에 맞춰 검색·기간 정리·일정 정리를 수행하고, 근거 파일을 오른쪽에 엽니다.</p>
          </div>
          <div style="display:flex;gap:6px">
            <button type="button" class="btn sm ghost" id="btn-clear-chat">대화 비우기</button>
            <button type="button" class="btn sm" onclick="switchView('home')">← 홈</button>
          </div>
        </div>
        <div id="chat-feed"></div>
        <form class="chat-form" id="chat-form" autocomplete="off">
          <input class="chat-input" id="chat-q" placeholder="질문이나 지시를 입력하세요 (예: 11월 내용 정리해줘 / 프로브 교체 언제였지?)">
          <button type="submit" class="btn pri send-btn" aria-label="보내기" title="보내기 (Enter)"><svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><path d="M12 19V5"/><path d="M5 12l7-7 7 7"/></svg></button>
        </form>
      </div>

      <!-- (B) 캘린더 · 구간 정리 -->
      <div class="pane-section" id="sec-calendar">
        <div class="sec-head">
          <div>
            <h2>캘린더 · 구간 정리</h2>
            <p>날짜를 누르면 그날 문서, 두 날짜를 차례로 누르면(또는 Shift+클릭) 기간이 선택됩니다.</p>
          </div>
          <button type="button" class="btn sm" onclick="switchView('home')">← 홈</button>
        </div>
        <div class="scroll-out" id="cal-scroll">
          <div class="cal-card">
            <div class="cal-top">
              <button type="button" class="btn sm ghost" id="cal-prev" aria-label="이전 달">◀</button>
              <button type="button" class="cal-title" id="cal-title" title="이 달 전체를 기간으로 선택"></button>
              <button type="button" class="btn sm ghost" id="cal-next" aria-label="다음 달">▶</button>
              <select class="inp cal-exp" id="cal-exp" aria-label="프로젝트 범위"></select>
            </div>
            <div class="cal-months" id="cal-months"></div>
            <div class="cal-grid" id="cal-grid" role="grid"></div>
            <div class="cal-legend"><span><i class="dot k-PPT"></i>PPT</span><span><i class="dot k-PDF"></i>PDF</span><span><i class="dot k-엑셀"></i>엑셀</span>
              <span><i class="dot k-bad"></i>읽지 못함</span><span><i class="ev-mark">●</i>일정(마감·회의)</span><span class="cal-mt">ⓜ 이름에 날짜가 없어 수정일 기준</span></div>
          </div>
          <form class="form-card cal-sel" id="period-form" autocomplete="off">
            <div class="preset-row">
              <span style="font-size:11.5px;color:var(--muted);font-weight:600;margin-right:4px">빠른 구간:</span>
              <button type="button" class="btn sm" data-range="week">이번 주</button>
              <button type="button" class="btn sm" data-range="14d">최근 14일</button>
              <button type="button" class="btn sm" data-range="month">보고 있는 달</button>
              <button type="button" class="btn sm" data-range="all">전체 기간</button>
            </div>
            <div class="field-row">
              <div class="field-group"><label for="p-from">시작일</label><input type="date" class="inp" id="p-from" required></div>
              <div class="field-group"><label for="p-to">종료일</label><input type="date" class="inp" id="p-to" required></div>
              <div class="field-group"><label for="p-q">키워드 (선택)</label><input class="inp" id="p-q" placeholder="예: 프로브, 경도"></div>
            </div>
            <div style="display:flex;gap:8px">
              <button type="submit" class="btn pri" style="flex:1;justify-content:center" id="p-run">이 기간 내용 정리</button>
              <button type="button" class="btn" id="p-files">이 기간 파일 목록</button>
            </div>
          </form>
          <div id="period-out">
            <div class="empty">날짜를 누르면 그날 문서 목록이, <b>[이 기간 내용 정리]</b>를 누르면 날짜별 흐름·문서 요지·공통 주제·확인할 점이 여기에 나옵니다.</div>
          </div>
        </div>
      </div>

      <!-- (D) 자료함 검색·목록 -->
      <div class="pane-section" id="sec-library">
        <div class="sec-head">
          <div>
            <h2>자료함 · 통합 검색</h2>
            <p>등록된 엑셀·PPT·PDF와 프로젝트 기록을 검색하고 오른쪽에서 원본을 확인합니다.</p>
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
  <label style="font-size:12px;color:var(--muted);font-weight:600">연결할 프로젝트 (선택)</label>
  <select id="sel-exp"></select>
  <div class="row">
    <label for="in-files" class="btn pri" id="b-files" role="button" tabindex="0">파일 선택</label>
    <label for="in-dir" class="btn" id="b-dir" role="button" tabindex="0">폴더째 선택</label>
  </div>
  <div class="hint">탐색기에서 파일이나 폴더를 <b>이 화면 아무 곳에나 끌어다 놓아도</b> 됩니다. 원본 파일은 바이트 그대로 복사되며, 진행률(%)을 보여 줍니다. 지원하지 않는 형식은 보내기 전에 걸러 냅니다.</div>
</div>

<div id="toast" role="status" aria-live="polite"></div>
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
    ['agent','calendar','library'].forEach(k=>$('#sec-'+k).classList.toggle('on',k===v));
  }
  if(v==='agent'){renderChat();setTimeout(()=>$('#chat-q').focus(),30)}
  if(v==='library'&&!ITEMS.length)recent();
  if(v==='calendar')calRender();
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
  if(STATE.readonly){$('#b-add').hidden=true;$('#f-lock').textContent='☁ 읽기 전용 데모 모드';
    /* 읽기 전용 배포에서는 업로드가 막혀 있으므로 홈 카드의 추가 버튼도 숨기고 안내를 바꾼다 */
    $$('[data-open-upload]').forEach(b=>b.hidden=true);
    const ac=$('[data-open-upload]')?.closest('.wf-card');
    if(ac){ac.querySelector('h3').textContent='📂 내 자료로 써 보기';ac.querySelector('p').textContent='이 화면은 심사·체험용 읽기 전용 데모라 자료 추가가 꺼져 있습니다. 내 엑셀·PPT·PDF로 써 보려면 PC에서 run_labtrace.bat(또는 run_labtrace.sh)로 실행해 끌어다 놓으세요.'}}
  else{$('#b-add').hidden=false}

  const opts='<option value="">연결 안 함 (공통/미분류 문서)</option>'+(STATE.exps||[]).map(e=>`<option value="${esc(e.id)}">${esc(e.title)} (${esc(e.id)})</option>`).join('');
  $('#sel-exp').innerHTML=opts;
  $('#cal-exp').innerHTML='<option value="">전체 프로젝트 + 공통 문서</option>'+(STATE.exps||[]).map(e=>`<option value="${esc(e.id)}">${esc(e.title)} (${esc(e.id)})</option>`).join('');

  const b=STATE.bounds||{};
  if(b.min&&!$('#p-from').value)$('#p-from').value=b.min;
  if(b.max&&!$('#p-to').value)$('#p-to').value=b.max;
  if(b.min&&b.max)$('#home-range-hint').textContent=`기록 범위: ${b.min} ~ ${b.max}`;
  $('#home-file-hint').textContent=`현재 ${s.indexed||0}개 문서 색인됨`;

  /* 홈 화면: 샘플 안내 배너 + 최근 문서 + 프로젝트 목록 */
  const hasDemo=(STATE.exps||[]).some(e=>e.is_demo);
  $('#demo-banner-slot').innerHTML=hasDemo?`<div class="demo-banner">
    <span>💡 <b>체험용 샘플 데이터</b>(식품 실험 예시: 엑셀·PPT·PDF와 프로젝트 2건)가 미리 들어 있습니다. ${STATE.readonly?'이 배포는 <b>읽기 전용 데모</b>라 자료 추가는 꺼져 있습니다 — 아래 예시 칩을 누르거나 질문을 입력해 바로 체험해 보세요.':'연구 자료가 아니어도 됩니다 — 업무 보고서·회의 자료·강의 PPT 등 내 문서를 <b>[＋ 자료 추가]</b>로 올려 보세요.'}</span>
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
    <button type="button" class="btn sm" data-brief="${esc(e.title)}">정리</button>
  </li>`).join('')||'<li class="empty" style="padding:16px">등록된 프로젝트가 없습니다. 문서만 올려도 검색·캘린더·기간 정리는 모두 됩니다.</li>';
  el.querySelectorAll('[data-brief]').forEach(b=>b.onclick=()=>askAgent(b.dataset.brief+' 실험 정리해줘'));
}

/* 공통 근거 카드 HTML */
function tags(x){const t=[];if(x.exp)t.push(`<span class="tag">${esc(x.exp)}</span>`);
  if(x.role)t.push(`<span class="tag ${/승인본$/.test(x.role)&&!/이전/.test(x.role)?'ok':/초안/.test(x.role)?'draft':/⚠|이전/.test(x.role)?'warn':''}">${esc(x.role)}</span>`);
  if(x.label)t.push(`<span class="tag">${esc(x.label)}</span>`);if(x.confidence)t.push(`<span class="tag ${x.confidence==='모호'?'warn':''}">신뢰: ${esc(x.confidence)}</span>`);
  return t.length?`<div class="tags">${t.join('')}</div>`:''}

function renderCitationCards(cits,q,label,limit){
  if(!cits||!cits.length)return '';
  return `<div class="cit-box">
    <div class="cit-lbl"><span>${label||`📎 연결된 근거 자료 (${cits.length}건 · 클릭하면 오른쪽에 열림)`}</span></div>
    <div class="cit-list">${cits.slice(0,limit||12).map((x,i)=>`<div class="item cit-item" data-badge="${esc(x.badge)}" data-pv="${esc(x.pv)}" data-title="${esc(x.title)}">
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
  window._curPv=pv;window._curExtra=extra||'';
  $('#pv-head').innerHTML=`<div><div class="t">${esc(fallbackTitle||'문서 불러오는 중')}</div><div class="s">불러오는 중…</div></div>`;
  $('#pv-body').innerHTML='';
  const tok=(window._pvTok=(window._pvTok||0)+1);
  const p=await api('/api/preview?'+pv+(extra||''));
  if(tok!==window._pvTok)return;  // 늦게 도착한 이전 미리 보기 응답이 새 선택을 덮어쓰지 않게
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
  $('#pv-body').querySelectorAll('.deck-switch').forEach(sw=>sw.querySelectorAll('.deck-tab').forEach(b=>b.onclick=()=>{
    sw.querySelectorAll('.deck-tab').forEach(t=>t.classList.toggle('on',t===b));
    sw.querySelectorAll('.deck-pane').forEach(pn=>pn.hidden=pn.dataset.i!==b.dataset.i);
    const t=[...sw.querySelectorAll('#pv-target')].find(e=>e.offsetParent!==null);if(t)t.scrollIntoView({block:'start'})}));
  /* 원본 모양 변환이 아직 끝나지 않았으면 잠시 뒤 같은 문서를 다시 연다(다른 문서를 열었으면 중단) */
  clearTimeout(window._pvRetry);
  if(p.pending&&basePv){const tries=(window._pvTries&&window._pvTries.pv===basePv)?window._pvTries.n+1:1;window._pvTries={pv:basePv,n:tries};
    if(tries<=40)window._pvRetry=setTimeout(()=>{if(window._curPv===basePv)openPreviewByPv(basePv,p.title,window._curExtra||'')},3000)}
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
        <h3 style="margin-top:0">안녕하세요, 문서 찾기·정리 에이전트 labtrace입니다.</h3>
        <p>단순 키워드 검색뿐 아니라 아래 작업을 자연어로 지시하실 수 있습니다.</p>
        <ul>
          <li><b>기간별 내용 종합 정리</b>: <code>"11월 자료 내용 정리해줘"</code>, <code>"2026-11-16~2026-12-01 내용 요약해줘"</code></li>
          <li><b>근거 위치 검색</b>: <code>"프로브 교체 언제였지?"</code>, <code>"랩미팅 PPT에서 재확인 찾아줘"</code></li>
          <li><b>일정 정리</b>: <code>"이번 주 일정 정리해줘"</code></li>
          <li><b>숫자 대조</b>: <code>"숫자 맞는지 확인해줘"</code> — 엑셀 정리본·발표 PPT 숫자를 승인본과 맞대어 봄</li>
        </ul>
      </div>
      <div style="display:flex;flex-wrap:wrap;gap:6px;margin-top:10px">
        <button type="button" class="ex-pill" data-q="2026-11-16 ~ 2026-12-01 자료 내용 종합 정리해줘">2026-11-16 ~ 12-01 내용 정리</button>
        <button type="button" class="ex-pill" data-q="프로브 교체 기록 찾아줘">프로브 교체 근거 찾기</button>
        <button type="button" class="ex-pill" data-q="이번 주 일정 정리해줘">이번 주 일정 정리</button>
        <button type="button" class="ex-pill" data-q="숫자 맞는지 확인해줘">엑셀·PPT 숫자 대조</button>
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
      (r.audit?`<div class="audit-sum"><span class="as bad">불일치 ${r.audit['불일치']}</span><span class="as dr">초안에서 바뀜 ${r.audit['초안에서 바뀜']}</span><span class="as dr">초안과 일치 ${r.audit['초안과 일치']}</span><span class="as ok">일치 ${r.audit['일치']}</span></div><p class="audit-note">불일치 = 옮겨 적다 틀렸을 수 있음 · 초안에서 바뀜 = 초안 승인 뒤 고칠 곳(원자료는 그대로) · 카드를 누르면 그 셀·슬라이드가 열립니다. 전체 목록은 [자료함]에서 같은 질문으로 볼 수 있습니다.</p>`:'')+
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

/* ---------------- (B) 캘린더 · 구간 정리 ---------------- */
let CAL={ym:'',data:null,pending:null};
const WD=['월','화','수','목','금','토','일'];
function shiftDays(iso,delta){const d=new Date(iso+'T00:00:00');d.setDate(d.getDate()+delta);
  return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`}
function shiftMonth(ym,delta){let y=+ym.slice(0,4),m=+ym.slice(5)+delta;while(m<1){m+=12;y--}while(m>12){m-=12;y++}return `${y}-${String(m).padStart(2,'0')}`}
function monthEnd(ym){const y=+ym.slice(0,4),m=+ym.slice(5);return `${ym}-${String(new Date(y,m,0).getDate()).padStart(2,'0')}`}
async function calRender(ym){
  const qs=new URLSearchParams({ym:ym||CAL.ym||'',exp:$('#cal-exp').value});
  let d;try{d=await api('/api/calendar?'+qs.toString())}catch(e){$('#cal-grid').innerHTML=`<div class="pv-note">${esc(e.message)}</div>`;return}
  CAL.data=d;CAL.ym=d.ym;
  $('#cal-title').textContent=`${d.year}년 ${d.month}월`;
  $('#cal-months').innerHTML=d.months.length>1?'<span>문서가 있는 달:</span>'+d.months.map(m=>`<button type="button" class="mchip${m===d.ym?' on':''}" data-ym="${m}">${m}</button>`).join(''):'';
  $('#cal-months').querySelectorAll('.mchip').forEach(b=>b.onclick=()=>calRender(b.dataset.ym));
  let h=WD.map((w,k)=>`<div class="cal-wd${k>=5?' we':''}">${w}</div>`).join('');
  for(let k=0;k<d.first_weekday;k++)h+='<div class="cal-cell blank"></div>';
  for(let n=1;n<=d.n_days;n++){
    const iso=`${d.ym}-${String(n).padStart(2,'0')}`, x=d.days[iso]||{n:0,kinds:{},mtime:0,bad:0,events:[]};
    const wdi=(d.first_weekday+n-1)%7;
    const chips=Object.entries(x.kinds).map(([k,c])=>`<span class="kc k-${esc(k)}">${esc(k)} ${c}</span>`).join('')+(x.bad?`<span class="kc k-bad">읽지 못함 ${x.bad}</span>`:'');
    const tip=[`${iso} (${WD[wdi]})`,...Object.entries(x.kinds).map(([k,c])=>`${k} ${c}개`),x.bad?`읽지 못한 파일 ${x.bad}개`:'',
      x.mtime?`이름에 날짜가 없어 수정일 기준 ${x.mtime}개`:'',...x.events].filter(Boolean).join('\n');
    h+=`<button type="button" class="cal-cell${x.n||x.bad?' has':''}${iso===d.today?' today':''}${wdi>=5?' we':''}" data-d="${iso}" title="${esc(tip)}">
      <span class="dn">${n}${x.mtime?'<i class="mt" aria-label="수정일 기준">ⓜ</i>':''}${x.events.length?`<i class="ev-mark" aria-label="일정 ${x.events.length}개">●</i>`:''}</span>
      <span class="kcs">${chips}</span></button>`}
  $('#cal-grid').innerHTML=h;
  $('#cal-grid').querySelectorAll('.cal-cell[data-d]').forEach(c=>c.onclick=e=>calClick(c.dataset.d,e.shiftKey));
  calPaintSel();
}
function calPaintSel(){const a=$('#p-from').value,b=$('#p-to').value;
  $$('#cal-grid .cal-cell[data-d]').forEach(c=>{const x=c.dataset.d;c.classList.toggle('sel',!!a&&!!b&&x>=a&&x<=b);c.classList.toggle('edge',x===a||x===b);
    c.classList.toggle('armed',x===CAL.pending)})}
function calClick(iso,shift){
  const anchor=CAL.pending||(shift?$('#p-from').value:null);
  if(anchor&&anchor!==iso){const [a,b]=anchor<iso?[anchor,iso]:[iso,anchor];
    $('#p-from').value=a;$('#p-to').value=b;CAL.pending=null;calPaintSel();runPeriod();return}
  $('#p-from').value=iso;$('#p-to').value=iso;CAL.pending=iso;calPaintSel();showFiles(iso,iso);
}
async function showFiles(a,b){
  const out=$('#period-out');out.innerHTML='<div class="empty">파일 목록을 불러오는 중…</div>';
  try{const r=await api('/api/day?'+new URLSearchParams({from:a,to:b,exp:$('#cal-exp').value}).toString());
    const lbl=a===b?`${a} (${WD[(new Date(a+'T00:00:00').getDay()+6)%7]})`:`${a} ~ ${b}`;
    const hint=a===b?'<div class="cal-hint">다른 날짜를 한 번 더 누르면 그 날짜까지 기간이 선택되고 내용 정리가 나옵니다.</div>':'';
    out.innerHTML=r.items.length?`${hint}${renderCitationCards(r.items,'',`📄 ${esc(lbl)}의 파일 ${r.items.length}개 · 클릭하면 오른쪽에 열림`,200)}
      <button type="button" class="btn sm" id="p-run2" style="margin-top:8px">이 ${a===b?'날':'기간'} 내용 정리 →</button>`
      :`${hint}<div class="empty">${esc(lbl)}에 날짜가 붙은 파일이 없습니다.</div>`;
    bindCitationClicks(out);const b2=$('#p-run2');if(b2)b2.onclick=runPeriod;
  }catch(e){out.innerHTML=`<div class="pv-note">${esc(e.message)}</div>`}
}
$$('[data-range]').forEach(b=>b.onclick=()=>{
  const td=(STATE.bounds&&STATE.bounds.today)||shiftDays(new Date().toISOString().slice(0,10),0), k=b.dataset.range;
  if(k==='all'){$('#p-from').value=STATE.bounds.min||td;$('#p-to').value=STATE.bounds.max||td}
  else if(k==='14d'){$('#p-from').value=shiftDays(td,-13);$('#p-to').value=td}
  else if(k==='month'){const ym=CAL.ym||td.slice(0,7);$('#p-from').value=ym+'-01';$('#p-to').value=monthEnd(ym)}
  else if(k==='week'){const wd=(new Date(td+'T00:00:00').getDay()+6)%7, m=shiftDays(td,-wd);$('#p-from').value=m;$('#p-to').value=shiftDays(m,6)}
  CAL.pending=null;const ym=$('#p-from').value.slice(0,7);if(ym!==CAL.ym)calRender(ym);else calPaintSel();runPeriod();
});
$('#cal-prev').onclick=()=>calRender(shiftMonth(CAL.ym,-1));
$('#cal-next').onclick=()=>calRender(shiftMonth(CAL.ym,1));
$('#cal-title').onclick=()=>{$('#p-from').value=CAL.ym+'-01';$('#p-to').value=monthEnd(CAL.ym);CAL.pending=null;calPaintSel();runPeriod()};
$('#cal-exp').onchange=()=>calRender();
$('#p-files').onclick=()=>{if($('#p-from').value&&$('#p-to').value)showFiles($('#p-from').value,$('#p-to').value)};
['#p-from','#p-to'].forEach(sel=>$(sel).onchange=()=>{CAL.pending=null;const ym=$('#p-from').value.slice(0,7);if(ym&&ym!==CAL.ym)calRender(ym);else calPaintSel()});
async function runPeriod(){
  const out=$('#period-out');
  if(!$('#p-from').value||!$('#p-to').value){out.innerHTML='<div class="pv-note">시작일과 종료일을 고르세요.</div>';return}
  out.innerHTML='<div class="empty">기간 안의 문서·프로젝트·일정 내용을 정리하고 있습니다…</div>';
  const qs=new URLSearchParams({from:$('#p-from').value,to:$('#p-to').value,exp:$('#cal-exp').value,q:$('#p-q').value});
  try{
    const r=await api('/api/period?'+qs.toString());
    out.innerHTML=`<div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;gap:8px;flex-wrap:wrap">
        <span style="font-size:12px;color:var(--muted)">${esc(r.start)} ~ ${esc(r.end)} · 문서 ${r.doc_count}건 · 프로젝트 ${r.exp_count}건 · 일정 ${r.task_count}건 · ${r.elapsed_ms} ms</span>
        <div style="display:flex;gap:6px">
          <button type="button" class="btn sm" id="p-copy">복사</button>
          <button type="button" class="btn sm" id="p-print">인쇄 / PDF</button>
        </div>
      </div>
      <div class="agent-body doc">${r.html}</div>
      ${renderCitationCards(r.citations,$('#p-q').value)}`;
    $('#p-copy').onclick=async()=>{await navigator.clipboard.writeText(r.plain);$('#p-copy').textContent='복사됨 ✓'};
    $('#p-print').onclick=()=>{const w=window.open('');w.document.write('<meta charset=utf-8><title>'+esc(r.title)+'</title><body style="font-family:Malgun Gothic,sans-serif;max-width:820px;margin:2em auto;line-height:1.65">'+r.html);w.document.close();w.print()};
    bindCitationClicks(out);
    out.scrollIntoView({block:'start',behavior:'smooth'});
  }catch(err){out.innerHTML=`<div class="pv-note">${esc(err.message)}</div>`}
}
$('#period-form').onsubmit=e=>{e.preventDefault();CAL.pending=null;calPaintSel();runPeriod()};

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
/* 업로드: 파일을 디스크에서 바로 스트리밍(XHR) → 바이트 단위 진행률. 3개까지 동시에 전송해 파일 사이 대기 시간을 겹친다.
   지원하지 않는 형식·임시 잠금 파일·너무 큰 파일은 보내기 전에 걸러 낸다(폴더째 넣을 때 불필요한 전송 제거). */
const UP_EXT=['.xlsx','.xlsm','.pptx','.pdf'], UP_MAX=300*1024*1024, UP_PAR=3;
const UP_WHY={'.xls':'구형 엑셀(.xls) — .xlsx로 저장하면 추가 가능','.ppt':'구형 PPT(.ppt) — .pptx로 저장하면 추가 가능','.docx':'Word — 아직 미지원','.hwp':'한글(.hwp) — 미지원','.csv':'CSV — 아직 미지원'};
const fmtMB=b=>(b/1048576).toFixed(b<10485760?1:0)+' MB';
function xhrUpload(body,rel,mtime,exp,onProg){return new Promise((res,rej)=>{const x=new XMLHttpRequest();x.open('POST','/api/upload');
  x.setRequestHeader('X-Labtrace','1');x.setRequestHeader('Content-Type','application/octet-stream');
  x.setRequestHeader('X-Filename',encodeURIComponent(rel));x.setRequestHeader('X-Mtime',String(mtime));x.setRequestHeader('X-Exp',exp);
  x.upload.onprogress=e=>{if(e.lengthComputable)onProg(e.loaded,false)};x.upload.onload=()=>onProg(null,true);
  x.onload=()=>{let j=null;try{j=JSON.parse(x.responseText)}catch(e){}j?res(j):rej(new Error(x.responseText||('HTTP '+x.status)))};
  x.onerror=()=>rej(Object.assign(new Error('전송 중 연결이 끊겼습니다'),{net:true}));x.send(body)})}
function upPaint(U){if(U._raf||U.closed)return;U._raf=requestAnimationFrame(()=>{U._raf=0;if(U.closed)return;
  const done=U.jobs.filter(j=>j.state==='done').length, sent=U.jobs.reduce((a,j)=>a+(j.state==='done'?j.size:Math.min(j.loaded,j.size)*0.95),0);
  const pct=U.total?Math.min(100,Math.floor(sent/U.total*100)):100, el=(performance.now()-U.t0)/1000, raw=U.jobs.reduce((a,j)=>a+Math.min(j.loaded,j.size),0);
  const speed=el>0.5?raw/el:0, eta=speed>0&&raw<U.total?Math.ceil((U.total-raw)/speed):0;
  const act=U.jobs.filter(j=>j.state==='send'||j.state==='index').map(j=>`<div class="ln"><span class="st sk">${j.state==='send'?Math.floor(j.loaded/Math.max(j.size,1)*100)+'% 전송':'색인 중'}</span><span>${esc(j.rel)} (${fmtMB(j.size)})</span></div>`).join('');
  const t=$('#toast');t.classList.add('on');clearTimeout(t._h);
  t.innerHTML=`<div class="up-head"><b>자료 추가 중 ${pct}%</b><span>${done}/${U.jobs.length}개 파일 · ${fmtMB(Math.min(raw,U.total))} / ${fmtMB(U.total)}${speed?` · ${fmtMB(speed)}/s`:''}${eta?` · 약 ${eta}초 남음`:''}</span></div>
    <div class="bar" role="progressbar" aria-valuenow="${pct}" aria-valuemin="0" aria-valuemax="100"><i style="width:${pct}%"></i></div>
    ${act}${U.log.slice(-8).map(([s,m,c])=>`<div class="ln"><span class="st ${c}">${esc(s)}</span><span>${esc(m)}</span></div>`).join('')}`})}
async function upload(pairs){const exp=$('#sel-exp').value;if(!pairs.length)return;
  const U={jobs:[],log:[],total:0,t0:performance.now(),_raf:0};let ok=0;const skipped=[];
  for(const [f,rel] of pairs){const nm=rel.split('/').pop(),ext=(nm.match(/\.[^.]+$/)||[''])[0].toLowerCase();
    if(nm.startsWith('~$')||nm.startsWith('.')){skipped.push(['건너뜀',rel+' — 임시·숨김 파일','sk']);continue}
    if(!UP_EXT.includes(ext)){skipped.push(['미지원',rel+' — '+(UP_WHY[ext]||'엑셀(.xlsx)·PPT(.pptx)·PDF만 추가할 수 있습니다'),'no']);continue}
    if(f.size>UP_MAX){skipped.push(['미지원',rel+' — 파일이 너무 큽니다(최대 300 MB)','no']);continue}
    U.jobs.push({f,rel,size:f.size,loaded:0,state:'wait'});U.total+=f.size}
  U.log.push(...skipped);
  let next=0;
  async function worker(){while(next<U.jobs.length){const j=U.jobs[next++];j.state='send';upPaint(U);
    const mt=Math.floor((j.f.lastModified||Date.now())/1000), prog=(n,fin)=>{if(fin){j.loaded=j.size;j.state='index'}else j.loaded=n;upPaint(U)};
    try{let r;
      try{r=await xhrUpload(j.f,j.rel,mt,exp,prog)}
      catch(e){if(!e.net)throw e;j.loaded=0;   /* 파일 스트리밍이 실패하면(클라우드 전용 파일 등) 한 번 메모리로 읽어 다시 보낸다 */
        let buf;try{buf=await j.f.arrayBuffer()}catch(e2){throw new Error('파일을 읽을 수 없습니다(OneDrive 등 클라우드 전용 파일이면 먼저 내려받아 주세요)')}
        r=await xhrUpload(buf,j.rel,mt,exp,prog)}
      const good=['추가됨','이름 바꿔 추가됨','이미 있음'].includes(r.status);if(good)ok++;
      U.log.push([r.status||'실패',(r.file||j.rel)+(r.message?' — '+r.message:r.error?' — '+r.error:''),good?'ok':r.status==='건너뜀'?'sk':'no'])}
    catch(e){U.log.push(['실패',j.rel+' — '+(e.message||e),'no'])}
    j.state='done';upPaint(U)}}
  if(U.jobs.length){upPaint(U);await Promise.all(Array.from({length:Math.min(UP_PAR,U.jobs.length)},worker))}
  U.closed=true;if(U._raf)cancelAnimationFrame(U._raf);   /* 남은 진행률 그리기가 완료 메시지를 덮어쓰지 않게 */
  const el=((performance.now()-U.t0)/1000).toFixed(1);
  toast([['완료',`${U.jobs.length+skipped.length}개 중 ${ok}개 색인 완료 · ${fmtMB(U.total)} · ${el}초`,'ok'],...U.log.slice(-14)]);
  await loadState();
  if(ok>0){if(VIEW==='calendar')calRender();else{switchView('library');await recent()}}}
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
