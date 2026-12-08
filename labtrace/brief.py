"""즉시 정리: "그 실험 정리해 줘", "이번 주 일정 정리해 줘" 요청에 바로 붙여 넣을 수 있는 요약.

- 실험 정리(experiment_brief): 질문 · 현재 상태(승인본/초안) · 핵심 수치(라벨 포함) · 초안에서 바뀌는 점 ·
  일정(계획 대비 실제, 기한 경과, 다가오는 마감) · 결정 필요 · 파일 위치.
- 일정 정리(schedule_brief): 기간 안의 작업을 실험별로, 기한 경과·회의·열린 알림과 함께.
수치는 결과 객체에서만 가져온다. 최신 승인본이 기준이고, 초안 수치는 '초안·미승인'으로 표시한다.
출력은 메신저·메일에 붙여 넣기 쉬운 텍스트(마크다운)이며 briefs/ 에 .md/.html로도 저장한다.
"""
from __future__ import annotations

import time
from datetime import date, timedelta
from html import escape

from .experiments import get as get_exp, list_experiments
from .schedule import display_status, list_tasks, open_notifications, overdue
from .util import fmt_num, today
from .versions import context, get_design, latest

UPCOMING_DAYS = 7
KEY_KO = {"mean": "평균", "n_meas": "측정 수", "n_batches": "독립 배치 수", "between_sd": "배치 간 SD",
          "batch_means": "배치 평균", "unit": "단위"}


def _ko_key(k):
    g, _, f = k.rpartition(".")
    return f"{g} {KEY_KO.get(f, f)}" if g else k


def _ko_val(v):
    if v is None:
        return "추정 불가"
    if isinstance(v, float):
        return fmt_num(v)
    if isinstance(v, dict):
        return ", ".join(f"{k} {_ko_val(x)}" for k, x in v.items())
    if isinstance(v, list):
        return ", ".join(map(str, v))
    return str(v)


def _task_line(t, on):
    return (f"{t['id']} {t['name']} — 예정 {t['planned_start'] or '?'}~{t['planned_end'] or '?'} · "
            f"실제 {t['actual_start'] or '—'}~{t['actual_end'] or '—'} · {display_status(t, on)}"
            + (f" · 담당 {t['assignee']}" if t.get("assignee") else ""))


def experiment_brief(home, exp: str, on: date | None = None) -> dict:
    t0 = time.perf_counter()
    on = on or today()
    e = get_exp(home, exp)
    d = get_design(home, exp)
    lv = latest(home, exp)
    ap, dr = lv["approved"], lv["draft"]
    L = [f"## {e['title']} ({exp}) 정리 — 기준일 {on.isoformat()}", ""]
    L.append(f"**질문**: {d.get('question', '[설계 카드 없음]')}")
    unit = (d.get("response") or {}).get("unit", "")
    # 현재 상태
    L += ["", "**현재 상태**"]
    if ap:
        L.append(f"- 최신 승인본: {ap['id']} (승인 {ap['approved_by']}, {ap['approved_at'][:10]})")
    else:
        L.append("- 승인본 없음")
    im = None
    if dr:
        line = f"- 초안(검토 전): {dr['id']} — {dr['change_reason']}"
        if ap and dr["parent_id"]:
            from .impact import compute
            im = compute(home, dr["parent_id"], dr["id"])
            n_flag = sum(1 for x in im["elements"] if x["status"] != "영향 없음")
            line += f" · 재검토 필요 요소 {n_flag}개 (슬라이드 " + \
                    ", ".join(k.split('.')[0] for k, v in im["deck"].items() if v != "영향 없음") + ")"
        L.append(line)
    # 핵심 결과
    base = ap or dr
    if base:
        ctx = context(home, base["id"])
        r = ctx["result"]
        tag = "" if base["status"] == "approved" else " ⚠초안·미승인 수치"
        L += ["", f"**핵심 결과** ({base['id']} 기준{tag})"]
        if r["complete"]:
            for g, gv in r["groups"].items():
                sd = (f"배치 간 SD {fmt_num(gv['between_sd'])} {unit}" if gv["between_sd"] is not None
                      else "배치 간 변동 추정 불가(독립 배치 1개)")
                L.append(f"- [직접 관찰] {g}: 평균 {fmt_num(gv['mean'])} {unit} · 독립 배치 {gv['n_batches']}개 · 측정 {gv['n_meas']}회 · {sd}")
            for el in ctx["elements"]:
                if el["id"].startswith("interp.") or el["id"] == "compare.observed":
                    L.append(f"- [{el['label']}] {el['text']}")
        else:
            L.append(f"- [미확인] 결과 미확정: 보류 행 {r['blocking_count']}개 — " +
                     "; ".join(f"{h['row_ref']}({', '.join(h['issues'])})" for h in r["held_out"]))
    else:
        L += ["", "**핵심 결과**", "- [미확인] 데이터 버전 없음(원본 미반입)"]
    if im:
        ck = im["changed_keys"]
        changed = [f"{_ko_key(k)}: {_ko_val(v['from'])} → {_ko_val(v['to'])}" for k, v in ck.items()
                   if v["value_changed"] and "." in k and not k.startswith(("data.", "design.")) and k != "schedule"]
        same = [_ko_key(k) for k, v in ck.items() if not v["value_changed"] and k.endswith((".mean", ".n_meas"))]
        if changed or same:
            L += ["", f"**초안 {dr['id']}에서 바뀌는 점** (사유: {dr['change_reason']})"]
            L += [f"- {c}" for c in changed]
            if same:
                L.append(f"- 값은 같지만 근거(배치 구성 등)가 바뀐 항목: {', '.join(same)}")
    # 일정
    tasks = list_tasks(home, exp)
    L += ["", "**일정 (계획 대비 실제)**"]
    L += [f"- {_task_line(t, on)}" for t in tasks] or ["- 진행표 없음"]
    devs = [f"{t['id']}: {t['deviation']}" for t in tasks if t.get("deviation")]
    if devs:
        L.append("- 일탈: " + "; ".join(devs))
    od = [t for t in tasks if overdue(t, on)]
    up = [t for t in tasks if t["status"] != "완료" and t["planned_end"]
          and 0 <= (date.fromisoformat(t["planned_end"]) - on).days <= UPCOMING_DAYS]
    if od:
        L.append("- ⚠기한 경과(완료 아님): " + ", ".join(f"{t['id']} {t['name']}(예정 {t['planned_end']})" for t in od))
    if up:
        L.append(f"- 다가오는 마감({UPCOMING_DAYS}일 이내): " + ", ".join(f"{t['id']} {t['name']} {t['planned_end']}" for t in up))
    # 결정 필요
    L += ["", "**결정 필요**"]
    src = dr or ap
    if src:
        dec = next((x for x in context(home, src["id"])["elements"] if x["id"] == "decision.next"), None)
        if dec:
            tag = f" (초안 {src['id']} 기준·미승인)" if src["status"] == "draft" else ""
            L.append(f"- {dec['text'].removeprefix('결정 요청: ')}{tag}")
    if im:
        L.append(f"- 초안 {dr['id']} 검토·승인 여부")
    for n in open_notifications(home, exp):
        L.append(f"- 알림: {n['message']}")
    # 파일
    L += ["", "**파일**"]
    if ap:
        L.append(f"- 승인본: published/{ap['id']}/report.html, published/{ap['id']}/deck.pptx")
    if dr:
        made = (home.path / "drafts" / dr["id"] / "report.html").exists()
        L.append(f"- 초안: drafts/{dr['id']}/report.html" + ("" if made else " (아직 생성 안 됨 → render)"))
    from .folder_index import list_sources
    rel = [(src["path"], f) for src in list_sources(home) if src["experiment_id"] == exp for f in src["files"]]
    if rel:
        L.append("- 관련 폴더 자료(최근 순):")
        for root, f in sorted(rel, key=lambda x: x[1]["date_hint"] or "", reverse=True)[:8]:
            L.append(f"  - {f['date_hint']} [{f['kind']}] {f['relpath']} · {f['status']}")
    L += ["", "_labtrace 자동 정리 · 수치는 결과 객체에서 가져옴 · 해석 문장은 연구자 입력 · 합성 데이터일 수 있음_"]
    return {"kind": "experiment", "exp": exp, "on": on.isoformat(), "markdown": "\n".join(L),
            "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1)}


def schedule_brief(home, start: date, end: date, on: date | None = None, allow: set | None = None) -> dict:
    t0 = time.perf_counter()
    on = on or today()
    L = [f"## 일정 정리 {start.isoformat()} ~ {end.isoformat()} (기준일 {on.isoformat()})", ""]
    any_ = False
    for e in list_experiments(home):
        if allow is not None and e["id"] not in allow:
            continue
        rows = []
        for t in list_tasks(home, e["id"]):
            ds = [date.fromisoformat(x) for x in (t["planned_start"], t["planned_end"], t["actual_start"], t["actual_end"]) if x]
            in_range = any(start <= x <= end for x in ds) or (
                t["planned_start"] and t["planned_end"] and date.fromisoformat(t["planned_start"]) <= end
                and date.fromisoformat(t["planned_end"]) >= start)
            if in_range or overdue(t, on):
                mark = "📅회의 " if t["kind"] == "meeting" else ""
                rows.append(f"- {mark}{_task_line(t, on)}" + (f" · 일탈: {t['deviation']}" if t.get("deviation") else ""))
        notes = [f"- 알림: {n['message']}" for n in open_notifications(home, e["id"])]
        if rows or notes:
            any_ = True
            L += [f"**{e['title']} ({e['id']})**"] + rows + notes + [""]
    if not any_:
        L.append("기간 안에 해당하는 작업이 없습니다.")
    L.append("_기한 경과 작업은 기간 밖이어도 포함 · labtrace 자동 정리_")
    return {"kind": "schedule", "start": start.isoformat(), "end": end.isoformat(), "markdown": "\n".join(L),
            "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1)}


def date_bounds(home) -> dict:
    """저장소 내 문서·작업·버전의 최소/최대 날짜를 찾아 구간 정리 기본값으로 제공한다."""
    from . import folder_index
    folder_index.init(home)
    ds: list[str] = []
    r = home.one("SELECT MIN(date_hint) AS mn, MAX(date_hint) AS mx FROM ext_files WHERE status='색인됨' AND date_hint!=''")
    if r and r["mn"]:
        ds += [r["mn"], r["mx"]]
    for row in home.q("SELECT planned_start, planned_end, actual_start, actual_end FROM tasks"):
        for k in ("planned_start", "planned_end", "actual_start", "actual_end"):
            if row[k]:
                ds.append(row[k][:10])
    for row in home.q("SELECT created_at, approved_at FROM versions"):
        for k in ("created_at", "approved_at"):
            if row[k]:
                ds.append(row[k][:10])
    valid = sorted(d for d in ds if len(d) == 10 and d[4] == "-")
    td = today().isoformat()
    return {"min": valid[0] if valid else td, "max": valid[-1] if valid else td, "today": td}


def _match_terms(text: str, terms: list[str], is_pdf: bool = False) -> bool:
    if not terms:
        return True
    hay = text.lower()
    if is_pdf:
        import re as _re
        hay += " " + _re.sub(r"\s+", "", hay)
    return all(t in hay for t in terms)


def period_content_brief(home, start: date, end: date, query: str | None = None, exp: str | None = None,
                         allow: set | None = None, include_unlinked: bool = True, on: date | None = None) -> dict:
    """지정 구간(start ~ end) 동안의 문서(PDF·PPT·엑셀) 본문 핵심 내용, 실험 분석·정정 수치, 작업·일탈을 종합 정리한다."""
    import re as _re
    import urllib.parse as _up
    from pathlib import Path as _Path
    from . import folder_index
    from .versions import list_versions

    t0 = time.perf_counter()
    on = on or today()
    if start > end:
        start, end = end, start
    s_iso, e_iso = start.isoformat(), end.isoformat()
    terms = [w.lower() for w in (query or "").split() if w.strip()]
    folder_index.init(home)

    titles = {e["id"]: e["title"] for e in list_experiments(home)}
    citations: list[dict] = []

    def ok_exp(eid):
        if exp and eid != exp:
            return False
        if allow is None:
            return True
        if eid in (None, "", "—", "폴더"):
            return include_unlinked
        return eid in allow

    filt_label = []
    if exp:
        filt_label.append(f"대상: {titles.get(exp, exp)}({exp})")
    if query:
        filt_label.append(f"키워드: '{query.strip()}'")
    sub_hdr = f" ({' · '.join(filt_label)})" if filt_label else ""

    L = [f"## 구간 내용 종합 정리: {s_iso} ~ {e_iso}{sub_hdr}", ""]

    # 1) 구간 내 색인 문서(엑셀·PPT·PDF) 내용 요약
    f_rows = home.q(
        "SELECT f.*, s.experiment_id FROM ext_files f JOIN sources s ON s.id=f.source_id "
        "WHERE f.status='색인됨' AND f.date_hint>=? AND f.date_hint<=? ORDER BY f.date_hint DESC, f.id DESC",
        (s_iso, e_iso),
    )
    doc_lines: list[str] = []
    doc_count = 0
    for f in f_rows:
        f_exp = f["experiment_id"]
        if not ok_exp(f_exp):
            continue
        chunks = home.q("SELECT ord, loc, text FROM ext_chunks WHERE file_id=? ORDER BY ord", (f["id"],))
        matched_chunks = [c for c in chunks if _match_terms(f"{f['relpath']} {c['loc']} {c['text']}", terms, f["kind"] == "PDF")]
        if not matched_chunks:
            continue
        doc_count += 1
        fname = _Path(f["relpath"]).name
        badge = {"엑셀": "XLSX", "PPT": "PPTX", "PDF": "PDF"}.get(f["kind"], f["kind"])
        exp_tag = f" · {titles.get(f_exp, f_exp)}" if f_exp else ""
        doc_lines.append(f"### [{f['kind']}] {fname} ({f['date_hint']}{exp_tag})")
        # 핵심 조각 최대 4개 요약
        shown_chunks = matched_chunks[:4]
        for c in shown_chunks:
            raw_txt = _re.sub(r"\s+", " ", c["text"]).strip()
            short = raw_txt[:150] + ("…" if len(raw_txt) > 150 else "")
            doc_lines.append(f"- **{c['loc']}**: {short}")
        if len(matched_chunks) > len(shown_chunks):
            doc_lines.append(f"- _(외 {len(matched_chunks) - len(shown_chunks)}개 위치 생략)_")
        doc_lines.append("")
        first_loc = shown_chunks[0]["loc"] if shown_chunks else ""
        pv = _up.urlencode({k: v for k, v in {"t": "file", "id": f["id"], "loc": first_loc, "q": query or ""}.items() if v != ""})
        citations.append({
            "badge": badge,
            "group": {"XLSX": "엑셀", "PPTX": "PPT", "PDF": "PDF"}.get(badge, "기타"),
            "title": fname,
            "date": f["date_hint"] or "",
            "loc": f"{first_loc} (총 {len(matched_chunks)}곳)" if len(matched_chunks) > 1 else first_loc,
            "exp": titles.get(f_exp, f_exp or ""),
            "text": _re.sub(r"\s+", " ", shown_chunks[0]["text"]).strip()[:160] if shown_chunks else "",
            "role": "색인 문서",
            "label": "",
            "confidence": "",
            "pv": pv,
        })

    # 2) 구간 내 실험 데이터·버전·핵심 수치 요약
    exp_lines: list[str] = []
    exp_count = 0
    for e in list_experiments(home):
        eid = e["id"]
        if not ok_exp(eid):
            continue
        d = get_design(home, eid)
        p_per = d.get("planned_period") or {}
        p_start, p_end = p_per.get("start"), p_per.get("end")
        batches_in = [b for b in (d.get("planned_batches") or []) if b.get("production_date") and s_iso <= b["production_date"] <= e_iso]
        vs = list_versions(home, eid)
        vs_in = [
            v for v in vs
            if (v.get("created_at") and s_iso <= v["created_at"][:10] <= e_iso)
            or (v.get("approved_at") and s_iso <= v["approved_at"][:10] <= e_iso)
        ]
        period_overlap = bool(p_start and p_end and p_start <= e_iso and p_end >= s_iso)
        if not (batches_in or vs_in or period_overlap):
            continue
        lv = latest(home, eid)
        ap, dr = lv["approved"], lv["draft"]
        base = ap or dr
        summary_blob = f"{e['title']} {eid} {d.get('question', '')}"
        metric_bullets: list[str] = []
        unit = (d.get("response") or {}).get("unit", "")
        if base:
            try:
                ctx = context(home, base["id"])
                r = ctx["result"]
                tag = "승인본" if base["status"] == "approved" else "⚠초안·미승인"
                if r["complete"]:
                    for g, gv in r["groups"].items():
                        sd = (f"배치 간 SD {fmt_num(gv['between_sd'])} {unit}" if gv["between_sd"] is not None
                              else "배치 간 변동 추정 불가(독립 배치 1개)")
                        line = f"[직접 관찰] {g}: 평균 {fmt_num(gv['mean'])} {unit} (독립 배치 {gv['n_batches']}개, 측정 {gv['n_meas']}회, {sd})"
                        metric_bullets.append(f"- {line} — _{base['id']} {tag}_")
                        summary_blob += " " + line
            except Exception:
                pass
        if dr and ap and dr.get("parent_id"):
            from .impact import compute
            im = compute(home, dr["parent_id"], dr["id"])
            n_flag = sum(1 for x in im["elements"] if x["status"] != "영향 없음")
            corr_line = f"정정 초안 {dr['id']} ({dr['change_reason']}) → 재검토 필요 요소 {n_flag}개"
            metric_bullets.append(f"- [정정 초안] {corr_line}")
            summary_blob += " " + corr_line
        if terms and not _match_terms(summary_blob, terms):
            continue
        exp_count += 1
        exp_lines.append(f"### {e['title']} ({eid})")
        if d.get("question"):
            exp_lines.append(f"- **연구 질문**: {d['question']}")
        if batches_in:
            exp_lines.append("- **구간 내 제조 배치**: " + ", ".join(f"{b['batch_id']}({b['production_date']})" for b in batches_in))
        exp_lines.extend(metric_bullets)
        exp_lines.append("")
        if base:
            pv = _up.urlencode({"t": "report", "v": base["id"], "q": query or ""})
            citations.append({
                "badge": "보고서",
                "group": "보고서·슬라이드",
                "title": f"{e['title']} — 보고서 {base['id']}",
                "date": (base.get("approved_at") or base.get("created_at") or "")[:10],
                "loc": f"버전 {base['id']}",
                "exp": e["title"],
                "text": d.get("question", ""),
                "role": "최신 승인본" if base["status"] == "approved" else "초안(검토 전)",
                "label": "",
                "confidence": "",
                "pv": pv,
            })

    # 3) 구간 내 수행 작업 · 일탈(특이사항) · 예정 일정
    task_lines: list[str] = []
    task_count = 0
    for e in list_experiments(home):
        eid = e["id"]
        if not ok_exp(eid):
            continue
        rows = []
        for t in list_tasks(home, eid):
            ds = [date.fromisoformat(x) for x in (t["planned_start"], t["planned_end"], t["actual_start"], t["actual_end"]) if x]
            in_range = any(start <= x <= end for x in ds) or (
                t["planned_start"] and t["planned_end"] and date.fromisoformat(t["planned_start"]) <= end
                and date.fromisoformat(t["planned_end"]) >= start)
            if not (in_range or (end >= on and overdue(t, on))):
                continue
            t_txt = f"{t['name']} {t.get('deviation', '')} {t.get('assignee', '')}"
            if terms and not _match_terms(t_txt, terms):
                continue
            task_count += 1
            mark = "📅회의 " if t["kind"] == "meeting" else ""
            dev = f" · **특이사항: {t['deviation']}**" if t.get("deviation") else ""
            rows.append(f"- {mark}{_task_line(t, on)}{dev}")
        if rows:
            task_lines.append(f"### {e['title']} ({eid})")
            task_lines.extend(rows)
            task_lines.append("")

    L.append(f"**요약 지표**: 문서 {doc_count}건 · 관련 실험 {exp_count}건 · 작업/일정 {task_count}건")
    L.append("")
    if doc_lines:
        L += ["## 1. 구간 내 문서 · 기록 핵심 내용", ""] + doc_lines
    if exp_lines:
        L += ["## 2. 실험 수치 · 버전 · 정정 내역", ""] + exp_lines
    if task_lines:
        L += ["## 3. 수행 작업 · 특이사항 · 일정", ""] + task_lines
    if not (doc_lines or exp_lines or task_lines):
        L.append("지정한 기간·조건에 해당하는 문서나 실험 기록이 없습니다. 기간을 넓히거나 우측 상단 **[＋ 자료 추가]**로 자료를 등록해 보세요.")
        L.append("")
    L.append("_labtrace 에이전트 구간 종합 정리 · 모든 수치와 인용은 등록된 원본에서 결정적으로 추출됨_")

    return {
        "kind": "period_content",
        "start": s_iso,
        "end": e_iso,
        "query": query or "",
        "exp": exp or "",
        "doc_count": doc_count,
        "exp_count": exp_count,
        "task_count": task_count,
        "citations": citations,
        "markdown": "\n".join(L),
        "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1),
    }


def week_range(on: date, which: str = "this") -> tuple[date, date]:
    monday = on - timedelta(days=on.weekday())
    if which == "next":
        monday += timedelta(days=7)
    elif which == "last":
        monday -= timedelta(days=7)
    return monday, monday + timedelta(days=6)


def md_to_html(md: str, title: str) -> str:
    out = []
    for line in md.splitlines():
        s = escape(line)
        while "**" in s:
            s = s.replace("**", "<b>", 1).replace("**", "</b>", 1)
        if line.startswith("### "):
            out.append(f"<h3>{s[4:]}</h3>")
        elif line.startswith("## "):
            out.append(f"<h2>{s[3:]}</h2>")
        elif line.startswith("- "):
            out.append(f"<li>{s[2:]}</li>")
        elif line.startswith("_") and line.endswith("_"):
            out.append(f"<p style='color:#6b7280;font-size:.85em'>{s.strip('_')}</p>")
        elif line.strip():
            out.append(f"<p>{s}</p>")
    return (f"<!DOCTYPE html><html lang='ko'><head><meta charset='utf-8'><title>{escape(title)}</title>"
            "<style>body{font-family:'Malgun Gothic',sans-serif;max-width:820px;margin:2em auto;line-height:1.6}"
            "li{margin:.2em 0}</style></head><body>" + "\n".join(out) + "</body></html>\n")


def save(home, brief: dict) -> dict:
    name = (f"{brief['on']}_{brief['exp']}" if brief["kind"] == "experiment"
            else f"period_{brief['start']}_{brief['end']}" if brief["kind"] == "period_content"
            else f"schedule_{brief['start']}_{brief['end']}")
    md = home.path / "briefs" / f"{name}.md"
    md.write_text(brief["markdown"] + "\n", "utf-8")
    html = md.with_suffix(".html")
    html.write_text(md_to_html(brief["markdown"], name), "utf-8")
    return {"md": str(md), "html": str(html)}
