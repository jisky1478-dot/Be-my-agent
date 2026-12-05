"""수정 영향 지도.

경로: 원본 버전 → 측정행(row_ref) → 정제 규칙/분석 버전 → 결과 키(값+근거) → 문서 요소 → 보고서 절·슬라이드.
- 결과 키는 '값'이 바뀌거나 '근거'(쓰인 행·배치·값·단위·포함 상태·제외 사유)가 바뀌면 변경으로 본다.
  → 평균이 같아도 표본수·배치 구성·단위·제외 사유가 바뀌면 관련 문장은 재검토 대상.
- 요소의 의존 키 중 하나라도 바뀌면 '재검토 필요', 아니면 '영향 없음'.
- 이 지도는 이 도구가 생성한 문서만 추적한다. 외부에서 편집한 PPT는 추적하지 않는다.
"""
from __future__ import annotations

from html import escape

from .claims import SECTIONS, SLIDE_TITLES
from .util import cjson, fmt_num
from .versions import context

FIELD_KO = {"batch_id": "배치", "value": "값", "unit": "단위", "status": "상태", "formulation": "배합", "exclusion": "제외 사유"}
STATUS_KO = {"included": "포함", "held_out": "보류", "excluded": "제외"}


def _show(v):
    if isinstance(v, float):
        return fmt_num(v)
    if v is None:
        return "없음(추정 불가/미정)"
    if isinstance(v, (dict, list)):
        s = cjson(v)
        return s if len(s) <= 80 else s[:77] + "…"
    return str(v)


def _row_sig(r):
    return {"formulation": r["formulation"], "batch_id": r["batch_id"], "value": r["value_num"], "unit": r["unit"],
            "status": STATUS_KO[r["status"]], "exclusion": (r.get("exclusion") or {}).get("reason")}


def row_changes(base_rows, new_rows):
    b = {r["row_ref"]: r for r in base_rows}
    n = {r["row_ref"]: r for r in new_rows}
    out = []
    for ref in sorted(set(b) | set(n), key=str):
        if ref not in b or ref not in n:
            out.append({"row_ref": ref, "change": "행 추가" if ref in n else "행 삭제", "fields": []})
            continue
        sb, sn = _row_sig(b[ref]), _row_sig(n[ref])
        fields = [{"field": k, "from": sb[k], "to": sn[k]} for k in sb if sb[k] != sn[k]]
        if fields:
            why = [c for c in n[ref]["changes"] if c not in b[ref]["changes"]] or n[ref]["changes"]
            out.append({"row_ref": ref, "change": "변경", "fields": fields,
                        "reason": "; ".join(f"{c['reason']} (정정자: {c['by']})" for c in why) or
                                  ((n[ref].get("exclusion") or {}).get("reason") or "")})
    return out


def _basis_diff(bb, nb):
    bm = {x[0]: x for x in bb or []}
    nm = {x[0]: x for x in nb or []}
    names = ["row", "배치", "값", "단위", "상태", "제외 사유"]
    out = []
    for ref in sorted(set(bm) | set(nm), key=str):
        a, c = bm.get(ref), nm.get(ref)
        if a == c:
            continue
        if a is None or c is None:
            out.append(f"{ref} {'추가' if c else '삭제'}")
            continue
        out.append(f"{ref} " + ", ".join(f"{names[i]} {_show(a[i])}→{_show(c[i])}" for i in range(1, 6) if a[i] != c[i]))
    return out


def changed_keys(fb, fn):
    out = {}
    for k in sorted(set(fb["values"]) | set(fn["values"])):
        a, b = fb["values"].get(k), fn["values"].get(k)
        ba, bb = fb["basis"].get(k), fn["basis"].get(k)
        vc, bc = a != b, ba != bb
        if vc or bc:
            reason = (f"{k}: {_show(a)} → {_show(b)}" if vc else f"{k}: 값 동일({_show(a)})")
            if bc:
                reason += " · 근거 변경: " + "; ".join(_basis_diff(ba, bb))
            out[k] = {"value_changed": vc, "basis_changed": bc, "from": a, "to": b, "reason": reason}
    return out


def compute(home, base_vid, new_vid) -> dict:
    return compute_ctx(context(home, base_vid), context(home, new_vid))


def whatif(home, base_vid, corrections=(), exclusions=()) -> dict:
    """저장하지 않고 '이렇게 고치면 어디가 바뀌나'를 미리 본다. DB·파일 변경 없음."""
    from .versions import get_version, hypothetical_rules
    rules = hypothetical_rules(get_version(home, base_vid)["rules"], corrections, exclusions)
    return compute_ctx(context(home, base_vid), context(home, base_vid, rules=rules))


def compute_ctx(cb, cn) -> dict:
    base_vid, new_vid = cb["version"]["id"], cn["version"]["id"]
    ck = changed_keys(cb["flat"], cn["flat"])
    eb = {e["id"]: e for e in cb["elements"]}
    en = {e["id"]: e for e in cn["elements"]}
    elements = []
    for eid in list(eb) + [i for i in en if i not in eb]:
        a, b = eb.get(eid), en.get(eid)
        ref = b or a
        if a is None or b is None:
            st, reasons = ("추가됨" if b else "삭제됨"), ["새 버전에서 요소가 " + ("생김" if b else "사라짐")]
        else:
            hit = [ck[d]["reason"] for d in sorted(set(a["deps"]) | set(b["deps"])) if d in ck]
            if a["text"] != b["text"] and not hit:
                hit = ["문장 텍스트 변경"]
            st, reasons = ("재검토 필요", hit) if hit else ("영향 없음", [])
        elements.append({"id": eid, "status": st, "reasons": reasons, "label": ref["label"],
                         "section": ref["section"], "slide": ref["slide"],
                         "text_base": a["text"] if a else None, "text_new": b["text"] if b else None})
    flagged = lambda e: e["status"] != "영향 없음"
    report_loc = {SECTIONS[s]: ("재검토 필요" if any(flagged(e) for e in elements if e["section"] == s) else "영향 없음")
                  for s in SECTIONS}
    deck_loc = {f"{n}. {SLIDE_TITLES[n]}": ("재검토 필요" if any(flagged(e) for e in elements if e["slide"] == n) else "영향 없음")
                for n in SLIDE_TITLES}
    return {"base": base_vid, "new": new_vid,
            "base_status": cb["version"]["status"], "new_status": cn["version"]["status"],
            "change_reason": cn["version"]["change_reason"], "changed_by": cn["version"]["created_by"],
            "raw": {"base": cb["provenance"]["원본 sha256"], "new": cn["provenance"]["원본 sha256"]},
            "row_changes": row_changes(cb["rows"], cn["rows"]),
            "changed_keys": ck, "elements": elements, "report": report_loc, "deck": deck_loc,
            "note": "외부에서 편집한 PPT/문서는 추적하지 않습니다. 이 도구가 생성한 산출물 기준입니다."}


def to_text(im: dict) -> str:
    L = [f"영향 지도: {im['base']}({im['base_status']}) → {im['new']}({im['new_status']})",
         f"변경 사유: {im['change_reason']} · 작성: {im['changed_by']}",
         f"원본: {'동일' if im['raw']['base'] == im['raw']['new'] else '다름'} (sha256 {im['raw']['new'][:12]}…)", "",
         "[측정행 변경]"]
    for r in im["row_changes"]:
        L.append(f"  {r['row_ref']}: " + ", ".join(f"{FIELD_KO[f['field']]} {f['from']}→{f['to']}" for f in r["fields"])
                 + (f"  — {r.get('reason')}" if r.get("reason") else ""))
    L += ["", "[결과 키 변경]"] + [f"  {v['reason']}" for v in im["changed_keys"].values()]
    L += ["", "[문서 요소]"]
    for e in im["elements"]:
        loc = f"보고서 {SECTIONS[e['section']]}" + (f" · 슬라이드 {e['slide']}" if e["slide"] else "")
        L.append(f"  {'⚠' if e['status'] != '영향 없음' else '·'} {e['status']:6} {e['id']:22} [{e['label']}] {loc}")
        for r in e["reasons"]:
            L.append(f"        ↳ {r}")
    L += ["", "[보고서 절]"] + [f"  {k}: {v}" for k, v in im["report"].items()]
    L += ["[슬라이드]"] + [f"  {k}: {v}" for k, v in im["deck"].items()]
    L += ["", im["note"]]
    return "\n".join(L)


def to_html(im: dict) -> str:
    rows = []
    ko = {"approved": "승인본", "draft": "초안·검토 전"}
    ko[im["new_status"]] = ko.get(im["new_status"], im["new_status"])
    for e in sorted(im["elements"], key=lambda e: e["status"] == "영향 없음"):
        cls = "hit" if e["status"] != "영향 없음" else "ok"
        loc = "<span style='white-space:nowrap'>보고서 " + escape(SECTIONS[e["section"]]) + "</span>" + (f"<br>슬라이드 {e['slide']}" if e["slide"] else "")
        diff = ""
        if e["text_base"] != e["text_new"]:
            diff = f"<div class='old'>{escape(e['text_base'] or '')}</div><div class='new'>{escape(e['text_new'] or '')}</div>"
        else:
            diff = escape(e["text_new"] or "")
        rows.append(f"<tr class='{cls}'><td style='white-space:nowrap'>{escape(e['status'])}</td><td><code>{escape(e['id'])}</code><br>{escape(e['label'])}</td>"
                    f"<td>{loc}</td><td>{diff}</td><td>{'<br>'.join(escape(r) for r in e['reasons'])}</td></tr>")
    rc = "".join(f"<li><code>{escape(r['row_ref'])}</code>: " +
                 ", ".join(f"{FIELD_KO[f['field']]} {escape(str(f['from']))} → {escape(str(f['to']))}" for f in r["fields"]) +
                 f" — {escape(r.get('reason') or '')}</li>" for r in im["row_changes"])
    loc = "".join(f"<li class='{'hit' if v != '영향 없음' else 'ok'}'>{escape(k)}: {escape(v)}</li>"
                  for k, v in list(im["report"].items()) + list(im["deck"].items()))
    return f"""<h2>수정 영향 지도: {escape(im['base'])} ({ko[im['base_status']]}) → {escape(im['new'])} ({ko[im['new_status']]})</h2>
<p>변경 사유: <b>{escape(im['change_reason'])}</b> · 작성: {escape(im['changed_by'])} · 원본 {'동일' if im['raw']['base']==im['raw']['new'] else '<b>다름</b>'}</p>
<h3>측정행 변경 (출처)</h3><ul>{rc or '<li>없음</li>'}</ul>
<h3>보고서 절 · 슬라이드</h3><ul>{loc}</ul>
<h3>문서 요소</h3><table><tr><th>상태</th><th>요소</th><th>위치</th><th>문장 (이전 → 새)</th><th>이유</th></tr>{''.join(rows)}</table>
<p class='note'>{escape(im['note'])}</p>"""
