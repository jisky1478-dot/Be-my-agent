"""다시 찾기: 홈 안의 모든 실험 자료를 한 번에 검색한다.

대상: 실험·설계 카드, 진행표(작업·일탈), 버전(정정 사유·승인자), 보고서/슬라이드 문장,
측정행, 원본 파일, 열린 알림. 한국어 형태소 분석 없이 '부분 문자열 + 모든 검색어 포함(AND)'.
결과마다 '어디에 있는지'(실험/버전/보고서 절/슬라이드/파일)와 최신 여부를 함께 준다.
인덱스는 매번 현재 상태로 만든다(항상 최신, 소규모 연구실 전제). 커지면 SQLite 캐시로 교체.
"""
from __future__ import annotations

import json
import re
import time

from .claims import SECTIONS
from .experiments import list_experiments
from .folder_index import search_chunks
from .schedule import display_status, list_tasks, open_notifications
from .versions import context, get_design, list_versions

KINDS = ["실험", "설계", "작업", "버전", "문장", "측정행", "원본", "알림", "엑셀", "PPT", "PDF"]
ROLE_ORDER = {"최신 승인본": 0, "초안(검토 전)": 1, "": 2, "폴더 자료": 2, "이전 승인본(대체됨)": 3}


def build_index(home, exp: str | None = None) -> list[dict]:
    docs = []
    exps = [e for e in list_experiments(home) if exp in (None, e["id"])]
    for e in exps:
        d = get_design(home, e["id"])
        docs.append({"kind": "실험", "exp": e["id"], "where": "설계 카드", "date": (e["created_at"] or "")[:10],
                     "text": f"{e['title']} {d.get('question', '')}", "role": ""})
        for k, v in d.items():
            docs.append({"kind": "설계", "exp": e["id"], "where": f"설계 카드 · {k}", "date": (e["created_at"] or "")[:10],
                         "text": v if isinstance(v, str) else json.dumps(v, ensure_ascii=False), "role": ""})
        for t in list_tasks(home, e["id"]):
            docs.append({"kind": "작업", "exp": e["id"], "where": f"진행표 {t['id']}",
                         "date": t["planned_end"] or t["planned_start"] or "",
                         "text": (f"{t['name']} 담당 {t['assignee']} 예정 {t['planned_start']}~{t['planned_end']} "
                                  f"실제 {t['actual_start'] or '—'}~{t['actual_end'] or '—'} {display_status(t)} {t['deviation']}"),
                         "role": ""})
        for n in open_notifications(home, e["id"]):
            docs.append({"kind": "알림", "exp": e["id"], "where": "알림", "date": n["created_at"][:10], "text": n["message"], "role": ""})
        vs = list_versions(home, e["id"])
        ap = [v["id"] for v in vs if v["status"] == "approved"]
        for v in vs:
            role = ("최신 승인본" if ap and v["id"] == ap[-1] else
                    "초안(검토 전)" if v["status"] == "draft" else "이전 승인본(대체됨)")
            folder = "published" if v["status"] == "approved" else "drafts"
            path = f"{folder}/{v['id']}/report.html"
            vdate = (v["approved_at"] or v["created_at"])[:10]
            docs.append({"kind": "버전", "exp": e["id"], "version": v["id"], "role": role, "where": f"버전 {v['id']}",
                         "date": vdate, "path": path,
                         "text": f"{v['id']} {v['change_reason']} 작성 {v['created_by']} 승인 {v['approved_by'] or '미승인'}"})
            try:
                ctx = context(home, v["id"])
            except Exception as ex:  # 원본 검증 실패 등: 숨기지 않고 결과로 보여 준다
                docs.append({"kind": "버전", "exp": e["id"], "version": v["id"], "role": role, "where": f"버전 {v['id']}",
                             "date": vdate, "text": f"{v['id']} 검증 실패 {ex}"})
                continue
            for el in ctx["elements"]:
                if el["id"].startswith("fig.bar."):
                    continue
                where = f"보고서 {SECTIONS[el['section']]}" + (f" · 슬라이드 {el['slide']}" if el["slide"] else "")
                docs.append({"kind": "문장", "exp": e["id"], "version": v["id"], "role": role, "where": where,
                             "date": vdate, "path": f"{path}#{el['id']}", "label": el["label"],
                             "text": el["text"], "element": el["id"]})
            for r in ctx["rows"]:
                docs.append({"kind": "측정행", "exp": e["id"], "version": v["id"], "role": role,
                             "where": f"원본 줄 {r['line']}", "date": vdate, "row_ref": r["row_ref"],
                             "text": f"{r['row_ref']} 배합 {r['formulation']} 배치 {r['batch_id']} {r['value']} {r['unit']} "
                                     f"{ {'included': '포함', 'held_out': '보류', 'excluded': '제외'}[r['status']] } "
                                     + " ".join(f"정정 {c['field']} {c['from']}→{c['to']} {c['reason']}" for c in r["changes"])})
    used = {v["raw_file_id"]: v["experiment_id"] for v in list_versions(home, exp)}
    for r in home.q("SELECT * FROM raw_files ORDER BY imported_at"):
        if exp is None or used.get(r["id"]) == exp:
            docs.append({"kind": "원본", "exp": used.get(r["id"], "—"), "where": r["stored_path"], "date": r["imported_at"][:10],
                         "text": f"{r['id']} {r['filename']} sha256 {r['sha256']} 반입 {r['imported_by']}", "role": ""})
    return docs


def search(home, query: str, exp: str | None = None, kinds: list[str] | None = None,
           since: str | None = None, until: str | None = None, latest_only: bool = False, limit: int = 50,
           max_rows: int | None = None) -> dict:
    t0 = time.perf_counter()
    terms = [t.lower() for t in query.split() if t.strip()]
    if not terms:
        raise ValueError("검색어가 비었습니다.")
    out = []
    ext = [] if kinds and not set(kinds) & {"엑셀", "PPT", "PDF"} else \
        search_chunks(home, terms, exp=exp, kinds=kinds, since=since, until=until, max_rows=max_rows)
    for d in build_index(home, exp) + ext:
        if kinds and d["kind"] not in kinds:
            continue
        if d["kind"] in ("엑셀", "PPT", "PDF"):  # SQL 단계에서 이미 거름
            pass
        elif since and d["date"] and d["date"] < since:
            continue
        elif until and d["date"] and d["date"] > until:
            continue
        if latest_only and d.get("role") in ("이전 승인본(대체됨)",):
            continue
        hay = f"{d['exp']} {d.get('version', '')} {d['where']} {d['text']}".lower()
        if d["kind"] in ("PDF", "엑셀", "PPT"):  # 띄어쓰기가 달라도 찾도록 공백 뺀 사본으로도 비교('프로브교체' = '프로브 교체')
            hay += " \x1f " + re.sub(r"\s+", "", d["text"].lower())
        if all(t in hay for t in terms):
            toks = set(re.split(r"[^\w.\-]+", hay))
            exact = sum(1 for t in terms if t in toks)
            ids = {str(d.get(k, "")).lower() for k in ("row_ref", "element")}
            if d["kind"] == "버전":
                ids.add(d.get("version", "").lower())
            strong = sum(1 for t in terms if t in ids)   # ID 정확 일치가 최우선
            out.append({**d, "_score": (-strong, -exact, KINDS.index(d["kind"]), ROLE_ORDER.get(d.get("role", ""), 2),
                                        "" if d["kind"] not in ("엑셀", "PPT", "PDF") else "~" + d["date"])})
    out.sort(key=lambda d: d["_score"])
    # 같은 내용이 여러 버전에 있으면 하나로 묶고 버전 목록을 붙인다(가장 최신 역할 기준 경로).
    merged, seen = [], {}
    for d in out:
        key = (d["kind"], d["exp"], d["where"], d["text"])
        if key in seen:
            m = seen[key]
            if d.get("version") and d["version"] not in m["versions"]:
                m["versions"].append(d["version"])
            continue
        d = {**d, "versions": [d["version"]] if d.get("version") else []}
        d.pop("_score")
        seen[key] = d
        merged.append(d)
    return {"query": query, "count": len(merged), "results": merged[:limit],
            "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1)}


def search_partial(home, words: list[str], min_match: int | None = None, **kw) -> dict:
    """모든 단어 일치(AND)로 못 찾았을 때: 단어별로 찾아 '일치한 단어 수'로 순위를 매긴다(부분 일치임을 표시)."""
    t0 = time.perf_counter()
    words = [w for w in words if w.strip()]
    need = min_match or max(1, (len(words) + 1) // 2)
    merged, df = {}, {}
    from .folder_index import count_chunks
    for w in words:
        # 흔한 단어('배치'처럼 수만 행에 나오는 말)는 결과를 다 모으지 않는다: 순위에 도움이 안 되고 느리기만 함
        df[w] = count_chunks(home, w)
        hits = search(home, w, limit=1000, max_rows=3000, **kw)["results"]
        df[w] = max(df[w], len(hits))
        for d in hits:
            key = (d["kind"], d["exp"], d["where"], d["text"])
            m = merged.setdefault(key, {**d, "matched": []})
            if w not in m["matched"]:
                m["matched"].append(w)
    out = [d for d in merged.values() if len(d["matched"]) >= need]
    # 같은 개수만큼 맞았으면 드문 단어(나온 곳이 적은 단어)가 맞은 결과를 위로: '4.2%'가 '겔'보다 정보가 많다
    import math
    rare = lambda d: sum(1 / math.log(2 + df.get(w, 0)) for w in d["matched"])
    out.sort(key=lambda d: (-len(d["matched"]), -rare(d), KINDS.index(d["kind"])))
    for d in out:
        d["where"] = f"{d['where']} · 부분 일치 {len(d['matched'])}/{len(words)}({', '.join(d['matched'])})"
    return {"query": " ".join(words) + " (부분 일치)", "count": len(out), "results": out[:20],
            "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1), "partial": True}


def to_text(res: dict) -> str:
    L = [f"검색 '{res['query']}': {res['count']}건 ({res['elapsed_ms']} ms)"]
    for d in res["results"]:
        ver = ("/" + ",".join(d["versions"])) if d.get("versions") else ""
        role = f" ({d['role']})" if d.get("role") else ""
        lab = f"[{d['label']}] " if d.get("label") else ""
        txt = d["text"].replace("\n", " ")
        L.append(f"- {d['kind']:3} {d['exp']}{ver}{role} · {d['where']}\n    {lab}{txt[:110]}{'…' if len(txt) > 110 else ''}"
                 + (f"\n    → {d['path']}" if d.get("path") else ""))
    if res["count"] > len(res["results"]):
        L.append(f"… {res['count'] - len(res['results'])}건 더 있음 (--limit)")
    return "\n".join(L)
