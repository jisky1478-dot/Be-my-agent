"""'어디를 고쳐야 하나' — 측정행·배치·배합을 입력하면, 그것이 쓰인 모든 버전의
문장·그림·보고서 절·슬라이드·파일 위치를 돌려준다(고치기 전에 범위를 파악).

연결 규칙: 행 r(배합 G)이 포함/보류/제외 중 무엇이든 G.* 결과 키의 '근거'에 들어간다.
따라서 G.* 키에 의존하는 요소 + 보류/제외/정정 기록 요소가 수정 후보다.
"""
from __future__ import annotations

from .claims import SECTIONS

STATUS_KO = {"included": "포함", "held_out": "보류", "excluded": "제외"}
from .versions import context, list_versions


def _paths(home, v):
    folder = "published" if v["status"] == "approved" else "drafts"
    d = home.path / folder / v["id"]
    return {"report": str(d / "report.html"), "deck": str(d / "deck.pptx"), "exists": d.exists()}


def locate(home, exp: str | None = None, row: str | None = None, batch: str | None = None,
           formulation: str | None = None) -> dict:
    if not (row or batch or formulation):
        raise ValueError("row, batch, formulation 중 하나는 필요합니다.")
    hits = []
    vs = list_versions(home, exp)
    latest_ap = {}
    for v in vs:
        if v["status"] == "approved":
            latest_ap[v["experiment_id"]] = v["id"]
    for v in vs:
        ctx = context(home, v["id"])
        rows = [r for r in ctx["rows"]
                if (row and (r["row_ref"] == row or r["measurement_id"] == row))
                or (batch and r["batch_id"] == batch)
                or (formulation and r["formulation"] == formulation)]
        if not rows:
            continue
        groups = sorted({r["formulation"] for r in rows if r["formulation"]})
        keys = {f"{g}." for g in groups}
        status_keys = set()
        for r in rows:
            if r["changes"]:
                status_keys.add("data.corrections")
            if r["status"] == "held_out":
                status_keys.add("data.held_out")
            if r["status"] == "excluded":
                status_keys.add("data.excluded")
            if "duplicate_candidate" in r["issues"]:
                status_keys.add("data.notes")
        els = []
        for e in ctx["elements"]:
            hit = [d for d in e["deps"] if any(d.startswith(k) for k in keys) or d in status_keys]
            if hit:
                els.append({"id": e["id"], "label": e["label"], "text": e["text"], "section": SECTIONS[e["section"]],
                            "slide": e["slide"], "via": hit, "confidence": "직접"})
        role = ("최신 승인본" if latest_ap.get(v["experiment_id"]) == v["id"]
                else "초안(검토 전)" if v["status"] == "draft" else "이전 승인본(대체됨)")
        hits.append({"experiment": v["experiment_id"], "version": v["id"], "role": role,
                     "rows": [{"row_ref": r["row_ref"], "formulation": r["formulation"], "batch_id": r["batch_id"],
                               "value": r["value"], "unit": r["unit"], "status": r["status"], "line": r["line"]} for r in rows],
                     "elements": els,
                     "slides": sorted({e["slide"] for e in els if e["slide"]}),
                     "sections": sorted({e["section"] for e in els}),
                     "files": _paths(home, v)})
    from .folder_index import search_chunks
    token = row or batch or formulation
    external = search_chunks(home, [token], exact_tokens=True)
    # 신뢰 등급: 폴더 파일은 의존 그래프가 아니라 문자열 일치이므로 기본 '추정'.
    # '모호': 배합 이름만으로 찾을 때(흔한 이름) · 한 글자 · 같은 ID가 둘 이상의 실험에 있을 때(어느 실험 자료인지 불명).
    # (길이는 기준으로 쓰지 않는다: m2 같은 짧은 측정 ID도 실험 안에서는 고유하다.)
    owners = set()
    for v in list_versions(home):
        for r in context(home, v["id"])["rows"]:
            if token in (r["row_ref"], r["measurement_id"], r["batch_id"]):
                owners.add(v["experiment_id"])
    ambiguous = bool(formulation and not (row or batch)) or len(token) <= 1 or len(owners) > 1
    for d in external:
        d["confidence"] = "모호" if ambiguous else "추정"
    return {"query": {"exp": exp, "row": row, "batch": batch, "formulation": formulation}, "hits": hits,
            "external": external}


TEXT_CUT = 200  # 문장을 너무 짧게 자르면(예: 정정 사유·정정자) 근거가 잘려 보인다


def _cut(s: str, n: int = TEXT_CUT) -> str:
    s = " ".join(str(s).split())
    return s if len(s) <= n else s[:n] + "…"


def _short_path(p: str) -> str:
    """서버 내부 절대 경로 대신 작업 공간 기준 경로(published|drafts/<버전>/파일)만 보여 준다."""
    from pathlib import Path
    parts = Path(p).parts
    return "/".join(parts[-3:]) if len(parts) >= 3 else str(p)


def to_text(res: dict) -> str:
    q = {k: v for k, v in res["query"].items() if v}
    L = [f"수정 위치 찾기: {q}"]
    if not res["hits"]:
        L.append("  해당 자료가 쓰인 버전이 없습니다.")
    for h in res["hits"]:
        L.append(f"\n■ {h['experiment']} / {h['version']} ({h['role']})")
        for r in h["rows"]:
            L.append(f"  측정행 {r['row_ref']} (원본 줄 {r['line']}): 배합 {r['formulation']} · 배치 {r['batch_id']} · {r['value']} {r['unit']} · {STATUS_KO[r['status']]}")
        L.append(f"  슬라이드: {', '.join(map(str, h['slides'])) or '—'}   보고서: {' / '.join(h['sections'])}")
        for e in h["elements"]:
            L.append(f"   - [{e['label']}] {e['id']}: {_cut(e['text'])}  〔직접〕")
        L.append(f"  파일: {_short_path(h['files']['report'])}" + ("" if h["files"]["exists"] else " (아직 생성 안 됨)"))
    ext = res.get("external") or []
    if ext:
        L.append(f"\n■ 폴더 자료 {len(ext)}곳 — labtrace가 만든 파일이 아니므로 자동 갱신되지 않습니다. 직접 확인·수정이 필요합니다.")
        L.append("  (신뢰 등급 — 직접: 의존 그래프로 연결 / 추정: 같은 ID 문자열 일치 / 모호: 짧은 이름이라 다른 뜻일 수 있음)")
        for d in ext:
            flag = f" {d['role'].removeprefix('폴더 자료').strip()}" if d["role"] != "폴더 자료" else ""
            L.append(f"   - [{d['kind']}] {d['where']}{flag}  〔{d['confidence']}〕\n       {_cut(d['text'])}")
    return "\n".join(L)
