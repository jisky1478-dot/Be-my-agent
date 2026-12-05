"""결과 객체 → 문서 요소(문장·그림 요소) 목록.

각 요소는 (id, 구분 라벨, 텍스트, 의존 키, 보고서 절, 슬라이드 번호)를 가진다.
의존 키가 바뀌면(값 또는 근거) 그 요소는 '재검토 필요'가 된다 — impact.py 참고.
문장은 템플릿이 만든다. 수치는 analysis.py가 만든 값만 쓴다.
"""
from __future__ import annotations

from datetime import date

from .schedule import display_status
from .util import fmt_num

SECTIONS = {1: "1. 목적과 설계", 2: "2. 계획 대비 실제", 3: "3. 결과", 4: "4. 한계", 5: "5. 다음 결정"}
SLIDE_TITLES = {1: "질문과 설계", 2: "진행과 일탈", 3: "결과", 4: "한계", 5: "결정 요청"}
LABELS = ["직접 관찰", "연구자 해석", "가설", "미확인", "계획 기록", "진행 기록", "한계", "결정 요청", "그림", "처리 기록"]


def E(id, label, text, deps, section, slide):
    assert label in LABELS, label
    return {"id": id, "label": label, "text": text, "deps": sorted(set(deps)), "section": section, "slide": slide}


def _gkeys(g, *ks):
    return [f"{g}.{k}" for k in ks]


def build(result: dict | None, design: dict, schedule: dict, rules: dict) -> list[dict]:
    els = []
    groups = design.get("groups") or []
    resp = design.get("response") or {}
    unit = resp.get("unit", "")
    eu = design.get("experimental_unit")
    # 1. 목적과 설계 (설계 카드 기록만 — 데이터 의존 없음)
    els.append(E("design.question", "계획 기록", f"연구 질문: {design.get('question') or '[빠짐]'}",
                 ["design.question"], 1, 1))
    pb = design.get("planned_batches") or []
    per = ", ".join(f"{g} {sum(1 for b in pb if b.get('formulation') == g)}개" for g in groups)
    els.append(E("design.plan", "계획 기록",
                 f"비교군: {', '.join(groups) or '[빠짐]'} · 반응변수: {resp.get('name', '[빠짐]')}({unit or '단위 빠짐'}) · "
                 f"실험 단위: {eu or '미확정'} · 계획 배치: {per or '[빠짐]'} · 배치 내 반복: {design.get('replicates_per_batch', '[빠짐]')}",
                 ["design.groups", "design.response", "design.experimental_unit", "design.planned_batches"], 1, 1))
    # 2. 계획 대비 실제
    as_of = date.fromisoformat(schedule["as_of"]) if schedule.get("as_of") else None
    lines = []
    for t in schedule.get("tasks", []):
        lines.append(f"{t['id']} {t['name']}: 예정 {t['planned_start'] or '?'}~{t['planned_end'] or '?'} / "
                     f"실제 {t['actual_start'] or '—'}~{t['actual_end'] or '—'} · {display_status(t, as_of)}")
    els.append(E("schedule.table", "진행 기록", "\n".join(lines) or "진행표 없음", ["schedule"], 2, 2))
    devs = [f"{t['id']}: {t['deviation']}" for t in schedule.get("tasks", []) if t.get("deviation")]
    els.append(E("schedule.deviations", "진행 기록", "일탈: " + ("; ".join(devs) if devs else "기록 없음"), ["schedule"], 2, 2))

    if result is None:
        els.append(E("data.status", "미확인", "데이터 없음: 원본이 반입되지 않았습니다.", [], 2, 2))
    else:
        h, x = result["held_out"], result["excluded"]
        txt = f"데이터 상태: 보류 행 {len(h)}개, 사유 있는 제외 {len(x)}개, 중복 후보 {len(result['notes'])}개."
        els.append(E("data.status", "처리 기록", txt, ["data.held_out", "data.excluded", "data.notes"], 2, 2))
        corr = "; ".join(f"{c['row_ref']} {c['field']}: {c['from']} → {c['to']} (사유: {c['reason']}, 정정자: {c['by']})"
                         for c in result["corrections"])
        els.append(E("data.corrections", "처리 기록", "정정 기록: " + (corr or "없음"), ["data.corrections"], 3, None))

    complete = bool(result and result["complete"])
    # 3. 결과
    if complete:
        G = result["groups"]
        for g in G:
            els.append(E(f"fig.bar.{g}", "그림", f"그림 1의 {g} 막대·점", _gkeys(g, "mean", "batch_means", "unit"), 3, 3))
        parts = ", ".join(f"{g}: 독립 배치 {v['n_batches']}개·측정 {v['n_meas']}회" for g, v in G.items())
        els.append(E("fig.caption", "그림",
                     f"그림 1. 배합별 {resp.get('name', '반응')}({unit}). 막대: {result['mean_definition']}; 채운 원: 배치 평균; "
                     f"작은 점: 개별 측정. {parts}. 오차막대 없음(추론 통계 미수행).",
                     ["mean_definition"] + [k for g in G for k in _gkeys(g, "n_batches", "n_meas")], 3, 3))
        for g, v in G.items():
            n_txt = (f"{g}: 독립 제조 배치 {v['n_batches']}개(실험 단위: {eu}), 측정 {v['n_meas']}회."
                     if eu else f"{g}: 독립 제조 배치 {v['n_batches']}개, 측정 {v['n_meas']}회. 실험 단위 미확정 — 표본수(n)는 정의하지 않음.")
            els.append(E(f"count.{g}", "직접 관찰", n_txt, _gkeys(g, "n_batches", "n_meas") + ["design.experimental_unit"], 3, 3))
            els.append(E(f"mean.{g}", "직접 관찰", f"{g} 평균 {resp.get('name', '')} {fmt_num(v['mean'])} {unit} (배치 평균의 동일 가중 평균).",
                         _gkeys(g, "mean", "unit"), 3, 3))
        names = list(G)
        if len(names) >= 2:
            a, b = names[0], names[1]
            d = G[b]["mean"] - G[a]["mean"]
            els.append(E("compare.observed", "직접 관찰",
                         f"관찰된 평균 차이({b} − {a}): {fmt_num(d)} {unit}. 유의성 검정과 일반적인 배합 효과 판단은 하지 않았습니다.",
                         _gkeys(a, "mean") + _gkeys(b, "mean"), 3, 3))
        stat_deps = [k for g in G for k in _gkeys(g, "mean", "n_batches", "n_meas", "between_sd")]
        interp = (rules.get("interpretations") or {})
        if interp:
            for iid, it in sorted(interp.items()):
                label = it.get("label", "연구자 해석")
                els.append(E(f"interp.{iid}", label, f"{it['text']} (작성: {it['by']})", stat_deps, 3, 3))
        else:
            els.append(E("interp.missing", "미확인", "[연구자 해석 미입력] 관찰 차이를 어떻게 해석할지 연구자가 작성해야 합니다.",
                         stat_deps, 3, 3))
    else:
        missing = []
        if result is None:
            missing.append("원본 데이터(미반입)")
        else:
            for hrow in result["held_out"]:
                missing.append(f"{hrow['row_ref']}(줄 {hrow['line']}): {', '.join(hrow['issues'])}")
            for g in groups:
                if g not in result["groups"] or not result["groups"][g]["n_meas"]:
                    missing.append(f"비교군 {g}의 포함 가능한 측정")
        els.append(E("status.missing", "미확인",
                     "결과 미확정 — 수치·그림을 내지 않습니다. 없는 것: " + "; ".join(missing),
                     ["data.held_out"], 3, 3))
    # 4. 한계
    if complete:
        for g, v in result["groups"].items():
            if v["between_sd_status"] == "estimated":
                t = f"{g}: 배치 간 SD {fmt_num(v['between_sd'])} {unit} (배치 평균 {v['n_batches']}개, 기술통계)."
            else:
                t = (f"{g}: 독립 배치 {v['n_batches']}개 — 배치 간 변동은 추정 불가입니다(0이 아님). "
                     f"{g}가 포함된 비교에서 배치 변동을 반영할 수 없습니다.")
            els.append(E(f"limit.var.{g}", "한계", t, _gkeys(g, "between_sd", "n_batches"), 4, 4))
    els.append(E("limit.unit", "한계",
                 f"실험 단위는 설계 카드에 '{eu}'(으)로 기록됨(연구자 정의). 도구는 실험 단위를 추론하지 않습니다." if eu
                 else "실험 단위 미확정 — 도구는 이를 추론하지 않으며 표본수(n)를 정의하지 않습니다.",
                 ["design.experimental_unit"], 4, 4))
    els.append(E("limit.stats", "한계", "유의성 검정·검정력·표본수 권고는 수행하지 않았습니다. 합성 데이터이며 일반화할 수 없습니다.",
                 [], 4, 4))
    # 5. 다음 결정
    dec = []
    if result is not None:
        if result["held_out"]:
            dec.append(f"보류 행 {len(result['held_out'])}개 처리(사유를 남긴 정정 또는 제외)")
        if result["notes"]:
            dec.append(f"중복 후보 {len(result['notes'])}개 확인")
        for g, v in result["groups"].items():
            if complete and v["n_batches"] < 2:
                dec.append(f"{g}의 독립 배치 추가 제조 여부(현재 {v['n_batches']}개)")
    else:
        dec.append("원본 데이터 반입 일정")
    if not eu:
        dec.append("실험 단위 확정")
    if not dec:
        dec.append("현재 결과로 다음 단계(조건 확장 등)로 갈지 연구자 판단")
    dec_deps = ["data.held_out", "data.notes", "design.experimental_unit"]
    if result is not None:
        dec_deps += [f"{g}.n_batches" for g in result["groups"]]
    els.append(E("decision.next", "결정 요청", "결정 요청: " + "; ".join(dec), dec_deps, 5, 5))
    return els
