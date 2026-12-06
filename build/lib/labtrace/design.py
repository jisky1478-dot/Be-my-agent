"""설계 카드 점검: 빠진 항목과 '조건×제조일 뒤섞임'을 질문으로 표시한다.
근거 없는 표본수·검정력·최적 조건은 제시하지 않는다."""
from __future__ import annotations

FIELDS = [
    ("question", "연구 질문"), ("groups", "비교군"), ("response", "반응변수·단위"),
    ("experimental_unit", "독립 실험 단위"), ("planned_batches", "제조 배치 계획"),
    ("replicates_per_batch", "배치 내 반복 수"), ("owner", "담당자"),
    ("planned_period", "예정 기간"), ("review_status", "검토 상태"),
]


def check(design: dict) -> list[str]:
    qs = []
    for key, label in FIELDS:
        v = design.get(key)
        if v in (None, "", [], {}):
            qs.append(f"[빠짐] {label}이(가) 비어 있습니다. 무엇으로 정하시겠습니까?")
    resp = design.get("response") or {}
    if resp and not resp.get("unit"):
        qs.append("[빠짐] 반응변수의 단위가 없습니다.")
    batches = design.get("planned_batches") or []
    by_date = {}
    for b in batches:
        if not b.get("production_date"):
            qs.append(f"[빠짐] 배치 {b.get('batch_id')}의 제조일이 없습니다.")
            continue
        by_date.setdefault(b["production_date"], set()).add(b.get("formulation"))
    forms = {b.get("formulation") for b in batches}
    if len(forms) >= 2 and by_date and all(len(s) == 1 for s in by_date.values()):
        qs.append("[설계 질문] 모든 제조일에 배합이 하나씩만 만들어져 배합과 제조일이 뒤섞여(교란) 있습니다. "
                  "배합 차이와 제조일 차이를 구분할 계획이 있습니까?")
    for g in design.get("groups") or []:
        n = sum(1 for b in batches if b.get("formulation") == g)
        if batches and n < 2:
            qs.append(f"[설계 질문] 비교군 {g}의 독립 제조 배치가 {n}개로 계획되어 배치 간 변동을 추정할 수 없습니다. 의도한 것입니까?")
    return qs
