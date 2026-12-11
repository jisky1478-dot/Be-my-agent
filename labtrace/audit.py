"""숫자 대조(교차 검증): 엑셀 정리본·발표 PPT에 옮겨 적은 숫자가 승인본·초안과 맞는지 확인한다.

왜 필요한가: 같은 숫자가 원자료 → 정리 엑셀 → 랩미팅 PPT → 보고서로 손으로 옮겨지는 동안
오타가 생기거나, 정정 후에도 옛 숫자가 남는다. 메모 앱은 글자를 찾을 뿐 "이 12.0이 승인본의 A 평균과
같은가"는 모른다. labtrace는 승인본의 계산 결과(평균·배치 수·측정 수·배치 간 SD)와 행 단위 값을
갖고 있으므로, 색인한 파일 속 숫자를 그것과 맞대어 볼 수 있다.

판정(표시 자릿수 기준: '12.0'이면 ±0.05 안이면 같다고 본다. 개수는 정확히 같아야 한다):
  불일치          — 승인본과도, 초안과도 다르다 (옮겨 적다 틀렸을 가능성)
  초안에서 바뀜    — 승인본과는 같고, 아직 승인되지 않은 초안에서 바뀌는 값 (초안 승인 후 고칠 곳)
  초안과 일치      — 승인본과 다르고 초안과 같다 (승인 전 초안 숫자가 먼저 퍼짐)
  일치            — 기준 버전과 같다
한계: 표(PPT 표·엑셀 행)·차트·'배치 간 SD' 문장만 읽는다. PDF와 자유 문장 속 숫자는 대조하지 않는다.
판정은 '확인할 곳' 표시일 뿐이며 어떤 파일도 고치지 않는다.
"""
from __future__ import annotations

import re
import time

from . import experiments, versions
from pathlib import Path

from . import folder_index

STATUS_ORDER = ["불일치", "초안에서 바뀜", "초안과 일치", "일치"]
QTY_KO = {"mean": "평균", "n_batches": "독립 배치 수", "n_meas": "측정 수", "between_sd": "배치 간 SD",
          "value": "측정값", "batch_id": "제조 배치"}
NUM = re.compile(r"^-?\d+(?:\.\d+)?$")


def _num(s):
    s = (s or "").strip().replace(",", "")
    return float(s) if NUM.match(s) else None


def _tol(s: str) -> float:
    s = s.strip()
    dec = len(s.split(".", 1)[1]) if "." in s else 0
    return 0.5 * 10 ** -dec + 1e-9


def _same(ext: str, ref, qty: str) -> bool:
    if ref is None:
        return False
    if qty == "batch_id":
        return ext.strip() == str(ref)
    x = _num(ext)
    if x is None:
        return False
    if qty in ("n_batches", "n_meas"):
        return x == float(ref)
    return abs(x - float(ref)) <= _tol(ext)


def _show(v):
    if v is None:
        return "추정 불가/없음"
    if isinstance(v, float):
        return f"{v:g}"
    return str(v)


# ---------------------------------------------------------------- 기준값(승인본·초안)

def _facts(home, vid):
    """버전 하나의 기준값: {('row', id, 'value'|'batch_id'): v, ('group', g, qty): v}"""
    ctx = versions.context(home, vid)
    f = {}
    for r in ctx["rows"]:
        f[("row", r["measurement_id"], "value")] = r["value_num"]
        f[("row", r["measurement_id"], "batch_id")] = r["batch_id"]
    for g, v in ctx["result"]["groups"].items():
        for q in ("mean", "n_batches", "n_meas", "between_sd"):
            f[("group", g, q)] = v[q]
    return f


def _refs(home, allow=None):
    out = []
    for e in experiments.list_experiments(home):
        if allow is not None and e["id"] not in allow:
            continue
        lv = versions.latest(home, e["id"])
        ap, dr = lv["approved"], lv["draft"]
        if not ap and not dr:
            continue
        d = versions.get_design(home, e["id"])
        out.append({"exp": e["id"], "title": e["title"], "design": d,
                    "resp": (d.get("response") or {}).get("name") or "",
                    "unit": (d.get("response") or {}).get("unit") or "",
                    "groups": list(d.get("groups") or []),
                    "approved": ap and {"id": ap["id"], "f": _facts(home, ap["id"])},
                    "draft": dr and {"id": dr["id"], "f": _facts(home, dr["id"])}})
    return out


# ---------------------------------------------------------------- 파일 속 숫자 꺼내기

def _resp_col(h: str, ref) -> bool:
    h = h.replace(" ", "").lower()
    r = ref["resp"].replace(" ", "").lower()
    return bool((r and r in h) or (ref["unit"] and f"({ref['unit'].lower()})" in h) or h in ("value", "값", "측정값"))


def _col_qty(h: str, ref):
    hl = h.replace(" ", "").lower()
    if "sd" in hl or "표준편차" in hl:
        return "between_sd"
    if "배치" in hl or "batch" in hl:
        return "n_batches"
    if "측정수" in hl or hl in ("n", "측정") or "반복수" in hl:
        return "n_meas"
    if "평균" in hl or "mean" in hl or _resp_col(h, ref):
        return "mean"
    return None


def _xlsx_facts(text, refs):
    """'측정ID: m4 | 배합: B | 제조배치: B1 | 경도(N): 16' → [(ref, ('row','m4','value'), '16'), …]"""
    cells = []
    for part in text.split(" | "):
        if ": " in part:
            k, v = part.split(": ", 1)
            cells.append((k.strip(), v.strip()))
    out = []
    for ref in refs:
        f = (ref["approved"] or ref["draft"])["f"]
        ids = [v for _, v in cells if ("row", v, "value") in f]
        if len(ids) != 1:
            continue
        mid = ids[0]
        for k, v in cells:
            kl = k.replace(" ", "").lower()
            if v == mid:
                continue
            if _resp_col(k, ref) and _num(v) is not None:
                out.append((ref, ("row", mid, "value"), v, k))
            elif ("배치" in kl or "batch" in kl) and "독립" not in kl and v:
                out.append((ref, ("row", mid, "batch_id"), v, k))
    return out


def _pptx_facts(text, refs):
    segs = [s.strip() for s in text.split(" · ")]
    out = []
    # 1) 표: 첫 '표:' 줄을 열 이름으로, 이어지는 줄의 첫 칸을 그룹으로 본다
    i = 0
    while i < len(segs):
        if not segs[i].startswith("표: "):
            i += 1
            continue
        tbl = []
        while i < len(segs) and segs[i].startswith("표: "):
            tbl.append([c.strip() for c in segs[i][3:].split(" | ")])
            i += 1
        head, body = tbl[0], tbl[1:]
        for ref in refs:
            if not any(r and r[0] in ref["groups"] for r in body):
                continue
            qtys = [_col_qty(h, ref) for h in head]
            if not any(qtys) or not any(_resp_col(h, ref) or ref["resp"] in text for h in head):
                continue
            for row in body:
                if not row or row[0] not in ref["groups"]:
                    continue
                for h, q, v in zip(head, qtys, row):
                    if q and _num(v) is not None:
                        out.append((ref, ("group", row[0], q), v, h))
    # 2) 차트: '차트: 항목 C05, C10 · 계열 겔 강도(g): 183.5, 339.75'
    for j, s in enumerate(segs):
        if s.startswith("차트: 항목 ") and j + 1 < len(segs) and segs[j + 1].startswith("계열 "):
            cats = [c.strip() for c in s[len("차트: 항목 "):].split(",")]
            name, _, vals = segs[j + 1][3:].rpartition(": ")
            vals = [v.strip() for v in vals.split(",")]
            for ref in refs:
                if not _resp_col(name, ref) or not set(cats) <= set(ref["groups"]):
                    continue
                for c, v in zip(cats, vals):
                    if _num(v) is not None:
                        out.append((ref, ("group", c, "mean"), v, f"차트 계열 '{name}'"))
    # 3) 문장: 'A 배치 간 SD 2.0 N'
    for m in re.finditer(r"(\S+)\s*배치\s*간\s*SD\s*(-?\d+(?:\.\d+)?)", text):
        for ref in refs:
            if m.group(1) in ref["groups"] and (not ref["unit"] or ref["unit"] in text[m.end():m.end() + 4]):
                out.append((ref, ("group", m.group(1), "between_sd"), m.group(2), "문장"))
    return out


# ---------------------------------------------------------------- 대조

def _judge(ref, key, ext):
    qty = key[2]
    ap = ref["approved"]["f"].get(key) if ref["approved"] else None
    dr = ref["draft"]["f"].get(key) if ref["draft"] else None
    has_ap, has_dr = bool(ref["approved"]), bool(ref["draft"])
    sa = has_ap and _same(ext, ap, qty)
    sd = has_dr and _same(ext, dr, qty)
    if has_ap and has_dr:
        if sa and sd:
            return "일치", ap, dr
        if sa:
            return "초안에서 바뀜", ap, dr
        if sd:
            return "초안과 일치", ap, dr
        return "불일치", ap, dr
    if sa or sd:
        return "일치", ap, dr
    return "불일치", ap, dr


def _message(st, ref, key, ext, ap, dr):
    a = ref["approved"]["id"] if ref["approved"] else None
    d = ref["draft"]["id"] if ref["draft"] else None
    if st == "불일치":
        base = " · ".join(x for x in [a and f"승인본 {a}: {_show(ap)}", d and f"초안 {d}: {_show(dr)}"] if x)
        return f"파일에는 {ext} — {base}. 옮겨 적는 중 틀렸는지 확인하세요."
    if st == "초안에서 바뀜":
        return (f"승인본 {a}와 같은 {ext}이지만, 초안 {d}에서는 {_show(dr)}(으)로 바뀝니다. "
                "원자료라면 그대로 두고, 정리본·발표라면 초안을 승인한 뒤 고칠 곳입니다.")
    if st == "초안과 일치":
        return f"아직 승인되지 않은 초안 {d}의 값({_show(dr)})입니다. 승인본 {a}는 {_show(ap)}."
    return f"{'승인본 ' + a if a else '초안 ' + d} 값과 같습니다."


def audit(home, exp: str | None = None, allow=None, include_ok: bool = True) -> dict:
    t0 = time.perf_counter()
    refs = _refs(home, allow)
    if exp:
        refs = [r for r in refs if r["exp"] == exp]
    by_exp = {r["exp"]: r for r in refs}
    items, files_checked = [], 0
    folder_index.init(home)
    rows = home.q("SELECT f.id, f.relpath, f.kind, f.date_hint, s.path AS root, s.experiment_id AS exp FROM ext_files f "
                  "JOIN sources s ON s.id=f.source_id WHERE f.status='색인됨' AND f.kind IN ('엑셀','PPT') ORDER BY f.id")
    for fr in map(dict, rows):
        fr["path"] = str(Path(fr["root"]) / fr["relpath"])
        cands = [by_exp[fr["exp"]]] if fr["exp"] in by_exp else ([] if fr["exp"] else refs)
        if not cands:
            continue
        files_checked += 1
        for ch in home.q("SELECT loc, text FROM ext_chunks WHERE file_id=? ORDER BY ord", (fr["id"],)):
            facts = (_xlsx_facts if fr["kind"] == "엑셀" else _pptx_facts)(ch["text"], cands)
            for ref, key, ext, col in facts:
                st, ap, dr = _judge(ref, key, ext)
                if st == "일치" and not include_ok:
                    continue
                what = f"{key[1]} {ref['resp'] if key[2] == 'value' else QTY_KO[key[2]]}"
                items.append({"status": st, "exp": ref["exp"], "exp_title": ref["title"], "what": what,
                              "ext": ext, "column": col, "approved": ap, "draft": dr,
                              "approved_id": ref["approved"]["id"] if ref["approved"] else None,
                              "draft_id": ref["draft"]["id"] if ref["draft"] else None,
                              "file_id": fr["id"], "file": fr["relpath"], "path": fr["path"], "kind": fr["kind"],
                              "loc": ch["loc"], "date": fr.get("date_hint") or "",
                              "message": _message(st, ref, key, ext, ap, dr)})
    items.sort(key=lambda x: (STATUS_ORDER.index(x["status"]), x["file"], x["loc"]))
    summary = {s: sum(1 for x in items if x["status"] == s) for s in STATUS_ORDER}
    return {"items": items, "summary": summary, "files_checked": files_checked,
            "experiments": [r["exp"] for r in refs], "elapsed_ms": round((time.perf_counter() - t0) * 1000, 1)}


def to_text(res: dict) -> str:
    s = res["summary"]
    head = (f"숫자 대조 — 파일 {res['files_checked']}개 · 불일치 {s['불일치']} · 초안에서 바뀜 {s['초안에서 바뀜']} · "
            f"초안과 일치 {s['초안과 일치']} · 일치 {s['일치']} ({res['elapsed_ms']} ms)")
    lines = [head, "※ 표시 자릿수 기준으로 비교합니다. 어떤 파일도 고치지 않습니다."]
    for x in res["items"]:
        if x["status"] == "일치":
            continue
        lines.append(f"- [{x['status']}] {x['file']} · {x['loc']} — {x['what']}: {x['message']}")
    if not any(x["status"] != "일치" for x in res["items"]):
        lines.append("확인할 곳이 없습니다." if res["items"] else "대조할 숫자(표·차트·측정 행)를 찾지 못했습니다.")
    return "\n".join(lines)
