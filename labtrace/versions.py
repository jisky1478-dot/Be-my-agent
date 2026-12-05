"""분석 버전: 초안 생성 → (정정/제외/해석 입력) → 사람 승인 → 발행. 승인본은 바꾸지 않는다.
정정은 항상 '새 버전 초안'으로 만들고(propose), 승인은 연구자의 명시적 행위로만 일어난다."""
from __future__ import annotations

import copy
import json
import os
import stat
from pathlib import Path

from . import __version__, analysis, claims, deck, design as design_mod, figure, report, schedule
from .dataset import apply_rules, parse_csv
from .rawstore import require_raw, verify_raw
from .util import cjson, now_iso, sha256_bytes, sha256_obj, today

EMPTY_RULES = {"corrections": [], "exclusions": [], "interpretations": {}}


class ApprovalError(Exception):
    pass


def get_design(home, exp: str) -> dict:
    r = home.one("SELECT json FROM design WHERE experiment_id=?", (exp,))
    return json.loads(r["json"]) if r else {}


def set_design(home, exp: str, d: dict, by: str):
    from .experiments import ensure
    ensure(home, exp, d.get("title"), d.get("owner"))
    home.x("INSERT OR REPLACE INTO design VALUES(?,?,?)", (exp, json.dumps(d, ensure_ascii=False), now_iso()))
    home.audit(by, "set_design", {"experiment": exp, "sha256": sha256_obj(d)})


def schedule_snapshot(home, exp: str) -> dict:
    return {"as_of": today().isoformat(), "tasks": schedule.list_tasks(home, exp)}


def get_version(home, vid) -> dict:
    r = home.one("SELECT * FROM versions WHERE id=?", (vid,))
    if r is None:
        raise KeyError(f"버전 없음: {vid}")
    d = dict(r)
    for k in ("rules_json", "design_json", "schedule_json"):
        d[k[:-5]] = json.loads(d.pop(k))
    return d


def list_versions(home, exp: str | None = None) -> list[dict]:
    rows = (home.q("SELECT id FROM versions WHERE experiment_id=? ORDER BY created_at, rowid", (exp,)) if exp
            else home.q("SELECT id FROM versions ORDER BY created_at, rowid"))
    return [get_version(home, r["id"]) for r in rows]


def latest(home, exp: str) -> dict:
    """{'approved': 최신 승인본 또는 None, 'draft': 최신 초안 또는 None}"""
    vs = list_versions(home, exp)
    ap = [v for v in vs if v["status"] == "approved"]
    dr = [v for v in vs if v["status"] == "draft"]
    return {"approved": ap[-1] if ap else None, "draft": dr[-1] if dr else None}


def create(home, exp, vid, raw_id, by, rules=None, parent=None, reason="최초 버전") -> dict:
    if home.one("SELECT id FROM versions WHERE id=?", (vid,)):
        raise ValueError(f"이미 있는 버전 ID: {vid}")
    if not get_design(home, exp):
        raise ValueError(f"실험 {exp}의 설계 카드가 없습니다. 먼저 design으로 등록하세요.")
    require_raw(home, raw_id)
    rules = copy.deepcopy(rules or EMPTY_RULES)
    home.x("INSERT INTO versions(id,experiment_id,parent_id,raw_file_id,rules_json,design_json,schedule_json,status,created_by,created_at,change_reason)"
           " VALUES(?,?,?,?,?,?,?,?,?,?,?)",
           (vid, exp, parent, raw_id, json.dumps(rules, ensure_ascii=False), json.dumps(get_design(home, exp), ensure_ascii=False),
            json.dumps(schedule_snapshot(home, exp), ensure_ascii=False), "draft", by, now_iso(), reason))
    home.audit(by, "create_version", {"experiment": exp, "id": vid, "raw": raw_id, "parent": parent, "reason": reason})
    return get_version(home, vid)


def _update_rules(home, vid, by, fn, action, detail):
    v = get_version(home, vid)
    if v["status"] != "draft":
        raise ApprovalError(f"{vid}는 승인본입니다. 바꾸려면 propose로 새 버전을 만드세요.")
    rules = v["rules"]
    fn(rules)
    home.x("UPDATE versions SET rules_json=? WHERE id=?", (json.dumps(rules, ensure_ascii=False), vid))
    home.audit(by, action, {"version": vid, **detail})


def _need(reason, by):
    if not (reason and reason.strip()) or not (by and by.strip()):
        raise ValueError("정정·제외에는 사유와 작성자가 필요합니다.")


def add_correction(home, vid, row_ref, field, to, reason, by):
    _need(reason, by)
    if field not in ("formulation", "batch_id", "value", "unit"):
        raise ValueError(f"정정할 수 없는 필드: {field}")
    c = {"row_ref": row_ref, "field": field, "to": to, "reason": reason, "by": by}
    _update_rules(home, vid, by, lambda r: r["corrections"].append(c), "add_correction", c)


def add_exclusion(home, vid, row_ref, reason, by):
    _need(reason, by)
    e = {"row_ref": row_ref, "reason": reason, "by": by}
    _update_rules(home, vid, by, lambda r: r["exclusions"].append(e), "add_exclusion", e)


def set_interpretation(home, vid, iid, text, by, label="연구자 해석"):
    if label not in ("연구자 해석", "가설"):
        raise ValueError("라벨은 '연구자 해석' 또는 '가설'")
    it = {"text": text, "by": by, "label": label}
    _update_rules(home, vid, by, lambda r: r.setdefault("interpretations", {}).__setitem__(iid, it),
                  "set_interpretation", {"id": iid, **it})


def propose(home, base_vid, new_vid, by, reason, corrections=(), exclusions=()) -> dict:
    """승인본(또는 초안)에서 정정 초안을 만든다. 측정값 원본은 그대로, 규칙만 추가."""
    _need(reason, by)
    base = get_version(home, base_vid)
    v = create(home, base["experiment_id"], new_vid, base["raw_file_id"], by, rules=base["rules"], parent=base_vid, reason=reason)
    for row_ref, field, to in corrections:
        add_correction(home, new_vid, row_ref, field, to, reason, by)
    for row_ref in exclusions:
        add_exclusion(home, new_vid, row_ref, reason, by)
    return get_version(home, new_vid)


# ---------- 결과·문서 컨텍스트 (결정적) ----------

def hypothetical_rules(base_rules: dict, corrections=(), exclusions=(), reason="가정(저장 안 함)", by="가정") -> dict:
    r = copy.deepcopy(base_rules)
    for row_ref, field, to in corrections:
        r["corrections"].append({"row_ref": row_ref, "field": field, "to": to, "reason": reason, "by": by})
    for row_ref in exclusions:
        r["exclusions"].append({"row_ref": row_ref, "reason": reason, "by": by})
    return r


def context(home, vid, rules: dict | None = None) -> dict:
    """rules를 주면 저장하지 않는 '가정' 컨텍스트(무엇을 고쳐야 하는지 미리 보기용)."""
    v = get_version(home, vid)
    if rules is not None:
        v = {**v, "id": f"{vid}(가정)", "status": "draft", "parent_id": vid, "rules": rules,
             "change_reason": "가정: 저장되지 않은 미리 보기"}
    raw_path = require_raw(home, v["raw_file_id"])
    raw_bytes = raw_path.read_bytes()
    unit = (v["design"].get("response") or {}).get("unit")
    rows = apply_rules(parse_csv(raw_bytes.decode("utf-8-sig")), v["rules"], {unit} if unit else None)
    meta = {"version": v["id"], "raw_sha256": sha256_bytes(raw_bytes), "rules_sha256": sha256_obj(v["rules"])}
    result = analysis.compute(rows, v["design"], meta)
    els = claims.build(result, v["design"], v["schedule"], v["rules"])
    prov = {
        "실험": v["experiment_id"], "버전": v["id"], "상위 버전": v["parent_id"] or "—", "변경 사유": v["change_reason"],
        "작성자": v["created_by"], "원본 파일 ID": v["raw_file_id"], "원본 sha256": meta["raw_sha256"],
        "정제 규칙 sha256": meta["rules_sha256"], "설계 스냅샷 sha256": sha256_obj(v["design"]),
        "진행표 스냅샷 sha256": sha256_obj(v["schedule"]), "결과 객체 sha256": sha256_obj(result),
        "평균 정의": analysis.MEAN_DEFINITION, "labtrace": __version__,
    }
    return {"version": v, "rows": rows, "result": result, "elements": els, "provenance": prov,
            "design_questions": design_mod.check(v["design"]),
            "flat": analysis.flatten(result, v["design"], v["schedule"]["tasks"])}


def outputs(ctx) -> dict[str, bytes]:
    files = {
        "report.html": report.render(ctx).encode("utf-8"),
        "deck.pptx": deck.build(ctx),
        "result.json": (json.dumps(ctx["result"], ensure_ascii=False, indent=2, sort_keys=True) + "\n").encode("utf-8"),
        "elements.json": (json.dumps(ctx["elements"], ensure_ascii=False, indent=2) + "\n").encode("utf-8"),
    }
    if ctx["result"]["complete"]:
        files["figure1.svg"] = figure.svg(ctx["result"]).encode("utf-8")
    return files


def render_draft(home, vid) -> Path:
    ctx = context(home, vid)
    if ctx["version"]["status"] != "draft":
        raise ApprovalError("승인본은 published/ 에 있습니다.")
    if ctx["version"]["parent_id"]:  # 초안에만 상위 버전 대비 재검토 표시
        from .impact import compute
        im = compute(home, ctx["version"]["parent_id"], vid)
        ctx["review_flags"] = {e["id"] for e in im["elements"] if e["status"] != "영향 없음"}
    d = home.path / "drafts" / vid
    d.mkdir(parents=True, exist_ok=True)
    for name, data in outputs(ctx).items():
        (d / name).write_bytes(data)
    return d


def approve(home, vid, by, confirm=False) -> Path:
    """연구자의 승인 행위. confirm=True 가 명시돼야 한다. 승인 즉시 발행(읽기 전용)."""
    if not confirm:
        raise ApprovalError("승인은 연구자의 명시적 확인(--yes)이 필요합니다.")
    if not (by and by.strip()):
        raise ApprovalError("승인자 이름이 필요합니다.")
    v = get_version(home, vid)
    if v["status"] != "draft":
        raise ApprovalError(f"{vid}는 이미 승인됨")
    ver = verify_raw(home, v["raw_file_id"])
    if not ver["ok"]:
        raise ApprovalError(f"{ver['status']}: {ver['reason']}")
    ctx = context(home, vid)
    if ctx["result"]["blocking_count"]:
        raise ApprovalError(f"보류 행 {ctx['result']['blocking_count']}개가 해결되지 않아 승인할 수 없습니다.")
    if not ctx["result"]["complete"]:
        raise ApprovalError("결과가 미확정이라 승인할 수 없습니다.")
    home.x("UPDATE versions SET status='approved', approved_by=?, approved_at=? WHERE id=?", (by, now_iso(), vid))
    out = publish(home, vid)
    home.audit(by, "approve", {"version": vid})
    return out


def publish(home, vid) -> Path:
    ctx = context(home, vid)
    files = outputs(ctx)
    d = home.path / "published" / vid
    if d.exists():
        raise ApprovalError(f"이미 발행됨: {d} (승인본은 덮어쓰지 않음)")
    d.mkdir(parents=True)
    manifest = {"version": vid, "provenance": ctx["provenance"],
                "approved_by": ctx["version"]["approved_by"], "approved_at": ctx["version"]["approved_at"],
                "files": {n: sha256_bytes(b) for n, b in sorted(files.items())}}
    files["manifest.json"] = (json.dumps(manifest, ensure_ascii=False, indent=2, sort_keys=True) + "\n").encode("utf-8")
    for name, data in files.items():
        p = d / name
        p.write_bytes(data)
        os.chmod(p, 0o444)
    os.chmod(d, 0o555)
    home.x("UPDATE versions SET manifest_sha256=? WHERE id=?", (sha256_bytes(files["manifest.json"]), vid))
    return d


def verify_published(home, vid) -> dict:
    v = get_version(home, vid)
    d = home.path / "published" / vid
    mpath = d / "manifest.json"
    if not mpath.exists():
        return {"ok": False, "status": "검증 실패", "reason": "manifest 없음"}
    if sha256_bytes(mpath.read_bytes()) != v["manifest_sha256"]:
        return {"ok": False, "status": "검증 실패", "reason": "manifest가 바뀜"}
    m = json.loads(mpath.read_text("utf-8"))
    bad = [n for n, h in m["files"].items() if not (d / n).exists() or sha256_bytes((d / n).read_bytes()) != h]
    if bad:
        return {"ok": False, "status": "검증 실패", "reason": "승인본 파일 변경/누락: " + ", ".join(bad)}
    return {"ok": True, "status": "검증 통과", "reason": "", "files": m["files"]}


def reproduce(home, vid) -> dict:
    """저장된 원본+규칙+스냅샷으로 다시 생성해 승인본 manifest와 바이트 해시를 비교."""
    v = get_version(home, vid)
    if v["status"] != "approved":
        raise ApprovalError("승인본만 재현 검증 대상입니다.")
    ver = verify_raw(home, v["raw_file_id"])
    if not ver["ok"]:
        return {"ok": False, "status": "검증 실패", "reason": ver["reason"], "files": {}}
    pub = verify_published(home, vid)
    m = json.loads((home.path / "published" / vid / "manifest.json").read_text("utf-8"))
    regen = {n: sha256_bytes(b) for n, b in outputs(context(home, vid)).items()}
    cmp = {n: {"manifest": h, "regenerated": regen.get(n), "match": regen.get(n) == h} for n, h in m["files"].items()}
    ok = pub["ok"] and all(c["match"] for c in cmp.values()) and set(regen) == set(m["files"])
    return {"ok": ok, "status": "재현 일치" if ok else "검증 실패",
            "reason": "" if ok else (pub["reason"] or "재생성 해시 불일치"), "files": cmp}
