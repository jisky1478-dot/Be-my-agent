"""진행표와 앱 내부 알림.

- 예정(planned_*)과 실제(actual_*)는 다른 필드. 기한 경과는 완료가 아니다.
- 알림 조건: 회의(kind=meeting)의 선행 작업이 미완료/미승인이고,
  (a) 선행 작업 예정 종료일이 지났거나 (b) 회의까지 LEAD_DAYS일 이내일 때만.
- dedupe_key = 회의ID:선행ID:선행예정종료:회의일 → 재실행해도 중복 생성 없음.
  기한이 바뀌거나 완료되면 기존 키는 더 이상 생성되지 않으므로 '낡은 알림'으로 해제.
"""
from __future__ import annotations

import json
from datetime import date

from .util import now_iso, today

STATUSES = ["대기", "진행", "완료", "보류"]
LEAD_DAYS = 3
FIELDS = ["id", "name", "assignee", "planned_start", "planned_end", "actual_start", "actual_end",
          "status", "deviation", "predecessors", "kind"]


def load_tasks(home, tasks: list[dict]):
    for i, t in enumerate(tasks):
        if t.get("status") not in STATUSES:
            raise ValueError(f"상태는 {STATUSES} 중 하나: {t.get('status')}")
        home.x("INSERT OR REPLACE INTO tasks VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
               (t["id"], t["name"], t.get("assignee"), t.get("planned_start"), t.get("planned_end"),
                t.get("actual_start"), t.get("actual_end"), t["status"], t.get("deviation") or "",
                json.dumps(t.get("predecessors", [])), t.get("kind", "work"), i))


def list_tasks(home) -> list[dict]:
    out = []
    for r in home.q("SELECT * FROM tasks ORDER BY ord, id"):
        d = {k: r[k] for k in FIELDS}
        d["predecessors"] = json.loads(d["predecessors"])
        out.append(d)
    return out


def update_task(home, task_id: str, by: str, **changes):
    t = home.one("SELECT * FROM tasks WHERE id=?", (task_id,))
    if t is None:
        raise KeyError(task_id)
    if "status" in changes and changes["status"] not in STATUSES:
        raise ValueError(changes["status"])
    for k, v in changes.items():
        if k not in FIELDS or k == "id":
            raise KeyError(k)
        home.x(f"UPDATE tasks SET {k}=? WHERE id=?", (v, task_id))
    home.audit(by, "update_task", {"id": task_id, **changes})


def overdue(t: dict, on: date | None = None) -> bool:
    on = on or today()
    return t["status"] != "완료" and bool(t["planned_end"]) and date.fromisoformat(t["planned_end"]) < on


def display_status(t: dict, on: date | None = None) -> str:
    return t["status"] + (" (기한 경과)" if overdue(t, on) else "")


def _wanted(tasks: list[dict], on: date) -> dict[str, str]:
    by_id = {t["id"]: t for t in tasks}
    wanted = {}
    for m in tasks:
        if m["kind"] != "meeting" or m["status"] == "완료" or not m["planned_end"]:
            continue
        mdate = date.fromisoformat(m["planned_end"])
        for pid in m["predecessors"]:
            p = by_id.get(pid)
            if p is None or p["status"] == "완료":
                continue
            p_overdue = overdue(p, on)
            near = 0 <= (mdate - on).days <= LEAD_DAYS
            if not (p_overdue or near):
                continue
            key = f"{m['id']}:{p['id']}:{p['planned_end']}:{m['planned_end']}"
            why = "예정 종료일 경과" if p_overdue else f"회의까지 {(mdate - on).days}일"
            label = "미승인" if p["kind"] == "approval" else "미완료"
            wanted[key] = (f"[{m['name']} {m['planned_end']}] 선행 작업 '{p['name']}'({p['id']}) {label} — {why}. "
                           f"담당: {p['assignee']}")
    return wanted


def run_notifications(home, on: date | None = None) -> dict:
    on = on or today()
    wanted = _wanted(list_tasks(home), on)
    created, resolved = [], []
    for key, msg in wanted.items():
        cur = home.x("INSERT OR IGNORE INTO notifications(dedupe_key,message,created_at) VALUES(?,?,?)",
                     (key, msg, now_iso()))
        if cur.rowcount:
            created.append(key)
        else:  # 해제된 뒤 같은 조건이 다시 생기면 재개
            home.x("UPDATE notifications SET resolved_at=NULL, resolve_reason=NULL WHERE dedupe_key=? AND resolved_at IS NOT NULL", (key,))
    for r in home.q("SELECT dedupe_key FROM notifications WHERE resolved_at IS NULL"):
        if r["dedupe_key"] not in wanted:
            home.x("UPDATE notifications SET resolved_at=?, resolve_reason=? WHERE dedupe_key=?",
                   (now_iso(), "조건 해소(완료 또는 기한 변경)", r["dedupe_key"]))
            resolved.append(r["dedupe_key"])
    return {"created": created, "resolved": resolved, "open": open_notifications(home)}


def open_notifications(home) -> list[dict]:
    return [dict(r) for r in home.q("SELECT * FROM notifications WHERE resolved_at IS NULL ORDER BY id")]
