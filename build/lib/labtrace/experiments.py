"""실험(experiment) 목록. 한 연구자의 여러 실험 자료를 한 홈에서 찾기 위해."""
from __future__ import annotations

from .util import now_iso


def ensure(home, exp: str, title: str | None = None, owner: str | None = None):
    if not exp or "/" in exp or exp.startswith("."):
        raise ValueError(f"실험 ID가 올바르지 않음: {exp!r}")
    r = home.one("SELECT * FROM experiments WHERE id=?", (exp,))
    if r is None:
        home.x("INSERT INTO experiments VALUES(?,?,?,?)", (exp, title or exp, owner, now_iso()))
    elif title and r["title"] != title:
        home.x("UPDATE experiments SET title=? WHERE id=?", (title, exp))


def list_experiments(home) -> list[dict]:
    return [dict(r) for r in home.q("SELECT * FROM experiments ORDER BY created_at, id")]


def get(home, exp: str) -> dict:
    r = home.one("SELECT * FROM experiments WHERE id=?", (exp,))
    if r is None:
        raise KeyError(f"실험 없음: {exp}")
    return dict(r)
