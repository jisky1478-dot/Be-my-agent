"""원본 반입과 무결성 검증. 원본은 해시 이름으로 복사해 읽기 전용(0444)으로 둔다."""
from __future__ import annotations

import os
import shutil
from pathlib import Path

from .util import now_iso, sha256_file


class VerificationError(Exception):
    pass


def import_raw(home, src, by: str) -> str:
    src = Path(src)
    digest = sha256_file(src)
    raw_id = "raw-" + digest[:12]
    if home.one("SELECT id FROM raw_files WHERE id=?", (raw_id,)):
        return raw_id
    dest = home.path / "raw" / f"{digest}.csv"
    if not dest.exists():
        shutil.copyfile(src, dest)
        os.chmod(dest, 0o444)
    home.x("INSERT INTO raw_files VALUES(?,?,?,?,?,?,?)",
           (raw_id, src.name, digest, str(dest.relative_to(home.path)), dest.stat().st_size, now_iso(), by))
    home.audit(by, "import_raw", {"raw_id": raw_id, "filename": src.name, "sha256": digest})
    return raw_id


def verify_raw(home, raw_id: str) -> dict:
    """반환: {ok, status('검증 통과'|'검증 실패'), reason, sha256, path}"""
    row = home.one("SELECT * FROM raw_files WHERE id=?", (raw_id,))
    if row is None:
        return {"ok": False, "status": "검증 실패", "reason": f"원본 기록 없음: {raw_id}"}
    path = home.path / row["stored_path"]
    if not path.exists():
        return {"ok": False, "status": "검증 실패", "reason": f"원본 파일이 없어짐: {row['stored_path']}",
                "sha256": row["sha256"], "path": str(path)}
    actual = sha256_file(path)
    if actual != row["sha256"]:
        return {"ok": False, "status": "검증 실패",
                "reason": f"원본 파일 내용이 바뀜 (기록 {row['sha256'][:12]}… ≠ 현재 {actual[:12]}…)",
                "sha256": row["sha256"], "path": str(path)}
    return {"ok": True, "status": "검증 통과", "reason": "", "sha256": row["sha256"], "path": str(path)}


def require_raw(home, raw_id: str) -> Path:
    v = verify_raw(home, raw_id)
    if not v["ok"]:
        raise VerificationError(f"{v['status']}: {v['reason']}")
    return Path(v["path"])
