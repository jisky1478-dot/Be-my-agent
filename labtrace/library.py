"""자료함: 화면에 끌어다 놓은 파일을 이 PC 안의 labtrace 홈(library/)에 '복사'해 두고 바로 색인한다.

원칙
- 원본 파일은 건드리지 않는다(브라우저가 보낸 내용을 복사본으로 저장).
- 저장 위치: <홈>/library/<실험 ID 또는 '미분류'>/<끌어다 놓은 폴더 구조>.
- 같은 이름·같은 내용이면 다시 저장하지 않는다(이미 있음). 같은 이름·다른 내용이면 '이름 (2).xlsx'로 따로 저장해 둘 다 남긴다.
- 지원 형식(.xlsx/.xlsm/.pptx/.pdf)만 받는다. 그 외는 이유와 함께 거절(숨기지 않음).
- 경로 조작(.., 절대 경로, 드라이브 문자)은 막는다.
"""
from __future__ import annotations

import hashlib
import os
import re
import threading
from pathlib import Path, PurePosixPath

from . import folder_index

MAX_BYTES = 300 * 1024 * 1024
UNSORTED = "미분류"
_BAD = re.compile(r'[<>:"|?*\x00-\x1f]')
# 여러 파일을 동시에 받아도(네트워크 전송은 병렬) 저장·색인은 한 번에 하나씩: 같은 이름 충돌·자료함 등록 경쟁을 막는다.
# 색인은 CPU 작업이라 병렬로 돌려도 빨라지지 않는다(GIL) — 병렬의 이득은 '전송 대기'를 겹치는 데서 나온다.
_STORE_LOCK = threading.Lock()


def lib_dir(home) -> Path:
    d = home.path / "library"
    d.mkdir(exist_ok=True)
    return d


def _safe_rel(relpath: str) -> Path:
    rel = relpath.replace("\\", "/").lstrip("/")
    parts = [p for p in PurePosixPath(rel).parts if p not in ("", ".")]
    if not parts or any(p == ".." for p in parts) or re.match(r"^[A-Za-z]:", parts[0]):
        raise ValueError(f"허용되지 않는 파일 경로: {relpath}")
    parts = [_BAD.sub("_", p).strip().rstrip(".") or "_" for p in parts]
    return Path(*parts)


def _exp_folder(exp: str | None) -> str:
    if not exp:
        return UNSORTED
    if not re.fullmatch(r"[\w\-]+", exp):
        raise ValueError(f"실험 ID 형식이 올바르지 않습니다: {exp}")
    return exp


def store_upload(home, relpath: str, data: bytes, mtime: float | None = None, exp: str | None = None) -> dict:
    """반환: {status: 추가됨|이미 있음|이름 바꿔 추가됨|미지원|읽기 실패, file, message, chunks}"""
    rel = _safe_rel(relpath)
    name = rel.name
    ext = rel.suffix.lower()
    if name.startswith("~$"):
        return {"status": "건너뜀", "file": str(rel), "message": "Office 임시 잠금 파일"}
    if ext not in folder_index.SUPPORTED:
        why = folder_index.KNOWN_UNSUPPORTED.get(ext, "엑셀(.xlsx)·PPT(.pptx)·PDF만 추가할 수 있습니다")
        return {"status": "미지원", "file": str(rel), "message": why}
    if len(data) > MAX_BYTES:
        return {"status": "미지원", "file": str(rel), "message": f"파일이 너무 큽니다(최대 {MAX_BYTES // 2**20} MB)"}
    folder = _exp_folder(exp)
    digest = hashlib.sha256(data).hexdigest()
    with _STORE_LOCK:
        r = _store_locked(home, rel, data, digest, folder, mtime)
    if r.get("kind") == "PPT" and r.get("file_id"):
        try:   # 원본 모양 미리 보기를 위해 백그라운드에서 미리 변환(업로드 응답은 기다리지 않음)
            from . import render
            render.start(home, Path(r.pop("full")), digest)
        except Exception:
            pass
    r.pop("full", None)
    r.pop("kind", None)
    return r


def _store_locked(home, rel: Path, data: bytes, digest: str, folder: str, mtime: float | None) -> dict:
    root = lib_dir(home) / folder
    root.mkdir(parents=True, exist_ok=True)
    dest = root / rel
    dest.parent.mkdir(parents=True, exist_ok=True)
    status = "추가됨"
    if dest.exists():
        if hashlib.sha256(dest.read_bytes()).hexdigest() == digest:
            status = "이미 있음"
        else:
            k = 2
            while True:
                cand = dest.with_name(f"{dest.stem} ({k}){dest.suffix}")
                if not cand.exists() or hashlib.sha256(cand.read_bytes()).hexdigest() == digest:
                    break
                k += 1
            status = "이미 있음" if cand.exists() else "이름 바꿔 추가됨"
            dest = cand
    if status != "이미 있음":
        tmp = dest.with_name(dest.name + ".part")
        tmp.write_bytes(data)
        os.replace(tmp, dest)
        if mtime:
            try:
                os.utime(dest, (mtime, mtime))
            except (OSError, OverflowError, ValueError):
                pass
    sid = folder_index.add_source(home, root, None if folder == UNSORTED else folder, managed=True)
    folder_index.index_file(home, sid, dest)   # 방금 넣은 파일만 색인(폴더 전체를 다시 훑지 않음)
    relp = dest.relative_to(root).as_posix()
    f = home.one("SELECT id, status, message, n_chunks FROM ext_files WHERE source_id=? AND relpath=?", (sid, relp))
    if f and f["status"] == folder_index.NO_TEXT:
        return {"status": "글자 없음", "file": relp, "message": f["message"] or "", "file_id": f["id"]}
    if f and f["status"] != "색인됨":
        return {"status": "읽기 실패", "file": relp, "message": f["message"] or "", "file_id": f["id"]}
    return {"status": status, "file": relp, "message": "", "chunks": f["n_chunks"] if f else 0,
            "file_id": f["id"] if f else None, "folder": folder, "kind": folder_index.SUPPORTED.get(dest.suffix.lower()),
            "full": str(dest)}


def recent(home, limit: int = 30) -> list[dict]:
    folder_index.init(home)
    rows = home.q("SELECT f.*, s.path AS root, s.experiment_id FROM ext_files f JOIN sources s ON s.id=f.source_id "
                  "WHERE f.status='색인됨' ORDER BY f.scanned_at DESC, f.id DESC LIMIT ?", (limit,))
    return [dict(r) for r in rows]


def stats(home) -> dict:
    folder_index.init(home)
    r = home.one("SELECT COUNT(*) AS n, SUM(CASE WHEN status='색인됨' THEN 1 ELSE 0 END) AS ok, MAX(scanned_at) AS last "
                 "FROM ext_files WHERE status!='삭제됨'")
    return {"files": r["n"] or 0, "indexed": r["ok"] or 0, "last": r["last"], "library": str(lib_dir(home))}


def file_record(home, file_id: int) -> dict | None:
    folder_index.init(home)
    r = home.one("SELECT f.*, s.path AS root, s.experiment_id FROM ext_files f JOIN sources s ON s.id=f.source_id WHERE f.id=?",
                 (int(file_id),))
    if not r:
        return None
    d = dict(r)
    d["full"] = str(Path(d["root"]) / d["relpath"])
    return d
