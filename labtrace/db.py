"""SQLite 저장소. 홈 디렉터리 구조:
  <home>/labtrace.db
  <home>/raw/<sha256>.csv      읽기 전용 원본 사본
  <home>/published/<version>/  승인본 산출물(읽기 전용)
  <home>/drafts/<version>/     초안 산출물(덮어쓰기 가능)
  <home>/briefs/               즉시 정리 결과(.md/.html)
한 홈에 여러 실험(experiment)을 둔다. 버전 ID는 홈 전체에서 고유.
"""
from __future__ import annotations

import json
import sqlite3
import threading
from pathlib import Path

SCHEMA = """
CREATE TABLE IF NOT EXISTS raw_files(
  id TEXT PRIMARY KEY, filename TEXT, sha256 TEXT, stored_path TEXT, size INTEGER, imported_at TEXT, imported_by TEXT);
CREATE TABLE IF NOT EXISTS experiments(id TEXT PRIMARY KEY, title TEXT, owner TEXT, created_at TEXT);
CREATE TABLE IF NOT EXISTS design(experiment_id TEXT PRIMARY KEY, json TEXT, updated_at TEXT);
CREATE TABLE IF NOT EXISTS versions(
  id TEXT PRIMARY KEY, experiment_id TEXT, parent_id TEXT, raw_file_id TEXT, rules_json TEXT, design_json TEXT, schedule_json TEXT,
  status TEXT, created_by TEXT, created_at TEXT, change_reason TEXT,
  approved_by TEXT, approved_at TEXT, manifest_sha256 TEXT);
CREATE TABLE IF NOT EXISTS tasks(
  experiment_id TEXT, id TEXT, name TEXT, assignee TEXT, planned_start TEXT, planned_end TEXT,
  actual_start TEXT, actual_end TEXT, status TEXT, deviation TEXT, predecessors TEXT, kind TEXT, ord INTEGER, PRIMARY KEY(experiment_id, id));
CREATE TABLE IF NOT EXISTS notifications(
  id INTEGER PRIMARY KEY AUTOINCREMENT, dedupe_key TEXT UNIQUE, message TEXT, created_at TEXT, resolved_at TEXT, resolve_reason TEXT);
CREATE TABLE IF NOT EXISTS audit_log(
  id INTEGER PRIMARY KEY AUTOINCREMENT, at TEXT, actor TEXT, action TEXT, detail TEXT);
"""


class Home:
    def __init__(self, path):
        self.path = Path(path).resolve()
        self.path.mkdir(parents=True, exist_ok=True)
        for sub in ("raw", "published", "drafts", "briefs"):
            (self.path / sub).mkdir(exist_ok=True)
        self._lock = threading.RLock()
        self.conn = sqlite3.connect(self.path / "labtrace.db", check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        with self._lock:
            self.conn.executescript(SCHEMA)
            from .folder_index import SCHEMA as FOLDER_SCHEMA
            self.conn.executescript(FOLDER_SCHEMA)
            self.conn.commit()

    def q(self, sql, args=()):
        with self._lock:
            return self.conn.execute(sql, args).fetchall()

    def one(self, sql, args=()):
        with self._lock:
            return self.conn.execute(sql, args).fetchone()

    def x(self, sql, args=()):
        with self._lock:
            cur = self.conn.execute(sql, args)
            self.conn.commit()
            return cur

    def audit(self, actor, action, detail):
        from .util import now_iso
        self.x("INSERT INTO audit_log(at,actor,action,detail) VALUES(?,?,?,?)",
               (now_iso(), actor, action, json.dumps(detail, ensure_ascii=False)))
