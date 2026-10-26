# -*- coding: utf-8 -*-
"""SQLite 本地存储：转换历史、问题清单、设置、模板、看板地址数据。

表结构简单、按需建表；每次操作独立连接，线程安全（GUI 工作线程也能用）。
"""
from __future__ import annotations

import json
import sqlite3
import time
from contextlib import contextmanager
from pathlib import Path

from ..config import loader

SCHEMA = """
CREATE TABLE IF NOT EXISTS projects (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS runs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    project_id INTEGER,
    src_path TEXT NOT NULL,
    out_path TEXT,
    template_id TEXT,
    rows INTEGER DEFAULT 0,
    errors INTEGER DEFAULT 0,
    warnings INTEGER DEFAULT 0,
    elapsed_ms INTEGER DEFAULT 0,
    status TEXT DEFAULT 'ok',
    created_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS issues (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    run_id INTEGER NOT NULL,
    level TEXT,
    code TEXT,
    message TEXT,
    src_row INTEGER,
    field TEXT
);
CREATE TABLE IF NOT EXISTS settings (
    key TEXT PRIMARY KEY,
    value TEXT
);
CREATE TABLE IF NOT EXISTS templates (
    id TEXT PRIMARY KEY,
    name TEXT,
    json TEXT,
    updated_at TEXT
);
CREATE TABLE IF NOT EXISTS kanban_address (
    level TEXT NOT NULL,
    key TEXT NOT NULL,
    code TEXT NOT NULL,
    PRIMARY KEY (level, key)
);
CREATE TABLE IF NOT EXISTS logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    ts TEXT NOT NULL,
    level TEXT,
    logger TEXT,
    message TEXT
);
CREATE INDEX IF NOT EXISTS idx_issues_run ON issues(run_id);
CREATE INDEX IF NOT EXISTS idx_runs_created ON runs(created_at);
"""


def _now() -> str:
    return time.strftime("%Y-%m-%d %H:%M:%S")


class Database:
    def __init__(self, path: str | Path | None = None):
        self.path = Path(path) if path else loader.db_path()
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self.init_schema()

    @contextmanager
    def conn(self):
        c = sqlite3.connect(str(self.path), timeout=10)
        c.row_factory = sqlite3.Row
        try:
            yield c
            c.commit()
        finally:
            c.close()

    def init_schema(self) -> None:
        with self.conn() as c:
            c.executescript(SCHEMA)

    # ---------------- 转换历史
    def save_run(self, result) -> int:
        with self.conn() as c:
            cur = c.execute(
                "INSERT INTO runs(src_path, out_path, template_id, rows, errors, warnings,"
                " elapsed_ms, status, created_at) VALUES(?,?,?,?,?,?,?,?,?)",
                (result.src_path, result.output_path, result.template_id, len(result.rows),
                 len(result.errors), len(result.warnings), result.elapsed_ms,
                 "ok" if result.ok else "error", _now()))
            run_id = int(cur.lastrowid)
            c.executemany(
                "INSERT INTO issues(run_id, level, code, message, src_row, field)"
                " VALUES(?,?,?,?,?,?)",
                [(run_id, i.level, i.code, i.message, i.src_row, i.field) for i in result.issues])
            return run_id

    def list_runs(self, limit: int = 50) -> list[dict]:
        with self.conn() as c:
            rows = c.execute("SELECT * FROM runs ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
            return [dict(r) for r in rows]

    def add_log(self, level: str, logger_name: str, message: str) -> None:
        with self.conn() as c:
            c.execute("INSERT INTO logs(ts, level, logger, message) VALUES(?,?,?,?)",
                      (_now(), level, logger_name, message))

    def list_logs(self, limit: int = 200) -> list[dict]:
        with self.conn() as c:
            rows = c.execute("SELECT * FROM logs ORDER BY id DESC LIMIT ?", (limit,)).fetchall()
            return [dict(r) for r in rows]

    def run_issues(self, run_id: int) -> list[dict]:
        with self.conn() as c:
            rows = c.execute("SELECT * FROM issues WHERE run_id=? ORDER BY id", (run_id,)).fetchall()
            return [dict(r) for r in rows]

    # ---------------- 设置
    def set_setting(self, key: str, value) -> None:
        with self.conn() as c:
            c.execute("INSERT INTO settings(key, value) VALUES(?,?) "
                      "ON CONFLICT(key) DO UPDATE SET value=excluded.value",
                      (key, json.dumps(value, ensure_ascii=False)))

    def get_setting(self, key: str, default=None):
        with self.conn() as c:
            row = c.execute("SELECT value FROM settings WHERE key=?", (key,)).fetchone()
            if not row:
                return default
            try:
                return json.loads(row["value"])
            except Exception:
                return row["value"]

    # ---------------- 自定义模板
    def save_template(self, tid: str, name: str, data: dict) -> None:
        with self.conn() as c:
            c.execute("INSERT INTO templates(id, name, json, updated_at) VALUES(?,?,?,?) "
                      "ON CONFLICT(id) DO UPDATE SET name=excluded.name, json=excluded.json,"
                      " updated_at=excluded.updated_at",
                      (tid, name, json.dumps(data, ensure_ascii=False), _now()))

    def list_custom_templates(self) -> list[dict]:
        with self.conn() as c:
            rows = c.execute("SELECT id, name, updated_at FROM templates ORDER BY id").fetchall()
            return [dict(r) for r in rows]

    def get_custom_template(self, tid: str) -> dict | None:
        with self.conn() as c:
            row = c.execute("SELECT json FROM templates WHERE id=?", (tid,)).fetchone()
            return json.loads(row["json"]) if row else None

    # ---------------- 看板地址数据
    def import_kanban_address(self, items: list[dict]) -> int:
        """items: [{level, key, code}, ...]"""
        with self.conn() as c:
            c.executemany("INSERT INTO kanban_address(level, key, code) VALUES(?,?,?) "
                          "ON CONFLICT(level, key) DO UPDATE SET code=excluded.code",
                          [(str(i["level"]), str(i["key"]), str(i["code"])) for i in items])
        return len(items)

    def kanban_lookup(self, level: str, key: str) -> str | None:
        with self.conn() as c:
            row = c.execute("SELECT code FROM kanban_address WHERE level=? AND key=?",
                            (str(level), str(key))).fetchone()
            return row["code"] if row else None

    def kanban_map(self) -> dict[tuple[str, str], str]:
        """一次性载入看板地址；转换线程用内存字典，避免逐条开 SQLite。"""
        with self.conn() as c:
            rows = c.execute("SELECT level, key, code FROM kanban_address").fetchall()
        return {(str(r["level"]), str(r["key"])): str(r["code"]) for r in rows}

    def kanban_count(self) -> int:
        with self.conn() as c:
            row = c.execute("SELECT COUNT(*) AS n FROM kanban_address").fetchone()
            return int(row["n"])
