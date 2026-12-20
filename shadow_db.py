# -*- coding: utf-8 -*-
"""B1.1 影子索引库（最小闭环）：每个项目目录下放一个 ``<项目名>.db``。

本模块是 Phase B1 的第一段，定位是**影子库**：
  * 开关 ``settings.sqlite_truth`` 默认 ``off`` → 本模块完全不介入，
    不建目录、不建文件、不开连接（对 v4.8 零副作用）。
  * 开关 ``on`` → 台账 xlsx 照旧写（正本），同一次落盘里再写一份结构化 db；
    读取仍走 xlsx（``core.read_records`` 不碰本模块），db 只被校验器读。

设计依据：``docs/PhaseB1_sqlite设计_v2.md`` 第 1、2 节。
与 v2 第 2 节 schema 的两处差异（骨架版按真实 record 字段补齐，B1.2 前需主队确认）：
  * 补 ``issue``（台账 G 列「问题及解决办法」）与 ``tomorrow_shift``（明日是否倒班），
    否则 L2 全字段比对会永远差这两列。
  * ``stage`` / ``business`` / ``extra_day`` 三张表先建表留空：
    meta 里对应的键名尚未定型，等 B1.2 迁移时按实际 meta.json 结构填。

sqlite 参数按 v2 第 1 节：WAL + synchronous=NORMAL + foreign_keys=ON。
连接策略：骨架版用「每次调用开关一次短连接」，项目级 RLock 串行化；
B1.2 换成每项目一条持久连接（``check_same_thread=False``）。
"""
from __future__ import annotations

import datetime as dt
import hashlib
import json
import os
import sqlite3
import threading
from pathlib import Path

SCHEMA_VERSION = 1

DB_SUFFIX = ".db"
DEFAULT_MODE = "off"
MODES = ("off", "on", "degraded")
MODE_SETTING = "sqlite_truth"
ENV_OVERRIDE = "DAILY_REPORT_SQLITE_TRUTH"   # 给测试/灰度用，优先级高于 settings

_HERE = Path(__file__).resolve().parent
_DEFAULT_PROJECTS = _HERE / "data" / "projects"

_LOCKS: dict[str, threading.RLock] = {}
_LOCKS_GUARD = threading.Lock()


# --------------------------------------------------------------------------
# 开关
# --------------------------------------------------------------------------
def mode() -> str:
    """当前模式：``off`` / ``on`` / ``degraded``，默认 off。"""
    env = os.environ.get(ENV_OVERRIDE, "").strip().lower()
    if env in MODES:
        return env
    try:
        import settings as _settings          # noqa: PLC0415 - 允许缺文件
        raw = _settings.load().get(MODE_SETTING, DEFAULT_MODE)
    except Exception:                          # noqa: BLE001
        raw = DEFAULT_MODE
    value = str(raw or "").strip().lower()
    return value if value in MODES else DEFAULT_MODE


def enabled() -> bool:
    """影子库是否要写（``degraded`` 表示曾自动降级 → 不写）。"""
    return mode() == "on"


# --------------------------------------------------------------------------
# 路径
# --------------------------------------------------------------------------
def projects_dir() -> Path:
    raw = os.environ.get("DAILY_REPORT_PROJECTS", "").strip()
    return Path(raw) if raw else _DEFAULT_PROJECTS


def db_path(project: str, root: Path | None = None) -> Path:
    # 项目目录名必须与 core.safe_name 一致（含 / * ? 等特殊字符的项目名会被安全化），
    # 否则影子库会落到嵌套路径或非法文件名上；safe_name 幂等，传已安全化的名字也一样。
    folder = project
    try:
        import core as _core
        folder = _core.safe_name(project)
    except Exception:          # noqa: BLE001 - 独立使用/循环导入时退回原名
        folder = str(project or "")
    return Path(root or projects_dir()) / folder / f"{folder}{DB_SUFFIX}"


def _lock_for(path: Path) -> threading.RLock:
    key = str(path).lower()
    with _LOCKS_GUARD:
        lock = _LOCKS.get(key)
        if lock is None:
            lock = _LOCKS[key] = threading.RLock()
        return lock


# --------------------------------------------------------------------------
# schema
# --------------------------------------------------------------------------
SCHEMA_SQL = """
CREATE TABLE IF NOT EXISTS meta (
  key   TEXT PRIMARY KEY,
  value TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS record (
  date           TEXT PRIMARY KEY,
  stage          TEXT NOT NULL DEFAULT '',
  daily          TEXT NOT NULL DEFAULT '',
  tomorrow       TEXT NOT NULL DEFAULT '',
  issue          TEXT NOT NULL DEFAULT '',
  done           TEXT NOT NULL DEFAULT '',
  rest           INTEGER NOT NULL DEFAULT 0,
  shift          INTEGER NOT NULL DEFAULT 0,
  tomorrow_shift INTEGER NOT NULL DEFAULT 0,
  day_names      TEXT NOT NULL DEFAULT '[]',
  night_names    TEXT NOT NULL DEFAULT '[]',
  tomorrow_day   TEXT NOT NULL DEFAULT '[]',
  tomorrow_night TEXT NOT NULL DEFAULT '[]',
  updated_at     TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS stage (
  seq  INTEGER PRIMARY KEY,
  name TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS business (
  seq           INTEGER PRIMARY KEY,
  business      TEXT NOT NULL DEFAULT '',
  progress      TEXT NOT NULL DEFAULT '',
  remaining     TEXT NOT NULL DEFAULT '',
  issue         TEXT NOT NULL DEFAULT '',
  plan_finish   TEXT NOT NULL DEFAULT '',
  actual_finish TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS extra_day (
  seq      INTEGER PRIMARY KEY,
  stage    TEXT NOT NULL DEFAULT '',
  business TEXT NOT NULL DEFAULT '',
  days     REAL NOT NULL DEFAULT 0
);
CREATE TABLE IF NOT EXISTS sync_state (
  key   TEXT PRIMARY KEY,
  value TEXT
);
CREATE TABLE IF NOT EXISTS schema_meta (
  key   TEXT PRIMARY KEY,
  value TEXT NOT NULL
);
"""

# 主队裁定 1（2026-12-14）：三张表先预留但必须显式标注「预留未启用」，
# L2 校验器遇到要跳过并打印跳过项，既不许报红也不许静默跳过。
RESERVED_TABLES = {
    "stage": "预留未启用：B1.2 起从 meta 阶段汇总迁入",
    "business": "预留未启用：B1.2 起从 meta 业务完成情况迁入",
    "extra_day": "预留未启用：B1.2 起从 meta 计划外人天迁入",
}

RECORD_COLUMNS = ("date", "stage", "daily", "tomorrow", "issue", "done", "rest",
                  "shift", "tomorrow_shift", "day_names", "night_names",
                  "tomorrow_day", "tomorrow_night", "updated_at")
LIST_FIELDS = ("day_names", "night_names", "tomorrow_day", "tomorrow_night")
TEXT_FIELDS = ("stage", "daily", "tomorrow", "issue", "done")
BOOL_FIELDS = ("rest", "shift", "tomorrow_shift")


def _connect(path: Path) -> sqlite3.Connection:
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(path), timeout=10.0, check_same_thread=False)
    try:
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA synchronous=NORMAL")
        conn.execute("PRAGMA foreign_keys=ON")
    except Exception:
        # 坏库/非数据库文件：PRAGMA 失败时立刻关掉连接，避免句柄泄漏锁住 db 文件
        conn.close()
        raise
    return conn


def ensure_schema(conn: sqlite3.Connection) -> None:
    conn.executescript(SCHEMA_SQL)
    current = conn.execute("PRAGMA user_version").fetchone()[0]
    if current != SCHEMA_VERSION:
        conn.execute(f"PRAGMA user_version={SCHEMA_VERSION}")
        conn.commit()


# --------------------------------------------------------------------------
# 规范化：把内存 record 折成与 xlsx 同构的纯数据类型
# --------------------------------------------------------------------------
def _iso(value) -> str:
    if isinstance(value, dt.datetime):
        return value.date().isoformat()
    if isinstance(value, dt.date):
        return value.isoformat()
    return str(value or "").strip()


def normalize_record(rec: dict) -> dict:
    """record → db 行（字段顺序无关，缺失字段按 schema 默认值补齐）。"""
    item = {"date": _iso(rec.get("date"))}
    for field in TEXT_FIELDS:
        item[field] = str(rec.get(field) or "")
    for field in BOOL_FIELDS:
        item[field] = 1 if rec.get(field) else 0
    for field in LIST_FIELDS:
        names = rec.get(field) or []
        if isinstance(names, str):
            names = [n for n in names.replace("、", " ").split() if n]
        item[field] = [str(n) for n in names if str(n).strip()]
    return item


def _row_tuple(item: dict, updated_at: str) -> tuple:
    row = [item["date"]]
    for field in TEXT_FIELDS:
        row.append(item[field])
    for field in BOOL_FIELDS:
        row.append(item[field])
    for field in LIST_FIELDS:
        row.append(json.dumps(item[field], ensure_ascii=False))
    row.append(updated_at)
    return tuple(row)


def digest_records(records: list[dict]) -> str:
    """内容指纹：规范化后逐条序列化再 sha256（与 xlsx 侧回读算出的指纹可比）。"""
    items = sorted((normalize_record(r) for r in records), key=lambda r: r["date"])
    payload = json.dumps(items, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


# --------------------------------------------------------------------------
# 写（影子）
# --------------------------------------------------------------------------
def sync_project(project: str, records: list[dict], meta: dict | None = None,
                 root: Path | None = None) -> dict:
    """把一批记录整表镜像进 ``<项目名>.db``（事务内 DELETE + INSERT，幂等）。

    返回 ``{"rows": n, "digest": ..., "path": ..., "schema_version": 1}``。
    调用方必须自己兜异常——影子写入失败不能影响台账正本。
    """
    path = db_path(project, root)
    items = sorted((normalize_record(r) for r in records), key=lambda r: r["date"])
    updated_at = dt.datetime.now().isoformat(timespec="seconds")
    digest = digest_records(records)
    with _lock_for(path):
        conn = _connect(path)
        try:
            conn.commit()                      # 关掉隐式事务，下面自己控
            ensure_schema(conn)
            with conn:                         # 单事务：要么全进要么全不进
                conn.execute("DELETE FROM record")
                conn.executemany(
                    f"INSERT INTO record ({','.join(RECORD_COLUMNS)}) "
                    f"VALUES ({','.join('?' * len(RECORD_COLUMNS))})",
                    [_row_tuple(item, updated_at) for item in items],
                )
                conn.execute("DELETE FROM meta")
                for key, value in (meta or {}).items():
                    conn.execute("INSERT INTO meta (key, value) VALUES (?, ?)",
                                 (str(key), json.dumps(value, ensure_ascii=False, default=str)))
                for key, value in (("schema_version", SCHEMA_VERSION),
                                   ("record_count", len(items)),
                                   ("digest", digest),
                                   ("last_sync_at", updated_at),
                                   ("first_date", items[0]["date"] if items else ""),
                                   ("last_date", items[-1]["date"] if items else "")):
                    conn.execute("INSERT OR REPLACE INTO sync_state (key, value) VALUES (?, ?)",
                                 (key, json.dumps(value, ensure_ascii=False)))
                for table, note in RESERVED_TABLES.items():
                    conn.execute("INSERT OR REPLACE INTO schema_meta (key, value) VALUES (?, ?)",
                                 (f"table:{table}", json.dumps(
                                     {"status": "reserved", "note": note}, ensure_ascii=False)))
                conn.execute("INSERT OR REPLACE INTO schema_meta (key, value) VALUES (?, ?)",
                             ("record_fields", json.dumps(list(RECORD_COLUMNS), ensure_ascii=False)))
            rows = conn.execute("SELECT COUNT(*) FROM record").fetchone()[0]
        finally:
            conn.close()
    return {"rows": rows, "digest": digest, "path": str(path),
            "schema_version": SCHEMA_VERSION}


# --------------------------------------------------------------------------
# 读（校验器 / 将来 B1.2 的读取源）
# --------------------------------------------------------------------------
def read_records(project: str, root: Path | None = None) -> list[dict]:
    """从 db 读回记录，结构与 ``ledger.read_workbook`` 返回的 list[dict] 同构。"""
    path = db_path(project, root)
    if not path.exists():
        raise FileNotFoundError(str(path))
    conn = _connect(path)
    try:
        rows = conn.execute(
            f"SELECT {','.join(RECORD_COLUMNS)} FROM record ORDER BY date"
        ).fetchall()
    finally:
        conn.close()
    records = []
    for row in rows:
        raw = dict(zip(RECORD_COLUMNS, row))
        rec = {"date": dt.date.fromisoformat(raw["date"])}
        for field in TEXT_FIELDS:
            rec[field] = raw[field]
        for field in BOOL_FIELDS:
            rec[field] = bool(raw[field])
        for field in LIST_FIELDS:
            try:
                rec[field] = list(json.loads(raw[field] or "[]"))
            except ValueError:
                rec[field] = []
        records.append(rec)
    return records


def read_row(project: str, date: str, root: Path | None = None) -> dict | None:
    for rec in read_records(project, root):
        if rec["date"].isoformat() == date:
            return rec
    return None


def stats(project: str, root: Path | None = None) -> dict:
    """库状态：存在性、行数、schema、sync_state 全量。"""
    path = db_path(project, root)
    info = {"path": str(path), "exists": path.exists(), "mode": mode()}
    if not info["exists"]:
        return info
    conn = _connect(path)
    try:
        info["schema_version"] = conn.execute("PRAGMA user_version").fetchone()[0]
        info["rows"] = conn.execute("SELECT COUNT(*) FROM record").fetchone()[0]
        info["integrity"] = conn.execute("PRAGMA quick_check").fetchone()[0]
        info["sync_state"] = _state_map(conn)
        info["schema_meta"] = {
            key: (json.loads(value) if _is_json(value) else value)
            for key, value in conn.execute("SELECT key, value FROM schema_meta").fetchall()
        }
    finally:
        conn.close()
    return info


def _is_json(text) -> bool:
    try:
        json.loads(text)
        return True
    except (TypeError, ValueError):
        return False


def _state_map(conn: sqlite3.Connection) -> dict:
    state = {}
    for key, value in conn.execute("SELECT key, value FROM sync_state").fetchall():
        try:
            state[key] = json.loads(value) if value else None
        except ValueError:
            state[key] = value
    return state


L2_HISTORY = 10          # 归一化次数只留最近 10 次，用来算「历史均值」判漂移


def record_l2(project: str, *, passed: bool, normalized_total: int,
              by_kind: dict | None = None, root: Path | None = None,
              now: str | None = None) -> dict:
    """把一次 L2 比对结果累计进 ``sync_state``（主队裁定 2：计数可审计、可判漂移）。

    累计项：``l2_run_count`` / ``l2_pass_count``（归一化后零差异才计通过）/
    ``l2_normalized_total`` / ``l2_normalized_kinds``（分类别）/ ``l2_normalized_history``。
    门槛收紧（主队 q6 复核 2026-12-14）：``l2_pass_count`` 同一项目同一自然日最多 +1
    （用 ``l2_last_pass_date`` 记最近计过通过的自然日）；同日重复通过只照记 run/last_at/
    last_passed，不重复累加 pass。``now`` 仅供测试注入日期（ISO 字符串），默认当前时间。
    告警：本次归一化次数 > 历史均值 2 倍 → ``l2_alarm=1``（格式漂移信号）。
    """
    path = db_path(project, root)
    if not path.exists():
        return {"recorded": False, "reason": "no-db"}
    with _lock_for(path):
        conn = _connect(path)
        try:
            ensure_schema(conn)
            state = _state_map(conn)
            history = [v for v in (state.get("l2_normalized_history") or [])
                       if isinstance(v, (int, float))][-L2_HISTORY:]
            baseline = (sum(history) / len(history)) if history else None
            stamp = str(now or dt.datetime.now().isoformat(timespec="seconds"))
            day = stamp[:10]
            last_pass_date = str(state.get("l2_last_pass_date") or "")
            pass_counted = bool(passed) and last_pass_date != day
            runs = int(state.get("l2_run_count") or 0) + 1
            passes = int(state.get("l2_pass_count") or 0) + (1 if pass_counted else 0)
            if pass_counted:
                last_pass_date = day
            total = int(state.get("l2_normalized_total") or 0) + int(normalized_total)
            kinds = dict(state.get("l2_normalized_kinds") or {})
            for kind, count in (by_kind or {}).items():
                kinds[kind] = int(kinds.get(kind) or 0) + int(count)
            history = (history + [int(normalized_total)])[-L2_HISTORY:]
            alarm = bool(baseline and normalized_total and normalized_total > 2 * baseline)
            with conn:
                for key, value in (("l2_run_count", runs), ("l2_pass_count", passes),
                                   ("l2_normalized_total", total),
                                   ("l2_normalized_kinds", kinds),
                                   ("l2_normalized_history", history),
                                   ("l2_last_at", stamp),
                                   ("l2_last_pass_date", last_pass_date),
                                   ("l2_last_passed", 1 if passed else 0),
                                   ("l2_alarm", 1 if alarm else 0)):
                    conn.execute("INSERT OR REPLACE INTO sync_state (key, value) VALUES (?, ?)",
                                 (key, json.dumps(value, ensure_ascii=False)))
        finally:
            conn.close()
    return {"recorded": True, "runs": runs, "passes": passes, "normalized_total": total,
            "by_kind": kinds, "baseline": baseline, "alarm": alarm,
            "pass_counted": pass_counted, "last_pass_date": last_pass_date}
