"""SQLite 持久化层 — 任务元数据存储。

使用 WAL 模式支持并发读写，适配多用户同时提交任务的场景。
"""

import json
import sqlite3
import threading
from contextlib import contextmanager
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional

DB_PATH = Path(__file__).parent / "data" / "tasks.db"

_local = threading.local()


def _get_conn() -> sqlite3.Connection:
    """每个线程维护独立的 SQLite 连接（线程安全）。"""
    conn = getattr(_local, "conn", None)
    if conn is None:
        DB_PATH.parent.mkdir(parents=True, exist_ok=True)
        conn = sqlite3.connect(str(DB_PATH), timeout=30)
        conn.execute("PRAGMA journal_mode=WAL")
        conn.execute("PRAGMA busy_timeout=5000")
        conn.execute("PRAGMA wal_autocheckpoint=1000")
        conn.row_factory = sqlite3.Row
        _local.conn = conn
    return conn


def close_db() -> None:
    """关闭当前线程的 SQLite 连接，用于资源清理。"""
    conn = getattr(_local, "conn", None)
    if conn is not None:
        try:
            conn.close()
        except Exception:
            pass
        _local.conn = None


@contextmanager
def get_db():
    conn = _get_conn()
    try:
        yield conn
        conn.commit()
    except Exception:
        conn.rollback()
        raise


def init_db():
    """建表（幂等）。"""
    with get_db() as conn:
        conn.execute("""
            CREATE TABLE IF NOT EXISTS tasks (
                task_id        TEXT PRIMARY KEY,
                user_id        TEXT NOT NULL DEFAULT '',
                status         TEXT NOT NULL DEFAULT 'pending',
                progress       INTEGER NOT NULL DEFAULT 0,
                message        TEXT NOT NULL DEFAULT '等待处理',
                created_at     TEXT NOT NULL,
                finished_at    TEXT,
                source_files   TEXT NOT NULL DEFAULT '[]',
                template_file  TEXT,
                customer_count INTEGER,
                column_count   INTEGER,
                matched_count  INTEGER,
                total_mapping  INTEGER,
                output_path    TEXT,
                error          TEXT,
                extra          TEXT
            )
        """)
        # 兼容旧表：如果 user_id 列不存在则添加
        try:
            conn.execute("ALTER TABLE tasks ADD COLUMN user_id TEXT NOT NULL DEFAULT ''")
        except sqlite3.OperationalError:
            pass

        # 性能索引
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_user_id ON tasks(user_id)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_status ON tasks(status)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_created_at ON tasks(created_at)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_tasks_status_created ON tasks(status, created_at)")


# ---------- CRUD ----------

def create_task(
    task_id: str,
    source_files: List[str],
    template_file: Optional[str] = None,
    user_id: str = "",
) -> Dict[str, Any]:
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    row = {
        "task_id": task_id,
        "user_id": user_id,
        "status": "pending",
        "progress": 0,
        "message": "等待处理",
        "created_at": now,
        "source_files": json.dumps(source_files, ensure_ascii=False),
        "template_file": template_file,
    }
    with get_db() as conn:
        conn.execute(
            """INSERT INTO tasks (task_id, user_id, status, progress, message, created_at, source_files, template_file)
               VALUES (:task_id, :user_id, :status, :progress, :message, :created_at, :source_files, :template_file)""",
            row,
        )
    return _row_to_dict(row)


def update_task(task_id: str, **kwargs) -> None:
    if not kwargs:
        return
    sets = ", ".join(f"{k} = :{k}" for k in kwargs)
    kwargs["task_id"] = task_id
    with get_db() as conn:
        conn.execute(f"UPDATE tasks SET {sets} WHERE task_id = :task_id", kwargs)


def get_task(task_id: str) -> Optional[Dict[str, Any]]:
    with get_db() as conn:
        cur = conn.execute("SELECT * FROM tasks WHERE task_id = ?", (task_id,))
        row = cur.fetchone()
    return _row_to_dict(row) if row else None


def get_task_for_user(task_id: str, user_id: str) -> Optional[Dict[str, Any]]:
    """获取任务，同时校验归属：该任务必须属于指定 user_id。"""
    task = get_task(task_id)
    if not task:
        return None
    if task.get("user_id") and task["user_id"] != user_id:
        return None
    return task


def list_tasks(
    status: Optional[str] = None,
    user_id: Optional[str] = None,
    page: int = 1,
    size: int = 50,
) -> Dict[str, Any]:
    conditions: List[str] = []
    params: List[Any] = []
    if status:
        conditions.append("status = ?")
        params.append(status)
    if user_id:
        conditions.append("user_id = ?")
        params.append(user_id)

    where = ("WHERE " + " AND ".join(conditions)) if conditions else ""

    with get_db() as conn:
        count_row = conn.execute(f"SELECT COUNT(*) FROM tasks {where}", params).fetchone()
        total = count_row[0]

        offset = (page - 1) * size
        query_params = params + [size, offset]
        cur = conn.execute(
            f"SELECT * FROM tasks {where} ORDER BY created_at DESC LIMIT ? OFFSET ?",
            query_params,
        )
        rows = cur.fetchall()

    return {
        "total": total,
        "page": page,
        "size": size,
        "total_pages": max(1, (total + size - 1) // size),
        "items": [_row_to_dict(r) for r in rows],
    }


def delete_task(task_id: str) -> bool:
    with get_db() as conn:
        cur = conn.execute("DELETE FROM tasks WHERE task_id = ?", (task_id,))
    return cur.rowcount > 0


def get_stats() -> Dict[str, Any]:
    with get_db() as conn:
        row = conn.execute("""
            SELECT
                COUNT(*) AS total,
                SUM(CASE WHEN status = 'done' THEN 1 ELSE 0 END) AS done,
                SUM(CASE WHEN status = 'failed' THEN 1 ELSE 0 END) AS failed,
                SUM(CASE WHEN status = 'processing' THEN 1 ELSE 0 END) AS processing,
                SUM(CASE WHEN status = 'pending' THEN 1 ELSE 0 END) AS pending
            FROM tasks
        """).fetchone()
    total = row["total"] or 0
    done = row["done"] or 0
    return {
        "total": total,
        "done": done,
        "failed": row["failed"] or 0,
        "processing": row["processing"] or 0,
        "pending": row["pending"] or 0,
        "success_rate": round(done / total, 4) if total else 0,
    }


def list_expired_tasks(days: int = 7) -> List[Dict[str, Any]]:
    """列出 N 天前已完成/失败的任务。"""
    cutoff = (datetime.now() - timedelta(days=days)).strftime("%Y-%m-%d %H:%M:%S")
    with get_db() as conn:
        cur = conn.execute(
            "SELECT * FROM tasks WHERE status IN ('done', 'failed') AND created_at < ? ORDER BY created_at ASC",
            (cutoff,),
        )
        rows = cur.fetchall()
    return [_row_to_dict(r) for r in rows]


# ---------- helpers ----------

def _row_to_dict(row) -> Dict[str, Any]:
    if isinstance(row, dict):
        d = dict(row)
    elif isinstance(row, sqlite3.Row):
        d = dict(row)
    else:
        return row
    if "source_files" in d and isinstance(d["source_files"], str):
        try:
            d["source_files"] = json.loads(d["source_files"])
        except (json.JSONDecodeError, TypeError):
            pass
    return d
