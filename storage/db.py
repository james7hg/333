"""Работа с SQLite: загрузки, зоны, модели, блоки Word, отчёты."""
import sqlite3
from datetime import datetime
from pathlib import Path

DB_PATH = Path("storage/gsp.db")


def _connect() -> sqlite3.Connection:
    """Открывает соединение с БД (создаёт файл, если нет)."""
    DB_PATH.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row  # доступ к полям по имени: row["path"]
    return conn


def init_db():
    """Создаёт все таблицы, если их нет."""
    conn = _connect()
    cur = conn.cursor()

    cur.executescript("""
    CREATE TABLE IF NOT EXISTS uploads (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER,
        uploaded_at TEXT NOT NULL,
        file_type TEXT NOT NULL,       -- 'xlsx' | 'docx' | 'map' | 'stand'
        filename TEXT,
        path TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS zones (
        number INTEGER PRIMARY KEY,
        name TEXT,
        deadline TEXT                  -- ISO-дата или NULL
    );

    CREATE TABLE IF NOT EXISTS models (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        zone_number INTEGER,
        name TEXT,
        camera TEXT,
        note TEXT,
        cleaned INTEGER,               -- 0/1
        stage TEXT,
        excluded INTEGER,              -- 0/1
        executor TEXT,
        comment TEXT,
        segment TEXT
    );

    CREATE TABLE IF NOT EXISTS cluster_blocks (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        rig TEXT,
        period_start TEXT,
        period_end TEXT,
        models_count INTEGER,
        photos_count INTEGER,
        hours REAL
    );

    CREATE TABLE IF NOT EXISTS reports (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER,
        created_at TEXT NOT NULL,
        period_start TEXT,
        period_end TEXT,
        path TEXT NOT NULL
    );
    """)
    conn.commit()
    conn.close()


# ---------- Загрузки ----------

def save_upload(user_id: int | None, file_type: str, filename: str, path: str):
    """Записывает факт загрузки файла. file_type: xlsx/docx/map/stand."""
    conn = _connect()
    conn.execute(
        "INSERT INTO uploads (user_id, uploaded_at, file_type, filename, path) "
        "VALUES (?, ?, ?, ?, ?)",
        (user_id, datetime.now().isoformat(timespec="seconds"), file_type, filename, path),
    )
    conn.commit()
    conn.close()


def get_last_upload(file_type: str) -> dict | None:
    """Возвращает последнюю загрузку указанного типа или None."""
    conn = _connect()
    row = conn.execute(
        "SELECT * FROM uploads WHERE file_type = ? ORDER BY id DESC LIMIT 1",
        (file_type,),
    ).fetchone()
    conn.close()
    return dict(row) if row else None


# ---------- Зоны и модели ----------

def save_zones_and_models(parse_result):
    """Перезаписывает таблицы zones и models данными из последней Excel."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM zones")
    cur.execute("DELETE FROM models")

    for z in parse_result.zones:
        cur.execute(
            "INSERT INTO zones (number, name, deadline) VALUES (?, ?, ?)",
            (z.number, z.name, z.deadline.isoformat() if z.deadline else None),
        )

    for m in parse_result.models:
        cur.execute(
            "INSERT INTO models (zone_number, name, camera, note, cleaned, stage, "
            "excluded, executor, comment, segment) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (m.zone_number, m.name, m.camera, m.note, int(m.cleaned), m.stage,
             int(m.excluded), m.executor, m.comment, m.segment),
        )
    conn.commit()
    conn.close()


# ---------- Блоки Word ----------

def save_cluster_blocks(cluster_report):
    """Перезаписывает cluster_blocks данными из последнего Word."""
    conn = _connect()
    cur = conn.cursor()
    cur.execute("DELETE FROM cluster_blocks")
    for b in cluster_report.blocks:
        cur.execute(
            "INSERT INTO cluster_blocks (rig, period_start, period_end, "
            "models_count, photos_count, hours) VALUES (?, ?, ?, ?, ?, ?)",
            (b.rig,
             b.period_start.isoformat() if b.period_start else None,
             b.period_end.isoformat() if b.period_end else None,
             b.models_count, b.photos_count, b.hours),
        )
    conn.commit()
    conn.close()


# ---------- Отчёты ----------

def save_report(user_id: int | None, period_start: str, period_end: str, path: str):
    """Записывает факт генерации отчёта."""
    conn = _connect()
    conn.execute(
        "INSERT INTO reports (user_id, created_at, period_start, period_end, path) "
        "VALUES (?, ?, ?, ?, ?)",
        (user_id, datetime.now().isoformat(timespec="seconds"), period_start, period_end, path),
    )
    conn.commit()
    conn.close()


def get_status() -> dict:
    """Сводка для /status: последние загрузки и последний отчёт."""
    conn = _connect()
    status = {}
    for ftype in ("xlsx", "docx", "map", "stand"):
        row = conn.execute(
            "SELECT uploaded_at, filename FROM uploads "
            "WHERE file_type = ? ORDER BY id DESC LIMIT 1",
            (ftype,),
        ).fetchone()
        status[ftype] = dict(row) if row else None

    last_report = conn.execute(
        "SELECT created_at, period_start, period_end FROM reports ORDER BY id DESC LIMIT 1"
    ).fetchone()
    status["last_report"] = dict(last_report) if last_report else None
    conn.close()
    return status
