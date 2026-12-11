"""SQLite: накопление трёх видов данных по каждому пользователю.

Ключевая идея: файл — это не «последняя загрузка, которая всё заменяет», а
порция данных, которая **вливается в общую базу**. Повторная отправка того же
файла (одинаковый sha256) не дублирует данные, а исправленный/новый файл
обновляет совпадающие записи:

* зоны — по номеру зоны; модели зоны заменяются снимком из нового файла
  (чтобы удалённые в Excel строки не висели в базе вечно);
* кластер — сводки по периоду и поштучные модели по (название, начало);
* табель — дни по (сотрудник, дата), поэтому месяцы спокойно накапливаются
  и кросс-месячный период считается корректно.

Все таблицы партиционированы по ``user_id``: пользователи не видят и не
перетирают данные друг друга.
"""
from __future__ import annotations

import hashlib
import json
import logging
import sqlite3
from contextlib import contextmanager
from datetime import date, datetime
from pathlib import Path
from typing import Iterator

from core import paths
from core.cluster_reader import (
    ClusterBlock,
    ClusterModel,
    ClusterReport,
    read_cluster_docx,
    read_cluster_docx_general,
    rig_from_name,
)
from core.staff_reader import StaffDay, parse_timesheet
from core.zones_reader import Model, ParseResult, Zone, read_zones

log = logging.getLogger(__name__)

DB_PATH = paths.DB_PATH

SCHEMA = """
CREATE TABLE IF NOT EXISTS uploads (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    file_type TEXT NOT NULL,
    filename TEXT NOT NULL,
    path TEXT NOT NULL,
    sha256 TEXT,
    size_bytes INTEGER NOT NULL DEFAULT 0,
    uploaded_at TEXT NOT NULL,
    parsed INTEGER NOT NULL DEFAULT 0,
    note TEXT
);
CREATE INDEX IF NOT EXISTS idx_uploads_user_type ON uploads(user_id, file_type, id DESC);
CREATE UNIQUE INDEX IF NOT EXISTS uq_uploads_hash ON uploads(user_id, file_type, sha256);

CREATE TABLE IF NOT EXISTS zones (
    user_id INTEGER NOT NULL,
    number INTEGER NOT NULL,
    name TEXT NOT NULL,
    deadline TEXT,
    upload_id INTEGER,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (user_id, number)
);

CREATE TABLE IF NOT EXISTS models (
    user_id INTEGER NOT NULL,
    zone_number INTEGER NOT NULL,
    name TEXT NOT NULL,
    camera TEXT,
    note TEXT,
    cleaned INTEGER NOT NULL DEFAULT 0,
    stage TEXT,
    excluded INTEGER NOT NULL DEFAULT 0,
    executor TEXT,
    comment TEXT,
    segment TEXT,
    upload_id INTEGER,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (user_id, zone_number, name)
);
CREATE INDEX IF NOT EXISTS idx_models_zone ON models(user_id, zone_number);

CREATE TABLE IF NOT EXISTS cluster_reports (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER NOT NULL,
    upload_id INTEGER,
    rig TEXT NOT NULL DEFAULT 'ALL',
    period_start TEXT NOT NULL DEFAULT '',
    period_end TEXT NOT NULL DEFAULT '',
    models_count INTEGER NOT NULL DEFAULT 0,
    photos_count INTEGER NOT NULL DEFAULT 0,
    hours REAL NOT NULL DEFAULT 0,
    has_models INTEGER NOT NULL DEFAULT 0,
    updated_at TEXT NOT NULL,
    UNIQUE (user_id, rig, period_start, period_end)
);

CREATE TABLE IF NOT EXISTS cluster_models (
    user_id INTEGER NOT NULL,
    name TEXT NOT NULL,
    started TEXT NOT NULL DEFAULT '',
    rig TEXT NOT NULL DEFAULT 'GoPro',
    ended TEXT,
    hours REAL NOT NULL DEFAULT 0,
    upload_id INTEGER,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (user_id, name, started)
);

CREATE TABLE IF NOT EXISTS staff_days (
    user_id INTEGER NOT NULL,
    employee TEXT NOT NULL,
    day TEXT NOT NULL,
    start_time TEXT,
    end_time TEXT,
    hours REAL NOT NULL DEFAULT 0,
    upload_id INTEGER,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (user_id, employee, day)
);

CREATE TABLE IF NOT EXISTS user_settings (
    user_id INTEGER NOT NULL,
    key TEXT NOT NULL,
    value TEXT NOT NULL,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (user_id, key)
);

CREATE TABLE IF NOT EXISTS reports (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    user_id INTEGER,
    created_at TEXT NOT NULL,
    period_start TEXT,
    period_end TEXT,
    path TEXT NOT NULL
);
"""


def _now() -> str:
    return datetime.now().isoformat(timespec="seconds")


def sha256_file(path: str | Path) -> str:
    digest = hashlib.sha256()
    with open(path, "rb") as handle:
        for chunk in iter(lambda: handle.read(1 << 20), b""):
            digest.update(chunk)
    return digest.hexdigest()


@contextmanager
def _connect() -> Iterator[sqlite3.Connection]:
    paths.ensure_dirs()
    connection = sqlite3.connect(DB_PATH)
    connection.row_factory = sqlite3.Row
    try:
        yield connection
        connection.commit()
    except Exception:
        connection.rollback()
        raise
    finally:
        connection.close()


def _columns(connection: sqlite3.Connection, table: str) -> set[str]:
    try:
        return {row[1] for row in connection.execute(f"PRAGMA table_info({table})")}
    except sqlite3.DatabaseError:
        return set()


def _migrate(connection: sqlite3.Connection) -> None:
    """Обновляет схему v1 (без user_id) до актуальной, не теряя данные.

    Старые таблицы зон/моделей не удаляются, а переносятся в новые per-user
    таблицы за тем пользователем, чьи файлы загружались последними. Сводки
    кластера v1 переносятся как «сводки без поштучных моделей».
    """
    uploads_columns = _columns(connection, "uploads")
    if not uploads_columns:
        # Чистая база — просто создаём актуальную схему.
        connection.executescript(SCHEMA)
        return
    for name, ddl in (
        ("sha256", "TEXT"),
        ("size_bytes", "INTEGER NOT NULL DEFAULT 0"),
        ("parsed", "INTEGER NOT NULL DEFAULT 0"),
        ("note", "TEXT"),
    ):
        if name not in uploads_columns:
            connection.execute(f"ALTER TABLE uploads ADD COLUMN {name} {ddl}")

    # Старые типы файлов: xlsx был только таблицей зон, docx — отчётом кластера.
    connection.execute("UPDATE uploads SET file_type = 'zones' WHERE file_type = 'xlsx'")
    connection.execute("UPDATE uploads SET file_type = 'cluster' WHERE file_type = 'docx'")

    legacy_user = connection.execute(
        "SELECT user_id FROM uploads ORDER BY id DESC LIMIT 1"
    ).fetchone()
    user_id = legacy_user[0] if legacy_user else None

    legacy_tables = []
    for table in ("zones", "models", "cluster_blocks"):
        columns = _columns(connection, table)
        if columns and "user_id" not in columns:
            legacy = f"legacy_{table}"
            connection.execute(f"DROP TABLE IF EXISTS {legacy}")
            connection.execute(f"ALTER TABLE {table} RENAME TO {legacy}")
            legacy_tables.append((table, legacy))

    connection.executescript(SCHEMA)

    now = _now()
    if user_id is not None:
        for table, legacy in legacy_tables:
            if table == "zones":
                connection.execute(
                    "INSERT OR IGNORE INTO zones (user_id, number, name, deadline, upload_id, updated_at) "
                    f"SELECT ?, number, name, deadline, NULL, ? FROM {legacy}",
                    (user_id, now),
                )
            elif table == "models":
                connection.execute(
                    "INSERT OR IGNORE INTO models (user_id, zone_number, name, camera, note, cleaned, stage, "
                    "excluded, executor, comment, segment, upload_id, updated_at) "
                    "SELECT ?, zone_number, name, camera, note, cleaned, stage, excluded, executor, "
                    f"comment, segment, NULL, ? FROM {legacy}",
                    (user_id, now),
                )
            elif table == "cluster_blocks":
                connection.execute(
                    "INSERT OR IGNORE INTO cluster_reports (user_id, upload_id, rig, period_start, period_end, "
                    "models_count, photos_count, hours, has_models, updated_at) "
                    "SELECT ?, NULL, COALESCE(rig, 'ALL'), COALESCE(period_start, ''), "
                    f"COALESCE(period_end, ''), models_count, photos_count, hours, 0, ? FROM {legacy}",
                    (user_id, now),
                )

    for _, legacy in legacy_tables:
        connection.execute(f"DROP TABLE IF EXISTS {legacy}")



def init_db() -> None:
    with _connect() as connection:
        _migrate(connection)


# ---------------------------------------------------------------- загрузки

def save_upload(
    user_id: int,
    file_type: str,
    filename: str,
    path: str,
    sha256: str,
    size_bytes: int,
) -> int:
    """Регистрирует файл; повторный тот же файл возвращает существующий id."""
    with _connect() as connection:
        cursor = connection.execute(
            "INSERT INTO uploads (user_id, file_type, filename, path, sha256, size_bytes, uploaded_at, parsed) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, 0) "
            "ON CONFLICT(user_id, file_type, sha256) DO NOTHING",
            (user_id, file_type, filename, path, sha256, size_bytes, _now()),
        )
        if cursor.rowcount:
            return int(cursor.lastrowid)
        row = connection.execute(
            "SELECT id FROM uploads WHERE user_id = ? AND file_type = ? AND sha256 = ?",
            (user_id, file_type, sha256),
        ).fetchone()
        return int(row["id"])


def find_upload(user_id: int, file_type: str, sha256: str) -> dict | None:
    with _connect() as connection:
        row = connection.execute(
            "SELECT * FROM uploads WHERE user_id = ? AND file_type = ? AND sha256 = ?",
            (user_id, file_type, sha256),
        ).fetchone()
    return dict(row) if row else None


def mark_upload_parsed(upload_id: int, note: str = "") -> None:
    with _connect() as connection:
        connection.execute(
            "UPDATE uploads SET parsed = 1, note = ? WHERE id = ?", (note, upload_id)
        )


def delete_upload(upload_id: int) -> None:
    with _connect() as connection:
        connection.execute("DELETE FROM uploads WHERE id = ?", (upload_id,))


def last_upload(user_id: int, file_type: str) -> dict | None:
    with _connect() as connection:
        row = connection.execute(
            "SELECT * FROM uploads WHERE user_id = ? AND file_type = ? ORDER BY id DESC LIMIT 1",
            (user_id, file_type),
        ).fetchone()
    return dict(row) if row else None


# ------------------------------------------------------------- зоны/модели

def save_zones(user_id: int, result: ParseResult, upload_id: int) -> dict:
    """Вливает зоны и модели в базу. Модели зоны заменяются снимком из файла."""
    now = _now()
    stats = {"zones_new": 0, "zones_updated": 0, "models": 0, "zones_total": 0, "models_total": 0}
    by_zone: dict[int, list[Model]] = {}
    for model in result.models:
        by_zone.setdefault(model.zone_number, []).append(model)

    with _connect() as connection:
        for zone in result.zones:
            exists = connection.execute(
                "SELECT 1 FROM zones WHERE user_id = ? AND number = ?", (user_id, zone.number)
            ).fetchone()
            connection.execute(
                "INSERT INTO zones (user_id, number, name, deadline, upload_id, updated_at) "
                "VALUES (?, ?, ?, ?, ?, ?) "
                "ON CONFLICT(user_id, number) DO UPDATE SET "
                "name = excluded.name, deadline = excluded.deadline, "
                "upload_id = excluded.upload_id, updated_at = excluded.updated_at",
                (
                    user_id,
                    zone.number,
                    zone.name,
                    zone.deadline.isoformat() if zone.deadline else None,
                    upload_id,
                    now,
                ),
            )
            stats["zones_new" if exists is None else "zones_updated"] += 1

            connection.execute(
                "DELETE FROM models WHERE user_id = ? AND zone_number = ?", (user_id, zone.number)
            )
            for model in by_zone.get(zone.number, []):
                connection.execute(
                    "INSERT INTO models (user_id, zone_number, name, camera, note, cleaned, stage, "
                    "excluded, executor, comment, segment, upload_id, updated_at) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    (
                        user_id,
                        model.zone_number,
                        model.name,
                        model.camera,
                        model.note,
                        int(model.cleaned),
                        model.stage,
                        int(model.excluded),
                        model.executor,
                        model.comment,
                        model.segment,
                        upload_id,
                        now,
                    ),
                )
                stats["models"] += 1

        stats["zones_total"] = connection.execute(
            "SELECT COUNT(*) FROM zones WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        stats["models_total"] = connection.execute(
            "SELECT COUNT(*) FROM models WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
    return stats


def load_zones(user_id: int) -> ParseResult:
    with _connect() as connection:
        zone_rows = connection.execute(
            "SELECT number, name, deadline FROM zones WHERE user_id = ? ORDER BY number", (user_id,)
        ).fetchall()
        model_rows = connection.execute(
            "SELECT * FROM models WHERE user_id = ? ORDER BY zone_number, name", (user_id,)
        ).fetchall()

    result = ParseResult()
    for row in zone_rows:
        deadline = date.fromisoformat(row["deadline"]) if row["deadline"] else None
        result.zones.append(Zone(row["number"], row["name"], deadline))
    for row in model_rows:
        result.models.append(
            Model(
                zone_number=row["zone_number"],
                name=row["name"],
                camera=row["camera"] or "Не указана",
                note=row["note"] or "",
                cleaned=bool(row["cleaned"]),
                stage=row["stage"] or "Не начата",
                excluded=bool(row["excluded"]),
                executor=row["executor"] or "",
                comment=row["comment"] or "",
                segment=row["segment"] or "",
            )
        )
    return result


# ----------------------------------------------------------------- кластер

def save_cluster(user_id: int, report: ClusterReport, upload_id: int) -> dict:
    now = _now()
    stats = {"reports_new": 0, "reports_updated": 0, "models": 0}
    with _connect() as connection:
        for block in report.blocks:
            start = block.period_start.isoformat() if block.period_start else ""
            end = block.period_end.isoformat() if block.period_end else ""
            exists = connection.execute(
                "SELECT 1 FROM cluster_reports WHERE user_id = ? AND rig = ? "
                "AND period_start = ? AND period_end = ?",
                (user_id, block.rig, start, end),
            ).fetchone()
            connection.execute(
                "INSERT INTO cluster_reports (user_id, upload_id, rig, period_start, period_end, "
                "models_count, photos_count, hours, has_models, updated_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?) "
                "ON CONFLICT(user_id, rig, period_start, period_end) DO UPDATE SET "
                "models_count = excluded.models_count, photos_count = excluded.photos_count, "
                "hours = excluded.hours, has_models = excluded.has_models, "
                "upload_id = excluded.upload_id, updated_at = excluded.updated_at",
                (
                    user_id,
                    upload_id,
                    block.rig,
                    start,
                    end,
                    block.models_count,
                    block.photos_count,
                    block.hours,
                    int(bool(block.models)),
                    now,
                ),
            )
            stats["reports_new" if exists is None else "reports_updated"] += 1

            for model in block.models:
                started = model.started.isoformat(sep=" ", timespec="seconds") if model.started else ""
                ended = model.ended.isoformat(sep=" ", timespec="seconds") if model.ended else None
                rig = block.rig if block.rig and block.rig != "ALL" else rig_from_name(model.name)
                connection.execute(
                    "INSERT INTO cluster_models (user_id, name, started, rig, ended, hours, upload_id, updated_at) "
                    "VALUES (?, ?, ?, ?, ?, ?, ?, ?) "
                    "ON CONFLICT(user_id, name, started) DO UPDATE SET "
                    "rig = excluded.rig, ended = excluded.ended, hours = excluded.hours, "
                    "upload_id = excluded.upload_id, updated_at = excluded.updated_at",
                    (user_id, model.name, started, rig, ended, model.hours, upload_id, now),
                )
                stats["models"] += 1
    return stats


def load_cluster(user_id: int) -> ClusterReport:
    report = ClusterReport()
    with _connect() as connection:
        model_rows = connection.execute(
            "SELECT name, started, rig, ended, hours FROM cluster_models WHERE user_id = ?",
            (user_id,),
        ).fetchall()
        summary_rows = connection.execute(
            "SELECT rig, period_start, period_end, models_count, photos_count, hours "
            "FROM cluster_reports WHERE user_id = ? AND has_models = 0",
            (user_id,),
        ).fetchall()

    by_rig: dict[str, list[ClusterModel]] = {}
    for row in model_rows:
        started = datetime.fromisoformat(row["started"]) if row["started"] else None
        ended = datetime.fromisoformat(row["ended"]) if row["ended"] else None
        model = ClusterModel(row["name"], started, ended, float(row["hours"]))
        by_rig.setdefault(row["rig"] or rig_from_name(model.name), []).append(model)

    for rig, models in by_rig.items():
        report.blocks.append(ClusterBlock(rig=rig, period_start=None, period_end=None, models=models))

    for row in summary_rows:
        start = date.fromisoformat(row["period_start"]) if row["period_start"] else None
        end = date.fromisoformat(row["period_end"]) if row["period_end"] else None
        report.blocks.append(
            ClusterBlock(
                rig=row["rig"] or "ALL",
                period_start=start,
                period_end=end,
                models_count=row["models_count"],
                photos_count=row["photos_count"],
                hours=float(row["hours"]),
            )
        )
    return report


# ------------------------------------------------------------------ табель

def save_staff_days(user_id: int, days: list[StaffDay], upload_id: int) -> dict:
    now = _now()
    stats = {"days_new": 0, "days_updated": 0, "days": 0}
    with _connect() as connection:
        for item in days:
            exists = connection.execute(
                "SELECT 1 FROM staff_days WHERE user_id = ? AND employee = ? AND day = ?",
                (user_id, item.employee, item.day.isoformat()),
            ).fetchone()
            connection.execute(
                "INSERT INTO staff_days (user_id, employee, day, start_time, end_time, hours, upload_id, updated_at) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?) "
                "ON CONFLICT(user_id, employee, day) DO UPDATE SET "
                "start_time = excluded.start_time, end_time = excluded.end_time, "
                "hours = excluded.hours, upload_id = excluded.upload_id, updated_at = excluded.updated_at",
                (
                    user_id,
                    item.employee,
                    item.day.isoformat(),
                    item.start,
                    item.end,
                    item.hours,
                    upload_id,
                    now,
                ),
            )
            stats["days_new" if exists is None else "days_updated"] += 1
            stats["days"] += 1
    return stats


def load_staff_days(user_id: int) -> list[StaffDay]:
    with _connect() as connection:
        rows = connection.execute(
            "SELECT employee, day, start_time, end_time, hours FROM staff_days "
            "WHERE user_id = ? ORDER BY employee, day",
            (user_id,),
        ).fetchall()
    return [
        StaffDay(
            employee=row["employee"],
            day=date.fromisoformat(row["day"]),
            start=row["start_time"] or "",
            end=row["end_time"] or "",
            hours=float(row["hours"]),
        )
        for row in rows
    ]


# --------------------------------------------------------------- настройки

def set_setting(user_id: int, key: str, value: str) -> None:
    with _connect() as connection:
        connection.execute(
            "INSERT INTO user_settings (user_id, key, value, updated_at) VALUES (?, ?, ?, ?) "
            "ON CONFLICT(user_id, key) DO UPDATE SET value = excluded.value, updated_at = excluded.updated_at",
            (user_id, key, value, _now()),
        )


def get_setting(user_id: int, key: str) -> str | None:
    with _connect() as connection:
        row = connection.execute(
            "SELECT value FROM user_settings WHERE user_id = ? AND key = ?", (user_id, key)
        ).fetchone()
    return row["value"] if row else None


# ------------------------------------------------------------------ отчёты

def save_report(user_id: int, period_start: date, period_end: date, path: str) -> None:
    with _connect() as connection:
        connection.execute(
            "INSERT INTO reports (user_id, created_at, period_start, period_end, path) "
            "VALUES (?, ?, ?, ?, ?)",
            (user_id, _now(), period_start.isoformat(), period_end.isoformat(), path),
        )


def last_report(user_id: int) -> dict | None:
    with _connect() as connection:
        row = connection.execute(
            "SELECT * FROM reports WHERE user_id = ? ORDER BY id DESC LIMIT 1", (user_id,)
        ).fetchone()
    return dict(row) if row else None


def get_status(user_id: int) -> dict:
    """Сводка накопленной базы для /status."""
    with _connect() as connection:
        zones = connection.execute(
            "SELECT COUNT(*) FROM zones WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        models = connection.execute(
            "SELECT COUNT(*) FROM models WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        excluded = connection.execute(
            "SELECT COUNT(*) FROM models WHERE user_id = ? AND excluded = 1", (user_id,)
        ).fetchone()[0]
        cluster_models = connection.execute(
            "SELECT COUNT(*) FROM cluster_models WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        cluster_periods = connection.execute(
            "SELECT COUNT(*) FROM cluster_reports WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        cluster_dates = connection.execute(
            "SELECT MIN(period_start) AS a, MAX(period_end) AS b FROM cluster_reports "
            "WHERE user_id = ? AND period_start <> ''",
            (user_id,),
        ).fetchone()
        employees = connection.execute(
            "SELECT COUNT(DISTINCT employee) FROM staff_days WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        staff_days = connection.execute(
            "SELECT COUNT(*) FROM staff_days WHERE user_id = ?", (user_id,)
        ).fetchone()[0]
        staff_range = connection.execute(
            "SELECT MIN(day) AS a, MAX(day) AS b FROM staff_days WHERE user_id = ?", (user_id,)
        ).fetchone()

    return {
        "zones": {
            "zones": zones,
            "models": models,
            "excluded": excluded,
            "upload": last_upload(user_id, "zones"),
        },
        "cluster": {
            "models": cluster_models,
            "periods": cluster_periods,
            "from": cluster_dates["a"],
            "to": cluster_dates["b"],
            "upload": last_upload(user_id, "cluster"),
        },
        "staff": {
            "employees": employees,
            "days": staff_days,
            "from": staff_range["a"],
            "to": staff_range["b"],
            "upload": last_upload(user_id, "staff"),
        },
        "map": last_upload(user_id, "map"),
        "stand": last_upload(user_id, "stand"),
        "note": get_setting(user_id, "note"),
        "stand_text": get_setting(user_id, "stand"),
        "report": last_report(user_id),
    }


def reset_user(user_id: int) -> dict:
    """Полностью очищает накопленную базу пользователя.

    Записи о загрузках и отчётах тоже удаляются, иначе автодостройка базы при
    следующем старте восстановила бы данные из файлов в ``storage/uploads``.
    Сами файлы на диске остаются.
    """
    counts: dict[str, int] = {}
    with _connect() as connection:
        for table in (
            "zones",
            "models",
            "cluster_reports",
            "cluster_models",
            "staff_days",
            "user_settings",
            "uploads",
            "reports",
        ):
            cursor = connection.execute(f"DELETE FROM {table} WHERE user_id = ?", (user_id,))
            counts[table] = cursor.rowcount
    return counts


def list_user_files(user_id: int) -> dict[str, list[Path]]:
    """Файлы пользователя на диске: загруженные файлы и собранные отчёты.

    Смотрит и на записи в базах ``uploads``/``reports``, и на имена файлов
    ``<user_id>_...`` — так подбираются и файлы, чьих записей в базе нет.
    """
    report_dir = (paths.REPORTS / str(user_id)).resolve()
    found: dict[str, list[Path]] = {"uploads": [], "reports": []}
    seen: set[Path] = set()

    def add(candidate: Path) -> None:
        resolved = candidate.resolve()
        if resolved in seen or not resolved.is_file():
            return
        seen.add(resolved)
        found["reports" if resolved.parent == report_dir else "uploads"].append(candidate)

    for folder in (paths.UPLOADS, report_dir):
        if folder.exists():
            for candidate in folder.iterdir():
                if candidate.name.startswith(f"{user_id}_"):
                    add(candidate)

    with _connect() as connection:
        rows = connection.execute(
            "SELECT path FROM uploads WHERE user_id = ? "
            "UNION ALL SELECT path FROM reports WHERE user_id = ?",
            (user_id, user_id),
        ).fetchall()
    for row in rows:
        candidate = Path(row["path"])
        if not candidate.is_absolute():
            candidate = paths.BASE_DIR / candidate
        add(candidate)
    return found


def wipe_user(user_id: int) -> dict:
    """Полная очистка пользователя: база, загруженные файлы и готовые отчёты.

    Отличается от :func:`reset_user` тем, что удаляет ещё и файлы на диске,
    поэтому автонаполнение базы из ``storage/uploads`` после неё невозможно.
    """
    files = list_user_files(user_id)
    counts = reset_user(user_id)
    removed = {"uploads": 0, "reports": 0}
    for key, items in files.items():
        for item in items:
            try:
                item.unlink()
                removed[key] += 1
            except OSError:
                log.warning("Не удалось удалить файл %s", item, exc_info=True)
    return {"tables": counts, "files": removed}



def migrate_legacy_staff(storage_dir: Path) -> int:
    """Переносит табель из старого staff.json в накопленную базу.

    Раньше путь к табелю хранился в отдельном JSON; теперь дни лежат в БД.
    После успешного переноса файл переименовывается в ``staff.json.migrated``.
    """
    legacy = Path(storage_dir) / "staff.json"
    if not legacy.exists():
        return 0

    try:
        mapping = json.loads(legacy.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return 0

    migrated = 0
    for raw_user_id, raw_path in mapping.items():
        try:
            user_id = int(raw_user_id)
        except (TypeError, ValueError):
            continue
        path = Path(str(raw_path))
        if not path.is_absolute():
            path = paths.BASE_DIR / path
        if not path.exists():
            continue
        if load_staff_days(user_id):
            continue
        try:
            days = parse_timesheet(path)
            digest = sha256_file(path)
            upload_id = save_upload(user_id, "staff", path.name, str(path), digest, path.stat().st_size)
            save_staff_days(user_id, days, upload_id)
            mark_upload_parsed(upload_id)
            migrated += 1
        except Exception:
            log.warning("Не удалось перенести табель пользователя %s", user_id, exc_info=True)
            continue

    try:
        legacy.rename(legacy.with_suffix(".json.migrated"))
    except OSError:
        pass
    return migrated


def _existing_upload_path(upload: dict) -> Path | None:
    path = Path(upload["path"])
    if not path.is_absolute():
        path = paths.BASE_DIR / path
    return path if path.exists() else None


def backfill_from_uploads() -> dict:
    """Достраивает базу из уже загруженных файлов (обновление со старой версии).

    Для каждого пользователя, у которого данных вида нет, но файл сохранён в
    ``storage/uploads``, файл разбирается и вливается в базу. Это разово
    заполняет накопленную базу после апгрейда и не срабатывает повторно.
    """
    stats = {"zones": 0, "cluster": 0, "staff": 0}
    with _connect() as connection:
        user_ids = [row[0] for row in connection.execute("SELECT DISTINCT user_id FROM uploads")]

    for user_id in user_ids:
        if get_setting(user_id, "backfill_v2"):
            continue
        if not load_zones(user_id).zones:
            upload = last_upload(user_id, "zones")
            path = _existing_upload_path(upload) if upload else None
            if path:
                try:
                    save_zones(user_id, read_zones(path), upload["id"])
                    stats["zones"] += 1
                except Exception:
                    log.warning("Не удалось восстановить зоны для пользователя %s", user_id, exc_info=True)

        if not any(block.models for block in load_cluster(user_id).blocks):
            upload = last_upload(user_id, "cluster")
            path = _existing_upload_path(upload) if upload else None
            if path:
                try:
                    report = read_cluster_docx(path)
                    if not report.blocks:
                        report = read_cluster_docx_general(path)
                    if report.blocks:
                        with _connect() as connection:
                            connection.execute("DELETE FROM cluster_reports WHERE user_id = ?", (user_id,))
                        save_cluster(user_id, report, upload["id"])
                        stats["cluster"] += 1
                except Exception:
                    log.warning("Не удалось восстановить кластер для пользователя %s", user_id, exc_info=True)

        if not load_staff_days(user_id):
            upload = last_upload(user_id, "staff")
            path = _existing_upload_path(upload) if upload else None
            if path:
                try:
                    save_staff_days(user_id, parse_timesheet(path), upload["id"])
                    stats["staff"] += 1
                except Exception:
                    log.warning("Не удалось восстановить табель для пользователя %s", user_id, exc_info=True)

        set_setting(user_id, "backfill_v2", "1")
    return stats
