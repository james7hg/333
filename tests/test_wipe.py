"""Полная очистка пользователя: база, файлы загрузок и готовые отчёты."""
from __future__ import annotations

import datetime

from core.zones_reader import Model, ParseResult, Zone


def _model(zone: int, name: str) -> Model:
    return Model(zone, name, "Sony", "", False, "Не начата", False, "", "", "")


def _seed(temp_db, user_id: int, uploads_root, reports_root) -> tuple:
    snapshot = ParseResult(
        zones=[Zone(1, "Зона 1", datetime.date(2026, 10, 6))],
        models=[_model(1, "a")],
    )
    uploads_root.mkdir(parents=True, exist_ok=True)
    reports_root.mkdir(parents=True, exist_ok=True)

    upload_path = uploads_root / f"{user_id}_20261010_120000_zones.xlsx"
    upload_path.write_bytes(b"content")
    upload_id = temp_db.save_upload(
        user_id, "zones", upload_path.name, str(upload_path), "abc", 7
    )
    temp_db.save_zones(user_id, snapshot, upload_id)

    report_path = reports_root / "report_20261001_20261031.pptx"
    report_path.write_bytes(b"pptx")
    temp_db.save_report(
        user_id, datetime.date(2026, 10, 1), datetime.date(2026, 10, 31), str(report_path)
    )
    return upload_path, report_path


def test_wipe_removes_db_rows_and_files(temp_db, tmp_path, monkeypatch):
    from core import paths

    uploads_root = tmp_path / "uploads_wipe"
    reports_root = tmp_path / "reports_wipe"
    monkeypatch.setattr(paths, "UPLOADS", uploads_root)
    monkeypatch.setattr(paths, "REPORTS", reports_root)

    mine = _seed(temp_db, 11, uploads_root, reports_root / "11")
    other = _seed(temp_db, 22, uploads_root, reports_root / "22")

    outcome = temp_db.wipe_user(11)

    assert outcome["files"] == {"uploads": 1, "reports": 1}
    assert not mine[0].exists() and not mine[1].exists()
    assert temp_db.load_zones(11).zones == []
    assert temp_db.list_user_files(11) == {"uploads": [], "reports": []}

    # чужие данные и файлы не тронуты
    assert other[0].exists() and other[1].exists()
    assert temp_db.load_zones(22).zones != []


def test_wipe_prevents_backfill_restoring_data(temp_db, tmp_path, monkeypatch):
    """После полной очистки автодостройка не должна вернуть данные из файлов."""
    from core import paths

    uploads_root = tmp_path / "uploads_wipe2"
    reports_root = tmp_path / "reports_wipe2"
    monkeypatch.setattr(paths, "UPLOADS", uploads_root)
    monkeypatch.setattr(paths, "REPORTS", reports_root)

    _seed(temp_db, 11, uploads_root, reports_root / "11")
    temp_db.wipe_user(11)

    # таблица uploads пуста -> достраивать нечего
    assert temp_db.backfill_from_uploads() == {"zones": 0, "cluster": 0, "staff": 0}
    assert temp_db.load_zones(11).zones == []
