"""Накопление данных в SQLite: слияние файлов одного вида, идемпотентность, изоляция."""
from __future__ import annotations

import datetime

from core.cluster_reader import ClusterBlock, ClusterModel, ClusterReport, filter_cluster_by_period
from core.staff_reader import StaffDay, compute_overtime
from core.zones_reader import Model, ParseResult, Zone


def _model(zone: int, name: str, stage: str = "Не начата") -> Model:
    return Model(zone, name, "Sony", "", False, stage, False, "", "", "")


def _zones_snapshot(nodes: list[tuple[int, datetime.date | None, list[Model]]]) -> ParseResult:
    result = ParseResult()
    for number, deadline, models in nodes:
        result.zones.append(Zone(number, f"Зона {number}", deadline))
        result.models.extend(models)
    return result


def test_upload_dedupe(temp_db, tmp_path):
    file = tmp_path / "same.xlsx"
    file.write_bytes(b"same-content")
    digest = temp_db.sha256_file(file)
    first = temp_db.save_upload(1, "zones", "same.xlsx", str(file), digest, 12)
    second = temp_db.save_upload(1, "zones", "same.xlsx", str(file), digest, 12)
    assert first == second
    assert temp_db.find_upload(1, "zones", digest)["id"] == first
    # у другого пользователя тот же файл — отдельная запись
    assert temp_db.save_upload(2, "zones", "same.xlsx", str(file), digest, 12) != first


def test_zones_merge_keeps_other_zones_and_replaces_zone_snapshot(temp_db):
    snapshot_a = _zones_snapshot(
        [
            (1, datetime.date(2026, 10, 6), [_model(1, "a"), _model(1, "b")]),
            (2, datetime.date(2026, 10, 13), [_model(2, "c")]),
        ]
    )
    stats_a = temp_db.save_zones(7, snapshot_a, 1)
    assert stats_a["zones_total"] == 2
    assert stats_a["models_total"] == 3

    snapshot_b = _zones_snapshot(
        [
            (1, datetime.date(2026, 10, 7), [_model(1, "a", "Контур готов"), _model(1, "d")]),
            (3, None, [_model(3, "e")]),
        ]
    )
    stats_b = temp_db.save_zones(7, snapshot_b, 2)
    assert stats_b["zones_new"] == 1
    assert stats_b["zones_updated"] == 1

    loaded = temp_db.load_zones(7)
    by_zone = {}
    for model in loaded.models:
        by_zone.setdefault(model.zone_number, []).append(model.name)
    assert by_zone == {1: ["a", "d"], 2: ["c"], 3: ["e"]}
    zone1 = next(zone for zone in loaded.zones if zone.number == 1)
    assert zone1.deadline == datetime.date(2026, 10, 7)

    # второй пользователь ничего не видит
    assert temp_db.load_zones(8).models == []


def test_staff_months_accumulate(temp_db):
    october = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 30), "10:00", "19:00", 9),
    ]
    november = [
        StaffDay("Иванов Иван", datetime.date(2026, 11, 2), "10:00", "19:00", 9),
    ]
    temp_db.save_staff_days(7, october, 1)
    stats = temp_db.save_staff_days(7, november, 2)
    assert stats["days_new"] == 1

    days = temp_db.load_staff_days(7)
    assert len(days) == 2
    result = compute_overtime(days, datetime.date(2026, 10, 26), datetime.date(2026, 11, 8))
    assert result.days_used == 2

    # повторная загрузка того же дня обновляет, а не дублирует
    corrected = [StaffDay("Иванов Иван", datetime.date(2026, 11, 2), "10:00", "20:00", 10)]
    stats = temp_db.save_staff_days(7, corrected, 3)
    assert stats["days_updated"] == 1
    days = {item.day: item.hours for item in temp_db.load_staff_days(7)}
    assert days[datetime.date(2026, 11, 2)] == 10


def test_cluster_periods_merge(temp_db):
    october = ClusterReport(
        blocks=[
            ClusterBlock(
                rig="Sony",
                period_start=datetime.date(2026, 10, 1),
                period_end=datetime.date(2026, 10, 31),
                models_count=1,
                hours=10.0,
                models=[
                    ClusterModel(
                        "oct_model", datetime.datetime(2026, 10, 1, 10), datetime.datetime(2026, 10, 2, 10), 10.0
                    )
                ],
            )
        ]
    )
    november = ClusterReport(
        blocks=[
            ClusterBlock(
                rig="Sony",
                period_start=datetime.date(2026, 11, 1),
                period_end=datetime.date(2026, 11, 30),
                models_count=1,
                hours=20.0,
                models=[
                    ClusterModel(
                        "nov_model", datetime.datetime(2026, 11, 1, 10), datetime.datetime(2026, 11, 2, 10), 20.0
                    )
                ],
            )
        ]
    )
    temp_db.save_cluster(7, october, 1)
    temp_db.save_cluster(7, november, 2)

    loaded = temp_db.load_cluster(7)
    assert sum(len(block.models) for block in loaded.blocks) == 2

    october_only = filter_cluster_by_period(
        loaded, datetime.date(2026, 10, 1), datetime.date(2026, 10, 31)
    )
    names = [model.name for block in october_only.blocks for model in block.models]
    assert names == ["oct_model"]


def test_summary_blocks_survive_same_period(temp_db):
    sony = ClusterBlock(
        rig="Sony", period_start=datetime.date(2026, 10, 5), period_end=datetime.date(2026, 10, 11),
        models_count=10, photos_count=100, hours=5.5,
    )
    gopro = ClusterBlock(
        rig="GoPro", period_start=datetime.date(2026, 10, 5), period_end=datetime.date(2026, 10, 11),
        models_count=3, photos_count=0, hours=2.5,
    )
    temp_db.save_cluster(7, ClusterReport(blocks=[sony]), 1)
    temp_db.save_cluster(7, ClusterReport(blocks=[gopro]), 2)

    loaded = temp_db.load_cluster(7)
    assert {(block.rig, block.models_count) for block in loaded.blocks} == {("Sony", 10), ("GoPro", 3)}


def test_reset_user(temp_db):
    temp_db.save_zones(
        7,
        _zones_snapshot([(1, datetime.date(2026, 10, 6), [_model(1, "a")])]),
        1,
    )
    temp_db.set_setting(7, "note", "текст")
    temp_db.save_upload(7, "zones", "z.xlsx", "storage/uploads/z.xlsx", "hash", 10)
    temp_db.reset_user(7)
    assert temp_db.load_zones(7).zones == []
    assert temp_db.get_setting(7, "note") is None
    assert temp_db.get_status(7)["zones"]["zones"] == 0
    assert temp_db.last_upload(7, "zones") is None


def test_migrate_legacy_staff(temp_db, tmp_path, staff_file):
    import json
    import uuid

    legacy_dir = tmp_path / f"legacy_{uuid.uuid4().hex[:8]}"
    legacy_dir.mkdir()
    (legacy_dir / "staff.json").write_text(
        json.dumps({"7": str(staff_file)}), encoding="utf-8"
    )
    assert temp_db.migrate_legacy_staff(legacy_dir) == 1
    assert len(temp_db.load_staff_days(7)) == 372
    assert (legacy_dir / "staff.json.migrated").exists()
    # повторный вызов ничего не дублирует
    assert temp_db.migrate_legacy_staff(legacy_dir) == 0
