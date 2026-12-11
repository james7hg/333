"""Парсеры реальных и синтетических файлов + классификация типов."""
from __future__ import annotations

import datetime
from pathlib import Path

import pytest

from core.cluster_reader import (
    _parse_period,
    filter_cluster_by_period,
    read_cluster_docx,
    read_cluster_docx_general,
)
from core.detect import CLUSTER, STAFF, ZONES, detect_docx_kind, detect_xlsx_kind
from core.zones_reader import ZonesParseError, read_zones
from tests.factories import write_cluster, write_rig_cluster, write_zones


def test_zones_real_file(zones_file: Path):
    result = read_zones(zones_file)
    assert len(result.zones) == 25
    assert len(result.models) == 302
    assert {zone.number for zone in result.zones} >= {1, 25}
    zone25 = next(zone for zone in result.zones if zone.number == 25)
    assert zone25.deadline is None
    assert any("Зона 25" in problem for problem in result.problems)
    assert {model.stage for model in result.models} == {
        "Не начата", "Построена", "Почищена", "Новый формат", "Контур готов"
    }


def test_zones_rejects_foreign_xlsx(staff_file: Path):
    with pytest.raises(ZonesParseError):
        read_zones(staff_file)


def test_zones_synthetic_and_unknown_camera(tmp_path: Path):
    path = write_zones(
        tmp_path / "zones.xlsx",
        [
            (1, datetime.date(2026, 10, 6), ["model_a", "model_b"]),
            (2, None, ["model_c"]),
        ],
        camera="Canon",
    )
    result = read_zones(path)
    assert [zone.number for zone in result.zones] == [1, 2]
    assert len(result.models) == 3
    assert all(model.camera == "Не указана" for model in result.models)
    assert any("Canon" in problem for problem in result.problems)
    assert any("Зона 2" in problem for problem in result.problems)


def test_cluster_real_file(cluster_file: Path):
    report = read_cluster_docx(cluster_file)
    assert report.blocks == []
    general = read_cluster_docx_general(cluster_file)
    assert len(general.blocks) == 1
    block = general.blocks[0]
    assert block.models_count == 99
    assert len(block.models) == 99
    assert block.period_start == datetime.date(2026, 10, 1)

    filtered = filter_cluster_by_period(
        general, datetime.date(2026, 10, 3), datetime.date(2026, 10, 23)
    )
    by_rig = {item.rig: item for item in filtered.blocks}
    assert by_rig["Sony"].models_count == 74
    assert by_rig["GoPro"].models_count == 2
    assert by_rig["Sony"].hours == 3587.51


def test_cluster_synthetic_periods(tmp_path: Path):
    path = write_cluster(
        tmp_path / "cluster.docx",
        "01.11.2026–30.11.2026",
        [
            ("nov_model_a", datetime.date(2026, 11, 2), 10.5),
            ("nov_model_b", datetime.date(2026, 11, 20), 5.0),
        ],
    )
    report = read_cluster_docx_general(path)
    block = report.blocks[0]
    assert block.period_start == datetime.date(2026, 11, 1)
    assert block.period_end == datetime.date(2026, 11, 30)
    assert block.models_count == 2
    assert block.hours == 15.5

    filtered = filter_cluster_by_period(
        report, datetime.date(2026, 11, 1), datetime.date(2026, 11, 10)
    )
    assert sum(item.models_count for item in filtered.blocks) == 1


def test_rig_cluster_block(tmp_path: Path):
    path = write_rig_cluster(tmp_path / "rig.docx", "Sony", "05.10.2026–11.10.2026", 12, 123.45)
    report = read_cluster_docx(path)
    assert len(report.blocks) == 1
    block = report.blocks[0]
    assert block.rig == "SONY"
    assert block.models_count == 12
    assert block.photos_count == 1000
    assert block.hours == 123.45
    assert block.period_start == datetime.date(2026, 10, 5)
    assert filter_cluster_by_period(report, datetime.date(2026, 10, 8), datetime.date(2026, 10, 9)).blocks


def test_period_year_boundary():
    start, end = _parse_period("28.12–05.01.2027")
    assert start == datetime.date(2026, 12, 28)
    assert end == datetime.date(2027, 1, 5)

    start, end = _parse_period("01.10.2026–01.11.2026")
    assert start == datetime.date(2026, 10, 1)
    assert end == datetime.date(2026, 11, 1)


def test_detect_kinds(zones_file: Path, cluster_file: Path, staff_file: Path):
    assert detect_xlsx_kind(zones_file) == ZONES
    assert detect_xlsx_kind(staff_file) == STAFF
    assert detect_docx_kind(cluster_file) == CLUSTER
