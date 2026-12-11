"""Расчёт сданного объёма слайда 1."""
from __future__ import annotations

import datetime

import pytest

from core.metrics import build_slide1
from core.zones_reader import Model, ParseResult, Zone


def _model(zone: int, name: str, stage: str = "Не начата", excluded: bool = False) -> Model:
    return Model(
        zone_number=zone,
        name=name,
        camera="Sony",
        note="",
        cleaned=False,
        stage=stage,
        excluded=excluded,
        executor="",
        comment="",
        segment="",
    )


def _result() -> ParseResult:
    return ParseResult(
        zones=[
            Zone(1, "Зона 1", datetime.date(2026, 10, 6)),
            Zone(2, "Зона 2", datetime.date(2026, 10, 16)),
            Zone(3, "Зона 3", None),
        ],
        models=[
            _model(1, "a", "Контур готов"),
            _model(1, "b", "Контур готов"),
            _model(1, "c"),
            _model(1, "d"),
            *[_model(2, f"e{index}") for index in range(6)],
            _model(3, "f"),
            _model(3, "g"),
            _model(2, "excluded", excluded=True),
        ],
    )


def test_done_percent_counts_all_models_including_undated_zones():
    """Зона без срока остаётся в знаменателе: процент не должен зависеть от её даты."""
    data = build_slide1(_result(), datetime.date(2026, 10, 1), datetime.date(2026, 10, 31))
    assert data.total_models == 12
    assert data.finished_models == 2
    assert data.done_percent == 83.3
    assert [group.zone_numbers for group in data.done_groups] == [[1], [2]]
    assert data.next_group is None
    assert data.undated_zones == [3]
    assert data.undated_models == 2


def test_partial_period_and_next_group():
    data = build_slide1(_result(), datetime.date(2026, 10, 1), datetime.date(2026, 10, 10))
    assert [group.zone_numbers for group in data.done_groups] == [[1]]
    assert data.done_percent == 33.3  # 4 из 12
    assert data.next_group is not None
    assert data.next_group.zone_numbers == [2]


def test_undated_zone_never_marks_done_but_stays_in_denominator():
    """Зона без срока не сдаётся, пока ей не проставят дату в таблице.

    done_groups — зоны, сданные внутри периода; done_percent — накопительно
    на конец периода, поэтому зона 3 без срока входит в знаменатель.
    """
    data = build_slide1(_result(), datetime.date(2027, 1, 1), datetime.date(2027, 1, 31))
    assert data.done_groups == []
    assert data.total_models == 12
    assert data.undated_zones == [3]
    assert data.undated_models == 2
    assert data.done_percent == 83.3


def test_real_case_26_10_31_10():
    """Проверка на реальных цифрах заказчика: до 31.10 сдано 246 моделей из 295."""
    zones = [
        Zone(1, "Зона 1", datetime.date(2026, 9, 8)),
        Zone(2, "Зона 2", datetime.date(2026, 10, 16)),
        Zone(3, "Зона 3", datetime.date(2026, 11, 2)),
        Zone(25, "Зона 25 Запрет", None),
    ]
    models = (
        [_model(1, f"m{index}") for index in range(200)]
        + [_model(2, f"n{index}") for index in range(46)]
        + [_model(3, f"o{index}") for index in range(43)]
        + [_model(25, f"u{index}") for index in range(6)]
        + [_model(2, "excluded", excluded=True)]
    )
    data = build_slide1(
        ParseResult(zones=zones, models=models),
        datetime.date(2026, 10, 26),
        datetime.date(2026, 10, 31),
    )
    assert data.total_models == 295
    assert data.done_percent == 83.4
    assert data.next_group.zone_numbers == [3]


def test_reversed_period_raises():
    with pytest.raises(ValueError):
        build_slide1(_result(), datetime.date(2026, 10, 10), datetime.date(2026, 10, 1))


def test_empty_result():
    data = build_slide1(ParseResult(), datetime.date(2026, 10, 1), datetime.date(2026, 10, 31))
    assert data.done_percent == 0.0
    assert data.total_models == 0
    assert data.done_groups == []
