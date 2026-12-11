"""Форматирование чисел/дат/склонений и периоды."""
from __future__ import annotations

import datetime

from core.period import last_month, last_week, this_month, this_week
from core.texts import (
    format_hours,
    format_number,
    format_percent,
    format_thousands,
    format_zones_list,
    plural_ru,
    short_name,
)


def test_number_formatting():
    assert format_thousands(1_394_638) == "1 394 638"
    assert format_number(1759.21, 2) == "1 759,21"
    assert format_hours(1759.21) == "1 759,21 ч"
    assert format_percent(16.7) == "16,7%"
    assert format_percent(85.1) == "85,1%"


def test_plural():
    assert plural_ru(41, "модель", "модели", "моделей") == "модель"
    assert plural_ru(43, "модель", "модели", "моделей") == "модели"
    assert plural_ru(39, "модель", "модели", "моделей") == "моделей"


def test_zones_list():
    assert format_zones_list([10, 11, 12, 13, 14]) == "10, 11, 12, 13 и 14"
    assert format_zones_list([25]) == "25"
    assert format_zones_list([]) == ""


def test_short_name():
    assert short_name("Гимранов Ирик") == "Гимранов И."
    assert short_name("Один") == "Один"
    assert short_name("") == "?"


def test_last_month():
    period = last_month(datetime.date(2026, 10, 15))
    assert period.start == datetime.date(2026, 9, 1)
    assert period.end == datetime.date(2026, 9, 30)


def test_weeks():
    today = datetime.date(2026, 10, 14)  # среда
    current = this_week(today)
    assert current.start == datetime.date(2026, 10, 12)
    assert current.end == today

    previous = last_week(today)
    assert previous.start == datetime.date(2026, 10, 5)
    assert previous.end == datetime.date(2026, 10, 11)


def test_this_month():
    period = this_month(datetime.date(2026, 10, 14))
    assert period.start == datetime.date(2026, 10, 1)
    assert period.end == datetime.date(2026, 10, 14)
