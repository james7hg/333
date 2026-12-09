import datetime
from core.texts import (
    format_thousands, format_hours, format_percent,
    plural_ru, format_zones_list,
)
from core.period import last_month


def test_thousands():
    assert format_thousands(1_394_638) == "1 394 638"
    assert format_thousands(76) == "76"


def test_hours():
    assert format_hours(1759.21) == "1759,21 ч"


def test_percent():
    assert format_percent(16.7) == "16,7%"


def test_plural():
    assert plural_ru(41, "модель", "модели", "моделей") == "модель"
    assert plural_ru(43, "модель", "модели", "моделей") == "модели"
    assert plural_ru(39, "модель", "модели", "моделей") == "моделей"


def test_zones_list():
    assert format_zones_list([10, 11, 12, 13, 14]) == "10, 11, 12, 13 и 14"


def test_period():
    p = last_month(datetime.date(2026, 10, 15))
    assert p.start == datetime.date(2026, 9, 1)
    assert p.end == datetime.date(2026, 9, 30)
