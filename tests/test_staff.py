"""Табель: разбор дней, накопление по месяцам, расчёт переработок."""
from __future__ import annotations

import datetime
from pathlib import Path

from core.calendar_ru import is_rest_day, uncovered_years
from core.staff_reader import StaffDay, compute_overtime, parse_timesheet
from tests.factories import write_staff


def test_calendar():
    assert is_rest_day(datetime.date(2026, 10, 3))  # суббота
    assert is_rest_day(datetime.date(2026, 10, 4))  # воскресенье
    assert not is_rest_day(datetime.date(2026, 10, 5))
    assert is_rest_day(datetime.date(2026, 11, 4))  # праздник
    assert uncovered_years(datetime.date(2028, 1, 1), datetime.date(2028, 1, 5)) == [2028]


def test_full_week_without_overtime():
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 5) + datetime.timedelta(days=offset), "10:00", "19:00", 9)
        for offset in range(5)
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 5), datetime.date(2026, 10, 11))
    assert result.rows == [("Иванов Иван", 0.0)]


def test_weekend_multiplier():
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 10), "10:00", "15:00", 5),  # суббота
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 10), datetime.date(2026, 10, 10))
    # 5 ч * 2 (выходной) = 10 ч против нормы 45 * 1/7 = 6,43 ч
    assert result.rows == [("Иванов Иван", 3.6)]


def test_weekday_overtime():
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 5) + datetime.timedelta(days=offset), "10:00", "21:00", 11)
        for offset in range(5)
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 5), datetime.date(2026, 10, 11))
    assert result.rows == [("Иванов Иван", 15.0)]


def test_partial_week_is_prorated():
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 5) + datetime.timedelta(days=offset), "10:00", "19:00", 9)
        for offset in range(3)
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 5), datetime.date(2026, 10, 7))
    # 27 ч против нормы 45 * 3/7 = 19,29 ч
    assert result.rows == [("Иванов Иван", 7.7)]


def test_period_across_months(tmp_path):
    path = write_staff(
        tmp_path / "staff.xlsx",
        {
            "Иванов Иван": {
                datetime.date(2026, 10, 30): 9,
                datetime.date(2026, 11, 2): 9,
            }
        },
    )
    days = parse_timesheet(path)
    assert {item.day for item in days} == {datetime.date(2026, 10, 30), datetime.date(2026, 11, 2)}
    result = compute_overtime(days, datetime.date(2026, 10, 26), datetime.date(2026, 11, 8))
    assert result.days_used == 2
    assert result.employees == 1


def test_parse_timesheet_real_file(staff_file: Path):
    days = parse_timesheet(staff_file)
    assert len(days) == 372
    assert len({item.employee for item in days}) == 12
    assert all(item.hours >= 0 for item in days)
