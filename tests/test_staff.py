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


def test_personal_rest_days():
    """У трёх сотрудников сменный график: выходные не суббота-воскресенье."""
    # будни 05–08.10 и выходные 09–10.10 берём без праздников,
    # чтобы проверить именно личный график
    assert is_rest_day(datetime.date(2026, 10, 9), "Русанин Игорь")  # пятница
    assert is_rest_day(datetime.date(2026, 10, 10), "Русанин Игорь")  # суббота
    assert not is_rest_day(datetime.date(2026, 10, 7), "Русанин Игорь")  # среда

    # Изюмова: график вт–сб, выходные воскресенье и понедельник
    assert is_rest_day(datetime.date(2026, 10, 5), "Изюмова Екатерина")  # понедельник
    assert is_rest_day(datetime.date(2026, 10, 11), "Изюмова Екатерина")  # воскресенье
    assert not is_rest_day(datetime.date(2026, 10, 6), "Изюмова Екатерина")  # вторник

    # Гимранов: график пт–вт, выходные среда и четверг
    assert is_rest_day(datetime.date(2026, 10, 7), "Гимранов Ирик")  # среда
    assert is_rest_day(datetime.date(2026, 10, 8), "Гимранов Ирик")  # четверг
    assert not is_rest_day(datetime.date(2026, 10, 9), "Гимранов Ирик")  # пятница

    # остальные — стандартная неделя
    assert is_rest_day(datetime.date(2026, 10, 10), "Шульгин Иван")  # суббота
    assert not is_rest_day(datetime.date(2026, 10, 9), "Шульгин Иван")  # пятница


def test_holiday_overrides_personal_schedule():
    """Праздники и переносы действуют для всех, даже со сменным графиком."""
    # 4 ноября 2026 — среда: у Русанина это рабочий день по графику, но праздник
    assert is_rest_day(datetime.date(2026, 11, 4), "Русанин Игорь")
    assert is_rest_day(datetime.date(2026, 11, 4), "Шульгин Иван")


def test_full_week_without_overtime():
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 5) + datetime.timedelta(days=offset), "10:00", "19:00", 9)
        for offset in range(5)
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 5), datetime.date(2026, 10, 11))
    row = result.rows[0]
    assert row.employee == "Иванов Иван"
    assert row.hours == 45.0  # 9 ч × 5 дней, без коэффициентов
    assert row.hours_x1_5 == 0.0
    assert row.hours_x2 == 0.0
    assert result.norm_hours == 45.0  # норма недели
    assert row.shifts == 1.0  # ровно одна смена


def test_weekend_hours_go_to_x2_and_carry_no_multiplier():
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 10), "10:00", "15:00", 5),  # суббота
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 10), datetime.date(2026, 10, 10))
    row = result.rows[0]
    # в график идёт фактическое время, а не умноженное на 2
    assert row.hours == 5.0
    assert row.hours_x2 == 5.0
    assert row.hours_x1_5 == 0.0


def test_weekday_overtime_split():
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 5) + datetime.timedelta(days=offset), "10:00", "21:00", 11)
        for offset in range(5)
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 5), datetime.date(2026, 10, 11))
    row = result.rows[0]
    assert row.hours == 55.0  # 11 ч × 5, без коэффициентов
    assert row.hours_x1_5 == 10.0  # по 2 ч сверх 9 за пять дней
    assert row.hours_x2 == 0.0
    assert result.norm_hours == 45.0


def test_two_shift_week():
    """10 ч в будни: 50 ч за неделю — чуть больше одной смены нормы."""
    days = [
        StaffDay("Иванов Иван", datetime.date(2026, 10, 5) + datetime.timedelta(days=offset), "10:00", "20:00", 10)
        for offset in range(5)
    ]
    result = compute_overtime(days, datetime.date(2026, 10, 5), datetime.date(2026, 10, 11))
    row = result.rows[0]
    assert row.hours == 50.0
    assert round(row.shifts, 2) == 1.11  # 50 / 45
    assert row.hours_x1_5 == 5.0  # пять дней по 1 ч сверх 9


def test_period_norm_matches_weeks():
    result = compute_overtime(
        [StaffDay("Иванов Иван", datetime.date(2026, 10, 5), "10:00", "19:00", 9)],
        datetime.date(2026, 10, 1),
        datetime.date(2026, 10, 31),
    )
    # 31 день = 4,43 недели; норма считается от неокруглённого числа недель
    assert result.weeks == 4.43
    assert result.norm_hours == 199.35


def test_two_week_norm_is_90():
    result = compute_overtime(
        [StaffDay("Иванов Иван", datetime.date(2026, 10, 5), "10:00", "19:00", 9)],
        datetime.date(2026, 10, 5),
        datetime.date(2026, 10, 18),
    )
    assert result.norm_hours == 90.0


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
