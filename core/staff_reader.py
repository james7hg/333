"""Табель переработок: разбор дней и расчёт отклонения от нормы.

Разбор и расчёт разделены:

* :func:`parse_timesheet` достаёт из Excel «сырые» дни (сотрудник, дата,
  приход/уход, часы) — их удобно накапливать в базе по месяцам;
* :func:`compute_overtime` считает отклонение за произвольный период уже по
  объединённым дням, поэтому кросс-месячный период больше не теряет данные,
  а частичные недели на краях периода учитываются пропорционально норме.

Часы берутся из табеля как есть (в табеле это «грязные» часы, без вычета
обеда — проверено на реальном файле: 10:05–19:15 = 9,17 ч). Если ячейка пустая
или отрицательная, часы считаются по времени прихода/ухода.
"""
from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path

import openpyxl

from core.calendar_ru import is_rest_day, uncovered_years
from core.config import (
    OVERTIME_MULTIPLIER,
    REST_DAY_MULTIPLIER,
    WEEKDAY_NORM_HOURS,
    WEEK_NORM_HOURS,
)


class StaffParseError(ValueError):
    """Файл не похож на табель переработок."""


@dataclass
class StaffDay:
    employee: str
    day: date
    start: str
    end: str
    hours: float


@dataclass
class OvertimeResult:
    rows: list[tuple[str, float]] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    days_used: int = 0
    employees: int = 0


def _norm(value) -> str:
    return re.sub(r"\s+", " ", str(value)).strip() if value is not None else ""


def _time_text(value) -> str:
    if isinstance(value, datetime):
        return value.strftime("%H:%M")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    text = _norm(value)
    match = re.match(r"^(\d{1,2}):(\d{2})", text)
    if match:
        return f"{int(match.group(1)):02d}:{match.group(2)}"
    return ""


def _minutes(text: str) -> int | None:
    match = re.match(r"^(\d{1,2}):(\d{2})$", text)
    if not match:
        return None
    return int(match.group(1)) * 60 + int(match.group(2))


def _duration_hours(start: str, end: str) -> float:
    first, second = _minutes(start), _minutes(end)
    if first is None or second is None:
        return 0.0
    if second < first:  # смена через полночь
        second += 24 * 60
    return round((second - first) / 60.0, 2)


def _as_hours(value) -> float | None:
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value) if value >= 0 else None
    text = _norm(value).replace(",", ".")
    if not text:
        return None
    try:
        hours = float(text)
    except ValueError:
        return None
    return hours if hours >= 0 else None


def parse_timesheet(path: str | Path) -> list[StaffDay]:
    """Дни из всех листов табеля. Ключ — (сотрудник, дата)."""
    try:
        workbook = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:
        raise StaffParseError(f"Не удалось открыть Excel: {exc}") from exc

    days: dict[tuple[str, date], StaffDay] = {}
    for sheet in workbook.worksheets:
        header_row = None
        for row in range(1, min(10, sheet.max_row) + 1):
            if _norm(sheet.cell(row=row, column=2).value).lower() == "дата":
                header_row = row
                break
        if header_row is None:
            continue

        date_columns: list[tuple[int, date]] = []
        for column in range(3, sheet.max_column + 1):
            value = sheet.cell(row=header_row, column=column).value
            day = None
            if isinstance(value, datetime):
                day = value.date()
            elif isinstance(value, date):
                day = value
            elif isinstance(value, str):
                match = re.search(r"(\d{4})-(\d{2})-(\d{2})|(\d{2})\.(\d{2})\.(\d{4})", value)
                if match:
                    if match.group(1):
                        day = date(int(match.group(1)), int(match.group(2)), int(match.group(3)))
                    else:
                        day = date(int(match.group(6)), int(match.group(5)), int(match.group(4)))
            if day:
                date_columns.append((column, day))
        if not date_columns:
            continue

        for row in range(header_row + 1, sheet.max_row + 1):
            if _norm(sheet.cell(row=row, column=2).value).lower() != "часы":
                continue
            employee = _norm(sheet.cell(row=row, column=1).value)
            if not employee:
                continue
            for column, day in date_columns:
                start = _time_text(sheet.cell(row=row + 1, column=column).value)
                end = _time_text(sheet.cell(row=row + 2, column=column).value)
                hours = _as_hours(sheet.cell(row=row, column=column).value)
                if hours is None:
                    hours = _duration_hours(start, end)
                if hours == 0 and start and end:
                    hours = _duration_hours(start, end)
                days[(employee, day)] = StaffDay(employee, day, start, end, hours)

    if not days:
        raise StaffParseError(
            "Не нашёл ни одного дня: нужен лист с колонкой «дата» и строками «часы» / "
            "«время прихода» / «время ухода»."
        )
    return sorted(days.values(), key=lambda item: (item.employee, item.day))


def _week_size_in_period(year: int, week: int, start: date, end: date) -> int:
    """Сколько календарных дней ISO-недели попадает в период [start, end]."""
    monday = date.fromisocalendar(year, week, 1)
    return sum(1 for offset in range(7) if start <= monday + timedelta(days=offset) <= end)


def compute_overtime(
    days: list[StaffDay],
    start: date,
    end: date,
) -> OvertimeResult:
    """Отклонение от недельной нормы за период по накопленным дням."""
    result = OvertimeResult()
    if not days:
        return result

    years = uncovered_years(start, end)
    if years:
        result.warnings.append(
            "Нет производственного календаря на "
            + ", ".join(str(year) for year in years)
            + " — праздники учтены только как суббота/воскресенье."
        )

    by_employee: dict[str, list[StaffDay]] = defaultdict(list)
    for item in days:
        if start <= item.day <= end:
            by_employee[item.employee].append(item)

    for employee, items in by_employee.items():
        weekly_accrued: dict[tuple[int, int], float] = defaultdict(float)
        for item in items:
            hours = max(0.0, item.hours)
            if is_rest_day(item.day):
                accrued = hours * REST_DAY_MULTIPLIER
            elif hours > WEEKDAY_NORM_HOURS:
                accrued = WEEKDAY_NORM_HOURS + (hours - WEEKDAY_NORM_HOURS) * OVERTIME_MULTIPLIER
            else:
                accrued = hours
            iso = item.day.isocalendar()
            weekly_accrued[(iso[0], iso[1])] += accrued

        total = 0.0
        for (year, week), accrued in weekly_accrued.items():
            covered = _week_size_in_period(year, week, start, end)
            norm = WEEK_NORM_HOURS * covered / 7.0
            total += accrued - norm
        result.rows.append((employee, round(total, 1)))

    result.rows.sort(key=lambda pair: pair[1], reverse=True)
    result.days_used = sum(len(items) for items in by_employee.values())
    result.employees = len(by_employee)
    return result
