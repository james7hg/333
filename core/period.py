"""Расчёт периода отчёта: неделя/месяц/произвольный."""
from datetime import date, timedelta
from dataclasses import dataclass


@dataclass
class Period:
    start: date
    end: date

    def contains(self, d: date) -> bool:
        return self.start <= d <= self.end

    def overlaps(self, other: "Period") -> bool:
        return not (self.end < other.start or self.start > other.end)

    def __str__(self):
        return f"{self.start.strftime('%d.%m.%Y')}–{self.end.strftime('%d.%m.%Y')}"


def this_week(today: date | None = None) -> Period:
    today = today or date.today()
    monday = today - timedelta(days=today.weekday())
    return Period(monday, today)


def last_week(today: date | None = None) -> Period:
    today = today or date.today()
    this_monday = today - timedelta(days=today.weekday())
    last_monday = this_monday - timedelta(days=7)
    last_sunday = last_monday + timedelta(days=6)
    return Period(last_monday, last_sunday)


def this_month(today: date | None = None) -> Period:
    today = today or date.today()
    return Period(today.replace(day=1), today)


def last_month(today: date | None = None) -> Period:
    today = today or date.today()
    first_this = today.replace(day=1)
    last_prev = first_this - timedelta(days=1)
    first_prev = last_prev.replace(day=1)
    return Period(first_prev, last_prev)


def custom(start: date, end: date) -> Period:
    if start > end:
        raise ValueError("Дата 'с' не может быть позже даты 'по'")
    return Period(start, end)
