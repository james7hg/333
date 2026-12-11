"""Форматирование чисел, дат и склонений для отчёта."""
from __future__ import annotations


def format_number(value: float, decimals: int = 0) -> str:
    """1234567.891 -> «1 234 567,89» (пробел между тысячами, запятая в дробях)."""
    text = f"{value:,.{decimals}f}"
    return text.replace(",", " ").replace(".", ",")


def format_thousands(value: int) -> str:
    return format_number(value, 0)


def format_hours(value: float) -> str:
    return f"{format_number(value, 2)} ч"


def format_percent(value: float) -> str:
    return f"{format_number(value, 1)}%"


def format_date(value) -> str:
    return value.strftime("%d.%m.%Y")


def plural_ru(count: int, one: str, few: str, many: str) -> str:
    count = abs(int(count)) % 100
    if 11 <= count <= 14:
        return many
    last = count % 10
    if last == 1:
        return one
    if 2 <= last <= 4:
        return few
    return many


def format_zones_list(zones: list[int]) -> str:
    if not zones:
        return ""
    if len(zones) == 1:
        return str(zones[0])
    head = ", ".join(str(zone) for zone in zones[:-1])
    return f"{head} и {zones[-1]}"


def short_name(full_name: str) -> str:
    """«Гимранов Ирик» -> «Гимранов И.» (для подписей на графике)."""
    parts = [part for part in str(full_name).split() if part]
    if len(parts) < 2:
        return parts[0] if parts else "?"
    return f"{parts[0]} {parts[1][0]}."
