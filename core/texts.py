"""Форматирование чисел, дат и склонений для отчёта."""


def format_thousands(n: int) -> str:
    return f"{n:,}".replace(",", " ")


def format_hours(h: float) -> str:
    return f"{h:.2f}".replace(".", ",") + " ч"


def format_percent(p: float) -> str:
    return f"{p:.1f}".replace(".", ",") + "%"


def format_date(d) -> str:
    return d.strftime("%d.%m.%Y")


def plural_ru(n: int, one: str, few: str, many: str) -> str:
    n_abs = abs(n) % 100
    if 11 <= n_abs <= 14:
        return many
    last = n_abs % 10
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
    head = ", ".join(str(z) for z in zones[:-1])
    return f"{head} и {zones[-1]}"
