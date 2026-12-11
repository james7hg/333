"""Настройки бизнес-логики из переменных окружения (с разумными значениями по умолчанию).

Все коэффициенты расчёта переработок и порог «готовности» модели вынесены сюда,
чтобы их можно было менять без правки кода и чтобы они были видны в одном месте.
"""
from __future__ import annotations

import os

from dotenv import load_dotenv

from core.paths import ENV_FILE

load_dotenv(ENV_FILE)


def _int(name: str, default: int) -> int:
    try:
        return int(os.getenv(name, str(default)))
    except ValueError:
        return default


def _float(name: str, default: float) -> float:
    try:
        return float(os.getenv(name, str(default)).replace(",", "."))
    except ValueError:
        return default


def _set(name: str, default: str) -> set[str]:
    raw = os.getenv(name, default)
    return {item.strip() for item in raw.split(",") if item.strip()}


MAX_UPLOAD_MB = _int("MAX_UPLOAD_MB", 50)

# Норма и коэффициенты переработки.
WEEK_NORM_HOURS = _float("WEEK_NORM_HOURS", 45.0)
WEEKDAY_NORM_HOURS = _float("WEEKDAY_NORM_HOURS", 9.0)
OVERTIME_MULTIPLIER = _float("OVERTIME_MULTIPLIER", 1.5)
REST_DAY_MULTIPLIER = _float("REST_DAY_MULTIPLIER", 2.0)

# Этапы модели, которые считаются «готовыми» (справочно, на слайды не выводится).
DONE_STAGES = _set("DONE_STAGES", "Контур готов")

DEFAULT_STAND_TEXT = os.getenv("DEFAULT_STAND_TEXT", "на 17 стенде в 1/4")
