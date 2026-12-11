"""Вспомогательные функции бота: безопасные имена файлов и даты."""
from __future__ import annotations

import datetime
from pathlib import Path

from bot.main import _resolve_path, _safe_filename, _to_date


def test_safe_filename_strips_directories():
    assert _safe_filename("..\\..\\evil.xlsx") == "evil.xlsx"
    assert _safe_filename("../../etc/passwd.xlsx") == "passwd.xlsx"
    assert _safe_filename(None) == "file"
    assert _safe_filename("   ") == "file"


def test_safe_filename_sanitizes_symbols():
    assert _safe_filename("отчёт: 2026?.xlsx") == "отчёт_ 2026_.xlsx"
    assert _safe_filename("CON.xlsx") == "_CON.xlsx"
    assert len(_safe_filename("a" * 500 + ".xlsx")) == 120


def test_resolve_path_relative():
    path = _resolve_path("storage/uploads/file.xlsx")
    assert path.is_absolute()
    assert path.name == "file.xlsx"


def test_to_date():
    assert _to_date("03.10.2026") == datetime.date(2026, 10, 3)
