"""Пути проекта — не зависят от текущего рабочего каталога.

Раньше пути считались от ``Path("storage")``, поэтому запуск бота из другого
каталога (или из планировщика задач) ломался. Теперь всё привязано к корню
репозитория и может быть переопределено переменными окружения.
"""
from __future__ import annotations

import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parents[1]
STORAGE = Path(os.getenv("GSP_STORAGE_DIR", BASE_DIR / "storage")).resolve()
UPLOADS = STORAGE / "uploads"
REPORTS = STORAGE / "reports"
TMP = STORAGE / "tmp"
DB_PATH = Path(os.getenv("GSP_DB_PATH", STORAGE / "gsp.db")).resolve()
ENV_FILE = BASE_DIR / ".env"


def ensure_dirs() -> None:
    """Создаёт рабочие каталоги (идемпотентно)."""
    for directory in (STORAGE, UPLOADS, REPORTS, TMP):
        directory.mkdir(parents=True, exist_ok=True)
