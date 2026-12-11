"""Общие фикстуры тестов.

Рабочий каталог тестов — внутри проекта: системный TEMP в этом окружении
может быть недоступен для чтения каталогов, а pytest-плагин tmpdir как раз
пытается их листать. Каталог общий, файлы в нём уникальны по именам.
"""
from __future__ import annotations

import uuid
from pathlib import Path

import pytest


@pytest.fixture()
def tmp_path() -> Path:
    """Общий рабочий каталог для файлов тестов."""
    base = Path("storage/tmp/tests")
    base.mkdir(parents=True, exist_ok=True)
    return base


@pytest.fixture()
def temp_db(tmp_path, monkeypatch):
    """Изолированная SQLite-база на время теста."""
    from storage import db

    monkeypatch.setattr(db, "DB_PATH", tmp_path / f"test_{uuid.uuid4().hex[:8]}.db")
    db.init_db()
    return db


UPLOADS = Path(__file__).resolve().parents[1] / "storage" / "uploads"


def latest(pattern: str) -> Path | None:
    if not UPLOADS.exists():
        return None
    try:
        files = sorted(UPLOADS.glob(pattern))
    except OSError:
        return None
    return files[-1] if files else None


@pytest.fixture(scope="session")
def zones_file() -> Path:
    path = latest("*Садовое*зонам*.xlsx")
    if path is None:
        pytest.skip("нет реального файла зон в storage/uploads")
    return path


@pytest.fixture(scope="session")
def cluster_file() -> Path:
    """Отчёт кластера за 01.10–01.11 — на нём построены ожидания теста (99 моделей)."""
    if not UPLOADS.exists():
        pytest.skip("нет каталога storage/uploads")
    try:
        exact = sorted(UPLOADS.glob("*Report_All_Datasets_01.10-01.11.2026.docx"))
    except OSError:
        pytest.skip("каталог storage/uploads недоступен")
    if exact:
        return exact[-1]
    path = latest("*Report_All_Datasets*.docx")
    if path is None:
        pytest.skip("нет реального файла кластера в storage/uploads")
    return path


@pytest.fixture(scope="session")
def staff_file() -> Path:
    path = latest("*рабочее*время*.xlsx")
    if path is None:
        pytest.skip("нет реального табеля в storage/uploads")
    return path
