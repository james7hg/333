"""Определение типа загруженного файла: зоны, кластер или табель."""
from __future__ import annotations

from pathlib import Path

import openpyxl

ZONES = "zones"
CLUSTER = "cluster"
STAFF = "staff"


def _row_texts(row: tuple) -> set[str]:
    return {str(value).strip().lower() for value in row if value is not None}


def detect_xlsx_kind(path: str | Path) -> str | None:
    """Возвращает 'zones' | 'staff' | None для книги Excel.

    Смотрим не имена листов (месяц в названии листа ещё не значит, что это
    табель), а содержимое первых строк: так файл зон с листом «Октябрь» больше
    не уедет в табель.
    """
    try:
        workbook = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception:
        return None

    zones_marker = False
    has_date = False
    has_staff_time = False
    try:
        for sheet in workbook.worksheets:
            for row in sheet.iter_rows(min_row=1, max_row=10, values_only=True):
                texts = _row_texts(row)
                if "камера" in texts or "сдача" in texts:
                    zones_marker = True
                if "дата" in texts:
                    has_date = True
                if {"часы", "время прихода", "время ухода"} & texts:
                    has_staff_time = True
    finally:
        workbook.close()

    if zones_marker:
        return ZONES
    if has_date and has_staff_time:
        return STAFF
    return None


def detect_docx_kind(path: str | Path) -> str | None:
    """Word-файл считаем отчётом кластера, если в нём есть характерный заголовок."""
    try:
        from docx import Document

        document = Document(path)
        text = " ".join(p.text for p in document.paragraphs).upper()
    except Exception:
        return None
    if "ОТЧЁТ ПО МОДЕЛЯМ" in text:
        return CLUSTER
    return None
