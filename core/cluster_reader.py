"""Чтение Word-отчёта по моделям из кластера.

Поддерживаются два формата заказчика:

1. Отчёт с блоками «ОТЧЁТ ПО МОДЕЛЯМ RIG Sony / RIG GoPro» и таблицей-сводкой.
2. Общий отчёт «ОТЧЁТ ПО МОДЕЛЯМ»: сводная таблица + поштучная таблица моделей.

Парсер ищет таблицы по заголовкам, а не по порядковому номеру, поэтому
добавление лишней таблицы в документ больше не сдвигает цифры.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime

from docx import Document
from docx.table import Table
from docx.text.paragraph import Paragraph


class ClusterParseError(ValueError):
    """Word-файл не является отчётом по моделям."""


@dataclass
class ClusterModel:
    name: str
    started: datetime | None
    ended: datetime | None
    hours: float


@dataclass
class ClusterBlock:
    rig: str
    period_start: date | None
    period_end: date | None
    models_count: int = 0
    photos_count: int = 0
    hours: float = 0.0
    models: list[ClusterModel] = field(default_factory=list)


@dataclass
class ClusterReport:
    blocks: list[ClusterBlock] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)


def rig_from_name(name: str) -> str:
    """Sony или GoPro по названию модели. Непонятный нейминг — GoPro (правка заказчика)."""
    text = str(name).lower()
    if "sony" in text or "nfs" in text or "rig_car" in text:
        return "Sony"
    return "GoPro"


def _to_number(value) -> float:
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value).replace("\u00a0", "").replace(" ", "").replace("ч", "").replace(",", ".")
    text = text.strip()
    try:
        return float(text)
    except ValueError:
        return 0.0


def _norm(value) -> str:
    return re.sub(r"\s+", " ", str(value).replace("\u00a0", " ")).strip()


def _parse_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = _norm(value)
    match = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", text)
    if match:
        day, month, year = match.groups()
        try:
            return date(int(year), int(month), int(day))
        except ValueError:
            return None
    match = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{2})(?!\d)", text)
    if match:
        day, month, year = match.groups()
        try:
            return date(2000 + int(year), int(month), int(day))
        except ValueError:
            return None
    return None


def _parse_datetime(value) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day)
    text = _norm(value)
    match = re.search(
        r"(\d{1,2})\.(\d{1,2})\.(\d{4})[^\d]{0,3}(\d{1,2}):(\d{2})(?::(\d{2}))?", text
    )
    if match:
        day, month, year, hour, minute, second = match.groups()
        try:
            return datetime(int(year), int(month), int(day), int(hour), int(minute), int(second or 0))
        except ValueError:
            return None
    match = re.search(r"(\d{4})-(\d{2})-(\d{2})[T ](\d{2}):(\d{2})(?::(\d{2}))?", text)
    if match:
        year, month, day, hour, minute, second = match.groups()
        try:
            return datetime(int(year), int(month), int(day), int(hour), int(minute), int(second or 0))
        except ValueError:
            return None
    return None


def _parse_period(value: str) -> tuple[date | None, date | None]:
    """Период из строки вида «01.10.2026–01.11.2026» или «28.12–05.01.2027».

    Год берётся из той даты, где он указан; если указан только во второй дате,
    а месяц/день первой больше — считаем, что период начался в прошлом году.
    """
    parts = re.findall(r"(\d{1,2})\.(\d{1,2})(?:\.(\d{2,4}))?", _norm(value))
    if len(parts) < 2:
        return None, None
    (d1, m1, y1), (d2, m2, y2) = parts[0], parts[1]

    def norm_year(raw: str | None) -> int | None:
        if not raw:
            return None
        year = int(raw)
        return year + 2000 if year < 100 else year

    year1, year2 = norm_year(y1), norm_year(y2)
    if year1 and not year2:
        year2 = year1
    if year2 and not year1:
        year1 = year2
        if (int(m1), int(d1)) > (int(m2), int(d2)):
            year1 -= 1
    if not year1 or not year2:
        return None, None
    try:
        return date(year1, int(m1), int(d1)), date(year2, int(m2), int(d2))
    except ValueError:
        return None, None


def _iter_block_items(document):
    """Параграфы и таблицы в порядке документа."""
    for child in document.element.body.iterchildren():
        tag = child.tag.rsplit("}", 1)[-1]
        if tag == "p":
            yield Paragraph(child, document)
        elif tag == "tbl":
            yield Table(child, document)


def _headers(table: Table) -> list[str]:
    if not table.rows:
        return []
    return [_norm(cell.text).lower() for cell in table.rows[0].cells]


def _cell(table: Table, row: int, index: int) -> str:
    try:
        return _norm(table.rows[row].cells[index].text)
    except (IndexError, AttributeError):
        return ""


def _find_index(headers: list[str], *needles: str) -> int | None:
    for index, header in enumerate(headers):
        if any(needle in header for needle in needles):
            return index
    return None


def _summary_from_table(table: Table) -> tuple[int, int, float, date | None, date | None]:
    """Разбирает сводную таблицу по заголовкам колонок."""
    headers = _headers(table)
    models_idx = _find_index(headers, "количество моделей")
    photos_idx = _find_index(headers, "снимк")
    hours_idx = _find_index(headers, "суммарное время", "всего", "часы", "время")
    period_idx = _find_index(headers, "период")

    if models_idx is None or len(table.rows) < 2:
        return 0, 0, 0.0, None, None
    models = int(_to_number(_cell(table, 1, models_idx)))
    photos = int(_to_number(_cell(table, 1, photos_idx))) if photos_idx is not None else 0
    hours = _to_number(_cell(table, 1, hours_idx)) if hours_idx is not None else 0.0
    start = end = None
    if period_idx is not None:
        start, end = _parse_period(_cell(table, 1, period_idx))
    return models, photos, hours, start, end


def _models_from_table(table: Table) -> list[ClusterModel]:
    """Разбирает поштучную таблицу моделей по заголовкам колонок."""
    headers = _headers(table)
    name_idx = _find_index(headers, "модель")
    start_idx = _find_index(headers, "начало")
    end_idx = _find_index(headers, "окончание", "конец")
    hours_idx = _find_index(headers, "всего", "часы", "время")
    if name_idx is None:
        return []

    models: list[ClusterModel] = []
    seen: set[tuple[str, str]] = set()
    for row in range(1, len(table.rows)):
        name = _cell(table, row, name_idx)
        if not name or name.lower() == "итого":
            continue
        started = _parse_datetime(_cell(table, row, start_idx)) if start_idx is not None else None
        ended = _parse_datetime(_cell(table, row, end_idx)) if end_idx is not None else None
        hours = _to_number(_cell(table, row, hours_idx)) if hours_idx is not None else 0.0
        key = (name, started.isoformat() if started else "")
        if key in seen:
            continue
        seen.add(key)
        models.append(ClusterModel(name=name, started=started, ended=ended, hours=hours))
    return models


def _is_summary_table(headers: list[str]) -> bool:
    return "количество моделей" in " ".join(headers)


def _is_models_table(headers: list[str]) -> bool:
    return _find_index(headers, "модель") is not None and _find_index(headers, "начало") is not None


def read_cluster_docx(path) -> ClusterReport:
    """Отчёт с блоками «ОТЧЁТ ПО МОДЕЛЯМ RIG ...»."""
    document = Document(path)
    report = ClusterReport()

    items = list(_iter_block_items(document))
    title_indices = [
        index for index, item in enumerate(items)
        if isinstance(item, Paragraph) and item.text.strip().upper().startswith("ОТЧЁТ ПО МОДЕЛЯМ RIG")
    ]
    if not title_indices:
        report.problems.append("Не найдено ни одного блока «ОТЧЁТ ПО МОДЕЛЯМ RIG …»")
        return report

    for position, title_index in enumerate(title_indices):
        title = items[title_index].text.strip()
        match = re.search(r"RIG\s+([^\s,.;:]+)", title, re.IGNORECASE)
        rig = match.group(1).upper() if match else "ALL"
        block = ClusterBlock(rig=rig, period_start=None, period_end=None)

        end_index = title_indices[position + 1] if position + 1 < len(title_indices) else len(items)
        summary_found = False
        models_found = False
        for item in items[title_index + 1:end_index]:
            if isinstance(item, Paragraph):
                text = item.text.strip()
                if "за период" in text.lower() and block.period_start is None:
                    block.period_start, block.period_end = _parse_period(text)
                continue
            headers = _headers(item)
            if not summary_found and _is_summary_table(headers):
                models, photos, hours, start, end = _summary_from_table(item)
                block.models_count = models
                block.photos_count = photos
                block.hours = hours
                if start and block.period_start is None:
                    block.period_start, block.period_end = start, end
                summary_found = True
            elif not models_found and _is_models_table(headers):
                block.models = _models_from_table(item)
                models_found = True

        if block.period_start is None:
            report.problems.append(f"RIG {rig}: не удалось определить период отчёта.")
        report.blocks.append(block)

    return report


def read_cluster_docx_general(path) -> ClusterReport:
    """Общий отчёт «ОТЧЁТ ПО МОДЕЛЯМ»: сводка + поштучная таблица."""
    document = Document(path)
    report = ClusterReport()
    block = ClusterBlock(rig="ALL", period_start=None, period_end=None)

    for paragraph in document.paragraphs:
        text = paragraph.text.strip()
        if "за период" in text.lower():
            block.period_start, block.period_end = _parse_period(text)
            if block.period_start:
                break

    summary_found = False
    models_found = False
    for table in document.tables:
        headers = _headers(table)
        if not summary_found and _is_summary_table(headers):
            models, photos, hours, start, end = _summary_from_table(table)
            block.models_count = models
            block.photos_count = photos
            block.hours = hours
            if start and block.period_start is None:
                block.period_start, block.period_end = start, end
            summary_found = True
        elif not models_found and _is_models_table(headers):
            block.models = _models_from_table(table)
            models_found = True

    if not summary_found and not models_found:
        report.problems.append("Не удалось прочитать ни сводную, ни поштучную таблицу моделей.")
        return report

    if block.models:
        block.models_count = block.models_count or len(block.models)
        block.hours = block.hours or round(sum(m.hours for m in block.models), 2)
    report.blocks.append(block)
    return report


def filter_cluster_by_period(report: ClusterReport, d1: date, d2: date) -> ClusterReport:
    """Оставляет модели, завершённые внутри периода; блоки без разбивки — по пересечению."""
    result = ClusterReport()
    seen: set[tuple[str, str]] = set()

    for block in report.blocks:
        if block.models:
            grouped: dict[str, list[ClusterModel]] = {}
            for model in block.models:
                ended = model.ended.date() if model.ended else None
                if ended is not None:
                    if not (d1 <= ended <= d2):
                        continue
                elif block.period_start and block.period_end:
                    if block.period_end < d1 or block.period_start > d2:
                        continue
                key = (model.name, model.started.isoformat() if model.started else "")
                if key in seen:
                    continue
                seen.add(key)
                rig = block.rig if block.rig and block.rig != "ALL" else rig_from_name(model.name)
                grouped.setdefault(rig, []).append(model)

            for rig, models in grouped.items():
                result.blocks.append(
                    ClusterBlock(
                        rig=rig,
                        period_start=d1,
                        period_end=d2,
                        models_count=len(models),
                        photos_count=0,
                        hours=round(sum(model.hours for model in models), 2),
                        models=models,
                    )
                )
            continue

        if block.period_start and block.period_end:
            if block.period_end < d1 or block.period_start > d2:
                continue
        result.blocks.append(block)

    return result
