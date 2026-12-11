"""Чтение Excel «Садовое — сдача по зонам».

Парсер больше не полагается на «магические» индексы колонок: колонки ищутся по
шапке, зона определяется по строке-маркеру «сдача», а если файл не похож на
таблицу зон — поднимается :class:`ZonesParseError`, и бот честно сообщает об
ошибке вместо того, чтобы молча собрать мусор.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path

import pandas as pd


class ZonesParseError(ValueError):
    """Файл не является таблицей зон в ожидаемом формате."""


@dataclass
class Zone:
    number: int
    name: str
    deadline: date | None


@dataclass
class Model:
    zone_number: int
    name: str
    camera: str
    note: str
    cleaned: bool
    stage: str
    excluded: bool
    executor: str
    comment: str
    segment: str


@dataclass
class ParseResult:
    zones: list[Zone] = field(default_factory=list)
    models: list[Model] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)


NAME_RE = re.compile(r"зон[аы]\s*№?\s*(\d+)", re.IGNORECASE)
STOP_MARKERS = {"новые"}
ZONE_MARKERS = {"сдача"}

# Колонки по умолчанию — стандартный шаблон заказчика (индексы с нуля).
DEFAULT_COLUMNS = {
    "camera": 3,
    "cleaned": 4,
    "build_path": 5,
    "clean_path": 6,
    "executor": 7,
    "new_format": 9,
    "contour": 10,
    "comment": 11,
    "segment": 12,
}

HEADER_ALIASES = {
    "camera": ("камер",),
    "cleaned": ("чистк",),
    "build_path": ("построени",),
    "clean_path": ("почищен",),
    "executor": ("исполнит",),
    "new_format": ("новый формат",),
    "contour": ("контур",),
    "comment": ("комент",),
    "segment": ("сегмент",),
}


def _norm(value) -> str:
    """Строка из ячейки без nan, лишних пробелов и html-переводов строк."""
    if value is None:
        return ""
    if isinstance(value, float) and value != value:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    text = str(value).strip()
    text = re.sub(r"<br\s*/?>", " ", text, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", text).strip()


def _parse_date(value) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = _norm(value)
    if not text:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(text.split(" ")[0], fmt).date()
        except ValueError:
            continue
    return None


def _parse_bool(value) -> bool:
    return _norm(value).lower() in {"да", "yes", "true", "1", "y"}


def _camera(value: str) -> tuple[str, bool]:
    """Возвращает (название камеры, распознана ли она)."""
    text = _norm(value).lower()
    if "sony" in text:
        return "Sony", True
    if "gopro" in text:
        return "GoPro", True
    if not text:
        return "Не указана", True
    return "Не указана", False


def _stage(row: pd.Series, columns: dict[str, int]) -> str:
    if _norm(row.get(columns["contour"], "")):
        return "Контур готов"
    if _norm(row.get(columns["new_format"], "")):
        return "Новый формат"
    if _norm(row.get(columns["clean_path"], "")):
        return "Почищена"
    if _norm(row.get(columns["build_path"], "")):
        return "Построена"
    return "Не начата"


def _looks_like_zones(frame: pd.DataFrame) -> bool:
    for _, row in frame.head(20).iterrows():
        if any(_norm(value).lower() in ZONE_MARKERS for value in row[:8]):
            return True
    return False


def _header_columns(header: list[str], df: pd.DataFrame, header_idx: int) -> tuple[dict[str, int], list[str]]:
    """Ищет колонки по шапке; при промахе использует стандартную раскладку."""
    problems: list[str] = []
    columns: dict[str, int] = {}
    used: set[int] = set()
    for key, aliases in HEADER_ALIASES.items():
        found = None
        for idx, label in enumerate(header):
            low = label.lower()
            if any(alias in low for alias in aliases):
                found = idx
                break
        if found is None:
            found = DEFAULT_COLUMNS[key]
            problems.append(
                f"Не нашёл колонку «{key}» в шапке — использую колонку №{found + 1} по шаблону."
            )
        columns[key] = found
        used.add(found)

    status_col = None
    for idx in range(len(header) - 1, -1, -1):
        if idx in used or idx == 0:
            continue
        values = df.iloc[header_idx + 1:, idx].astype(str).str.lower()
        if values.str.contains("отмен|отлож", regex=True).any():
            status_col = idx
            break
    columns["status"] = status_col if status_col is not None else 14
    return columns, problems


def _pick_sheet(path: str | Path) -> pd.DataFrame:
    try:
        workbook = pd.ExcelFile(path)
    except Exception as exc:  # битый файл или не Excel
        raise ZonesParseError(f"Не удалось открыть Excel: {exc}") from exc

    for sheet in workbook.sheet_names:
        try:
            frame = workbook.parse(sheet, header=None)
        except Exception:
            continue
        if _looks_like_zones(frame):
            return frame
    raise ZonesParseError(
        "В книге нет ни одной строки-маркера «сдача» — это не таблица зон "
        "«Садовое — сдача по зонам»."
    )


def read_zones(path: str | Path) -> ParseResult:
    result = ParseResult()
    df = _pick_sheet(path)
    if df.empty:
        raise ZonesParseError("Файл пустой.")

    header_idx = None
    for idx in range(min(15, len(df))):
        labels = [_norm(value).lower() for value in df.iloc[idx]]
        if any("камер" in label for label in labels):
            header_idx = idx
            break
    if header_idx is None:
        header_idx = 0
        result.problems.append("Не нашёл шапку таблицы — разбираю по шаблону колонок.")

    header = [_norm(value) for value in df.iloc[header_idx]]
    columns, header_problems = _header_columns(header, df, header_idx)
    result.problems.extend(header_problems)

    name_col: int | None = None
    current_zone: Zone | None = None
    seen_zones: set[int] = set()
    seen_models: set[tuple[int, str]] = set()
    duplicate_models = 0

    for _, row in df.iloc[header_idx + 1:].iterrows():
        values = [_norm(value) for value in row]

        if any(value.lower() in ZONE_MARKERS for value in values[:8]):
            name_index = None
            zone_name = ""
            for idx, value in enumerate(values):
                if NAME_RE.search(value):
                    name_index = idx
                    zone_name = value
                    break
            if name_index is None:
                result.problems.append(
                    f"Строка «сдача» без названия зоны: {[v for v in values[:4] if v]}"
                )
                continue
            if name_col is None:
                name_col = name_index

            zone_number = int(NAME_RE.search(zone_name).group(1))
            deadline = None
            preferred = [name_index - 1] + list(range(len(values)))
            for idx in preferred:
                if idx < 0 or idx >= len(values) or idx == name_index:
                    continue
                deadline = _parse_date(row.get(idx))
                if deadline:
                    break

            if deadline is None:
                result.problems.append(f"Зона {zone_number}: нет даты сдачи («Без срока»).")
            if zone_number in seen_zones:
                result.problems.append(f"Зона {zone_number} встречается в файле больше одного раза.")
            seen_zones.add(zone_number)
            current_zone = Zone(zone_number, zone_name, deadline)
            result.zones.append(current_zone)
            continue

        if name_col is None or name_col >= len(values):
            continue
        model_name = values[name_col]
        if not model_name:
            continue
        if model_name.lower() in STOP_MARKERS:
            break
        if model_name.lower() in ZONE_MARKERS:
            continue
        if current_zone is None:
            result.problems.append(f"Модель «{model_name}» вне зоны — пропущена.")
            continue

        camera, camera_ok = _camera(values[columns["camera"]] if columns["camera"] < len(values) else "")
        if not camera_ok:
            raw = values[columns["camera"]] if columns["camera"] < len(values) else ""
            result.problems.append(
                f"Модель «{model_name}»: в колонке камеры неожиданное значение «{raw}» — записано «Не указана»."
            )

        status_value = values[columns["status"]] if columns["status"] < len(values) else ""
        status_low = status_value.lower()
        excluded = "отмен" in status_low or "отложен" in status_low

        key = (current_zone.number, model_name)
        if key in seen_models:
            duplicate_models += 1
        seen_models.add(key)

        result.models.append(
            Model(
                zone_number=current_zone.number,
                name=model_name,
                camera=camera,
                note=values[0] if values and values[0] and not values[0].isdigit() else "",
                cleaned=_parse_bool(values[columns["cleaned"]] if columns["cleaned"] < len(values) else ""),
                stage=_stage(row, columns),
                excluded=excluded,
                executor=values[columns["executor"]] if columns["executor"] < len(values) else "",
                comment=values[columns["comment"]] if columns["comment"] < len(values) else "",
                segment=values[columns["segment"]] if columns["segment"] < len(values) else "",
            )
        )

    if duplicate_models:
        result.problems.append(
            f"В файле {duplicate_models} повторяющихся названий моделей — в базе останется последняя версия."
        )
    if not result.zones:
        raise ZonesParseError(
            "Не удалось найти ни одной зоны: нет строк «сдача» с названием вида «Зона 3»."
        )
    return result
