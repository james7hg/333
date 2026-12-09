"""Чтение Excel «Садовое — сдача по зонам»."""
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
import re

import pandas as pd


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


def _norm(v) -> str:
    """Приводит значение ячейки к строке, обрезая пробелы, <br> и nan."""
    if v is None:
        return ""
    if isinstance(v, float) and v != v:  # nan != nan
        return ""
    try:
        import pandas as pd
        if pd.isna(v):
            return ""
    except Exception:
        pass
    s = str(v).strip()
    s = re.sub(r"<br\s*/?>", "", s, flags=re.IGNORECASE)
    return s.strip()


def _parse_date(v) -> date | None:
    """Пробует превратить ячейку в date. datetime -> .date()."""
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    s = _norm(v)
    if not s:
        return None
    for fmt in ("%Y-%m-%d", "%d.%m.%Y"):
        try:
            return datetime.strptime(s.split(" ")[0], fmt).date()
        except ValueError:
            pass
    return None


def _zone_number_from_name(name: str) -> int | None:
    """'Зона 3 Лубянка-Тверская' -> 3."""
    m = re.search(r"Зона\s+(\d+)", name, flags=re.IGNORECASE)
    return int(m.group(1)) if m else None


def _is_zone_header(row) -> bool:
    """Заголовок зоны: A == 'сдача'."""
    return _norm(row[0]).lower() == "сдача"


def _is_new_section(row) -> bool:
    """Стоп-строка «Новые» в колонке C."""
    return _norm(row[2]).lower() == "новые"


def _stage_from_paths(f, g, j, k) -> str:
    """Этап модели по заполненности колонок."""
    if _norm(k):
        return "Контур готов"
    if _norm(j):
        return "Новый формат"
    if _norm(g):
        return "Почищена"
    if _norm(f):
        return "Построена"
    return "Не начата"


def _camera(v: str) -> tuple[str, bool]:
    """'Sony'/'GoPro' -> (норма, True). Иначе ('Не указана', False)."""
    s = v.lower().strip()
    if s == "sony":
        return "Sony", True
    if s == "gopro":
        return "GoPro", True
    return "Не указана", (s == "")


def read_zones(path: str | Path) -> ParseResult:
    """Читает Excel и возвращает зоны, модели, проблемы."""
    result = ParseResult()
    df = pd.read_excel(path, sheet_name=0, header=None)
    if df.empty:
        result.problems.append("Файл пустой")
        return result

    # Пропускаем первые 2 строки шапки
    df = df.iloc[2:].reset_index(drop=True)
    current_zone: Zone | None = None

    for _, row in df.iterrows():
        a = _norm(row.get(0))
        c = _norm(row.get(2))

        # Стоп-строка «Новые»
        if _is_new_section(row):
            break

        # Заголовок зоны
        if _is_zone_header(row):
            zname = _norm(row.get(2))
            znum = _zone_number_from_name(zname)
            deadline = _parse_date(row.get(1))
            if znum is None:
                result.problems.append(f"Не смог разобрать номер зоны из '{zname}'")
                continue
            if deadline is None:
                result.problems.append(f"Зона {znum}: нет даты сдачи (Без срока)")
            current_zone = Zone(znum, zname, deadline)
            result.zones.append(current_zone)
            continue

        # Модель = любая строка с непустым названием в C внутри зоны
        if not c or current_zone is None:
            continue

        # «Номер» из A: если это не число и не пусто — сохраняем как примечание
        note = a if (a and not a.isdigit()) else ""

        cam, cam_ok = _camera(_norm(row.get(3)))
        if not cam_ok:
            result.problems.append(
                f"Модель '{c}': непонятная камера '{_norm(row.get(3))}' -> 'Не указана'"
            )

        cleaned = _norm(row.get(4)).lower() == "да"
        stage = _stage_from_paths(row.get(5), row.get(6), row.get(9), row.get(10))

        o = _norm(row.get(14)).lower()
        excluded = ("отмена" in o) or ("отложенный" in o)

        model = Model(
            zone_number=current_zone.number,
            name=c,
            camera=cam,
            note=note,
            cleaned=cleaned,
            stage=stage,
            excluded=excluded,
            executor=_norm(row.get(7)),
            comment=_norm(row.get(11)),
            segment=_norm(row.get(12)),
        )
        result.models.append(model)

    if not result.zones:
        result.problems.append(
            "В таблице не найдено ни одной зоны. Это точно файл «Садовое — сдача по зонам»?"
        )

    return result
