"""Расчёты слайда 1: сдача по срокам зон.

Главная цифра отчёта — «на данный момент сдали».

* ``done_percent`` — модели зон, срок сдачи которых наступил к концу периода,
  делённые на **все** модели без исключённых (вне зависимости от того,
  известен ли у их зоны срок). Так процент не зависит от качества ведения
  таблицы: если у зоны не заполнен срок, её модели остаются в знаменателе
  и просто пока не считаются сданными (решение заказчика, 10.12.2026);
* ``finished_models`` / ``total_models`` — модели на этапе из ``DONE_STAGES``
  от всех моделей. На слайды это больше не выводится, но остаётся в данных:
  по ней видно, насколько производство отстаёт от сроков.
"""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date

from core.config import DONE_STAGES


@dataclass
class ZoneGroup:
    deadline: date | None
    zone_numbers: list[int] = field(default_factory=list)
    models_total: int = 0
    models_finished: int = 0


@dataclass
class Slide1Data:
    done_groups: list[ZoneGroup] = field(default_factory=list)
    next_group: ZoneGroup | None = None
    # Доля сданного объёма от всех моделей Садового кольца.
    done_percent: float = 0.0
    # Справочно: модели на этапе «готово» (DONE_STAGES); на слайды не идёт.
    finished_models: int = 0
    total_models: int = 0
    undated_zones: list[int] = field(default_factory=list)
    undated_models: int = 0


def _group_by_deadline(result) -> dict[date | None, ZoneGroup]:
    models_per_zone: dict[int, int] = defaultdict(int)
    finished_per_zone: dict[int, int] = defaultdict(int)
    for model in result.models:
        if model.excluded:
            continue
        models_per_zone[model.zone_number] += 1
        if model.stage in DONE_STAGES:
            finished_per_zone[model.zone_number] += 1

    groups: dict[date | None, ZoneGroup] = {}
    for zone in result.zones:
        group = groups.setdefault(zone.deadline, ZoneGroup(deadline=zone.deadline))
        group.zone_numbers.append(zone.number)
        group.models_total += models_per_zone.get(zone.number, 0)
        group.models_finished += finished_per_zone.get(zone.number, 0)
    return groups


def build_slide1(result, period_start: date, period_end: date) -> Slide1Data:
    if period_start > period_end:
        raise ValueError("Дата «с» позже даты «по».")

    data = Slide1Data()
    groups = _group_by_deadline(result)

    for deadline, group in sorted(
        ((deadline, group) for deadline, group in groups.items() if deadline is not None),
        key=lambda pair: pair[0],
    ):
        if period_start <= deadline <= period_end:
            data.done_groups.append(group)

    future = [(deadline, group) for deadline, group in groups.items() if deadline and deadline > period_end]
    if future:
        data.next_group = min(future, key=lambda pair: pair[0])[1]

    data.total_models = sum(group.models_total for group in groups.values())
    data.finished_models = sum(group.models_finished for group in groups.values())

    undated = groups.get(None)
    if undated is not None:
        data.undated_zones = sorted(undated.zone_numbers)
        data.undated_models = undated.models_total

    cumulative = sum(
        group.models_total for deadline, group in groups.items()
        if deadline is not None and deadline <= period_end
    )
    data.done_percent = round(cumulative / data.total_models * 100, 1) if data.total_models else 0.0
    return data
