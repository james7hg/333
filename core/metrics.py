"""Расчёты для слайдов на основе данных Excel."""
from dataclasses import dataclass, field
from datetime import date
from collections import defaultdict

from .zones_reader import Zone, Model, ParseResult


@dataclass
class ZoneGroup:
    deadline: date | None
    zone_numbers: list[int] = field(default_factory=list)
    models_total: int = 0


@dataclass
class Slide1Data:
    done_groups: list[ZoneGroup] = field(default_factory=list)
    next_group: ZoneGroup | None = None
    done_percent: float = 0.0


def _group_by_deadline(zones, models):
    groups = {}
    models_per_zone = defaultdict(int)
    for m in models:
        if not m.excluded:
            models_per_zone[m.zone_number] += 1
    for z in zones:
        key = z.deadline
        if key not in groups:
            groups[key] = ZoneGroup(deadline=key)
        groups[key].zone_numbers.append(z.number)
        groups[key].models_total += models_per_zone[z.number]
    return groups


def build_slide1(result, period_start, period_end):
    data = Slide1Data()
    groups = _group_by_deadline(result.zones, result.models)
    all_models = sum(1 for m in result.models if not m.excluded)
    if all_models == 0:
        return data

    done_models = 0
    for deadline, group in sorted(
        ((d, g) for d, g in groups.items() if d is not None),
        key=lambda x: x[0],
    ):
        if period_start <= deadline <= period_end:
            data.done_groups.append(group)
            done_models += group.models_total

    cumulative = sum(
        g.models_total for d, g in groups.items()
        if d is not None and d <= period_end
    )
    data.done_percent = round(cumulative / all_models * 100, 1)

    future = [(d, g) for d, g in groups.items() if d is not None and d > period_end]
    if future:
        data.next_group = min(future, key=lambda x: x[0])[1]

    return data
