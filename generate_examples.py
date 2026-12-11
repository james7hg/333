"""Генерирует примеры презентаций в examples/ из файлов в storage/uploads.

Запуск:  python generate_examples.py
Если файлов нет — положите их в storage/uploads или запустите бота.
"""
from __future__ import annotations

import sys
from datetime import date
from pathlib import Path

from core.cluster_reader import filter_cluster_by_period, read_cluster_docx, read_cluster_docx_general
from core.metrics import build_slide1
from core.paths import UPLOADS
from core.slides import build_presentation
from core.staff_reader import compute_overtime, parse_timesheet
from core.zones_reader import read_zones


def _latest(pattern: str) -> Path | None:
    files = sorted(UPLOADS.glob(pattern))
    return files[-1] if files else None


def main() -> int:
    zones_path = _latest("*зонам*.xlsx")
    cluster_path = _latest("*Report_All_Datasets*.docx")
    if zones_path is None or cluster_path is None:
        print("В storage/uploads нет файлов зон и кластера — сначала загрузите их боту.")
        return 1

    zones = read_zones(zones_path)
    cluster = read_cluster_docx(cluster_path)
    if not cluster.blocks:
        cluster = read_cluster_docx_general(cluster_path)

    staff = _latest("*рабочее*время*.xlsx")
    staff_days = parse_timesheet(staff) if staff else []

    periods = [
        (date(2026, 10, 3), date(2026, 10, 23)),
        (date(2026, 10, 5), date(2026, 10, 8)),
        (date(2026, 10, 12), date(2026, 10, 23)),
    ]
    examples = Path("examples")
    examples.mkdir(exist_ok=True)

    for start, end in periods:
        filtered = filter_cluster_by_period(cluster, start, end)
        if not filtered.blocks:
            print(f"Пропуск {start}–{end}: нет моделей кластера за период.")
            continue
        overtime = compute_overtime(staff_days, start, end).rows if staff_days else None
        output = examples / f"report_{start:%Y%m%d}_{end:%Y%m%d}.pptx"
        build_presentation(
            output_path=output,
            period_text=f"{start:%d.%m.%Y}–{end:%d.%m.%Y}",
            slide1=build_slide1(zones, start, end),
            cluster=filtered,
            note="достраиваются 3 последние модели из голубой зоны",
            overtime_rows=overtime,
        )
        print(f"OK: {output}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
