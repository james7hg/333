"""Фабрики тестовых файлов в форматах заказчика."""
from __future__ import annotations

from datetime import date, datetime
from pathlib import Path

from docx import Document
from openpyxl import Workbook

ZONES_HEADER = [
    "", "зона", ". ", "камера", "чистка облака точек", "построение путь",
    "почищенная модель путь", "исполнитель", "старый формат путь",
    "новый формат путь", "контур путь", "коментарий", "сегмент кластера",
    "исполнитель", "",
]


def write_zones(path: Path, zones: list[tuple[int, date | None, list[str]]], camera: str = "Sony") -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(ZONES_HEADER)
    sheet.append([])
    for number, deadline, models in zones:
        row = ["сдача", datetime(deadline.year, deadline.month, deadline.day) if deadline else "Без срока",
               f"Зона {number} Тестовая"]
        sheet.append(row)
        for model in models:
            line = [""] * 15
            line[2] = model
            line[3] = camera
            line[4] = "да"
            sheet.append(line)
    workbook.save(path)
    return path


def write_staff(path: Path, days: dict[str, dict[date, float]]) -> Path:
    workbook = Workbook()
    sheet = workbook.active
    sheet.cell(row=1, column=1, value=" ")
    sheet.cell(row=1, column=2, value="дата")
    all_days = sorted({day for schedule in days.values() for day in schedule})
    for column, day in enumerate(all_days, start=3):
        sheet.cell(row=1, column=column, value=datetime(day.year, day.month, day.day))

    row = 2
    for employee, schedule in days.items():
        sheet.cell(row=row, column=1, value=employee)
        sheet.cell(row=row, column=2, value="часы")
        sheet.cell(row=row + 1, column=1, value=None)
        sheet.cell(row=row + 1, column=2, value="время прихода")
        sheet.cell(row=row + 2, column=2, value="время ухода ")
        for column, day in enumerate(all_days, start=3):
            hours = schedule.get(day)
            if hours is None:
                continue
            sheet.cell(row=row, column=column, value=hours)
            sheet.cell(row=row + 1, column=column, value=datetime(2026, 1, 1, 10, 0).time())
            end_hour = 19 if hours <= 9 else 22
            sheet.cell(row=row + 2, column=column, value=datetime(2026, 1, 1, end_hour, 0).time())
        row += 3
    workbook.save(path)
    return path


def write_cluster(
    path: Path,
    period_text: str,
    models: list[tuple[str, date, float]],
    total_hours: float | None = None,
) -> Path:
    document = Document()
    document.add_paragraph("ОТЧЁТ ПО МОДЕЛЯМ")
    document.add_paragraph(f"за период {period_text}")
    document.add_paragraph("Назначение отчёта. Сводная отчётность по моделям.")

    total = total_hours if total_hours is not None else round(sum(item[2] for item in models), 2)
    summary = document.add_table(rows=2, cols=3)
    for column, title in enumerate(["Количество моделей", "Суммарное время", "Период отчёта"]):
        summary.cell(0, column).text = title
    summary.cell(1, 0).text = str(len(models))
    summary.cell(1, 1).text = f"{total:.2f} ч".replace(".", ",")
    summary.cell(1, 2).text = period_text

    if models:
        table = document.add_table(rows=1, cols=5)
        for column, title in enumerate(
            ["№", "Модель / датасет", "Начало обработки (UTC)", "Окончание обработки (UTC)", "Всего, ч"]
        ):
            table.cell(0, column).text = title
        for index, (name, ended, hours) in enumerate(models, start=1):
            row = table.add_row()
            row.cells[0].text = str(index)
            row.cells[1].text = name
            row.cells[2].text = f"{ended:%d.%m.%Y} 10:00:00"
            row.cells[3].text = f"{ended:%d.%m.%Y} 12:00:00"
            row.cells[4].text = f"{hours:.2f}".replace(".", ",")
    document.save(path)
    return path


def write_rig_cluster(path: Path, rig: str, period_text: str, models_count: int, hours: float) -> Path:
    document = Document()
    document.add_paragraph(f"ОТЧЁТ ПО МОДЕЛЯМ RIG {rig}")
    document.add_paragraph(f"за период {period_text}")
    table = document.add_table(rows=2, cols=4)
    for column, title in enumerate(
        ["Количество моделей", "Количество снимков", "Суммарное время", "Период отчёта"]
    ):
        table.cell(0, column).text = title
    table.cell(1, 0).text = str(models_count)
    table.cell(1, 1).text = "1000"
    table.cell(1, 2).text = f"{hours:.2f}".replace(".", ",")
    table.cell(1, 3).text = period_text
    document.save(path)
    return path
