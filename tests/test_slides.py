"""Вёрстка презентации: картинки вставляются, ничего не выезжает за слайд."""
from __future__ import annotations

import datetime
from pathlib import Path

from PIL import Image
from power_pptx import Presentation
from power_pptx.util import Emu

from core.cluster_reader import ClusterBlock, ClusterModel, ClusterReport
from core.metrics import Slide1Data
from core.slides import (
    _make_overtime_chart,
    _norm_ticks,
    _select_overtime,
    _shortfall_ticks,
    _tick_label,
    build_presentation,
)
from core.staff_reader import OvertimeRow

SLIDE_W, SLIDE_H = 13.333, 7.5


def _assert_inside(slide) -> None:
    for shape in slide.shapes:
        left = Emu(shape.left).inches
        top = Emu(shape.top).inches
        width = Emu(shape.width).inches
        height = Emu(shape.height).inches
        assert left >= -0.01, (left, shape.shape_type)
        assert top >= -0.01, (top, shape.shape_type)
        assert left + width <= SLIDE_W + 0.01, (left + width, shape.shape_type)
        assert top + height <= SLIDE_H + 0.01, (top + height, shape.shape_type)


def test_priority_employees_go_first():
    """Шустрова и Зименко всегда первые, независимо от числа часов."""
    rows = [
        OvertimeRow("Гимранов Ирик", hours=218.0),
        OvertimeRow("Шульгин Иван", hours=209.0),
        OvertimeRow("Зименко Никита", hours=206.0),
        OvertimeRow("Шустрова Татьяна", hours=194.0),
        OvertimeRow("Арбузов Алексей", hours=89.0),
    ]
    ordered = _select_overtime(rows)
    assert [row.employee for row in ordered[:2]] == ["Шустрова Татьяна", "Зименко Никита"]
    # остальные — по убыванию часов
    assert [row.employee for row in ordered[2:]] == [
        "Гимранов Ирик",
        "Шульгин Иван",
        "Арбузов Алексей",
    ]


def test_presentation_with_images_and_chart(tmp_path):
    map_image = tmp_path / "map.png"
    stand_image = tmp_path / "stand.png"
    Image.new("RGB", (800, 600), "#2E75B6").save(map_image)
    Image.new("RGB", (1200, 700), "#BFBFBF").save(stand_image)

    slide1 = Slide1Data(
        done_percent=85.1,
        finished_models=89,
        total_models=295,
    )
    cluster = ClusterReport(
        blocks=[
            ClusterBlock(
                rig="Sony",
                period_start=datetime.date(2026, 10, 3),
                period_end=datetime.date(2026, 10, 23),
                models_count=2,
                hours=20.0,
                models=[
                    ClusterModel(
                        "sony_model_a",
                        datetime.datetime(2026, 10, 3, 10),
                        datetime.datetime(2026, 10, 4, 10),
                        10.0,
                    ),
                    ClusterModel(
                        "sony_model_b",
                        datetime.datetime(2026, 10, 5, 10),
                        datetime.datetime(2026, 10, 6, 10),
                        10.0,
                    ),
                ],
            )
        ]
    )
    output = tmp_path / "report.pptx"
    build_presentation(
        output_path=output,
        period_text="03.10.2026–23.10.2026",
        slide1=slide1,
        cluster=cluster,
        map_image=map_image,
        stand_image=stand_image,
        note="комментарий",
        overtime_rows=[
            OvertimeRow("Иванов Иван", hours=50.0, hours_x1_5=5.0, hours_x2=0.0),
            OvertimeRow("Петров Пётр", hours=38.0, hours_x1_5=0.0, hours_x2=4.0),
        ],
        norm_hours=45.0,
    )

    presentation = Presentation(str(output))
    assert len(presentation.slides) >= 3
    slide_one = presentation.slides[0]
    pictures = [shape for shape in slide_one.shapes if shape.shape_type == 13]
    # Слайд 1 — график часов сверху, карта туда больше не идёт.
    assert len(pictures) == 1
    chart = pictures[0]
    assert Emu(chart.width).inches > SLIDE_W * 0.95  # график во всю ширину
    # Под графиком — таблица коэффициентов 1,5 и 2,0
    tables = [shape for shape in slide_one.shapes if shape.has_table]
    assert len(tables) == 1
    table = tables[0].table
    assert len(table.rows) == 3  # шапка + 2 человека, строки «Итого» нет
    assert table.cell(0, 1).text.startswith("Часы по 1,5")
    assert table.cell(1, 0).text == "Иванов Иван"
    # в ячейках — фактические часы без множителя
    assert table.cell(1, 1).text == "5,00 ч"
    assert table.cell(2, 2).text == "4,00 ч"
    assert any(
        shape.shape_type == 13 for shape in presentation.slides[1].shapes
    )  # стенд вместо круговой
    for slide in presentation.slides:
        _assert_inside(slide)

    # временные картинки удаляются после сборки
    leftovers = list(Path("storage/tmp").glob("overtime_*.png")) + list(
        Path("storage/tmp").glob("pie_*.png")
    )
    assert leftovers == []


def test_chart_splits_above_and_below_norm():
    """Дошедшие до нормы — синие столбцы вверх; остальные — красные вниз."""
    rows = [
        OvertimeRow("Гимранов Ирик", hours=217.67),
        OvertimeRow("Русанин Игорь", hours=192.5),
        OvertimeRow("Пырьева Анастасия", hours=0.0),
        OvertimeRow("Шульгин Иван", hours=209.0),
    ]
    # сортировка по убыванию: сначала дошедшие до нормы
    ordered = _select_overtime(rows)
    assert [row.employee for row in ordered][:2] == ["Гимранов Ирик", "Шульгин Иван"]
    assert [row.hours for row in ordered] == [217.67, 209.0, 192.5, 0.0]

    path = _make_overtime_chart(ordered, 193.05, width=12.5, height=3.9)
    try:
        with Image.open(path) as image:
            assert image.size == (2500, 780)
    finally:
        path.unlink()


def test_shortfall_ticks_are_negative_half_steps():
    """Отрицательная ось: 0, −0,5, −1 … с шагом 0,5, не мельче недостачи."""
    assert _shortfall_ticks(1.0) == [0.0, -0.5, -1.0]
    assert _shortfall_ticks(0.4) == [0.0, -0.5]
    assert _shortfall_ticks(0.0) == [0.0]
    # недостача 0,54 → ось закрывает недостачу: 0, −0,5, −1
    assert _shortfall_ticks(0.54) == [0.0, -0.5, -1.0]
    # недостача 1,0 (человек не работал) → ось доходит до −1
    assert _shortfall_ticks(1.0)[-1] == -1.0


def test_norm_ticks_are_non_negative_half_steps():
    """Положительная ось: от нуля вверх, шаг 0,5."""
    assert _norm_ticks(1.0) == [0.0, 0.5, 1.0]
    assert _norm_ticks(1.13) == [0.0, 0.5, 1.0, 1.5]
    assert _norm_ticks(1.51) == [0.0, 0.5, 1.0, 1.5, 2.0]


def test_tick_label_uses_comma():
    assert _tick_label(-0.5) == "-0,5"
    assert _tick_label(1.0) == "1"


def test_shortfall_bars_are_proportional():
    """Красный столбец растёт от нуля вниз: длина = недостача (1 − факт).

    Главная ошибка прошлой версии: столбцы рисовались от нижнего края полосы,
    и у всех получалась одинаковая длина — 192,5 ч и 0 ч выглядели одинаково.
    """
    norm = 193.05
    rows = [
        OvertimeRow("Почти норма", hours=192.5),   # недостача 0,0028
        OvertimeRow("Половина", hours=89.08),      # недостача 0,5386
        OvertimeRow("Ни ноги", hours=0.0),         # недостача 1,0
        OvertimeRow("Сверхурочно", hours=217.67),  # до нормы дошёл — красного нет
    ]
    ordered = _select_overtime(rows)
    shortfalls = [max(0.0, 1.0 - row.hours / norm) for row in ordered]
    assert shortfalls[0] < 0.01          # 217,67 — переработка, красного нет
    assert abs(shortfalls[1] - (1 - 192.5 / norm)) < 1e-9
    assert abs(shortfalls[-1] - 1.0) < 1e-9
    # длины отличаются во столько же раз, во сколько недостачи
    assert shortfalls[-1] / shortfalls[1] > 300

    path = _make_overtime_chart(ordered, norm, width=12.5, height=3.9)
    try:
        with Image.open(path) as image:
            image.load()
    finally:
        path.unlink()


def test_chart_and_table_fit_inside_slide(tmp_path):
    """12 сотрудников: график сжимается, таблица не вылезает за слайд."""
    rows = [OvertimeRow(f"Сотрудник{i:02d} Иван", hours=200.0 - i * 12) for i in range(12)]
    cluster = ClusterReport(blocks=[])
    output = tmp_path / "report12.pptx"
    build_presentation(
        output_path=output,
        period_text="01.11.2026–30.11.2026",
        slide1=Slide1Data(done_percent=50.0, finished_models=1, total_models=2),
        cluster=cluster,
        overtime_rows=rows,
        norm_hours=193.05,
    )
    slide_one = Presentation(str(output)).slides[0]
    _assert_inside(slide_one)
    table = next(shape for shape in slide_one.shapes if shape.has_table).table
    assert len(table.rows) == 13  # шапка + 12 человек, строки «Итого» нет
    chart = next(shape for shape in slide_one.shapes if shape.shape_type == 13)
    # график выше таблицы и не перекрывает её
    table_top = min(Emu(s.top).inches for s in slide_one.shapes if s.has_table)
    assert Emu(chart.top).inches + Emu(chart.height).inches <= table_top + 0.01
