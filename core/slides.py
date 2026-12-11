"""Сборка презентации .pptx: 2–3 слайда по данным базы.

Вёрстка пересобрана так, чтобы ничего не выезжало за границы слайда:
графики и картинки масштабируются под отведённую область, длинный текст
переносится, а блоки кластера при необходимости продолжаются на следующем
слайде.
"""
from __future__ import annotations

import logging
import math
import uuid
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patheffects as path_effects
from matplotlib.ticker import FuncFormatter, MultipleLocator
from PIL import Image
from power_pptx import Presentation
from power_pptx.dml.color import RGBColor
from power_pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from power_pptx.util import Inches, Pt

from core.cluster_reader import ClusterReport
from core.config import DEFAULT_STAND_TEXT, WEEK_NORM_HOURS
from core.metrics import Slide1Data
from core.paths import TMP
from core.texts import (
    format_date,
    format_hours,
    format_number,
    format_percent,
    format_thousands,
    format_zones_list,
    plural_ru,
    short_name,
)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
SLIDE_W_AX, SLIDE_H_AX = 13.333, 7.5  # ширина и высота слайда в дюймах
TITLE = "Сдача Садового и Бульварного колец"

# Слайд 1: пределы графика и плотность таблицы коэффициентов.
CHART_HEIGHT = 4.6
CHART_MIN_HEIGHT = 2.4
TABLE_GAP = 0.12
TABLE_ROW_HEIGHT = 0.19

plt.rcParams["font.family"] = "DejaVu Sans"

log = logging.getLogger(__name__)


def _new_temp(name: str) -> Path:
    return TMP / f"{name}_{uuid.uuid4().hex[:8]}.png"


def _add_title(slide, title: str, subtitle: str = "") -> None:
    if title:
        box = slide.shapes.add_textbox(Inches(0.3), Inches(0.12), SLIDE_W - Inches(0.6), Inches(0.6))
        frame = box.text_frame
        frame.word_wrap = True
        paragraph = frame.paragraphs[0]
        paragraph.text = title
        paragraph.alignment = PP_ALIGN.CENTER
        for run in paragraph.runs:
            run.font.size = Pt(26)
            run.font.bold = True

    if not subtitle:
        return
    # без основного заголовка подзаголовок встаёт на его место и крупнее
    top, size = (0.68, 18) if title else (0.12, 26)
    box = slide.shapes.add_textbox(Inches(0.3), Inches(top), SLIDE_W - Inches(0.6), Inches(0.4))
    frame = box.text_frame
    frame.word_wrap = True
    paragraph = frame.paragraphs[0]
    paragraph.text = subtitle
    paragraph.alignment = PP_ALIGN.CENTER
    for run in paragraph.runs:
        run.font.size = Pt(18)


def _add_lines(slide, left: float, top: float, width: float, height: float, lines: list[str], size: int = 11):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    frame = box.text_frame
    frame.word_wrap = True
    frame.vertical_anchor = MSO_ANCHOR.TOP
    first = True
    for text in lines:
        paragraph = frame.paragraphs[0] if first else frame.add_paragraph()
        first = False
        paragraph.text = text
        for run in paragraph.runs:
            run.font.size = Pt(size)
        paragraph.space_after = Pt(3)


def _picture_size(path: Path, max_width: float, max_height: float) -> tuple[float, float]:
    with Image.open(path) as image:
        width, height = image.size
    scale = min(max_width / width, max_height / height)
    return width * scale, height * scale


def _add_picture(slide, path: Path, left: float, top: float, max_width: float, max_height: float):
    """Вставляет картинку в рамку, сохраняя пропорции.

    Раньше размер подгонялся по PNG, из-за чего график не доходил до таблицы
    и оставалась пустая полоса. Теперь рамка считается от места на слайде:
    картинка масштабируется под неё целиком (contain), без искажения.
    """
    with Image.open(path) as image:
        pixel_width, pixel_height = image.size
    scale = min(max_width / pixel_width, max_height / pixel_height)
    width = pixel_width * scale
    height = pixel_height * scale
    # центрируем по горизонтали, прижимаем к верху рамки
    offset_left = left + (max_width - width) / 2
    return slide.shapes.add_picture(
        str(path), Inches(offset_left), Inches(top), Inches(width), Inches(height)
    )


def _make_pie_chart(done_percent: float) -> Path:
    done = round(done_percent, 1)
    in_work = round(100 - done, 1)
    values = [done, in_work]
    labels = [f"Сдано {format_percent(done)}", f"В работе {format_percent(in_work)}"]
    colors = ["#2E75B6", "#BFBFBF"]

    figure, axes = plt.subplots(figsize=(6.2, 5.2), dpi=150)
    wedges, _texts, _autotexts = axes.pie(
        values,
        colors=colors,
        startangle=90,
        counterclock=False,
        explode=(0.03, 0),
        autopct=lambda value: format_percent(value) if value > 0 else "",
        textprops={"fontsize": 13, "color": "white", "fontweight": "bold"},
    )
    axes.set_title("Сдача Садового кольца", fontsize=16, pad=18)
    axes.axis("equal")
    axes.legend(wedges, labels, loc="lower center", bbox_to_anchor=(0.5, -0.12), frameon=False, fontsize=12)

    output = _new_temp("pie")
    figure.savefig(output, bbox_inches="tight", facecolor="white")
    plt.close(figure)
    return output


# Сотрудники, которых в графике ставим первыми (до общей сортировки по часам).
# Порядок в списке = порядок столбцов слева направо.
PRIORITY_EMPLOYEES: tuple[str, ...] = ("шустрова", "зименко")


def _select_overtime(rows: list[tuple[str, float]]) -> list[tuple[str, float]]:
    """Все сотрудники за период: сначала Шустрова и Зименко, затем по часам.

    Приоритетные сотрудники идут в порядке ``PRIORITY_EMPLOYEES``, остальные —
    по убыванию отработанных часов. Лимитов и обрезки нет.
    """
    priority = {
        surname: index
        for index, surname in enumerate(PRIORITY_EMPLOYEES)
    }

    def sort_key(item):
        surname = str(item.employee).split()[0].strip().lower()
        is_priority = surname in priority
        # (0, номер приоритета) — раньше всех; (1, -часы) — остальные по убыванию
        return (
            0 if is_priority else 1,
            priority.get(surname, 0) if is_priority else -item.hours,
        )

    return sorted(rows, key=sort_key)


# Оформление столбцов и осей графика переработок.
# Столбец делится на три части: обычные будни, будни сверх 9 ч, выходные/праздники.
COLOR_REGULAR = "#2E75B6"  # синий — будние часы в пределах 9 ч
COLOR_X1_5 = "#F0A030"  # оранжевый — будни свыше 9 ч (коэффициент 1,5)
COLOR_X2 = "#D9534F"  # красный — выходные и праздники (коэффициент 2,0)
BAR_BLUE = COLOR_REGULAR
BAR_BLUE_EDGE = "#1F4E79"
BAR_RED = COLOR_X2
BAR_RED_EDGE = "#8B1A1A"
NORM_RED = "#C00000"
BAR_WIDTH = 0.62
HOURS_DECIMALS = 1


def _norm_ticks(top_value: float, step: float = 0.5) -> list[float]:
    """Деления положительной оси от 0 до ближайшего шага выше максимума."""
    count = max(1, math.ceil(top_value / step - 1e-9))
    return [index * step for index in range(count + 1)]


def _shortfall_ticks(depth: float, step: float = 0.5) -> list[float]:
    """Деления отрицательной оси вниз от нуля: 0, −0,5, −1 … до глубины недостачи."""
    count = max(0, math.ceil(depth / step - 1e-9))
    return [-index * step for index in range(count + 1)]


def _tick_label(value: float) -> str:
    return f"{value:g}".replace(".", ",")


def _make_overtime_chart(
    rows: list,
    norm_hours: float,
    unit: str = "shifts",
    width: float = 11.0,
    height: float | None = None,
) -> Path:
    """Отработанные смены от нуля, столбец разбит на три части по типам часов.

    * ось от нуля, шаг 0,5 (0 / 0,5 / 1 / 1,5 …);
    * высота столбца — фактические смены (часы / норма периода),
      норма всегда даёт ровно 1;
    * столбец собран из трёх сегментов снизу вверх: синий — обычные будние
      часы (до 9 ч), оранжевый — будни сверх 9 ч (коэффициент 1,5),
      красный — выходные и праздники (коэффициент 2,0). Сумма сегментов
      ровно равна фактическим часам;
    * красная штриховая линия на 1 — норма периода;
    * над столбцом — фактические часы; у нулевого (не работал) — справа от оси.
    """
    names = [short_name(row.employee) for row in rows]
    base = norm_hours if norm_hours else WEEK_NORM_HOURS
    values = [row.hours / base if base else 0.0 for row in rows]
    norm_line = 1.0

    highest = max(values + [norm_line, 0.5])
    step = 0.5
    top_limit = math.ceil(highest / step) * step + step * 0.5

    size = (width, height) if height else (width, max(4.2, width * 0.44))
    figure, axes = plt.subplots(figsize=size, dpi=200)

    # Квадратная диаграмма: три сегмента друг на друге в одном столбце.
    # Всё, что ниже нормы (участок столбца ниже 1), красим синим: там человек
    # не дотянул до нормы, и делить его на будни/переработку/праздники смысла нет.
    factor = 1.0 / base if base else 0.0
    for index, row in enumerate(rows):
        bottom = 0.0
        for hours, color in (
            (row.hours_regular, COLOR_REGULAR),
            (row.hours_x1_5, COLOR_X1_5),
            (row.hours_x2, COLOR_X2),
        ):
            if hours <= 0:
                continue
            height = hours * factor
            segment_bottom = bottom
            segment_top = bottom + height
            if segment_top <= norm_line:
                # сегмент целиком ниже нормы — равномерный синий
                axes.bar(
                    index,
                    height,
                    width=0.62,
                    bottom=segment_bottom,
                    facecolor=COLOR_REGULAR,
                    edgecolor=COLOR_REGULAR,
                    linewidth=0,
                    zorder=3,
                )
            elif segment_bottom < norm_line:
                # сегмент пересекает норму: нижняя часть синяя, верхняя цветная
                below = norm_line - segment_bottom
                axes.bar(
                    index,
                    below,
                    width=0.62,
                    bottom=segment_bottom,
                    facecolor=COLOR_REGULAR,
                    edgecolor=COLOR_REGULAR,
                    linewidth=0,
                    zorder=3,
                )
                axes.bar(
                    index,
                    height - below,
                    width=0.62,
                    bottom=norm_line,
                    facecolor=color,
                    edgecolor=color,
                    linewidth=0,
                    zorder=3,
                )
            else:
                axes.bar(
                    index,
                    height,
                    width=0.62,
                    bottom=segment_bottom,
                    facecolor=color,
                    edgecolor=color,
                    linewidth=0,
                    zorder=3,
                )
            bottom = segment_top

    axes.set_xlim(-0.75, len(names) - 0.25)
    axes.set_ylim(0, top_limit)
    axes.set_xticks(range(len(names)))
    axes.set_xticklabels(names)
    plt.setp(axes.get_xticklabels(), rotation=40, ha="right", fontsize=12)

    # часы над столбцом; у нулевого — справа от оси
    for index, (value, row) in enumerate(zip(values, rows)):
        text = format_thousands(row.hours)
        if value <= 0:
            axes.annotate(
                text,
                xy=(index + 0.10, 0),
                xytext=(14, 6),
                textcoords="offset points",
                ha="left",
                va="bottom",
                fontsize=11,
                fontweight="bold",
                annotation_clip=False,
                zorder=7,
            )
        else:
            axes.annotate(
                text,
                xy=(index, value),
                xytext=(0, 5),
                textcoords="offset points",
                ha="center",
                va="bottom",
                fontsize=11,
                fontweight="bold",
                annotation_clip=False,
                zorder=6,
            )

    # норма — красная штриховая линия на 1 (без текстовой подписи)
    # норма — тонкая чёрная пунктирная линия на 1, штрихи с заметным зазором
    axes.axhline(
        norm_line,
        color="black",
        linewidth=0.8,
        linestyle=(0, (6, 5)),
        zorder=5,
    )

    axes.yaxis.set_major_locator(MultipleLocator(step))
    axes.yaxis.set_major_formatter(FuncFormatter(lambda value, _pos: f"{value:g}"))
    axes.set_ylabel("смены" if unit == "shifts" else "часы", fontsize=12)
    axes.tick_params(axis="y", labelsize=12)
    axes.spines["top"].set_visible(False)
    axes.spines["right"].set_visible(False)
    axes.yaxis.grid(True, linestyle="--", alpha=0.5)
    axes.set_axisbelow(True)

    output = _new_temp("overtime")
    # Отступ под имена считается от их длины: подписи повёрнуты на 40°.
    # Раньше здесь был максимум из двух слагаемых, и при высокой картинке
    # отступ раздувался до 42% — график выглядел прижатым к верху, а снизу
    # оставалась пустая полоса. Берём ровно необходимое: высота наклонённой
    # подписи плюс небольшой зазор, но не больше 30% высоты картинки.
    size_h = figure.get_size_inches()[1]
    longest = max((len(name) for name in names), default=6)
    # sin(40°) ≈ 0.64 от длины подписи; 0.105" на символ шрифтом 12 pt
    needed_inches = longest * 0.105 * 0.64 + 0.30
    bottom = min(0.30, max(0.16, needed_inches / max(size_h, 0.1)))
    figure.subplots_adjust(left=0.075, right=0.93, top=0.98, bottom=bottom)
    figure.savefig(output, facecolor="white")
    plt.close(figure)
    return output


def _table_row_height(row_count: int) -> float:
    """Высота строки таблицы коэффициентов, дюймы.

    PowerPoint и LibreOffice вытягивают строку под шрифт (8 pt ≈ 0,16"), поэтому
    на 12 сотрудников берём самую компактную высоту, которая ещё умещается.
    """
    rows = row_count + 2  # шапка + сотрудники + «Итого»
    available = SLIDE_H_AX - 0.10 - 0.74 - TABLE_GAP - CHART_MIN_HEIGHT
    return max(0.15, min(TABLE_ROW_HEIGHT, available / rows))


def _add_rate_table(slide, rows: list, top: float, row_height: float) -> None:
    """Таблица часов под графиком: шапка + по строке на сотрудника.

    В ячейках — фактические часы без коэффициента; коэффициент указан
    в заголовке столбца. Строки «Итого» нет.
    """
    headers = ["Сотрудник", "Часы по 1,5 (будни свыше 9 ч)", "Часы по 2,0 (выходные, праздники)"]
    height = (len(rows) + 1) * row_height
    row_count = len(rows) + 1

    table_shape = slide.shapes.add_table(
        row_count, 3, Inches(0.3), Inches(top), Inches(SLIDE_W_AX - 0.6), Inches(height)
    )
    table = table_shape.table
    for index, header in enumerate(headers):
        cell = table.cell(0, index)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0xCC, 0xE5, 0xF0)
        for paragraph in cell.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(8)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)
    for row_index in range(row_count):
        table.rows[row_index].height = Inches(row_height)

    for row_index, item in enumerate(rows, start=1):
        values = [
            item.employee,
            format_hours(item.hours_x1_5),
            format_hours(item.hours_x2),
        ]
        for column, value in enumerate(values):
            cell = table.cell(row_index, column)
            cell.text = value
            for paragraph in cell.text_frame.paragraphs:
                paragraph.alignment = PP_ALIGN.LEFT if column == 0 else PP_ALIGN.CENTER
                for run in paragraph.runs:
                    run.font.size = Pt(8)
                    run.font.color.rgb = RGBColor(0, 0, 0)

    # Поля ячеек по умолчанию (0,05" сверху и снизу) делают строку выше заданной,
    # и 12 строк перестают умещаться в слайд — уплотняем.
    for row_index in range(row_count):
        for column in range(3):
            cell = table.cell(row_index, column)
            cell.margin_top = Inches(0.01)
            cell.margin_bottom = Inches(0.01)
            cell.margin_left = Inches(0.06)
            cell.margin_right = Inches(0.06)
            for paragraph in cell.text_frame.paragraphs:
                paragraph.space_before = Pt(0)
                paragraph.space_after = Pt(0)


def _build_slide1(
    slide,
    period_text: str,
    data: Slide1Data,
    comment: str,
    map_image: str | Path | None,
    overtime_rows: list | None,
    norm_hours: float = 0.0,
) -> list[Path]:
    """Слайд 1 — отклонение от нормы по сотрудникам и таблица коэффициентов.

    Сверху график по ``hours3.md``: синий столбец вверх у дошедших до нормы,
    красный штриховой вниз — у недорабатывающих, норма всегда 1. Снизу —
    таблица часов, которые пойдут с коэффициентами 1,5 и 2,0.

    Высоты подбираются по числу сотрудников, чтобы график и таблица вместе
    уместились в слайд: 12 человек — график 3,55", таблица по 0,165" на строку.
    """
    # Как в эталоне: общий заголовок + подстрока «Переработка сотрудников · период»
    # Слайд 1: главный заголовок «Переработка сотрудников», ниже — период
    _add_title(slide, "Переработка сотрудников", period_text)
    temp_files: list[Path] = []

    if not overtime_rows:
        _add_lines(
            slide,
            0.5,
            3.0,
            12.3,
            1.0,
            ["Табель не загружен — график переработок не построен."],
            size=16,
        )
        return temp_files

    selected = _select_overtime(overtime_rows)
    chart_top = 1.14  # ниже заголовка (0,12–0,72) и подзаголовка с датой (0,68–1,08)
    row_height = _table_row_height(len(selected))
    # без строки «Итого»: шапка + сотрудники
    table_height = (len(selected) + 1) * row_height
    # Таблица прижата к низу слайда, график заполняет всё место над ней
    table_bottom = SLIDE_H_AX - 0.12
    table_top = table_bottom - table_height
    chart_height = max(CHART_MIN_HEIGHT, table_top - TABLE_GAP - chart_top)
    chart_width = SLIDE_W_AX - 0.4

    chart = _make_overtime_chart(selected, norm_hours, width=chart_width, height=chart_height)
    temp_files.append(chart)

    # картинка вставляется ровно в отведённое место и растягивается до таблицы,
    # не подгоняясь под собственные пропорции PNG
    _add_picture(
        slide,
        chart,
        (SLIDE_W_AX - chart_width) / 2,
        chart_top,
        chart_width,
        chart_height,
    )
    _add_rate_table(slide, selected, table_top, row_height)
    return temp_files


def _build_slide2(slide, data: Slide1Data, stand_text: str, stand_image: str | Path | None) -> list[Path]:
    temp_files: list[Path] = []
    _add_title(
        slide,
        TITLE,
        f"{format_percent(data.done_percent)} Садового кольца {stand_text}".strip(),
    )

    if stand_image and Path(stand_image).exists():
        try:
            _add_picture(slide, Path(stand_image), 0.35, 1.25, 12.6, 5.9)
            return temp_files
        except Exception:
            log.warning("Не удалось вставить стенд %s", stand_image, exc_info=True)

    chart = _make_pie_chart(data.done_percent)
    temp_files.append(chart)
    width, height = _picture_size(chart, 5.2, 4.55)
    left = (13.333 - width) / 2
    slide.shapes.add_picture(str(chart), Inches(left), Inches(1.25), Inches(width), Inches(height))
    return temp_files


def _cluster_period(block) -> str:
    if block.period_start and block.period_end:
        return f"{format_date(block.period_start)}–{format_date(block.period_end)}"
    return "период не указан"


def _rig_title(rig: str) -> str:
    return "ОТЧЁТ ПО МОДЕЛЯМ (все риги)" if rig == "ALL" else f"ОТЧЁТ ПО МОДЕЛЯМ RIG {rig}"


def _render_block(slide, block, top: float) -> float:
    period = _cluster_period(block)
    rig = "все модели" if block.rig == "ALL" else block.rig

    box = slide.shapes.add_textbox(Inches(0.4), Inches(top), Inches(12.5), Inches(0.32))
    paragraph = box.text_frame.paragraphs[0]
    paragraph.text = _rig_title(block.rig)
    for run in paragraph.runs:
        run.font.size = Pt(14)
        run.font.bold = True
    top += 0.32

    box = slide.shapes.add_textbox(Inches(0.4), Inches(top), Inches(12.5), Inches(0.26))
    paragraph = box.text_frame.paragraphs[0]
    paragraph.text = f"за период {period}"
    for run in paragraph.runs:
        run.font.size = Pt(11)
        run.font.italic = True
    top += 0.26

    _add_lines(
        slide,
        0.4,
        top,
        12.5,
        0.62,
        [
            f"Назначение отчёта. Сводная отчётность по моделям (датасетам) Rig {rig} за период {period}.",
            "Учёт времени. Указано полное календарное время обработки каждой модели — "
            "от первого запуска до завершения всех этапов.",
        ],
        size=9,
    )
    top += 0.66

    if block.photos_count:
        headers = ["Количество моделей", "Количество снимков", "Суммарное время", "Период отчёта"]
        values = [
            str(block.models_count),
            format_thousands(block.photos_count),
            format_hours(block.hours),
            period,
        ]
    else:
        headers = ["Количество моделей", "Суммарное время", "Период отчёта"]
        values = [str(block.models_count), format_hours(block.hours), period]

    table_shape = slide.shapes.add_table(2, len(headers), Inches(0.4), Inches(top), Inches(12.5), Inches(0.8))
    table = table_shape.table
    for column, header in enumerate(headers):
        cell = table.cell(0, column)
        cell.text = header
        cell.fill.solid()
        cell.fill.fore_color.rgb = RGBColor(0xCC, 0xE5, 0xF0)
        for paragraph in cell.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(10)
                run.font.bold = True
                run.font.color.rgb = RGBColor(0, 0, 0)
    for column, value in enumerate(values):
        cell = table.cell(1, column)
        cell.text = value
        for paragraph in cell.text_frame.paragraphs:
            for run in paragraph.runs:
                run.font.size = Pt(10)
                run.font.color.rgb = RGBColor(0, 0, 0)
    return top + 0.9


def _add_cluster_summary(slide, blocks, top: float) -> None:
    models = sum(block.models_count for block in blocks)
    photos = sum(block.photos_count for block in blocks)
    starts = [block.period_start for block in blocks if block.period_start]
    ends = [block.period_end for block in blocks if block.period_end]
    start_text = format_date(min(starts)) if starts else "?"
    end_text = format_date(max(ends)) if ends else "?"
    word = plural_ru(models, "модель", "модели", "моделей")
    if photos:
        summary = (
            f"Суммарно с {start_text} по {end_text} построили {models} {word} "
            f"на {format_thousands(photos)} снимков!"
        )
    else:
        summary = f"Суммарно с {start_text} по {end_text} построили {models} {word}."

    box = slide.shapes.add_textbox(Inches(0.4), Inches(top), Inches(12.5), Inches(0.45))
    paragraph = box.text_frame.paragraphs[0]
    paragraph.text = summary
    for run in paragraph.runs:
        run.font.size = Pt(14)
        run.font.bold = True


def _build_cluster_slides(prs, cluster: ClusterReport) -> None:
    blocks = cluster.blocks
    if not blocks:
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _add_title(slide, TITLE, "Построение моделей")
        _add_lines(slide, 0.5, 1.5, 12.3, 1.0, ["За выбранный период данных по моделям нет."], size=14)
        return

    pages = [blocks[index:index + 2] for index in range(0, len(blocks), 2)]
    for page_number, page in enumerate(pages, start=1):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        subtitle = "Построение моделей"
        if len(pages) > 1:
            subtitle += f" · {page_number}/{len(pages)}"
        _add_title(slide, TITLE, subtitle)

        top = 1.2
        for block in page:
            top = _render_block(slide, block, top) + 0.12
        if page_number == len(pages):
            _add_cluster_summary(slide, blocks, top + 0.05)


def build_presentation(
    output_path,
    period_text: str,
    slide1: Slide1Data,
    cluster: ClusterReport,
    map_image: str | Path | None = None,
    stand_image: str | Path | None = None,
    note: str = "",
    stand_text: str = DEFAULT_STAND_TEXT,
    overtime_rows: list | None = None,
    norm_hours: float = 0.0,
) -> Path:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    presentation = Presentation()
    presentation.slide_width = SLIDE_W
    presentation.slide_height = SLIDE_H
    temp_files: list[Path] = []

    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    temp_files += _build_slide1(
        slide, period_text, slide1, note, map_image, overtime_rows, norm_hours
    )

    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    temp_files += _build_slide2(slide, slide1, stand_text, stand_image)

    _build_cluster_slides(presentation, cluster)

    try:
        presentation.save(str(output))
    finally:
        for temp in temp_files:
            try:
                temp.unlink()
            except OSError:
                pass
    return output