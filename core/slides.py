"""Сборка презентации .pptx: 2–3 слайда по данным базы.

Вёрстка пересобрана так, чтобы ничего не выезжало за границы слайда:
графики и картинки масштабируются под отведённую область, длинный текст
переносится, а блоки кластера при необходимости продолжаются на следующем
слайде.
"""
from __future__ import annotations

import logging
import uuid
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.ticker import MultipleLocator, StrMethodFormatter
from PIL import Image
from power_pptx import Presentation
from power_pptx.dml.color import RGBColor
from power_pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from power_pptx.util import Inches, Pt

from core.cluster_reader import ClusterReport
from core.config import DEFAULT_STAND_TEXT
from core.metrics import Slide1Data
from core.paths import TMP
from core.texts import (
    format_date,
    format_hours,
    format_percent,
    format_thousands,
    format_zones_list,
    plural_ru,
    short_name,
)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
TITLE = "Сдача Садового и Бульварного колец"

plt.rcParams["font.family"] = "DejaVu Sans"

log = logging.getLogger(__name__)


def _new_temp(name: str) -> Path:
    return TMP / f"{name}_{uuid.uuid4().hex[:8]}.png"


def _add_title(slide, title: str, subtitle: str = "") -> None:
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
    box = slide.shapes.add_textbox(Inches(0.3), Inches(0.68), SLIDE_W - Inches(0.6), Inches(0.4))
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
    width, height = _picture_size(path, max_width, max_height)
    return slide.shapes.add_picture(str(path), Inches(left), Inches(top), Inches(width), Inches(height))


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


def _select_overtime(rows: list[tuple[str, float]]) -> list[tuple[str, float]]:
    """Все сотрудники за период, по убыванию отклонения — без лимитов и обрезки."""
    return sorted(rows, key=lambda row: row[1], reverse=True)


def _axis_step(span: float) -> float:
    """Шаг подписей по вертикали: мелкий при небольших отклонениях, крупный при больших.

    На обычной неделе значения в пределах ±60 ч — идём по 10. Если кто-то ушёл
    на −192, шаг растёт, иначе на оси набирается больше 30 подписей и они сливаются.
    """
    for step in (10, 20, 25, 50, 100, 200):
        if span / step <= 22:
            return step
    return 500


def _make_overtime_chart(
    rows: list[tuple[str, float]], width: float = 11.0, height: float | None = None
) -> Path:
    """График отклонения от нормы в точных пропорциях места на слайде.

    width/height — размеры рамки в дюймах: картинка заполняет её целиком,
    без пустых полей по краям.
    """
    names = [short_name(row[0]) for row in rows]
    hours = [row[1] for row in rows]
    colors = ["#2E75B6" if value >= 0 else "#D9534F" for value in hours]

    size = (width, height) if height else (width, max(4.2, width * 0.44))
    figure, axes = plt.subplots(figsize=size, dpi=200)
    bars = axes.bar(names, hours, color=colors, width=0.62)
    span = max(hours + [0]) - min(hours + [0]) or 1.0
    offset = span * 0.02
    for bar, value in zip(bars, hours):
        axes.text(
            bar.get_x() + bar.get_width() / 2,
            value + (offset if value >= 0 else -offset),
            format_hours(value).replace(" ч", ""),
            ha="center",
            va="bottom" if value >= 0 else "top",
            fontsize=11,
            fontweight="bold",
        )

    axes.axhline(0, color="black", linewidth=1.2)
    low, high = min(hours + [0]), max(hours + [0])
    padding = (high - low) * 0.16 + 1
    axes.set_ylim(low - padding, high + padding)
    step = _axis_step(high - low)
    axes.yaxis.set_major_locator(MultipleLocator(step))
    axes.yaxis.set_major_formatter(StrMethodFormatter("{x:,.0f}"))
    axes.tick_params(axis="y", labelsize=12)
    axes.spines["top"].set_visible(False)
    axes.spines["right"].set_visible(False)
    axes.yaxis.grid(True, linestyle="--", alpha=0.5)
    axes.set_axisbelow(True)
    plt.setp(axes.get_xticklabels(), rotation=40, ha="right", fontsize=12)

    output = _new_temp("overtime")
    # Не bbox_inches="tight": он меняет пропорции картинки и оставляет поля.
    # Нижний отступ большой — подписи людей повёрнуты на 40° и длиннее подвала.
    figure.subplots_adjust(left=0.06, right=0.995, top=0.97, bottom=0.24)
    figure.savefig(output, facecolor="white")
    plt.close(figure)
    return output


def _build_slide1(
    slide,
    period_text: str,
    data: Slide1Data,
    comment: str,
    map_image: str | Path | None,
    overtime_rows: list[tuple[str, float]] | None,
) -> list[Path]:
    """Слайд 1 — только график переработок на всё поле.

    Заказчик попросил убрать текстовые блоки и отдать слайд под график,
    поэтому ни карта зон, ни итоги сдачи здесь не выводятся (сдача видна
    в шапке слайда 2).
    """
    _add_title(slide, TITLE, f"Переработка сотрудников · {period_text}")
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

    chart = _make_overtime_chart(
        _select_overtime(overtime_rows), width=13.0, height=6.1
    )
    temp_files.append(chart)
    _add_picture(slide, chart, 0.17, 1.12, 13.0, 6.1)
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
    overtime_rows: list[tuple[str, float]] | None = None,
) -> Path:
    output = Path(output_path)
    output.parent.mkdir(parents=True, exist_ok=True)

    presentation = Presentation()
    presentation.slide_width = SLIDE_W
    presentation.slide_height = SLIDE_H
    temp_files: list[Path] = []

    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    temp_files += _build_slide1(slide, period_text, slide1, note, map_image, overtime_rows)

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