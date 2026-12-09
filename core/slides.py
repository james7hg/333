"""Сборка презентации .pptx из трёх слайдов."""
from datetime import date
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

from power_pptx import Presentation
from power_pptx.util import Inches, Pt
from power_pptx.dml.color import RGBColor
from power_pptx.enum.text import PP_ALIGN, MSO_ANCHOR

from .texts import (
    format_percent, format_date, format_zones_list,
    plural_ru, format_thousands, format_hours,
)
from .metrics import Slide1Data
from .cluster_reader import ClusterReport


SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)
TMP_DIR = Path("storage/tmp")
TMP_DIR.mkdir(parents=True, exist_ok=True)


def _make_pie_chart(done_percent: float) -> Path:
    done = round(done_percent, 1)
    in_work = round(100 - done, 1)
    labels = [f"Сдано {done}%", f"В работе {in_work}%"]
    values = [done, in_work]
    colors = ["#2E75B6", "#BFBFBF"]
    explode = (0.03, 0)

    fig, ax = plt.subplots(figsize=(6, 6), dpi=150)
    wedges, texts, autotexts = ax.pie(
        values,
        labels=labels,
        colors=colors,
        autopct="%1.1f%%",
        startangle=90,
        counterclock=False,
        explode=explode,
        textprops={"fontsize": 12},
    )
    for at in autotexts:
        at.set_color("white")
        at.set_fontweight("bold")
        at.set_fontsize(14)
    ax.set_title("Сдача Садового кольца", fontsize=16, pad=20)
    ax.axis("equal")

    out = TMP_DIR / "pie.png"
    fig.savefig(out, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out


def _add_title(slide, title: str, subtitle: str = ""):
    tb = slide.shapes.add_textbox(Inches(0.3), Inches(0.15), SLIDE_W - Inches(0.6), Inches(0.6))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.alignment = PP_ALIGN.CENTER
    for run in p.runs:
        run.font.size = Pt(28)
        run.font.bold = True
    if subtitle:
        tb2 = slide.shapes.add_textbox(Inches(0.3), Inches(0.7), SLIDE_W - Inches(0.6), Inches(0.4))
        tf2 = tb2.text_frame
        tf2.word_wrap = True
        p2 = tf2.paragraphs[0]
        p2.text = subtitle
        p2.alignment = PP_ALIGN.CENTER
        for run in p2.runs:
            run.font.size = Pt(20)


def _add_paragraphs(slide, left, top, width, height, paragraphs, font_size=14):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    first = True
    for txt in paragraphs:
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = txt
        for run in p.runs:
            run.font.size = Pt(font_size)
        p.space_after = Pt(4)


def _build_slide1(slide, title, period_text, data, total_models, comment, map_image):
    _add_title(slide, title, f"Подготовка кластеров · {period_text}")

    blocks = []
    for g in data.done_groups:
        zone_list = format_zones_list(g.zone_numbers)
        percent = round(g.models_total / total_models * 100, 1) if total_models else 0
        models_word = plural_ru(g.models_total, "модель", "модели", "моделей")
        blocks.append(f"Сдали {zone_list} кластеры:")
        blocks.append(f"Доработали {g.models_total} {models_word} для показа в АНО ЦТ")
        blocks.append(f"Зоны составили собой {format_percent(percent)} от общего объема сдачи")
        blocks.append("")

    if not data.done_groups:
        blocks.append("За период зоны не сдавались")
        blocks.append("")

    blocks.append(f"На данный момент сдали {format_percent(data.done_percent)} от общего объема Садового кольца")
    blocks.append("")

    if data.next_group:
        zone_list = format_zones_list(data.next_group.zone_numbers)
        models_word = plural_ru(data.next_group.models_total, "модель", "модели", "моделей")
        blocks.append(f"Формируем {zone_list} кластеры")
        blocks.append(f"В работе {data.next_group.models_total} {models_word}, чистим и собираем кластеры,")
        if comment:
            blocks.append(comment)

    _add_paragraphs(slide, 0.3, 1.3, 6.3, 5.8, blocks, font_size=13)

    if map_image and Path(map_image).exists():
        try:
            pic = slide.shapes.add_picture(str(map_image), Inches(6.8), Inches(1.3), width=Inches(6.2))
            if pic.height > Inches(5.8):
                ratio = Inches(5.8) / pic.height
                pic.height = Inches(5.8)
                pic.width = int(pic.width * ratio)
        except Exception:
            pass


def _build_slide2(slide, title, done_percent, stand_text, stand_image):
    _add_title(slide, title, f"{format_percent(done_percent)} Садового кольца {stand_text}".strip())

    if stand_image and Path(stand_image).exists():
        try:
            pic = slide.shapes.add_picture(str(stand_image), Inches(0.3), Inches(1.3), width=Inches(12.7))
            if pic.height > Inches(5.8):
                ratio = Inches(5.8) / pic.height
                pic.height = Inches(5.8)
                pic.width = int(pic.width * ratio)
            return
        except Exception:
            pass

    pie_path = _make_pie_chart(done_percent)
    slide.shapes.add_picture(str(pie_path), Inches(3.9), Inches(1.4), width=Inches(5.5))


def _build_slide3(slide, title, cluster: ClusterReport):
    _add_title(slide, title, "Построение моделей")

    top = 1.3
    for block in cluster.blocks:
        if block.period_start and block.period_end:
            period = f"{format_date(block.period_start)}–{format_date(block.period_end)}"
        else:
            period = "?"

        tb = slide.shapes.add_textbox(Inches(0.4), Inches(top), Inches(12.5), Inches(0.35))
        p = tb.text_frame.paragraphs[0]
        p.text = f"ОТЧЁТ ПО МОДЕЛЯМ RIG {block.rig}"
        for run in p.runs:
            run.font.size = Pt(14)
            run.font.bold = True
        top += 0.35

        tb = slide.shapes.add_textbox(Inches(0.4), Inches(top), Inches(12.5), Inches(0.3))
        p = tb.text_frame.paragraphs[0]
        p.text = f"за период {period}"
        for run in p.runs:
            run.font.size = Pt(11)
            run.font.italic = True
        top += 0.3

        p1 = (f"Назначение отчёта. Сводная отчётность по моделям (датасетам) "
              f"Rig{block.rig} за период {period}.")
        p2 = ("Учёт времени. Указано полное календарное время обработки каждой модели — "
              "от первого запуска до завершения всех этапов (основное построение, маски, "
              "LOD и другие стадии).")
        _add_paragraphs(slide, 0.4, top, 12.5, 0.7, [p1, p2], font_size=9)
        top += 0.7

        if block.photos_count:
            headers = ["Количество моделей", "Количество снимков", "Суммарное время", "Период отчёта"]
            values = [str(block.models_count), format_thousands(block.photos_count), format_hours(block.hours), period]
        else:
            headers = ["Количество моделей", "Суммарное время", "Период отчёта"]
            values = [str(block.models_count), format_hours(block.hours), period]

        cols = len(headers)
        table_shape = slide.shapes.add_table(2, cols, Inches(0.4), Inches(top), Inches(12.5), Inches(0.8))
        table = table_shape.table
        for c, h in enumerate(headers):
            cell = table.cell(0, c)
            cell.text = h
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor(0xCC, 0xE5, 0xF0)
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(10)
                    run.font.bold = True
                    run.font.color.rgb = RGBColor(0, 0, 0)  # черный текст
        for c, v in enumerate(values):
            cell = table.cell(1, c)
            cell.text = v
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(10)
                    run.font.color.rgb = RGBColor(0, 0, 0)
        top += 0.9

    total_models = sum(b.models_count for b in cluster.blocks)
    total_photos = sum(b.photos_count for b in cluster.blocks)
    starts = [b.period_start for b in cluster.blocks if b.period_start]
    ends = [b.period_end for b in cluster.blocks if b.period_end]
    start_txt = format_date(min(starts)) if starts else "?"
    end_txt = format_date(max(ends)) if ends else "?"
    models_word = plural_ru(total_models, "модель", "модели", "моделей")

    if total_photos:
        summary = (f"Суммарно с {start_txt} по {end_txt} построили "
                   f"{total_models} {models_word} на {format_thousands(total_photos)} снимков!")
    else:
        summary = f"Суммарно с {start_txt} по {end_txt} построили {total_models} {models_word}."
    tb = slide.shapes.add_textbox(Inches(0.4), Inches(top + 0.2), Inches(12.5), Inches(0.5))
    p = tb.text_frame.paragraphs[0]
    p.text = summary
    for run in p.runs:
        run.font.size = Pt(14)
        run.font.bold = True


def build_presentation(output_path, period_text, slide1, total_models, cluster,
                       map_image=None, stand_image=None, note="",
                       stand_text="на 17 стенде в 1/4",
                       title="Сдача Садового и Бульварного колец"):
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    _build_slide1(s1, title, period_text, slide1, total_models, note, map_image)

    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    _build_slide2(s2, title, slide1.done_percent, stand_text, stand_image)

    s3 = prs.slides.add_slide(prs.slide_layouts[6])
    _build_slide3(s3, title, cluster)

    prs.save(str(output_path))
    return output_path