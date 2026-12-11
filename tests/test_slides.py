"""Вёрстка презентации: картинки вставляются, ничего не выезжает за слайд."""
from __future__ import annotations

import datetime
from pathlib import Path

from PIL import Image
from power_pptx import Presentation
from power_pptx.util import Emu

from core.cluster_reader import ClusterBlock, ClusterModel, ClusterReport
from core.metrics import Slide1Data
from core.slides import build_presentation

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
        overtime_rows=[("Иванов Иван", 10.0), ("Петров Пётр", -5.0)],
    )

    presentation = Presentation(str(output))
    assert len(presentation.slides) >= 3
    pictures = [
        shape for shape in presentation.slides[0].shapes if shape.shape_type == 13
    ]
    # Слайд 1 — только график переработок на всё поле; карта туда больше не идёт.
    assert len(pictures) == 1
    chart = pictures[0]
    assert Emu(chart.width).inches > SLIDE_W * 0.95  # график почти во всю ширину
    assert Emu(chart.height).inches > SLIDE_H * 0.7  # и по высоте занимает слайд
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
