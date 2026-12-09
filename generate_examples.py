"""Генерирует три примера презентаций в examples/ из реального .docx."""
from datetime import date
from pathlib import Path

from core.zones_reader import read_zones
from core.metrics import build_slide1
from core.cluster_reader import read_cluster_docx
from core.slides import build_presentation


def _load_cluster():
    """Читает реальный Word-отчёт из samples/."""
    path = "samples/cluster_report.docx"
    if not Path(path).exists():
        raise FileNotFoundError(
            f"Не найден {path}. Сначала запустите `python make_docx.py`."
        )
    return read_cluster_docx(path)


def main():
    r = read_zones("samples/Садовое сдача по зонам.xlsx")
    cluster = _load_cluster()
    total_models = sum(1 for m in r.models if not m.excluded)
    Path("examples").mkdir(exist_ok=True)

    periods = [
        ("report_week_12-18_oct_2026.pptx", date(2026, 10, 12), date(2026, 10, 18)),
        ("report_october_2026.pptx",         date(2026, 10, 1),  date(2026, 10, 31)),
        ("report_03-23_oct_2026.pptx",       date(2026, 10, 3),  date(2026, 10, 23)),
    ]
    for fname, d1, d2 in periods:
        out = Path("examples") / fname
        slide1 = build_slide1(r, d1, d2)
        build_presentation(
            output_path=out,
            period_text=f"{d1:%d.%m.%Y}–{d2:%d.%m.%Y}",
            slide1=slide1,
            total_models=total_models,
            cluster=cluster,
            map_image=None,
            stand_image=None,
            note="достраиваются 3 последние модели из голубой зоны",
        )
        print(f"OK: {out}")


if __name__ == "__main__":
    main()