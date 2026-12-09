"""Чтение Word-отчёта по моделям из кластера."""
from dataclasses import dataclass, field
from datetime import date, datetime
import re
from pathlib import Path

from docx import Document


@dataclass
class ClusterBlock:
    rig: str
    period_start: date | None
    period_end: date | None
    models_count: int = 0
    photos_count: int = 0
    hours: float = 0.0
    models: list[dict] = field(default_factory=list)


@dataclass
class ClusterReport:
    blocks: list[ClusterBlock] = field(default_factory=list)
    problems: list[str] = field(default_factory=list)


def _to_number(s: str):
    s = str(s).replace(" ", "").replace("\u00a0", "").replace("ч", "").strip()
    s = s.replace(",", ".")
    try:
        if "." in s:
            return float(s)
        return int(s)
    except ValueError:
        return 0


def _parse_date(s: str) -> date | None:
    if not s:
        return None
    s = str(s).replace("\u00a0", " ").replace("\n", " ").replace("<br/>", " ").replace("<br>", " ")
    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", s)
    if m:
        d, mo, y = m.groups()
        try:
            return date(int(y), int(mo), int(d))
        except ValueError:
            return None
    m = re.search(r"(\d{1,2})\.(\d{1,2})\.(\d{2})(?!\d)", s)
    if m:
        d, mo, y = m.groups()
        try:
            return date(int(y) + 2000, int(mo), int(d))
        except ValueError:
            return None
    return None


def _parse_period(s: str):
    parts = re.findall(r"\d{1,2}\.\d{1,2}(?:\.\d{4})?", s)
    if len(parts) < 2:
        return None, None
    d1, d2 = parts[0], parts[1]
    year = None
    if len(d1.split(".")[-1]) == 4:
        year = d1.split(".")[-1]
    elif len(d2.split(".")[-1]) == 4:
        year = d2.split(".")[-1]
    if not year:
        return None, None

    def norm(x):
        p = x.split(".")
        if len(p) == 2:
            return f"{p[0]}.{p[1]}.{year}"
        return x

    try:
        return (
            datetime.strptime(norm(d1), "%d.%m.%Y").date(),
            datetime.strptime(norm(d2), "%d.%m.%Y").date(),
        )
    except ValueError:
        return None, None


def _rig_from_name(name: str) -> str:
    """Sony / GoPro / Не указана — по названию модели."""
    s = str(name).lower()
    if "gopro" in s:
        return "GoPro"
    if "sony" in s or "nfs" in s or "rig_car" in s:
        return "Sony"
    return "Не указана"


def read_cluster_docx(path) -> ClusterReport:
    """Читает .docx со структурой «ОТЧЁТ ПО МОДЕЛЯМ RIG ...» (как в ТЗ)."""
    doc = Document(path)
    report = ClusterReport()

    paragraphs = doc.paragraphs
    tables = doc.tables

    block_indices = []
    for i, p in enumerate(paragraphs):
        txt = p.text.strip()
        if txt.upper().startswith("ОТЧЁТ ПО МОДЕЛЯМ RIG"):
            block_indices.append((i, txt))

    if not block_indices:
        report.problems.append("Не найдено ни одного блока «ОТЧЁТ ПО МОДЕЛЯМ RIG»")
        return report

    for idx, (p_idx, title) in enumerate(block_indices):
        rig_match = re.search(r"RIG\s+(\w+)", title, re.IGNORECASE)
        rig = rig_match.group(1).upper() if rig_match else "?"

        period_start = period_end = None
        for j in range(p_idx + 1, min(p_idx + 4, len(paragraphs))):
            txt = paragraphs[j].text.strip()
            if "за период" in txt.lower() or re.search(r"\d{2}\.\d{2}", txt):
                period_start, period_end = _parse_period(txt)
                if period_start:
                    break

        block = ClusterBlock(rig=rig, period_start=period_start, period_end=period_end)

        if idx < len(tables):
            table = tables[idx]
            if len(table.rows) >= 2:
                cells = [c.text.strip() for c in table.rows[1].cells]
                if len(cells) >= 3:
                    block.models_count = _to_number(cells[0])
                    block.photos_count = _to_number(cells[1])
                    block.hours = _to_number(cells[2])

        report.blocks.append(block)

    return report


def read_cluster_docx_general(path) -> ClusterReport:
    """Читает общий отчёт (без разбивки по ригам)."""
    doc = Document(path)
    report = ClusterReport()
    block = ClusterBlock(rig="ALL", period_start=None, period_end=None)

    for p in doc.paragraphs:
        txt = p.text.strip()
        if "за период" in txt.lower():
            block.period_start, block.period_end = _parse_period(txt)
            break

    for t in doc.tables:
        if len(t.rows) < 2 or len(t.columns) < 3:
            continue
        header = [c.text.strip().lower() for c in t.rows[0].cells]
        if "количество моделей" in header and "суммарное время" in header:
            cells = [c.text.strip() for c in t.rows[1].cells]
            block.models_count = int(_to_number(cells[0]))
            block.hours = _to_number(cells[1])
            if len(cells) >= 3:
                ps, pe = _parse_period(cells[2])
                if ps:
                    block.period_start = ps
                    block.period_end = pe
            break

    for t in doc.tables:
        if len(t.rows) < 2 or len(t.columns) < 5:
            continue
        header = [c.text.strip().lower() for c in t.rows[0].cells]
        if "модель / датасет" not in header:
            continue
        for row in t.rows[1:]:
            cells = [c.text.strip() for c in row.cells]
            if not cells[1] or cells[1].lower() == "итого":
                continue
            block.models.append({
                "name": cells[1],
                "start": cells[2],
                "end": cells[3],
                "hours": _to_number(cells[4]),
            })
        break

    if block.models_count == 0 and block.models:
        block.models_count = len(block.models)
    if block.hours == 0 and block.models:
        block.hours = round(sum(m["hours"] for m in block.models), 2)

    if not block.models and block.models_count == 0:
        report.problems.append("Не удалось прочитать ни сводную, ни поштучную таблицу")
        return report

    report.blocks.append(block)
    return report


def filter_cluster_by_period(report: ClusterReport, d1, d2) -> ClusterReport:
    """
    Пересчитывает блоки под период [d1, d2].
    - Общий отчёт (rig=ALL): фильтрует модели по дате окончания и РАЗБИВАЕТ их
      по камерам (Sony / GoPro), как в ТЗ.
    - Структура ТЗ (по ригам): оставляет блоки, чей период пересекается.
    """
    new = ClusterReport()
    for b in report.blocks:
        if b.rig.upper() == "ALL" and b.models:
            filtered = []
            for m in b.models:
                end_date = _parse_date(m["end"])
                if end_date and d1 <= end_date <= d2:
                    filtered.append(m)
            if not filtered:
                continue
            # разбиваем по камерам (Sony / GoPro)
            by_rig: dict[str, list[dict]] = {"Sony": [], "GoPro": []}
            for m in filtered:
                rig = _rig_from_name(m["name"])
                if rig in by_rig:
                    by_rig[rig].append(m)
            for rig in ("Sony", "GoPro"):
                models = by_rig[rig]
                if not models:
                    continue
                new.blocks.append(ClusterBlock(
                    rig=rig,
                    period_start=d1,
                    period_end=d2,
                    models_count=len(models),
                    photos_count=0,
                    hours=round(sum(m["hours"] for m in models), 2),
                    models=models,
                ))
        else:
            if b.period_start and b.period_end:
                if b.period_end < d1 or b.period_start > d2:
                    continue
            new.blocks.append(b)
    return new