"""Telegram-бот отчётов ГСП-производства.

Пользователь присылает файлы трёх видов — таблицу зон, отчёт кластера и табель
переработок. Каждый новый файл **вливается в общую базу** пользователя, а не
заменяет предыдущий: месяцы табеля, зоны и отчёты кластера накапливаются.
Отчёт собирается из накопленной базы за выбранный период.
"""
from __future__ import annotations

import asyncio
import logging
import os
import re
import threading
from datetime import date, datetime
from pathlib import Path

from aiogram import Bot, Dispatcher, F
from aiogram.client.default import DefaultBotProperties
from aiogram.filters import Command, CommandObject
from aiogram.types import (
    BotCommand,
    CallbackQuery,
    ErrorEvent,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from dotenv import load_dotenv

from core import paths
from core.cluster_reader import ClusterParseError, filter_cluster_by_period, read_cluster_docx, read_cluster_docx_general
from core.config import DEFAULT_STAND_TEXT, MAX_UPLOAD_MB
from core.detect import CLUSTER, STAFF, ZONES, detect_docx_kind, detect_xlsx_kind
from core.metrics import build_slide1
from core.paths import ENV_FILE
from core.period import last_month, last_week, this_month, this_week
from core.slides import build_presentation
from core.staff_reader import OvertimeResult, StaffParseError, compute_overtime, parse_timesheet
from core.texts import format_date, format_percent
from core.zones_reader import ZonesParseError, read_zones
from storage import db

load_dotenv(ENV_FILE)

log = logging.getLogger("gsp")
dp = Dispatcher()

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
ALLOWED_IDS = {
    int(item.strip())
    for item in os.getenv("ALLOWED_USER_IDS", "").split(",")
    if item.strip().isdigit()
}

KIND_TITLES = {
    ZONES: "таблица зон",
    CLUSTER: "отчёт кластера",
    STAFF: "табель переработок",
    "map": "карта зон",
    "stand": "скриншот стенда",
}

# Файл, тип которого не определился, ждёт ответа пользователя: путь, имя, размер.
PENDING: dict[int, tuple[Path, str, int]] = {}
# Сборка pptx (matplotlib) не любит параллельных вызовов из разных потоков.
REPORT_LOCK = threading.Lock()


class MissingData(ValueError):
    """Не хватает данных для отчёта."""


def _allowed(user_id: int) -> bool:
    return not ALLOWED_IDS or user_id in ALLOWED_IDS


async def _deny(message: Message) -> None:
    await message.answer("Нет доступа.")


WINDOWS_RESERVED = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{index}" for index in range(1, 10)),
    *(f"LPT{index}" for index in range(1, 10)),
}


def _safe_filename(name: str | None) -> str:
    """Имя файла без каталогов и спецсимволов (защита от path traversal)."""
    base = Path(name or "file").name
    base = re.sub(r"[^\w.\-() ]+", "_", base, flags=re.UNICODE).strip(" .")
    if not base:
        base = "file"
    if Path(base).stem.upper() in WINDOWS_RESERVED:
        base = f"_{base}"
    return base[:120]


def _human_size(size: int) -> str:
    if size >= 1024 * 1024:
        return f"{size / (1024 * 1024):.1f} МБ"
    return f"{max(1, size // 1024)} КБ"


def _short_ts(value: str | None) -> str:
    if not value:
        return "—"
    try:
        return datetime.fromisoformat(value).strftime("%d.%m.%Y %H:%M")
    except ValueError:
        return value


async def _send_problems(message: Message, problems: list[str]) -> None:
    if not problems:
        return
    chunk_size = 10
    for index in range(0, len(problems), chunk_size):
        chunk = problems[index:index + chunk_size]
        if index == 0:
            header = f"Замечания по данным: {len(problems)}"
        else:
            header = f"Замечания ({index + 1}–{index + len(chunk)}):"
        await message.answer(header + "\n" + "\n".join(f"— {problem}" for problem in chunk))


def _kind_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="Таблица зон", callback_data="kind:zones"),
                InlineKeyboardButton(text="Табель переработок", callback_data="kind:staff"),
            ],
            [InlineKeyboardButton(text="Отмена", callback_data="kind:cancel")],
        ]
    )


# ------------------------------------------------------------------ парсинг

def _parse_and_save(user_id: int, kind: str, path: Path, upload_id: int) -> tuple[str, list[str]]:
    """Разбирает файл и вливает его в базу. Возвращает (текст, замечания)."""
    problems: list[str] = []

    if kind == ZONES:
        result = read_zones(path)
        problems = result.problems
        stats = db.save_zones(user_id, result, upload_id)
        text = (
            "Таблица зон добавлена в общую базу.\n"
            f"В файле: {stats['zones_new'] + stats['zones_updated']} зон "
            f"(новых {stats['zones_new']}, обновлено {stats['zones_updated']}), "
            f"моделей {stats['models']}.\n"
            f"Всего в базе: {stats['zones_total']} зон, {stats['models_total']} моделей."
        )
        return text, problems

    if kind == CLUSTER:
        report = read_cluster_docx(path)
        if not report.blocks:
            report = read_cluster_docx_general(path)
        if not report.blocks:
            raise ClusterParseError(
                "В документе нет ни блоков «ОТЧЁТ ПО МОДЕЛЯМ RIG …», ни таблиц моделей."
            )
        problems = report.problems
        stats = db.save_cluster(user_id, report, upload_id)
        periods = []
        for block in report.blocks:
            if block.period_start and block.period_end:
                periods.append(f"{format_date(block.period_start)}–{format_date(block.period_end)}")
        total_models = sum(block.models_count for block in report.blocks)
        text = (
            "Отчёт кластера добавлен в общую базу.\n"
            f"Сводок: +{stats['reports_new']}, обновлено {stats['reports_updated']}; "
            f"поштучных моделей: {stats['models']}.\n"
            f"Моделей в файле: {total_models}."
        )
        if periods:
            text += "\nПериоды: " + ", ".join(sorted(set(periods)))
        return text, problems

    if kind == STAFF:
        days = parse_timesheet(path)
        stats = db.save_staff_days(user_id, days, upload_id)
        status = db.get_status(user_id)
        employees = len({item.employee for item in days})
        text = (
            "Табель добавлен в общую базу.\n"
            f"В файле: {employees} сотрудников, {len(days)} дней "
            f"(новых {stats['days_new']}, обновлено {stats['days_updated']}).\n"
            f"Всего в базе: {status['staff']['employees']} сотрудников, "
            f"{status['staff']['days']} дней"
        )
        if status["staff"]["from"]:
            text += f" ({status['staff']['from']}–{status['staff']['to']})"
        return text, problems

    raise ValueError(f"Неизвестный тип данных: {kind}")


async def _ingest(
    user_id: int,
    message: Message,
    kind: str,
    path: Path,
    original_name: str,
    size: int,
) -> None:
    """Регистрирует файл, вливает его в базу и отвечает статистикой слияния."""
    digest = await asyncio.to_thread(db.sha256_file, path)
    existing = db.find_upload(user_id, kind, digest)
    if existing:
        path.unlink(missing_ok=True)
        await message.answer(
            f"Этот файл уже есть в базе ({KIND_TITLES.get(kind, kind)}, "
            f"загружен {_short_ts(existing['uploaded_at'])}). Ничего не изменилось."
        )
        return

    upload_id = db.save_upload(user_id, kind, original_name, str(path), digest, size)
    try:
        text, problems = await asyncio.to_thread(_parse_and_save, user_id, kind, path, upload_id)
    except (ZonesParseError, ClusterParseError, StaffParseError, ValueError) as exc:
        log.warning("Не принял файл %s (%s): %s", path.name, kind, exc)
        db.delete_upload(upload_id)
        path.unlink(missing_ok=True)
        await message.answer(f"Не принял файл: {exc}")
        return
    except Exception:
        log.exception("Ошибка разбора файла %s (%s)", path.name, kind)
        db.delete_upload(upload_id)
        path.unlink(missing_ok=True)
        await message.answer("Внутренняя ошибка при разборе файла. Файл не добавлен в базу.")
        return

    db.mark_upload_parsed(upload_id)
    await message.answer(text)
    await _send_problems(message, problems)


# ------------------------------------------------------------------ команды

@dp.message(Command("start"))
async def cmd_start(message: Message) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    await message.answer(
        "Привет! Я собираю отчёт ГСП-производства и веду накопленную базу.\n\n"
        "Присылайте файлы (как «Файл»), их можно докидывать в любой момент — "
        "новые данные добавляются к уже загруженным:\n"
        "1. Таблицу зон (.xlsx)\n"
        "2. Отчёт кластера (.docx)\n"
        "3. Табель переработок (.xlsx) — можно по одному месяцу\n\n"
        "Потом вызовите /report. Команды: /status, /note, /stand, /reset, /wipe, /help."
    )


@dp.message(Command("help"))
async def cmd_help(message: Message) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    await message.answer(
        "Команды:\n"
        "/report — сформировать отчёт (или /report 03.10.2026 23.10.2026)\n"
        "/status — что уже есть в базе\n"
        "/note текст — комментарий на слайд 1\n"
        "/stand текст — подпись стенда на слайде 2\n"
        "/reset — очистить накопленную базу (файлы на диске остаются)\n"
        "/wipe — стереть всё: базу, загруженные файлы и готовые отчёты\n"
        "/help — эта справка\n\n"
        "Файлы можно присылать повторно: изменившиеся данные обновятся, "
        "остальные останутся."
    )


@dp.message(Command("status"))
async def cmd_status(message: Message) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    status = db.get_status(message.from_user.id)
    lines = ["Накопленная база:"]

    zones = status["zones"]
    if zones["zones"]:
        lines.append(
            f"• Зоны: {zones['zones']} зон, {zones['models']} моделей "
            f"(исключено {zones['excluded']}); файл: {zones['upload']['filename'] if zones['upload'] else '—'}"
        )
    else:
        lines.append("• Зоны: не загружены")

    cluster = status["cluster"]
    if cluster["models"] or cluster["periods"]:
        period = ""
        if cluster["from"]:
            period = f"; периоды {cluster['from']}–{cluster['to']}"
        lines.append(
            f"• Кластер: {cluster['models']} моделей, {cluster['periods']} сводок{period}"
        )
    else:
        lines.append("• Кластер: не загружен")

    staff = status["staff"]
    if staff["days"]:
        lines.append(
            f"• Табель: {staff['employees']} сотрудников, {staff['days']} дней "
            f"({staff['from']}–{staff['to']})"
        )
    else:
        lines.append("• Табель: не загружен")

    lines.append(f"• Карта: {'есть' if status['map'] else 'нет'}; стенд: {'есть' if status['stand'] else 'нет'}")
    if status["note"]:
        lines.append(f"• Комментарий: «{status['note']}»")
    if status["stand_text"]:
        lines.append(f"• Текст стенда: «{status['stand_text']}»")
    if status["report"]:
        lines.append(
            f"• Последний отчёт: {status['report']['period_start']}–{status['report']['period_end']} "
            f"({_short_ts(status['report']['created_at'])})"
        )
    await message.answer("\n".join(lines))


@dp.message(Command("note"))
async def cmd_note(message: Message, command: CommandObject) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    text = (command.args or "").strip()
    db.set_setting(message.from_user.id, "note", text)
    await message.answer(f"Комментарий сохранён: «{text}»" if text else "Комментарий очищен.")


@dp.message(Command("stand"))
async def cmd_stand(message: Message, command: CommandObject) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    text = (command.args or "").strip()
    db.set_setting(message.from_user.id, "stand", text)
    await message.answer(
        f"Текст стенда сохранён: «{text}»" if text else "Текст стенда сброшен на значение по умолчанию."
    )


@dp.message(Command("reset"))
async def cmd_reset(message: Message) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="Да, очистить", callback_data="reset:yes"),
                InlineKeyboardButton(text="Отмена", callback_data="reset:no"),
            ]
        ]
    )
    await message.answer(
        "Очистить накопленную базу (зоны, кластер, табель, комментарии)? "
        "Загруженные файлы останутся на диске.\n\n"
        "Если нужно стереть всё вместе с файлами и готовыми отчётами — /wipe.",
        reply_markup=keyboard,
    )


@dp.callback_query(F.data.startswith("reset:"))
async def on_reset(callback: CallbackQuery) -> None:
    user_id = callback.from_user.id
    if not _allowed(user_id):
        await callback.answer("Нет доступа", show_alert=True)
        return
    await callback.answer()
    if callback.data == "reset:no":
        await callback.message.answer("Отменил.")
        return
    pending = PENDING.pop(user_id, None)
    if pending:
        pending[0].unlink(missing_ok=True)
    db.reset_user(user_id)
    await callback.message.answer("База очищена. Можно загружать файлы заново.")


def _wipe_summary(files: dict[str, list[Path]]) -> str:
    return (
        f"• данных в базе: зоны, кластер, табель, комментарии, список загрузок, отчёты\n"
        f"• загруженных файлов: {len(files['uploads'])}\n"
        f"• готовых отчётов .pptx: {len(files['reports'])}"
    )


@dp.message(Command("wipe"))
async def cmd_wipe(message: Message) -> None:
    """Полная очистка данных пользователя вместе с файлами на диске."""
    user_id = message.from_user.id
    if not _allowed(user_id):
        return await _deny(message)
    try:
        files = await asyncio.to_thread(db.list_user_files, user_id)
    except Exception:
        log.exception("Не удалось собрать список файлов пользователя %s", user_id)
        return await message.answer("Не удалось проверить файлы. Подробности в логе бота.")
    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="Да, стереть всё", callback_data="wipe:step2"),
                InlineKeyboardButton(text="Отмена", callback_data="wipe:no"),
            ]
        ]
    )
    await message.answer(
        "Полная очистка. Будет удалено безвозвратно:\n"
        f"{_wipe_summary(files)}\n\n"
        "Это нельзя отменить. Удаляем?",
        reply_markup=keyboard,
    )


@dp.callback_query(F.data.startswith("wipe:"))
async def on_wipe(callback: CallbackQuery) -> None:
    user_id = callback.from_user.id
    if not _allowed(user_id):
        await callback.answer("Нет доступа", show_alert=True)
        return
    await callback.answer()
    action = callback.data.split(":", 1)[1]
    if action == "no":
        return await callback.message.answer("Отменил, ничего не удалено.")
    if action == "step2":
        keyboard = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(text="Стереть окончательно", callback_data="wipe:yes"),
                    InlineKeyboardButton(text="Отмена", callback_data="wipe:no"),
                ]
            ]
        )
        return await callback.message.answer(
            "Последнее подтверждение: база и файлы будут удалены навсегда. Точно?",
            reply_markup=keyboard,
        )
    if action != "yes":
        return
    try:
        outcome = await asyncio.to_thread(db.wipe_user, user_id)
    except Exception:
        log.exception("Не удалось стереть данные пользователя %s", user_id)
        return await callback.message.answer("Не удалось очистить базу. Подробности в логе бота.")
    PENDING.pop(user_id, None)
    removed = outcome["files"]
    await callback.message.answer(
        "Готово. Данные стёрты.\n"
        f"Удалено файлов: {removed['uploads']}, отчётов: {removed['reports']}."
        "\nМожно начать с чистого листа — загрузите файлы заново."
    )


# ------------------------------------------------------------------- файлы

@dp.message(F.document)
async def on_document(message: Message, bot: Bot) -> None:
    user_id = message.from_user.id
    if not _allowed(user_id):
        return await _deny(message)

    document = message.document
    original_name = document.file_name or "file"
    extension = Path(original_name).suffix.lower()
    if extension not in {".xlsx", ".docx"}:
        return await message.answer("Пришлите .xlsx (зоны или табель) или .docx (отчёт кластера).")

    size = document.file_size or 0
    if size > MAX_UPLOAD_MB * 1024 * 1024:
        return await message.answer(
            f"Файл слишком большой ({_human_size(size)}), лимит {MAX_UPLOAD_MB} МБ."
        )

    safe_name = _safe_filename(original_name)
    paths.ensure_dirs()
    path = paths.UPLOADS / f"{user_id}_{datetime.now():%Y%m%d_%H%M%S}_{safe_name}"
    try:
        await bot.download(document, destination=path)
    except Exception:
        log.exception("Не удалось скачать файл %s", original_name)
        path.unlink(missing_ok=True)
        return await message.answer("Не удалось скачать файл, попробуйте ещё раз.")

    if extension == ".docx":
        kind = detect_docx_kind(path) or CLUSTER
        return await _ingest(user_id, message, kind, path, original_name, size)

    kind = detect_xlsx_kind(path)
    if kind is None:
        previous = PENDING.get(user_id)
        if previous:
            previous[0].unlink(missing_ok=True)
        PENDING[user_id] = (path, original_name, size)
        await message.answer(
            "Не понял, что это за таблица. В ней нет признаков ни зон («камера», «сдача»), "
            "ни табеля («дата», «часы»).\nЧто это за файл?",
            reply_markup=_kind_keyboard(),
        )
        return
    await _ingest(user_id, message, kind, path, original_name, size)


@dp.callback_query(F.data.startswith("kind:"))
async def on_kind(callback: CallbackQuery) -> None:
    user_id = callback.from_user.id
    if not _allowed(user_id):
        await callback.answer("Нет доступа", show_alert=True)
        return
    await callback.answer()
    choice = callback.data.split(":", 1)[1]
    pending = PENDING.pop(user_id, None)
    if choice == "cancel":
        if pending:
            pending[0].unlink(missing_ok=True)
        await callback.message.answer("Ок, файл не добавляю.")
        return
    if not pending or not pending[0].exists():
        await callback.message.answer("Файл уже обработан или потерян — пришлите его ещё раз.")
        return
    path, original_name, size = pending
    kind = ZONES if choice == "zones" else STAFF
    await _ingest(user_id, callback.message, kind, path, original_name, size)


@dp.message(F.photo)
async def on_photo(message: Message, bot: Bot) -> None:
    user_id = message.from_user.id
    if not _allowed(user_id):
        return await _deny(message)
    caption = (message.caption or "").strip().lower()
    if caption not in {"карта", "стенд"}:
        return await message.answer("Подпишите картинку: «карта» или «стенд».")
    kind = "map" if caption == "карта" else "stand"
    photo = message.photo[-1]
    paths.ensure_dirs()
    path = paths.UPLOADS / f"{user_id}_{datetime.now():%Y%m%d_%H%M%S}_{kind}.jpg"
    try:
        await bot.download(photo, destination=path)
    except Exception:
        log.exception("Не удалось скачать фото")
        return await message.answer("Не удалось скачать картинку, попробуйте ещё раз.")
    digest = await asyncio.to_thread(db.sha256_file, path)
    upload_id = db.save_upload(user_id, kind, path.name, str(path), digest, path.stat().st_size)
    db.mark_upload_parsed(upload_id)
    label = "Карта зон обновлена." if kind == "map" else "Скриншот стенда обновлён."
    await message.answer(label)


# ------------------------------------------------------------------ отчёты

@dp.message(Command("report"))
async def cmd_report(message: Message, command: CommandObject) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    arguments = (command.args or "").strip()
    if arguments:
        match = re.match(
            r"^(\d{2}\.\d{2}\.\d{4})\s*[–—-]\s*(\d{2}\.\d{2}\.\d{4})$|^(\d{2}\.\d{2}\.\d{4})\s+(\d{2}\.\d{2}\.\d{4})$",
            arguments,
        )
        if not match:
            return await message.answer("Формат: /report 03.10.2026 23.10.2026")
        first = match.group(1) or match.group(3)
        second = match.group(2) or match.group(4)
        try:
            start, end = _to_date(first), _to_date(second)
        except ValueError:
            return await message.answer("Не понял даты. Формат: /report 03.10.2026 23.10.2026")
        return await _report_for_dates(message, start, end)

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="Эта неделя", callback_data="p:this_week"),
                InlineKeyboardButton(text="Прошлая неделя", callback_data="p:last_week"),
            ],
            [
                InlineKeyboardButton(text="Этот месяц", callback_data="p:this_month"),
                InlineKeyboardButton(text="Прошлый месяц", callback_data="p:last_month"),
            ],
            [InlineKeyboardButton(text="Свой период", callback_data="p:custom")],
        ]
    )
    await message.answer("Выберите период:", reply_markup=keyboard)


def _to_date(text: str) -> date:
    return datetime.strptime(text, "%d.%m.%Y").date()


@dp.callback_query(F.data.startswith("p:"))
async def on_period(callback: CallbackQuery) -> None:
    if not _allowed(callback.from_user.id):
        await callback.answer("Нет доступа", show_alert=True)
        return
    await callback.answer()
    choice = callback.data.split(":", 1)[1]
    if choice == "custom":
        await callback.message.answer("Введите период: 03.10.2026–23.10.2026")
        return
    functions = {
        "this_week": this_week,
        "last_week": last_week,
        "this_month": this_month,
        "last_month": last_month,
    }
    period = functions[choice]()
    await _report_for_dates(callback.message, period.start, period.end)


@dp.message(F.text.regexp(r"^\s*\d{2}\.\d{2}\.\d{4}\s*[–—-]\s*\d{2}\.\d{2}\.\d{4}\s*$"))
async def on_custom_period(message: Message) -> None:
    if not _allowed(message.from_user.id):
        return await _deny(message)
    parts = re.split(r"\s*[–—-]\s*", message.text.strip())
    try:
        start, end = _to_date(parts[0]), _to_date(parts[1])
    except (ValueError, IndexError):
        return await message.answer("Не понял даты. Формат: 03.10.2026–23.10.2026")
    await _report_for_dates(message, start, end)


async def _report_for_dates(message: Message, start: date, end: date) -> None:
    if start > end:
        return await message.answer("Дата «с» позже даты «по». Попробуйте снова.")

    user_id = message.from_user.id
    status = db.get_status(user_id)
    missing = []
    if not status["zones"]["zones"]:
        missing.append("таблица зон")
    if not status["cluster"]["models"] and not status["cluster"]["periods"]:
        missing.append("отчёт кластера")
    if missing:
        return await message.answer(
            "Пока не хватает данных: " + ", ".join(missing) + ".\n"
            "Пришлите файлы и повторите /report."
        )

    try:
        result = await asyncio.to_thread(_build_report, user_id, start, end)
    except MissingData as exc:
        return await message.answer(str(exc))
    except Exception:
        log.exception("Ошибка сборки отчёта %s–%s", start, end)
        return await message.answer("Не удалось собрать отчёт: внутренняя ошибка. Подробности в логе бота.")

    note_lines = []
    if not status["staff"]["days"]:
        note_lines.append("Табель не загружен — график переработок не добавлен.")
    elif not result["overtime"].rows:
        note_lines.append("В табеле нет дней за выбранный период — график переработок не построен.")
    note_lines.extend(result["overtime"].warnings)
    note_lines.extend(result["warnings"])
    if note_lines:
        await message.answer("\n".join(note_lines))

    caption = (
        f"Готово: {format_percent(result['slide1'].done_percent)} — "
        f"столько объёма Садового кольца сдано на конец периода."
    )
    await message.answer_document(FSInputFile(result["path"]), caption=caption)


def _resolve_path(value: str) -> Path:
    path = Path(value)
    return path if path.is_absolute() else paths.BASE_DIR / path


def _build_report(user_id: int, start: date, end: date) -> dict:
    with REPORT_LOCK:
        return _build_report_impl(user_id, start, end)


def _build_report_impl(user_id: int, start: date, end: date) -> dict:
    """Собирает отчёт из накопленной базы (выполняется в отдельном потоке)."""
    zones = db.load_zones(user_id)
    if not zones.zones:
        raise MissingData("В базе нет зон. Загрузите таблицу зон.")

    slide1 = build_slide1(zones, start, end)

    cluster = filter_cluster_by_period(db.load_cluster(user_id), start, end)
    if not cluster.blocks:
        raise MissingData("За выбранный период в отчёте кластера нет моделей.")
    warnings = [
        "В отчёте кластера есть блоки без поштучных моделей — их цифры относятся "
        "к периоду самого документа, а не к выбранному."
        for block in cluster.blocks
        if not block.models
    ]
    warnings = list(dict.fromkeys(warnings))

    staff_days = db.load_staff_days(user_id)
    overtime = compute_overtime(staff_days, start, end) if staff_days else OvertimeResult()

    map_upload = db.last_upload(user_id, "map")
    stand_upload = db.last_upload(user_id, "stand")
    note = db.get_setting(user_id, "note") or ""
    stand_text = db.get_setting(user_id, "stand") or DEFAULT_STAND_TEXT

    reports_dir = paths.REPORTS / str(user_id)
    reports_dir.mkdir(parents=True, exist_ok=True)
    output = reports_dir / (
        f"report_{start:%Y%m%d}_{end:%Y%m%d}_{datetime.now():%H%M%S}.pptx"
    )

    build_presentation(
        output_path=output,
        period_text=f"{start:%d.%m.%Y}–{end:%d.%m.%Y}",
        slide1=slide1,
        cluster=cluster,
        map_image=_resolve_path(map_upload["path"]) if map_upload else None,
        stand_image=_resolve_path(stand_upload["path"]) if stand_upload else None,
        note=note,
        stand_text=stand_text,
        overtime_rows=overtime.rows or None,
        norm_hours=overtime.norm_hours,
    )
    db.save_report(user_id, start, end, str(output))
    return {"path": output, "slide1": slide1, "overtime": overtime, "warnings": warnings}


# ------------------------------------------------------------------ запуск

async def on_error(event: ErrorEvent) -> None:
    log.exception("Необработанная ошибка", exc_info=event.exception)
    update = event.update
    target = update.message or (update.callback_query.message if update.callback_query else None)
    if target is None:
        return
    try:
        await target.answer("Внутренняя ошибка. Попробуйте ещё раз или посмотрите лог бота.")
    except Exception:
        log.exception("Не удалось сообщить об ошибке пользователю")


dp.errors.register(on_error)


async def main() -> None:
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(name)s: %(message)s",
    )
    paths.ensure_dirs()
    if not BOT_TOKEN:
        print("ОШИБКА: не задан BOT_TOKEN (см. .env.example)")
        return
    db.init_db()
    migrated = db.migrate_legacy_staff(paths.STORAGE)
    if migrated:
        log.info("Перенёс табель из старого staff.json: %s пользовател(ь/я/ей)", migrated)
    restored = db.backfill_from_uploads()
    if any(restored.values()):
        log.info("Достроил базу из сохранённых файлов: %s", restored)

    bot = Bot(BOT_TOKEN, default=DefaultBotProperties(parse_mode=None))
    try:
        await bot.set_my_commands(
            [
                BotCommand(command="start", description="Приветствие"),
                BotCommand(command="report", description="Сформировать отчёт"),
                BotCommand(command="status", description="Что есть в базе"),
                BotCommand(command="note", description="Комментарий на слайд 1"),
                BotCommand(command="stand", description="Подпись стенда"),
                BotCommand(command="reset", description="Очистить базу"),
                BotCommand(command="wipe", description="Стереть всё: база и файлы"),
                BotCommand(command="help", description="Справка"),
            ]
        )
        log.info("Бот запущен")
        await dp.start_polling(bot)
    finally:
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())
