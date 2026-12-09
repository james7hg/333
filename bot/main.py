"""Telegram-бот для отчётов ГСП-производства."""
import asyncio
import os
import sys
from datetime import date, datetime
from pathlib import Path

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from aiogram import Bot, Dispatcher, F
from aiogram.filters import Command, CommandObject
from aiogram.types import (
    Message, CallbackQuery, InlineKeyboardMarkup, InlineKeyboardButton,
    FSInputFile, BotCommand,
)
from dotenv import load_dotenv

from storage.db import (
    init_db, save_upload, get_last_upload,
    save_zones_and_models, save_cluster_blocks, save_report, get_status,
)
from core.zones_reader import read_zones
from core.cluster_reader import (
    read_cluster_docx, read_cluster_docx_general, filter_cluster_by_period,
)
from core.period import this_week, last_week, this_month, last_month
from core.metrics import build_slide1
from core.slides import build_presentation
from core.texts import format_percent


load_dotenv()
BOT_TOKEN = os.getenv("BOT_TOKEN", "")
ALLOWED_IDS = {
    int(x.strip()) for x in os.getenv("ALLOWED_USER_IDS", "").split(",") if x.strip()
}
STORAGE = Path("storage")
STORAGE.mkdir(exist_ok=True)
(STORAGE / "uploads").mkdir(exist_ok=True)
(STORAGE / "reports").mkdir(exist_ok=True)

user_note: dict[int, str] = {}
stand_text: dict[int, str] = {}

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()


def _allowed_user(user_id: int) -> bool:
    if not ALLOWED_IDS:
        return True
    return user_id in ALLOWED_IDS


def _allowed(message: Message) -> bool:
    return _allowed_user(message.from_user.id)


async def _deny(message: Message):
    await message.answer("Нет доступа.")


async def _send_problems(message: Message, problems: list[str]):
    """Отправляет список проблем, разбивая по 10 на сообщение."""
    if not problems:
        return
    chunk_size = 10
    for i in range(0, len(problems), chunk_size):
        chunk = problems[i:i + chunk_size]
        if i == 0:
            header = f"Проблемы в данных: {len(problems)}\n"
        else:
            header = f"Проблемы ({i + 1}–{i + len(chunk)} из {len(problems)}):\n"
        text = header + "\n".join(f"— {p}" for p in chunk)
        await message.answer(text)


@dp.message(Command("start"))
async def cmd_start(message: Message):
    if not _allowed(message):
        return await _deny(message)
    await message.answer(
        "Привет! Я собираю отчёт ГСП-производства за 3 слайда.\n\n"
        "Что загрузить:\n"
        "1. Таблицу зон (.xlsx) — как «Файл»\n"
        "2. Отчёт кластера (.docx) — как «Файл»\n"
        "3. Карту зон — как «Фото» с подписью «карта»\n"
        "4. Скриншот стенда — как «Фото» с подписью «стенд»\n\n"
        "Потом вызовите /report.\n"
        "Список всех команд — /help."
    )


@dp.message(Command("help"))
async def cmd_help(message: Message):
    if not _allowed(message):
        return await _deny(message)
    await message.answer(
        "Команды:\n"
        "/start — приветствие и инструкция\n"
        "/report — сформировать отчёт (кнопки периодов или /report 03.10.2026 23.10.2026)\n"
        "/status — что загружено и когда\n"
        "/note текст — комментарий для слайда 1\n"
        "/stand текст — текст подзаголовка слайда 2\n"
        "/help — эта справка\n\n"
        "Как загружать файлы:\n"
        "— .xlsx и .docx — отправляйте как «Файл» (документ)\n"
        "— картинки — как «Фото» с подписью «карта» или «стенд»"
    )


@dp.message(Command("status"))
async def cmd_status(message: Message):
    if not _allowed(message):
        return await _deny(message)
    s = get_status()
    lines = ["Статус загрузок:"]
    names = {"xlsx": "Таблица зон", "docx": "Отчёт кластера",
             "map": "Карта зон", "stand": "Скриншот стенда"}
    for k, label in names.items():
        if s.get(k):
            lines.append(f"— {label}: {s[k]['uploaded_at']} ({s[k]['filename']})")
        else:
            lines.append(f"— {label}: не загружено")
    if s.get("last_report"):
        r = s["last_report"]
        lines.append(f"\nПоследний отчёт: {r['period_start']}–{r['period_end']} "
                     f"({r['created_at']})")
    await message.answer("\n".join(lines))


@dp.message(Command("note"))
async def cmd_note(message: Message, command: CommandObject):
    if not _allowed(message):
        return await _deny(message)
    text = command.args or ""
    user_note[message.from_user.id] = text
    await message.answer(f"Комментарий сохранён: «{text}»")


@dp.message(Command("stand"))
async def cmd_stand(message: Message, command: CommandObject):
    if not _allowed(message):
        return await _deny(message)
    text = command.args or ""
    stand_text[message.from_user.id] = text
    await message.answer(f"Текст стенда сохранён: «{text}»")


@dp.message(F.document)
async def on_document(message: Message):
    if not _allowed(message):
        return await _deny(message)
    doc = message.document
    name = doc.file_name or "file"
    ext = Path(name).suffix.lower()
    if ext not in (".xlsx", ".docx"):
        return await message.answer("Пришлите .xlsx или .docx.")
    path = STORAGE / "uploads" / f"{datetime.now():%Y%m%d_%H%M%S}_{name}"
    await bot.download(doc, destination=path)
    uid = message.from_user.id

    if ext == ".xlsx":
        try:
            r = read_zones(path)
        except Exception as e:
            return await message.answer(f"Ошибка чтения Excel: {e}")
        save_upload(uid, "xlsx", name, str(path))
        save_zones_and_models(r)
        await message.answer(
            f"Таблица зон получена: {len(r.zones)} зон, {len(r.models)} моделей. "
            f"Проблем: {len(r.problems)}."
        )
        # Полный список проблем — только при загрузке таблицы
        await _send_problems(message, r.problems)
    else:
        try:
            rep = read_cluster_docx(path)
            if not rep.blocks:
                rep = read_cluster_docx_general(path)
        except Exception as e:
            return await message.answer(f"Ошибка чтения Word: {e}")
        save_upload(uid, "docx", name, str(path))
        save_cluster_blocks(rep)
        periods = [
            f"{b.rig} {b.period_start}–{b.period_end}"
            for b in rep.blocks if b.period_start
        ]
        await message.answer(
            f"Отчёт кластера получен: {len(rep.blocks)} блока.\n" + "\n".join(periods)
        )


@dp.message(F.photo)
async def on_photo(message: Message):
    if not _allowed(message):
        return await _deny(message)
    caption = (message.caption or "").lower().strip()
    if caption not in ("карта", "стенд"):
        return await message.answer(
            "Подпишите картинку: «карта» или «стенд» (в поле подписи к фото)."
        )
    file_type = "map" if caption == "карта" else "stand"
    photo = message.photo[-1]
    path = STORAGE / "uploads" / f"{datetime.now():%Y%m%d_%H%M%S}_{file_type}.jpg"
    await bot.download(photo, destination=path)
    save_upload(message.from_user.id, file_type, path.name, str(path))
    label = "Карта зон обновлена." if file_type == "map" else "Скриншот стенда обновлён."
    await message.answer(label)


@dp.message(Command("report"))
async def cmd_report(message: Message, command: CommandObject):
    if not _allowed(message):
        return await _deny(message)
    args = (command.args or "").strip()
    if args:
        parts = args.split()
        if len(parts) == 2:
            try:
                d1 = datetime.strptime(parts[0], "%d.%m.%Y").date()
                d2 = datetime.strptime(parts[1], "%d.%m.%Y").date()
                return await _generate_report(message, d1, d2)
            except ValueError:
                return await message.answer("Формат: /report 03.10.2026 23.10.2026")
        return await message.answer("Формат: /report 03.10.2026 23.10.2026")

    kb = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="Эта неделя", callback_data="p:this_week"),
         InlineKeyboardButton(text="Прошлая неделя", callback_data="p:last_week")],
        [InlineKeyboardButton(text="Этот месяц", callback_data="p:this_month"),
         InlineKeyboardButton(text="Прошлый месяц", callback_data="p:last_month")],
        [InlineKeyboardButton(text="Свой период", callback_data="p:custom")],
    ])
    await message.answer("Выберите период:", reply_markup=kb)


@dp.callback_query(F.data.startswith("p:"))
async def on_period_choice(cb: CallbackQuery):
    if not _allowed_user(cb.from_user.id):
        await cb.answer("Нет доступа", show_alert=True)
        return
    choice = cb.data.split(":", 1)[1]
    await cb.answer()
    if choice == "custom":
        await cb.message.answer("Введите период: 03.10.2026–23.10.2026")
        return
    fn = {"this_week": this_week, "last_week": last_week,
          "this_month": this_month, "last_month": last_month}[choice]
    p = fn()
    await _generate_report(cb.message, p.start, p.end)


@dp.message(F.text.regexp(r"^\d{2}\.\d{2}\.\d{4}[–-]\d{2}\.\d{2}\.\d{4}$"))
async def on_custom_period(message: Message):
    if not _allowed(message):
        return await _deny(message)
    txt = message.text.replace("–", "-")
    a, b = txt.split("-")
    try:
        d1 = datetime.strptime(a, "%d.%m.%Y").date()
        d2 = datetime.strptime(b, "%d.%m.%Y").date()
    except ValueError:
        return await message.answer("Не понял даты. Формат: 03.10.2026–23.10.2026")
    if d1 > d2:
        return await message.answer("Дата «с» позже даты «по». Попробуйте снова.")
    await _generate_report(message, d1, d2)


async def _generate_report(message: Message, d1: date, d2: date):
    uid = message.from_user.id
    xlsx = get_last_upload("xlsx")
    docx = get_last_upload("docx")
    map_up = get_last_upload("map")
    stand_up = get_last_upload("stand")

    if not xlsx or not docx:
        return await message.answer(
            "Сначала загрузите таблицу зон (.xlsx) и отчёт кластера (.docx)."
        )

    r = read_zones(xlsx["path"])
    slide1 = build_slide1(r, d1, d2)
    total_models = sum(1 for m in r.models if not m.excluded)

    cluster = read_cluster_docx(docx["path"])
    if not cluster.blocks:
        cluster = read_cluster_docx_general(docx["path"])
    cluster = filter_cluster_by_period(cluster, d1, d2)

    if not cluster.blocks:
        return await message.answer(
            f"В отчёте кластера нет моделей за период {d1:%d.%m.%Y}–{d2:%d.%m.%Y}."
        )

    out = STORAGE / "reports" / f"report_{d1:%Y%m%d}_{d2:%Y%m%d}.pptx"
    build_presentation(
        output_path=out,
        period_text=f"{d1:%d.%m.%Y}–{d2:%d.%m.%Y}",
        slide1=slide1,
        total_models=total_models,
        cluster=cluster,
        map_image=map_up["path"] if map_up else None,
        stand_image=stand_up["path"] if stand_up else None,
        note=user_note.get(uid, ""),
        stand_text=stand_text.get(uid, "на 17 стенде в 1/4"),
    )

    save_report(uid, d1.isoformat(), d2.isoformat(), str(out))
    caption = (
        f"Готово: {format_percent(slide1.done_percent)} сдано. "
        f"Проблем в данных: {len(r.problems)}."
    )
    await message.answer_document(FSInputFile(out), caption=caption)


async def main():
    init_db()
    if not BOT_TOKEN:
        print("ОШИБКА: не задан BOT_TOKEN в .env")
        return

    await bot.set_my_commands([
        BotCommand(command="start",  description="Приветствие и инструкция"),
        BotCommand(command="report", description="Сформировать отчёт за период"),
        BotCommand(command="status", description="Что загружено и когда"),
        BotCommand(command="note",   description="Комментарий для слайда 1"),
        BotCommand(command="stand",  description="Текст подзаголовка слайда 2"),
        BotCommand(command="help",   description="Справка по командам"),
    ])

    print("Бот запущен. Ctrl+C — остановить.")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())