import os
import json
import uuid
from pathlib import Path
from datetime import datetime, time
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    TypeHandler, ApplicationHandlerStop,
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)

TOKEN = os.environ["TELEGRAM_TOKEN"]
TZ = os.getenv("TIMEZONE", "Europe/Vilnius")

DATA = Path(os.getenv("DATA_DIR", "data"))
DATA.mkdir(parents=True, exist_ok=True)

EXCEL = DATA / "organizer.xlsx"
SETTINGS = DATA / "reminders.json"

HEADERS = {
    "Movies": ["ID", "Название", "Год", "Жанр", "Статус", "Добавлено"],
    "Tasks": ["ID", "Задача", "Категория", "Срок", "Приоритет", "Статус", "Добавлено"],
    "Plans": ["ID плана", "Название плана", "Шаг", "Действие", "Статус"]
}


def workbook():
    if EXCEL.exists():
        return load_workbook(EXCEL)

    wb = Workbook()
    wb.remove(wb.active)

    for name, headers in HEADERS.items():
        wb.create_sheet(name).append(headers)

    wb.save(EXCEL)
    return wb


def save_reminders(data):
    SETTINGS.write_text(
        json.dumps(data, ensure_ascii=False),
        encoding="utf-8"
    )


def read_reminders():
    if not SETTINGS.exists():
        return {}
    try:
        return json.loads(SETTINGS.read_text(encoding="utf-8"))
    except Exception:
        return {}


def schedule_reminder(app, chat_id, clock):
    hour, minute = map(int, clock.split(":"))

    if not (0 <= hour <= 23 and 0 <= minute <= 59):
        raise ValueError("Invalid time")

    name = f"reminder_{chat_id}"

    for job in app.job_queue.get_jobs_by_name(name):
        job.schedule_removal()

    app.job_queue.run_daily(
        daily_reminder,
        time=time(hour, minute, tzinfo=ZoneInfo(TZ)),
        data={"chat_id": int(chat_id)},
        name=name
    )


def add_movie(title, year="", genre=""):
    wb = workbook()
    wb["Movies"].append([
        uuid.uuid4().hex[:8],
        title, year, genre, "Хочу посмотреть",
        datetime.now().isoformat(timespec="minutes")
    ])
    wb.save(EXCEL)


def add_task(title, category="Общее", due="", priority="Обычный"):
    wb = workbook()
    wb["Tasks"].append([
        uuid.uuid4().hex[:8],
        title, category, due, priority, "Не начато",
        datetime.now().isoformat(timespec="minutes")
    ])
    wb.save(EXCEL)


def add_plan(title, steps):
    wb = workbook()
    plan_id = uuid.uuid4().hex[:8]

    for number, step in enumerate(steps, 1):
        wb["Plans"].append([
            plan_id, title, number, step, "Не начато"
        ])

    wb.save(EXCEL)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Привет! Я твой личный органайзер.\n\n"
        "Добавляй информацию текстовыми командами:\n\n"
        "/addmovie Название | год | жанр\n"
        "/addtask Задача | категория | срок | приоритет\n"
        "/addplan Название плана | шаг 1; шаг 2; шаг 3\n\n"
        "Просмотр информации:\n"
        "/movies — мои фильмы\n"
        "/tasks — мои задачи\n"
        "/plans — мои планы\n"
        "/export — скачать Excel\n\n"
        "/remind 09:00 — ежедневные напоминания\n"
        "/stopreminders — отключить напоминания\n"
    )


async def addmovie_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    raw = update.message.text.partition(" ")[2].strip()
    parts = [x.strip() for x in raw.split("|")]

    if not parts or not parts[0]:
        await update.message.reply_text(
            "Формат:\n/addmovie Интерстеллар | 2014 | Фантастика"
        )
        return

    add_movie(
        parts[0],
        parts[1] if len(parts) > 1 else "",
        parts[2] if len(parts) > 2 else ""
    )

    await update.message.reply_text(
        f"Фильм «{parts[0]}» добавлен!"
    )


async def addtask_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    raw = update.message.text.partition(" ")[2].strip()
    parts = [x.strip() for x in raw.split("|")]

    if not parts or not parts[0]:
        await update.message.reply_text(
            "Формат:\n/addtask Купить продукты | Личное | 25.12.2026 | Высокий"
        )
        return

    add_task(
        parts[0],
        parts[1] if len(parts) > 1 and parts[1] else "Общее",
        parts[2] if len(parts) > 2 else "",
        parts[3] if len(parts) > 3 and parts[3] else "Обычный"
    )

    await update.message.reply_text(
        f"Задача «{parts[0]}» добавлена!"
    )


async def addplan_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    raw = update.message.text.partition(" ")[2].strip()
    parts = raw.split("|", 1)

    if len(parts) != 2 or not parts[0].strip():
        await update.message.reply_text(
            "Формат:\n/addplan Подготовка к поездке | Купить билеты; Забронировать отель; Собрать вещи"
        )
        return

    title = parts[0].strip()
    steps = [x.strip() for x in parts[1].split(";") if x.strip()]

    if not steps:
        await update.message.reply_text("Добавь хотя бы один шаг плана.")
        return

    add_plan(title, steps)

    await update.message.reply_text(
        f"План «{title}» создан!\nШагов добавлено: {len(steps)}"
    )


async def movies(update: Update, context: ContextTypes.DEFAULT_TYPE):
    wb = workbook()
    rows = list(wb["Movies"].iter_rows(min_row=2, values_only=True))

    if not rows:
        await update.message.reply_text("Список фильмов пока пуст.")
        return

    text = "МОИ ФИЛЬМЫ\n\n"

    for row in rows:
        text += f"• {row[1]} ({row[2] or 'год неизвестен'}) — {row[4]}\n"

    await update.message.reply_text(text[:4000])


async def tasks(update: Update, context: ContextTypes.DEFAULT_TYPE):
    wb = workbook()
    ws = wb["Tasks"]
    keyboard = []
    lines = ["МОИ ЗАДАЧИ\n"]

    for row in ws.iter_rows(min_row=2):
        task_id = row[0].value
        title = row[1].value
        status = row[5].value

        if status != "Выполнено":
            lines.append(f"• {title} — {status}")
            keyboard.append([
                InlineKeyboardButton(
                    f"✓ Выполнить: {str(title)[:35]}",
                    callback_data=f"task:{task_id}"
                )
            ])

    if not keyboard:
        await update.message.reply_text("Активных задач нет.")
        return

    await update.message.reply_text(
        "\n".join(lines)[:4000],
        reply_markup=InlineKeyboardMarkup(keyboard[:50])
    )


async def plans(update: Update, context: ContextTypes.DEFAULT_TYPE):
    wb = workbook()
    groups = {}

    for row in wb["Plans"].iter_rows(min_row=2, values_only=True):
        pid, title, number, action, status = row
        groups.setdefault(pid, {"title": title, "steps": []})
        groups[pid]["steps"].append((number, action, status))

    if not groups:
        await update.message.reply_text("Планов пока нет.")
        return

    for pid, plan in groups.items():
        steps = sorted(plan["steps"])
        done = sum(s[2] == "Выполнено" for s in steps)

        text = f"ПЛАН: {plan['title']}\nПрогресс: {done}/{len(steps)}\n\n"

        for number, action, status in steps:
            mark = "✓" if status == "Выполнено" else "○"
            text += f"{mark} {number}. {action}\n"

        pending = next((s for s in steps if s[2] != "Выполнено"), None)
        markup = None

        if pending:
            markup = InlineKeyboardMarkup([[
                InlineKeyboardButton(
                    f"Выполнить шаг {pending[0]}",
                    callback_data=f"plan:{pid}:{pending[0]}"
                )
            ]])

        await update.message.reply_text(text, reply_markup=markup)


async def button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    parts = query.data.split(":")
    wb = workbook()

    if parts[0] == "task":
        for row in wb["Tasks"].iter_rows(min_row=2):
            if row[0].value == parts[1]:
                row[5] = "Выполнено"
                break

        wb.save(EXCEL)
        await query.edit_message_text("Задача отмечена как выполненная.")

    elif parts[0] == "plan":
        pid, number = parts[1], int(parts[2])
        rows = list(wb["Plans"].iter_rows(min_row=2))

        matching = [r for r in rows if r[0].value == pid]
        matching.sort(key=lambda r: r[2].value)

        previous_pending = any(
            r[2].value < number and r[4].value != "Выполнено"
            for r in matching
        )

        target = next(
            (r for r in matching if r[2].value == number), None
        )

        if previous_pending or not target or target[4].value == "Выполнено":
            await query.edit_message_text(
                "Сначала выполни предыдущие шаги."
            )
            return

        target[4] = "Выполнено"
        wb.save(EXCEL)

        await query.edit_message_text(
            f"Шаг {number} выполнен! Прогресс сохранён."
        )


async def export_excel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    wb = workbook()
    wb.save(EXCEL)

    with EXCEL.open("rb") as file:
        await update.message.reply_document(
            document=file,
            filename="My_Organizer.xlsx"
        )


async def daily_reminder(context: ContextTypes.DEFAULT_TYPE):
    chat_id = context.job.data["chat_id"]
    wb = workbook()

    pending = [
        row[1].value
        for row in wb["Tasks"].iter_rows(min_row=2)
        if row[5].value != "Выполнено"
    ]

    if pending:
        message = "Напоминание! У тебя есть незавершённые дела:\n\n"
        message += "\n".join(f"• {x}" for x in pending[:30])
    else:
        message = "На сегодня незавершённых задач нет!"

    await context.bot.send_message(chat_id=chat_id, text=message)


async def remind(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.args:
        await update.message.reply_text(
            "Напиши время, например: /remind 09:00"
        )
        return

    clock = context.args[0]

    try:
        schedule_reminder(
            context.application,
            update.effective_chat.id,
            clock
        )

        settings = read_reminders()
        settings[str(update.effective_chat.id)] = clock
        save_reminders(settings)

        await update.message.reply_text(
            f"Ежедневные напоминания установлены на {clock}."
        )

    except Exception:
        await update.message.reply_text(
            "Неверное время. Используй формат HH:MM."
        )


async def stop_reminders(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    name = f"reminder_{chat_id}"

    for job in context.job_queue.get_jobs_by_name(name):
        job.schedule_removal()

    settings = read_reminders()
    settings.pop(str(chat_id), None)
    save_reminders(settings)

    await update.message.reply_text("Напоминания отключены.")


async def post_init(app):
    for chat_id, clock in read_reminders().items():
        try:
            schedule_reminder(app, chat_id, clock)
        except Exception as e:
            print("REMINDER ERROR:", repr(e))


async def authorize(update, context):
    owner_id = int(os.environ["OWNER_ID"])

    if not update.effective_user or update.effective_user.id != owner_id:
        if update.effective_message:
            await update.effective_message.reply_text("Это личный бот.")
        raise ApplicationHandlerStop


async def photo_disabled(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "В бесплатной версии распознавание фотографий отключено.\n\n"
        "Добавляй информацию текстовыми командами. "
        "Напиши /start, чтобы увидеть инструкции."
    )


def main():
    app = (
        Application.builder()
        .token(TOKEN)
        .post_init(post_init)
        .build()
    )

    app.add_handler(TypeHandler(Update, authorize), group=-1)

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("addmovie", addmovie_command))
    app.add_handler(CommandHandler("addtask", addtask_command))
    app.add_handler(CommandHandler("addplan", addplan_command))

    app.add_handler(CommandHandler("movies", movies))
    app.add_handler(CommandHandler("tasks", tasks))
    app.add_handler(CommandHandler("plans", plans))
    app.add_handler(CommandHandler("export", export_excel))
    app.add_handler(CommandHandler("remind", remind))
    app.add_handler(CommandHandler("stopreminders", stop_reminders))

    app.add_handler(CallbackQueryHandler(button))

    app.add_handler(
        MessageHandler(
            filters.PHOTO | filters.Document.IMAGE,
            photo_disabled
        )
    )

    app.run_polling()


if __name__ == "__main__":
    main()
