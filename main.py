import os
import json
import uuid
import base64
from pathlib import Path
from datetime import datetime, time
from zoneinfo import ZoneInfo

from openpyxl import Workbook, load_workbook
from openai import OpenAI
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (TypeHandler, ApplicationHandlerStop, 
    Application, CommandHandler, MessageHandler, CallbackQueryHandler,
    ContextTypes, filters
)

TOKEN = os.environ["TELEGRAM_TOKEN"]
OPENAI_KEY = os.environ["OPENAI_API_KEY"]
TZ = os.getenv("TIMEZONE", "Europe/Amsterdam")

client = OpenAI(api_key=OPENAI_KEY)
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


def add_data(data):
    wb = workbook()
    now = datetime.now().isoformat(timespec="minutes")

    for movie in data.get("movies", []):
        if movie.get("title"):
            wb["Movies"].append([
                uuid.uuid4().hex[:8],
                movie["title"], movie.get("year", ""),
                movie.get("genre", ""), "Хочу посмотреть", now
            ])

    for task in data.get("tasks", []):
        if task.get("title"):
            wb["Tasks"].append([
                uuid.uuid4().hex[:8],
                task["title"], task.get("category", "Общее"),
                task.get("due_date", ""),
                task.get("priority", "Обычный"),
                "Не начато", now
            ])

    plan = data.get("plan") or {}
    if plan.get("title") and plan.get("steps"):
        plan_id = uuid.uuid4().hex[:8]
        for number, step in enumerate(plan["steps"], 1):
            wb["Plans"].append([
                plan_id, plan["title"], number,
                str(step), "Не начато"
            ])

    wb.save(EXCEL)
    return (
        len(data.get("movies", [])),
        len(data.get("tasks", [])),
        len(plan.get("steps", []))
    )


async def recognize_image(image_bytes):
    encoded = base64.b64encode(image_bytes).decode("utf-8")

    response = client.chat.completions.create(
        model="gpt-4o-mini",
        response_format={"type": "json_object"},
        messages=[
            {
                "role": "system",
                "content": """
Ты помощник по организации личных дел.
Распознавай текст на изображении.
Верни только JSON следующей структуры:
{
 "movies": [{"title":"","year":"","genre":""}],
 "tasks": [{"title":"","category":"","due_date":"","priority":""}],
 "plan": {"title":"","steps":[]}
}
Если раздел отсутствует, верни пустой список.
Если план отсутствует, верни null.
Не придумывай названия, даты и действия.
Сохраняй исходный порядок шагов.
Не превращай шаги плана в обычные задачи.
Если информация неразборчива, не угадывай её.
"""
            },
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": "Распознай информацию на этом скриншоте."
                    },
                    {
                        "type": "image_url",
                        "image_url": {
                            "url": f"data:image/jpeg;base64,{encoded}"
                        }
                    }
                ]
            }
        ]
    )
    return json.loads(response.choices[0].message.content)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Привет! Я твой личный органайзер.\n\n"
        "Отправляй скриншоты, а я распределю информацию по Excel.\n\n"
        "/movies — мои фильмы\n"
        "/tasks — мои задачи\n"
        "/plans — мои планы\n"
        "/export — скачать Excel\n"
        "/remind 09:00 — ежедневные напоминания\n"
        "/stopreminders — отключить напоминания"
    )


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Изучаю скриншот...")

    try:
        if update.message.photo:
            file_id = update.message.photo[-1].file_id
        else:
            file_id = update.message.document.file_id

        file = await context.bot.get_file(file_id)
        image_bytes = await file.download_as_bytearray()
        result = await recognize_image(bytes(image_bytes))
        movies, tasks, steps = add_data(result)

        if movies + tasks + steps == 0:
            await update.message.reply_text(
                "Не удалось распознать подходящую информацию. "
                "Попробуй отправить более чёткий скриншот."
            )
            return

        await update.message.reply_text(
            "Готово! Информация сохранена в Excel.\n\n"
            f"Фильмов добавлено: {movies}\n"
            f"Задач добавлено: {tasks}\n"
            f"Шагов плана добавлено: {steps}\n\n"
            "Используй /movies, /tasks или /plans."
        )

    except Exception as e:
        print("PHOTO ERROR:", repr(e))
        await update.message.reply_text(
            "Не получилось обработать изображение. "
            "Проверь настройки сервера и попробуй ещё раз."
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
        task_id, title, category, due, priority, status = (
            row[0].value, row[1].value, row[2].value,
            row[3].value, row[4].value, row[5].value
        )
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
                "Этот шаг пока нельзя отметить. "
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
            document=file, filename="My_Organizer.xlsx"
        )


async def daily_reminder(context: ContextTypes.DEFAULT_TYPE):
    chat_id = context.job.data["chat_id"]
    wb = workbook()
    pending = [
        row[1].value for row in wb["Tasks"].iter_rows(min_row=2)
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
        schedule_reminder(context.application, update.effective_chat.id, clock)
        settings = read_reminders()
        settings[str(update.effective_chat.id)] = clock
        save_reminders(settings)
        await update.message.reply_text(
            f"Ежедневные напоминания установлены на {clock}."
        )
    except Exception:
        await update.message.reply_text(
            "Неверное время. Используй формат HH:MM, например /remind 09:00"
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
      

def main():
    app = (
        Application.builder()
        .token(TOKEN)
        .post_init(post_init)
        .build()
    )

    app.add_handler(TypeHandler(Update, authorize), group=-1)

    app.add_handler(CommandHandler("start", start))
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
            handle_photo
        )
    )

    app.run_polling()


if __name__ == "__main__":
    main()
