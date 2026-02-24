import re
import openpyxl
import traceback
from datetime import datetime, timezone
from telegram import Update, MessageEntity
from telegram.ext import Application, MessageHandler, filters, ContextTypes, CommandHandler

# === Настройки ===
BOT_TOKEN = '8704362391:AAFMaE_U1j_jVb1em5eghxjnwWjDYVypEKc'  # Заменить на свой токен
ADMIN_IDS = [1087968824, 7014150417, 777000]  # ID администраторов

# Файлы логов
LOG_FILE = "deleted_messages_log.xlsx"
ERROR_LOG_FILE = "error_log.xlsx"
ACTIVITY_LOG_FILE = "bot_activity_log.xlsx"  # ← Новый файл

# Время запуска бота
START_TIME = datetime.now(timezone.utc)
print(f"Бот запущен в {START_TIME.strftime('%Y-%m-%d %H:%M:%S')} UTC")


# === Логирование удалённых сообщений в Excel ===
def log_deleted_message(user_id, username, message_text, timestamp):
    timestamp_str = timestamp.strftime("%Y-%m-%d %H:%M:%S")
    try:
        workbook = openpyxl.load_workbook(LOG_FILE)
        sheet = workbook.active
    except FileNotFoundError:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.append(["Время", "ID пользователя", "Имя пользователя", "Текст сообщения"])

    sheet.append([timestamp_str, user_id, username, message_text])
    workbook.save(LOG_FILE)
    log_activity(f"[Удаление] Сообщение от {username} ({user_id}): {message_text[:30]}...")  # ← Логируем


# === Логирование ошибок в Excel ===
def log_error(error_message):
    timestamp = datetime.now(timezone.utc)
    timestamp_str = timestamp.strftime("%Y-%m-%d %H:%M:%S")
    try:
        workbook = openpyxl.load_workbook(ERROR_LOG_FILE)
        sheet = workbook.active
    except FileNotFoundError:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.append(["Время", "Сообщение об ошибке"])

    sheet.append([timestamp_str, error_message])
    workbook.save(ERROR_LOG_FILE)
    log_activity(f"[Ошибка] {error_message}")  # ← Логируем


# === Логирование активности бота (все события) ===
def log_activity(activity_message):
    timestamp = datetime.now(timezone.utc)
    timestamp_str = timestamp.strftime("%Y-%m-%d %H:%M:%S")
    try:
        workbook = openpyxl.load_workbook(ACTIVITY_LOG_FILE)
        sheet = workbook.active
    except FileNotFoundError:
        workbook = openpyxl.Workbook()
        sheet = workbook.active
        sheet.append(["Время", "Событие"])

    sheet.append([timestamp_str, activity_message])
    workbook.save(ACTIVITY_LOG_FILE)
    print(f"[Лог активности] {activity_message}")


# === Проверка на наличие любой ссылки в сообщении ===
def contains_url(message) -> bool:
    url_pattern = re.compile(
        r'https?://'  # http:// или https://
        r'(?:[-\w.]|(?:%[\da-fA-F]{2}))+'  # домен
        r'(?:/\S*)?',  # путь
        re.IGNORECASE
    )

    # 1. Проверяем обычный текст
    if message.text and url_pattern.search(message.text):
        return True

    # 2. Проверяем caption (подписи к медиа)
    if message.caption and url_pattern.search(message.caption):
        return True

    # 3. Проверяем entities (встроенные ссылки, например, [текст](url))
    if message.entities:
        for entity in message.entities:
            if entity.type in (MessageEntity.TEXT_LINK, MessageEntity.URL):
                return True

    return False


# === Обработчики событий ===
async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    message = update.message
    if not message:
        log_activity("[DEBUG] Сообщение не распознано.")
        return

    user_id = message.from_user.id
    username = message.from_user.username or "Без имени"
    chat_id = message.chat_id
    timestamp = message.date

    log_activity(f"[DEBUG] Получено сообщение от {username} ({user_id}): {message.text or '[медиа]'}")

    # Пропускаем старые сообщения
    if timestamp < START_TIME:
        log_activity(f"[DEBUG] Сообщение от {username} слишком старое — пропущено.")
        return

    # Админы не проверяются
    if user_id in ADMIN_IDS:
        log_activity(f"[DEBUG] Это админ {username} — сообщение не проверяется.")
        return

    # Удаление пересланных сообщений
    if message.forward_origin:
        log_activity(f"[DEBUG] Пересланное сообщение от {username} — удаляю.")
        log_deleted_message(user_id, username, "[Пересланное сообщение]", datetime.now(timezone.utc))
        await message.delete()
        await context.bot.send_message(chat_id=chat_id, text="Пересылать сообщения запрещено!")
        return

    # Удаление сообщений с любыми ссылками
    if contains_url(message):
        message_text = message.text or message.caption or "[Сообщение с ссылкой]"
        log_activity(f"[DEBUG] Сообщение с ссылкой от {username} — удаляю.")
        log_deleted_message(user_id, username, message_text, datetime.now(timezone.utc))
        await message.delete()
        await context.bot.send_message(chat_id=chat_id, text="Отправка сообщений со ссылками запрещена!")
        return


# === Команда /start ===
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    log_activity("[DEBUG] Вызвана команда /start")
    user_id = update.message.from_user.id
    if user_id in ADMIN_IDS:
        log_activity(f"[DEBUG] Админ {user_id} вошёл.")
        await update.message.reply_text("Добро пожаловать, администратор!")
    else:
        log_activity(f"[DEBUG] Неадмин {user_id} попытался войти.")
        await update.message.reply_text("Вы не являетесь администратором.")


# === Команда /export_log — скачать основные логи ===
async def export_log(update: Update, context: ContextTypes.DEFAULT_TYPE):
    log_activity("[DEBUG] Вызвана команда /export_log")
    user_id = update.message.from_user.id
    if user_id not in ADMIN_IDS:
        log_activity(f"[DEBUG] /export_log: доступ запрещён для {user_id}")
        await update.message.reply_text("Нет доступа.")
        return

    try:
        with open(LOG_FILE, "rb") as file:
            log_activity(f"[DEBUG] Отправляем файл {LOG_FILE}...")
            await update.message.reply_document(document=file, filename="deleted_messages_log.xlsx")
    except FileNotFoundError:
        log_error("Попытка экспорта логов: файл не найден")
        await update.message.reply_text("Файл логов не найден.")
    except Exception as e:
        log_error(f"Ошибка при экспорте логов: {str(e)}")
        traceback.print_exc()
        await update.message.reply_text("Произошла ошибка при получении логов.")


# === Команда /export_errors — скачать логи ошибок ===
async def export_errors(update: Update, context: ContextTypes.DEFAULT_TYPE):
    log_activity("[DEBUG] Вызвана команда /export_errors")
    user_id = update.message.from_user.id
    if user_id not in ADMIN_IDS:
        log_activity(f"[DEBUG] /export_errors: доступ запрещён для {user_id}")
        await update.message.reply_text("Нет доступа.")
        return

    try:
        with open(ERROR_LOG_FILE, "rb") as file:
            log_activity(f"[DEBUG] Отправляем файл {ERROR_LOG_FILE}...")
            await update.message.reply_document(document=file, filename="error_log.xlsx")
    except FileNotFoundError:
        log_error("Попытка экспорта ошибок: файл не найден")
        await update.message.reply_text("Файл ошибок не найден.")
    except Exception as e:
        log_error(f"Ошибка при экспорте ошибок: {str(e)}")
        traceback.print_exc()
        await update.message.reply_text("Произошла ошибка при получении лога ошибок.")


# === Команда /logs — скачать общий журнал активности ===
async def export_activity_logs(update: Update, context: ContextTypes.DEFAULT_TYPE):
    log_activity("[DEBUG] Вызвана команда /logs")
    user_id = update.message.from_user.id
    if user_id not in ADMIN_IDS:
        log_activity(f"[DEBUG] /logs: доступ запрещён для {user_id}")
        await update.message.reply_text("Нет доступа.")
        return

    try:
        with open(ACTIVITY_LOG_FILE, "rb") as file:
            log_activity(f"[DEBUG] Отправляем файл {ACTIVITY_LOG_FILE}...")
            await update.message.reply_document(document=file, filename="bot_activity_log.xlsx")
    except FileNotFoundError:
        log_error("Попытка экспорта журнала активности: файл не найден")
        await update.message.reply_text("Файл журнала активности не найден.")
    except Exception as e:
        log_error(f"Ошибка при экспорте журнала активности: {str(e)}")
        traceback.print_exc()
        await update.message.reply_text("Произошла ошибка при получении журнала активности.")


# === Точка входа ===
def main():
    app = Application.builder().token(BOT_TOKEN).build()

    # Команды должны быть ДО MessageHandler
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("export_log", export_log))
    app.add_handler(CommandHandler("export_errors", export_errors))
    app.add_handler(CommandHandler("logs", export_activity_logs))  # ← Новая команда

    # Обработчик сообщений должен быть ПОСЛЕ команд
    app.add_handler(MessageHandler(filters.ALL, handle_message))

    log_activity("Бот запущен.")
    print("Бот запущен...")
    app.run_polling()


if __name__ == '__main__':
    main() 