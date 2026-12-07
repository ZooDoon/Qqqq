import asyncio
import time
import sqlite3
import re
import json
import os
import html
import urllib.request
import urllib.error
from aiogram.fsm.storage.base import BaseStorage, StorageKey
from openpyxl import Workbook
from io import BytesIO
from datetime import datetime, timedelta
from aiogram import (
    Bot,
    Dispatcher,
    F,
    BaseMiddleware
)
from aiogram.filters import (
    CommandStart,
    Command
)
from aiogram.types import (
    Message,
    ReplyKeyboardMarkup,
    KeyboardButton,
    InlineKeyboardMarkup,
    InlineKeyboardButton,
    CallbackQuery,
    ReplyKeyboardRemove,
    BufferedInputFile,
    FSInputFile,
    PreCheckoutQuery,
    LabeledPrice
)
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.context import FSMContext
from aiogram.exceptions import TelegramBadRequest
from aiogram.enums import ParseMode
from aiogram.client.session.middlewares.base import BaseRequestMiddleware
from aiogram.methods import SendMessage

TOKEN = ""
# Токен платежного провайдера получите в BotFather после подключения ЮKassa.
# Не отправляйте его посторонним и не публикуйте файл с заполненным токеном.
PAYMENT_PROVIDER_TOKEN = ""
# ВАЖНО: продажи цифровых услуг внутри Telegram могут подпадать под правило Stars (XTR).
# Не включать оплату ЮKassa внутри Telegram для разработки ботов, пока допустимость
# именно этой услуги не подтверждена Telegram/провайдером.
TELEGRAM_YOOKASSA_ALLOWED = False

# Lava.top API: заполнить после создания API-ключа и публикации продукта
# с опцией «Цена по запросу через API». Ключи не отправлять в переписку.
LAVA_API_KEY = ""
LAVA_OFFER_ID = "ecd78640-ee42-4cfa-be03-7d10f27bcd38"  # UUID продукта из личного кабинета Lava.top
LAVA_PAYMENT_PROVIDER = ""  # например SMART_GLOCAL / PAY2ME / UNLIMINT / PAYPAL; пусто = выбор Lava.top
LAVA_CURRENCY = "RUB"
# Статус оплаты проверяется официальным GET /api/v1/invoices/{id}.
# Публичный HTTPS-сервер и webhook для этой схемы не обязательны.
# Ссылка возврата клиента не считается подтверждением оплаты.
OWNER_ID = 0  # Главный владелец: перенесите свой ID из локальной версии
OWNER_IDS = []  # Дополнительные владельцы: [123456789, 987654321]

ADMIN_IDS = []  # Дополнительные администраторы из локальной версии

# Главный владелец задаётся ТОЛЬКО в коде через OWNER_ID.
# OWNER_IDS содержит исключительно дополнительных владельцев из SQLite.
OWNER_IDS = sorted(set(int(x) for x in OWNER_IDS if int(x) > 0 and int(x) != OWNER_ID))

def is_primary_owner(user_id):
    return bool(OWNER_ID > 0 and user_id) and int(user_id) == OWNER_ID

def is_owner(user_id):
    return is_primary_owner(user_id) or (bool(user_id) and int(user_id) in OWNER_IDS)

# Главный и дополнительные владельцы получают административные права в памяти.
ADMIN_IDS = list(dict.fromkeys([*ADMIN_IDS, *OWNER_IDS, *([OWNER_ID] if OWNER_ID > 0 else [])]))

db = sqlite3.connect("orders.db")
cursor = db.cursor()

# В SQLite хранятся только дополнительные владельцы. Главный владелец в БД не записывается.
cursor.execute("""
CREATE TABLE IF NOT EXISTS bot_owners (
    telegram_id INTEGER PRIMARY KEY,
    added_at TEXT NOT NULL,
    added_by INTEGER,
    is_primary INTEGER NOT NULL DEFAULT 0
)
""")
# Миграция старой схемы: если главный владелец ранее попадал в таблицу,
# удаляем только его запись; его права теперь определяются исключительно OWNER_ID.
if OWNER_ID > 0:
    cursor.execute("DELETE FROM bot_owners WHERE telegram_id = ?", (OWNER_ID,))
cursor.execute("SELECT telegram_id FROM bot_owners WHERE telegram_id != ?", (OWNER_ID,))
OWNER_IDS[:] = sorted(set(int(row[0]) for row in cursor.fetchall()))

# Постоянный список администраторов: изменения из панели владельца
# сохраняются в SQLite и не теряются после перезапуска бота.
cursor.execute("""
CREATE TABLE IF NOT EXISTS bot_admins (
    telegram_id INTEGER PRIMARY KEY,
    added_at TEXT NOT NULL,
    added_by INTEGER
)
""")
if OWNER_ID > 0:
    cursor.execute("DELETE FROM bot_admins WHERE telegram_id = ?", (OWNER_ID,))
for _admin_id in ADMIN_IDS:
    if _admin_id == OWNER_ID:
        continue
    cursor.execute(
        "INSERT OR IGNORE INTO bot_admins (telegram_id, added_at, added_by) VALUES (?, ?, ?)",
        (_admin_id, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), OWNER_ID if OWNER_ID > 0 else None)
    )
cursor.execute("SELECT telegram_id FROM bot_admins ORDER BY telegram_id")
ADMIN_IDS[:] = sorted(set([*OWNER_IDS, *([OWNER_ID] if OWNER_ID > 0 else []), *[int(row[0]) for row in cursor.fetchall()]]))
# Главный владелец присутствует только в оперативном списке, не в bot_admins.
db.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS bot_media (
    media_key TEXT PRIMARY KEY,
    file_id TEXT NOT NULL
)
""")

db.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS orders (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT,
    phone TEXT,
    description TEXT,
    date TEXT
)
""")

db.commit()




def get_chat_media_label(message):
    """Возвращает понятное название вложения для истории переписки."""
    media_types = (
        ("photo", "📷 Фото"),
        ("document", "📎 Файл"),
        ("video", "🎬 Видео"),
        ("animation", "🎞 GIF/анимация"),
        ("audio", "🎵 Аудио"),
        ("voice", "🎤 Голосовое сообщение"),
        ("video_note", "⭕ Видеосообщение"),
        ("sticker", "🙂 Стикер"),
    )
    for attribute, label in media_types:
        if getattr(message, attribute, None):
            caption = (getattr(message, "caption", None) or "").strip()
            return f"{label}" + (f". Подпись: {caption}" if caption else "")
    return None


async def forward_chat_media(bot, source_message, target_chat_id, sender_label,
                             saved_owner_id, saved_chat_id, saved_type):
    """Копирует вложение собеседнику без потери типа файла и подписи."""
    label = get_chat_media_label(source_message)
    if not label:
        return False

    notice = await bot.send_message(
        chat_id=target_chat_id,
        text=f"{sender_label}: {label}"
    )
    await save_bot_message(
        saved_owner_id, saved_chat_id, notice.message_id, saved_type
    )

    # Определяем сессию независимо от направления пересылки: клиент -> админ
    # или админ -> клиент. Служебная подпись и само вложение удаляются вместе.
    _session_id_for_media = None
    _source_user_id = getattr(getattr(source_message, "from_user", None), "id", None)
    if _source_user_id and _source_user_id not in ADMIN_IDS:
        cursor.execute(
            "SELECT session_id FROM active_chats WHERE telegram_id=? AND admin_id=? AND status='active'",
            (_source_user_id, target_chat_id)
        )
        _media_session_row = cursor.fetchone()
        _session_id_for_media = _media_session_row[0] if _media_session_row else None
    elif _source_user_id in ADMIN_IDS:
        cursor.execute(
            "SELECT session_id FROM active_chats WHERE telegram_id=? AND admin_id=? AND status='active'",
            (target_chat_id, _source_user_id)
        )
        _media_session_row = cursor.fetchone()
        _session_id_for_media = _media_session_row[0] if _media_session_row else None
    if _session_id_for_media:
        track_chat_session_message(_session_id_for_media, target_chat_id, notice.message_id)

    copied = await bot.copy_message(
        chat_id=target_chat_id,
        from_chat_id=source_message.chat.id,
        message_id=source_message.message_id
    )
    copied_message_id = getattr(copied, "message_id", None)
    if copied_message_id:
        await save_bot_message(
            saved_owner_id, saved_chat_id, copied_message_id, saved_type
        )
        # Если вложение отправлено администратором клиенту, сохраняем ID
        # сообщения для удаления из видимого чата при его завершении.
        if _session_id_for_media:
            track_chat_session_message(_session_id_for_media, target_chat_id, copied_message_id)
    return label


class SaveIncomingMessages(BaseMiddleware):
    # Защита от двойных нажатий и одинаковых сообщений-флудов.
    # Администраторские действия и разные сообщения в FSM не блокируются.
    recent_callbacks = {}
    recent_client_messages = {}

    async def __call__(self, handler, event, data):

        user = getattr(event, "from_user", None)
        if not user:
            return await handler(event, data)

        user_id = user.id

        # Заблокированный клиент не может пользоваться командами, меню,
        # заявками и callback-кнопками. Владелец и администраторы не затрагиваются.
        if not is_owner(user_id) and user_id not in ADMIN_IDS:
            cursor.execute(
                "SELECT reason FROM blocked_clients WHERE telegram_id = ?",
                (user_id,)
            )
            blocked_row = cursor.fetchone()
            if blocked_row:
                reason = (blocked_row[0] or "Не указана").strip()
                if isinstance(event, Message):
                    try:
                        await event.delete()
                    except Exception:
                        pass
                    try:
                        await event.bot.send_message(
                            chat_id=event.chat.id,
                            text=(
                                "⛔ ДОСТУП К БОТУ ОГРАНИЧЕН\n\n"
                                "Вы не можете отправлять заявки и пользоваться функциями бота.\n"
                                f"Причина: {reason}"
                            )
                        )
                    except Exception as e:
                        print(f"Не удалось уведомить заблокированного клиента {user_id}: {e}")
                elif isinstance(event, CallbackQuery):
                    try:
                        await event.answer(
                            "⛔ Доступ к боту ограничен.",
                            show_alert=True
                        )
                    except Exception:
                        pass
                return

        # Не даём клиенту дважды выполнить одно и то же inline-действие
        # при быстрой повторной отправке callback Telegram.
        if isinstance(event, CallbackQuery):
            now_mono = asyncio.get_running_loop().time()
            callback_key = (user_id, event.data or "")
            previous = self.recent_callbacks.get(callback_key)
            if previous is not None and now_mono - previous < 1.0:
                try:
                    await event.answer("⏳ Действие уже обрабатывается.")
                except Exception:
                    pass
                return
            self.recent_callbacks[callback_key] = now_mono
            if len(self.recent_callbacks) > 5000:
                self.recent_callbacks = {
                    key: stamp for key, stamp in self.recent_callbacks.items()
                    if now_mono - stamp < 120
                }

        if not isinstance(event, Message):
            return await handler(event, data)

        chat_id = event.chat.id
        text_value = event.text or ""

        # Удаляем только точный повтор одного и того же сообщения за короткий
        # интервал. Разные ответы в анкете и сообщения администратора не трогаем.
        if user_id not in ADMIN_IDS and text_value.strip():
            now_mono = asyncio.get_running_loop().time()
            dedupe_fsm = dp.fsm.get_context(
                bot=event.bot,
                chat_id=chat_id,
                user_id=user_id
            )
            dedupe_state = await dedupe_fsm.get_state()
            message_key = (user_id, chat_id, dedupe_state, text_value.strip())
            previous = self.recent_client_messages.get(message_key)
            if previous is not None and now_mono - previous < 1.2:
                try:
                    await event.delete()
                except Exception:
                    pass
                return
            self.recent_client_messages[message_key] = now_mono
            if len(self.recent_client_messages) > 5000:
                self.recent_client_messages = {
                    key: stamp for key, stamp in self.recent_client_messages.items()
                    if now_mono - stamp < 120
                }

        await delete_saved_bot_messages(
            event.bot,
            user_id,
            chat_id,
            "startup_menu"
        )

        # Клиентские сообщения. В историю попадают только сообщения,
        # которые действительно переданы администратору в активном чате.
        if user_id not in ADMIN_IDS:
            fsm_context = dp.fsm.get_context(
                bot=event.bot,
                chat_id=chat_id,
                user_id=user_id
            )
            current_state = await fsm_context.get_state()

            is_order_input = current_state in [
                Order.service_type.state,
                Order.service_type.state,
                Order.name.state,
                Order.phone.state,
                Order.description.state,
                Order.client_edit_name.state,
                Order.client_edit_phone.state,
                Order.client_edit_description.state
            ]

            result = await handler(event, data)

            client_menu_texts = {
                "🛠 Услуги", "💰 Цены", "🤖 Заказать бота",
                "📋 Мои заявки", "💬 Поддержка", "❌ Отмена"
            }

            # В активном чате обычный текст клиента пересылается выбранному
            # администратору. Ввод данных заявки/редактирования не пересылаем.
            if (
                event.text
                and current_state is None
                and text_value not in client_menu_texts
                and not text_value.startswith("/")
            ):
                cursor.execute(
                    """
                    SELECT admin_id
                    FROM active_chats
                    WHERE telegram_id = ? AND status = 'active'
                    """,
                    (user_id,)
                )
                active_chat = cursor.fetchone()

                if active_chat:
                    try:
                        forwarded = await event.bot.send_message(
                            chat_id=active_chat[0],
                            text="💬 Сообщение от клиента:\n\n" + text_value
                        )
                        await save_bot_message(
                            active_chat[0],
                            forwarded.chat.id,
                            forwarded.message_id,
                            "admin_chat_ui"
                        )
                        cursor.execute(
                            "SELECT session_id FROM active_chats WHERE telegram_id=? AND admin_id=? AND status='active'",
                            (user_id, active_chat[0])
                        )
                        _session_row = cursor.fetchone()
                        if _session_row and _session_row[0]:
                            save_conversation_message(user_id, active_chat[0], "Клиент", text_value, _session_row[0])
                            track_chat_session_message(_session_row[0], chat_id, event.message_id)
                            track_chat_session_message(_session_row[0], forwarded.chat.id, forwarded.message_id)
                    except Exception as e:
                        print(f"Не удалось переслать сообщение клиента {user_id}: {e}")

            # Фото и файлы клиента пересылаются администратору только
            # при активном чате и вне заполнения/редактирования заявки.
            media_label = get_chat_media_label(event)
            if media_label and current_state is None:
                cursor.execute(
                    "SELECT admin_id FROM active_chats WHERE telegram_id = ? AND status = 'active'",
                    (user_id,)
                )
                active_chat = cursor.fetchone()
                if active_chat:
                    try:
                        await forward_chat_media(
                            event.bot, event, active_chat[0],
                            "📨 Вложение от клиента", active_chat[0],
                            active_chat[0], "admin_chat_ui"
                        )
                        save_conversation_message(user_id, active_chat[0], "Клиент", media_label)
                        cursor.execute("SELECT session_id FROM active_chats WHERE telegram_id=? AND admin_id=? AND status='active'", (user_id, active_chat[0]))
                        _media_session = cursor.fetchone()
                        if _media_session and _media_session[0]:
                            track_chat_session_message(_media_session[0], chat_id, event.message_id)
                    except Exception as e:
                        print(f"Не удалось переслать вложение клиента {user_id}: {e}")
                        try:
                            await event.bot.send_message(
                                chat_id=user_id,
                                text="❌ Не удалось передать файл администратору. Попробуйте ещё раз."
                            )
                        except Exception:
                            pass

            if is_order_input:
                try:
                    await event.bot.delete_message(
                        chat_id=chat_id,
                        message_id=event.message_id
                    )
                except Exception as e:
                    if "message to delete not found" not in str(e).lower():
                        print(f"Не удалось удалить сообщение клиента: {e}")

            return result

        # Сообщения администратора. Выбор клиента хранится в SQLite,
        # поэтому ожидание подтверждения и переключение чатов не занимают FSM.
        fsm_context = dp.fsm.get_context(
            bot=event.bot,
            chat_id=chat_id,
            user_id=user_id
        )
        current_state = await fsm_context.get_state()
        result = await handler(event, data)

        admin_menu_texts = {
            "📋 Все заявки", "🆕 Новые", "🔧 В работе",
            "✅ Выполненные", "🗑 Корзина", "📊 Статистика",
            "📥 Скачать заявки", "📥 Скачать журнал Excel",
            "🧹 Очистить корзину", "❌ Отменённые",
            "📜 Журнал действий", "❓ Помощь",
            "🚪 Выйти из админ-панели", "💬 Переписки с клиентами",
            "🔐 Войти как администратор", "❌ Отмена",
            "👑 Панель владельца", "↩️ Админ-панель"
        }

        is_admin_chat_media = bool(get_chat_media_label(event))
        is_admin_chat_text = bool(
            event.text
            and text_value not in admin_menu_texts
            and not text_value.startswith("/")
        )
        if (
            (is_admin_chat_text or is_admin_chat_media)
            and current_state is None
        ):
            cursor.execute(
                """
                SELECT s.telegram_id, c.status
                FROM admin_chat_selection s
                LEFT JOIN active_chats c
                    ON c.telegram_id = s.telegram_id
                    AND c.admin_id = s.admin_id
                WHERE s.admin_id = ?
                """,
                (user_id,)
            )
            selected_chat = cursor.fetchone()

            if selected_chat and selected_chat[1] == "active":
                try:
                    if is_admin_chat_media:
                        media_label = await forward_chat_media(
                            event.bot, event, selected_chat[0],
                            "📨 Вложение от администратора", user_id,
                            chat_id, "admin_chat_ui"
                        )
                        if media_label:
                            save_conversation_message(selected_chat[0], user_id, "Администратор", media_label)
                    else:
                        _client_sent = await event.bot.send_message(
                            chat_id=selected_chat[0],
                            text="💬 Сообщение от администратора:\n\n" + text_value
                        )
                        cursor.execute("SELECT session_id FROM active_chats WHERE telegram_id=? AND admin_id=? AND status='active'", (selected_chat[0], user_id))
                        _admin_session = cursor.fetchone()
                        if _admin_session and _admin_session[0]:
                            save_conversation_message(selected_chat[0], user_id, "Администратор", text_value, _admin_session[0])
                            track_chat_session_message(_admin_session[0], selected_chat[0], _client_sent.message_id)
                except Exception as e:
                    print(f"Не удалось отправить сообщение клиенту {selected_chat[0]}: {e}")
                    await event.bot.send_message(
                        chat_id=chat_id,
                        text="❌ Не удалось отправить сообщение клиенту."
                    )
            elif selected_chat and selected_chat[1] == "pending":
                await event.bot.send_message(
                    chat_id=chat_id,
                    text=(
                        "⏳ Клиент ещё не подтвердил начало чата. "
                        "Пока можешь пользоваться панелью. Сообщение не отправлено."
                    )
                )
            else:
                cursor.execute(
                    "SELECT COUNT(*) FROM active_chats WHERE admin_id = ? AND status = 'active'",
                    (user_id,)
                )
                if cursor.fetchone()[0]:
                    await event.bot.send_message(
                        chat_id=chat_id,
                        text="Сначала выбери клиента в разделе «💬 Переписки с клиентами». Сообщение не отправлено."
                    )

        if event.text:
            await asyncio.sleep(5)
            try:
                await event.bot.delete_message(
                    chat_id=chat_id,
                    message_id=event.message_id
                )
            except Exception as e:
                if "message to delete not found" not in str(e).lower():
                    print(f"Не удалось удалить сообщение администратора: {e}")

        return result


# Проверяем и добавляем необходимые колонки таблицы orders
cursor.execute("PRAGMA table_info(orders)")
columns = [column[1] for column in cursor.fetchall()]

required_columns = {
    "telegram_name": "TEXT",
    "telegram_username": "TEXT",
    "telegram_id": "INTEGER",
    "status": "TEXT DEFAULT 'Не отработано'",
    "archived": "INTEGER DEFAULT 0",
    "client_number": "INTEGER",
    "service_type": "TEXT"
}

for column_name, column_type in required_columns.items():
    if column_name not in columns:
        cursor.execute(
            f"ALTER TABLE orders ADD COLUMN {column_name} {column_type}"
        )

db.commit()

# Заполняем личные номера старых заявок,
# если они ещё не были присвоены
cursor.execute("""
    SELECT DISTINCT telegram_id
    FROM orders
    WHERE telegram_id IS NOT NULL
""")

clients = cursor.fetchall()

for client in clients:
    telegram_id = client[0]

    cursor.execute("""
        SELECT COALESCE(MAX(client_number), 0)
        FROM orders
        WHERE telegram_id = ?
    """, (telegram_id,))

    next_number = cursor.fetchone()[0] + 1

    cursor.execute("""
        SELECT id
        FROM orders
        WHERE telegram_id = ?
        AND client_number IS NULL
        ORDER BY id ASC
    """, (telegram_id,))

    old_orders = cursor.fetchall()

    for order in old_orders:
        cursor.execute("""
            UPDATE orders
            SET client_number = ?
            WHERE id = ?
        """, (next_number, order[0]))

        next_number += 1

db.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS chat_history (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    telegram_id INTEGER,
    role TEXT,
    message TEXT,
    date TEXT
)
""")

db.commit()

# Новая архитектура истории: старые записи сохраняем, но не показываем как
# подтверждённую переписку. В журнал попадают только сообщения активных сессий.
cursor.execute("PRAGMA table_info(chat_history)")
_chat_history_columns = [row[1] for row in cursor.fetchall()]
if "session_id" not in _chat_history_columns:
    cursor.execute("ALTER TABLE chat_history ADD COLUMN session_id INTEGER")
if "admin_id" not in _chat_history_columns:
    cursor.execute("ALTER TABLE chat_history ADD COLUMN admin_id INTEGER")
if "is_conversation" not in _chat_history_columns:
    cursor.execute("ALTER TABLE chat_history ADD COLUMN is_conversation INTEGER NOT NULL DEFAULT 0")

cursor.execute("""
CREATE TABLE IF NOT EXISTS chat_sessions (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    telegram_id INTEGER NOT NULL,
    admin_id INTEGER NOT NULL,
    started_at TEXT NOT NULL,
    ended_at TEXT,
    status TEXT NOT NULL DEFAULT 'active'
)
""")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_chat_sessions_client ON chat_sessions(telegram_id, id)")
cursor.execute("""
CREATE TABLE IF NOT EXISTS order_cancel_requests (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER NOT NULL,
    telegram_id INTEGER NOT NULL,
    reason TEXT,
    status TEXT NOT NULL DEFAULT 'pending',
    created_at TEXT NOT NULL,
    decided_at TEXT,
    decided_by INTEGER,
    decision_comment TEXT
)
""")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_cancel_requests_order ON order_cancel_requests(order_id, status)")
cursor.execute("CREATE INDEX IF NOT EXISTS idx_chat_history_session ON chat_history(session_id, id)")
cursor.execute("""
CREATE TABLE IF NOT EXISTS chat_session_messages (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    session_id INTEGER NOT NULL,
    chat_id INTEGER NOT NULL,
    message_id INTEGER NOT NULL,
    UNIQUE(session_id, chat_id, message_id)
)
""")
db.commit()


cursor.execute("""
CREATE TABLE IF NOT EXISTS active_chats (
    telegram_id INTEGER PRIMARY KEY,
    admin_id INTEGER NOT NULL,
    started_at TEXT,
    status TEXT DEFAULT 'active'
)
""")

# Старые диалоги считаются уже активными, чтобы не потерять их состояние.
cursor.execute("PRAGMA table_info(active_chats)")
active_chat_columns = [column[1] for column in cursor.fetchall()]
if "status" not in active_chat_columns:
    cursor.execute(
        "ALTER TABLE active_chats ADD COLUMN status TEXT DEFAULT 'active'"
    )
if "session_id" not in active_chat_columns:
    cursor.execute("ALTER TABLE active_chats ADD COLUMN session_id INTEGER")
# Активные чаты, существовавшие до обновления, получают новую сессию.
cursor.execute("SELECT telegram_id, admin_id, started_at FROM active_chats WHERE status='active' AND session_id IS NULL")
for _client_id, _admin_id, _started_at in cursor.fetchall():
    cursor.execute(
        "INSERT INTO chat_sessions (telegram_id, admin_id, started_at, status) VALUES (?, ?, ?, 'active')",
        (_client_id, _admin_id, _started_at or datetime.now().strftime("%d.%m.%Y %H:%M"))
    )
    cursor.execute("UPDATE active_chats SET session_id=? WHERE telegram_id=?", (cursor.lastrowid, _client_id))
db.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS support_tickets (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    telegram_id INTEGER NOT NULL,
    username TEXT,
    client_name TEXT,
    topic TEXT NOT NULL,
    message TEXT NOT NULL,
    status TEXT NOT NULL DEFAULT 'open',
    admin_id INTEGER,
    created_at TEXT NOT NULL,
    closed_at TEXT
)
""")
db.commit()

# Привязываем обращения поддержки к общей истории общения.
cursor.execute("PRAGMA table_info(support_tickets)")
_support_columns = [row[1] for row in cursor.fetchall()]
if "session_id" not in _support_columns:
    cursor.execute("ALTER TABLE support_tickets ADD COLUMN session_id INTEGER")
# Переносим старые обращения в список истории. Сохраняем исходный текст клиента;
# ответы администратора из старой версии восстановить нельзя, так как они не хранились в БД.
cursor.execute("SELECT id, telegram_id, admin_id, message, created_at, closed_at, status FROM support_tickets WHERE session_id IS NULL ORDER BY id")
for _ticket_id, _ticket_client, _ticket_admin, _ticket_message, _ticket_created, _ticket_closed, _ticket_status in cursor.fetchall():
    cursor.execute(
        "INSERT INTO chat_sessions (telegram_id, admin_id, started_at, ended_at, status) VALUES (?, ?, ?, ?, ?)",
        (_ticket_client, _ticket_admin or 0, _ticket_created or datetime.now().strftime("%d.%m.%Y %H:%M"), _ticket_closed, "closed" if _ticket_status == "closed" else "active")
    )
    _migrated_session_id = cursor.lastrowid
    cursor.execute("UPDATE support_tickets SET session_id=? WHERE id=?", (_migrated_session_id, _ticket_id))
    cursor.execute(
        "INSERT INTO chat_history (telegram_id, role, message, date, session_id, admin_id, is_conversation) VALUES (?, 'Клиент', ?, ?, ?, ?, 1)",
        (_ticket_client, _ticket_message or "[Сообщение отсутствует]", _ticket_created or "", _migrated_session_id, _ticket_admin or 0)
    )
db.commit()

# Раньше один администратор мог иметь только один чат.
# Удаляем это ограничение: теперь чатов может быть несколько.
cursor.execute("DROP INDEX IF EXISTS idx_active_chats_admin")

# Удаляем возможные старые тестовые записи, где администратор был сам себе клиентом.
cursor.execute("DELETE FROM active_chats WHERE telegram_id = admin_id")

cursor.execute("""
CREATE TABLE IF NOT EXISTS admin_chat_selection (
    admin_id INTEGER PRIMARY KEY,
    telegram_id INTEGER NOT NULL
)
""")

db.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS admin_logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    admin_id INTEGER,
    admin_name TEXT,
    action TEXT,
    order_id INTEGER,
    date TEXT
)
""")

db.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS bot_messages (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    telegram_id INTEGER,
    chat_id INTEGER,
    message_id INTEGER,
    message_type TEXT
)
""")

db.commit()

cursor.execute("""
CREATE TABLE IF NOT EXISTS admin_modes (
    telegram_id INTEGER PRIMARY KEY,
    chat_id INTEGER,
    mode TEXT
)
""")
db.commit()

# Постоянный список заблокированных клиентов. Заявки и история при блокировке сохраняются.
cursor.execute("""
CREATE TABLE IF NOT EXISTS blocked_clients (
    telegram_id INTEGER PRIMARY KEY,
    reason TEXT,
    blocked_at TEXT,
    blocked_by INTEGER
)
""")
db.commit()


# Дополнительные таблицы BotCraft. Миграция безопасна для существующей orders.db:
# CREATE TABLE IF NOT EXISTS не удаляет и не изменяет старые заявки.
cursor.executescript("""
CREATE TABLE IF NOT EXISTS service_offers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER NOT NULL,
    telegram_id INTEGER NOT NULL,
    created_by INTEGER,
    title TEXT,
    description TEXT NOT NULL,
    price REAL NOT NULL,
    currency TEXT NOT NULL DEFAULT 'RUB',
    deadline TEXT,
    payment_terms TEXT,
    payment_url TEXT,
    status TEXT NOT NULL DEFAULT 'draft',
    created_at TEXT NOT NULL,
    updated_at TEXT
);

CREATE TABLE IF NOT EXISTS payments (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    offer_id INTEGER NOT NULL,
    order_id INTEGER NOT NULL,
    telegram_id INTEGER NOT NULL,
    provider TEXT,
    provider_payment_id TEXT,
    amount REAL NOT NULL,
    currency TEXT NOT NULL DEFAULT 'RUB',
    status TEXT NOT NULL DEFAULT 'pending',
    payment_url TEXT,
    created_at TEXT NOT NULL,
    updated_at TEXT,
    confirmed_at TEXT,
    raw_status TEXT
);

CREATE TABLE IF NOT EXISTS reviews (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER NOT NULL UNIQUE,
    telegram_id INTEGER NOT NULL,
    rating INTEGER NOT NULL CHECK (rating BETWEEN 1 AND 5),
    review_text TEXT,
    public_consent INTEGER NOT NULL DEFAULT 0,
    advertising_consent INTEGER NOT NULL DEFAULT 0,
    moderation_status TEXT NOT NULL DEFAULT 'pending',
    created_at TEXT NOT NULL,
    moderated_at TEXT,
    moderated_by INTEGER
);

CREATE TABLE IF NOT EXISTS order_events (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    order_id INTEGER NOT NULL,
    actor_id INTEGER,
    actor_name TEXT,
    event_type TEXT NOT NULL,
    details TEXT,
    created_at TEXT NOT NULL
);

CREATE INDEX IF NOT EXISTS idx_service_offers_order
    ON service_offers(order_id, id);
CREATE INDEX IF NOT EXISTS idx_payments_order
    ON payments(order_id, id);
CREATE INDEX IF NOT EXISTS idx_payments_status
    ON payments(status);
CREATE INDEX IF NOT EXISTS idx_reviews_public
    ON reviews(moderation_status, public_consent);
CREATE INDEX IF NOT EXISTS idx_order_events_order
    ON order_events(order_id, id);
""")
db.commit()

# Безопасная миграция: добавляем сумму конкретного платежа (полная оплата
# или согласованный первый взнос), не затрагивая существующие заявки.
try:
    cursor.execute("PRAGMA table_info(service_offers)")
    offer_columns = {row[1] for row in cursor.fetchall()}
    if "invoice_amount" not in offer_columns:
        cursor.execute("ALTER TABLE service_offers ADD COLUMN invoice_amount REAL")
        db.commit()
except Exception as migration_error:
    print(f"Ошибка миграции service_offers: {migration_error}")

# Храним ID единственной карточки предложения клиента, чтобы редактировать её
# при принятии, вводе email и создании счёта вместо отправки новых сообщений.
try:
    cursor.execute("PRAGMA table_info(service_offers)")
    offer_columns = {row[1] for row in cursor.fetchall()}
    if "client_message_id" not in offer_columns:
        cursor.execute("ALTER TABLE service_offers ADD COLUMN client_message_id INTEGER")
        db.commit()
except Exception as migration_error:
    print(f"Ошибка миграции client_message_id: {migration_error}")


def log_admin_action(admin, action, order_id=None):
    cursor.execute(
        """
        INSERT INTO admin_logs
        (admin_id, admin_name, action, order_id, date)
        VALUES (?, ?, ?, ?, ?)
        """,
        (
            admin.id,
            admin.full_name,
            action,
            order_id,
            datetime.now().strftime("%d.%m.%Y %H:%M")
        )
    )
    db.commit()


def log_admin_action_for_client(admin, action, telegram_id):
    """Записывает действие администратора и привязывает его к заявке клиента."""
    cursor.execute(
        "SELECT id FROM orders WHERE telegram_id = ? ORDER BY id DESC LIMIT 1",
        (telegram_id,)
    )
    row = cursor.fetchone()
    log_admin_action(admin, action, row[0] if row else None)


def get_order_activity_text(order_id, limit=15):
    cursor.execute(
        """
        SELECT admin_name, admin_id, action, date
        FROM admin_logs
        WHERE order_id = ?
        ORDER BY id DESC
        LIMIT ?
        """,
        (order_id, limit)
    )
    rows = cursor.fetchall()
    if not rows:
        return "По этой заявке пока нет записей о действиях администраторов."

    lines = []
    for admin_name, admin_id, action, date in rows:
        lines.append(
            f"🕒 {date or 'Дата неизвестна'}\n"
            f"👤 {admin_name or 'Администратор'}"
            f"  ·  ID: {admin_id or 'не указан'}\n"
            f"⚙️ {action or 'Действие не указано'}"
        )
    return "\n\n━━━━━━━━━━━━━━━━━━\n\n".join(lines)

async def save_bot_message(
    telegram_id,
    chat_id,
    message_id,
    message_type
):
    # Не допускаем дубли одной и той же записи: иначе при очистке
    # один message_id удаляется несколько раз и остаются лишние ошибки.
    cursor.execute(
        """
        DELETE FROM bot_messages
        WHERE telegram_id = ? AND chat_id = ?
          AND message_id = ? AND message_type = ?
        """,
        (telegram_id, chat_id, message_id, message_type)
    )
    cursor.execute(
        """
        INSERT INTO bot_messages
        (telegram_id, chat_id, message_id, message_type)
        VALUES (?, ?, ?, ?)
        """,
        (telegram_id, chat_id, message_id, message_type)
    )
    db.commit()

async def safe_edit_client_message(callback, text, **kwargs):
    """Редактирует единый фото-экран клиента; при удалении восстанавливает его."""
    try:
        kwargs.setdefault("parse_mode", ParseMode.HTML)
        if callback.message.photo:
            return await callback.message.edit_caption(caption=text, **kwargs)
        return await callback.message.edit_text(text, **kwargs)
    except TelegramBadRequest as e:
        error_text = str(e).lower()
        if "message is not modified" in error_text:
            return callback.message
        if "message to edit not found" in error_text or "message can't be edited" in error_text:
            photo = await get_welcome_file_id() or FSInputFile("welcome.png")
            sent_message = await callback.bot.send_photo(
                chat_id=callback.message.chat.id, photo=photo,
                caption=text, **kwargs
            )
            if sent_message.photo and not await get_welcome_file_id():
                cursor.execute("INSERT OR REPLACE INTO bot_media (media_key, file_id) VALUES (?, ?)",
                               ("welcome", sent_message.photo[-1].file_id))
                db.commit()
            await save_bot_message(callback.from_user.id, callback.message.chat.id,
                                   sent_message.message_id, "client_screen")
            return sent_message
        raise


async def delete_saved_bot_messages(
    bot,
    telegram_id,
    chat_id,
    message_type,
    exclude_message_id=None
):
    if exclude_message_id is None:
        cursor.execute(
            """
            SELECT id, message_id
            FROM bot_messages
            WHERE telegram_id = ?
            AND chat_id = ?
            AND message_type = ?
            """,
            (telegram_id, chat_id, message_type)
        )
    else:
        cursor.execute(
            """
            SELECT id, message_id
            FROM bot_messages
            WHERE telegram_id = ?
            AND chat_id = ?
            AND message_type = ?
            AND message_id != ?
            """,
            (telegram_id, chat_id, message_type, exclude_message_id)
        )

    messages = cursor.fetchall()

    for record_id, message_id in messages:
        try:
            await bot.delete_message(
                chat_id=chat_id,
                message_id=message_id
            )

        except Exception as e:
            if "message to delete not found" not in str(e).lower():
                print(
                    f"Не удалось удалить сообщение "
                    f"{message_id}: {e}"
                )
                continue

        cursor.execute(
            "DELETE FROM bot_messages WHERE id = ?",
            (record_id,)
        )
        db.commit()


async def clear_panel_section_messages(bot, telegram_id, chat_id):
    """Удаляет все временные экраны разделов, не трогая главное фото-меню."""
    section_types = (
        "admin_orders", "admin_stats", "admin_history", "admin_logs",
        "admin_downloads", "admin_help", "admin_trash_confirm",
        "admin_chat_ui", "admin_order_activity", "admin_order_description",
        "owner_clients", "owner_blocks", "owner_admins", "owner_offers",
        "owner_payments", "owner_logs", "owner_stats", "owner_history",
        "role_prompt", "startup_fsm"
    )
    for message_type in section_types:
        await delete_saved_bot_messages(bot, telegram_id, chat_id, message_type)


async def clear_all_panel_messages(bot, telegram_id, chat_id):
    """Полностью очищает старое содержимое режима перед сменой панели."""
    await clear_panel_section_messages(bot, telegram_id, chat_id)
    for message_type in ("admin_mode", "owner_mode", "client_screen", "welcome_photo"):
        await delete_saved_bot_messages(bot, telegram_id, chat_id, message_type)


async def cleanup_saved_messages(bot):

    cursor.execute(
        """
        SELECT id, telegram_id, chat_id, message_id, message_type
        FROM bot_messages
        ORDER BY id DESC
        """
    )

    messages = cursor.fetchall()

    deleted = 0
    removed = 0
    preserved = 0
    preserved_keys = set()

    for record_id, telegram_id, chat_id, message_id, message_type in messages:

        # Сохраняем последний экран/меню каждого типа. Это оставляет
        # активную панель на месте после перезапуска и не накапливает дубли.
        persistent_types = {
            "start",
            "welcome_photo",
            "client_screen",
            "client_offer",
            "permanent_menu",
            "client_thanks",
            "admin_mode",
            "owner_mode"
        }
        if message_type in persistent_types:
            preserve_key = (telegram_id, chat_id, message_type)
            if preserve_key not in preserved_keys:
                preserved_keys.add(preserve_key)
                preserved += 1
                continue

        try:
            await bot.delete_message(
                chat_id=chat_id,
                message_id=message_id
            )

            deleted += 1

        except Exception as e:
            if "message to delete not found" in str(e).lower():
                removed += 1
            else:
                print(
                    f"Не удалось удалить сообщение "
                    f"{message_id}: {e}"
                )
                continue

        cursor.execute(
            "DELETE FROM bot_messages WHERE id = ?",
            (record_id,)
        )
        db.commit()


async def get_welcome_file_id():
    cursor.execute(
        """
        SELECT file_id
        FROM bot_media
        WHERE media_key = ?
        """,
        ("welcome",)
    )

    result = cursor.fetchone()

    if result:
        return result[0]

    return None

async def send_welcome_photo(bot, chat_id, caption, reply_markup, disable_notification=False):
    """Отправляет единый стартовый экран: фото, подпись и inline-кнопки."""
    file_id = await get_welcome_file_id()
    photo = file_id if file_id else FSInputFile("welcome.png")
    sent_message = await bot.send_photo(
        chat_id=chat_id, photo=photo, caption=caption,
        reply_markup=reply_markup, parse_mode=ParseMode.HTML,
        disable_notification=disable_notification
    )
    if not file_id:
        file_id = sent_message.photo[-1].file_id
        cursor.execute("INSERT OR REPLACE INTO bot_media (media_key, file_id) VALUES (?, ?)",
                       ("welcome", file_id))
        db.commit()
    return sent_message



class SQLiteFSMStorage(BaseStorage):

    def __init__(self):
        cursor.execute("""
            CREATE TABLE IF NOT EXISTS fsm_storage (
                storage_key TEXT PRIMARY KEY,
                state TEXT,
                data TEXT NOT NULL DEFAULT '{}'
            )
        """)
        db.commit()

    def make_key(self, key: StorageKey):
        return json.dumps(
            [
                key.bot_id,
                key.chat_id,
                key.user_id,
                key.thread_id,
                key.business_connection_id,
                key.destiny
            ],
            ensure_ascii=False
        )

    async def set_state(self, key: StorageKey, state=None):

        storage_key = self.make_key(key)

        if state is not None and not isinstance(state, str):
            state = state.state

        db.execute(
            """
            INSERT OR IGNORE INTO fsm_storage
            (storage_key, state, data)
            VALUES (?, NULL, '{}')
            """,
            (storage_key,)
        )

        db.execute(
            """
            UPDATE fsm_storage
            SET state = ?
            WHERE storage_key = ?
            """,
            (state, storage_key)
        )

        db.commit()

    async def get_state(self, key: StorageKey):

        storage_key = self.make_key(key)

        result = db.execute(
            """
            SELECT state FROM fsm_storage
            WHERE storage_key = ?
            """,
            (storage_key,)
        ).fetchone()

        return result[0] if result else None

    async def set_data(self, key: StorageKey, data):

        storage_key = self.make_key(key)
        data_json = json.dumps(
            dict(data),
            ensure_ascii=False
        )

        db.execute(
            """
            INSERT OR IGNORE INTO fsm_storage
            (storage_key, state, data)
            VALUES (?, NULL, '{}')
            """,
            (storage_key,)
        )

        db.execute(
            """
            UPDATE fsm_storage
            SET data = ?
            WHERE storage_key = ?
            """,
            (data_json, storage_key)
        )

        db.commit()

    async def get_data(self, key: StorageKey):

        storage_key = self.make_key(key)

        result = db.execute(
            """
            SELECT data FROM fsm_storage
            WHERE storage_key = ?
            """,
            (storage_key,)
        ).fetchone()

        if not result:
            return {}

        return json.loads(result[0])

    async def close(self):
        pass


dp = Dispatcher(storage=SQLiteFSMStorage())

cancel_keyboard = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="❌ Отмена")]
    ],
    resize_keyboard=True
)

@dp.message(Command("clear_history"))
async def clear_history(message: Message):
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Эта команда доступна только владельцу бота.")
        return
    await message.answer(
        "🔒 История переписок хранится постоянно.\n\n"
        "Удаление истории через команду отключено, чтобы случайно не потерять обращения клиентов."
    )


@dp.message(F.text == "❌ Отмена")
async def cancel_fsm(message: Message, state: FSMContext):

    user_id = message.from_user.id

    if user_id not in menu_locks:
        menu_locks[user_id] = asyncio.Lock()

    async with menu_locks[user_id]:

        current_state = await state.get_state()

        try:
            await message.delete()
        except Exception:
            pass

        if current_state is None:
            return

        data = await state.get_data()

        # Отдельная обработка администратора
        if user_id in ADMIN_IDS:

            last_message_id = data.get("last_bot_message_id")

            if last_message_id:
                try:
                    await message.bot.delete_message(
                        chat_id=message.chat.id,
                        message_id=last_message_id
                    )
                except Exception:
                    pass

            await state.clear()

            if current_state in [
                Order.service_type.state,
                Order.name.state,
                Order.phone.state,
                Order.description.state
            ]:
                await show_client_screen(
                    message.bot, user_id, message.chat.id,
                    CLIENT_HOME_TEXT, client_main_inline()
                )

            else:
                cancel_message = await message.answer(
                    "❌ Действие отменено."
                )

                await asyncio.sleep(3)

                try:
                    await cancel_message.delete()
                except Exception:
                    pass

                await refresh_admin_panel(
                    message.bot,
                    message.chat.id,
                    user_id
                )

            return

        # Не открываем повторное подтверждение
        if data.get("cancel_confirm_message_id"):
            return

        # Запоминаем текущий этап
        await state.update_data(
            cancel_previous_state=current_state
        )

        # Удаляем старый вопрос
        last_message_id = data.get("last_bot_message_id")

        if last_message_id:
            try:
                await message.bot.delete_message(
                    chat_id=message.chat.id,
                    message_id=last_message_id
                )
            except Exception:
                pass

        await state.update_data(
            last_bot_message_id=None
        )

        confirm_keyboard = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text="✅ Да, отменить",
                        callback_data="cancel_fsm_yes"
                    ),
                    InlineKeyboardButton(
                        text="↩️ Нет, продолжить",
                        callback_data="cancel_fsm_no"
                    )
                ]
            ]
        )

        sent_message = await message.answer(
            "⚠️ Вы действительно хотите прекратить оформление заявки?",
            reply_markup=confirm_keyboard
        )

        await state.update_data(
            cancel_confirm_message_id=sent_message.message_id
        )



@dp.callback_query(F.data == "cancel_fsm_no")
async def continue_fsm(callback: CallbackQuery, state: FSMContext):

    # Сразу отвечаем на нажатие кнопки
    try:
        await callback.answer()
    except Exception:
        pass

    data = await state.get_data()

    confirm_message_id = data.get("cancel_confirm_message_id")
    previous_state = data.get("cancel_previous_state")

    if not callback.message:
        return

    chat_id = callback.message.chat.id

    if not confirm_message_id or not previous_state:
        await callback.bot.send_message(
            chat_id=chat_id,
            text="Не удалось восстановить оформление. Попробуйте начать заново."
        )
        return

    # Удаляем окно подтверждения
    try:
        await callback.bot.delete_message(
            chat_id=chat_id,
            message_id=confirm_message_id
        )
    except Exception:
        pass

    prompts = {
        Order.name.state: "Хорошо, продолжаем!\n\n👤 Как вас зовут?",
        Order.phone.state: "Хорошо, продолжаем!\n\n📞 Укажите ваш номер телефона:",
        Order.description.state: "Хорошо, продолжаем!\n\n📝 Опишите, какая услуга вам нужна:"
    }

    prompt = prompts.get(previous_state)

    if not prompt:
        await callback.bot.send_message(
            chat_id=chat_id,
            text="Не удалось определить этап оформления. Попробуйте начать заново."
        )
        return

    sent_message = await callback.bot.send_message(
        chat_id=chat_id,
        text=prompt,
        reply_markup=cancel_keyboard
    )

    await state.update_data(
        last_bot_message_id=sent_message.message_id,
        cancel_confirm_message_id=None,
        cancel_previous_state=None
    )

@dp.callback_query(F.data == "cancel_fsm_yes")
async def confirm_cancel_fsm(callback: CallbackQuery, state: FSMContext):
    user_id = callback.from_user.id
    chat_id = callback.message.chat.id
    data = await state.get_data()
    confirm_message_id = data.get("cancel_confirm_message_id")
    prompt_message_id = data.get("last_bot_message_id")

    # Убираем вопрос и текущий шаг оформления, но не трогаем приветственное фото.
    for message_id in (prompt_message_id, confirm_message_id):
        if message_id and message_id != callback.message.message_id:
            try:
                await callback.bot.delete_message(chat_id=chat_id, message_id=message_id)
            except Exception:
                pass

    await state.clear()
    # Возвращаем именно рабочий экран с HTML-разметкой и inline-кнопками.
    home_markup = client_main_inline()
    if user_id in ADMIN_IDS:
        home_markup.inline_keyboard.append([
            InlineKeyboardButton(text="🔐 Админ-панель", callback_data="client_nav:admin")
        ])
        if is_owner(user_id):
            home_markup.inline_keyboard.append([
                InlineKeyboardButton(text="👑 Панель владельца", callback_data="client_nav:owner")
            ])
    try:
        await callback.message.edit_text(
            CLIENT_HOME_TEXT, reply_markup=home_markup,
            parse_mode=ParseMode.HTML, disable_web_page_preview=True
        )
        cursor.execute(
            "UPDATE bot_messages SET message_type = 'client_screen' "
            "WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
            (user_id, chat_id, callback.message.message_id)
        )
        db.commit()
        await save_bot_message(user_id, chat_id, callback.message.message_id, "client_screen")
    except Exception:
        await show_client_screen(callback.bot, user_id, chat_id, CLIENT_HOME_TEXT, home_markup)
    await callback.answer("Оформление заявки отменено!")

class Order(StatesGroup):
    service_type = State()
    name = State()
    phone = State()
    description = State()
    reply = State()

    # Редактирование заявки администратором
    edit_phone = State()
    edit_name = State()
    edit_description = State()

    # Редактирование заявки клиентом
    client_edit_name = State()
    client_edit_phone = State()
    client_edit_description = State()
    cancel_request_reason = State()


class Review(StatesGroup):
    text = State()
    consent = State()


class OfferCreation(StatesGroup):
    order_id = State()
    title = State()
    description = State()
    price = State()
    deadline = State()
    payment_terms = State()
    invoice_amount = State()
    payment_url = State()


class LavaPayment(StatesGroup):
    email = State()


class Support(StatesGroup):
    message = State()
    admin_reply = State()


class OwnerAdminManagement(StatesGroup):
    add_admin_id = State()


class SearchClient(StatesGroup):
    query = State()


# Все основные функции доступны только через inline-панели.
# Reply-клавиатуры с функциональными кнопками отключены.
keyboard = ReplyKeyboardRemove()
admin_client_keyboard = ReplyKeyboardRemove()
demo_bot_keyboard = InlineKeyboardMarkup(inline_keyboard=[
    [InlineKeyboardButton(text="🎬 Посмотреть демо-бота", url="https://t.me/BotCraft_DemoBot")]
])
owner_admin_keyboard = ReplyKeyboardRemove()
admin_keyboard = ReplyKeyboardRemove()


def get_admin_reply_keyboard(user_id):
    """Функциональная нижняя клавиатура отключена; навигация — через inline-панели."""
    return ReplyKeyboardRemove()


class PanelMessageRef:
    def __init__(self, message_id, chat_id):
        self.message_id = message_id
        self.chat = type("ChatRef", (), {"id": chat_id})()


async def refresh_admin_panel(bot, chat_id, user_id, notice=None):
    """Единый фото-экран админ-панели."""
    await clear_panel_section_messages(bot, user_id, chat_id)
    panel_text = "🛠 <b>АДМИН-ПАНЕЛЬ</b>\n\nВыберите нужный раздел."
    if notice:
        panel_text += "\n\n" + html.escape(str(notice))
    rows = [
        [InlineKeyboardButton(text="📋 Все заявки", callback_data="admin_nav:orders"), InlineKeyboardButton(text="🆕 Новые", callback_data="admin_nav:new")],
        [InlineKeyboardButton(text="🔧 В работе", callback_data="admin_nav:working"), InlineKeyboardButton(text="✅ Выполненные", callback_data="admin_nav:done")],
        [InlineKeyboardButton(text="💬 Переписки", callback_data="admin_nav:chats"), InlineKeyboardButton(text="📊 Статистика", callback_data="admin_nav:stats")],
        [InlineKeyboardButton(text="📄 Предложения", callback_data="admin_nav:offers"), InlineKeyboardButton(text="🗑 Корзина", callback_data="admin_nav:trash")],
        [InlineKeyboardButton(text="💳 Оплаты клиентов", callback_data="admin_nav:payments")],
        [InlineKeyboardButton(text="📥 Заявки Excel", callback_data="admin_nav:export_orders"), InlineKeyboardButton(text="📥 Журнал Excel", callback_data="admin_nav:export_logs")],
        [InlineKeyboardButton(text="👤 Клиентское меню", callback_data="panel_to_client")]
    ]
    if is_owner(user_id):
        rows.insert(0, [InlineKeyboardButton(text="👑 Панель владельца", callback_data="admin_to_owner")])
    markup=InlineKeyboardMarkup(inline_keyboard=rows)
    cursor.execute("SELECT id,message_id FROM bot_messages WHERE telegram_id=? AND chat_id=? AND message_type IN ('admin_mode','owner_mode') ORDER BY id DESC",(user_id,chat_id))
    records=cursor.fetchall()
    existing=records[0] if records else None
    for _,mid in records[1:]:
        try: await bot.delete_message(chat_id=chat_id,message_id=mid)
        except Exception: pass
        cursor.execute("DELETE FROM bot_messages WHERE telegram_id=? AND chat_id=? AND message_id=?",(user_id,chat_id,mid))
    if existing:
        _,mid=existing
        try:
            await bot.edit_message_caption(chat_id=chat_id,message_id=mid,caption=panel_text,parse_mode=ParseMode.HTML,reply_markup=markup)
            cursor.execute("UPDATE bot_messages SET message_type='admin_mode' WHERE telegram_id=? AND chat_id=? AND message_id=?",(user_id,chat_id,mid)); db.commit()
            admin_panel_message_ids[user_id]=mid
            try:
                key_msg=await bot.send_message(chat_id=chat_id,text="Панель администратора",reply_markup=get_admin_reply_keyboard(user_id),disable_notification=True)
                await key_msg.delete()
            except Exception: pass
            return PanelMessageRef(mid,chat_id)
        except TelegramBadRequest as exc:
            if 'message is not modified' in str(exc).lower():
                admin_panel_message_ids[user_id]=mid
                return PanelMessageRef(mid,chat_id)
            print(f'Не удалось обновить админ-панель: {exc}')
        except Exception as exc: print(f'Ошибка админ-панели: {exc}')
        try: await bot.delete_message(chat_id=chat_id,message_id=mid)
        except Exception: pass
        cursor.execute("DELETE FROM bot_messages WHERE telegram_id=? AND chat_id=? AND message_id=?",(user_id,chat_id,mid)); db.commit()
    sent=await send_welcome_photo(bot,chat_id,panel_text,markup,disable_notification=True)
    admin_panel_message_ids[user_id]=sent.message_id
    await save_bot_message(user_id,chat_id,sent.message_id,'admin_mode')
    try:
        key_msg=await bot.send_message(chat_id=chat_id,text='Панель администратора',reply_markup=get_admin_reply_keyboard(user_id),disable_notification=True)
        await key_msg.delete()
    except Exception: pass
    return PanelMessageRef(sent.message_id,chat_id)

dp.message.outer_middleware(SaveIncomingMessages())
dp.callback_query.outer_middleware(SaveIncomingMessages())


@dp.message(F.pinned_message)
async def delete_pin_notification(message: Message):

    try:
        await message.delete()

    except Exception as e:
        print(f"Не удалось удалить сообщение о закреплении: {e}")






def client_main_inline():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="🛠 Услуги", callback_data="client_nav:services"),
         InlineKeyboardButton(text="💰 Цены", callback_data="client_nav:prices")],
        [InlineKeyboardButton(text="🤖 Заказать бота", callback_data="client_nav:order")],
        [InlineKeyboardButton(text="📋 Мои заявки", callback_data="client_nav:orders"),
         InlineKeyboardButton(text="⭐ Отзывы", callback_data="client_nav:reviews")],
        [InlineKeyboardButton(text="💬 Поддержка", callback_data="client_nav:support")],
        [InlineKeyboardButton(text="🎬 Посмотреть демо-бота", url="https://t.me/BotCraft_DemoBot")]
    ])


def client_menu_markup_for_user(user_id, markup=None):
    """Добавляет доступные пользователю панели к клиентской навигационной клавиатуре."""
    active_markup = markup or client_main_inline()
    if user_id not in ADMIN_IDS or active_markup is None:
        return active_markup

    rows = [list(row) for row in active_markup.inline_keyboard]
    existing_callbacks = {
        button.callback_data
        for row in rows
        for button in row
        if getattr(button, "callback_data", None)
    }

    if "client_nav:admin" not in existing_callbacks:
        rows.append([InlineKeyboardButton(
            text="🔐 Админ-панель", callback_data="client_nav:admin"
        )])

    if is_owner(user_id) and "client_nav:owner" not in existing_callbacks:
        rows.append([InlineKeyboardButton(
            text="👑 Панель владельца", callback_data="client_nav:owner"
        )])

    return InlineKeyboardMarkup(inline_keyboard=rows)


async def show_client_screen(bot, user_id, chat_id, text_value, reply_markup=None):
    """Один постоянный экран клиента на базе фото-сообщения с подписью."""
    await delete_saved_bot_messages(bot, user_id, chat_id, "client_thanks")
    active_markup = reply_markup or client_main_inline()

    # Все экраны, на которых показана клиентская навигация, получают и
    # доступные этому пользователю панели. Это не зависит от текста экрана:
    # после услуг, цен, отзывов и других разделов права не теряются.
    has_client_navigation = any(
        getattr(button, "callback_data", None) in {
            "client_nav:services", "client_nav:prices", "client_nav:order",
            "client_nav:orders", "client_nav:reviews", "client_nav:support"
        }
        for row_buttons in active_markup.inline_keyboard
        for button in row_buttons
    ) if active_markup is not None else False

    if text_value == CLIENT_HOME_TEXT or has_client_navigation:
        active_markup = client_menu_markup_for_user(user_id, active_markup)

    cursor.execute(
        "SELECT id, message_id FROM bot_messages WHERE telegram_id = ? AND chat_id = ? "
        "AND message_type IN ('client_screen', 'welcome_photo') "
        "ORDER BY CASE message_type WHEN 'client_screen' THEN 0 ELSE 1 END, id DESC LIMIT 1",
        (user_id, chat_id)
    )
    row = cursor.fetchone()
    if row:
        record_id, message_id = row
        try:
            await bot.edit_message_caption(
                chat_id=chat_id, message_id=message_id, caption=text_value,
                reply_markup=active_markup, parse_mode=ParseMode.HTML
            )
            cursor.execute(
                "UPDATE bot_messages SET message_type = 'client_screen' WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
                (user_id, chat_id, message_id)
            )
            db.commit()
            await delete_saved_bot_messages(bot, user_id, chat_id, "client_screen", exclude_message_id=message_id)
            await delete_saved_bot_messages(bot, user_id, chat_id, "welcome_photo", exclude_message_id=message_id)
            return message_id
        except TelegramBadRequest as exc:
            if "message is not modified" in str(exc).lower():
                cursor.execute(
                    "UPDATE bot_messages SET message_type = 'client_screen' WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
                    (user_id, chat_id, message_id)
                )
                db.commit()
                return message_id
            print(f"Не удалось обновить фото-экран клиента {user_id}: {exc}")
        except Exception as exc:
            print(f"Ошибка обновления фото-экрана клиента {user_id}: {exc}")

    sent = await send_welcome_photo(
        bot=bot, chat_id=chat_id, caption=text_value,
        reply_markup=active_markup, disable_notification=True
    )
    await delete_saved_bot_messages(bot, user_id, chat_id, "client_screen", exclude_message_id=sent.message_id)
    await delete_saved_bot_messages(bot, user_id, chat_id, "welcome_photo", exclude_message_id=sent.message_id)
    await save_bot_message(user_id, chat_id, sent.message_id, "client_screen")
    return sent.message_id


CLIENT_HOME_TEXT = "🤖 BotCraft — разработка Telegram-ботов\n\nРады помочь вам! Выберите нужный раздел ниже 👇"


@dp.callback_query(F.data.startswith("client_nav:"))
async def client_navigation_callback(callback: CallbackQuery, state: FSMContext):
    action = callback.data.split(":", 1)[1]
    await state.clear()
    if action in {"admin", "owner"}:
        user_id = callback.from_user.id
        if user_id not in ADMIN_IDS:
            await callback.answer("Нет доступа к админ-панели.", show_alert=True)
            return
        if action == "owner" and not is_owner(user_id):
            await callback.answer("Панель владельца доступна только владельцу.", show_alert=True)
            return
        await clear_panel_section_messages(callback.bot, user_id, callback.message.chat.id)
        await delete_saved_bot_messages(callback.bot, user_id, callback.message.chat.id, "client_screen")
        cursor.execute(
            "INSERT OR REPLACE INTO admin_modes (telegram_id, chat_id, mode) VALUES (?, ?, ?)",
            (user_id, callback.message.chat.id, "admin")
        )
        db.commit()
        if action == "owner":
            owner_target = callback.message.model_copy(update={"from_user": callback.from_user})
            await show_owner_panel(owner_target)
            await callback.answer("Панель владельца открыта")
        else:
            await refresh_admin_panel(callback.bot, callback.message.chat.id, user_id)
            await callback.answer("Админ-панель открыта")
        return
    if action == "services":
        text_value = (
            "🛠 <b>ЧЕМ МЫ МОЖЕМ ПОМОЧЬ</b>\n\n"
            "<b>📩 Боты для приёма заявок</b>\n"
            "Собирают обращения и контакты клиентов, отправляют заявки вам и помогают не терять запросы.\n\n"
            "<b>🛍 Боты для продаж</b>\n"
            "Показывают каталог, принимают заказы и уведомляют о новых покупках.\n\n"
            "<b>📅 Боты для записи</b>\n"
            "Помогают выбрать услугу и время, оформляют запись и напоминают о визите.\n\n"
            "<b>⚙️ Доработка и индивидуальные решения</b>\n"
            "Добавим нужные функции или создадим бота под ваш рабочий процесс.\n\n"
            "Не уверены, какой вариант подойдёт? Опишите задачу — поможем определиться."
        )
    elif action == "prices":
        text_value = (
            "💰 <b>СТОИМОСТЬ РАЗРАБОТКИ</b>\n\n"
            "<b>📩 Простой бот — от 3 000 ₽</b>\n"
            "Меню, приём заявок и отправка обращений администратору.\n\n"
            "<b>⚙️ Бот с базой данных и админ-панелью — от 5 000 ₽</b>\n"
            "Хранение заявок, управление обращениями и удобная работа администратора.\n\n"
            "<b>🛠 Доработка существующего бота — от 500 ₽</b>\n"
            "Цена зависит от сложности и объёма изменений.\n\n"
            "<b>🤖 Индивидуальная разработка</b>\n"
            "Рассчитывается после обсуждения задачи.\n\n"
            "Итоговую стоимость и сроки согласуем с вами до начала работы."
        )
    elif action == "support":
        await show_client_screen(
            callback.bot, callback.from_user.id, callback.message.chat.id,
            "🆘 <b>ЦЕНТР ПОДДЕРЖКИ BOTCRAFT</b>\n\n"
            "Выберите тему обращения. Администратор ответит вам здесь, в Telegram.",
            support_topic_keyboard()
        )
        await callback.answer()
        return
    elif action == "order":
        await state.clear()
        await state.set_state(Order.service_type)
        prompt_id = await start_order_flow(
            callback.bot, callback.from_user.id, callback.message.chat.id,
            callback.message.message_id
        )
        await state.update_data(last_bot_message_id=prompt_id)
        await callback.answer()
        return
    elif action == "orders":
        orders_keyboard = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="📋 Текущие заявки", callback_data="my_orders_current")],
            [InlineKeyboardButton(text="📚 История заявок", callback_data="my_orders_history")],
            [InlineKeyboardButton(text="⬅️ Назад в меню", callback_data="my_orders_back")]
        ])
        await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id,
            "📋 <b>МОИ ЗАЯВКИ</b>\n\nВыберите, какие заявки хотите посмотреть.", orders_keyboard)
        await callback.answer()
        return
    elif action == "reviews":
        cursor.execute("SELECT COUNT(*), AVG(rating) FROM reviews WHERE moderation_status = 'approved' AND public_consent = 1")
        count, average = cursor.fetchone()
        cursor.execute("SELECT rating, review_text FROM reviews WHERE moderation_status = 'approved' AND public_consent = 1 ORDER BY id DESC LIMIT 10")
        rows = cursor.fetchall()
        review_lines = ["⭐ <b>ОТЗЫВЫ КЛИЕНТОВ</b>", ""]
        if count:
            review_lines.extend([f"Средняя оценка: {average:.1f}/5 · Отзывов: {count}", ""])
            for rating, review_text in rows:
                review_lines.append("⭐" * int(rating))
                if review_text:
                    review_lines.append(html.escape(review_text[:700]))
                review_lines.append("")
        else:
            review_lines.append("Пока нет опубликованных отзывов.")
        await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id,
            "\n".join(review_lines), client_main_inline())
        await callback.answer()
        return
    else:
        text_value = CLIENT_HOME_TEXT
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id,
        text_value, client_main_inline())
    await callback.answer()


@dp.callback_query(F.data == "client_chat_history")
async def client_chat_history_list(callback: CallbackQuery):
    if not callback.from_user:
        await callback.answer("Не удалось определить клиента.", show_alert=True)
        return
    client_id = callback.from_user.id
    cursor.execute(
        "SELECT id, started_at, ended_at, status FROM chat_sessions WHERE telegram_id=? ORDER BY id DESC LIMIT 30",
        (client_id,)
    )
    sessions = cursor.fetchall()
    buttons = []
    for session_id, started_at, ended_at, status in sessions:
        label = f"💬 {started_at or 'Дата неизвестна'}"
        if status == "closed":
            label += " · завершён"
        buttons.append([InlineKeyboardButton(text=label[:60], callback_data=f"client_chat_session_{session_id}")])
    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="client_chat_history_back")])
    text_value = "📜 <b>ИСТОРИЯ ОБЩЕНИЯ</b>\n\nВыберите разговор для просмотра." if sessions else "📜 <b>ИСТОРИЯ ОБЩЕНИЯ</b>\n\nПока у вас нет сохранённых разговоров с администраторами."
    await safe_edit_client_message(callback, text_value, reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons))
    await callback.answer()


@dp.callback_query(F.data.regexp(r"^client_chat_session_\d+$"))
async def client_chat_session_view(callback: CallbackQuery):
    if not callback.from_user:
        await callback.answer("Не удалось определить клиента.", show_alert=True)
        return
    try:
        session_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный разговор.", show_alert=True)
        return
    cursor.execute("SELECT id, started_at, ended_at FROM chat_sessions WHERE id=? AND telegram_id=?", (session_id, callback.from_user.id))
    session = cursor.fetchone()
    if not session:
        await callback.answer("Этот разговор вам недоступен.", show_alert=True)
        return
    history = get_chat_history_text(callback.from_user.id, 40, session_id)
    if not history:
        history = "📜 В этом разговоре пока нет сохранённых сообщений."
    keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="⬅️ К списку разговоров", callback_data="client_chat_history")],
        [InlineKeyboardButton(text="⬅️ Назад в меню", callback_data="client_chat_history_back")]
    ])
    await safe_edit_client_message(callback, history[:3900], reply_markup=keyboard)
    await callback.answer()


@dp.callback_query(F.data == "client_chat_history_back")
async def client_chat_history_back(callback: CallbackQuery):
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id, CLIENT_HOME_TEXT, client_main_inline())
    await callback.answer()


def support_topic_keyboard():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📋 Вопрос по моей заявке", callback_data="support_topic:Заявка")],
        [InlineKeyboardButton(text="💳 Проблема с оплатой", callback_data="support_topic:Оплата")],
        [InlineKeyboardButton(text="🤖 Проблема с готовым ботом", callback_data="support_topic:Готовый бот")],
        [InlineKeyboardButton(text="💬 Другой вопрос", callback_data="support_topic:Другое")],
        [InlineKeyboardButton(text="📜 История общения", callback_data="client_chat_history")],
        [InlineKeyboardButton(text="⬅️ Назад в меню", callback_data="support_back")]
    ])


@dp.callback_query(F.data == "support_back")
async def support_back_to_menu(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id,
                             CLIENT_HOME_TEXT, client_main_inline())
    await callback.answer()


@dp.callback_query(F.data.startswith("support_topic:"))
async def support_choose_topic(callback: CallbackQuery, state: FSMContext):
    topic = callback.data.split(":", 1)[1]
    if topic not in {"Заявка", "Оплата", "Готовый бот", "Другое"}:
        await callback.answer("Неизвестная тема обращения.", show_alert=True)
        return
    cursor.execute("SELECT id FROM support_tickets WHERE telegram_id = ? AND status = 'open' ORDER BY id DESC LIMIT 1",
                   (callback.from_user.id,))
    existing = cursor.fetchone()
    if existing:
        await callback.answer(f"У вас уже открыто обращение №{existing[0]}. Дождитесь ответа.", show_alert=True)
        return
    await state.set_state(Support.message)
    await state.update_data(support_topic=topic)
    await show_client_screen(
        callback.bot, callback.from_user.id, callback.message.chat.id,
        f"🆘 <b>Новое обращение · {html.escape(topic)}</b>\n\n"
        "Опишите проблему одним сообщением. Можно приложить фото или файл.",
        InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="❌ Отменить", callback_data="support_cancel")],
            [InlineKeyboardButton(text="⬅️ К выбору темы", callback_data="support_topics_back")]
        ])
    )
    await callback.answer()


@dp.callback_query(F.data == "support_topics_back")
async def support_topics_back(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id,
                             "🆘 <b>ЦЕНТР ПОДДЕРЖКИ BOTCRAFT</b>\n\nВыберите тему обращения.",
                             support_topic_keyboard())
    await callback.answer()


@dp.callback_query(F.data == "support_cancel")
async def support_cancel(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id,
                             CLIENT_HOME_TEXT, client_main_inline())
    await callback.answer("Обращение не отправлено.")


@dp.message(Support.message)
async def support_submit(message: Message, state: FSMContext):
    if not message.from_user:
        return
    if (message.text or "").strip() == "/cancel":
        await state.clear()
        try:
            await message.delete()
        except Exception:
            pass
        await show_client_screen(message.bot, message.from_user.id, message.chat.id,
                                 CLIENT_HOME_TEXT, client_main_inline())
        return
    content = (message.text or message.caption or "").strip()
    has_attachment = any(getattr(message, key, None) for key in ("photo", "document", "video", "voice"))
    if not content and not has_attachment:
        await message.answer("Отправьте текст или файл с описанием проблемы.")
        return
    data = await state.get_data()
    topic = data.get("support_topic", "Другое")
    cursor.execute(
        "INSERT INTO support_tickets (telegram_id, username, client_name, topic, message, status, created_at) "
        "VALUES (?, ?, ?, ?, ?, 'open', ?)",
        (message.from_user.id, message.from_user.username or "", message.from_user.full_name or "Клиент",
         topic, content or "[Вложение]", datetime.now().strftime("%d.%m.%Y %H:%M"))
    )
    ticket_id = cursor.lastrowid
    _support_started = datetime.now().strftime("%d.%m.%Y %H:%M")
    cursor.execute(
        "INSERT INTO chat_sessions (telegram_id, admin_id, started_at, status) VALUES (?, ?, ?, 'active')",
        (message.from_user.id, 0, _support_started)
    )
    _support_session_id = cursor.lastrowid
    cursor.execute("UPDATE support_tickets SET session_id=? WHERE id=?", (_support_session_id, ticket_id))
    save_conversation_message(message.from_user.id, 0, "Клиент", content or "[Вложение]", _support_session_id)
    db.commit()
    await state.clear()
    try:
        await message.delete()
    except Exception:
        pass
    await show_client_screen(
        message.bot, message.from_user.id, message.chat.id,
        f"🆘 <b>Обращение №{ticket_id} принято</b>\n\nТема: {html.escape(topic)}\n"
        "Администратор получил сообщение и ответит вам здесь. Пока обращение открыто, повторно создавать его не нужно.",
        InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="🏠 Главное меню", callback_data="support_back")]])
    )
    username = "@" + message.from_user.username if message.from_user.username else "не указан"
    admin_text = (
        f"🆘 <b>НОВОЕ ОБРАЩЕНИЕ №{ticket_id}</b>\n\n"
        f"👤 {html.escape(message.from_user.full_name or 'Клиент')}\n"
        f"Username: {html.escape(username)}\nTelegram ID: <code>{message.from_user.id}</code>\n"
        f"Тема: <b>{html.escape(topic)}</b>\n\n{html.escape(content or '[Клиент отправил вложение]')[:2800]}"
    )
    markup = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✉️ Ответить клиенту", callback_data=f"support_reply_{ticket_id}")],
        [InlineKeyboardButton(text="🔒 Закрыть обращение", callback_data=f"support_close_{ticket_id}")]
    ])
    for admin_id in ADMIN_IDS:
        try:
            sent = await message.bot.send_message(admin_id, admin_text, parse_mode=ParseMode.HTML, reply_markup=markup)
            await save_bot_message(admin_id, sent.chat.id, sent.message_id, "support_ticket")
            if message.photo:
                await message.bot.send_photo(admin_id, message.photo[-1].file_id, caption=f"Вложение к обращению №{ticket_id}")
            elif message.document:
                await message.bot.send_document(admin_id, message.document.file_id, caption=f"Вложение к обращению №{ticket_id}")
            elif message.video:
                await message.bot.send_video(admin_id, message.video.file_id, caption=f"Вложение к обращению №{ticket_id}")
            elif message.voice:
                await message.bot.send_voice(admin_id, message.voice.file_id, caption=f"Вложение к обращению №{ticket_id}")
        except Exception as exc:
            print(f"Не удалось отправить обращение №{ticket_id} администратору {admin_id}: {exc}")


@dp.callback_query(F.data.startswith("support_reply_"))
async def support_begin_reply(callback: CallbackQuery, state: FSMContext):
    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.", show_alert=True)
        return
    try:
        ticket_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный номер обращения.", show_alert=True)
        return
    cursor.execute("SELECT status FROM support_tickets WHERE id = ?", (ticket_id,))
    row = cursor.fetchone()
    if not row or row[0] != "open":
        await callback.answer("Обращение закрыто или не найдено.", show_alert=True)
        return
    await state.set_state(Support.admin_reply)
    prompt = await callback.message.answer(f"✉️ Напишите ответ клиенту по обращению №{ticket_id}. Для отмены отправьте /cancel.")
    await state.update_data(support_ticket_id=ticket_id, support_reply_prompt_id=prompt.message_id)
    await callback.answer("Ожидаю ответ.")


@dp.message(Support.admin_reply)
async def support_send_admin_reply(message: Message, state: FSMContext):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        return
    if (message.text or "").strip() == "/cancel":
        _reply_data = await state.get_data()
        _prompt_id = _reply_data.get("support_reply_prompt_id")
        if _prompt_id:
            try:
                await message.bot.delete_message(message.chat.id, _prompt_id)
            except Exception:
                pass
        try:
            await message.delete()
        except Exception:
            pass
        await state.clear()
        return
    content = (message.text or message.caption or "").strip()
    if not content:
        await message.answer("Отправьте текстовый ответ.")
        return
    data = await state.get_data()
    ticket_id = data.get("support_ticket_id")
    cursor.execute("SELECT telegram_id, status FROM support_tickets WHERE id = ?", (ticket_id,))
    row = cursor.fetchone()
    if not row or row[1] != "open":
        await state.clear()
        await message.answer("Обращение уже закрыто.")
        return
    try:
        cursor.execute("SELECT session_id FROM support_tickets WHERE id=?", (ticket_id,))
        _ticket_session = cursor.fetchone()
        _session_id = _ticket_session[0] if _ticket_session else None
        if _session_id:
            save_conversation_message(row[0], message.from_user.id, "Администратор", content, _session_id)
        await show_client_screen(
            message.bot, row[0], row[0],
            f"💬 <b>Ответ поддержки · обращение №{ticket_id}</b>\n\n{html.escape(content)}",
            InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="🏠 Главное меню", callback_data="support_back")]])
        )
        cursor.execute("UPDATE support_tickets SET admin_id = ? WHERE id = ?", (message.from_user.id, ticket_id))
        db.commit()
        await message.answer(f"✅ Ответ по обращению №{ticket_id} отправлен клиенту.")
    except Exception as exc:
        await message.answer(f"Не удалось отправить ответ клиенту: {html.escape(str(exc))[:250]}")
    _reply_data = await state.get_data()
    _prompt_id = _reply_data.get("support_reply_prompt_id")
    if _prompt_id:
        try:
            await message.bot.delete_message(message.chat.id, _prompt_id)
        except Exception:
            pass
    try:
        await message.delete()
    except Exception:
        pass
    await state.clear()


@dp.callback_query(F.data.startswith("support_close_"))
async def support_close_ticket(callback: CallbackQuery):
    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.", show_alert=True)
        return
    try:
        ticket_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный номер обращения.", show_alert=True)
        return
    cursor.execute("SELECT telegram_id, status FROM support_tickets WHERE id = ?", (ticket_id,))
    row = cursor.fetchone()
    if not row or row[1] != "open":
        await callback.answer("Обращение уже закрыто.", show_alert=True)
        return
    cursor.execute("UPDATE support_tickets SET status='closed', admin_id=?, closed_at=? WHERE id=?",
                   (callback.from_user.id, datetime.now().strftime("%d.%m.%Y %H:%M"), ticket_id))
    cursor.execute("SELECT session_id FROM support_tickets WHERE id=?", (ticket_id,))
    _closed_ticket_session = cursor.fetchone()
    if _closed_ticket_session and _closed_ticket_session[0]:
        cursor.execute("UPDATE chat_sessions SET ended_at=?, status='closed' WHERE id=? AND status='active'",
                       (datetime.now().strftime("%d.%m.%Y %H:%M"), _closed_ticket_session[0]))
    db.commit()
    try:
        await show_client_screen(
            callback.bot, row[0], row[0],
            f"✅ <b>Обращение №{ticket_id} закрыто</b>\n\nЕсли понадобится помощь, создайте новое обращение через раздел «Поддержка».\n\nИстория разговора сохранена.",
            InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="🏠 Главное меню", callback_data="support_back")]])
        )
    except Exception as exc:
        print(f"Не удалось обновить экран клиента после закрытия обращения №{ticket_id}: {exc}")
    try:
        await callback.message.edit_text(callback.message.text + "\n\n🔒 <b>ЗАКРЫТО</b>",
                                         parse_mode=ParseMode.HTML, reply_markup=None)
    except Exception:
        pass
    await callback.answer("Обращение закрыто.")


@dp.message(Command("cancel"), Support.admin_reply)
async def support_admin_reply_cancel(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Ответ отменён.")


@dp.message(Command("cancel"), Support.message)
async def support_client_cancel(message: Message, state: FSMContext):
    await state.clear()
    try:
        await message.delete()
    except Exception:
        pass
    await show_client_screen(message.bot, message.from_user.id, message.chat.id,
                             CLIENT_HOME_TEXT, client_main_inline())


@dp.message(CommandStart())
async def start(message: Message, state: FSMContext):
    user_id = message.from_user.id
    chat_id = message.chat.id

    # Удаляем входящий /start сразу: при запуске Telegram может передать
    # несколько накопившихся обновлений подряд, и медленная обработка меню
    # не должна оставлять команды в переписке.
    try:
        await message.delete()
    except Exception as exc:
        if "message to delete not found" not in str(exc).lower():
            print(f"Не удалось удалить команду /start ({message.message_id}): {exc}")

    if user_id not in menu_locks:
        menu_locks[user_id] = asyncio.Lock()
    async with menu_locks[user_id]:
        # Telegram может передать накопившиеся команды /start после
        # перезапуска бота. Не открываем меню повторно для каждой команды.
        now = asyncio.get_running_loop().time()
        last_start = start_last_handled.get(user_id, 0.0)
        # Обновляем отметку и при пропуске: вся очередь накопившихся
        # команд считается одной серией, даже если обработка затянулась.
        start_last_handled[user_id] = now
        if now - last_start < START_COOLDOWN_SECONDS:
            # Повторный /start не должен создавать второе меню.
            # Но периодически проверяем сохранённый экран: show_client_screen
            # попробует отредактировать его, а если сообщение удалено в Telegram,
            # отправит новое и обновит запись в bot_messages.
            last_check = start_last_menu_check.get(user_id, 0.0)
            if now - last_check >= START_MENU_CHECK_INTERVAL:
                start_last_menu_check[user_id] = now
                await show_client_screen(
                    message.bot, user_id, chat_id,
                    CLIENT_HOME_TEXT, client_main_inline()
                )
            return

        await state.clear()
        # Главное меню и приветствие теперь являются одним фото-сообщением.
        for old_type in ("permanent_menu", "client_menu", "startup_menu", "startup_fsm",
                         "client_edit_messages", "client_messages", "offer_wizard"):
            await delete_saved_bot_messages(message.bot, user_id, chat_id, old_type)

        await show_client_screen(
            message.bot, user_id, chat_id, CLIENT_HOME_TEXT, client_main_inline()
        )
        # Команда /start удалена в самом начале обработчика.

menu_locks = {}
# Защита от серии накопившихся /start после простоя или перезапуска.
START_COOLDOWN_SECONDS = 15
# Проверка/восстановление меню при повторных /start не чаще одного раза
# за интервал, чтобы не создавать дубликаты и не перегружать Telegram API.
START_MENU_CHECK_INTERVAL = 3
start_last_handled = {}
start_last_menu_check = {}
admin_message_ids = {}
admin_pages = {}
admin_panel_message_ids = {}
ADMIN_PAGE_SIZE = 10
start_message_ids = {}


@dp.message(F.text.in_({
    "🛠 Услуги", "💰 Цены", "🤖 Заказать бота", "💬 Поддержка"
}))
async def buttons(message: Message, state: FSMContext):
    user_id = message.from_user.id
    text_value = (message.text or "").strip()
    try:
        await message.delete()
    except Exception:
        pass

    current_state = await state.get_state()
    if current_state in [Order.name.state, Order.phone.state, Order.description.state]:
        return

    await state.clear()
    if text_value == "🛠 Услуги":
        screen_text = ("🛠 <b>ЧЕМ МЫ МОЖЕМ ПОМОЧЬ</b>\n\n"
            "<b>📩 Боты для приёма заявок</b>\nСобирают обращения и контакты клиентов.\n\n"
            "<b>🛍 Боты для продаж</b>\nКаталог, заказы и уведомления.\n\n"
            "<b>📅 Боты для записи</b>\nВыбор услуги и времени, оформление записи.\n\n"
            "<b>⚙️ Доработка и индивидуальные решения</b>\nФункции под ваши задачи.")
        await show_client_screen(message.bot, user_id, message.chat.id, screen_text, client_main_inline())
    elif text_value == "💰 Цены":
        screen_text = ("💰 <b>СТОИМОСТЬ РАЗРАБОТКИ</b>\n\n"
            "<b>📩 Простой бот — от 3 000 ₽</b>\nМеню, приём заявок и уведомления.\n\n"
            "<b>⚙️ Бот с базой данных и админ-панелью — от 5 000 ₽</b>\nХранение заявок и управление обращениями.\n\n"
            "<b>🛠 Доработка — от 500 ₽</b>\nЦена зависит от объёма изменений.\n\n"
            "<b>🤖 Индивидуальная разработка</b>\nСтоимость после обсуждения задачи.\n\n"
            "Сроки и итоговую цену согласуем до начала работы.")
        await show_client_screen(message.bot, user_id, message.chat.id, screen_text, client_main_inline())
    elif text_value == "💬 Поддержка":
        screen_text = ("💬 <b>ПОДДЕРЖКА BOTCRAFT</b>\n\n"
            "Опишите задачу через кнопку «🤖 Заказать бота» — администратор свяжется с вами в Telegram.")
        await show_client_screen(message.bot, user_id, message.chat.id, screen_text, client_main_inline())
    elif text_value == "🤖 Заказать бота":
        await order_start(message, state)

@dp.message(F.text == "⭐ Отзывы клиентов")
async def public_reviews_menu(message: Message, state: FSMContext):
    if await state.get_state() is not None:
        await _delete_input_message(message)
        return
    await _delete_input_message(message)
    cursor.execute(
        "SELECT COUNT(*), AVG(rating) FROM reviews "
        "WHERE moderation_status = 'approved' AND public_consent = 1"
    )
    count, average = cursor.fetchone()
    cursor.execute(
        "SELECT rating, review_text, created_at FROM reviews "
        "WHERE moderation_status = 'approved' AND public_consent = 1 "
        "ORDER BY id DESC LIMIT 10"
    )
    rows = cursor.fetchall()
    lines = ["⭐ <b>ОТЗЫВЫ КЛИЕНТОВ</b>", ""]
    if count:
        lines.extend([f"Средняя оценка: {average:.1f}/5 · Отзывов: {count}", ""])
        for rating, review_text, created_at in rows:
            lines.append("⭐" * int(rating))
            if review_text:
                lines.append(html.escape(review_text[:700]))
            lines.append("")
    else:
        lines.append("Пока нет опубликованных отзывов. Будем рады вашему отзыву после выполнения заказа!")
    await show_client_screen(message.bot, message.from_user.id, message.chat.id,
        "\n".join(lines), client_main_inline())

@dp.callback_query(F.data.startswith("review_start_"))
async def review_start(callback: CallbackQuery):
    try:
        order_id = int(callback.data.split("_")[2])
    except (ValueError, IndexError):
        await callback.answer("Не удалось определить заявку.", show_alert=True)
        return
    cursor.execute("SELECT telegram_id, status FROM orders WHERE id = ?", (order_id,))
    order = cursor.fetchone()
    if not order or order[0] != callback.from_user.id or order[1] != "Отработано":
        await callback.answer("Оставить отзыв можно только по выполненному вами заказу.", show_alert=True)
        return
    cursor.execute("SELECT 1 FROM reviews WHERE order_id = ?", (order_id,))
    if cursor.fetchone():
        await callback.answer("Отзыв по этой заявке уже оставлен.", show_alert=True)
        return
    rating_keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text=f"{'⭐' * rating}", callback_data=f"review_rate_{order_id}_{rating}")]
        for rating in range(1, 6)
    ])
    await callback.message.answer("Поставьте оценку от 1 до 5:", reply_markup=rating_keyboard)
    await callback.answer()


@dp.callback_query(F.data.startswith("review_rate_"))
async def review_rate(callback: CallbackQuery, state: FSMContext):
    try:
        _, _, order_id, rating = callback.data.split("_")
        order_id, rating = int(order_id), int(rating)
    except (ValueError, TypeError):
        await callback.answer("Некорректная оценка", show_alert=True)
        return
    cursor.execute(
        "SELECT telegram_id, status FROM orders WHERE id = ?", (order_id,)
    )
    order = cursor.fetchone()
    if not order or order[0] != callback.from_user.id or order[1] != "Отработано":
        await callback.answer("Оставить отзыв можно только по выполненному вами заказу.", show_alert=True)
        return
    if rating < 1 or rating > 5:
        await callback.answer("Оценка должна быть от 1 до 5 звёзд.", show_alert=True)
        return
    cursor.execute("SELECT 1 FROM reviews WHERE order_id = ?", (order_id,))
    if cursor.fetchone():
        await callback.answer("Отзыв по этой заявке уже оставлен.", show_alert=True)
        return
    await state.update_data(review_order_id=order_id, review_rating=rating)
    await state.set_state(Review.text)
    await callback.message.edit_text(
        f"Спасибо за оценку {'⭐' * rating}! Напишите короткий отзыв о работе BotCraft.\n\n"
        "Если не хотите оставлять текст, отправьте — Пропустить."
    )
    await callback.answer()


@dp.message(Review.text)
async def review_text_received(message: Message, state: FSMContext):
    data = await state.get_data()
    text_value = (message.text or "").strip()
    if text_value.lower() == "пропустить":
        text_value = ""
    elif not text_value:
        await message.answer("Напишите отзыв текстом или отправьте «Пропустить».")
        return
    if len(text_value) > 1500:
        await message.answer("Отзыв слишком длинный. Сократите его до 1500 символов.")
        return
    await state.update_data(review_text=text_value)
    await state.set_state(Review.consent)
    consent_keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✅ Разрешаю публикацию анонимно", callback_data="review_consent_yes")],
        [InlineKeyboardButton(text="🔒 Не публиковать", callback_data="review_consent_no")]
    ])
    await message.answer(
        "Можно ли опубликовать вашу оценку и отзыв анонимно? Имя, username и номер заявки публиковаться не будут.",
        reply_markup=consent_keyboard
    )


@dp.callback_query(F.data.in_({"review_consent_yes", "review_consent_no"}), Review.consent)
async def review_consent(callback: CallbackQuery, state: FSMContext):
    data = await state.get_data()
    order_id = data.get("review_order_id")
    rating = data.get("review_rating")
    review_text = data.get("review_text", "")
    cursor.execute("SELECT telegram_id, status FROM orders WHERE id = ?", (order_id,))
    order = cursor.fetchone()
    if not order or order[0] != callback.from_user.id or order[1] != "Отработано":
        await callback.answer("Не удалось подтвердить заявку.", show_alert=True)
        await state.clear()
        return
    public_consent = 1 if callback.data == "review_consent_yes" else 0
    try:
        cursor.execute(
            "INSERT INTO reviews (order_id, telegram_id, rating, review_text, public_consent, "
            "advertising_consent, moderation_status, created_at) VALUES (?, ?, ?, ?, ?, 0, 'pending', ?)",
            (order_id, callback.from_user.id, rating, review_text, public_consent, datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        )
        db.commit()
    except sqlite3.IntegrityError:
        await callback.answer("Отзыв по этой заявке уже существует.", show_alert=True)
        await state.clear()
        return
    await state.clear()
    await callback.message.edit_text("Спасибо! Ваш отзыв сохранён и отправлен на проверку. ❤️")
    await callback.answer()
    # Уведомляем владельца о новом отзыве; публикация возможна только после модерации.
    try:
        moderation = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="✅ Одобрить", callback_data=f"review_moderate_{order_id}_approved")],
            [InlineKeyboardButton(text="🙈 Скрыть", callback_data=f"review_moderate_{order_id}_hidden")]
        ])
        await callback.bot.send_message(
            OWNER_ID,
            f"⭐ Новый отзыв\nОценка: {'⭐' * rating}\nТекст: {html.escape(review_text or 'Без текста')}\nПубликация: {'разрешена' if public_consent else 'не разрешена'}\nЗаявка: {order_id}",
            reply_markup=moderation
        )
    except Exception as e:
        print(f"Не удалось уведомить владельца о новом отзыве: {e}")


@dp.callback_query(F.data.startswith("review_moderate_"))
async def review_moderate(callback: CallbackQuery):
    if not is_owner(callback.from_user.id):
        await callback.answer("Только владелец может модерировать отзывы.", show_alert=True)
        return
    parts = callback.data.split("_")
    if len(parts) != 4 or parts[3] not in ("approved", "hidden"):
        await callback.answer("Некорректное действие.", show_alert=True)
        return
    order_id = int(parts[2])
    status = parts[3]
    cursor.execute(
        "UPDATE reviews SET moderation_status = ?, moderated_at = ?, moderated_by = ? WHERE order_id = ?",
        (status, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), callback.from_user.id, order_id)
    )
    db.commit()
    if cursor.rowcount:
        await callback.message.edit_reply_markup(reply_markup=None)
        await callback.answer("Статус отзыва обновлён.")
    else:
        await callback.answer("Отзыв не найден.", show_alert=True)


@dp.message(F.text == "📋 Мои заявки")
async def my_orders_menu(message: Message, state: FSMContext):
    if await state.get_state() is not None:
        await _delete_input_message(message)
        return
    await _delete_input_message(message)
    orders_keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📋 Текущие заявки", callback_data="my_orders_current")],
        [InlineKeyboardButton(text="📚 История заявок", callback_data="my_orders_history")],
        [InlineKeyboardButton(text="💬 История общения", callback_data="client_chat_history")],
        [InlineKeyboardButton(text="⬅️ Назад в меню", callback_data="my_orders_back")]
    ])
    await show_client_screen(message.bot, message.from_user.id, message.chat.id,
        "📋 <b>МОИ ЗАЯВКИ</b>\n\nЗдесь вы можете посмотреть текущие заявки и историю выполненных заказов.",
        orders_keyboard)



async def show_client_orders(callback: CallbackQuery, history=False):
    """Показывает текущие заявки или историю в том же сообщении клиента."""
    try:
        await callback.answer()
    except Exception:
        pass

    user_id = callback.from_user.id

    if history:
        cursor.execute(
            """
            SELECT id, client_number, status, date
            FROM orders
            WHERE telegram_id = ?
              AND archived = 0
              AND status IN ('Отработано', 'Отменена')
            ORDER BY id DESC
            """,
            (user_id,)
        )
        title = "📚 ИСТОРИЯ ЗАЯВОК"
    else:
        cursor.execute(
            """
            SELECT id, client_number, status, date
            FROM orders
            WHERE telegram_id = ?
              AND archived = 0
              AND status IN ('Не отработано', 'В работе')
            ORDER BY id DESC
            """,
            (user_id,)
        )
        title = "📋 ТЕКУЩИЕ ЗАЯВКИ"

    orders = cursor.fetchall()
    buttons = []

    for order_id, client_number, status, date in orders:
        buttons.append([
            InlineKeyboardButton(
                text=f"№{client_number} — {status}",
                callback_data=f"my_order_{order_id}_{int(history)}"
            )
        ])

    buttons.append([
        InlineKeyboardButton(
            text="⬅️ Назад",
            callback_data="my_orders_sections"
        )
    ])

    if not orders:
        screen_text = title + "\n\nЗдесь пока нет заявок."
    else:
        screen_text = title + "\n\nВыберите заявку для просмотра подробностей:"

    await safe_edit_client_message(
        callback,
        screen_text,
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons)
    )


@dp.callback_query(F.data == "my_orders_current")
async def my_orders_current(callback: CallbackQuery):
    await show_client_orders(callback, history=False)


@dp.callback_query(F.data == "my_orders_history")
async def my_orders_history(callback: CallbackQuery):
    await show_client_orders(callback, history=True)


@dp.callback_query(F.data.startswith("my_order_"))
async def my_order_details(callback: CallbackQuery, state: FSMContext):

    try:
        await callback.answer()
    except Exception:
        pass

    user_id = callback.from_user.id
    parts = callback.data.split("_")

    order_id = int(parts[2])
    history = int(parts[3])

    cursor.execute(
        """
        SELECT client_number, name, phone, description, date, status, archived, service_type
        FROM orders
        WHERE id = ?
        AND telegram_id = ?
        """,
        (order_id, user_id)
    )

    order = cursor.fetchone()

    if not order:
        await callback.message.answer(
            "Заявка не найдена или у вас нет доступа!"
        )
        return

    client_number, name, phone, description, date, status, archived, service_type = order

    text = (
        f"📋 **ЗАЯВКА №{client_number}**\n\n"
        f"🧩 Тип задачи: {service_type or 'Не указан'}\n"
        f"👤 Имя: {name}\n"
        f"📞 Телефон: {phone}\n"
        f"📝 Описание: {(description[:480] + '…') if len(description) > 480 else description}\n"
        f"📅 Дата: {date}\n\n"
        f"Статус: {status}"
    )

    back_data = (
        "my_orders_history"
        if history
        else "my_orders_current"
    )

    buttons = []

    if not history and status == "Не отработано" and archived == 0:
        buttons.append([
            InlineKeyboardButton(
                text="✏️ Редактировать заявку",
                callback_data=f"client_edit_{order_id}"
            )
        ])

        buttons.append([
            InlineKeyboardButton(
                text="❌ Отменить заявку",
                callback_data=f"cancel_{order_id}"
            )
        ])

    if not history and status == "В работе" and archived == 0:
        cursor.execute(
            "SELECT id FROM order_cancel_requests WHERE order_id=? AND status='pending' ORDER BY id DESC LIMIT 1",
            (order_id,)
        )
        pending_cancel = cursor.fetchone()
        if pending_cancel:
            buttons.append([InlineKeyboardButton(text="⏳ Запрос на отмену отправлен", callback_data="cancel_request_pending")])
        else:
            buttons.append([InlineKeyboardButton(text="✉️ Запросить отмену заявки", callback_data=f"cancel_request_{order_id}")])

    buttons.append([
        InlineKeyboardButton(
            text="⬅️ К списку заявок",
            callback_data=back_data
        )
    ])

    await safe_edit_client_message(
        callback,
        text,
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
        parse_mode="Markdown"
    )


@dp.callback_query(F.data == "cancel_request_pending")
async def cancel_request_pending(callback: CallbackQuery):
    await callback.answer("Запрос уже отправлен. Дождитесь решения администратора.", show_alert=True)


@dp.callback_query(F.data.regexp(r"^cancel_request_\d+$"))
async def start_order_cancel_request(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user:
        await callback.answer("Не удалось определить клиента.", show_alert=True)
        return
    order_id = int(callback.data.rsplit("_", 1)[1])
    cursor.execute("SELECT status, archived, client_number FROM orders WHERE id=? AND telegram_id=?", (order_id, callback.from_user.id))
    order_row = cursor.fetchone()
    if not order_row or order_row[0] != "В работе" or order_row[1] == 1:
        await callback.answer("Запросить отмену можно только для активной заявки в работе.", show_alert=True)
        return
    cursor.execute("SELECT id FROM order_cancel_requests WHERE order_id=? AND status='pending' LIMIT 1", (order_id,))
    if cursor.fetchone():
        await callback.answer("Запрос уже отправлен.", show_alert=True)
        return
    await state.set_state(Order.cancel_request_reason)
    await state.update_data(cancel_request_order_id=order_id)
    markup = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="Без причины", callback_data="cancel_request_no_reason")], [InlineKeyboardButton(text="Отмена", callback_data="cancel_request_abort")]])
    await safe_edit_client_message(callback, f"✉️ <b>Запрос на отмену заявки №{order_row[2]}</b>\n\nНапишите причину отмены или нажмите «Без причины». Заявка не отменится автоматически — решение примет администратор.", reply_markup=markup)
    await callback.answer()


@dp.callback_query(F.data == "cancel_request_no_reason")
async def cancel_request_without_reason(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user:
        return
    data = await state.get_data()
    order_id = int(data.get("cancel_request_order_id", 0) or 0)
    await state.clear()
    await create_order_cancel_request(callback, order_id, "")


@dp.callback_query(F.data == "cancel_request_abort")
async def cancel_request_abort(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id, CLIENT_HOME_TEXT, client_main_inline())
    await callback.answer("Запрос отменён.")


async def create_order_cancel_request(callback: CallbackQuery, order_id: int, reason: str):
    cursor.execute("SELECT client_number, status, archived FROM orders WHERE id=? AND telegram_id=?", (order_id, callback.from_user.id))
    row = cursor.fetchone()
    if not row or row[1] != "В работе" or row[2] == 1:
        await callback.answer("Заявка больше не находится в работе.", show_alert=True)
        return
    cursor.execute("SELECT id FROM order_cancel_requests WHERE order_id=? AND status='pending' LIMIT 1", (order_id,))
    if cursor.fetchone():
        await callback.answer("Запрос уже отправлен.", show_alert=True)
        return
    created = datetime.now().strftime("%d.%m.%Y %H:%M")
    cursor.execute("INSERT INTO order_cancel_requests (order_id, telegram_id, reason, status, created_at) VALUES (?, ?, ?, 'pending', ?)", (order_id, callback.from_user.id, reason, created))
    request_id = cursor.lastrowid
    db.commit()
    log_admin_action_for_client(callback.from_user, f"Запросил отмену заявки №{row[0]}", callback.from_user.id)
    admin_markup = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="✅ Одобрить отмену", callback_data=f"cancel_req_approve_{request_id}"), InlineKeyboardButton(text="❌ Отклонить", callback_data=f"cancel_req_reject_{request_id}")]])
    for admin_id in list(ADMIN_IDS):
        try:
            await callback.bot.send_message(admin_id, f"✉️ Запрос на отмену заявки №{row[0]}\nКлиент: {callback.from_user.full_name} (ID {callback.from_user.id})\nПричина: {reason or 'Не указана'}", reply_markup=admin_markup)
        except Exception as exc:
            print(f"Не удалось уведомить администратора {admin_id} о запросе отмены: {exc}")
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id, f"⏳ Запрос на отмену заявки №{row[0]} отправлен администраторам. Заявка остаётся в работе до принятия решения.", InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="⬅️ К моим заявкам", callback_data="my_orders_current")]]))
    await callback.answer("Запрос отправлен.")


@dp.message(Order.cancel_request_reason)
async def submit_order_cancel_reason(message: Message, state: FSMContext):
    data = await state.get_data()
    order_id = int(data.get("cancel_request_order_id", 0) or 0)
    reason = (message.text or message.caption or "").strip()
    if len(reason) > 500:
        await message.answer("Причина слишком длинная. Напишите не более 500 символов.")
        return
    await state.clear()
    try:
        await message.delete()
    except Exception:
        pass
    cursor.execute("SELECT id FROM order_cancel_requests WHERE order_id=? AND status='pending' LIMIT 1", (order_id,))
    if cursor.fetchone():
        await message.bot.send_message(message.chat.id, "Запрос уже отправлен администраторам.")
        return
    # Сохраняем запрос от имени клиента через безопасную повторную проверку.
    cursor.execute("SELECT client_number, status, archived FROM orders WHERE id=? AND telegram_id=?", (order_id, message.from_user.id))
    row = cursor.fetchone()
    if not row or row[1] != "В работе" or row[2] == 1:
        await message.bot.send_message(message.chat.id, "Заявка больше не находится в работе, запрос не отправлен.")
        return
    created = datetime.now().strftime("%d.%m.%Y %H:%M")
    cursor.execute("INSERT INTO order_cancel_requests (order_id, telegram_id, reason, status, created_at) VALUES (?, ?, ?, 'pending', ?)", (order_id, message.from_user.id, reason, created))
    request_id = cursor.lastrowid
    db.commit()
    admin_markup = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="✅ Одобрить отмену", callback_data=f"cancel_req_approve_{request_id}"), InlineKeyboardButton(text="❌ Отклонить", callback_data=f"cancel_req_reject_{request_id}")]])
    for admin_id in list(ADMIN_IDS):
        try:
            await message.bot.send_message(admin_id, f"✉️ Запрос на отмену заявки №{row[0]}\nКлиент: {message.from_user.full_name} (ID {message.from_user.id})\nПричина: {reason or 'Не указана'}", reply_markup=admin_markup)
        except Exception as exc:
            print(f"Не удалось уведомить администратора {admin_id}: {exc}")
    await message.bot.send_message(message.chat.id, f"⏳ Запрос на отмену заявки №{row[0]} отправлен. Заявка остаётся в работе до решения администратора.")


@dp.callback_query(F.data.regexp(r"^cancel_req_(approve|reject)_\d+$"))
async def decide_order_cancel_request(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.", show_alert=True)
        return
    parts = callback.data.split("_")
    decision, request_id = parts[2], int(parts[3])
    cursor.execute("SELECT order_id, telegram_id, status FROM order_cancel_requests WHERE id=?", (request_id,))
    req = cursor.fetchone()
    if not req or req[2] != "pending":
        await callback.answer("Запрос уже обработан.", show_alert=True)
        return
    order_id, client_id, _ = req
    cursor.execute("SELECT status, client_number FROM orders WHERE id=? AND telegram_id=?", (order_id, client_id))
    order_row = cursor.fetchone()
    if decision == "approve":
        if not order_row or order_row[0] != "В работе":
            await callback.answer("Заявка уже изменила статус. Запрос не может быть одобрен.", show_alert=True)
            return
        cursor.execute("UPDATE orders SET status='Отменена' WHERE id=? AND status='В работе'", (order_id,))
        if cursor.rowcount != 1:
            await callback.answer("Статус заявки уже изменён.", show_alert=True)
            return
        new_status, action = "approved", "Одобрил запрос клиента на отмену заявки"
        client_text = f"✅ Запрос на отмену заявки №{order_row[1]} одобрен. Заявка отменена."
    else:
        new_status, action = "rejected", "Отклонил запрос клиента на отмену заявки"
        client_text = f"❌ Запрос на отмену заявки №{order_row[1] if order_row else order_id} отклонён. Вы можете обратиться к администратору повторно."
    cursor.execute("UPDATE order_cancel_requests SET status=?, decided_at=?, decided_by=? WHERE id=? AND status='pending'", (new_status, datetime.now().strftime("%d.%m.%Y %H:%M"), callback.from_user.id, request_id))
    if cursor.rowcount != 1:
        db.rollback()
        await callback.answer("Запрос уже обработан другим администратором.", show_alert=True)
        return
    db.commit()
    log_admin_action(callback.from_user, action, order_id)
    try:
        await callback.bot.send_message(client_id, client_text)
    except Exception as exc:
        print(f"Не удалось уведомить клиента {client_id} о решении по отмене: {exc}")
    try:
        await callback.message.edit_reply_markup(reply_markup=None)
        await callback.message.edit_text(callback.message.text + f"\n\nРешение: {'одобрено' if decision == 'approve' else 'отклонено'} администраторами.")
    except Exception:
        pass
    await callback.answer("Решение сохранено.")


@dp.callback_query(F.data == "my_orders_sections")
async def my_orders_sections(callback: CallbackQuery):

    try:
        await callback.answer()
    except Exception:
        pass

    orders_keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="📋 Текущие заявки",
                    callback_data="my_orders_current"
                )
            ],
            [
                InlineKeyboardButton(
                    text="📚 История заявок",
                    callback_data="my_orders_history"
                )
            ],
            [
                InlineKeyboardButton(
                    text="⬅️ Назад в меню",
                    callback_data="my_orders_back"
                )
            ]
        ]
    )

    await safe_edit_client_message(
        callback,
        "📋 **МОИ ЗАЯВКИ**\n\n"
        "Здесь вы можете посмотреть свои заявки "
        "и историю выполненных заказов.",
        reply_markup=orders_keyboard,
        parse_mode="Markdown"
    )


@dp.callback_query(F.data == "my_orders_back")
async def my_orders_back(callback: CallbackQuery):
    await show_client_screen(callback.bot, callback.from_user.id, callback.message.chat.id,
        CLIENT_HOME_TEXT, client_main_inline())
    await callback.answer()

@dp.message(F.text == "🔐 Войти как администратор")
async def enter_admin(message: Message):

    user_id = message.from_user.id

    if user_id not in ADMIN_IDS:
        await message.answer("⛔ У тебя нет доступа.")
        return

    try:
        await message.delete()
    except Exception:
        pass

    # Удаляем старые сообщения клиентского меню
    for message_type in [
        "startup_menu",
        "client_messages",
        "client_menu",
        "client_screen"
    ]:
        await delete_saved_bot_messages(
            message.bot,
            user_id,
            message.chat.id,
            message_type
        )

    # Удаляем только старую панель.
    # Результаты админских функций сохраняем.
    await delete_saved_bot_messages(
        message.bot,
        user_id,
        message.chat.id,
        "admin_mode"
    )

    cursor.execute(
        """
        INSERT OR REPLACE INTO admin_modes
        (telegram_id, chat_id, mode)
        VALUES (?, ?, ?)
        """,
        (user_id, message.chat.id, "admin")
    )
    db.commit()

    # Удаляем оставшиеся временные запросы/подтверждения старых действий.
    for transient_type in ("startup_fsm", "client_edit_messages", "offer_wizard"):
        await delete_saved_bot_messages(message.bot, user_id, message.chat.id, transient_type)

    panel_message = await refresh_admin_panel(
        message.bot,
        message.chat.id,
        user_id
    )

    await save_bot_message(
        user_id,
        message.chat.id,
        panel_message.message_id,
        "admin_mode"
    )


@dp.message(F.text == "👤 Клиентское меню")
async def switch_to_client_menu(message: Message, state: FSMContext):
    """Переключает владельца/администратора в клиентский режим, не меняя роли."""
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        return

    user_id = message.from_user.id
    chat_id = message.chat.id
    await state.clear()

    try:
        await message.delete()
    except Exception:
        pass

    # Удаляем прежнюю панель; права пользователя при этом не меняются.
    await delete_saved_bot_messages(message.bot,user_id,chat_id,"admin_mode")
    await delete_saved_bot_messages(message.bot,user_id,chat_id,"owner_mode")
    cursor.execute(
        "INSERT OR REPLACE INTO admin_modes (telegram_id, chat_id, mode) VALUES (?, ?, 'client')",
        (user_id, chat_id)
    )
    db.commit()

    await show_client_screen(
        message.bot, user_id, chat_id,
        CLIENT_HOME_TEXT, client_main_inline()
    )

    # Меняем только нижнюю клавиатуру. Она остаётся доступной после удаления
    # служебного сообщения, как обычная Telegram ReplyKeyboard.
    keyboard_message = await message.bot.send_message(
        chat_id=chat_id,
        text="👤 Клиентский режим",
        reply_markup=admin_client_keyboard,
        disable_notification=True
    )
    try:
        await keyboard_message.delete()
    except Exception:
        pass


@dp.message(F.text == "🚪 Выйти из админ-панели")
async def exit_admin(message: Message):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        return
    user_id=message.from_user.id
    chat_id=message.chat.id
    try: await message.delete()
    except Exception: pass
    await delete_saved_bot_messages(message.bot,user_id,chat_id,"admin_mode")
    await delete_saved_bot_messages(message.bot,user_id,chat_id,"owner_mode")
    cursor.execute("INSERT OR REPLACE INTO admin_modes (telegram_id,chat_id,mode) VALUES (?,?, 'client')",(user_id,chat_id)); db.commit()
    await show_client_screen(message.bot,user_id,chat_id,CLIENT_HOME_TEXT,client_main_inline())
    try:
        service=await message.bot.send_message(chat_id=chat_id,text="Клиентский режим",reply_markup=admin_client_keyboard,disable_notification=True)
        await service.delete()
    except Exception: pass



def order_cancel_markup():
    return InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✖️ Отменить оформление", callback_data="order_cancel_inline")
    ]])


def order_service_markup():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📩 Приём заявок", callback_data="order_service:Бот для приёма заявок")],
        [InlineKeyboardButton(text="🛍 Продажи и каталог", callback_data="order_service:Бот для продаж")],
        [InlineKeyboardButton(text="📅 Запись клиентов", callback_data="order_service:Бот для записи клиентов")],
        [InlineKeyboardButton(text="🛠 Доработка бота", callback_data="order_service:Доработка существующего бота")],
        [InlineKeyboardButton(text="💡 Другая задача", callback_data="order_service:Индивидуальная разработка")],
        [InlineKeyboardButton(text="✖️ Отменить оформление", callback_data="order_cancel_inline")]
    ])


async def start_order_flow(bot, user_id, chat_id, message_id=None):
    """Показывает первый шаг заявки, переиспользуя главный экран."""
    prompt_text = (
        "📝 <b>НОВАЯ ЗАЯВКА</b>\n\n"
        "Сначала выберите, какая задача вам нужна.\n"
        "Это поможет нам быстрее разобраться с вашим запросом.\n\n"
        "<b>Что будем разрабатывать?</b>"
    )
    markup = order_service_markup()
    if message_id:
        try:
            await bot.edit_message_caption(chat_id=chat_id, message_id=message_id,
                caption=prompt_text, reply_markup=markup, parse_mode=ParseMode.HTML)
            prompt_id = message_id
        except Exception:
            try:
                await bot.edit_message_text(chat_id=chat_id, message_id=message_id,
                    text=prompt_text, reply_markup=markup, parse_mode=ParseMode.HTML)
                prompt_id = message_id
            except Exception:
                sent = await bot.send_message(chat_id=chat_id, text=prompt_text,
                    reply_markup=markup, parse_mode=ParseMode.HTML)
                prompt_id = sent.message_id
    else:
        sent = await bot.send_message(chat_id=chat_id, text=prompt_text,
            reply_markup=markup, parse_mode=ParseMode.HTML)
        prompt_id = sent.message_id
    cursor.execute("DELETE FROM bot_messages WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
                   (user_id, chat_id, prompt_id))
    db.commit()
    await save_bot_message(user_id, chat_id, prompt_id, "startup_fsm")
    return prompt_id


async def edit_fsm_prompt(message: Message, state: FSMContext, text_value: str):
    """Переиспользует один вопрос оформления заявки вместо отправки нового."""
    data = await state.get_data()
    prompt_id = data.get("last_bot_message_id")
    if prompt_id:
        try:
            await message.bot.edit_message_caption(
                chat_id=message.chat.id, message_id=prompt_id,
                caption=text_value, reply_markup=order_cancel_markup(),
                parse_mode=ParseMode.HTML
            )
            return prompt_id
        except TelegramBadRequest as exc:
            if "message is not modified" in str(exc).lower():
                return prompt_id
            try:
                await message.bot.edit_message_text(
                    chat_id=message.chat.id, message_id=prompt_id,
                    text=text_value, reply_markup=order_cancel_markup(),
                    disable_web_page_preview=True
                )
                return prompt_id
            except Exception as text_exc:
                print(f"Не удалось обновить шаг заявки: {text_exc}")
        except Exception as exc:
            print(f"Не удалось обновить шаг заявки: {exc}")
    await delete_saved_bot_messages(message.bot, message.from_user.id, message.chat.id, "startup_fsm")
    sent = await message.bot.send_message(
        chat_id=message.chat.id, text=text_value, reply_markup=order_cancel_markup()
    )
    await state.update_data(last_bot_message_id=sent.message_id)
    await save_bot_message(message.from_user.id, message.chat.id, sent.message_id, "startup_fsm")
    return sent.message_id


async def order_start(message: Message, state: FSMContext):
    await state.clear()
    await state.set_state(Order.service_type)
    cursor.execute(
        "SELECT message_id FROM bot_messages WHERE telegram_id = ? AND chat_id = ? "
        "AND message_type = 'client_screen' ORDER BY id DESC LIMIT 1",
        (message.from_user.id, message.chat.id)
    )
    row = cursor.fetchone()
    prompt_id = row[0] if row else None
    if prompt_id:
        try:
            await message.bot.edit_message_caption(
                chat_id=message.chat.id, message_id=prompt_id,
                caption=("📝 <b>НОВАЯ ЗАЯВКА</b>\n\nВыберите, какая задача вам нужна."), reply_markup=order_service_markup(),
                parse_mode=ParseMode.HTML
            )
        except Exception:
            try:
                await message.bot.edit_message_text(chat_id=message.chat.id, message_id=prompt_id,
                    text="📝 <b>НОВАЯ ЗАЯВКА</b>\n\nВыберите, какая задача вам нужна.", reply_markup=order_service_markup(), parse_mode=ParseMode.HTML)
            except Exception:
                prompt_id = None
    if not prompt_id:
        await delete_saved_bot_messages(message.bot, message.from_user.id, message.chat.id, "client_screen")
        sent_message = await message.bot.send_message(
            chat_id=message.chat.id,
            text="📝 <b>НОВАЯ ЗАЯВКА</b>\n\nВыберите, какая задача вам нужна.",
            reply_markup=order_service_markup(), parse_mode=ParseMode.HTML)
        prompt_id = sent_message.message_id
    cursor.execute("DELETE FROM bot_messages WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
                   (message.from_user.id, message.chat.id, prompt_id))
    db.commit()
    await state.update_data(last_bot_message_id=prompt_id)
    await save_bot_message(message.from_user.id, message.chat.id, prompt_id, "startup_fsm")


@dp.callback_query(F.data.startswith("order_service:"))
async def choose_order_service(callback: CallbackQuery, state: FSMContext):
    if await state.get_state() != Order.service_type.state:
        await callback.answer("Этот шаг уже завершён. Начните оформление заново.", show_alert=True)
        return
    service_type = callback.data.split(":", 1)[1].strip()
    await state.update_data(service_type=service_type)
    await state.set_state(Order.name)
    prompt_id = callback.message.message_id
    prompt_text = (
        f"✅ Выбрано: <b>{html.escape(service_type)}</b>\n\n"
        "👤 <b>Как к вам обращаться?</b>\n"
        "Напишите ваше имя."
    )
    try:
        if callback.message.photo:
            await callback.message.edit_caption(caption=prompt_text,
                reply_markup=order_cancel_markup(), parse_mode=ParseMode.HTML)
        else:
            await callback.message.edit_text(text=prompt_text,
                reply_markup=order_cancel_markup(), parse_mode=ParseMode.HTML)
    except Exception:
        sent = await callback.bot.send_message(chat_id=callback.message.chat.id,
            text=prompt_text, reply_markup=order_cancel_markup(), parse_mode=ParseMode.HTML)
        prompt_id = sent.message_id
    cursor.execute("DELETE FROM bot_messages WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
        (callback.from_user.id, callback.message.chat.id, prompt_id))
    db.commit()
    await state.update_data(last_bot_message_id=prompt_id)
    await save_bot_message(callback.from_user.id, callback.message.chat.id, prompt_id, "startup_fsm")
    await callback.answer("Тип услуги выбран")


@dp.callback_query(F.data == "order_cancel_inline")
async def order_cancel_inline(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    try:
        if callback.message.photo:
            await callback.message.edit_caption(
                caption=CLIENT_HOME_TEXT, reply_markup=client_menu_markup_for_user(callback.from_user.id, client_main_inline()),
                parse_mode=ParseMode.HTML
            )
        else:
            await callback.message.edit_text(
                CLIENT_HOME_TEXT, reply_markup=client_menu_markup_for_user(callback.from_user.id, client_main_inline()),
                parse_mode=ParseMode.HTML
            )
        cursor.execute("UPDATE bot_messages SET message_type = 'client_screen' "
                       "WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
                       (callback.from_user.id, callback.message.chat.id, callback.message.message_id))
        db.commit()
        await save_bot_message(callback.from_user.id, callback.message.chat.id,
                               callback.message.message_id, "client_screen")
    except Exception as exc:
        print(f"Не удалось вернуть главное меню после отмены заявки: {exc}")
    await callback.answer("Оформление отменено")


@dp.message(Order.name)
async def order_name(message: Message, state: FSMContext):
    name = (message.text or "").strip()
    if len(name) < 2:
        error_text = "❌ Имя слишком короткое.\nВведите имя ещё раз."
    elif not re.fullmatch(r"[A-Za-zА-Яа-яЁё\s\-]+", name):
        error_text = "❌ Имя должно содержать только буквы.\nПопробуйте ещё раз."
    else:
        error_text = None
    await _delete_input_message(message)
    if error_text:
        await edit_fsm_prompt(message, state, error_text)
        return
    await state.update_data(name=name)
    await state.set_state(Order.phone)
    await edit_fsm_prompt(message, state, "Напишите ваш номер телефона:")


@dp.message(Order.phone)
async def order_phone(message: Message, state: FSMContext):
    phone = re.sub(r"[\s\-\(\)]", "", (message.text or ""))
    if phone.startswith("+7"):
        phone = phone[1:]
    if phone.startswith("7"):
        phone = "8" + phone[1:]
    if not re.fullmatch(r"8\d{10}", phone):
        error_text = ("❌ Неверный номер телефона.\n\nВведите номер в формате:\n"
                      "+79991234567\n79991234567\n89991234567")
    else:
        error_text = None
    await _delete_input_message(message)
    if error_text:
        await edit_fsm_prompt(message, state, error_text)
        return
    await state.update_data(phone=phone)
    await state.set_state(Order.description)
    await edit_fsm_prompt(message, state, "Какой Telegram-бот вам нужен? Опишите свою идею (от 5 до 1000 символов).")


@dp.message(Order.edit_phone)
async def save_edited_phone(
    message: Message,
    state: FSMContext
):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer(
            "⛔ У тебя нет доступа.",
            reply_markup=ReplyKeyboardRemove()
        )
        await state.clear()
        return

    if not message.text:
        await message.answer(
            "Отправь номер телефона текстом.",
            reply_markup=cancel_keyboard
        )
        return

    phone = re.sub(r"[\s\-()]", "", message.text)

    if phone.startswith("+7"):
        phone = phone[1:]

    if phone.startswith("7"):
        phone = "8" + phone[1:]

    if not re.fullmatch(r"8\d{10}", phone):
        await message.answer(
            "❌ Неверный номер телефона.\n\n"
            "Пример: +79991234567\n"
            "Попробуй ещё раз:",
            reply_markup=cancel_keyboard
        )
        return

    data = await state.get_data()
    order_id = data["edit_order_id"]

    cursor.execute(
        "UPDATE orders SET phone = ? WHERE id = ?",
        (phone, order_id)
    )
    db.commit()

    log_admin_action(
        message.from_user,
        "Изменил телефон клиента",
        order_id
    )

    card_text = data.get("card_text")
    card_chat_id = data.get("card_chat_id")
    card_message_id = data.get("card_message_id")

    if card_text and card_chat_id and card_message_id:
        updated_text = re.sub(
            r"(?m)^📞 Телефон:.*$",
            f"📞 Телефон: {phone}",
            card_text
        )

        cursor.execute(
            "SELECT status, telegram_id FROM orders WHERE id = ?",
            (order_id,)
        )
        order = cursor.fetchone()

        if order:
            await message.bot.edit_message_text(
                chat_id=card_chat_id,
                message_id=card_message_id,
                text=updated_text,
                reply_markup=get_order_keyboard(
                    order_id, order[0], order[1]
                )
            )

    await state.clear()

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="📨 Уведомить клиента",
                    callback_data=f"notify_phone_{order_id}"
                )
            ]
        ]
    )

    await message.answer(
        f"✅ Телефон заявки №{order_id} успешно изменён!\n\n"
        f"Новый номер: {phone}",
        reply_markup=keyboard
    )

    panel_message = await message.answer(
        "🛠 Админ-панель:",
        reply_markup=get_admin_reply_keyboard(message.from_user.id),
        disable_notification=True
    )

    await asyncio.sleep(3)

    try:
        await panel_message.delete()
    except Exception as e:
        print(f"Не удалось удалить сообщение админ-панели: {e}")

@dp.callback_query(F.data.startswith("notify_phone_"))
async def notify_phone_client(callback: CallbackQuery):

    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    order_id = int(callback.data.split("_")[2])

    cursor.execute(
        "SELECT phone, telegram_id, client_number FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    phone, telegram_id, client_number = result

    if not telegram_id:
        await callback.answer(
            "У клиента нет Telegram ID!",
            show_alert=True
        )
        return

    try:
        await callback.bot.send_message(
            chat_id=telegram_id,
            text=(
                f"📨 Обновление заявки №{client_number}\n\n"
                "Ваш номер телефона в заявке был обновлён.\n"
                f"Новый номер: {phone}"
            )
        )
    except Exception:
        await callback.answer(
            "Не удалось отправить сообщение клиенту.",
            show_alert=True
        )
        return

    await callback.message.edit_reply_markup(
        reply_markup=None
    )

    await callback.answer("Клиент уведомлён!")

@dp.message(Order.edit_name)
async def save_edited_name(
    message: Message,
    state: FSMContext
):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer(
            "⛔ У тебя нет доступа.",
            reply_markup=ReplyKeyboardRemove()
        )
        await state.clear()
        return

    if not message.text:
        await message.answer(
            "Отправь имя текстом.",
            reply_markup=cancel_keyboard
        )
        return

    name = message.text.strip()

    if len(name) < 2:
        await message.answer(
            "❌ Имя слишком короткое. Попробуй ещё раз.",
            reply_markup=cancel_keyboard
        )
        return

    if not re.fullmatch(r"[A-Za-zА-Яа-яЁё\s\-]+", name):
        await message.answer(
            "❌ Имя должно содержать только буквы.\n"
            "Попробуй ещё раз.",
            reply_markup=cancel_keyboard
        )
        return

    data = await state.get_data()
    order_id = data["edit_order_id"]

    cursor.execute(
        "UPDATE orders SET name = ? WHERE id = ?",
        (name, order_id)
    )

    db.commit()

    log_admin_action(
        message.from_user,
        "Изменил имя клиента",
        order_id
    )

    card_text = data.get("card_text")
    card_chat_id = data.get("card_chat_id")
    card_message_id = data.get("card_message_id")

    if card_text and card_chat_id and card_message_id:
        updated_text = re.sub(
            r"(?m)^Имя:.*$",
            f"Имя: {name}",
            card_text
        )

        cursor.execute(
            "SELECT status, telegram_id FROM orders WHERE id = ?",
            (order_id,)
        )
        order = cursor.fetchone()

        if order:
            await message.bot.edit_message_text(
                chat_id=card_chat_id,
                message_id=card_message_id,
                text=updated_text,
                reply_markup=get_order_keyboard(
                    order_id, order[0], order[1]
                )
            )

    await state.clear()

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="📨 Уведомить клиента",
                    callback_data=f"notify_name_{order_id}"
                )
            ]
        ]
    )

    await message.answer(
        f"✅ Имя в заявке №{order_id} успешно изменено!\n\n"
        f"Новое имя: {name}",
        reply_markup=keyboard
    )

@dp.callback_query(F.data.startswith("notify_name_"))
async def notify_name_client(callback: CallbackQuery):

    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    order_id = int(callback.data.split("_")[2])

    cursor.execute(
        "SELECT name, telegram_id, client_number FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    name, telegram_id, client_number = result

    if not telegram_id:
        await callback.answer(
            "У клиента нет Telegram ID!",
            show_alert=True
        )
        return

    try:
        await callback.bot.send_message(
            chat_id=telegram_id,
            text=(
                f"📨 Обновление заявки №{client_number}\n\n"
                "Ваше имя в заявке было изменено.\n"
                f"Новое имя: {name}"
            )
        )
    except Exception:
        await callback.answer(
            "Не удалось отправить сообщение клиенту.",
            show_alert=True
        )
        return

    await callback.message.edit_reply_markup(
        reply_markup=None
    )

    await callback.answer("Клиент уведомлён!")

@dp.message(Order.edit_description)
async def save_edited_description(
    message: Message,
    state: FSMContext
):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer(
            "⛔ У тебя нет доступа.",
            reply_markup=ReplyKeyboardRemove()
        )
        await state.clear()
        return

    if not message.text:
        await message.answer(
            "Отправь описание текстом.",
            reply_markup=cancel_keyboard
        )
        return

    description = message.text.strip()

    if len(description) < 5:
        await message.answer(
            "❌ Описание слишком короткое.\n"
            "Напиши подробнее.",
            reply_markup=cancel_keyboard
        )
        return

    if len(description) > 1000:
        await message.answer(
            "❌ Максимальная длина описания — 1000 символов.",
            reply_markup=cancel_keyboard
        )
        return

    data = await state.get_data()
    order_id = data["edit_order_id"]

    cursor.execute(
        "UPDATE orders SET description = ? WHERE id = ?",
        (description, order_id)
    )

    db.commit()

    log_admin_action(
        message.from_user,
        "Изменил описание заказа",
        order_id
    )

    card_text = data.get("card_text")
    card_chat_id = data.get("card_chat_id")
    card_message_id = data.get("card_message_id")

    if card_text and card_chat_id and card_message_id:
        updated_text = re.sub(
            r"(?s)(📝 ЗАКАЗ\n).*?(\n\n📅 Дата:)",
            lambda match: (
                match.group(1) + description + match.group(2)
            ),
            card_text
        )

        cursor.execute(
            "SELECT status, telegram_id FROM orders WHERE id = ?",
            (order_id,)
        )
        order = cursor.fetchone()

        if order:
            await message.bot.edit_message_text(
                chat_id=card_chat_id,
                message_id=card_message_id,
                text=updated_text,
                reply_markup=get_order_keyboard(
                    order_id, order[0], order[1]
                )
            )

    await state.clear()

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="📨 Уведомить клиента",
                    callback_data=f"notify_description_{order_id}"
                )
            ]
        ]
    )

    await message.answer(
        f"✅ Описание заявки №{order_id} изменено!\n\n"
        f"Новое описание:\n{description}",
        reply_markup=keyboard
    )

@dp.callback_query(F.data.startswith("notify_description_"))
async def notify_description_client(callback: CallbackQuery):

    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    order_id = int(callback.data.split("_")[2])

    cursor.execute(
        "SELECT description, telegram_id, client_number FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    description, telegram_id, client_number = result

    if not telegram_id:
        await callback.answer(
            "У клиента нет Telegram ID!",
            show_alert=True
        )
        return

    try:
        await callback.bot.send_message(
            chat_id=telegram_id,
            text=(
                f"📨 Обновление заявки №{client_number}\n\n"
                "Описание вашего заказа было изменено.\n\n"
                f"Новое описание:\n{description}"
            )
        )
    except Exception:
        await callback.answer(
            "Не удалось отправить сообщение клиенту.",
            show_alert=True
        )
        return

    await callback.message.edit_reply_markup(
        reply_markup=None
    )

    await callback.answer("Клиент уведомлён!")


@dp.message(Order.reply)
async def send_reply_to_client(message: Message, state: FSMContext):

    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await state.clear()
        return

    if not message.text:
        await message.answer(
            "Пожалуйста, отправь текстовое сообщение.",
            reply_markup=cancel_keyboard
        )
        return

    data = await state.get_data()
    telegram_id = data.get("reply_telegram_id")

    if not telegram_id:
        await message.answer(
            "❌ Не найден ID клиента. Попробуй начать ответ заново."
        )
        await state.clear()
        return

    try:
        telegram_id = int(telegram_id)

        sent_to_client = await message.bot.send_message(
            chat_id=telegram_id,
            text=(
                "💬 Сообщение от администратора:\n\n"
                + message.text
            )
        )

        await save_bot_message(
            telegram_id,
            telegram_id,
            sent_to_client.message_id,
            "client_messages"
        )

        result_text = "✅ Сообщение успешно отправлено клиенту!"

    except Exception as e:
        print(f"Ошибка отправки сообщения клиенту: {e}")

        result_text = (
            "❌ Не удалось отправить сообщение клиенту. "
            "Возможно, клиент заблокировал бота."
        )

    await state.clear()

    await message.answer(
        result_text,
        reply_markup=get_admin_reply_keyboard(message.from_user.id)
    )

def format_order_contact_lines(name, phone, telegram_name, username, telegram_id):
    """Формирует кликабельные контакты в карточке заявки (HTML Telegram)."""
    safe_name = html.escape(str(name or "Без имени"))

    raw_phone = str(phone or "Не указан").strip()
    phone_digits = re.sub(r"[^0-9+]", "", raw_phone)
    if phone_digits and any(ch.isdigit() for ch in phone_digits):
        phone_line = f'<a href="tel:{html.escape(phone_digits, quote=True)}">{html.escape(raw_phone)}</a>'
    else:
        phone_line = html.escape(raw_phone)

    safe_tg_name = html.escape(str(telegram_name or "Не указано"))
    raw_username = str(username or "").strip().lstrip("@")
    if raw_username and re.fullmatch(r"[A-Za-z0-9_]{5,32}", raw_username):
        username_line = f'<a href="https://t.me/{raw_username}">@{html.escape(raw_username)}</a>'
    else:
        username_line = html.escape(str(username or "Не указан"))

    raw_id = str(telegram_id).strip() if telegram_id is not None else ""
    if raw_id.isdigit():
        id_line = f'<a href="tg://user?id={raw_id}">{raw_id}</a>'
    else:
        id_line = "Не привязан"

    return (
        f"👤 Клиент: {safe_name}\n"
        f"📞 Телефон: {phone_line}\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"📱 Telegram: {safe_tg_name}\n"
        f"🔗 Аккаунт: {username_line}\n"
        f"🆔 Telegram ID: {id_line}"
    )


def get_order_keyboard(order_id, status, telegram_id):
    buttons = []

    if status == "Не отработано":
        buttons.append([InlineKeyboardButton(
            text="🔧 Взять в работу", callback_data=f"working_{order_id}"
        )])
    elif status == "В работе":
        buttons.append([
            InlineKeyboardButton(text="↩ В новые", callback_data=f"pending_{order_id}"),
            InlineKeyboardButton(text="✅ Выполнено", callback_data=f"done_{order_id}")
        ])
    else:
        buttons.append([InlineKeyboardButton(
            text="🆕 Вернуть в новые", callback_data=f"pending_{order_id}"
        )])

    buttons.append([
        InlineKeyboardButton(text="✏️ Имя", callback_data=f"edit_name_{order_id}"),
        InlineKeyboardButton(text="📞 Телефон", callback_data=f"edit_phone_{order_id}")
    ])
    buttons.append([InlineKeyboardButton(
        text="📝 Изменить описание", callback_data=f"edit_description_{order_id}"
    )])
    buttons.append([InlineKeyboardButton(
        text="📄 Полное описание", callback_data=f"full_description_{order_id}"
    )])

    # Телефон и username кликабельны прямо в тексте карточки.
    # Имя и Telegram ID оставляем в компактных кнопках копирования:
    # Telegram не умеет копировать произвольный текст простым нажатием.
    buttons.append([
        InlineKeyboardButton(text="📋 Копировать имя", callback_data=f"copy_order_field_name_{order_id}"),
        InlineKeyboardButton(text="🆔 Копировать ID", callback_data=f"copy_order_field_id_{order_id}")
    ])

    if telegram_id is not None:
        buttons.append([
            InlineKeyboardButton(text="📜 История", callback_data=f"history_{telegram_id}"),
            InlineKeyboardButton(text="✉️ Ответить", callback_data=f"reply_{telegram_id}")
        ])
        cursor.execute(
            "SELECT status FROM active_chats WHERE telegram_id = ?",
            (telegram_id,)
        )
        chat_row = cursor.fetchone()
        if chat_row and chat_row[0] == "active":
            buttons.append([
                InlineKeyboardButton(text="💬 Открыть чат", callback_data=f"chat_select_{telegram_id}"),
                InlineKeyboardButton(text="🔴 Завершить", callback_data=f"chat_stop_{telegram_id}")
            ])
        elif chat_row and chat_row[0] == "pending":
            buttons.append([
                InlineKeyboardButton(text="⏳ Ожидает", callback_data=f"chat_select_{telegram_id}"),
                InlineKeyboardButton(text="❌ Отменить запрос", callback_data=f"chat_stop_{telegram_id}")
            ])
        else:
            buttons.append([InlineKeyboardButton(
                text="💬 Начать общение", callback_data=f"chat_start_{telegram_id}"
            )])

    buttons.append([InlineKeyboardButton(
        text="📋 Действия по заявке", callback_data=f"order_activity_{order_id}"
    )])
    buttons.append([InlineKeyboardButton(
        text="🗑 В корзину", callback_data=f"archive_{order_id}"
    )])
    return InlineKeyboardMarkup(inline_keyboard=buttons)



@dp.callback_query(F.data.startswith("copy_order_field_"))
async def copy_order_field(callback: CallbackQuery):
    """Выводит одно поле заявки отдельным сообщением для удобного копирования."""
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    try:
        _, _, _, field_name, order_id_text = callback.data.split("_", 4)
        order_id = int(order_id_text)
    except (ValueError, AttributeError):
        await callback.answer("Некорректная заявка.", show_alert=True)
        return

    fields = {
        "name": ("name", "👤 Имя"),
        "id": ("telegram_id", "🆔 Telegram ID"),
    }
    if field_name not in fields:
        await callback.answer("Неизвестное поле.", show_alert=True)
        return

    column, label = fields[field_name]
    cursor.execute(
        f"SELECT {column}, client_number FROM orders WHERE id = ?",
        (order_id,)
    )
    row = cursor.fetchone()
    if not row:
        await callback.answer("Заявка не найдена.", show_alert=True)
        return

    value, client_number = row
    value = str(value).strip() if value is not None else ""
    if not value or value.lower() in ("не указан", "не указано", "none"):
        await callback.answer("Это поле не заполнено.", show_alert=True)
        return

    await callback.answer("Отправил отдельным сообщением")
    personal_number = client_number if client_number is not None else order_id
    await delete_saved_bot_messages(
        callback.bot, callback.from_user.id,
        callback.message.chat.id, "admin_order_copy"
    )
    sent = await callback.bot.send_message(
        chat_id=callback.message.chat.id,
        text=f"{label} · заявка №{personal_number}:\n<code>{html.escape(value)}</code>",
        parse_mode="HTML"
    )
    await save_bot_message(
        callback.from_user.id, sent.chat.id,
        sent.message_id, "admin_order_copy"
    )


@dp.callback_query(F.data.startswith("order_activity_"))
async def show_order_activity(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    try:
        order_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, AttributeError):
        await callback.answer("Некорректный номер заявки.", show_alert=True)
        return

    cursor.execute(
        "SELECT client_number FROM orders WHERE id = ?",
        (order_id,)
    )
    order = cursor.fetchone()
    if not order:
        await callback.answer("Заявка не найдена.", show_alert=True)
        return

    personal_number = order[0] if order[0] is not None else order_id
    activity = get_order_activity_text(order_id)
    await callback.answer()
    await delete_saved_bot_messages(
        callback.bot, callback.from_user.id,
        callback.message.chat.id, "admin_order_activity"
    )
    sent = await callback.bot.send_message(
        chat_id=callback.message.chat.id,
        text=(
            f"📋 ДЕЙСТВИЯ ПО ЗАЯВКЕ №{personal_number}\n"
            f"━━━━━━━━━━━━━━━━━━\n\n{activity}"
        ),
        reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
            InlineKeyboardButton(
                text="🔄 Обновить",
                callback_data=f"order_activity_{order_id}"
            ),
            InlineKeyboardButton(
                text="✖️ Закрыть",
                callback_data=f"close_order_aux_activity_{order_id}"
            )
        ]])
    )
    await save_bot_message(
        callback.from_user.id, sent.chat.id,
        sent.message_id, "admin_order_activity"
    )


@dp.callback_query(F.data.startswith("full_description_"))
async def show_full_order_description(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return
    try:
        order_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный номер заявки.", show_alert=True)
        return
    cursor.execute(
        "SELECT client_number, description FROM orders WHERE id = ?",
        (order_id,)
    )
    row = cursor.fetchone()
    if not row:
        await callback.answer("Заявка не найдена.", show_alert=True)
        return
    personal_number, description = row
    await callback.answer()
    await delete_saved_bot_messages(
        callback.bot, callback.from_user.id,
        callback.message.chat.id, "admin_order_description"
    )
    sent = await callback.bot.send_message(
        chat_id=callback.message.chat.id,
        text=(
            f"📄 ПОЛНОЕ ОПИСАНИЕ ЗАЯВКИ №{personal_number or order_id}\n"
            f"━━━━━━━━━━━━━━━━━━\n\n"
            f"{description or 'Описание не указано'}"
        ),
        reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
            InlineKeyboardButton(
                text="✖️ Закрыть",
                callback_data=f"close_order_aux_description_{order_id}"
            )
        ]])
    )
    await save_bot_message(
        callback.from_user.id, sent.chat.id,
        sent.message_id, "admin_order_description"
    )




@dp.callback_query(F.data.startswith("close_order_aux_"))
async def close_order_aux_screen(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    parts = callback.data.split("_")
    if len(parts) != 5 or parts[3] not in ("activity", "description"):
        await callback.answer("Некорректная команда.", show_alert=True)
        return

    message_type = (
        "admin_order_activity"
        if parts[3] == "activity"
        else "admin_order_description"
    )
    await callback.answer()
    try:
        await callback.message.delete()
    except Exception:
        pass
    cursor.execute(
        """DELETE FROM bot_messages
           WHERE telegram_id = ? AND chat_id = ? AND message_id = ?
             AND message_type = ?""",
        (callback.from_user.id, callback.message.chat.id,
         callback.message.message_id, message_type)
    )
    db.commit()


def track_chat_session_message(session_id, chat_id, message_id):
    if not session_id or not chat_id or not message_id:
        return
    cursor.execute(
        "INSERT OR IGNORE INTO chat_session_messages (session_id, chat_id, message_id) VALUES (?, ?, ?)",
        (session_id, chat_id, message_id)
    )
    db.commit()


def save_conversation_message(telegram_id, admin_id, role, message_text, session_id=None):
    """Сохраняет только фактическое сообщение внутри активной сессии."""
    if session_id is None:
        cursor.execute(
            "SELECT session_id FROM active_chats WHERE telegram_id=? AND admin_id=? AND status='active'",
            (telegram_id, admin_id)
        )
        found = cursor.fetchone()
        session_id = found[0] if found else None
    if not session_id:
        return False
    cursor.execute(
        "INSERT INTO chat_history (telegram_id, role, message, date, session_id, admin_id, is_conversation) VALUES (?, ?, ?, ?, ?, ?, 1)",
        (telegram_id, role, message_text, datetime.now().strftime("%d.%m.%Y %H:%M"), session_id, admin_id)
    )
    db.commit()
    return True


def get_chat_history_text(telegram_id, limit=20, session_id=None):
    cursor.execute(
        """
        SELECT role, message, date
        FROM chat_history
        WHERE telegram_id = ? AND is_conversation = 1
          AND (? IS NULL OR session_id = ?)
        ORDER BY id DESC
        LIMIT ?
        """,
        (telegram_id, session_id, session_id, limit)
    )
    rows = cursor.fetchall()

    if not rows:
        return None

    lines = ["📜 <b>ИСТОРИЯ ОБЩЕНИЯ</b>", f"Клиент ID: {telegram_id}", "━━━━━━━━━━━━━━━━━━"]
    for role, message_text, date in reversed(rows):
        role_label = {
            "client": "👤 Клиент",
            "admin": "🛠 Администратор",
            "user": "👤 Клиент",
        }.get(str(role).lower(), str(role or "Сообщение"))
        body = html.escape((message_text or "[пустое сообщение]").strip())
        # Не даём одному длинному сообщению вытеснить всю историю.
        if len(body) > 900:
            body = body[:897] + "…"
        lines.append(f"\n{html.escape(date or 'Дата не указана')} · {html.escape(role_label)}\n{body}\n──────────────────")

    result = "\n".join(lines)
    if len(result) > 3900:
        result = "… ранняя часть истории скрыта …\n\n" + result[-3800:]
    return result


async def show_client_chat_list(message_or_callback, admin_id, page=0):
    """Показывает только текущие чаты. Завершённые остаются в истории, но не засоряют список."""
    chat_id = message_or_callback.message.chat.id if isinstance(message_or_callback, CallbackQuery) else message_or_callback.chat.id
    for stale_type in ("admin_orders", "admin_logs", "admin_history", "admin_stats", "admin_help", "admin_downloads"):
        await delete_saved_bot_messages(message_or_callback.bot, admin_id, chat_id, stale_type)
    page = max(0, page)
    page_size = 15

    cursor.execute(
        """
        SELECT telegram_id
        FROM active_chats
        WHERE admin_id = ? AND status IN ('active', 'pending')
        ORDER BY CASE status WHEN 'active' THEN 0 ELSE 1 END, started_at DESC
        LIMIT ? OFFSET ?
        """,
        (admin_id, page_size + 1, page * page_size)
    )
    client_ids = [row[0] for row in cursor.fetchall()]
    has_next = len(client_ids) > page_size
    client_ids = client_ids[:page_size]

    if not client_ids:
        text_value = (
            "💬 ТЕКУЩИЕ ПЕРЕПИСКИ\n\n"
            "Сейчас нет активных чатов и запросов на общение.\n\n"
            "Завершённые диалоги не отображаются здесь — их история сохранена "
            "и доступна из карточки заявки или через поиск клиента."
        )
        rows = []
    else:
        text_value = (
            "💬 ТЕКУЩИЕ ПЕРЕПИСКИ\n\n"
            "Здесь отображаются только активные чаты и ожидание подтверждения.\n"
            "Поиск клиента: /findclient имя, телефон или номер заявки"
        )
        rows = []
        for client_id in client_ids:
            cursor.execute(
                """
                SELECT name, client_number
                FROM orders
                WHERE telegram_id = ?
                ORDER BY id DESC
                LIMIT 1
                """,
                (client_id,)
            )
            client_info = cursor.fetchone()
            client_name = client_info[0] if client_info and client_info[0] else "Клиент"
            client_number = client_info[1] if client_info else None

            cursor.execute(
                "SELECT status FROM active_chats WHERE telegram_id = ? AND admin_id = ?",
                (client_id, admin_id)
            )
            chat_row = cursor.fetchone()
            if not chat_row:
                continue
            status_text = "🟢 Активный" if chat_row[0] == "active" else "🟡 Ожидает подтверждения"
            number_text = f" · заявка №{client_number}" if client_number else ""
            text_value += f"\n\n{client_name}{number_text}\n{status_text}"
            rows.append([
                InlineKeyboardButton(
                    text=f"👤 {client_name[:22]}",
                    callback_data=f"chat_select_{client_id}"
                ),
                InlineKeyboardButton(
                    text="📜 История",
                    callback_data=f"history_{client_id}"
                )
            ])

    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(text="⬅️ Назад", callback_data=f"chat_list_{page - 1}"))
    if has_next:
        nav.append(InlineKeyboardButton(text="Вперёд ➡️", callback_data=f"chat_list_{page + 1}"))
    if nav:
        rows.append(nav)
    rows.append([InlineKeyboardButton(text="⬅️ В админ-панель", callback_data="admin_home")])
    markup = InlineKeyboardMarkup(inline_keyboard=rows)

    if isinstance(message_or_callback, CallbackQuery):
        current_message_id = message_or_callback.message.message_id
        # Удаляем предыдущие экраны переписок, но сохраняем сообщение,
        # которое сейчас редактируем.
        await delete_saved_bot_messages(
            message_or_callback.bot,
            admin_id,
            message_or_callback.message.chat.id,
            "admin_chat_ui",
            exclude_message_id=current_message_id
        )
        try:
            await message_or_callback.message.edit_text(
                text_value, reply_markup=markup
            )
            sent = message_or_callback.message
        except Exception:
            sent = await message_or_callback.message.answer(
                text_value, reply_markup=markup
            )
        await save_bot_message(admin_id, sent.chat.id, sent.message_id, "admin_chat_ui")
        await message_or_callback.answer()
    else:
        await delete_saved_bot_messages(
            message_or_callback.bot,
            admin_id,
            message_or_callback.chat.id,
            "admin_chat_ui"
        )
        sent = await message_or_callback.answer(
            text_value, reply_markup=markup
        )
        await save_bot_message(admin_id, sent.chat.id, sent.message_id, "admin_chat_ui")


@dp.message(Command("deleteclient"))
async def delete_client_command(message: Message):
    """Запрос подтверждения полного удаления данных клиента из БД. Только владелец."""
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Команда доступна только владельцу бота.")
        return

    parts = (message.text or "").split(maxsplit=1)
    if len(parts) < 2 or not parts[1].strip().isdigit():
        await message.answer(
            "Укажи Telegram ID клиента.\n"
            "Пример: /deleteclient 123456789\n\n"
            "Удаление затронет все заявки, историю переписки и связанные записи бота."
        )
        return

    client_id = int(parts[1].strip())

    if client_id in ADMIN_IDS:
        await message.answer("❌ Нельзя удалить аккаунт администратора этой командой.")
        return

    cursor.execute("SELECT COUNT(*) FROM orders WHERE telegram_id = ?", (client_id,))
    orders_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM chat_history WHERE telegram_id = ?", (client_id,))
    history_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM active_chats WHERE telegram_id = ?", (client_id,))
    active_count = cursor.fetchone()[0]

    if not (orders_count or history_count or active_count):
        await message.answer("Клиент с таким Telegram ID не найден в базе данных.")
        return

    cursor.execute(
        "SELECT name, phone FROM orders WHERE telegram_id = ? ORDER BY id DESC LIMIT 1",
        (client_id,)
    )
    info = cursor.fetchone()
    client_name = info[0] if info and info[0] else "Не указано"
    client_phone = info[1] if info and info[1] else "Не указан"

    keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(
            text="🗑 Да, удалить все данные",
            callback_data=f"delete_client_confirm_{client_id}"
        )],
        [InlineKeyboardButton(
            text="↩️ Отмена",
            callback_data=f"delete_client_cancel_{client_id}"
        )]
    ])

    await message.answer(
        "⚠️ ПОДТВЕРЖДЕНИЕ УДАЛЕНИЯ КЛИЕНТА\n\n"
        f"Имя: {client_name}\n"
        f"Телефон: {client_phone}\n"
        f"Telegram ID: {client_id}\n\n"
        f"Будет удалено:\n"
        f"• Заявок: {orders_count}\n"
        f"• Сообщений истории: {history_count} (будут сохранены)\n"
        f"• Активных/ожидающих чатов: {active_count}\n"
        "• Связанные служебные записи и состояние диалога\n\n"
        "История переписки и архив разговоров сохраняются. Удаляются заявки и текущие служебные данные, но не сам Telegram-аккаунт клиента.",
        reply_markup=keyboard
    )


@dp.callback_query(F.data.regexp(r"^delete_client_cancel_\d+$"))
async def cancel_delete_client(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await callback.answer("⛔ Только владелец может управлять удалением клиентов.", show_alert=True)
        return
    try:
        await callback.message.edit_text("↩️ Удаление клиента отменено.")
    except Exception:
        pass
    await callback.answer("Отменено")


@dp.callback_query(F.data.regexp(r"^delete_client_confirm_\d+$"))
async def confirm_delete_client(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await callback.answer("⛔ Только владелец может удалять клиентов.", show_alert=True)
        return

    try:
        client_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, AttributeError):
        await callback.answer("Некорректный ID клиента!", show_alert=True)
        return

    if client_id in ADMIN_IDS:
        await callback.answer("Нельзя удалить аккаунт администратора!", show_alert=True)
        return

    await callback.answer("Удаляю данные клиента...")

    try:
        # Сохраняем ID заявок, чтобы удалить относящиеся к ним записи журнала.
        cursor.execute("SELECT id FROM orders WHERE telegram_id = ?", (client_id,))
        order_ids = [row[0] for row in cursor.fetchall()]

        cursor.execute("DELETE FROM orders WHERE telegram_id = ?", (client_id,))
        deleted_orders = cursor.rowcount
        # Историю переписок и сессии не удаляем даже при очистке карточки клиента.
        deleted_history = 0
        cursor.execute("DELETE FROM active_chats WHERE telegram_id = ?", (client_id,))
        cursor.execute("DELETE FROM admin_chat_selection WHERE telegram_id = ?", (client_id,))
        cursor.execute("DELETE FROM bot_messages WHERE telegram_id = ?", (client_id,))
        cursor.execute("DELETE FROM admin_modes WHERE telegram_id = ?", (client_id,))
        cursor.execute("DELETE FROM blocked_clients WHERE telegram_id = ?", (client_id,))

        if order_ids:
            placeholders = ",".join("?" for _ in order_ids)
            cursor.execute(
                f"DELETE FROM admin_logs WHERE order_id IN ({placeholders})",
                order_ids
            )

        # FSM-ключ хранится как JSON: [bot_id, chat_id, user_id, ...].
        # Удаляем только состояния, относящиеся к этому клиенту.
        cursor.execute("SELECT storage_key FROM fsm_storage")
        fsm_keys_to_delete = []
        for (storage_key,) in cursor.fetchall():
            try:
                key_data = json.loads(storage_key)
                if len(key_data) >= 3 and (key_data[1] == client_id or key_data[2] == client_id):
                    fsm_keys_to_delete.append(storage_key)
            except (TypeError, ValueError, json.JSONDecodeError):
                continue

        if fsm_keys_to_delete:
            placeholders = ",".join("?" for _ in fsm_keys_to_delete)
            cursor.execute(
                f"DELETE FROM fsm_storage WHERE storage_key IN ({placeholders})",
                fsm_keys_to_delete
            )

        db.commit()

        try:
            await callback.message.edit_text(
                "✅ ДАННЫЕ КЛИЕНТА УДАЛЕНЫ\n\n"
                f"Telegram ID: {client_id}\n"
                f"Удалено заявок: {deleted_orders}\n"
                f"Удалено записей истории: {deleted_history}\n"
                "Связанные чаты, служебные записи и состояние диалога очищены.\n\n"
                "Сам Telegram-аккаунт клиента не затронут."
            )
        except Exception:
            await callback.message.answer(
                "✅ Данные клиента удалены. "
                f"Telegram ID: {client_id}. Заявок: {deleted_orders}, "
                f"записей истории: {deleted_history}."
            )

    except Exception as e:
        db.rollback()
        print(f"Ошибка удаления клиента {client_id}: {e}")
        try:
            await callback.message.answer(
                "❌ Не удалось полностью удалить данные клиента. "
                "Изменения базы отменены. Проверь журнал ошибок."
            )
        except Exception:
            pass


@dp.message(Command("blockclient"))
async def block_client_command(message: Message):
    """Блокирует клиенту доступ к боту, не удаляя заявки и историю. Только владелец."""
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Команда доступна только владельцу бота.")
        return

    parts = (message.text or "").split(maxsplit=2)
    if len(parts) < 2 or not parts[1].isdigit():
        await message.answer(
            "Укажи Telegram ID клиента. Можно добавить причину.\n\n"
            "Пример: /blockclient 123456789 Нарушение правил"
        )
        return

    client_id = int(parts[1])
    reason = parts[2].strip() if len(parts) > 2 else "Не указана"

    if client_id == OWNER_ID or client_id in ADMIN_IDS:
        await message.answer("❌ Нельзя блокировать владельца или администратора бота.")
        return

    cursor.execute("SELECT reason FROM blocked_clients WHERE telegram_id = ?", (client_id,))
    existing = cursor.fetchone()
    if existing:
        await message.answer(
            f"ℹ️ Клиент {client_id} уже заблокирован.\nПричина: {existing[0] or 'Не указана'}\n\n"
            f"Для разблокировки используй /unblockclient {client_id}"
        )
        return

    # Уведомляем клиента до включения блокировки (если Telegram позволяет).
    try:
        await message.bot.send_message(
            chat_id=client_id,
            text=(
                "⛔ ДОСТУП К БОТУ ОГРАНИЧЕН\n\n"
                "Администратор ограничил возможность пользоваться ботом.\n"
                f"Причина: {reason}"
            )
        )
    except Exception as e:
        print(f"Не удалось отправить уведомление о блокировке клиенту {client_id}: {e}")

    try:
        cursor.execute(
            "INSERT INTO blocked_clients (telegram_id, reason, blocked_at, blocked_by) VALUES (?, ?, ?, ?)",
            (client_id, reason, datetime.now().strftime("%d.%m.%Y %H:%M"), OWNER_ID)
        )
        # Завершаем текущие/ожидающие чаты, но сохраняем заявки и переписку.
        cursor.execute("DELETE FROM active_chats WHERE telegram_id = ?", (client_id,))
        cursor.execute("DELETE FROM admin_chat_selection WHERE telegram_id = ?", (client_id,))

        # Сбрасываем FSM клиента, чтобы после разблокировки не продолжился старый ввод.
        cursor.execute("SELECT storage_key FROM fsm_storage")
        keys_to_delete = []
        for (storage_key,) in cursor.fetchall():
            try:
                key_data = json.loads(storage_key)
                if len(key_data) >= 3 and (key_data[1] == client_id or key_data[2] == client_id):
                    keys_to_delete.append(storage_key)
            except (TypeError, ValueError, json.JSONDecodeError):
                continue
        if keys_to_delete:
            placeholders = ",".join("?" for _ in keys_to_delete)
            cursor.execute(
                f"DELETE FROM fsm_storage WHERE storage_key IN ({placeholders})",
                keys_to_delete
            )
        db.commit()
    except Exception as e:
        db.rollback()
        print(f"Ошибка блокировки клиента {client_id}: {e}")
        await message.answer("❌ Не удалось заблокировать клиента. Изменения базы отменены.")
        return

    await message.answer(
        "🚫 КЛИЕНТ ЗАБЛОКИРОВАН\n\n"
        f"Telegram ID: {client_id}\n"
        f"Причина: {reason}\n\n"
        "Заявки и история переписки сохранены. Для отмены блокировки используй "
        f"/unblockclient {client_id}."
    )


@dp.message(Command("unblockclient"))
async def unblock_client_command(message: Message):
    """Снимает блокировку клиента. Только владелец."""
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Команда доступна только владельцу бота.")
        return

    parts = (message.text or "").split(maxsplit=1)
    if len(parts) < 2 or not parts[1].strip().isdigit():
        await message.answer("Укажи Telegram ID клиента.\nПример: /unblockclient 123456789")
        return

    client_id = int(parts[1].strip())
    cursor.execute("DELETE FROM blocked_clients WHERE telegram_id = ?", (client_id,))
    removed = cursor.rowcount
    db.commit()

    if not removed:
        await message.answer("ℹ️ Этот клиент не находится в списке заблокированных.")
        return

    try:
        await message.bot.send_message(
            chat_id=client_id,
            text="✅ Доступ к боту восстановлен. Теперь вы снова можете им пользоваться."
        )
    except Exception as e:
        print(f"Не удалось уведомить клиента {client_id} о разблокировке: {e}")

    await message.answer(f"✅ Клиент {client_id} разблокирован.")


@dp.message(Command("blockedclients"))
async def blocked_clients_command(message: Message):
    """Показывает список заблокированных клиентов. Только владелец."""
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Команда доступна только владельцу бота.")
        return

    cursor.execute(
        "SELECT telegram_id, reason, blocked_at FROM blocked_clients ORDER BY blocked_at DESC"
    )
    rows = cursor.fetchall()
    if not rows:
        await message.answer("📋 Список заблокированных клиентов пуст.")
        return

    lines = ["🚫 ЗАБЛОКИРОВАННЫЕ КЛИЕНТЫ\n"]
    for client_id, reason, blocked_at in rows:
        lines.append(
            f"\nID: {client_id}\nПричина: {reason or 'Не указана'}\nДата: {blocked_at or '—'}\n"
            f"Разблокировать: /unblockclient {client_id}\n"
        )
    await message.answer("".join(lines)[:4000])


# ==========================
# ПАНЕЛЬ И ПОМОЩЬ ВЛАДЕЛЬЦА
# ==========================

def owner_panel_markup(user_id=None):
    # Разделы остаются компактными кнопками под сообщением панели.
    # Управление составом владельцев доступно только главному владельцу.
    rows = [
        # Общие рабочие разделы администратора доступны и владельцу прямо здесь.
        [InlineKeyboardButton(text="📋 Все заявки", callback_data="admin_nav:orders"),
         InlineKeyboardButton(text="🆕 Новые", callback_data="admin_nav:new")],
        [InlineKeyboardButton(text="🔧 В работе", callback_data="admin_nav:working"),
         InlineKeyboardButton(text="✅ Выполненные", callback_data="admin_nav:done")],
        [InlineKeyboardButton(text="💬 Переписки", callback_data="admin_nav:chats"),
         InlineKeyboardButton(text="📊 Статистика", callback_data="admin_nav:stats")],
        [InlineKeyboardButton(text="📄 Предложения", callback_data="admin_nav:offers"),
         InlineKeyboardButton(text="🗑 Корзина", callback_data="admin_nav:trash")],
        [InlineKeyboardButton(text="💳 Оплаты клиентов", callback_data="admin_nav:payments")],
        [InlineKeyboardButton(text="📥 Заявки Excel", callback_data="admin_nav:export_orders"),
         InlineKeyboardButton(text="📥 Журнал Excel", callback_data="admin_nav:export_logs")],
        [
            InlineKeyboardButton(text="👥 Клиенты", callback_data="owner_clients"),
            InlineKeyboardButton(text="🚫 Блокировки", callback_data="owner_blocks")
        ],
        [
            InlineKeyboardButton(text="🛡 Администраторы", callback_data="owner_admins"),
            InlineKeyboardButton(text="📊 Статистика", callback_data="owner_stats")
        ],
        [
            InlineKeyboardButton(text="📄 Предложения", callback_data="owner_offers"),
            InlineKeyboardButton(text="💳 Оплаты", callback_data="owner_payments")
        ],
        [InlineKeyboardButton(text="📜 Журнал действий", callback_data="owner_logs")],
        [InlineKeyboardButton(text="📥 Заявки Excel", callback_data="owner_export_orders"),
         InlineKeyboardButton(text="📥 Журнал Excel", callback_data="owner_export_logs")],
        [InlineKeyboardButton(text="💳 Оплаты Excel", callback_data="owner_export_payments")]
    ]
    if user_id is not None and is_primary_owner(user_id):
        rows.append([InlineKeyboardButton(text="👑 Управление владельцами", callback_data="owner_owners")])
        rows.append([InlineKeyboardButton(text="🧹 Сброс дополнительных прав", callback_data="owner_roles_reset_start")])
    rows.append([InlineKeyboardButton(text="❓ Помощь владельца", callback_data="owner_help")])
    rows.append([
        InlineKeyboardButton(text="🛠 Админ-панель", callback_data="owner_to_admin"),
        InlineKeyboardButton(text="👤 Клиентское меню", callback_data="owner_to_client")
    ])
    return InlineKeyboardMarkup(inline_keyboard=rows)


def owner_back_markup():
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="⬅️ В панель владельца", callback_data="owner_home")]
    ])


async def safe_owner_callback_answer(callback, text=None, show_alert=False):
    """Подтверждает callback, не прерывая действие из-за просроченного запроса."""
    try:
        if text is None:
            await callback.answer()
        else:
            await callback.answer(text, show_alert=show_alert)
    except TelegramBadRequest as e:
        error_text = str(e).lower()
        if "query is too old" not in error_text and "query id is invalid" not in error_text:
            print(f"Не удалось подтвердить кнопку панели владельца: {e}")


async def update_owner_screen(callback, text_value, reply_markup=None):
    """Обновляет подпись постоянного фото-экрана владельца."""
    current_rows = list(reply_markup.inline_keyboard) if reply_markup else []
    reply_markup = InlineKeyboardMarkup(inline_keyboard=current_rows)
    try:
        if callback.message.photo:
            sent=await callback.message.edit_caption(caption=text_value,reply_markup=reply_markup,parse_mode=ParseMode.HTML)
        else:
            try: await callback.message.delete()
            except Exception: pass
            sent=await send_welcome_photo(callback.bot,callback.message.chat.id,text_value,reply_markup,disable_notification=True)
    except TelegramBadRequest as exc:
        if 'message is not modified' in str(exc).lower(): sent=callback.message
        else:
            print(f'Не удалось обновить панель владельца: {exc}')
            try: await callback.message.delete()
            except Exception: pass
            sent=await send_welcome_photo(callback.bot,callback.message.chat.id,text_value,reply_markup,disable_notification=True)
    except Exception as exc:
        print(f'Ошибка панели владельца: {exc}')
        try: await callback.message.delete()
        except Exception: pass
        sent=await send_welcome_photo(callback.bot,callback.message.chat.id,text_value,reply_markup,disable_notification=True)
    await delete_saved_bot_messages(callback.bot,callback.from_user.id,callback.message.chat.id,'owner_mode',exclude_message_id=sent.message_id)
    await save_bot_message(callback.from_user.id,sent.chat.id,sent.message_id,'owner_mode')
    return sent



async def return_user_to_client_mode(bot, user_id):
    """Снимает старую reply-клавиатуру и показывает обычное клиентское меню."""
    try:
        await show_client_screen(bot, user_id, user_id, CLIENT_HOME_TEXT, client_main_inline())
    except Exception as exc:
        print(f"Не удалось обновить клиентский экран после снятия прав {user_id}: {exc}")
    try:
        service_message = await bot.send_message(
            chat_id=user_id, text="Клиентский режим",
            reply_markup=ReplyKeyboardRemove(), disable_notification=True
        )
        try:
            await service_message.delete()
        except Exception:
            pass
    except Exception as exc:
        print(f"Не удалось убрать старую клавиатуру пользователя {user_id}: {exc}")


async def show_owner_panel(target, edit=False, notice=None):
    text_value=("👑 <b>ПАНЕЛЬ ВЛАДЕЛЬЦА</b>\n\nУправление BotCraft: клиенты, роли, заявки, оплаты и статистика.\n\nВыберите нужный раздел.")
    if notice: text_value += "\n\n"+html.escape(str(notice))
    chat_id=target.chat.id if isinstance(target,Message) else target.message.chat.id
    user_id=target.from_user.id
    await clear_panel_section_messages(target.bot, user_id, chat_id)
    cursor.execute("SELECT message_id FROM bot_messages WHERE telegram_id=? AND chat_id=? AND message_type IN ('admin_mode','owner_mode') ORDER BY id DESC LIMIT 1",(user_id,chat_id))
    row=cursor.fetchone(); sent=None
    if row:
        mid=row[0]
        try:
            await target.bot.edit_message_caption(chat_id=chat_id,message_id=mid,caption=text_value,reply_markup=owner_panel_markup(user_id),parse_mode=ParseMode.HTML)
            sent=PanelMessageRef(mid,chat_id)
        except TelegramBadRequest as exc:
            if 'message is not modified' in str(exc).lower(): sent=PanelMessageRef(mid,chat_id)
            else: print(f'Не удалось переключить панель владельца: {exc}')
        except Exception as exc: print(f'Ошибка панели владельца: {exc}')
        if sent:
            cursor.execute("UPDATE bot_messages SET message_type='owner_mode' WHERE telegram_id=? AND chat_id=? AND message_id=?",(user_id,chat_id,mid))
            cursor.execute("DELETE FROM bot_messages WHERE telegram_id=? AND chat_id=? AND message_type IN ('admin_mode','owner_mode') AND message_id!=?",(user_id,chat_id,mid)); db.commit()
    if sent is None:
        await delete_saved_bot_messages(target.bot,user_id,chat_id,'admin_mode')
        await delete_saved_bot_messages(target.bot,user_id,chat_id,'owner_mode')
        sent=await send_welcome_photo(target.bot,chat_id,text_value,owner_panel_markup(user_id),disable_notification=True)
        await save_bot_message(user_id,chat_id,sent.message_id,'owner_mode')
    await save_bot_message(user_id,chat_id,sent.message_id,'owner_mode')
    if isinstance(target,Message):
        try: await target.delete()
        except Exception: pass
    return sent


@dp.message(F.text == "👑 Панель владельца")
async def owner_panel_button(message: Message):
    if not message.from_user or not is_owner(message.from_user.id):
        return
    try:
        await message.delete()
    except Exception:
        pass
    await show_owner_panel(message)


@dp.message(F.text == "↩️ Админ-панель")
async def owner_return_to_admin_message(message: Message):
    if not message.from_user or not is_owner(message.from_user.id):
        return

    try:
        await message.delete()
    except Exception:
        pass

    # Переключаем то же самое сообщение обратно в админ-панель.
    await refresh_admin_panel(
        message.bot, message.chat.id, message.from_user.id,
        notice="Вы вернулись в обычную админ-панель."
    )


@dp.message(Command("owner"))
async def owner_panel_command(message: Message):
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Эта команда доступна только владельцу бота.")
        return

    # Команда может быть вызвана из клиентского режима. Сначала включаем
    # режим администратора и устанавливаем постоянную клавиатуру владельца.
    cursor.execute(
        """
        INSERT OR REPLACE INTO admin_modes (telegram_id, chat_id, mode)
        VALUES (?, ?, 'admin')
        """,
        (message.from_user.id, message.chat.id)
    )
    db.commit()
    await show_owner_panel(message)


@dp.callback_query(F.data.in_({"owner_to_admin", "admin_to_owner"}))
async def owner_switch_to_admin(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback,"Нет доступа.",show_alert=True); return
    await safe_owner_callback_answer(callback)
    cursor.execute("INSERT OR REPLACE INTO admin_modes (telegram_id,chat_id,mode) VALUES (?,?, 'admin')",(callback.from_user.id,callback.message.chat.id)); db.commit()
    if callback.data == "admin_to_owner":
        # Передаём CallbackQuery, а не его Message: иначе show_owner_panel
        # воспринимает текущее фото панели как командное сообщение и удаляет его.
        await show_owner_panel(callback)
    else:
        await refresh_admin_panel(callback.bot,callback.message.chat.id,callback.from_user.id)


@dp.callback_query(F.data.in_({"owner_to_client", "panel_to_client"}))
async def switch_panel_to_client(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await safe_owner_callback_answer(callback,"Нет доступа.",show_alert=True); return
    await safe_owner_callback_answer(callback); await state.clear()
    await clear_panel_section_messages(callback.bot, callback.from_user.id, callback.message.chat.id)
    await delete_saved_bot_messages(callback.bot,callback.from_user.id,callback.message.chat.id,"admin_mode")
    await delete_saved_bot_messages(callback.bot,callback.from_user.id,callback.message.chat.id,"owner_mode")
    cursor.execute("INSERT OR REPLACE INTO admin_modes (telegram_id,chat_id,mode) VALUES (?,?, 'client')",(callback.from_user.id,callback.message.chat.id)); db.commit()
    await show_client_screen(callback.bot,callback.from_user.id,callback.message.chat.id,CLIENT_HOME_TEXT,client_main_inline())
    try:
        service=await callback.bot.send_message(chat_id=callback.message.chat.id,text="Клиентский режим",reply_markup=admin_client_keyboard,disable_notification=True)
        await service.delete()
    except Exception: pass


@dp.callback_query(F.data == "admin_home")
async def admin_panel_home(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.",show_alert=True); return
    await callback.answer(); await refresh_admin_panel(callback.bot,callback.message.chat.id,callback.from_user.id)


@dp.callback_query(F.data.startswith("admin_nav:"))
async def admin_panel_navigation(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.",show_alert=True); return
    action=callback.data.split(':',1)[1]
    await callback.answer()
    if action == "payments":
        await show_admin_payments(callback)
        return
    if action in {"orders", "new", "working", "done", "trash"}:
        filters={"orders":"/orders","new":"/orders_pending","working":"/orders_working","done":"/orders_done","trash":"/orders_trash"}
        await send_admin_orders_page(callback.bot,callback.message.chat.id,callback.from_user.id,filters[action],0)
        return
    if action == "chats":
        await clear_panel_section_messages(callback.bot, callback.from_user.id, callback.message.chat.id)
        await show_client_chat_list(callback,callback.from_user.id)
        return
    if action in {"export_orders", "export_logs"}:
        export_message = callback.message.model_copy(update={"from_user": callback.from_user})
        if action == "export_orders":
            await export_orders(export_message)
        else:
            await export_logs(export_message)
        return
    if action == "stats":
        counts = {}
        for key, status in (("new", "Не отработано"), ("working", "В работе"), ("done", "Отработано"), ("cancelled", "Отменена")):
            cursor.execute("SELECT COUNT(*) FROM orders WHERE archived=0 AND status=?", (status,))
            counts[key] = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM orders WHERE archived=1")
        trash_count = cursor.fetchone()[0]
        cursor.execute("SELECT COUNT(*) FROM orders")
        total_count = cursor.fetchone()[0]
        rows = [[InlineKeyboardButton(text="⬅️ Админ-панель", callback_data="admin_home")]]
        await callback.message.edit_caption(
            caption=("📊 <b>СТАТИСТИКА ЗАЯВОК</b>\n\n"
                     f"🆕 Новые: {counts['new']}\n🔧 В работе: {counts['working']}\n"
                     f"✅ Выполненные: {counts['done']}\n❌ Отменённые: {counts['cancelled']}\n"
                     f"🗑 В корзине: {trash_count}\n\n📦 Всего заявок: {total_count}"),
            reply_markup=InlineKeyboardMarkup(inline_keyboard=rows), parse_mode=ParseMode.HTML
        )
        return
    if action == "offers":
        await state.clear()
        await state.set_state(OfferCreation.order_id)
        await state.update_data(offer_prompt_message_id=None)
        await show_offer_wizard_step(callback.message, state,
            "📄 <b>Создание предложения</b>\n\nОтправьте номер заявки клиента.\nНапример: <code>125</code>")
        return



@dp.callback_query(F.data == "owner_home")
async def owner_panel_home(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    await show_owner_panel(callback, edit=True)


@dp.callback_query(F.data == "owner_clients")
async def owner_panel_clients(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    cursor.execute("""
        SELECT telegram_id,
               MAX(COALESCE(name, '')),
               MAX(COALESCE(phone, '')),
               COUNT(*)
        FROM orders
        WHERE telegram_id IS NOT NULL
        GROUP BY telegram_id
        ORDER BY MAX(id) DESC
        LIMIT 20
    """)
    rows = cursor.fetchall()
    lines = ["👥 КЛИЕНТЫ (последние 20 по заявкам)\n"]
    if not rows:
        lines.append("Пока нет клиентов с заявками.")
    else:
        for telegram_id, name, phone, count in rows:
            cursor.execute("SELECT 1 FROM blocked_clients WHERE telegram_id = ?", (telegram_id,))
            blocked = cursor.fetchone() is not None
            mark = "🚫" if blocked else "👤"
            lines.append(
                f"\n{mark} {name or 'Без имени'}\n"
                f"ID: {telegram_id}\nТелефон: {phone or '—'}\nЗаявок: {count}\n"
                f"Блокировка: {'Да' if blocked else 'Нет'}\n"
                f"/blockclient {telegram_id} Причина\n"
                f"/deleteclient {telegram_id}\n"
            )
    lines.append("\nДля поиска клиента используй /findclient имя, телефон или ID.")
    text_value = "".join(lines)
    await update_owner_screen(callback, text_value[:4000], owner_back_markup())


@dp.callback_query(F.data == "owner_blocks")
async def owner_panel_blocks(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    cursor.execute("SELECT telegram_id, reason, blocked_at FROM blocked_clients ORDER BY blocked_at DESC LIMIT 30")
    rows = cursor.fetchall()
    lines = ["🚫 ЗАБЛОКИРОВАННЫЕ КЛИЕНТЫ\n"]
    if not rows:
        lines.append("Список заблокированных пуст.")
    else:
        for client_id, reason, blocked_at in rows:
            lines.append(
                f"\nID: {client_id}\nПричина: {reason or 'Не указана'}\nДата: {blocked_at or '—'}\n"
                f"Разблокировать: /unblockclient {client_id}\n"
            )
    lines.append("\nКоманда блокировки: /blockclient ID причина")
    log_markup = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="📥 Скачать журнал Excel", callback_data="owner_export_logs")],
        [InlineKeyboardButton(text="⬅️ В панель владельца", callback_data="owner_home")]
    ])
    await update_owner_screen(callback, "".join(lines)[:4000], log_markup)


@dp.callback_query(F.data == "owner_admins")
async def owner_panel_admins(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    lines = ["🛡 АДМИНИСТРАТОРЫ БОТА\n"]
    for admin_id in ADMIN_IDS:
        role = "👑 Владелец" if is_owner(admin_id) else "Администратор"
        lines.append(f"\n{role}\nTelegram ID: {admin_id}")
    lines.append("\n\nДобавить администратора можно по его числовому Telegram ID. Удалить владельца нельзя.")
    rows = [[InlineKeyboardButton(text="➕ Добавить администратора", callback_data="owner_admin_add")]]
    for admin_id in ADMIN_IDS:
        if not is_owner(admin_id):
            rows.append([InlineKeyboardButton(
                text=f"➖ Удалить {admin_id}",
                callback_data=f"owner_admin_remove_{admin_id}"
            )])
    rows.append([InlineKeyboardButton(text="⬅️ В панель владельца", callback_data="owner_home")])
    await update_owner_screen(
        callback, "".join(lines), InlineKeyboardMarkup(inline_keyboard=rows)
    )


@dp.callback_query(F.data == "owner_admin_add")
async def owner_admin_add_start(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    await state.set_state(OwnerAdminManagement.add_admin_id)
    await state.update_data(manage_owner=False)
    prompt=await callback.message.answer("Отправьте числовой Telegram ID нового администратора. Для отмены — /cancel.")
    await state.update_data(role_prompt_message_id=prompt.message_id,role_prompt_chat_id=prompt.chat.id)


@dp.message(OwnerAdminManagement.add_admin_id)
async def owner_admin_add_save(message: Message, state: FSMContext):
    if not message.from_user or not is_owner(message.from_user.id):
        await state.clear()
        return
    raw_id = (message.text or "").strip()
    state_data = await state.get_data()
    prompt_id=state_data.get("role_prompt_message_id")
    prompt_chat_id=state_data.get("role_prompt_chat_id",message.chat.id)
    manage_owner = bool(state_data.get("manage_owner"))
    try: await message.delete()
    except Exception: pass
    if prompt_id:
        try: await message.bot.delete_message(chat_id=prompt_chat_id,message_id=prompt_id)
        except Exception: pass
    if raw_id.lower() == "/cancel":
        await state.clear()
        await show_owner_panel(message, notice="Добавление отменено.")
        return
    if not raw_id.isdigit() or int(raw_id) <= 0:
        prompt=await message.answer("Нужен только числовой Telegram ID. Попробуйте ещё раз или отправьте /cancel.")
        await state.update_data(role_prompt_message_id=prompt.message_id,role_prompt_chat_id=prompt.chat.id)
        return
    admin_id = int(raw_id)
    if manage_owner:
        if not is_primary_owner(message.from_user.id):
            await state.clear()
            await message.answer("Только главный владелец может добавлять владельцев.")
            return
        if admin_id in OWNER_IDS:
            await state.clear()
            await show_owner_panel(message, notice="Этот пользователь уже является владельцем.")
            return
        now_text = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        cursor.execute("INSERT OR IGNORE INTO bot_owners (telegram_id, added_at, added_by, is_primary) VALUES (?, ?, ?, 0)", (admin_id, now_text, message.from_user.id))
        cursor.execute("INSERT OR IGNORE INTO bot_admins (telegram_id, added_at, added_by) VALUES (?, ?, ?)", (admin_id, now_text, message.from_user.id))
        db.commit()
        OWNER_IDS.append(admin_id)
        OWNER_IDS[:] = sorted(set(OWNER_IDS))
        ADMIN_IDS.append(admin_id)
        ADMIN_IDS[:] = sorted(set(ADMIN_IDS))
        await state.clear()
        try:
            await show_client_screen(message.bot, admin_id, admin_id,
                "👑 <b>Вам предоставлены права дополнительного владельца BotCraft.</b>\n\nТеперь доступна панель владельца.",
                client_main_inline())
        except Exception:
            pass
        log_admin_action(message.from_user, f"Добавил дополнительного владельца {admin_id}")
        await show_owner_panel(message,notice=f"Дополнительный владелец {admin_id} успешно назначен.")
        return
    if admin_id in OWNER_IDS:
        await state.clear()
        await show_owner_panel(message, notice="Этот пользователь уже является владельцем.")
        return
    if admin_id in ADMIN_IDS:
        await state.clear()
        await show_owner_panel(message, notice="Этот пользователь уже является администратором.")
        return
    cursor.execute(
        "INSERT OR IGNORE INTO bot_admins (telegram_id, added_at, added_by) VALUES (?, ?, ?)",
        (admin_id, datetime.now().strftime("%Y-%m-%d %H:%M:%S"), message.from_user.id)
    )
    db.commit()
    ADMIN_IDS.append(admin_id)
    ADMIN_IDS[:] = sorted(set(ADMIN_IDS))
    await state.clear()
    try:
        await show_client_screen(message.bot, admin_id, admin_id,
            "🛡 <b>Вам предоставлены права администратора BotCraft.</b>\n\nТеперь доступна админ-панель.",
            client_main_inline())
    except Exception:
        pass
    log_admin_action(message.from_user, f"Добавил администратора {admin_id}")
    await show_owner_panel(message,notice=f"Администратор {admin_id} успешно назначен.")


@dp.callback_query(F.data.startswith("owner_admin_remove_"))
async def owner_admin_remove(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    try:
        admin_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await safe_owner_callback_answer(callback, "Некорректный ID администратора.", show_alert=True)
        return
    if is_owner(admin_id):
        await safe_owner_callback_answer(callback, "Владельца нельзя удалить из списка администраторов. Используйте раздел владельцев.", show_alert=True)
        return
    if admin_id not in ADMIN_IDS:
        await safe_owner_callback_answer(callback, "Этот пользователь уже не администратор.", show_alert=True)
        return
    cursor.execute("DELETE FROM bot_admins WHERE telegram_id = ?", (admin_id,))
    db.commit()
    ADMIN_IDS[:] = [item for item in ADMIN_IDS if item != admin_id]
    log_admin_action(callback.from_user, f"Удалил администратора {admin_id}")
    try:
        await callback.bot.send_message(admin_id, "ℹ️ Ваши права администратора BotCraft были отозваны.")
    except Exception:
        pass
    await return_user_to_client_mode(callback.bot, admin_id)
    # Перерисовываем раздел с актуальным списком.
    await owner_panel_admins(callback)


@dp.callback_query(F.data == "owner_owners")
async def owner_panel_owners(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    lines = ["👑 ВЛАДЕЛЬЦЫ БОТА\n", f"\nГлавный владелец (из кода): {OWNER_ID} (защищён)"]
    if OWNER_IDS:
        for owner_id in OWNER_IDS:
            lines.append(f"\n\nДополнительный владелец\nTelegram ID: {owner_id}")
    else:
        lines.append("\n\nДополнительных владельцев пока нет.")
    rows = []
    if is_primary_owner(callback.from_user.id):
        rows.append([InlineKeyboardButton(text="➕ Добавить владельца", callback_data="owner_add_start")])
        for owner_id in OWNER_IDS:
            if owner_id != OWNER_ID:
                rows.append([InlineKeyboardButton(text=f"➖ Удалить владельца {owner_id}", callback_data=f"owner_remove_{owner_id}")])
    else:
        lines.append("\n\nДополнительный владелец не может добавлять или удалять владельцев.")
    rows.append([InlineKeyboardButton(text="⬅️ В панель владельца", callback_data="owner_home")])
    await update_owner_screen(callback, "".join(lines), InlineKeyboardMarkup(inline_keyboard=rows))


@dp.callback_query(F.data == "owner_add_start")
async def owner_add_start(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user or not is_primary_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "Только главный владелец может добавлять владельцев.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    await state.set_state(OwnerAdminManagement.add_admin_id)
    await state.update_data(manage_owner=True)
    prompt=await callback.message.answer("Отправьте Telegram ID нового дополнительного владельца. Для отмены — /cancel.")
    await state.update_data(role_prompt_message_id=prompt.message_id,role_prompt_chat_id=prompt.chat.id)


@dp.callback_query(F.data.startswith("owner_remove_"))
async def owner_remove(callback: CallbackQuery):
    if not callback.from_user or not is_primary_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "Только главный владелец может удалять дополнительных владельцев.", show_alert=True)
        return
    try:
        owner_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await safe_owner_callback_answer(callback, "Некорректный ID.", show_alert=True)
        return
    if owner_id == OWNER_ID:
        await safe_owner_callback_answer(callback, "Главного владельца удалить нельзя.", show_alert=True)
        return
    if owner_id not in OWNER_IDS:
        await safe_owner_callback_answer(callback, "Такого владельца нет.", show_alert=True)
        return
    cursor.execute("DELETE FROM bot_owners WHERE telegram_id = ? AND is_primary = 0", (owner_id,))
    cursor.execute("DELETE FROM bot_admins WHERE telegram_id = ?", (owner_id,))
    db.commit()
    OWNER_IDS[:] = [x for x in OWNER_IDS if x != owner_id]
    ADMIN_IDS[:] = [x for x in ADMIN_IDS if x != owner_id]
    log_admin_action(callback.from_user, f"Удалил дополнительного владельца {owner_id}")
    try:
        await callback.bot.send_message(owner_id, "ℹ️ Ваши права владельца BotCraft были отозваны.")
    except Exception:
        pass
    await return_user_to_client_mode(callback.bot, owner_id)
    await owner_panel_owners(callback)


@dp.callback_query(F.data == "owner_roles_reset_start")
async def owner_roles_reset_start(callback: CallbackQuery):
    if not callback.from_user or not is_primary_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "Только главный владелец может выполнять сброс.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="⚠️ Да, удалить все дополнительные права", callback_data="owner_roles_reset_confirm")],
        [InlineKeyboardButton(text="↩️ Отмена", callback_data="owner_home")]
    ])
    await update_owner_screen(
        callback,
        "⚠️ <b>СБРОС ДОПОЛНИТЕЛЬНЫХ ПРАВ</b>\n\n"
        "Будут удалены все дополнительные владельцы и администраторы из базы.\n"
        "Главный владелец из кода останется. Заявки, клиенты, оплаты, отзывы и история не затрагиваются.\n\n"
        "Продолжить?",
        keyboard
    )


@dp.callback_query(F.data == "owner_roles_reset_confirm")
async def owner_roles_reset_confirm(callback: CallbackQuery):
    if not callback.from_user or not is_primary_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "Только главный владелец может выполнять сброс.", show_alert=True)
        return
    await safe_owner_callback_answer(callback, "Дополнительные права сброшены.")
    cursor.execute("SELECT telegram_id FROM bot_admins")
    affected_ids = {int(row[0]) for row in cursor.fetchall()}
    cursor.execute("SELECT telegram_id FROM bot_owners")
    affected_ids.update(int(row[0]) for row in cursor.fetchall())
    cursor.execute("DELETE FROM bot_owners")
    cursor.execute("DELETE FROM bot_admins")
    db.commit()
    OWNER_IDS.clear()
    ADMIN_IDS[:] = [OWNER_ID] if OWNER_ID > 0 else []
    for affected_id in sorted(affected_ids):
        if affected_id == OWNER_ID:
            continue
        try:
            await callback.bot.send_message(
                affected_id,
                "ℹ️ Дополнительные права доступа к BotCraft были сброшены."
            )
        except Exception:
            pass
        await return_user_to_client_mode(callback.bot, affected_id)
    log_admin_action(callback.from_user, "Выполнил сброс всех дополнительных владельцев и администраторов")
    await show_owner_panel(callback, edit=True, notice="Дополнительные владельцы и администраторы удалены. Главный владелец сохранён в коде.")


@dp.callback_query(F.data == "owner_stats")
async def owner_panel_stats(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    cursor.execute("SELECT COUNT(*) FROM orders")
    total_orders = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(DISTINCT telegram_id) FROM orders WHERE telegram_id IS NOT NULL")
    total_clients = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM blocked_clients")
    blocked_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM active_chats WHERE status = 'active'")
    active_count = cursor.fetchone()[0]
    cursor.execute("SELECT COUNT(*) FROM active_chats WHERE status = 'pending'")
    pending_count = cursor.fetchone()[0]
    cursor.execute("SELECT COALESCE(status, 'Не указан'), COUNT(*) FROM orders GROUP BY status ORDER BY COUNT(*) DESC")
    status_rows = cursor.fetchall()
    lines = [
        "📊 СТАТИСТИКА БОТА\n",
        f"\nВсего заявок: {total_orders}",
        f"\nКлиентов с заявками: {total_clients}",
        f"\nЗаблокированных клиентов: {blocked_count}",
        f"\nАктивных чатов: {active_count}",
        f"\nОжидают подтверждения чата: {pending_count}",
        f"\nАдминистраторов: {len(ADMIN_IDS)}",
        "\n\nЗаявки по статусам:"
    ]
    if status_rows:
        for status, count in status_rows:
            lines.append(f"\n• {status}: {count}")
    else:
        lines.append("\n• Пока нет заявок")
    await update_owner_screen(callback, "".join(lines), owner_back_markup())


@dp.callback_query(F.data == "owner_offers")
async def owner_panel_offers(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)

    cursor.execute(
        "SELECT id, order_id, telegram_id, title, price, currency, status, created_at "
        "FROM service_offers ORDER BY id DESC LIMIT 15"
    )
    rows = cursor.fetchall()
    lines = ["📄 ИНДИВИДУАЛЬНЫЕ ПРЕДЛОЖЕНИЯ\n", "Последние 15 предложений\n"]
    if not rows:
        lines.append("Пока предложений нет.\n\nСоздать предложение: кнопка «📄 Создать предложение» в админ-панели или /offer ID_ЗАЯВКИ")
    else:
        status_names = {
            "draft": "Черновик", "sent": "Отправлено",
            "accepted": "Принято клиентом", "declined": "Отклонено",
            "completed": "Выполнено", "cancelled": "Отменено"
        }
        for offer_id, order_id, telegram_id, title, price, currency, status, created_at in rows:
            lines.append(
                f"\n━━━━━━━━━━━━━━━━━━\n"
                f"Предложение №{offer_id} · заявка ID {order_id}\n"
                f"Клиент ID: {telegram_id}\n"
                f"{title or 'Без названия'}\n"
                f"Сумма: {price:,.2f} {currency or 'RUB'}\n"
                f"Статус: {status_names.get(status, status or 'Не указан')}\n"
                f"Дата: {created_at or '—'}"
            )
    lines.append("\n\nСоздание предложения: кнопка «📄 Создать предложение» в админ-панели или /offer ID_ЗАЯВКИ")
    await update_owner_screen(callback, "".join(lines)[:3900], owner_back_markup())


async def show_admin_payments(callback: CallbackQuery):
    """Администратор видит статусы и может запросить проверку у Lava.top; ручное подтверждение запрещено."""
    cursor.execute("""
        SELECT p.id, p.order_id, COALESCE(o.client_number, ''), p.telegram_id,
               p.provider, p.amount, p.currency, p.status, p.provider_payment_id,
               p.created_at
        FROM payments p LEFT JOIN orders o ON o.id=p.order_id
        ORDER BY p.id DESC LIMIT 15
    """)
    rows = cursor.fetchall()
    status_names = {"pending":"⏳ Ожидает оплаты", "succeeded":"✅ Оплачено", "failed":"⚠️ Ошибка", "canceled":"🚫 Отменено", "refunded":"↩️ Возвращено", "creating":"Создаётся счёт", "invoice_error":"Ошибка счёта", "offer_sent":"Ожидает принятия"}
    lines = ["💳 <b>ОПЛАТЫ КЛИЕНТОВ</b>\n\nПоследние 15 платежей. Администратор может проверять статус, но не подтверждать внешние переводы вручную.\n"]
    buttons=[]
    if not rows:
        lines.append("\nПлатежей пока нет.")
    for payment_id, order_id, client_no, tg_id, provider, amount, currency, status, provider_id, created_at in rows:
        lines.append(f"\n━━━━━━━━━━━━━━━━━━\nПлатёж №{payment_id} · заявка №{client_no or order_id}\nКлиент ID: {tg_id}\nСпособ: {html.escape(provider or '—')}\nСумма: {float(amount or 0):,.2f} {html.escape(currency or 'RUB')}\nСтатус: {status_names.get(status, html.escape(status or 'Не указан'))}\nСоздан: {html.escape(created_at or '—')}\nID операции: {html.escape(provider_id or '—')}")
        if status == "pending" and provider == "Lava.top API" and provider_id:
            buttons.append([InlineKeyboardButton(text=f"🔄 Проверить платёж №{payment_id}", callback_data=f"admin_payment_check_{payment_id}")])
        elif status == "pending" and provider == "Внешняя платёжная ссылка":
            lines.append("\nВнешнюю оплату подтверждает только владелец после проверки поступления денег.")
    buttons.append([InlineKeyboardButton(text="🔄 Обновить список", callback_data="admin_payments_refresh")])
    buttons.append([InlineKeyboardButton(text="⬅️ Админ-панель", callback_data="admin_home")])
    try:
        await callback.message.edit_caption(caption="".join(lines)[:3900], parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons))
    except Exception:
        try:
            await callback.message.edit_text("".join(lines)[:3900], parse_mode=ParseMode.HTML, reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons))
        except Exception as exc:
            print(f"Не удалось обновить список оплат администратора: {exc}")


@dp.callback_query(F.data == "admin_payments_refresh")
async def admin_payments_refresh(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.", show_alert=True); return
    await callback.answer("Список обновлён")
    await show_admin_payments(callback)


@dp.callback_query(F.data.startswith("admin_payment_check_"))
async def admin_payment_check(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.", show_alert=True); return
    try:
        payment_id=int(callback.data.rsplit("_",1)[1])
    except (ValueError, IndexError):
        await callback.answer("Некорректный номер платежа.", show_alert=True); return
    cursor.execute("SELECT provider, provider_payment_id, status, order_id, amount, currency FROM payments WHERE id=?", (payment_id,))
    row=cursor.fetchone()
    if not row:
        await callback.answer("Платёж не найден.", show_alert=True); return
    if row[2] == "succeeded":
        await callback.answer("Оплата уже подтверждена ✅", show_alert=True); return
    if row[0] != "Lava.top API" or not row[1]:
        await callback.answer("Для этого способа оплаты автоматическая проверка недоступна. Внешнюю оплату проверяет владелец.", show_alert=True); return
    await callback.answer("Запрашиваю статус у Lava.top…")
    try:
        invoice=await get_lava_invoice(row[1])
        api_status=str(invoice.get("status", "")).strip().upper()
        now=datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        if api_status == "COMPLETED":
            cursor.execute("UPDATE payments SET status='succeeded', raw_status=?, updated_at=?, confirmed_at=? WHERE id=? AND status='pending'", (json.dumps(invoice,ensure_ascii=False)[:4000],now,now,payment_id))
            if cursor.rowcount:
                cursor.execute("INSERT INTO order_events (order_id, actor_id, actor_name, event_type, details, created_at) VALUES (?,?,?,?,?,?)", (row[3],callback.from_user.id,callback.from_user.full_name,"Оплата подтверждена Lava.top при проверке администратором",f"Платёж #{payment_id}; сумма {float(row[4]):.2f} {row[5]}; Invoice ID {row[1]}",now))
                db.commit()
                try: await callback.bot.send_message(OWNER_ID, f"💰 Администратор {html.escape(callback.from_user.full_name)} проверил платёж №{payment_id}: Lava.top подтвердила оплату. Сумма: {float(row[4]):,.2f} {row[5]}.")
                except Exception: pass
                try:
                    cursor.execute("SELECT telegram_id, client_number FROM orders WHERE id=?", (row[3],)); client=cursor.fetchone()
                    if client: await callback.bot.send_message(client[0], f"🎉 Оплата по вашей заявке №{client[1] or row[3]} подтверждена. Спасибо!")
                except Exception as notify_error: print(f"Не удалось уведомить клиента об оплате: {notify_error}")
            await callback.answer("Lava.top подтвердила оплату ✅", show_alert=True)
        elif api_status in {"FAILED", "CANCELLED", "CANCELED"}:
            new_status="failed" if api_status=="FAILED" else "canceled"
            cursor.execute("UPDATE payments SET status=?, raw_status=?, updated_at=? WHERE id=? AND status='pending'", (new_status,json.dumps(invoice,ensure_ascii=False)[:4000],now,payment_id)); db.commit()
            await callback.answer(f"Провайдер сообщил: {new_status}", show_alert=True)
        else:
            cursor.execute("UPDATE payments SET raw_status=?, updated_at=? WHERE id=? AND status='pending'", (json.dumps(invoice,ensure_ascii=False)[:4000],now,payment_id)); db.commit()
            await callback.answer(f"Оплата пока не подтверждена. Статус: {api_status or 'неизвестен'}", show_alert=True)
    except Exception as exc:
        await callback.answer("Не удалось получить статус. Попробуйте позже.", show_alert=True)
        print(f"Ошибка проверки оплаты администратором #{payment_id}: {exc}")
    await show_admin_payments(callback)


@dp.callback_query(F.data == "owner_payments")
async def owner_panel_payments(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)

    cursor.execute(
        "SELECT COUNT(*), "
        "COALESCE(SUM(CASE WHEN status = 'pending' THEN 1 ELSE 0 END), 0), "
        "COALESCE(SUM(CASE WHEN status = 'succeeded' THEN 1 ELSE 0 END), 0), "
        "COALESCE(SUM(CASE WHEN status = 'offer_sent' THEN 1 ELSE 0 END), 0) "
        "FROM payments"
    )
    totals = cursor.fetchone() or (0, 0, 0, 0)
    cursor.execute(
        "SELECT COALESCE(currency, 'RUB'), COALESCE(SUM(amount), 0) "
        "FROM payments WHERE status = 'succeeded' GROUP BY COALESCE(currency, 'RUB') "
        "ORDER BY COALESCE(currency, 'RUB')"
    )
    currency_totals = cursor.fetchall()
    cursor.execute(
        "SELECT id, order_id, telegram_id, provider, amount, currency, status, "
        "provider_payment_id, created_at, confirmed_at "
        "FROM payments ORDER BY id DESC LIMIT 15"
    )
    rows = cursor.fetchall()
    payment_action_rows = []
    lines = [
        "💳 ПЛАТЕЖИ\n",
        f"Всего записей: {totals[0] or 0}\n",
        f"Успешно подтверждено: {totals[2] or 0}\n",
        f"Ожидают оплаты: {totals[1] or 0}\n",
        f"Предложения ожидают принятия: {totals[3] or 0}\n",
        "Подтверждённые суммы по валютам:\n",
    ]
    if currency_totals:
        for currency_code, total_amount in currency_totals:
            lines.append(f"• {float(total_amount or 0):,.2f} {currency_code}\n")
    else:
        lines.append("• Пока нет подтверждённых платежей\n")
    lines.append("\nПоследние 15 платежей:")
    if not rows:
        lines.append("\nПлатежей пока нет.")
    else:
        status_names = {
            "pending": "Ожидает оплаты", "succeeded": "Успешно",
            "canceled": "Отменён", "failed": "Ошибка",
            "refunded": "Возвращён", "creating": "Создаётся счёт", "invoice_error": "Ошибка создания счёта",
            "offer_sent": "Ожидает принятия предложения"
        }
        for payment_id, order_id, telegram_id, provider, amount, currency, status, provider_id, created_at, confirmed_at in rows:
            if status == "pending" and provider == "Внешняя платёжная ссылка":
                payment_action_rows.append([
                    InlineKeyboardButton(
                        text=f"✅ Подтвердить оплату №{payment_id}",
                        callback_data=f"owner_payment_confirm_{payment_id}"
                    )
                ])
            lines.append(
                f"\n━━━━━━━━━━━━━━━━━━\n"
                f"Платёж №{payment_id} · заявка ID {order_id}\n"
                f"Клиент ID: {telegram_id}\n"
                f"Сервис: {provider or '—'}\n"
                f"Сумма: {amount:,.2f} {currency or 'RUB'}\n"
                f"Статус: {status_names.get(status, status or 'Не указан')}\n"
                f"ID операции: {provider_id or '—'}\n"
                f"Создан: {created_at or '—'}\n"
                f"Подтверждён: {confirmed_at or '—'}"
            )
    lines.append("\n\nВажно: переход по платёжной ссылке не подтверждает оплату. Для внешней ссылки владелец может отметить оплату вручную только после проверки поступления денег. Lava.top проверяется автоматически через API.")
    payment_action_rows.append([
        InlineKeyboardButton(text="⬅️ В панель владельца", callback_data="owner_home")
    ])
    payments_markup = InlineKeyboardMarkup(inline_keyboard=payment_action_rows)
    await update_owner_screen(callback, "".join(lines)[:3900], payments_markup)


@dp.callback_query(F.data.startswith("owner_payment_confirm_"))
async def owner_confirm_external_payment(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return

    try:
        payment_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await safe_owner_callback_answer(callback, "Некорректный номер платежа.", show_alert=True)
        return

    cursor.execute(
        "SELECT p.order_id, p.telegram_id, p.amount, p.currency, p.status, p.provider, p.offer_id, o.client_number "
        "FROM payments p LEFT JOIN orders o ON o.id = p.order_id WHERE p.id = ?",
        (payment_id,)
    )
    payment = cursor.fetchone()
    if not payment:
        await safe_owner_callback_answer(callback, "Платёж не найден.", show_alert=True)
        return
    if payment[5] != "Внешняя платёжная ссылка":
        await safe_owner_callback_answer(
            callback,
            "Этот платёж подтверждается платёжным сервисом автоматически.",
            show_alert=True
        )
        return
    if payment[4] != "pending":
        await safe_owner_callback_answer(callback, "Платёж уже обработан.", show_alert=True)
        return

    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cursor.execute(
        "UPDATE payments SET status = 'succeeded', confirmed_at = ?, updated_at = ?, "
        "raw_status = ? WHERE id = ? AND status = 'pending' AND provider = 'Внешняя платёжная ссылка'",
        (now, now, json.dumps({"confirmed_manually_by": OWNER_ID}, ensure_ascii=False), payment_id)
    )
    if not cursor.rowcount:
        db.commit()
        await safe_owner_callback_answer(callback, "Платёж уже был обработан.", show_alert=True)
        return

    cursor.execute(
        "INSERT INTO order_events "
        "(order_id, actor_id, actor_name, event_type, details, created_at) "
        "VALUES (?, ?, ?, ?, ?, ?)",
        (payment[0], OWNER_ID, "Владелец BotCraft", "Оплата подтверждена вручную",
         f"Платёж #{payment_id}; сумма {float(payment[2]):.2f} {payment[3]}; внешняя платёжная ссылка", now)
    )
    db.commit()
    await safe_owner_callback_answer(callback, "Оплата отмечена как полученная.")

    try:
        await callback.bot.send_message(
            payment[1],
            f"🎉 Оплата по вашей заявке №{payment[7] or payment[0]} подтверждена администратором. "
            "Спасибо за заказ BotCraft!"
        )
    except Exception as notify_error:
        print(f"Не удалось уведомить клиента о ручном подтверждении платежа #{payment_id}: {notify_error}")

    await update_owner_screen(
        callback,
        f"✅ Платёж №{payment_id} отмечен как полученный.\n\n"
        f"Заявка ID: {payment[0]}\nСумма: {float(payment[2]):,.2f} {payment[3]}\n"
        "Клиент уведомлён (если Telegram разрешил отправку сообщения).",
        owner_back_markup()
    )


@dp.callback_query(F.data.in_({"owner_export_orders", "owner_export_logs", "owner_export_payments"}))
async def owner_export_callback(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    export_message = callback.message.model_copy(update={"from_user": callback.from_user})
    if callback.data == "owner_export_orders":
        await export_orders(export_message)
    elif callback.data == "owner_export_logs":
        await export_logs(export_message)
    else:
        await export_payments(export_message)
    await show_owner_panel(export_message)


@dp.callback_query(F.data == "owner_logs")
async def owner_panel_logs(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    cursor.execute("SELECT admin_name, admin_id, action, order_id, date FROM admin_logs ORDER BY id DESC LIMIT 25")
    rows = cursor.fetchall()
    lines = ["📜 ЖУРНАЛ ДЕЙСТВИЙ АДМИНИСТРАТОРОВ\n", "Последние 25 записей · новые сверху"]
    if not rows:
        lines.append("\nПока нет записей. Действия, которые уже фиксируются ботом, появятся здесь.")
    else:
        for admin_name, admin_id, action, order_id, date in rows:
            lines.append(
                f"\n━━━━━━━━━━━━━━━━━━\n"
                f"🕒 {date or 'Дата не указана'}\n"
                f"🛡 {admin_name or 'Администратор'}\n"
                f"🆔 ID: {admin_id or '—'}\n"
                f"⚙️ {action or 'Действие'}"
                + (f"\n📋 Заявка ID: {order_id}" if order_id else "")
            )
    lines.append("\n\nПолный журнал: /admin_logs")
    await update_owner_screen(callback, "".join(lines)[:4000], owner_back_markup())


@dp.callback_query(F.data == "owner_help")
async def owner_panel_help_callback(callback: CallbackQuery):
    if not callback.from_user or not is_owner(callback.from_user.id):
        await safe_owner_callback_answer(callback, "⛔ Только владелец бота.", show_alert=True)
        return
    await safe_owner_callback_answer(callback)
    text_value = (
        "❓ ПОМОЩЬ ВЛАДЕЛЬЦУ\n\n"
        "/owner — открыть панель владельца\n"
        "/ownerhelp — эта справка\n\n"
        "👤 КЛИЕНТЫ И ДОСТУП\n"
        "/findclient имя, телефон или ID — найти клиента\n"
        "/blockclient ID причина — заблокировать клиента\n"
        "/unblockclient ID — снять блокировку\n"
        "/blockedclients — список заблокированных\n"
        "/deleteclient ID — запросить удаление всех данных клиента (с подтверждением)\n\n"
        "🛡 ДОСТУП\n"
        "Панель владельца и её разделы доступны только OWNER_ID.\n"
        "Состав администраторов можно менять в разделе «Администраторы» панели владельца.\n\n"
        "Поиск клиента также доступен отдельной кнопкой «🔎 Поиск клиента» в админ-панели.\n\n"
        "Удаление необратимо. Блокировка сохраняет заявки и историю клиента."
    )
    await update_owner_screen(callback, text_value, owner_back_markup())


@dp.message(Command("ownerhelp"))
async def owner_help_command(message: Message):
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Эта команда доступна только владельцу бота.")
        return
    await message.answer(
        "❓ ПОМОЩЬ ВЛАДЕЛЬЦУ\n\n"
        "/owner — открыть панель владельца\n"
        "/ownerhelp — эта справка\n\n"
        "/findclient имя, телефон или ID — найти клиента\n"
        "/blockclient ID причина — заблокировать клиента\n"
        "/unblockclient ID — разблокировать клиента\n"
        "/blockedclients — список заблокированных\n"
        "/deleteclient ID — удалить данные клиента после подтверждения\n\n"
        "Блокировка сохраняет заявки и историю. Удаление необратимо."
    )


@dp.message(Command("findclient"))
async def find_client_for_chat(message: Message):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        return

    parts = message.text.split(maxsplit=1)
    if len(parts) < 2 or not parts[1].strip():
        await message.answer(
            "Укажи имя, телефон, Telegram ID или личный номер заявки.\n"
            "Пример: /findclient Иван"
        )
        return

    term = parts[1].strip()
    pattern = f"%{term}%"
    cursor.execute(
        """
        SELECT DISTINCT telegram_id
        FROM orders
        WHERE telegram_id IS NOT NULL
          AND (
              name LIKE ? OR phone LIKE ? OR telegram_name LIKE ?
              OR telegram_username LIKE ?
              OR CAST(telegram_id AS TEXT) LIKE ?
              OR CAST(client_number AS TEXT) LIKE ?
          )
        ORDER BY telegram_id DESC
        LIMIT 20
        """,
        (pattern, pattern, pattern, pattern, pattern, pattern)
    )
    found_ids = [row[0] for row in cursor.fetchall()]

    # Также ищем клиентов, у которых переписка есть, но заявок нет.
    cursor.execute(
        """
        SELECT DISTINCT telegram_id
        FROM chat_history
        WHERE telegram_id IS NOT NULL
          AND CAST(telegram_id AS TEXT) LIKE ?
        ORDER BY telegram_id DESC
        LIMIT 20
        """,
        (pattern,)
    )
    for row in cursor.fetchall():
        if row[0] not in found_ids:
            found_ids.append(row[0])

    if not found_ids:
        await message.answer("Клиенты по этому запросу не найдены.")
        return

    buttons = []
    lines = ["🔎 РЕЗУЛЬТАТЫ ПОИСКА\n"]
    for client_id in found_ids[:20]:
        cursor.execute(
            "SELECT name, phone, client_number FROM orders WHERE telegram_id = ? ORDER BY id DESC LIMIT 1",
            (client_id,)
        )
        info = cursor.fetchone()
        name = info[0] if info and info[0] else "Клиент"
        phone = info[1] if info and info[1] else "Телефон не указан"
        number = info[2] if info else None
        lines.append(
            f"\n{name} · {phone} · ID {client_id} · заявка №{number if number else '—'}"
        )
        buttons.append([
            InlineKeyboardButton(text=f"👤 {name[:20]}", callback_data=f"chat_select_{client_id}"),
            InlineKeyboardButton(text="📜 История", callback_data=f"history_{client_id}")
        ])

    sent = await message.answer(
        "".join(lines)[:3900],
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons)
    )
    await save_bot_message(
        message.from_user.id, sent.chat.id, sent.message_id, "admin_chat_ui"
    )


@dp.message(F.text == "💬 Переписки с клиентами")
async def admin_chats_button(message: Message):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        return
    await show_client_chat_list(message, message.from_user.id)


@dp.callback_query(F.data.startswith("chat_list_"))
async def admin_chats_page(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа!", show_alert=True)
        return
    try:
        page = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректная страница.", show_alert=True)
        return
    await show_client_chat_list(callback, callback.from_user.id, page)


@dp.callback_query(F.data.startswith("chat_select_"))
async def select_client_chat(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа!", show_alert=True)
        return
    try:
        telegram_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный ID клиента!", show_alert=True)
        return

    admin_id = callback.from_user.id
    cursor.execute(
        "INSERT OR REPLACE INTO admin_chat_selection (admin_id, telegram_id) VALUES (?, ?)",
        (admin_id, telegram_id)
    )
    db.commit()

    cursor.execute(
        "SELECT status FROM active_chats WHERE telegram_id = ? AND admin_id = ?",
        (telegram_id, admin_id)
    )
    chat_row = cursor.fetchone()
    status = chat_row[0] if chat_row else None

    cursor.execute(
        "SELECT name, phone, client_number FROM orders WHERE telegram_id = ? ORDER BY id DESC LIMIT 1",
        (telegram_id,)
    )
    client_info = cursor.fetchone()
    name = client_info[0] if client_info and client_info[0] else "Не указано"
    phone = client_info[1] if client_info and client_info[1] else "Не указан"
    client_number = client_info[2] if client_info else None

    if status == "active":
        status_text = "🟢 Чат активен"
    elif status == "pending":
        status_text = "🟡 Ожидаем подтверждения клиента"
    else:
        status_text = "⚪ Активного чата нет. История сохранена"

    text_value = (
        "👤 КЛИЕНТ\n"
        f"{name} · заявка №{client_number if client_number else '—'}\n"
        f"📞 {phone}\n"
        f"ID: {telegram_id}\n\n"
        f"{status_text}"
    )
    buttons = [[InlineKeyboardButton(text="📜 История", callback_data=f"history_{telegram_id}")]]
    if status == "active":
        buttons.append([InlineKeyboardButton(text="🔴 Завершить общение", callback_data=f"chat_stop_{telegram_id}")])
    elif status == "pending":
        buttons.append([InlineKeyboardButton(text="❌ Отменить запрос", callback_data=f"chat_stop_{telegram_id}")])
    else:
        buttons.append([InlineKeyboardButton(text="💬 Начать общение", callback_data=f"chat_start_{telegram_id}")])
    buttons.append([InlineKeyboardButton(text="↩️ К списку переписок", callback_data="chat_list_0")])

    await delete_saved_bot_messages(
        callback.bot, admin_id, callback.message.chat.id, "admin_chat_ui",
        exclude_message_id=callback.message.message_id
    )
    try:
        await callback.message.edit_text(
            text_value,
            reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
        )
        sent = callback.message
    except Exception:
        sent = await callback.message.answer(
            text_value,
            reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
        )
    await save_bot_message(admin_id, sent.chat.id, sent.message_id, "admin_chat_ui")
    await callback.answer("Клиент выбран")


@dp.callback_query(F.data.regexp(r"^chat_start_\d+$"))
async def start_client_chat(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    try:
        telegram_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный ID клиента!", show_alert=True)
        return

    admin_id = callback.from_user.id
    cursor.execute(
        "SELECT admin_id, status FROM active_chats WHERE telegram_id = ?",
        (telegram_id,)
    )
    existing = cursor.fetchone()
    if existing:
        if existing[0] != admin_id:
            await callback.answer(
                "С этим клиентом уже общается другой администратор.",
                show_alert=True
            )
        elif existing[1] == "pending":
            await callback.answer(
                "Клиент уже получил запрос и пока не подтвердил чат.",
                show_alert=True
            )
        else:
            await callback.answer("Чат с этим клиентом уже активен.", show_alert=True)
        return

    confirm_keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(
            text="✅ Да, начать чат",
            callback_data=f"chat_start_confirm_{telegram_id}"
        )],
        [InlineKeyboardButton(
            text="↩️ Нет, отмена",
            callback_data=f"chat_start_cancel_{telegram_id}"
        )]
    ])

    await callback.answer()
    prompt_message = await callback.message.answer(
        "⚠️ Подтвердите начало общения с этим клиентом.\n\n"
        "Клиент получит предложение начать чат только после вашего подтверждения.",
        reply_markup=confirm_keyboard
    )
    await save_bot_message(
        admin_id, prompt_message.chat.id, prompt_message.message_id, "admin_chat_ui"
    )


@dp.callback_query(F.data.startswith("chat_start_cancel_"))
async def cancel_start_client_chat(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return
    await callback.answer("Начало общения отменено. Клиент не уведомлялся.")
    cursor.execute(
        "DELETE FROM admin_chat_selection WHERE admin_id = ? AND telegram_id = ?",
        (callback.from_user.id, int(callback.data.rsplit("_", 1)[1]))
    )
    db.commit()
    await delete_saved_bot_messages(
        callback.bot, callback.from_user.id, callback.message.chat.id, "admin_chat_ui"
    )
    try:
        await callback.message.delete()
    except Exception:
        pass
    await show_client_chat_list(callback.message, callback.from_user.id)


@dp.callback_query(F.data.startswith("chat_start_confirm_"))
async def confirm_start_client_chat(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    try:
        telegram_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный ID клиента!", show_alert=True)
        return

    admin_id = callback.from_user.id
    cursor.execute(
        "SELECT admin_id, status FROM active_chats WHERE telegram_id = ?",
        (telegram_id,)
    )
    existing = cursor.fetchone()
    if existing:
        if existing[0] != admin_id:
            await callback.answer(
                "С этим клиентом уже общается другой администратор.",
                show_alert=True
            )
        elif existing[1] == "pending":
            await callback.answer("Запрос этому клиенту уже отправлен.", show_alert=True)
        else:
            await callback.answer("Чат с этим клиентом уже активен.", show_alert=True)
        return

    started_at = datetime.now().strftime("%d.%m.%Y %H:%M")
    cursor.execute(
        "INSERT INTO active_chats (telegram_id, admin_id, started_at, status) "
        "VALUES (?, ?, ?, 'pending')",
        (telegram_id, admin_id, started_at)
    )
    db.commit()
    log_admin_action_for_client(
        callback.from_user,
        f"Отправил клиенту запрос на начало чата (Telegram ID {telegram_id})",
        telegram_id
    )

    accept_keyboard = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(
            text="💬 Начать чат",
            callback_data=f"chat_accept_{telegram_id}"
        )
    ]])
    try:
        await callback.bot.send_message(
            chat_id=telegram_id,
            text=(
                "💬 Администратор предлагает начать общение. "
                "Нажмите кнопку ниже, чтобы подтвердить начало чата."
            ),
            reply_markup=accept_keyboard
        )
    except Exception as e:
        cursor.execute(
            "DELETE FROM active_chats WHERE telegram_id = ? AND admin_id = ?",
            (telegram_id, admin_id)
        )
        cursor.execute(
            "DELETE FROM admin_chat_selection WHERE admin_id = ? AND telegram_id = ?",
            (admin_id, telegram_id)
        )
        db.commit()
        await delete_saved_bot_messages(
            callback.bot, admin_id, callback.message.chat.id, "admin_chat_ui"
        )
        try:
            await callback.message.delete()
        except Exception:
            pass
        try:
            await callback.answer(
                "Не удалось отправить запрос клиенту.", show_alert=True
            )
        except Exception:
            pass
        panel = await refresh_admin_panel(
            callback.bot, callback.message.chat.id, admin_id
        )
        await save_bot_message(admin_id, panel.chat.id, panel.message_id, "admin_mode")
        print(f"Не удалось отправить запрос чата клиенту {telegram_id}: {e}")
        return

    await delete_saved_bot_messages(
        callback.bot, admin_id, callback.message.chat.id, "admin_chat_ui"
    )
    try:
        await callback.message.delete()
    except Exception:
        pass
    panel = await refresh_admin_panel(
        callback.bot, callback.message.chat.id, admin_id
    )
    await save_bot_message(admin_id, panel.chat.id, panel.message_id, "admin_mode")
    try:
        await callback.answer("Запрос отправлен клиенту. Ожидаем подтверждения.")
    except Exception:
        pass


@dp.callback_query(F.data.startswith("chat_accept_"))
async def accept_client_chat(callback: CallbackQuery):
    if not callback.from_user:
        await callback.answer("Не удалось определить пользователя.", show_alert=True)
        return
    try:
        telegram_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный запрос.", show_alert=True)
        return
    if callback.from_user.id != telegram_id:
        await callback.answer("Эта кнопка предназначена другому клиенту.", show_alert=True)
        return

    cursor.execute(
        "SELECT admin_id, status FROM active_chats WHERE telegram_id = ?",
        (telegram_id,)
    )
    row = cursor.fetchone()
    if not row or row[1] != "pending":
        await callback.answer("Запрос уже отменён или обработан.", show_alert=True)
        return

    admin_id = row[0]
    _session_started = datetime.now().strftime("%d.%m.%Y %H:%M")
    cursor.execute(
        "INSERT INTO chat_sessions (telegram_id, admin_id, started_at, status) VALUES (?, ?, ?, 'active')",
        (telegram_id, admin_id, _session_started)
    )
    _session_id = cursor.lastrowid
    cursor.execute(
        "UPDATE active_chats SET status = 'active', started_at = ?, session_id = ? WHERE telegram_id = ?",
        (_session_started, _session_id, telegram_id)
    )
    db.commit()

    await callback.message.edit_text("✅ Вы подтвердили начало общения. Можете написать сообщение администратору.")
    await callback.answer("Чат начат!")
    try:
        admin_notice = await callback.bot.send_message(
            chat_id=admin_id,
            text="🟢 Клиент подтвердил начало чата.",
            reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
                InlineKeyboardButton(text="Открыть чат", callback_data=f"chat_select_{telegram_id}")
            ]])
        )
        await save_bot_message(
            admin_id, admin_notice.chat.id, admin_notice.message_id, "admin_chat_ui"
        )
    except Exception as e:
        print(f"Не удалось уведомить администратора {admin_id} о подтверждении чата: {e}")


@dp.callback_query(F.data.regexp(r"^chat_stop_\d+$"))
async def stop_client_chat(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    try:
        telegram_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный ID клиента!", show_alert=True)
        return

    cursor.execute(
        "SELECT status FROM active_chats WHERE telegram_id = ? AND admin_id = ?",
        (telegram_id, callback.from_user.id)
    )
    row = cursor.fetchone()
    if not row:
        await callback.answer("Чат уже закрыт или не найден.", show_alert=True)
        return

    if row[0] == "pending":
        confirm_keyboard = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(
                text="❌ Да, отменить запрос",
                callback_data=f"chat_stop_notify_{telegram_id}"
            )],
            [InlineKeyboardButton(
                text="↩️ Нет, оставить",
                callback_data=f"chat_stop_cancel_{telegram_id}"
            )]
        ])
        prompt = "Отменить запрос на начало общения? Клиент будет уведомлён об отмене."
    else:
        confirm_keyboard = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(
                text="🔴 Завершить и уведомить клиента",
                callback_data=f"chat_stop_notify_{telegram_id}"
            )],
            [InlineKeyboardButton(
                text="🔕 Завершить без уведомления",
                callback_data=f"chat_stop_silent_{telegram_id}"
            )],
            [InlineKeyboardButton(
                text="↩️ Не завершать",
                callback_data=f"chat_stop_cancel_{telegram_id}"
            )]
        ])
        prompt = "⚠️ Выберите, как завершить общение с клиентом:"

    await callback.answer()
    try:
        await callback.message.edit_text(prompt, reply_markup=confirm_keyboard)
    except Exception:
        sent = await callback.message.answer(prompt, reply_markup=confirm_keyboard)
        await save_bot_message(callback.from_user.id, sent.chat.id, sent.message_id, "admin_chat_ui")


@dp.callback_query(F.data.startswith("chat_stop_cancel_"))
async def cancel_stop_client_chat(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return
    await callback.answer("Общение продолжается")
    await delete_saved_bot_messages(
        callback.bot, callback.from_user.id, callback.message.chat.id, "admin_chat_ui"
    )
    try:
        await callback.message.delete()
    except Exception:
        pass
    await show_client_chat_list(callback.message, callback.from_user.id)


@dp.callback_query(F.data.startswith("chat_stop_notify_"))
async def finish_client_chat_with_notification(callback: CallbackQuery):
    await finish_client_chat(callback, notify_client=True)


@dp.callback_query(F.data.startswith("chat_stop_silent_"))
async def finish_client_chat_without_notification(callback: CallbackQuery):
    await finish_client_chat(callback, notify_client=False)


async def finish_client_chat(callback: CallbackQuery, notify_client: bool):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    try:
        telegram_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.answer("Некорректный ID клиента!", show_alert=True)
        return

    admin_id = callback.from_user.id
    cursor.execute(
        "SELECT status FROM active_chats WHERE telegram_id = ? AND admin_id = ?",
        (telegram_id, admin_id)
    )
    row = cursor.fetchone()
    if not row:
        await callback.answer("Чат уже закрыт или не найден.", show_alert=True)
        return

    chat_status = row[0]

    cursor.execute(
        "SELECT session_id FROM active_chats WHERE telegram_id=? AND admin_id=?",
        (telegram_id, admin_id)
    )
    _session_row = cursor.fetchone()
    if chat_status == "active" and _session_row and _session_row[0]:
        _closing_session_id = _session_row[0]
        cursor.execute(
            "UPDATE chat_sessions SET ended_at=?, status='closed' WHERE id=? AND status='active'",
            (datetime.now().strftime("%d.%m.%Y %H:%M"), _closing_session_id)
        )
        cursor.execute("SELECT chat_id, message_id FROM chat_session_messages WHERE session_id=?", (_closing_session_id,))
        _visible_session_messages = cursor.fetchall()
        for _visible_chat_id, _visible_message_id in _visible_session_messages:
            try:
                await callback.bot.delete_message(chat_id=_visible_chat_id, message_id=_visible_message_id)
            except Exception as _delete_error:
                if "message to delete not found" not in str(_delete_error).lower():
                    print(f"Не удалось удалить сообщение завершённого чата: {_delete_error}")
        cursor.execute("DELETE FROM chat_session_messages WHERE session_id=?", (_closing_session_id,))

    cursor.execute(
        "DELETE FROM active_chats WHERE telegram_id = ? AND admin_id = ?",
        (telegram_id, admin_id)
    )
    cursor.execute(
        "DELETE FROM admin_chat_selection WHERE admin_id = ? AND telegram_id = ?",
        (admin_id, telegram_id)
    )
    db.commit()
    log_admin_action_for_client(
        callback.from_user,
        f"Завершил переписку с клиентом (Telegram ID {telegram_id})",
        telegram_id
    )

    notification_sent = False
    if notify_client:
        if chat_status == "pending":
            client_notice = "❌ Администратор отменил запрос на начало общения."
        else:
            client_notice = (
                "🔴 Общение с администратором завершено. "
                "История переписки сохранена."
            )
        try:
            await callback.bot.send_message(
                chat_id=telegram_id,
                text=client_notice
            )
            notification_sent = True
        except Exception as e:
            print(
                f"Не удалось уведомить клиента {telegram_id} "
                f"о завершении чата: {e}"
            )

    if chat_status == "pending":
        admin_result = (
            "❌ Запрос отменён, клиент уведомлён."
            if notification_sent
            else "❌ Запрос отменён. Уведомление клиенту не доставлено."
        )
    elif not notify_client:
        admin_result = "🔕 Общение завершено без уведомления клиента. История переписки сохранена."
    elif notification_sent:
        admin_result = "🔴 Общение завершено. Клиент уведомлён. История переписки сохранена."
    else:
        admin_result = "🔴 Общение завершено, но уведомление клиенту не доставлено. История переписки сохранена."

    try:
        await callback.answer(admin_result[:190])
    except Exception:
        pass

    # Убираем карточку клиента, подтверждения и старые статусы переписки.
    await delete_saved_bot_messages(
        callback.bot, admin_id, callback.message.chat.id, "admin_chat_ui"
    )
    try:
        await callback.message.delete()
    except Exception:
        pass
    cursor.execute(
        "DELETE FROM bot_messages WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
        (admin_id, callback.message.chat.id, callback.message.message_id)
    )
    db.commit()

    # После закрытия чата возвращаем основную клавиатуру и сохраняем ID панели,
    # чтобы её можно было корректно удалить/обновить при следующем переходе.
    try:
        panel = await refresh_admin_panel(
            callback.bot, callback.message.chat.id, admin_id
        )
        await save_bot_message(
            admin_id, panel.chat.id, panel.message_id, "admin_mode"
        )
    except Exception as e:
        print(f"Не удалось восстановить админ-панель {admin_id}: {e}")
        try:
            fallback_panel = await callback.bot.send_message(
                chat_id=callback.message.chat.id,
                text="🛠 Админ-панель:",
                reply_markup=get_admin_reply_keyboard(admin_id),
                disable_notification=True
            )
            await save_bot_message(
                admin_id, fallback_panel.chat.id,
                fallback_panel.message_id, "admin_mode"
            )
        except Exception as panel_error:
            print(f"Повторно не удалось показать админ-панель: {panel_error}")



@dp.callback_query(F.data.startswith("edit_phone_"))
async def edit_phone_start(
    callback: CallbackQuery,
    state: FSMContext
):
    try:
        await callback.answer()
    except Exception:
        pass

    if callback.from_user.id not in ADMIN_IDS:
        await callback.message.answer("У тебя нет доступа!")
        return

    try:
        order_id = int(callback.data.split("_")[2])
    except (ValueError, IndexError):
        await callback.message.answer("Некорректный номер заявки!")
        return

    cursor.execute(
        "SELECT id FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.message.answer("Заявка не найдена!")
        return

    await state.update_data(
        edit_order_id=order_id,
        card_message_id=callback.message.message_id,
        card_chat_id=callback.message.chat.id,
        card_text=callback.message.text
    )

    await state.set_state(Order.edit_phone)

    cancel_keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="❌ Отменить редактирование",
                    callback_data="cancel_edit"
                )
            ]
        ]
    )

    await callback.message.answer(
        f"✏️ Редактирование телефона заявки №{order_id}\n\n"
        "Введи новый номер телефона:",
        reply_markup=cancel_keyboard
    )


@dp.callback_query(F.data == "cancel_edit")
async def cancel_edit(callback: CallbackQuery, state: FSMContext):

    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    await state.clear()

    try:
        await callback.message.delete()
    except Exception as e:
        print(f"Не удалось удалить сообщение редактирования: {e}")

    await callback.answer("Редактирование отменено!")

def get_trash_keyboard(order_id):
    buttons = [
        [
            InlineKeyboardButton(
                text="♻️ Восстановить",
                callback_data=f"restore_{order_id}"
            )
        ],
        [
            InlineKeyboardButton(
                text="🗑 Удалить навсегда",
                callback_data=f"delete_{order_id}"
            )
        ]
    ]
    return InlineKeyboardMarkup(inline_keyboard=buttons)


@dp.callback_query(F.data.startswith("edit_name_"))
async def edit_name_start(
    callback: CallbackQuery,
    state: FSMContext
):
    try:
        await callback.answer()
    except Exception:
        pass

    if callback.from_user.id not in ADMIN_IDS:
        await callback.message.answer("У тебя нет доступа!")
        return

    try:
        order_id = int(callback.data.split("_")[2])
    except (ValueError, IndexError):
        await callback.message.answer("Некорректный номер заявки!")
        return

    cursor.execute(
        "SELECT id FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.message.answer("Заявка не найдена!")
        return

    await state.update_data(
        edit_order_id=order_id,
        card_message_id=callback.message.message_id,
        card_chat_id=callback.message.chat.id,
        card_text=callback.message.text
    )

    await state.set_state(Order.edit_name)

    cancel_keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="❌ Отменить редактирование",
                    callback_data="cancel_edit"
                )
            ]
        ]
    )

    await callback.message.answer(
        f"✏️ Редактирование имени заявки №{order_id}\n\n"
        "Введи новое имя клиента:",
        reply_markup=cancel_keyboard
    )

@dp.callback_query(F.data.startswith("edit_description_"))
async def edit_description_start(
    callback: CallbackQuery,
    state: FSMContext
):
    # Сразу подтверждаем нажатие кнопки
    try:
        await callback.answer()
    except Exception:
        pass

    if callback.from_user.id not in ADMIN_IDS:
        await callback.message.answer("У тебя нет доступа!")
        return

    try:
        order_id = int(callback.data.split("_")[2])
    except (ValueError, IndexError):
        await callback.message.answer("Некорректный номер заявки!")
        return

    cursor.execute(
        "SELECT id FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.message.answer("Заявка не найдена!")
        return

    await state.update_data(
        edit_order_id=order_id,
        card_message_id=callback.message.message_id,
        card_chat_id=callback.message.chat.id,
        card_text=callback.message.text
    )

    await state.set_state(Order.edit_description)

    cancel_keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="❌ Отменить редактирование",
                    callback_data="cancel_edit"
                )
            ]
        ]
    )

    await callback.message.answer(
        f"✏️ Редактирование заказа №{order_id}\n\n"
        "Введи новое описание заказа:",
        reply_markup=cancel_keyboard
    )

@dp.message(Order.description)
async def order_description(message: Message, state: FSMContext):
    data = await state.get_data()
    last_message_id = data.get("last_bot_message_id")
    description = (message.text or "").strip()
    if len(description) < 5:
        error_text = "❌ Слишком короткое описание.\nРасскажите подробнее, какой Telegram-бот вам нужен."
    elif len(description) > 1000:
        error_text = "❌ Описание слишком длинное.\nМаксимум 1000 символов. Сократите текст."
    else:
        error_text = None
    await _delete_input_message(message)
    if error_text:
        await edit_fsm_prompt(message, state, error_text)
        return

    await state.update_data(description=description)
    data = await state.get_data()

    user = message.from_user
    telegram_name = user.full_name
    telegram_username = f"@{user.username}" if user.username else "Не указан"
    telegram_id = user.id

    # Получаем следующий личный номер заявки клиента
    cursor.execute(
        """
        SELECT COALESCE(MAX(client_number), 0) + 1
        FROM orders
        WHERE telegram_id = ?
        """,
        (telegram_id,)
    )

    client_number = cursor.fetchone()[0]

    cursor.execute(
        """INSERT INTO orders
        (name, phone, description, date, telegram_name,
         telegram_username, telegram_id, status, client_number, service_type)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
        (
            data["name"],
            data["phone"],
            data["description"],
            datetime.now().strftime("%d.%m.%Y %H:%M"),
            telegram_name,
            telegram_username,
            telegram_id,
            "Не отработано",
            client_number,
            data.get("service_type", "Не указано")
        )
    )

    db.commit()

    # Общий ID для управления заявкой администратором
    order_id = cursor.lastrowid

    for admin_id in ADMIN_IDS:
        try:
            await message.bot.send_message(
                chat_id=admin_id,
                text=(
                    "НОВАЯ ЗАЯВКА!\n\n"
                    f"Номер заявки: {order_id}\n"
                    f"Личный номер клиента: {client_number}\n"
                    f"Имя клиента: {data['name']}\n"
                    f"Телефон: {data['phone']}\n"
                    f"Тип услуги: {data.get('service_type', 'Не указано')}\n"
                    f"Описание: {data['description']}\n\n"
                    "ДАННЫЕ TELEGRAM:\n"
                    f"Имя: {telegram_name}\n"
                    f"Username: {telegram_username}\n"
                    f"Telegram ID: {telegram_id}\n\n"
                    "Статус: Не отработано"
                ),
                reply_markup=get_order_keyboard(
                    order_id, "Не отработано", telegram_id
                )
            )

        except Exception as e:
            print(
                f"Ошибка отправки заявки №{order_id} "
                f"администратору {admin_id}: {e}"
            )

    await state.clear()

    # После отправки заявки возвращаем единый экран клиента с рабочими кнопками.
    # Сама заявка доступна в разделе «Мои заявки», поэтому отдельная карточка
    # подтверждения не оставляет лишнее сообщение в переписке.
    confirmation_text = (
        "✅ <b>ЗАЯВКА ПРИНЯТА!</b>\n\n"
        f"📋 Ваш номер заявки: №{client_number}\n"
        "Мы скоро с вами свяжемся.\n\n"
        "Вы можете продолжить пользоваться меню ниже."
    )
    await delete_saved_bot_messages(message.bot, telegram_id, message.chat.id, "startup_fsm")
    if telegram_id in ADMIN_IDS:
        cursor.execute(
            "SELECT message_type FROM bot_messages WHERE telegram_id = ? AND chat_id = ? "
            "AND message_type IN ('owner_mode', 'admin_mode') ORDER BY id DESC LIMIT 1",
            (telegram_id, message.chat.id)
        )
        active_panel = cursor.fetchone()
        if active_panel and active_panel[0] == "owner_mode":
            await show_owner_panel(message, notice="Заявка отправлена. Вы вернулись в панель владельца.")
        elif active_panel and active_panel[0] == "admin_mode":
            await refresh_admin_panel(message.bot, message.chat.id, telegram_id,
                                      notice="Заявка отправлена. Вы вернулись в админ-панель.")
        else:
            await show_client_screen(
                message.bot, telegram_id, message.chat.id,
                confirmation_text, client_main_inline()
            )
    else:
        await show_client_screen(
            message.bot, telegram_id, message.chat.id,
            confirmation_text, client_main_inline()
        )


@dp.callback_query(F.data.startswith("reply_"))
async def reply_to_client(callback: CallbackQuery, state: FSMContext):

    try:
        await callback.answer()
    except Exception:
        pass

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.message.answer("У тебя нет доступа!")
        return

    try:
        telegram_id = int(callback.data.split("_")[1])
    except (ValueError, IndexError):
        await callback.message.answer("Некорректный ID клиента!")
        return

    await state.update_data(reply_telegram_id=telegram_id)
    await state.set_state(Order.reply)

    prompt_message = await callback.message.answer(
        "✉️ Напиши сообщение, которое нужно отправить клиенту:",
        reply_markup=cancel_keyboard
    )

    await state.update_data(
        last_bot_message_id=prompt_message.message_id
    )

@dp.callback_query(F.data.startswith("cancel_") & F.data.regexp(r"^cancel_\d+$"))
async def cancel_order(callback: CallbackQuery):

    if not callback.from_user:
        await callback.answer(
            "Не удалось определить пользователя!",
            show_alert=True
        )
        return

    order_id = int(callback.data.split("_")[1])

    cursor.execute(
        """
        SELECT status, archived, telegram_id, client_number
        FROM orders
        WHERE id = ?
        """,
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    status, archived, telegram_id, client_number = result

    if telegram_id is None or telegram_id != callback.from_user.id:
        await callback.answer(
            "Это не ваша заявка!",
            show_alert=True
        )
        return

    if status != "Не отработано" or archived == 1:
        await callback.answer(
            "Эту заявку уже нельзя отменить.",
            show_alert=True
        )
        return

    cursor.execute(
        "UPDATE orders SET status = ? WHERE id = ?",
        ("Отменена", order_id)
    )
    db.commit()

    cursor.execute(
        """
        INSERT INTO admin_logs
        (admin_id, admin_name, action, order_id, date)
        VALUES (?, ?, ?, ?, ?)
        """,
        (
            callback.from_user.id,
            callback.from_user.full_name,
            "Клиент отменил заявку",
            order_id,
            datetime.now().strftime("%d.%m.%Y %H:%M")
        )
    )
    db.commit()

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="📚 История заявок",
                    callback_data="my_orders_history"
                )
            ],
            [
                InlineKeyboardButton(
                    text="📋 Мои заявки",
                    callback_data="my_orders_sections"
                )
            ],
            [
                InlineKeyboardButton(
                    text="🏠 Главное меню",
                    callback_data="my_orders_back"
                )
            ]
        ]
    )
    if callback.from_user.id in ADMIN_IDS:
        keyboard.inline_keyboard.append([
            InlineKeyboardButton(text="🔐 Админ-панель", callback_data="client_nav:admin")
        ])

    await safe_edit_client_message(
        callback,
        f"❌ Ваша заявка №{client_number} отменена.\n\nВы можете вернуться в меню или посмотреть свои заявки.",
        reply_markup=keyboard,
        parse_mode=ParseMode.HTML
    )

    await callback.answer("Заявка отменена!")



def client_edit_fields_keyboard(order_id: int):
    return InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="✏️ Изменить имя", callback_data=f"client_field_name_{order_id}")],
        [InlineKeyboardButton(text="📞 Изменить телефон", callback_data=f"client_field_phone_{order_id}")],
        [InlineKeyboardButton(text="📝 Изменить описание", callback_data=f"client_field_description_{order_id}")],
        [InlineKeyboardButton(text="↩️ Назад к заявке", callback_data=f"client_edit_back_order_{order_id}")]
    ])

@dp.callback_query(
    F.data.startswith("client_edit_") & (F.data != "client_edit_cancel")
)
async def client_edit_order(callback: CallbackQuery, state: FSMContext):

    try:
        await callback.answer()
    except Exception:
        pass

    parts = callback.data.split("_")

    try:
        order_id = int(parts[2])
    except (ValueError, IndexError):
        await callback.message.answer("Некорректный номер заявки!")
        return

    telegram_id = callback.from_user.id

    cursor.execute(
        """
        SELECT name, phone, description, status, archived
        FROM orders
        WHERE id = ? AND telegram_id = ?
        """,
        (order_id, telegram_id)
    )

    result = cursor.fetchone()

    if not result:
        await callback.message.answer("Заявка не найдена!")
        return

    name, phone, description, status, archived = result

    if status != "Не отработано" or archived == 1:
        await callback.message.answer(
            "Редактирование недоступно. Заявка уже принята в работу."
        )
        return

    await state.clear()
    await state.update_data(client_edit_order_id=order_id, client_edit_message_id=callback.message.message_id)
    await callback.message.edit_reply_markup(reply_markup=client_edit_fields_keyboard(order_id))


@dp.callback_query(F.data.startswith("client_field_"))
async def client_edit_field(callback: CallbackQuery, state: FSMContext):

    try:
        await callback.answer()
    except Exception:
        pass

    parts = callback.data.split("_")

    try:
        field = parts[2]
        order_id = int(parts[3])
    except (ValueError, IndexError):
        await callback.message.answer("Некорректные данные!")
        return

    telegram_id = callback.from_user.id

    cursor.execute(
        """
        SELECT status, archived
        FROM orders
        WHERE id = ? AND telegram_id = ?
        """,
        (order_id, telegram_id)
    )

    result = cursor.fetchone()

    if not result:
        await callback.message.answer("Заявка не найдена!")
        return

    status, archived = result

    if status != "Не отработано" or archived == 1:
        await callback.message.answer(
            "Редактирование уже недоступно!"
        )
        return

    if field == "name":
        new_state = Order.client_edit_name
        prompt = "✏️ Введите новое имя:"

    elif field == "phone":
        new_state = Order.client_edit_phone
        prompt = "📞 Введите новый номер телефона:"

    elif field == "description":
        new_state = Order.client_edit_description
        prompt = "📝 Введите новое описание заявки:"

    else:
        await callback.message.answer("Неизвестное поле!")
        return

    await state.set_state(new_state)

    await state.update_data(
        client_edit_order_id=order_id,
        client_edit_message_id=callback.message.message_id
    )

    await callback.message.edit_reply_markup(
        reply_markup=None
    )

    await delete_saved_bot_messages(
        callback.bot,
        telegram_id,
        callback.message.chat.id,
        "client_edit_messages"
    )

    cancel_keyboard = InlineKeyboardMarkup(inline_keyboard=[
        [InlineKeyboardButton(text="↩️ Назад к выбору поля", callback_data=f"client_edit_back_fields_{order_id}")],
        [InlineKeyboardButton(text="❌ Отменить редактирование", callback_data="client_edit_cancel")]
    ])

    sent_message = await callback.message.answer(
        prompt,
        reply_markup=cancel_keyboard
    )

    await save_bot_message(
        telegram_id,
        callback.message.chat.id,
        sent_message.message_id,
        "client_edit_messages"
    )
    await state.update_data(client_edit_prompt_message_id=sent_message.message_id)

@dp.callback_query(F.data.startswith("client_edit_back_fields_"))
async def client_edit_back_fields(callback: CallbackQuery, state: FSMContext):
    try:
        order_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await callback.answer("Некорректная заявка", show_alert=True)
        return
    cursor.execute("SELECT id FROM orders WHERE id = ? AND telegram_id = ? AND status = 'Не отработано' AND archived = 0",
                   (order_id, callback.from_user.id))
    if not cursor.fetchone():
        await state.clear()
        await callback.answer("Заявка уже недоступна для редактирования", show_alert=True)
        return
    data = await state.get_data()
    order_card_id = data.get("client_edit_message_id")
    prompt_id = data.get("client_edit_prompt_message_id") or callback.message.message_id
    try:
        await callback.bot.delete_message(callback.message.chat.id, prompt_id)
    except Exception:
        pass
    await delete_saved_bot_messages(callback.bot, callback.from_user.id, callback.message.chat.id, "client_edit_messages")
    await state.clear()
    await state.update_data(client_edit_order_id=order_id, client_edit_message_id=order_card_id)
    if order_card_id:
        try:
            await callback.bot.edit_message_reply_markup(chat_id=callback.message.chat.id, message_id=order_card_id,
                reply_markup=client_edit_fields_keyboard(order_id))
        except Exception as exc:
            print(f"Не удалось вернуть выбор полей заявки: {exc}")
    await callback.answer("Выберите, что изменить")


@dp.callback_query(F.data.startswith("client_edit_back_order_"))
async def client_edit_back_order(callback: CallbackQuery, state: FSMContext):
    try:
        order_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await callback.answer("Некорректная заявка", show_alert=True)
        return
    await state.clear()
    cursor.execute("SELECT name, phone, description, status, client_number FROM orders WHERE id = ? AND telegram_id = ?",
                   (order_id, callback.from_user.id))
    row = cursor.fetchone()
    if not row:
        await callback.answer("Заявка не найдена", show_alert=True)
        return
    name, phone, description, status, client_number = row
    text_value = (f"📋 <b>Заявка №{client_number}</b>\n\n👤 Имя: {html.escape(name)}\n"
                  f"📞 Телефон: {html.escape(phone)}\n\n📝 Описание:\n{html.escape(description)}\n\n📌 Статус: {html.escape(status)}")
    markup = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="✏️ Редактировать заявку", callback_data=f"client_edit_{order_id}")],
        [InlineKeyboardButton(text="❌ Отменить заявку", callback_data=f"cancel_{order_id}")]])
    await callback.message.edit_text(text_value, reply_markup=markup, parse_mode=ParseMode.HTML)
    await callback.answer("Возвращаю к заявке")


@dp.callback_query(F.data == "client_edit_cancel")
async def client_edit_cancel(callback: CallbackQuery, state: FSMContext):

    data = await state.get_data()

    order_id = data.get("client_edit_order_id")
    thanks_message_id = data.get("client_edit_message_id")

    telegram_id = callback.from_user.id
    chat_id = callback.message.chat.id

    # Проверяем, что заявка принадлежит клиенту
    if order_id:
        cursor.execute(
            """
            SELECT id
            FROM orders
            WHERE id = ? AND telegram_id = ?
            """,
            (order_id, telegram_id)
        )

        if not cursor.fetchone():
            await state.clear()
            await callback.answer(
                "Заявка не найдена!",
                show_alert=True
            )
            return

    await callback.answer("Редактирование отменено!")

    # Возвращаем кнопку редактирования под карточкой заявки
    if order_id and thanks_message_id:

        edit_keyboard = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text="✏️ Редактировать заявку",
                        callback_data=f"client_edit_{order_id}"
                    )
                ]
                ,
                [
                    InlineKeyboardButton(
                        text="❌ Отменить заявку",
                        callback_data=f"cancel_{order_id}"
                    )
                ]
            ]
        )

        try:
            await callback.bot.edit_message_reply_markup(
                chat_id=chat_id,
                message_id=thanks_message_id,
                reply_markup=edit_keyboard
            )
        except Exception as e:
            print(
                f"Не удалось вернуть кнопку редактирования: {e}"
            )

    await delete_saved_bot_messages(
        callback.bot,
        telegram_id,
        chat_id,
        "client_edit_messages"
    )

    await state.clear()
    try:
        await callback.message.delete()
    except Exception:
        pass


async def save_client_edit(message: Message, state: FSMContext, field: str):

    new_value = (message.text or "").strip()

    if not new_value:
        sent_message = await message.answer(
            "❌ Значение не может быть пустым.",
            reply_markup=keyboard
        )
        await save_bot_message(
            message.from_user.id,
            message.chat.id,
            sent_message.message_id,
            "client_edit_messages"
        )
        return

    if field == "name" and len(new_value) > 100:
        error_text = "❌ Имя слишком длинное. Максимум 100 символов."

    elif field == "phone" and len(new_value) > 30:
        error_text = "❌ Номер телефона слишком длинный."

    elif field == "description" and len(new_value) < 5:
        error_text = "❌ Описание слишком короткое. Минимум 5 символов."

    elif field == "description" and len(new_value) > 1000:
        error_text = "❌ Описание слишком длинное. Максимум 1000 символов."

    else:
        error_text = None

    if error_text:
        sent_message = await message.answer(
            error_text,
            reply_markup=keyboard
        )
        await save_bot_message(
            message.from_user.id,
            message.chat.id,
            sent_message.message_id,
            "client_edit_messages"
        )
        return

    data = await state.get_data()

    order_id = data.get("client_edit_order_id")
    thanks_message_id = data.get("client_edit_message_id")

    telegram_id = message.from_user.id
    chat_id = message.chat.id

    columns = {
        "name": "name",
        "phone": "phone",
        "description": "description"
    }

    if field not in columns or not order_id:
        await state.clear()
        return

    column = columns[field]

    # Обновляем данные только если заявка ещё не принята в работу
    cursor.execute(
        f"""
        UPDATE orders
        SET {column} = ?
        WHERE id = ?
        AND telegram_id = ?
        AND status = 'Не отработано'
        AND archived = 0
        """,
        (new_value, order_id, telegram_id)
    )

    db.commit()

    # Если заявка уже принята администратором, изменение не сохраняется
    if cursor.rowcount == 0:

        await state.clear()

        await delete_saved_bot_messages(
            message.bot,
            telegram_id,
            chat_id,
            "client_edit_messages"
        )

        sent_message = await message.answer(
            "❌ Заявку уже приняли в работу. "
            "Изменение данных не сохранено.",
            reply_markup=keyboard
        )

        await save_bot_message(
            telegram_id,
            chat_id,
            sent_message.message_id,
            "client_edit_messages"
        )
        return

    cursor.execute(
        """
        SELECT name, phone, description, status, client_number
        FROM orders
        WHERE id = ? AND telegram_id = ?
        """,
        (order_id, telegram_id)
    )

    order = cursor.fetchone()

    if order and thanks_message_id:

        name, phone, description, status, client_number = order

        client_order_text = (
            "✅ ВАША ЗАЯВКА ПРИНЯТА!\n\n"
            f"📋 Номер вашей заявки: №{client_number}\n\n"
            f"👤 Имя: {name}\n"
            f"📞 Телефон: {phone}\n\n"
            f"📝 Описание:\n{description}\n\n"
            f"📌 Статус: {status}\n\n"
            "Мы скоро с вами свяжемся!"
        )

        edit_keyboard = InlineKeyboardMarkup(
            inline_keyboard=[
                [
                    InlineKeyboardButton(
                        text="✏️ Редактировать заявку",
                        callback_data=f"client_edit_{order_id}"
                    )
                ]
            ]
        )

        try:
            await message.bot.edit_message_text(
                chat_id=chat_id,
                message_id=thanks_message_id,
                text=client_order_text,
                reply_markup=edit_keyboard
            )
        except Exception as e:
            print(
                f"Не удалось обновить карточку заявки: {e}"
            )

    await state.clear()

    await delete_saved_bot_messages(
        message.bot,
        telegram_id,
        chat_id,
        "client_edit_messages"
    )

    messages = {
        "name": "✅ Имя успешно изменено!",
        "phone": "✅ Телефон успешно изменён!",
        "description": "✅ Описание заявки успешно изменено!"
    }

    sent_message = await message.answer(
        messages[field],
        reply_markup=keyboard
    )

    await save_bot_message(
        telegram_id,
        chat_id,
        sent_message.message_id,
        "client_edit_messages"
    )

@dp.message(Order.client_edit_name)
async def client_save_name(message: Message, state: FSMContext):
    await save_client_edit(message, state, "name")


@dp.message(Order.client_edit_phone)
async def client_save_phone(message: Message, state: FSMContext):
    await save_client_edit(message, state, "phone")


@dp.message(Order.client_edit_description)
async def client_save_description(message: Message, state: FSMContext):
    await save_client_edit(message, state, "description")



@dp.callback_query(F.data.startswith("working_"))
async def order_working(callback: CallbackQuery):

    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    await callback.answer("Обрабатываю заявку...")

    order_id = int(callback.data.split("_")[1])

    cursor.execute(
        """
        SELECT status, archived, telegram_id, client_number
        FROM orders
        WHERE id = ?
        """,
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.message.answer("Заявка не найдена!")
        return

    status, archived, telegram_id, client_number = result

    if status != "Не отработано" or archived == 1:
        await callback.message.answer(
            "Эта заявка уже обработана или находится в корзине!"
        )
        return

    cursor.execute(
        "UPDATE orders SET status = ? WHERE id = ?",
        ("В работе", order_id)
    )
    db.commit()

    log_admin_action(
        callback.from_user,
        "Взял заявку в работу",
        order_id
    )

    try:
        if telegram_id is not None:

            # Проверяем, редактирует ли клиент именно эту заявку
            client_fsm = dp.fsm.get_context(
                bot=callback.bot,
                chat_id=telegram_id,
                user_id=telegram_id
            )

            client_current_state = await client_fsm.get_state()
            client_data = await client_fsm.get_data()

            edit_states = [
                Order.client_edit_name.state,
                Order.client_edit_phone.state,
                Order.client_edit_description.state
            ]

            if (
                client_current_state in edit_states
                and client_data.get("client_edit_order_id") == order_id
            ):

                edit_message_id = client_data.get(
                    "client_edit_message_id"
                )

                # Сначала закрываем редактирование
                await client_fsm.clear()

                # Удаляем сообщение с запросом нового значения
                await delete_saved_bot_messages(
                    callback.bot,
                    telegram_id,
                    telegram_id,
                    "client_edit_messages"
                )

                # Убираем кнопки редактирования с карточки
                if edit_message_id:
                    try:
                        await callback.bot.edit_message_reply_markup(
                            chat_id=telegram_id,
                            message_id=edit_message_id,
                            reply_markup=None
                        )
                    except Exception as e:
                        print(
                            f"Не удалось убрать кнопки редактирования: {e}"
                        )

                # Уведомляем клиента об отмене редактирования
                cancel_message = await callback.bot.send_message(
                    chat_id=telegram_id,
                    text=(
                        f"❌ Редактирование заявки №{client_number} отменено.\n\n"
                        "Администратор уже взял заявку в работу.\n"
                        "Несохранённые изменения не применены."
                    ),
                    reply_markup=keyboard
                )

                await save_bot_message(
                    telegram_id,
                    cancel_message.chat.id,
                    cancel_message.message_id,
                    "client_messages"
                )

            # Удаляем старую карточку принятия заявки
            await delete_saved_bot_messages(
                callback.bot,
                telegram_id,
                telegram_id,
                "client_thanks"
            )

            # Сообщаем, что заявка взята в работу
            sent_message = await callback.bot.send_message(
                chat_id=telegram_id,
                text=(
                    f"🔧 Ваша заявка №{client_number} взята в работу!\n\n"
                    "Мы уже занимаемся вашим заказом."
                )
            )

            await save_bot_message(
                telegram_id,
                sent_message.chat.id,
                sent_message.message_id,
                "client_messages"
            )

    except Exception as e:
        print(f"Ошибка уведомления клиента: {e}")

    lines = callback.message.text.splitlines()
    new_lines = []
    status_added = False

    for line in lines:
        if "Статус:" in line:
            if not status_added:
                new_lines.append("🔧 Статус: В работе")
                status_added = True
        else:
            new_lines.append(line)

    if not status_added:
        new_lines.append("🔧 Статус: В работе")

    await callback.message.edit_text(
        "\n".join(new_lines),
        reply_markup=get_order_keyboard(
            order_id, "В работе", telegram_id
        )
    )

@dp.callback_query(F.data.startswith("done_"))
async def order_done(callback: CallbackQuery):

    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    await callback.answer("Обрабатываю заявку...")

    order_id = int(callback.data.split("_")[1])

    cursor.execute(
        """
        SELECT status, archived, telegram_id, client_number
        FROM orders
        WHERE id = ?
        """,
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.message.answer("Заявка не найдена!")
        return

    status, archived, telegram_id, client_number = result

    if status != "В работе" or archived == 1:
        await callback.message.answer(
            "Эта заявка уже выполнена или не находится в работе!"
        )
        return

    cursor.execute(
        "UPDATE orders SET status = ? WHERE id = ?",
        ("Отработано", order_id)
    )
    db.commit()

    log_admin_action(
        callback.from_user,
        "Выполнил заявку",
        order_id
    )

    try:
        if telegram_id is not None:

            await delete_saved_bot_messages(
                callback.bot,
                telegram_id,
                telegram_id,
                "client_messages"
            )

            hide_keyboard = InlineKeyboardMarkup(
                inline_keyboard=[
                    [
                        InlineKeyboardButton(
                            text="⭐ Оставить отзыв",
                            callback_data=f"review_start_{order_id}"
                        )
                    ],
                    [
                        InlineKeyboardButton(
                            text="🗑 Скрыть уведомление",
                            callback_data=f"hide_completed_{order_id}"
                        )
                    ]
                ]
            )

            sent_message = await callback.bot.send_message(
                chat_id=telegram_id,
                text=(
                    f"✅ Ваша заявка №{client_number} выполнена!\n\n"
                    "Спасибо за обращение! Будем рады помочь вам снова.\n\n"
                    "Вы можете скрыть это уведомление. "
                    "Заявка останется в истории."
                ),
                reply_markup=hide_keyboard
            )

            await save_bot_message(
                telegram_id,
                sent_message.chat.id,
                sent_message.message_id,
                "client_messages"
            )

    except Exception as e:
        print(f"Ошибка уведомления клиента: {e}")

    lines = callback.message.text.splitlines()
    new_lines = []
    status_added = False

    for line in lines:
        if "Статус:" in line:
            if not status_added:
                new_lines.append("✅ Статус: Отработано")
                status_added = True
        else:
            new_lines.append(line)

    if not status_added:
        new_lines.append("✅ Статус: Отработано")

    # Завершённая заявка остаётся в истории БД, но её рабочее уведомление
    # убираем из переписки администратора, чтобы не загромождать чат.
    try:
        await callback.message.delete()
    except Exception as exc:
        print(f"Не удалось убрать уведомление о завершённой заявке №{order_id}: {exc}")
    cursor.execute("DELETE FROM bot_messages WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
                   (callback.from_user.id, callback.message.chat.id, callback.message.message_id))
    db.commit()



@dp.callback_query(F.data.startswith("hide_completed_"))
async def hide_completed_notification(callback: CallbackQuery):

    user_id = callback.from_user.id
    order_id = int(callback.data.split("_")[2])
    chat_id = callback.message.chat.id

    cursor.execute(
        """
        SELECT telegram_id, status
        FROM orders
        WHERE id = ?
        """,
        (order_id,)
    )

    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    telegram_id, status = result

    if telegram_id != user_id:
        await callback.answer(
            "У вас нет доступа!",
            show_alert=True
        )
        return

    if status != "Отработано":
        await callback.answer(
            "Заявка ещё не выполнена!",
            show_alert=True
        )
        return

    try:
        await callback.message.delete()

        cursor.execute(
            """
            DELETE FROM bot_messages
            WHERE telegram_id = ?
            AND chat_id = ?
            AND message_id = ?
            AND message_type = ?
            """,
            (
                user_id,
                chat_id,
                callback.message.message_id,
                "client_messages"
            )
        )
        db.commit()

        await callback.answer("Уведомление скрыто!")

    except Exception as e:
        print(f"Ошибка скрытия уведомления: {e}")

        await callback.answer(
            "Не удалось скрыть уведомление.",
            show_alert=True
        )

@dp.callback_query(F.data.startswith("pending_"))
async def order_pending(callback: CallbackQuery):

    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    order_id = int(callback.data.split("_")[1])

    cursor.execute(
        "SELECT telegram_id, archived FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer("Заявка не найдена!", show_alert=True)
        return

    telegram_id, archived = result

    if archived == 1:
        await callback.answer(
            "Сначала восстанови заявку из корзины!",
            show_alert=True
        )
        return

    cursor.execute(
        "UPDATE orders SET status = ? WHERE id = ?",
        ("Не отработано", order_id)
    )
    db.commit()

    log_admin_action(
        callback.from_user,
        "Вернул заявку в новые",
        order_id
    )

    lines = callback.message.text.splitlines()
    new_lines = []
    status_added = False

    for line in lines:
        if "Статус:" in line:
            if not status_added:
                new_lines.append("🆕 Статус: Не отработано")
                status_added = True
        else:
            new_lines.append(line)

    if not status_added:
        new_lines.append("🆕 Статус: Не отработано")

    await callback.message.edit_text(
        "\n".join(new_lines),
        reply_markup=get_order_keyboard(
            order_id, "Не отработано", telegram_id
        )
    )

    await callback.answer("Заявка возвращена в новые!")

@dp.callback_query(F.data.startswith("archive_"))
async def archive_order(callback: CallbackQuery):

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("У тебя нет доступа!", show_alert=True)
        return

    order_id = int(callback.data.split("_")[1])

    cursor.execute(
        "SELECT archived FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer("Заявка не найдена!", show_alert=True)
        return

    if result[0] == 1:
        await callback.answer(
            "Эта заявка уже находится в корзине!",
            show_alert=True
        )
        return

    cursor.execute(
        "UPDATE orders SET archived = 1 WHERE id = ?",
        (order_id,)
    )

    db.commit()

    log_admin_action(
        callback.from_user,
        "Переместил заявку в корзину",
        order_id
    )

    # Убираем карточку из чата после архивирования; сама заявка остаётся в БД.
    try:
        await callback.message.delete()
    except Exception as exc:
        print(f"Не удалось убрать карточку архивированной заявки №{order_id}: {exc}")
    cursor.execute("DELETE FROM bot_messages WHERE telegram_id = ? AND chat_id = ? AND message_id = ?",
                   (callback.from_user.id, callback.message.chat.id, callback.message.message_id))
    db.commit()
    await callback.answer("Заявка перемещена в корзину!")


@dp.callback_query(F.data.startswith("restore_"))
async def restore_order(callback: CallbackQuery):

    if not callback.from_user or not is_owner(callback.from_user.id):
        await callback.answer("⛔ Восстановить заявку может только владелец бота.", show_alert=True)
        return

    order_id = int(callback.data.split("_")[1])

    cursor.execute(
        "SELECT archived FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer("Заявка не найдена!", show_alert=True)
        return

    if result[0] == 0:
        await callback.answer(
            "Эта заявка уже восстановлена!",
            show_alert=True
        )
        return

    cursor.execute(
        "UPDATE orders SET archived = 0 WHERE id = ?",
        (order_id,)
    )

    db.commit()

    log_admin_action(
        callback.from_user,
        "Восстановил заявку из корзины",
        order_id
    )

    await callback.message.edit_text(
        callback.message.text + "\n\n♻️ Заявка восстановлена."
    )

    await callback.answer("Заявка восстановлена!")


@dp.callback_query(F.data.startswith("delete_"))
async def delete_order_confirm(callback: CallbackQuery):

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    order_id = int(callback.data.split("_")[1])

    cursor.execute(
        "SELECT archived FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    if result[0] != 1:
        await callback.answer(
            "Заявка не находится в корзине!",
            show_alert=True
        )
        return

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🗑 Да, удалить",
                    callback_data=f"confirm_delete_{order_id}"
                ),
                InlineKeyboardButton(
                    text="❌ Отмена",
                    callback_data=f"cancel_delete_{order_id}"
                )
            ]
        ]
    )

    try:
        await callback.message.edit_reply_markup(
            reply_markup=keyboard
        )
    except TelegramBadRequest as error:
        if "message is not modified" not in str(error):
            raise

    await callback.answer("Подтверди удаление!")

@dp.callback_query(F.data.startswith("confirm_delete_"))
async def confirm_delete_order(callback: CallbackQuery):

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    order_id = int(callback.data.split("_")[2])

    cursor.execute(
        "SELECT archived FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    if result[0] != 1:
        await callback.answer(
            "Заявка уже не находится в корзине!",
            show_alert=True
        )
        return

    cursor.execute(
        "DELETE FROM orders WHERE id = ? AND archived = 1",
        (order_id,)
    )

    db.commit()

    if cursor.rowcount == 0:
        await callback.answer(
            "Не удалось удалить заявку!",
            show_alert=True
        )
        return

    log_admin_action(
        callback.from_user,
        "Удалил заявку навсегда",
        order_id
    )

    await callback.message.edit_text(
        f"🗑 Заявка №{order_id} удалена навсегда."
    )

    await callback.answer("Заявка удалена!")



@dp.callback_query(F.data.startswith("cancel_delete_"))
async def cancel_delete_order(callback: CallbackQuery):

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    order_id = int(callback.data.split("_")[2])

    cursor.execute(
        "SELECT archived FROM orders WHERE id = ?",
        (order_id,)
    )
    result = cursor.fetchone()

    if not result:
        await callback.answer(
            "Заявка не найдена!",
            show_alert=True
        )
        return

    if result[0] != 1:
        await callback.answer(
            "Заявка уже не находится в корзине!",
            show_alert=True
        )
        return

    try:
        await callback.message.edit_reply_markup(
            reply_markup=get_trash_keyboard(order_id)
        )
    except TelegramBadRequest as error:
        if "message is not modified" not in str(error):
            raise

    await callback.answer("Удаление отменено!")



@dp.message(Command("clear_trash"))
async def clear_trash(message: Message):

    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer("⛔ У тебя нет доступа.")
        return

    user_id = message.from_user.id

    # Удаляем результаты предыдущей функции админки
    for message_type in [
        "admin_orders",
        "admin_stats",
        "admin_history",
        "admin_logs",
        "admin_downloads",
        "admin_help",
        "admin_trash_confirm"
    ]:
        await delete_saved_bot_messages(
            message.bot,
            user_id,
            message.chat.id,
            message_type
        )

    admin_message_ids[user_id] = []

    # Обновляем админ-панель
    panel_message = await refresh_admin_panel(
        message.bot,
        message.chat.id,
        user_id
    )

    await save_bot_message(
        user_id,
        message.chat.id,
        panel_message.message_id,
        "admin_mode"
    )

    cursor.execute(
        "SELECT COUNT(*) FROM orders WHERE archived = 1"
    )
    count = cursor.fetchone()[0]

    if count == 0:
        sent = await message.answer("Корзина уже пуста.")

        await save_bot_message(
            user_id,
            message.chat.id,
            sent.message_id,
            "admin_trash_confirm"
        )
        return

    keyboard = InlineKeyboardMarkup(
        inline_keyboard=[[
            InlineKeyboardButton(
                text="🗑 Да, удалить",
                callback_data="confirm_clear_trash"
            ),
            InlineKeyboardButton(
                text="❌ Отмена",
                callback_data="cancel_clear_trash"
            )
        ]]
    )

    sent = await message.answer(
        f"В корзине находится заявок: {count}\n\n"
        "Внимание! После удаления восстановить их будет нельзя.\n"
        "Ты действительно хочешь очистить корзину?",
        reply_markup=keyboard
    )

    await save_bot_message(
        user_id,
        message.chat.id,
        sent.message_id,
        "admin_trash_confirm"
    )

@dp.message(F.text == "🧹 Очистить корзину")
async def clear_trash_button(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return

    new_message = message.model_copy(
        update={"text": "/clear_trash"}
    )
    await clear_trash(new_message)



@dp.callback_query(F.data == "confirm_clear_trash")
async def confirm_clear_trash(callback: CallbackQuery):

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    cursor.execute(
        "SELECT COUNT(*) FROM orders WHERE archived = 1"
    )
    deleted_count = cursor.fetchone()[0]

    if deleted_count == 0:
        await callback.message.edit_text(
            "Корзина уже пуста."
        )
        await callback.answer("Удалять нечего!")
        return

    cursor.execute(
        "DELETE FROM orders WHERE archived = 1"
    )
    db.commit()

    actual_deleted = cursor.rowcount

    log_admin_action(
        callback.from_user,
        f"Полностью очистил корзину ({actual_deleted} заявок)",
        None
    )

    await callback.message.edit_text(
        f"🗑 Корзина полностью очищена!\n\n"
        f"Удалено заявок: {actual_deleted}"
    )

    await callback.answer("Заявки удалены!")

    await asyncio.sleep(5)

    try:
        await callback.message.delete()
    except Exception as e:
        print(f"Не удалось удалить сообщение: {e}")

    await delete_saved_bot_messages(
        callback.bot,
        callback.from_user.id,
        callback.message.chat.id,
        "admin_trash_confirm"
    )


@dp.callback_query(F.data == "cancel_clear_trash")
async def cancel_clear_trash(callback: CallbackQuery):

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer(
            "У тебя нет доступа!",
            show_alert=True
        )
        return

    await callback.message.edit_text(
        "❌ Очистка корзины отменена."
    )

    await callback.answer("Удаление отменено!")

    await asyncio.sleep(5)

    try:
        await callback.message.delete()
    except Exception as e:
        print(f"Не удалось удалить сообщение: {e}")

    await delete_saved_bot_messages(
        callback.bot,
        callback.from_user.id,
        callback.message.chat.id,
        "admin_trash_confirm"
    )


@dp.callback_query(F.data.startswith("history_"))
async def order_history(callback: CallbackQuery):

    try:
        await callback.answer()
    except Exception:
        pass

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.message.answer("У тебя нет доступа!")
        return

    try:
        telegram_id = int(callback.data.rsplit("_", 1)[1])
    except ValueError:
        await callback.message.answer("Некорректный ID клиента!")
        return

    history = get_chat_history_text(telegram_id, 30)

    if not history:
        await callback.message.answer("История переписки пуста!")
        return

    await delete_saved_bot_messages(
        callback.bot, callback.from_user.id,
        callback.message.chat.id, "admin_history"
    )

    close_keyboard = InlineKeyboardMarkup(
        inline_keyboard=[[
            InlineKeyboardButton(
                text="✖️ Закрыть историю",
                callback_data="close_history"
            )
        ]]
    )

    sent = await callback.message.answer(
        history,
        reply_markup=close_keyboard,
        parse_mode=ParseMode.HTML
    )

    await save_bot_message(
        callback.from_user.id,
        callback.message.chat.id,
        sent.message_id,
        "admin_history"
    )


@dp.callback_query(F.data == "close_history")
async def close_chat_history(callback: CallbackQuery):

    try:
        await callback.answer()
    except Exception:
        pass

    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.message.answer("Нет доступа!")
        return

    try:
        await callback.message.delete()
    except Exception:
        try:
            await callback.message.edit_reply_markup(reply_markup=None)
        except Exception:
            pass
    cursor.execute(
        """
        DELETE FROM bot_messages
        WHERE telegram_id = ? AND chat_id = ? AND message_id = ?
          AND message_type = 'admin_history'
        """,
        (callback.from_user.id, callback.message.chat.id, callback.message.message_id)
    )
    db.commit()


@dp.message(Command("history"))
async def show_history(message: Message):

    if message.from_user.id not in ADMIN_IDS:
        await message.answer("Нет доступа!")
        return

    parts = message.text.split(maxsplit=1)

    if len(parts) < 2:
        await message.answer(
            "Использование: /history TELEGRAM_ID"
        )
        return

    try:
        user_id = int(parts[1])
    except ValueError:
        await message.answer("Неверный Telegram ID.")
        return

    # Удаляем результаты предыдущей функции админки
    for message_type in [
        "admin_orders",
        "admin_stats",
        "admin_history",
        "admin_logs",
        "admin_downloads",
        "admin_help",
        "admin_trash_confirm"
    ]:
        await delete_saved_bot_messages(
            message.bot,
            message.from_user.id,
            message.chat.id,
            message_type
        )

    admin_message_ids[message.from_user.id] = []

    cursor.execute(
        """
        SELECT role, message, date
        FROM chat_history
        WHERE telegram_id = ?
        ORDER BY id DESC
        LIMIT 20
        """,
        (user_id,)
    )

    rows = cursor.fetchall()

    if not rows:
        sent = await message.answer("История переписки пуста.")

        await save_bot_message(
            message.from_user.id,
            message.chat.id,
            sent.message_id,
            "admin_history"
        )
        return

    history = "📋 ИСТОРИЯ ПЕРЕПИСКИ\n\n"

    for role, text, date in reversed(rows):
        history += f"{date} | {role}:\n{text}\n\n"

    sent = await message.answer(
        history[:3900],
        reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
            InlineKeyboardButton(text="✖️ Закрыть историю", callback_data="close_history")
        ]])
    )

    await save_bot_message(
        message.from_user.id,
        message.chat.id,
        sent.message_id,
        "admin_history"
    )

@dp.message(F.text == "📋 Все заявки")
async def admin_all_orders(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return

    new_message = message.model_copy(
        update={"text": "/orders"}
    )
    await show_orders(new_message)

@dp.message(F.text == "🆕 Новые")
async def admin_pending(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    new_message = message.model_copy(
        update={"text": "/orders_pending"}
    )
    await show_orders(new_message)

@dp.message(F.text == "🔧 В работе")
async def admin_working(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    new_message = message.model_copy(
        update={"text": "/orders_working"}
    )
    await show_orders(new_message)


@dp.message(F.text == "✅ Выполненные")
async def admin_done(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    new_message = message.model_copy(
        update={"text": "/orders_done"}
    )
    await show_orders(new_message)


@dp.message(F.text == "🗑 Корзина")
async def admin_trash(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    new_message = message.model_copy(
        update={"text": "/orders_trash"}
    )
    await show_orders(new_message)


@dp.message(F.text == "📊 Статистика")
async def admin_stats(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return
    new_message = message.model_copy(
        update={"text": "/orders_stats"}
    )
    await show_orders(new_message)

@dp.message(F.text == "❌ Отменённые")
async def admin_cancelled(message: Message):

    if message.from_user.id not in ADMIN_IDS:
        return

    new_message = message.model_copy(
        update={"text": "/orders_cancelled"}
    )

    await show_orders(new_message)

async def send_admin_orders_page(bot, chat_id, user_id, filter_text, page):

    # При открытии другого раздела очищаем прежние результаты, не трогая главное меню.
    for stale_type in ("admin_logs", "admin_chat_ui", "admin_history", "admin_stats", "admin_help", "admin_downloads"):
        await delete_saved_bot_messages(bot, user_id, chat_id, stale_type)

    # Удаляем предыдущие сохранённые карточки заявок
    await delete_saved_bot_messages(
        bot,
        user_id,
        chat_id,
        "admin_orders"
    )

    # Очищаем старые ID из оперативной памяти
    admin_message_ids[user_id] = []

    filters = {
        "/orders_trash": ("archived = 1", ()),
        "/orders_pending": (
            "status = ? AND archived = 0",
            ("Не отработано",)
        ),
        "/orders_working": (
            "status = ? AND archived = 0",
            ("В работе",)
        ),
        "/orders_done": (
            "status = ? AND archived = 0",
            ("Отработано",)
        ),
        "/orders_cancelled": (
            "status = ? AND archived = 0",
            ("Отменена",)
        )
    }

    where, params = filters.get(
        filter_text,
        ("archived = 0", ())
    )

    cursor.execute(
        f"SELECT COUNT(*) FROM orders WHERE {where}",
        params
    )
    total = cursor.fetchone()[0]

    total_pages = max(
        1,
        (total + ADMIN_PAGE_SIZE - 1) // ADMIN_PAGE_SIZE
    )

    page = max(0, min(page, total_pages - 1))

    cursor.execute(
        f"""
        SELECT id, name, phone, description, date,
        telegram_name, telegram_username, telegram_id, status, client_number
        FROM orders
        WHERE {where}
        ORDER BY id DESC
        LIMIT ? OFFSET ?
        """,
        params + (ADMIN_PAGE_SIZE, page * ADMIN_PAGE_SIZE)
    )

    orders = cursor.fetchall()

    if not orders:
        sent = await bot.send_message(
            chat_id,
            "Пока заявок нет."
        )

        admin_message_ids[user_id] = [sent.message_id]

        await save_bot_message(
            user_id,
            chat_id,
            sent.message_id,
            "admin_orders"
        )

        return

    new_ids = []

    for order in orders:

        status = order[8] or "Не отработано"

        if status == "Не отработано":
            status_icon = "🆕"
        elif status == "В работе":
            status_icon = "🔧"
        elif status == "Отработано":
            status_icon = "✅"
        elif status == "Отменена":
            status_icon = "❌"
        else:
            status_icon = "📌"

        personal_number = order[9] if order[9] is not None else order[0]
        description = (order[3] or "Описание не указано").strip()
        # Карточка остаётся компактной: длинный текст показываем коротким превью.
        description_preview = description
        if len(description_preview) > 260:
            description_preview = description_preview[:257].rstrip() + "…"
        telegram_name = order[5] or "Не указано"
        telegram_username = order[6] or "Не указан"
        telegram_id = str(order[7]) if order[7] else "Не привязан"
        cursor.execute(
            "SELECT admin_name, action, date FROM admin_logs "
            "WHERE order_id = ? ORDER BY id DESC LIMIT 1",
            (order[0],)
        )
        last_action = cursor.fetchone()
        if last_action:
            last_admin, last_action_text, last_action_date = last_action
            last_action_line = (
                f"👁 Последнее действие: {last_admin or 'Администратор'} — "
                f"{last_action_text or 'изменение'} ({last_action_date or 'без даты'})"
            )
            if len(last_action_line) > 180:
                last_action_line = last_action_line[:177] + "…"
        else:
            last_action_line = "👁 Действий администраторов пока нет"
        sent = await bot.send_message(
            chat_id=chat_id,
            text=(
                f"{status_icon} ЗАЯВКА №{personal_number}\n"
                f"{html.escape(str(status))}  ·  {html.escape(str(order[4] or 'дата не указана'))}\n"
                f"━━━━━━━━━━━━━━━━━━\n"
                f"{format_order_contact_lines(order[1], order[2], telegram_name, telegram_username, order[7])}\n"
                f"━━━━━━━━━━━━━━━━━━\n"
                f"📝 ОПИСАНИЕ\n{html.escape(description_preview)}\n"
                f"━━━━━━━━━━━━━━━━━━\n"
                f"{html.escape(last_action_line)}"
            ),
            parse_mode="HTML",
            reply_markup=(
                get_trash_keyboard(order[0])
                if filter_text == "/orders_trash"
                else get_order_keyboard(order[0], status, order[7])
            )
        )

        new_ids.append(sent.message_id)

        await save_bot_message(
            user_id,
            chat_id,
            sent.message_id,
            "admin_orders"
        )

    # Создаём переключение страниц
    if total_pages > 1:

        buttons = []

        if page > 0:
            buttons.append(
                InlineKeyboardButton(
                    text="⬅️ Назад",
                    callback_data="admin_page_prev"
                )
            )

        buttons.append(
            InlineKeyboardButton(
                text=f"{page + 1}/{total_pages}",
                callback_data="admin_page_info"
            )
        )

        if page < total_pages - 1:
            buttons.append(
                InlineKeyboardButton(
                    text="Вперёд ➡️",
                    callback_data="admin_page_next"
                )
            )

        nav_message = await bot.send_message(
            chat_id=chat_id,
            text="📄 Переключение страниц заявок:",
            reply_markup=InlineKeyboardMarkup(
                inline_keyboard=[buttons]
            )
        )

        new_ids.append(nav_message.message_id)

        await save_bot_message(
            user_id,
            chat_id,
            nav_message.message_id,
            "admin_orders"
        )

    panel_rows = [[InlineKeyboardButton(text="⬅️ Вернуться в админ-панель", callback_data="admin_home")]]
    panel_nav = await bot.send_message(
        chat_id=chat_id, text="Навигация по панели:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=panel_rows), disable_notification=True
    )
    new_ids.append(panel_nav.message_id)
    await save_bot_message(user_id, chat_id, panel_nav.message_id, "admin_orders")

    admin_message_ids[user_id] = new_ids

    admin_pages[user_id] = {
        "filter": filter_text,
        "page": page
    }

@dp.callback_query(F.data.in_({
    "admin_page_prev",
    "admin_page_next",
    "admin_page_info"
}))

async def admin_page_navigation(callback: CallbackQuery):

    try:
        await callback.answer()
    except Exception:
        pass

    if not callback.from_user:
        return

    user_id = callback.from_user.id

    if user_id not in ADMIN_IDS:
        await callback.message.answer("Нет доступа!")
        return

    if user_id not in menu_locks:
        menu_locks[user_id] = asyncio.Lock()

    async with menu_locks[user_id]:

        page_data = admin_pages.get(user_id)

        if not page_data:
            await callback.message.answer(
                "Открой список заявок заново."
            )
            return

        current_page = page_data["page"]
        filter_text = page_data["filter"]

        if callback.data == "admin_page_info":
            await callback.message.answer(
                f"Страница {current_page + 1}"
            )
            return

        if callback.data == "admin_page_next":
            new_page = current_page + 1
        else:
            new_page = current_page - 1

        await send_admin_orders_page(
            callback.bot,
            callback.message.chat.id,
            user_id,
            filter_text,
            new_page
        )

@dp.message(F.text.in_({
    "/orders",
    "/orders_pending",
    "/orders_working",
    "/orders_done",
    "/orders_trash",
    "/orders_stats",
    "/orders_cancelled"
}))
async def show_orders(message: Message):

    user_id = message.from_user.id

    if user_id not in ADMIN_IDS:
        await message.answer("У тебя нет доступа.")
        return

    if user_id not in menu_locks:
        menu_locks[user_id] = asyncio.Lock()

    async with menu_locks[user_id]:

        try:
            await message.delete()
        except Exception:
            pass

        filter_text = message.text

        # Удаляем результаты предыдущей функции админки
        for message_type in [
            "admin_orders",
            "admin_stats",
            "admin_history",
            "admin_logs",
            "admin_downloads",
            "admin_help",
            "admin_trash_confirm"
        ]:
            await delete_saved_bot_messages(
                message.bot,
                user_id,
                message.chat.id,
                message_type
            )

        admin_message_ids[user_id] = []

        panel_message = await refresh_admin_panel(
            message.bot,
            message.chat.id,
            user_id
        )

        await save_bot_message(
            user_id,
            message.chat.id,
            panel_message.message_id,
            "admin_mode"
        )

        if filter_text == "/orders_stats":

            cursor.execute(
                "SELECT COUNT(*) FROM orders WHERE archived = 0 AND status = ?",
                ("Не отработано",)
            )
            pending = cursor.fetchone()[0]

            cursor.execute(
                "SELECT COUNT(*) FROM orders WHERE archived = 0 AND status = ?",
                ("В работе",)
            )
            working = cursor.fetchone()[0]

            cursor.execute(
                "SELECT COUNT(*) FROM orders WHERE archived = 0 AND status = ?",
                ("Отработано",)
            )
            done = cursor.fetchone()[0]

            cursor.execute(
                "SELECT COUNT(*) FROM orders WHERE archived = 1"
            )
            trash = cursor.fetchone()[0]

            cursor.execute(
                "SELECT COUNT(*) FROM orders WHERE archived = 0 AND status = ?",
                ("Отменена",)
            )
            cancelled = cursor.fetchone()[0]

            cursor.execute("SELECT COUNT(*) FROM orders")
            total = cursor.fetchone()[0]

            sent = await message.answer(
                "📊 СТАТИСТИКА ЗАЯВОК\n\n"
                f"🆕 Новые: {pending}\n"
                f"🔧 В работе: {working}\n"
                f"✅ Выполненные: {done}\n"
                f"❌ Отменённые: {cancelled}\n"
                f"🗑 В корзине: {trash}\n\n"
                f"📦 Всего заявок: {total}",
                reply_markup=get_admin_reply_keyboard(user_id)
            )

            admin_message_ids[user_id] = [sent.message_id]

            await save_bot_message(
                user_id,
                message.chat.id,
                sent.message_id,
                "admin_stats"
            )

            return

        await send_admin_orders_page(
            message.bot,
            message.chat.id,
            user_id,
            filter_text,
            0
        )

@dp.message(Command("order"))
async def find_order(message: Message):

    if message.from_user.id not in ADMIN_IDS:
        await message.answer("У тебя нет доступа.")
        return

    parts = message.text.split()

    if len(parts) != 2 or not parts[1].isdigit():
        await message.answer(
            "Используй команду:\n/order 15"
        )
        return

    order_id = int(parts[1])

    cursor.execute(
        "SELECT id, name, phone, description, date, "
        "telegram_name, telegram_username, telegram_id, status, archived "
        "FROM orders WHERE id = ?",
        (order_id,)
    )

    order = cursor.fetchone()

    if not order:
        await message.answer("Заявка не найдена.")
        return

    status = order[8] or "Не отработано"

    await message.answer(
        f"📋 ЗАЯВКА №{order[0]}\n"
        f"{html.escape(str(status))}  ·  {html.escape(str(order[4] or 'дата не указана'))}\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"{format_order_contact_lines(order[1], order[2], order[5], order[6], order[7])}\n"
        f"━━━━━━━━━━━━━━━━━━\n"
        f"📝 ОПИСАНИЕ\n{html.escape(str(order[3] or 'Не указано'))}",
        parse_mode="HTML",
        reply_markup=(
            get_trash_keyboard(order[0])
            if order[9] == 1
            else get_order_keyboard(order[0], status, order[7])
        )
    )

@dp.message(Command("search"))
async def search_orders(message: Message):

    if message.from_user.id not in ADMIN_IDS:
        await message.answer("У тебя нет доступа.")
        return

    parts = message.text.split(maxsplit=1)

    if len(parts) < 2 or not parts[1].strip():
        await message.answer(
            "Укажи имя, телефон или Telegram ID.\n\n"
            "Примеры:\n"
            "/search Иван\n"
            "/search 89991234567"
        )
        return

    query = parts[1].strip()

    cursor.execute(
        """
        SELECT id, name, phone, description, date,
               telegram_name, telegram_username,
               telegram_id, status, archived
        FROM orders
        WHERE name LIKE ?
           OR phone LIKE ?
           OR CAST(telegram_id AS TEXT) LIKE ?
        ORDER BY id DESC
        LIMIT 10
        """,
        (f"%{query}%", f"%{query}%", f"%{query}%")
    )

    orders = cursor.fetchall()

    if not orders:
        await message.answer("🔍 Ничего не найдено.")
        return

    await message.answer(
        f"🔍 Результаты поиска: {len(orders)}"
    )

    for order in orders:
        status = order[8] or "Не отработано"

        await message.answer(
            f"📋 ЗАЯВКА №{order[0]}\n"
            f"━━━━━━━━━━━━━━\n"
            f"{format_order_contact_lines(order[1], order[2], order[5], order[6], order[7])}\n"
            f"━━━━━━━━━━━━━━\n"
            f"📝 Заказ: {html.escape(str(order[3] or 'Не указано'))}\n"
            f"📅 Дата: {html.escape(str(order[4] or 'Не указана'))}\n"
            f"Статус: {html.escape(str(status))}",
            parse_mode="HTML",
            reply_markup=(
                get_trash_keyboard(order[0])
                if order[9] == 1
                else get_order_keyboard(order[0], status, order[7])
            )
        )



@dp.message(Command("help"))
async def admin_help(message: Message):

    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer("⛔ У тебя нет доступа.")
        return

    user_id = message.from_user.id

    # Удаляем результаты предыдущей функции админки
    for message_type in [
        "admin_orders",
        "admin_stats",
        "admin_history",
        "admin_logs",
        "admin_downloads",
        "admin_help",
        "admin_trash_confirm"
    ]:
        await delete_saved_bot_messages(
            message.bot,
            user_id,
            message.chat.id,
            message_type
        )

    admin_message_ids[user_id] = []

    # Обновляем админ-панель
    panel_message = await refresh_admin_panel(
        message.bot,
        message.chat.id,
        user_id
    )

    await save_bot_message(
        user_id,
        message.chat.id,
        panel_message.message_id,
        "admin_mode"
    )

    sent = await message.answer(
        "❓ ПОМОЩЬ АДМИНИСТРАТОРА\n\n"

        "📋 УПРАВЛЕНИЕ ЗАЯВКАМИ\n"
        "/orders — все заявки\n"
        "/order 15 — найти заявку по номеру\n"
        "/offer — создать индивидуальное предложение\n"
        "/history 123456789 — история общения клиента\n"
        "/search Иван — поиск по клиенту\n"
        "/findclient Иван — поиск клиента по имени, телефону или ID\n"
        "/find_client Иван — альтернативная команда поиска\n"
        "Карточка клиента открывается кнопкой «📂 Карточка» в результатах поиска.\n"
        "/orders_pending — новые заявки\n"
        "/orders_working — заявки в работе\n"
        "/orders_done — выполненные заявки\n"
        "/orders_cancelled — отменённые заявки\n"
        "/orders_trash — корзина\n\n"

        "📊 СТАТИСТИКА\n"
        "/orders_stats — общая статистика\n\n"

        "🗑 ДОПОЛНИТЕЛЬНО\n"
        "/clear_trash — очистить корзину\n\n"

        "📜 ЖУРНАЛ ДЕЙСТВИЙ\n"
        "/admin_logs — последние 20 записей\n"
        "/export_logs — скачать весь журнал в Excel\n\n"

        "📁 ЭКСПОРТ\n"
        "/export_orders — скачать все заявки в Excel\n\n"

        "/help — эта справка\n\n"

        "Все функции также доступны через кнопки меню."
    )

    await save_bot_message(
        user_id,
        message.chat.id,
        sent.message_id,
        "admin_help"
    )


@dp.message(Command("admin_logs"))
async def show_admin_logs(message: Message):

    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer("⛔ У тебя нет доступа.")
        return

    user_id = message.from_user.id

    # Удаляем результаты предыдущей функции админки
    for message_type in [
        "admin_orders",
        "admin_stats",
        "admin_history",
        "admin_logs",
        "admin_downloads",
        "admin_help",
        "admin_trash_confirm"
    ]:
        await delete_saved_bot_messages(
            message.bot,
            user_id,
            message.chat.id,
            message_type
        )

    admin_message_ids[user_id] = []

    # Обновляем админ-панель
    panel_message = await refresh_admin_panel(
        message.bot,
        message.chat.id,
        user_id
    )

    await save_bot_message(
        user_id,
        message.chat.id,
        panel_message.message_id,
        "admin_mode"
    )

    cursor.execute("""
        SELECT admin_name, action, order_id, date
        FROM admin_logs
        ORDER BY id DESC
        LIMIT 20
    """)

    logs = cursor.fetchall()

    if not logs:
        log_message = await message.answer(
            "📋 Журнал действий пока пуст."
        )

        await save_bot_message(
            user_id,
            message.chat.id,
            log_message.message_id,
            "admin_logs"
        )
        return

    text = "📋 ЖУРНАЛ ДЕЙСТВИЙ АДМИНИСТРАТОРОВ\n\n"

    for log in logs:
        admin_name, action, order_id, date = log

        order_text = (
            f"№{order_id}"
            if order_id is not None
            else "Не относится к заявке"
        )

        entry = (
            f"👤 Администратор: {admin_name}\n"
            f"⚙️ Действие: {action}\n"
            f"📋 Заявка: {order_text}\n"
            f"📅 Дата: {date}\n"
            "━━━━━━━━━━━━━━\n"
        )

        if len(text) + len(entry) > 4000:
            text += "\nОстальные записи не помещаются в одно сообщение."
            break

        text += entry

    log_message = await message.answer(text)

    await save_bot_message(
        user_id,
        message.chat.id,
        log_message.message_id,
        "admin_logs"
    )



async def export_orders(message: Message):

    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer("У тебя нет доступа.")
        return

    user_id = message.from_user.id

    if user_id not in menu_locks:
        menu_locks[user_id] = asyncio.Lock()

    async with menu_locks[user_id]:

        # Удаляем результаты предыдущей функции админки
        for message_type in [
            "admin_orders",
            "admin_stats",
            "admin_history",
            "admin_logs",
            "admin_downloads",
            "admin_help",
            "admin_trash_confirm"
        ]:
            await delete_saved_bot_messages(
                message.bot,
                user_id,
                message.chat.id,
                message_type
            )

        admin_message_ids[user_id] = []

        cursor.execute("""
            SELECT id, name, phone, description, date,
                   telegram_name, telegram_username,
                   telegram_id, status, archived
            FROM orders
            ORDER BY id DESC
        """)

        orders = cursor.fetchall()

        if not orders:
            sent_message = await message.answer("Заявок пока нет.")

            await save_bot_message(
                user_id,
                message.chat.id,
                sent_message.message_id,
                "admin_downloads"
            )
            return

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Заявки"

        headers = [
            "Номер",
            "Имя",
            "Телефон",
            "Описание",
            "Дата",
            "Telegram имя",
            "Username",
            "Telegram ID",
            "Статус",
            "В корзине"
        ]

        sheet.append(headers)

        for order in orders:
            sheet.append([
                order[0],
                order[1],
                order[2],
                order[3],
                order[4],
                order[5],
                order[6],
                order[7],
                order[8],
                "Да" if order[9] == 1 else "Нет"
            ])

        from openpyxl.styles import Font, PatternFill, Alignment

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                start_color="305496",
                end_color="305496",
                fill_type="solid"
            )
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        for column in sheet.columns:
            max_length = 0
            column_letter = column[0].column_letter

            for cell in column:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))

            sheet.column_dimensions[column_letter].width = min(max_length + 3, 50)

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True
                )

        sheet.row_dimensions[1].height = 30

        for row_number in range(2, sheet.max_row + 1):
            sheet.row_dimensions[row_number].height = 35

        file = BytesIO()
        workbook.save(file)
        file.seek(0)

        document = BufferedInputFile(
            file.read(),
            filename="Заявки.xlsx"
        )

        # Обновляем админ-панель
        panel_message = await refresh_admin_panel(
            message.bot,
            message.chat.id,
            user_id
        )

        await save_bot_message(
            user_id,
            message.chat.id,
            panel_message.message_id,
            "admin_mode"
        )

        # Отправляем Excel
        sent_message = await message.answer_document(
            document,
            caption="📊 Экспорт заявок"
        )

        await save_bot_message(
            user_id,
            message.chat.id,
            sent_message.message_id,
            "admin_downloads"
        )


@dp.message(F.text == "🔎 Поиск клиента")
async def start_client_search_button(message: Message, state: FSMContext):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        return
    await state.set_state(SearchClient.query)
    await message.answer(
        "🔎 Введите имя, телефон, username или Telegram ID клиента.\n"
        "Для отмены нажмите «Отмена»."
    )


@dp.message(SearchClient.query, F.text)
async def process_client_search_button(message: Message, state: FSMContext):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await state.clear()
        return
    term = (message.text or "").strip()
    if term.lower() in {"отмена", "❌ отмена"}:
        await state.clear()
        await message.answer("Поиск отменён.", reply_markup=get_admin_reply_keyboard(message.from_user.id))
        return
    if len(term) < 2:
        await message.answer("Введите хотя бы 2 символа для поиска.")
        return
    like = f"%{term}%"
    cursor.execute(
        """SELECT id, client_number, name, phone, telegram_name,
                  telegram_username, telegram_id, status, date
           FROM orders
           WHERE CAST(telegram_id AS TEXT) LIKE ?
              OR COALESCE(name,'') LIKE ? OR COALESCE(phone,'') LIKE ?
              OR COALESCE(telegram_username,'') LIKE ?
              OR COALESCE(telegram_name,'') LIKE ?
           ORDER BY id DESC LIMIT 20""",
        (like, like, like, like, like)
    )
    rows = cursor.fetchall()
    await state.clear()
    if not rows:
        await message.answer("По этому запросу клиентов или заявок не найдено.", reply_markup=get_admin_reply_keyboard(message.from_user.id))
        return
    lines = ["🔎 <b>РЕЗУЛЬТАТЫ ПОИСКА</b>\n"]
    card_buttons = []
    seen_clients = set()
    for order_id, client_no, name, phone, tg_name, username, tg_id, status, date in rows:
        display_name = name or tg_name or "Клиент"
        lines.append(
            f"\n━━━━━━━━━━━━━━━━━━\nЗаявка №{html.escape(str(client_no or order_id))}"
            f"\nКлиент: {html.escape(str(display_name))}"
            f"\nТелефон: {html.escape(str(phone or '—'))}"
            f"\nUsername: @{html.escape(str(username or 'не указан'))}"
            f"\nTelegram ID: {html.escape(str(tg_id or '—'))}"
            f"\nСтатус: {html.escape(str(status or '—'))}"
            f"\nДата: {html.escape(str(date or '—'))}"
        )
        if tg_id and int(tg_id) not in seen_clients:
            seen_clients.add(int(tg_id))
            card_buttons.append([InlineKeyboardButton(
                text=f"📂 Карточка: {str(display_name)[:35]}",
                callback_data=f"client_card_open_{int(tg_id)}"
            )])
    card_buttons.append([InlineKeyboardButton(text="⬅️ В админ-панель", callback_data="admin_home")])
    await message.answer(
        "".join(lines)[:3500], parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(inline_keyboard=card_buttons)
    )


@dp.message(Command("find_client"))
async def find_client_command(message: Message):
    """Поиск клиента по имени, телефону, username или Telegram ID."""
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer("⛔ Нет доступа.")
        return
    parts=(message.text or "").split(maxsplit=1)
    if len(parts)<2 or not parts[1].strip():
        await message.answer("🔎 Укажите имя, телефон, username или Telegram ID.\nПример: /find_client 123456789")
        return
    term=parts[1].strip()
    like=f"%{term}%"
    cursor.execute("""
        SELECT id, client_number, name, phone, telegram_name, telegram_username,
               telegram_id, status, date
        FROM orders
        WHERE CAST(telegram_id AS TEXT) LIKE ? OR COALESCE(name,'') LIKE ?
           OR COALESCE(phone,'') LIKE ? OR COALESCE(telegram_username,'') LIKE ?
           OR COALESCE(telegram_name,'') LIKE ?
        ORDER BY id DESC LIMIT 15
    """, (like,like,like,like,like))
    rows=cursor.fetchall()
    if not rows:
        await message.answer("По этому запросу клиентов или заявок не найдено.")
        return
    lines=["🔎 <b>РЕЗУЛЬТАТЫ ПОИСКА</b>\n"]
    for order_id, client_no, name, phone, tg_name, username, tg_id, status, date in rows:
        lines.append(f"\n━━━━━━━━━━━━━━━━━━\nЗаявка №{client_no or order_id} · ID {order_id}\nКлиент: {html.escape(name or tg_name or '—')}\nТелефон: {html.escape(phone or '—')}\nUsername: @{html.escape(username or 'не указан')}\nTelegram ID: {tg_id or '—'}\nСтатус: {html.escape(status or '—')}\nДата: {html.escape(date or '—')}")
    await message.answer("".join(lines)[:3900], parse_mode=ParseMode.HTML)


@dp.callback_query(F.data.regexp(r"^client_card_open_\d+$"))
async def open_client_card(callback: CallbackQuery):
    """Единая карточка клиента: заявки, оплаты и переписки."""
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("⛔ Нет доступа.", show_alert=True)
        return
    try:
        client_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, AttributeError):
        await callback.answer("Некорректный клиент.", show_alert=True)
        return

    cursor.execute(
        """SELECT name, phone, telegram_name, telegram_username
           FROM orders WHERE telegram_id=? ORDER BY id DESC LIMIT 1""",
        (client_id,)
    )
    contact = cursor.fetchone()
    if not contact:
        await callback.answer("Клиент не найден.", show_alert=True)
        return
    name, phone, tg_name, username = contact

    cursor.execute(
        """SELECT id, client_number, status, date FROM orders
           WHERE telegram_id=? ORDER BY id DESC LIMIT 8""", (client_id,)
    )
    orders = cursor.fetchall()
    cursor.execute(
        """SELECT id, order_id, amount, currency, status, provider, created_at
           FROM payments WHERE telegram_id=? ORDER BY id DESC LIMIT 8""", (client_id,)
    )
    payments = cursor.fetchall()
    cursor.execute(
        """SELECT id, started_at, ended_at, status FROM chat_sessions
           WHERE telegram_id=? ORDER BY id DESC LIMIT 5""", (client_id,)
    )
    sessions = cursor.fetchall()

    payment_labels = {
        "pending": "ожидает оплаты", "succeeded": "оплачено",
        "failed": "ошибка", "canceled": "отменено", "refunded": "возвращено",
        "creating": "создаётся счёт", "invoice_error": "ошибка создания счёта",
        "offer_sent": "ожидает принятия предложения"
    }
    lines = [
        "📂 <b>КАРТОЧКА КЛИЕНТА</b>",
        f"👤 {html.escape(str(name or tg_name or '—'))}",
        f"📞 {html.escape(str(phone or '—'))}",
        f"Username: @{html.escape(str(username or 'не указан'))}",
        f"Telegram ID: <code>{client_id}</code>",
        "\n📋 <b>ЗАЯВКИ</b>"
    ]
    if orders:
        for order_id, client_no, status, date in orders:
            lines.append(f"• №{html.escape(str(client_no or order_id))} — {html.escape(str(status or '—'))} · {html.escape(str(date or '—'))}")
    else:
        lines.append("Заявок пока нет.")
    lines.append("\n💳 <b>ОПЛАТЫ</b>")
    if payments:
        for payment_id, order_id, amount, currency, status, provider, created_at in payments:
            lines.append(
                f"• Платёж #{payment_id}, заявка #{order_id}: {html.escape(str(amount))} "
                f"{html.escape(str(currency or 'RUB'))} — "
                f"{html.escape(payment_labels.get(status, str(status or 'неизвестно')))}"
            )
    else:
        lines.append("Платежей пока нет.")
    lines.append("\n💬 <b>ПЕРЕПИСКИ</b>")
    if sessions:
        for session_id, started_at, ended_at, status in sessions:
            lines.append(
                f"• Разговор #{session_id} — {html.escape(str(started_at or 'дата неизвестна'))}"
                f" · {'завершён' if status == 'closed' else 'активен'}"
            )
    else:
        lines.append("Сохранённых разговоров пока нет.")

    rows = []
    for order_id, client_no, status, date in orders[:5]:
        rows.append([InlineKeyboardButton(
            text=f"📋 Заявка №{client_no or order_id}",
            callback_data=f"client_card_order_{order_id}"
        )])
    rows.append([InlineKeyboardButton(text="📜 История общения", callback_data=f"history_{client_id}")])
    rows.append([InlineKeyboardButton(text="✉️ Ответить клиенту", callback_data=f"reply_{client_id}")])
    rows.append([InlineKeyboardButton(text="⬅️ К результатам поиска", callback_data="client_card_back")])
    await callback.message.answer(
        "\n".join(lines)[:3900], parse_mode=ParseMode.HTML,
        reply_markup=InlineKeyboardMarkup(inline_keyboard=rows)
    )
    await callback.answer("Карточка клиента открыта")


@dp.callback_query(F.data.regexp(r"^client_card_order_\d+$"))
async def client_card_order(callback: CallbackQuery):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("⛔ Нет доступа.", show_alert=True)
        return
    order_id = int(callback.data.rsplit("_", 1)[1])
    cursor.execute(
        """SELECT id, name, phone, description, date, telegram_name,
                  telegram_username, telegram_id, status, archived, client_number
           FROM orders WHERE id=?""", (order_id,)
    )
    order = cursor.fetchone()
    if not order:
        await callback.answer("Заявка не найдена.", show_alert=True)
        return
    status = order[8] or "Не отработано"
    text_value = (
        f"📋 <b>ЗАЯВКА №{html.escape(str(order[10] or order[0]))}</b>\n"
        f"Статус: {html.escape(str(status))}\n"
        f"{format_order_contact_lines(order[1], order[2], order[5], order[6], order[7])}\n"
        f"📝 {html.escape(str(order[3] or 'Описание не указано'))}"
    )
    await callback.message.answer(
        text_value, parse_mode=ParseMode.HTML,
        reply_markup=get_trash_keyboard(order[0]) if order[9] == 1 else get_order_keyboard(order[0], status, order[7])
    )
    await callback.answer("Заявка открыта")


@dp.callback_query(F.data == "client_card_back")
async def client_card_back(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("⛔ Нет доступа.", show_alert=True)
        return
    await state.set_state(SearchClient.query)
    await callback.message.answer(
        "🔎 Введите имя, телефон, username или Telegram ID клиента.\n"
        "Для отмены нажмите «Отмена»."
    )
    await callback.answer()


async def export_payments(message: Message):
    """Экспорт платежей доступен только владельцу; выгружает историю без секретов API."""
    if not message.from_user or not is_owner(message.from_user.id):
        await message.answer("⛔ Выгрузка оплат доступна только владельцу.")
        return
    cursor.execute("""
        SELECT p.id, p.order_id, COALESCE(o.client_number, ''), p.telegram_id,
               COALESCE(o.name, ''), COALESCE(o.phone, ''), COALESCE(p.provider, ''),
               p.amount, COALESCE(p.currency, 'RUB'), p.status,
               COALESCE(p.provider_payment_id, ''), COALESCE(p.payment_url, ''),
               COALESCE(p.created_at, ''), COALESCE(p.updated_at, ''),
               COALESCE(p.confirmed_at, '')
        FROM payments p LEFT JOIN orders o ON o.id = p.order_id
        ORDER BY p.id DESC
    """)
    rows = cursor.fetchall()
    if not rows:
        await message.answer("💳 Платежей пока нет — Excel не сформирован.")
        return
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Оплаты"
    sheet.append(["ID платежа", "ID заявки", "Личный № заявки", "Telegram ID", "Клиент", "Телефон", "Провайдер", "Сумма", "Валюта", "Статус", "ID операции", "Ссылка на оплату", "Создан", "Обновлён", "Подтверждён"])
    status_names = {"pending":"Ожидает оплаты", "succeeded":"Оплачено", "failed":"Ошибка", "canceled":"Отменено", "refunded":"Возвращено", "creating":"Создаётся счёт", "invoice_error":"Ошибка создания счёта", "offer_sent":"Ожидает принятия предложения"}
    for row in rows:
        values = list(row)
        values[9] = status_names.get(values[9], values[9])
        sheet.append(values)
    from openpyxl.styles import Font, PatternFill, Alignment
    for cell in sheet[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for column in sheet.columns:
        letter = column[0].column_letter
        width = max((len(str(c.value or "")) for c in column), default=10)
        sheet.column_dimensions[letter].width = min(max(width + 2, 12), 42)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for row in sheet.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)
    sheet.row_dimensions[1].height = 32
    output = BytesIO()
    workbook.save(output)
    output.seek(0)
    await message.answer_document(BufferedInputFile(output.read(), filename="Оплаты_BotCraft.xlsx"), caption=f"💳 История оплат BotCraft · записей: {len(rows)}")


@dp.message(Command("export_logs"))
async def export_logs(message: Message):

    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await message.answer("⛔ У тебя нет доступа.")
        return

    user_id = message.from_user.id

    if user_id not in menu_locks:
        menu_locks[user_id] = asyncio.Lock()

    async with menu_locks[user_id]:

        # Удаляем результаты предыдущей функции админки
        for message_type in [
            "admin_orders",
            "admin_stats",
            "admin_history",
            "admin_logs",
            "admin_downloads",
            "admin_help",
            "admin_trash_confirm"
        ]:
            await delete_saved_bot_messages(
                message.bot,
                user_id,
                message.chat.id,
                message_type
            )

        admin_message_ids[user_id] = []

        cursor.execute("""
            SELECT admin_name, action, order_id, date
            FROM admin_logs
            ORDER BY id DESC
        """)

        logs = cursor.fetchall()

        if not logs:
            sent = await message.answer("📋 Журнал действий пока пуст.")

            await save_bot_message(
                user_id,
                message.chat.id,
                sent.message_id,
                "admin_downloads"
            )
            return

        workbook = Workbook()
        sheet = workbook.active
        sheet.title = "Журнал действий"

        headers = [
            "Администратор",
            "Действие",
            "Номер заявки",
            "Дата и время"
        ]

        sheet.append(headers)

        for log in logs:
            admin_name, action, order_id, date = log

            sheet.append([
                admin_name,
                action,
                order_id if order_id is not None else "Не относится к заявке",
                date
            ])

        from openpyxl.styles import Font, PatternFill, Alignment

        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill(
                start_color="305496",
                end_color="305496",
                fill_type="solid"
            )
            cell.alignment = Alignment(
                horizontal="center",
                vertical="center"
            )

        for column in sheet.columns:
            max_length = 0
            column_letter = column[0].column_letter

            for cell in column:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))

            sheet.column_dimensions[column_letter].width = min(max_length + 3, 50)

        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions

        for row in sheet.iter_rows(min_row=2):
            for cell in row:
                cell.alignment = Alignment(
                    vertical="top",
                    wrap_text=True
                )

        sheet.row_dimensions[1].height = 30

        for row_number in range(2, sheet.max_row + 1):
            sheet.row_dimensions[row_number].height = 35

        file = BytesIO()
        workbook.save(file)
        file.seek(0)

        document = BufferedInputFile(
            file.read(),
            filename="Журнал_действий.xlsx"
        )

        # Обновляем админ-панель
        panel_message = await refresh_admin_panel(
            message.bot,
            message.chat.id,
            user_id
        )

        await save_bot_message(
            user_id,
            message.chat.id,
            panel_message.message_id,
            "admin_mode"
        )

        # Отправляем Excel
        sent_message = await message.answer_document(
            document,
            caption=f"📊 Экспорт журнала действий. Всего записей: {len(logs)}"
        )

        await save_bot_message(
            user_id,
            message.chat.id,
            sent_message.message_id,
            "admin_downloads"
        )

@dp.message(F.text == "📜 Журнал действий")
async def admin_logs_button(message: Message):

    if message.from_user.id not in ADMIN_IDS:
        return

    new_message = message.model_copy(
        update={"text": "/admin_logs"}
    )

    await show_admin_logs(new_message)

@dp.message(F.text == "📥 Скачать заявки")
async def export_orders_button(message: Message):
    if message.from_user.id not in ADMIN_IDS:
        return

    new_message = message.model_copy(
        update={"text": "/export_orders"}
    )

    await export_orders(new_message)

@dp.message(F.text == "📥 Скачать журнал Excel")
async def export_logs_button(message: Message):
    await export_logs(message)

@dp.message(F.text == "❓ Помощь")
async def admin_help_button(message: Message):
    await admin_help(message)

class SaveOutgoingMessages(BaseRequestMiddleware):
    async def __call__(self, make_request, bot, method):
        result = await make_request(bot, method)
        prefix = "💬 Сообщение от администратора:\n\n"
        if isinstance(method, SendMessage) and method.text and method.text.startswith(prefix):
            try:
                telegram_id = int(method.chat_id)
                cursor.execute(
                    "SELECT admin_id, session_id FROM active_chats WHERE telegram_id=? AND status='active'",
                    (telegram_id,)
                )
                active_chat = cursor.fetchone()
                if active_chat and active_chat[1]:
                    message_text = method.text[len(prefix):]
                    save_conversation_message(telegram_id, active_chat[0], "Администратор", message_text, active_chat[1])
                    sent_id = getattr(result, "message_id", None)
                    if sent_id:
                        track_chat_session_message(active_chat[1], telegram_id, sent_id)
            except Exception as exc:
                print(f"Не удалось сохранить сообщение администратора в сессии: {exc}")
        return result


# ==========================
# ИНТЕГРАЦИЯ LAVA.TOP API
# ==========================

def _lava_create_invoice_sync(email, amount, currency):
    """Создаёт счёт Lava.top. Выполняется в отдельном потоке, чтобы не блокировать polling."""
    if not LAVA_API_KEY or not LAVA_OFFER_ID:
        raise RuntimeError("Не заполнены LAVA_API_KEY и LAVA_OFFER_ID в настройках файла.")
    payload = {
        "email": email,
        "offerId": LAVA_OFFER_ID,
        "currency": currency,
        "amount": round(float(amount), 2),
    }
    if LAVA_PAYMENT_PROVIDER:
        payload["paymentProvider"] = LAVA_PAYMENT_PROVIDER
    request = urllib.request.Request(
        "https://gate.lava.top/api/v3/invoice",
        data=json.dumps(payload).encode("utf-8"),
        headers={
            "Accept": "application/json",
            "Content-Type": "application/json",
            "X-Api-Key": LAVA_API_KEY,
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(request, timeout=25) as response:
            raw = response.read().decode("utf-8", errors="replace")
            data = json.loads(raw) if raw else {}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:700]
        raise RuntimeError(f"Lava.top вернула HTTP {exc.code}: {detail}")
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Не удалось связаться с Lava.top: {exc.reason}")

    # API может возвращать поля в обёртке data/result; ищем ссылку и ID безопасно.
    def walk(obj):
        if isinstance(obj, dict):
            yield obj
            for value in obj.values():
                yield from walk(value)
        elif isinstance(obj, list):
            for value in obj:
                yield from walk(value)
    invoice_url = None
    invoice_id = None
    url_keys = ("url", "invoiceUrl", "invoice_url", "paymentUrl", "payment_url", "paymentLink", "payUrl", "link")
    id_keys = ("id", "invoiceId", "invoice_id", "contractId", "contract_id")
    for item in walk(data):
        if invoice_url is None:
            for key in url_keys:
                value = item.get(key)
                if isinstance(value, str) and value.startswith("https://"):
                    invoice_url = value
                    break
        if invoice_id is None:
            for key in id_keys:
                value = item.get(key)
                if isinstance(value, (str, int)) and str(value).strip():
                    invoice_id = str(value)
                    break
    if not invoice_url:
        raise RuntimeError("Lava.top ответила, но в ответе не найдена платёжная ссылка. Проверьте ответ в кабинете/API.")
    if not invoice_id or not re.fullmatch(r"[0-9a-fA-F-]{36}", str(invoice_id)):
        raise RuntimeError(
            "Lava.top не вернула корректный UUID счёта. Счёт не будет сохранён как проверяемый; "
            "проверьте формат ответа API в кабинете Lava.top."
        )
    return invoice_url, invoice_id, data


async def create_lava_invoice(email, amount, currency):
    return await asyncio.to_thread(_lava_create_invoice_sync, email, amount, currency)


def _lava_get_invoice_sync(invoice_id):
    """Получает подтверждённый статус счёта из Lava.top API (не из return URL)."""
    if not LAVA_API_KEY:
        raise RuntimeError("Не заполнен LAVA_API_KEY.")
    if not re.fullmatch(r"[0-9a-fA-F-]{36}", str(invoice_id or "")):
        raise RuntimeError("Некорректный ID счёта Lava.top.")
    request = urllib.request.Request(
        f"https://gate.lava.top/api/v1/invoices/{invoice_id}",
        headers={"Accept": "application/json", "X-Api-Key": LAVA_API_KEY},
        method="GET",
    )
    try:
        with urllib.request.urlopen(request, timeout=20) as response:
            raw = response.read().decode("utf-8", errors="replace")
            data = json.loads(raw) if raw else {}
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:500]
        raise RuntimeError(f"Lava.top вернула HTTP {exc.code}: {detail}")
    except urllib.error.URLError as exc:
        raise RuntimeError(f"Не удалось проверить счёт Lava.top: {exc.reason}")
    if not isinstance(data, dict):
        raise RuntimeError("Lava.top вернула неожиданный ответ при проверке счёта.")
    response_id = data.get("id")
    if response_id and str(response_id).lower() != str(invoice_id).lower():
        raise RuntimeError("ID счёта в ответе Lava.top не совпадает с сохранённым.")
    return data


async def get_lava_invoice(invoice_id):
    return await asyncio.to_thread(_lava_get_invoice_sync, invoice_id)


async def lava_payment_watcher(bot):
    """Автоматически проверяет ожидающие счета Lava.top и фиксирует подтверждение.

    Работает через официальный GET API, поэтому для локального запуска в Pydroid
    не требуется публичный HTTPS-адрес или отдельный webhook-приёмник.
    """
    if not LAVA_API_KEY:
        return

    while True:
        try:
            cursor.execute(
                "SELECT p.id, p.order_id, p.telegram_id, p.amount, p.currency, "
                "p.provider_payment_id, p.offer_id, o.client_number "
                "FROM payments p LEFT JOIN orders o ON o.id = p.order_id "
                "WHERE p.provider = 'Lava.top API' "
                "AND p.status = 'pending' AND p.provider_payment_id IS NOT NULL "
                "ORDER BY p.id ASC LIMIT 20"
            )
            pending_rows = cursor.fetchall()

            for row in pending_rows:
                payment_id, order_id, telegram_id, amount, currency, invoice_id, offer_id, client_number = row
                try:
                    invoice = await get_lava_invoice(invoice_id)
                    # Засчитываем оплату только при точном статусе COMPLETED,
                    # как и в ручной кнопке «Проверить оплату».
                    status = str(invoice.get("status", "")).strip().upper()
                    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                    if status == "COMPLETED":
                        cursor.execute(
                            "UPDATE payments SET status = 'succeeded', raw_status = ?, "
                            "updated_at = ?, confirmed_at = ? "
                            "WHERE id = ? AND status = 'pending'",
                            (json.dumps(invoice, ensure_ascii=False)[:4000], now, now, payment_id)
                        )
                        if cursor.rowcount:
                            cursor.execute(
                                "INSERT INTO order_events "
                                "(order_id, actor_id, actor_name, event_type, details, created_at) "
                                "VALUES (?, ?, ?, ?, ?, ?)",
                                (order_id, telegram_id, "Lava.top", "Оплата подтверждена автоматически",
                                 f"Платёж #{payment_id}; сумма {float(amount):.2f} {currency}; Invoice ID {invoice_id}", now)
                            )
                            db.commit()
                            try:
                                await bot.send_message(
                                    telegram_id,
                                    f"🎉 Оплата по вашей заявке №{client_number or order_id} подтверждена! "
                                    "Спасибо за заказ BotCraft. Администратор уведомлён."
                                )
                            except Exception as notify_error:
                                print(f"Не удалось уведомить клиента об оплате #{payment_id}: {notify_error}")
                            try:
                                await bot.send_message(
                                    OWNER_ID,
                                    f"💰 Автоматически подтверждена оплата BotCraft\n"
                                    f"Платёж №{payment_id} · предложение №{offer_id} · заявка ID {order_id}\n"
                                    f"Сумма: {float(amount):,.2f} {currency}\nInvoice ID: {invoice_id}"
                                )
                            except Exception as notify_error:
                                print(f"Не удалось уведомить владельца об оплате #{payment_id}: {notify_error}")

                    elif status in ("FAILED", "CANCELLED", "CANCELED"):
                        new_status = "failed" if status == "FAILED" else "canceled"
                        cursor.execute(
                            "UPDATE payments SET status = ?, raw_status = ?, updated_at = ? "
                            "WHERE id = ? AND status = 'pending'",
                            (new_status, json.dumps(invoice, ensure_ascii=False)[:4000], now, payment_id)
                        )
                        if cursor.rowcount:
                            db.commit()
                            try:
                                await bot.send_message(
                                    telegram_id,
                                    "ℹ️ Платёж по вашему предложению BotCraft не завершён. "
                                    "Если вы уже оплатили, напишите в поддержку — мы проверим операцию."
                                )
                            except Exception as notify_error:
                                print(f"Не удалось уведомить клиента о статусе платежа #{payment_id}: {notify_error}")
                            try:
                                await bot.send_message(
                                    OWNER_ID,
                                    f"⚠️ Платёж BotCraft получил статус {new_status}\n"
                                    f"Платёж №{payment_id} · предложение №{offer_id} · заявка ID {order_id}\n"
                                    f"Сумма: {float(amount):,.2f} {currency}"
                                )
                            except Exception as notify_error:
                                print(f"Не удалось уведомить владельца о статусе платежа #{payment_id}: {notify_error}")

                except Exception as check_error:
                    print(f"Ошибка фоновой проверки Lava.top платежа #{payment_id}: {check_error}")

        except Exception as loop_error:
            print(f"Ошибка фоновой проверки платежей Lava.top: {loop_error}")

        await asyncio.sleep(60)


# ==========================
# ЕДИНЫЙ ЭКРАН МАСТЕРА ПРЕДЛОЖЕНИЙ И КАРТОЧКИ КЛИЕНТА
# ==========================

async def _delete_input_message(message: Message):
    try:
        await message.delete()
    except Exception:
        pass


async def show_offer_wizard_step(message: Message, state: FSMContext, text_value: str, include_cancel: bool = True):
    """Обновляет одно сообщение мастера предложения, не создавая цепочку вопросов."""
    data = await state.get_data()
    prompt_id = data.get("offer_prompt_message_id")
    current_state = await state.get_state()
    step_name = (current_state or "").split(":")[-1]
    rows = []
    if include_cancel and step_name in {"description", "price", "deadline", "payment_terms", "invoice_amount", "payment_url"}:
        rows.append([InlineKeyboardButton(text="↩️ Вернуться на шаг назад", callback_data="offer_wizard_back")])
    if include_cancel:
        rows.append([InlineKeyboardButton(text="✖️ Отменить создание", callback_data="offer_wizard_cancel")])
    markup = InlineKeyboardMarkup(inline_keyboard=rows) if rows else None
    sent = None
    if prompt_id:
        try:
            await message.bot.edit_message_text(
                chat_id=message.chat.id, message_id=prompt_id,
                text=text_value, reply_markup=markup, parse_mode=ParseMode.HTML,
                disable_web_page_preview=True
            )
            sent = True
        except TelegramBadRequest as exc:
            if "message is not modified" in str(exc).lower():
                sent = True
            else:
                print(f"Не удалось обновить шаг предложения: {exc}")
        except Exception as exc:
            print(f"Не удалось обновить шаг предложения: {exc}")
    if not sent:
        await delete_saved_bot_messages(message.bot, message.from_user.id, message.chat.id, "offer_wizard")
        new_message = await message.bot.send_message(
            chat_id=message.chat.id, text=text_value, reply_markup=markup,
            parse_mode=ParseMode.HTML, disable_web_page_preview=True
        )
        prompt_id = new_message.message_id
        await state.update_data(offer_prompt_message_id=prompt_id)
        await save_bot_message(message.from_user.id, message.chat.id, prompt_id, "offer_wizard")
    return prompt_id


def build_offer_client_text(offer_id, client_number, title, description, price, currency, deadline, terms, accepted=False):
    status_line = "<b>✅ ПРЕДЛОЖЕНИЕ ПРИНЯТО</b>\n\n" if accepted else "<b>📄 ИНДИВИДУАЛЬНОЕ ПРЕДЛОЖЕНИЕ</b>\n\n"
    return (
        status_line +
        f"<b>Заявка №{client_number}</b> · Предложение №{offer_id}\n\n"
        f"<b>{html.escape(title or 'Предложение BotCraft')}</b>\n\n"
        f"<b>Что входит:</b>\n{html.escape(description or '—')}\n\n"
        f"💰 <b>Стоимость:</b> {float(price):,.0f} {html.escape(currency or 'RUB')}\n"
        f"⏳ <b>Срок:</b> {html.escape(deadline or 'По согласованию')}\n"
        f"💳 <b>Оплата:</b> {html.escape(terms or 'По согласованию')}\n\n"
        + ("Выберите способ оплаты ниже." if accepted else "Проверьте условия и нажмите «Принять предложение», если всё подходит.")
    )


def offer_payment_choices(offer_id, external_url=None):
    rows = []
    if LAVA_API_KEY and LAVA_OFFER_ID:
        rows.append([InlineKeyboardButton(text="🌋 Оплатить через Lava.top", callback_data=f"pay_lava_{offer_id}")])
    if PAYMENT_PROVIDER_TOKEN and TELEGRAM_YOOKASSA_ALLOWED:
        rows.append([InlineKeyboardButton(text="💳 Оплатить через ЮKassa", callback_data=f"pay_yoo_{offer_id}")])
    if external_url:
        rows.append([InlineKeyboardButton(text="🔗 Внешняя ссылка", url=external_url)])
    return InlineKeyboardMarkup(inline_keyboard=rows) if rows else None


async def edit_offer_client_card(bot, offer_id, telegram_id, text_value, reply_markup=None):
    """Редактирует карточку предложения; при удалённой карточке создаёт одну замену."""
    cursor.execute("SELECT client_message_id FROM service_offers WHERE id = ? AND telegram_id = ?", (offer_id, telegram_id))
    row = cursor.fetchone()
    message_id = row[0] if row else None
    if message_id:
        try:
            await bot.edit_message_text(
                chat_id=telegram_id, message_id=message_id, text=text_value,
                reply_markup=reply_markup, parse_mode=ParseMode.HTML,
                disable_web_page_preview=True
            )
            return message_id
        except TelegramBadRequest as exc:
            if "message is not modified" in str(exc).lower():
                return message_id
            print(f"Карточка предложения {offer_id} недоступна для редактирования: {exc}")
        except Exception as exc:
            print(f"Ошибка редактирования карточки предложения {offer_id}: {exc}")
    await delete_saved_bot_messages(bot, telegram_id, telegram_id, "client_offer")
    sent = await bot.send_message(
        chat_id=telegram_id, text=text_value, reply_markup=reply_markup,
        parse_mode=ParseMode.HTML, disable_web_page_preview=True
    )
    cursor.execute("UPDATE service_offers SET client_message_id = ? WHERE id = ?", (sent.message_id, offer_id))
    db.commit()
    await save_bot_message(telegram_id, telegram_id, sent.message_id, "client_offer")
    return sent.message_id


# ==========================
# ИНДИВИДУАЛЬНЫЕ ПРЕДЛОЖЕНИЯ BOTCRAFT
# ==========================

@dp.message(Command("offer"))
async def offer_create_start(message: Message, state: FSMContext):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await _delete_input_message(message)
        return
    parts = (message.text or "").split(maxsplit=1)
    if len(parts) != 2 or not parts[1].strip().isdigit():
        await state.clear()
        await state.set_state(OfferCreation.order_id)
        await state.update_data(offer_prompt_message_id=None)
        await _delete_input_message(message)
        await show_offer_wizard_step(message, state,
            "📄 <b>Создание предложения</b>\n\nОтправьте номер заявки клиента.\nНапример: <code>125</code>")
        return
    await begin_offer_for_order(message, state, int(parts[1].strip()))


@dp.message(F.text == "📄 Создать предложение")
async def offer_create_button(message: Message, state: FSMContext):
    if not message.from_user or message.from_user.id not in ADMIN_IDS:
        await _delete_input_message(message)
        return
    await state.clear()
    await state.set_state(OfferCreation.order_id)
    await state.update_data(offer_prompt_message_id=None)
    await _delete_input_message(message)
    await show_offer_wizard_step(message, state,
        "📄 <b>Создание предложения</b>\n\nОтправьте номер заявки клиента.\nНапример: <code>125</code>")


async def begin_offer_for_order(message: Message, state: FSMContext, order_id: int):
    cursor.execute(
        "SELECT telegram_id, client_number, status, archived FROM orders WHERE id = ?",
        (order_id,)
    )
    order = cursor.fetchone()
    if not order:
        await _delete_input_message(message)
        if await state.get_state() is None:
            await state.set_state(OfferCreation.order_id)
        await show_offer_wizard_step(message, state, "⚠️ Заявка не найдена. Отправьте корректный номер заявки.")
        return
    telegram_id, client_number, status, archived = order
    if not telegram_id or archived == 1 or status in ("Отменена", "Отменён"):
        await _delete_input_message(message)
        await state.set_state(OfferCreation.order_id)
        await show_offer_wizard_step(message, state, "⚠️ Для этой заявки нельзя создать предложение. Отправьте другой номер заявки.")
        return
    await state.clear()
    await state.update_data(
        offer_order_id=order_id, offer_telegram_id=telegram_id,
        offer_client_number=client_number, offer_prompt_message_id=None
    )
    await state.set_state(OfferCreation.title)
    await _delete_input_message(message)
    await show_offer_wizard_step(message, state,
        f"📄 <b>Предложение для заявки №{client_number}</b>\n\n<b>Шаг 1 из 7 · Название</b>\nНапишите короткое название услуги или проекта.")


@dp.callback_query(F.data == "offer_wizard_back")
async def offer_wizard_back_callback(callback: CallbackQuery, state: FSMContext):
    if not callback.from_user or callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа", show_alert=True)
        return
    current = (await state.get_state() or "").split(":")[-1]
    previous = {
        "description": (OfferCreation.title, "<b>Шаг 1 из 7 · Название</b>\nНапишите короткое название услуги или проекта."),
        "price": (OfferCreation.description, "<b>Шаг 2 из 7 · Состав работ</b>\nОпишите, что именно входит в предложение."),
        "deadline": (OfferCreation.price, "<b>Шаг 3 из 7 · Полная стоимость</b>\nУкажите общую стоимость в рублях. Например: <code>5000</code>"),
        "payment_terms": (OfferCreation.deadline, "<b>Шаг 4 из 7 · Срок выполнения</b>\nНапример: <code>7–10 рабочих дней</code>."),
        "invoice_amount": (OfferCreation.payment_terms, "<b>Шаг 5 из 7 · Условия оплаты</b>\nНапример: <code>50% предоплата, 50% после сдачи</code>."),
        "payment_url": (OfferCreation.invoice_amount, "<b>Шаг 6 из 7 · Сумма первого платежа</b>\nУкажите сумму первого платежа. Она не должна превышать полную стоимость."),
    }
    target = previous.get(current)
    if not target:
        await callback.answer("Назад на этом шаге недоступно", show_alert=True)
        return
    target_state, prompt = target
    await state.set_state(target_state)
    data = await state.get_data()
    step = {"title": "offer_title", "description": "offer_description", "price": "offer_price",
            "deadline": "offer_deadline", "payment_terms": "offer_terms", "invoice_amount": "offer_invoice_amount"}.get(current)
    saved = data.get(step) if step else None
    if saved is not None:
        prompt += f"\n\nТекущее значение: <code>{html.escape(str(saved))}</code>\nОтправьте новое значение или повторите текущее."
    fake_message = callback.message
    await show_offer_wizard_step(fake_message, state, prompt)
    await callback.answer("Возвращаю на предыдущий шаг")


@dp.callback_query(F.data == "offer_wizard_cancel")
async def offer_wizard_cancel_callback(callback: CallbackQuery, state: FSMContext):
    if callback.from_user.id not in ADMIN_IDS:
        await callback.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    await delete_saved_bot_messages(callback.bot, callback.from_user.id, callback.message.chat.id, "offer_wizard")
    try:
        await callback.message.delete()
    except Exception:
        pass
    await callback.answer("Создание предложения отменено")


@dp.message(Command("cancel"), OfferCreation.order_id)
@dp.message(Command("cancel"), OfferCreation.title)
@dp.message(Command("cancel"), OfferCreation.description)
@dp.message(Command("cancel"), OfferCreation.price)
@dp.message(Command("cancel"), OfferCreation.deadline)
@dp.message(Command("cancel"), OfferCreation.payment_terms)
@dp.message(Command("cancel"), OfferCreation.invoice_amount)
@dp.message(Command("cancel"), OfferCreation.payment_url)
async def offer_create_cancel(message: Message, state: FSMContext):
    await state.clear()
    await _delete_input_message(message)
    await delete_saved_bot_messages(message.bot, message.from_user.id, message.chat.id, "offer_wizard")
    if is_owner(message.from_user.id):
        await show_owner_panel(message, notice="Создание предложения отменено.")
    else:
        await refresh_admin_panel(message.bot, message.chat.id, message.from_user.id, notice="Создание предложения отменено.")


@dp.message(OfferCreation.order_id)
async def offer_order_id_step(message: Message, state: FSMContext):
    raw = (message.text or "").strip()
    if not raw.isdigit():
        await _delete_input_message(message)
        await show_offer_wizard_step(message, state, "⚠️ Нужен числовой номер заявки. Попробуйте ещё раз.")
        return
    await begin_offer_for_order(message, state, int(raw))


@dp.message(OfferCreation.title)
async def offer_title_step(message: Message, state: FSMContext):
    value = (message.text or "").strip()
    await _delete_input_message(message)
    if not value or value.startswith("/"):
        await show_offer_wizard_step(message, state, "⚠️ Напишите название предложения текстом.")
        return
    await state.update_data(offer_title=value[:200])
    await state.set_state(OfferCreation.description)
    await show_offer_wizard_step(message, state, "<b>Шаг 2 из 7 · Состав работ</b>\nОпишите, что именно входит в предложение.")


@dp.message(OfferCreation.description)
async def offer_description_step(message: Message, state: FSMContext):
    value = (message.text or "").strip()
    await _delete_input_message(message)
    if not value or value.startswith("/"):
        await show_offer_wizard_step(message, state, "⚠️ Напишите описание работ текстом.")
        return
    await state.update_data(offer_description=value[:3000])
    await state.set_state(OfferCreation.price)
    await show_offer_wizard_step(message, state, "<b>Шаг 3 из 7 · Полная стоимость</b>\nУкажите общую стоимость в рублях. Например: <code>5000</code>")


@dp.message(OfferCreation.price)
async def offer_price_step(message: Message, state: FSMContext):
    raw = (message.text or "").strip().replace(" ", "").replace(",", ".")
    await _delete_input_message(message)
    try:
        price = float(raw)
        if not (0 < price <= 100000000):
            raise ValueError
    except ValueError:
        await show_offer_wizard_step(message, state, "⚠️ Введите сумму больше нуля. Например: <code>5000</code>")
        return
    await state.update_data(offer_price=price)
    await state.set_state(OfferCreation.deadline)
    await show_offer_wizard_step(message, state, "<b>Шаг 4 из 7 · Срок выполнения</b>\nНапример: <code>7–10 рабочих дней</code>.")


@dp.message(OfferCreation.deadline)
async def offer_deadline_step(message: Message, state: FSMContext):
    value = (message.text or "").strip()
    await _delete_input_message(message)
    if not value or value.startswith("/"):
        await show_offer_wizard_step(message, state, "⚠️ Укажите срок выполнения текстом.")
        return
    await state.update_data(offer_deadline=value[:200])
    await state.set_state(OfferCreation.payment_terms)
    await show_offer_wizard_step(message, state, "<b>Шаг 5 из 7 · Условия оплаты</b>\nНапример: <code>50% предоплата, 50% после сдачи</code>.")


@dp.message(OfferCreation.payment_terms)
async def offer_terms_step(message: Message, state: FSMContext):
    value = (message.text or "").strip()
    await _delete_input_message(message)
    if not value or value.startswith("/"):
        await show_offer_wizard_step(message, state, "⚠️ Укажите условия оплаты текстом.")
        return
    await state.update_data(offer_terms=value[:500])
    await state.set_state(OfferCreation.invoice_amount)
    await show_offer_wizard_step(message, state,
        "<b>Шаг 6 из 7 · Сумма первого платежа</b>\nУкажите сумму, которую клиент должен оплатить сейчас. Для полной оплаты укажите всю стоимость, для предоплаты — её размер.\nОстаток можно будет выставить отдельно.")


@dp.message(OfferCreation.invoice_amount)
async def offer_invoice_amount_step(message: Message, state: FSMContext):
    raw = (message.text or "").strip().replace(" ", "").replace(",", ".")
    await _delete_input_message(message)
    try:
        amount = float(raw)
        if not (0 < amount <= 100000000):
            raise ValueError
    except ValueError:
        await show_offer_wizard_step(message, state, "⚠️ Введите корректную сумму больше нуля. Например: <code>2500</code>.")
        return
    data = await state.get_data()
    if amount > float(data.get("offer_price", 0)):
        await show_offer_wizard_step(message, state, "⚠️ Первый платёж не может быть больше полной стоимости. Введите сумму ещё раз.")
        return
    await state.update_data(offer_invoice_amount=amount)
    await state.set_state(OfferCreation.payment_url)
    await show_offer_wizard_step(message, state,
        "<b>Шаг 7 из 7 · Дополнительная ссылка</b>\nОтправьте внешнюю ссылку на оплату, начинающуюся с https://, или символ <code>—</code>, если используете подключённый способ оплаты.")


@dp.message(OfferCreation.payment_url)
async def offer_payment_url_step(message: Message, state: FSMContext):
    value = (message.text or "").strip()
    await _delete_input_message(message)
    if value == "—":
        payment_url = None
    elif re.match(r"^https://\S+$", value):
        payment_url = value
    else:
        await show_offer_wizard_step(message, state, "⚠️ Отправьте ссылку https:// или символ <code>—</code>.")
        return

    data = await state.get_data()
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    try:
        cursor.execute(
            "INSERT INTO service_offers "
            "(order_id, telegram_id, created_by, title, description, price, currency, deadline, payment_terms, payment_url, status, created_at, updated_at, invoice_amount) "
            "VALUES (?, ?, ?, ?, ?, ?, 'RUB', ?, ?, ?, 'sent', ?, ?, ?)",
            (data["offer_order_id"], data["offer_telegram_id"], message.from_user.id,
             data["offer_title"], data["offer_description"], data["offer_price"],
             data["offer_deadline"], data["offer_terms"], payment_url, now, now, data["offer_invoice_amount"])
        )
        offer_id = cursor.lastrowid
        if payment_url:
            cursor.execute(
                "INSERT INTO payments "
                "(offer_id, order_id, telegram_id, provider, amount, currency, status, payment_url, created_at, updated_at) "
                "VALUES (?, ?, ?, ?, ?, 'RUB', 'offer_sent', ?, ?, ?)",
                (offer_id, data["offer_order_id"], data["offer_telegram_id"],
                 "Внешняя платёжная ссылка", data["offer_invoice_amount"], payment_url, now, now)
            )
        cursor.execute(
            "INSERT INTO order_events (order_id, actor_id, actor_name, event_type, details, created_at) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (data["offer_order_id"], message.from_user.id, message.from_user.full_name,
             "Предложение отправлено", f"{data['offer_price']:.2f} RUB; предложение #{offer_id}", now)
        )
        db.commit()
    except Exception as exc:
        db.rollback()
        await show_offer_wizard_step(message, state, f"⚠️ Не удалось сохранить предложение: {html.escape(str(exc)[:300])}\n\nМожно повторить последний шаг или отменить создание.")
        return

    client_keyboard = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✅ Принять предложение", callback_data=f"offer_accept_{offer_id}")
    ]])
    client_text = build_offer_client_text(offer_id, data["offer_client_number"],
        data["offer_title"], data["offer_description"], data["offer_price"], "RUB",
        data["offer_deadline"], data["offer_terms"], accepted=False)
    try:
        sent_client = await message.bot.send_message(
            chat_id=data["offer_telegram_id"], text=client_text, reply_markup=client_keyboard,
            parse_mode=ParseMode.HTML, disable_web_page_preview=True
        )
        cursor.execute("UPDATE service_offers SET client_message_id = ? WHERE id = ?", (sent_client.message_id, offer_id))
        db.commit()
        await save_bot_message(data["offer_telegram_id"], data["offer_telegram_id"], sent_client.message_id, "client_offer")
        log_admin_action(message.from_user, "Отправил индивидуальное предложение", data["offer_order_id"])
        await delete_saved_bot_messages(message.bot, message.from_user.id, message.chat.id, "offer_wizard")
        notice = f"✅ Предложение №{offer_id} отправлено клиенту по заявке №{data['offer_client_number']}."
        if is_owner(message.from_user.id):
            await show_owner_panel(message, notice=notice)
        else:
            await refresh_admin_panel(message.bot, message.chat.id, message.from_user.id, notice=notice)
    except Exception as exc:
        await show_offer_wizard_step(message, state,
            f"⚠️ Предложение сохранено, но уведомить клиента не удалось: {html.escape(str(exc)[:250])}")
    await state.clear()


@dp.callback_query(F.data.startswith("offer_accept_"))
async def offer_accept(callback: CallbackQuery):
    try:
        offer_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await callback.answer("Некорректное предложение.", show_alert=True)
        return
    cursor.execute(
        "SELECT telegram_id, order_id, title, description, price, currency, deadline, payment_terms, payment_url, status, invoice_amount, created_by "
        "FROM service_offers WHERE id = ?", (offer_id,)
    )
    offer = cursor.fetchone()
    if not offer or offer[0] != callback.from_user.id:
        await callback.answer("Предложение не найдено.", show_alert=True)
        return
    if offer[9] not in ("sent", "accepted"):
        await callback.answer("Это предложение больше недоступно.", show_alert=True)
        return
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if offer[9] == "sent":
        cursor.execute("UPDATE service_offers SET status = 'accepted', updated_at = ? WHERE id = ?", (now, offer_id))
        cursor.execute(
            "UPDATE payments SET status = 'pending', updated_at = ? "
            "WHERE offer_id = ? AND provider = 'Внешняя платёжная ссылка' AND status = 'offer_sent'",
            (now, offer_id)
        )
        cursor.execute(
            "INSERT INTO order_events (order_id, actor_id, actor_name, event_type, details, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (offer[1], callback.from_user.id, callback.from_user.full_name,
             "Клиент принял предложение", f"Предложение #{offer_id}", now)
        )
        db.commit()
    cursor.execute("SELECT client_number FROM orders WHERE id = ?", (offer[1],))
    client_number_row = cursor.fetchone()
    client_number = client_number_row[0] if client_number_row and client_number_row[0] else offer[1]
    choices = offer_payment_choices(offer_id, offer[8])
    accepted_text = build_offer_client_text(offer_id, client_number, offer[2], offer[3], offer[4],
        offer[5], offer[6], offer[7], accepted=True)
    if not choices:
        accepted_text += "\n\nСпособ оплаты пока не подключён. Администратор свяжется с вами."
    await edit_offer_client_card(callback.bot, offer_id, callback.from_user.id, accepted_text, choices)
    creator_id = offer[11]
    if creator_id:
        try:
            await callback.bot.send_message(creator_id, f"✅ Клиент принял предложение №{offer_id} по заявке #{offer[1]}.")
        except Exception:
            pass
    await callback.answer("Предложение принято!")


@dp.callback_query(F.data.startswith("pay_lava_"))
async def lava_payment_start(callback: CallbackQuery, state: FSMContext):
    try:
        offer_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await callback.answer("Некорректный номер предложения.", show_alert=True)
        return
    cursor.execute(
        "SELECT telegram_id, order_id, price, currency, status, invoice_amount, client_message_id, title, description, deadline, payment_terms, payment_url "
        "FROM service_offers WHERE id = ?", (offer_id,)
    )
    offer = cursor.fetchone()
    if not offer or offer[0] != callback.from_user.id or offer[4] != "accepted":
        await callback.answer("Предложение не найдено или не принято.", show_alert=True)
        return
    if not LAVA_API_KEY or not LAVA_OFFER_ID:
        await callback.answer("Lava.top ещё не настроена владельцем.", show_alert=True)
        return
    await state.clear()
    await state.update_data(lava_offer_id=offer_id, lava_screen_message_id=offer[6] or callback.message.message_id)
    await state.set_state(LavaPayment.email)
    try:
        await callback.message.edit_text(
            f"🌋 <b>Оплата предложения №{offer_id}</b>\n\n"
            f"Сумма к оплате: <b>{float(offer[5] or offer[2]):,.2f} {html.escape(offer[3] or LAVA_CURRENCY)}</b>\n\n"
            "Введите email, который будет указан в платёжном счёте Lava.top.\n"
            "Ваше сообщение с email будет удалено после получения.",
            reply_markup=InlineKeyboardMarkup(inline_keyboard=[[
                InlineKeyboardButton(text="↩️ Назад к предложению", callback_data=f"offer_back_{offer_id}")
            ]]), parse_mode=ParseMode.HTML
        )
    except Exception as exc:
        print(f"Не удалось показать ввод email в карточке предложения: {exc}")
    await callback.answer()


@dp.callback_query(F.data.startswith("offer_back_"))
async def offer_back_from_email(callback: CallbackQuery, state: FSMContext):
    try:
        offer_id = int(callback.data.rsplit("_", 1)[1])
    except Exception:
        await callback.answer("Некорректное предложение.", show_alert=True)
        return
    await state.clear()
    cursor.execute("SELECT telegram_id, order_id, title, description, price, currency, deadline, payment_terms, payment_url, status FROM service_offers WHERE id = ?", (offer_id,))
    offer = cursor.fetchone()
    if not offer or offer[0] != callback.from_user.id:
        await callback.answer("Предложение не найдено.", show_alert=True)
        return
    cursor.execute("SELECT client_number FROM orders WHERE id = ?", (offer[1],))
    cn = cursor.fetchone()
    client_number = cn[0] if cn and cn[0] else offer[1]
    markup = offer_payment_choices(offer_id, offer[8])
    text_value = build_offer_client_text(offer_id, client_number, offer[2], offer[3], offer[4], offer[5], offer[6], offer[7], accepted=True)
    await edit_offer_client_card(callback.bot, offer_id, callback.from_user.id, text_value, markup)
    await callback.answer()


@dp.message(Command("cancel"), LavaPayment.email)
async def lava_payment_cancel(message: Message, state: FSMContext):
    data = await state.get_data()
    offer_id = int(data.get("lava_offer_id", 0) or 0)
    await state.clear()
    await _delete_input_message(message)
    if offer_id:
        cursor.execute("SELECT telegram_id, order_id, title, description, price, currency, deadline, payment_terms, payment_url FROM service_offers WHERE id = ?", (offer_id,))
        offer = cursor.fetchone()
        if offer and offer[0] == message.from_user.id:
            cursor.execute("SELECT client_number FROM orders WHERE id = ?", (offer[1],))
            cn = cursor.fetchone()
            client_number = cn[0] if cn and cn[0] else offer[1]
            await edit_offer_client_card(message.bot, offer_id, message.from_user.id,
                build_offer_client_text(offer_id, client_number, offer[2], offer[3], offer[4], offer[5], offer[6], offer[7], accepted=True),
                offer_payment_choices(offer_id, offer[8]))


@dp.message(LavaPayment.email)
async def lava_payment_email(message: Message, state: FSMContext):
    raw_email = message.text or ""
    email = re.sub(r"[\u200b-\u200f\uFEFF]", "", raw_email).strip()
    await _delete_input_message(message)
    if not re.fullmatch(r"[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?)+", email) or len(email) > 254:
        await show_lava_email_error(message, state, "⚠️ Не удалось распознать email. Проверьте адрес и отправьте его ещё раз. Пример: <code>name@example.com</code>.")
        return
    if "@" in email:
        local_part, domain_part = email.rsplit("@", 1)
        email = local_part + "@" + domain_part.lower()
    data = await state.get_data()
    offer_id = int(data.get("lava_offer_id", 0) or 0)
    cursor.execute(
        "SELECT telegram_id, order_id, title, price, currency, invoice_amount, status, client_message_id "
        "FROM service_offers WHERE id = ?", (offer_id,)
    )
    offer = cursor.fetchone()
    if not offer or offer[0] != message.from_user.id or offer[6] != "accepted":
        await state.clear()
        await _delete_input_message(message)
        return
    amount = float(offer[5] or offer[3])
    cursor.execute("SELECT client_number FROM orders WHERE id = ?", (offer[1],))
    client_number_row = cursor.fetchone()
    client_number = client_number_row[0] if client_number_row and client_number_row[0] else offer[1]
    cursor.execute(
        "SELECT id, payment_url FROM payments WHERE offer_id = ? AND provider = 'Lava.top API' "
        "AND status = 'pending' ORDER BY id DESC LIMIT 1", (offer_id,)
    )
    existing_lava_payment = cursor.fetchone()
    if existing_lava_payment and existing_lava_payment[1]:
        markup = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="💳 Открыть счёт Lava.top", url=existing_lava_payment[1])],
            [InlineKeyboardButton(text="🔄 Проверить оплату", callback_data=f"lava_check_{existing_lava_payment[0]}")]
        ])
        await edit_offer_client_card(message.bot, offer_id, message.from_user.id,
            f"🌋 <b>Счёт Lava.top уже создан</b>\n\nЗаявка №{client_number} · Сумма: <b>{amount:,.2f} {offer[4] or LAVA_CURRENCY}</b>\n\nИспользуйте существующий счёт, чтобы не создавать дубликат.", markup)
        await state.clear()
        return
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cursor.execute(
        "INSERT INTO payments (offer_id, order_id, telegram_id, provider, amount, currency, status, created_at, updated_at) "
        "VALUES (?, ?, ?, 'Lava.top API', ?, ?, 'creating', ?, ?)",
        (offer_id, offer[1], message.from_user.id, amount, offer[4] or LAVA_CURRENCY, now, now)
    )
    payment_id = cursor.lastrowid
    db.commit()
    await edit_offer_client_card(message.bot, offer_id, message.from_user.id,
        "⏳ <b>Создаём счёт Lava.top…</b>\n\nОбычно это занимает несколько секунд. Не отправляйте email повторно.", None)
    try:
        invoice_url, invoice_id, raw = await create_lava_invoice(email, amount, offer[4] or LAVA_CURRENCY)
        cursor.execute(
            "UPDATE payments SET status = 'pending', payment_url = ?, provider_payment_id = ?, raw_status = ?, updated_at = ? WHERE id = ?",
            (invoice_url, invoice_id, json.dumps(raw, ensure_ascii=False)[:4000], datetime.now().strftime("%Y-%m-%d %H:%M:%S"), payment_id)
        )
        db.commit()
        markup = InlineKeyboardMarkup(inline_keyboard=[
            [InlineKeyboardButton(text="💳 Перейти к оплате Lava.top", url=invoice_url)],
            [InlineKeyboardButton(text="🔄 Проверить оплату", callback_data=f"lava_check_{payment_id}")]
        ])
        await edit_offer_client_card(message.bot, offer_id, message.from_user.id,
            f"💳 <b>Счёт создан</b>\n\nЗаявка №{client_number}\nСумма: <b>{amount:,.2f} {offer[4] or LAVA_CURRENCY}</b>\n\nПосле оплаты нажмите «Проверить оплату». Мы подтвердим поступление по данным Lava.top.", markup)
        await message.bot.send_message(OWNER_ID, f"🌋 Создан счёт Lava.top\nПредложение №{offer_id} · платёж №{payment_id}\nСумма: {amount:,.2f} {offer[4] or LAVA_CURRENCY}\nInvoice ID: {invoice_id or 'не получен'}")
        await state.clear()
    except Exception as exc:
        error_text = str(exc)
        cursor.execute(
            "UPDATE payments SET status = 'invoice_error', raw_status = ?, updated_at = ? WHERE id = ?",
            (error_text[:1500], datetime.now().strftime("%Y-%m-%d %H:%M:%S"), payment_id)
        )
        db.commit()
        if "incorrect email" in error_text.lower():
            # HTTP 400 пришёл от Lava.top после отправки корректно сформированного запроса.
            # Не просим бесконечно повторять тот же адрес: сначала нужна проверка оффера в Lava.top.
            await edit_offer_client_card(message.bot, offer_id, message.from_user.id,
                "⚠️ <b>Lava.top отклонила email</b>\n\n"
                "Адрес прошёл проверку формата, но сам сервис вернул ошибку «Incorrect email to purchase».\n\n"
                "Это ответ Lava.top, а не ошибка Telegram. Повторно счёт не создавался. Администратору нужно проверить, разрешён ли этот email для выбранного оффера и корректны ли настройки продукта в Lava.top.",
                InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="↩️ Назад к предложению", callback_data=f"offer_back_{offer_id}")]]))
            await state.clear()
        else:
            await edit_offer_client_card(message.bot, offer_id, message.from_user.id,
                "⚠️ <b>Не удалось создать счёт</b>\n\nПовторно платить не нужно. Администратор получил уведомление и проверит настройки оплаты.",
                InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(text="↩️ К предложению", callback_data=f"offer_back_{offer_id}")]]))
            await state.clear()
        try:
            await message.bot.send_message(OWNER_ID, f"⚠️ Ошибка создания счёта Lava.top для платежа №{payment_id}: {error_text[:700]}")
        except Exception:
            pass


async def show_lava_email_error(message: Message, state: FSMContext, text_value: str, offer_id=None):
    data = await state.get_data()
    offer_id = offer_id or int(data.get("lava_offer_id", 0) or 0)
    markup = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="↩️ Назад к предложению", callback_data=f"offer_back_{offer_id}")
    ]]) if offer_id else None
    await edit_offer_client_card(message.bot, offer_id, message.from_user.id, text_value, markup)
    await state.set_state(LavaPayment.email)
    await state.update_data(lava_offer_id=offer_id)


@dp.callback_query(F.data.startswith("lava_check_"))
async def lava_payment_check(callback: CallbackQuery):
    """Проверяет подтверждённый статус счёта Lava.top и обновляет карточку предложения."""
    if not callback.from_user:
        await callback.answer("Не удалось определить клиента.", show_alert=True)
        return
    try:
        payment_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, AttributeError):
        await callback.answer("Некорректный номер платежа.", show_alert=True)
        return

    cursor.execute(
        "SELECT p.order_id, p.telegram_id, p.amount, p.currency, p.status, "
        "p.provider_payment_id, p.offer_id, o.client_number FROM payments p "
        "LEFT JOIN orders o ON o.id = p.order_id "
        "WHERE p.id = ? AND p.provider = 'Lava.top API'",
        (payment_id,)
    )
    row = cursor.fetchone()
    if not row or row[1] != callback.from_user.id:
        await callback.answer("Платёж не найден.", show_alert=True)
        return
    offer_id = row[6]
    if row[4] == "succeeded":
        await edit_offer_client_card(callback.bot, offer_id, callback.from_user.id,
            f"🎉 <b>Оплата по заявке №{row[7] or row[0]} подтверждена!</b>\n\nСпасибо за заказ. BotCraft получил подтверждение платежа.", None)
        await callback.answer("Оплата уже подтверждена ✅")
        return
    if not row[5]:
        await callback.answer("У счёта пока нет ID для проверки. Обратитесь в поддержку.", show_alert=True)
        return

    await callback.answer("Проверяю оплату…")
    try:
        invoice = await get_lava_invoice(row[5])
    except Exception as exc:
        print(f"Ошибка проверки Lava.top payment {payment_id}: {exc}")
        retry_markup = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(
            text="🔄 Проверить оплату", callback_data=f"lava_check_{payment_id}")]])
        await edit_offer_client_card(callback.bot, offer_id, callback.from_user.id,
            "⚠️ <b>Не удалось получить статус от Lava.top</b>\n\nПопробуйте проверить оплату немного позже.", retry_markup)
        return

    invoice_status = str(invoice.get("status", "")).upper()
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    if invoice_status == "COMPLETED":
        cursor.execute(
            "UPDATE payments SET status = 'succeeded', raw_status = ?, updated_at = ?, confirmed_at = ? "
            "WHERE id = ? AND telegram_id = ? AND status != 'succeeded'",
            (json.dumps(invoice, ensure_ascii=False)[:4000], now, now, payment_id, callback.from_user.id)
        )
        changed = cursor.rowcount
        if changed:
            cursor.execute(
                "INSERT INTO order_events (order_id, actor_id, actor_name, event_type, details, created_at) "
                "VALUES (?, ?, ?, ?, ?, ?)",
                (row[0], callback.from_user.id, callback.from_user.full_name,
                 "Оплата подтверждена Lava.top API",
                 f"Платёж #{payment_id}; сумма {float(row[2]):.2f} {row[3]}; Invoice ID {row[5]}", now)
            )
            db.commit()
            try:
                await callback.bot.send_message(
                    OWNER_ID,
                    f"💰 Оплата BotCraft подтверждена Lava.top\nПлатёж №{payment_id} · предложение №{offer_id} · заявка ID {row[0]}\n"
                    f"Сумма: {float(row[2]):,.2f} {row[3]}\nInvoice ID: {row[5]}"
                )
            except Exception as notify_error:
                print(f"Не удалось уведомить владельца об оплате Lava.top: {notify_error}")
        else:
            db.commit()
        await edit_offer_client_card(callback.bot, offer_id, callback.from_user.id,
            f"🎉 <b>Оплата по заявке №{row[7] or row[0]} подтверждена!</b>\n\nСпасибо за заказ. BotCraft получил подтверждение платежа.", None)
    elif invoice_status == "FAILED":
        cursor.execute(
            "UPDATE payments SET status = 'failed', raw_status = ?, updated_at = ? "
            "WHERE id = ? AND status != 'succeeded'",
            (json.dumps(invoice, ensure_ascii=False)[:4000], now, payment_id)
        )
        db.commit()
        await edit_offer_client_card(callback.bot, offer_id, callback.from_user.id,
            "⚠️ <b>Платёж не завершён</b>\n\nLava.top сообщает, что платёж не был завершён. Если деньги списались, обратитесь в поддержку.", None)
    else:
        retry_markup = InlineKeyboardMarkup(inline_keyboard=[[InlineKeyboardButton(
            text="🔄 Проверить оплату", callback_data=f"lava_check_{payment_id}")]])
        await edit_offer_client_card(callback.bot, offer_id, callback.from_user.id,
            "⏳ <b>Ожидаем подтверждение оплаты</b>\n\nLava.top пока не подтвердила платёж. Если вы уже оплатили, подождите немного и нажмите кнопку ещё раз.", retry_markup)


@dp.callback_query(F.data.startswith("pay_yoo_"))
async def yookassa_payment_start(callback: CallbackQuery):
    # Этот маршрут доступен только после явного подтверждения допустимости услуги
    # и включения токена провайдера владельцем.
    if not PAYMENT_PROVIDER_TOKEN or not TELEGRAM_YOOKASSA_ALLOWED:
        await callback.answer("Оплата ЮKassa внутри Telegram пока отключена.", show_alert=True)
        return
    try:
        offer_id = int(callback.data.rsplit("_", 1)[1])
    except (ValueError, IndexError):
        await callback.answer("Некорректный номер предложения.", show_alert=True)
        return
    cursor.execute("SELECT telegram_id, order_id, title, description, price, currency, invoice_amount, status FROM service_offers WHERE id = ?", (offer_id,))
    offer = cursor.fetchone()
    if not offer or offer[0] != callback.from_user.id or offer[7] != "accepted":
        await callback.answer("Предложение не найдено или не принято.", show_alert=True)
        return
    amount = float(offer[6] or offer[4])
    now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cursor.execute("INSERT INTO payments (offer_id, order_id, telegram_id, provider, amount, currency, status, created_at, updated_at) VALUES (?, ?, ?, 'ЮKassa (Telegram Payments)', ?, 'RUB', 'pending', ?, ?)", (offer_id, offer[1], callback.from_user.id, amount, now, now))
    payment_id = cursor.lastrowid
    db.commit()
    payload = f"botcraft:{payment_id}:{offer_id}:{callback.from_user.id}"
    try:
        await callback.bot.send_invoice(
            chat_id=callback.from_user.id,
            title=(offer[2] or "Заказ BotCraft")[:32],
            description=(offer[3] or "Оплата заказа BotCraft")[:255],
            payload=payload,
            provider_token=PAYMENT_PROVIDER_TOKEN,
            currency="RUB",
            prices=[LabeledPrice(label=(offer[2] or "Услуги BotCraft")[:32], amount=int(round(amount * 100)))],
            start_parameter=f"bc{offer_id}"
        )
    except Exception as exc:
        cursor.execute("UPDATE payments SET status = 'invoice_error', raw_status = ?, updated_at = ? WHERE id = ?", (str(exc)[:1000], now, payment_id))
        db.commit()
        await callback.message.answer("Не удалось выставить счёт. Администратор уведомлён.")
    await callback.answer()


@dp.pre_checkout_query()
async def process_pre_checkout_query(pre_checkout_query: PreCheckoutQuery):
    """Проверяет клиента, предложение, валюту, сумму и состояние платежа."""
    try:
        parts = (pre_checkout_query.invoice_payload or "").split(":")
        if len(parts) != 4 or parts[0] != "botcraft":
            raise ValueError
        payment_id, offer_id, telegram_id = map(int, parts[1:])
    except (ValueError, TypeError):
        await pre_checkout_query.answer(ok=False, error_message="Не удалось проверить счёт. Обратитесь в поддержку.")
        return

    cursor.execute(
        "SELECT p.telegram_id, p.amount, p.currency, p.status, o.status "
        "FROM payments p JOIN service_offers o ON o.id = p.offer_id "
        "WHERE p.id = ? AND p.offer_id = ?", (payment_id, offer_id)
    )
    row = cursor.fetchone()
    expected_amount = int(round(float(row[1]) * 100)) if row else None
    valid = bool(
        row and row[0] == pre_checkout_query.from_user.id == telegram_id
        and row[2] == pre_checkout_query.currency == "RUB"
        and row[3] == "pending" and row[4] == "accepted"
        and expected_amount == pre_checkout_query.total_amount
    )
    if not valid:
        await pre_checkout_query.answer(ok=False, error_message="Счёт устарел или его сумма изменилась. Свяжитесь с поддержкой.")
        return
    await pre_checkout_query.answer(ok=True)


@dp.message(F.successful_payment)
async def process_successful_payment(message: Message):
    """Фиксирует только подтверждённый Telegram платеж; повторные уведомления безопасны."""
    payment = message.successful_payment
    try:
        parts = (payment.invoice_payload or "").split(":")
        if len(parts) != 4 or parts[0] != "botcraft":
            return
        payment_id, offer_id, telegram_id = map(int, parts[1:])
        if message.from_user.id != telegram_id:
            return
        cursor.execute("SELECT order_id, telegram_id, amount, currency, status FROM payments WHERE id = ? AND offer_id = ?",
                       (payment_id, offer_id))
        row = cursor.fetchone()
        if not row or row[1] != telegram_id:
            await message.answer("Платёж получен, но не удалось автоматически сопоставить его с заказом. Поддержка уже уведомлена.")
            await message.bot.send_message(OWNER_ID, f"⚠️ Требуется ручная проверка платежа. Payment ID: {payment_id}; Offer ID: {offer_id}.")
            return
        expected = int(round(float(row[2]) * 100))
        if payment.currency != row[3] or payment.total_amount != expected:
            await message.bot.send_message(OWNER_ID, f"⚠️ Несовпадение суммы/валюты в платеже #{payment_id}. Проверьте вручную.")
            await message.answer("Платёж получен, но данные требуют ручной проверки. Мы свяжемся с вами.")
            return
        if row[4] == "succeeded":
            await message.answer("✅ Этот платёж уже учтён. Спасибо!")
            return
        now = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        provider_id = payment.provider_payment_charge_id or payment.telegram_payment_charge_id
        cursor.execute(
            "UPDATE payments SET status = 'succeeded', provider_payment_id = ?, raw_status = ?, updated_at = ?, confirmed_at = ? WHERE id = ?",
            (provider_id, json.dumps({"provider_payment_charge_id": payment.provider_payment_charge_id,
                                      "telegram_payment_charge_id": payment.telegram_payment_charge_id}, ensure_ascii=False),
             now, now, payment_id)
        )
        cursor.execute("UPDATE service_offers SET status = 'accepted', updated_at = ? WHERE id = ?", (now, offer_id))
        cursor.execute(
            "INSERT INTO order_events (order_id, actor_id, actor_name, event_type, details, created_at) VALUES (?, ?, ?, ?, ?, ?)",
            (row[0], message.from_user.id, message.from_user.full_name, "Оплата подтверждена Telegram/ЮKassa",
             f"Платёж #{payment_id}; сумма {payment.total_amount / 100:.2f} RUB; ID операции {provider_id}", now)
        )
        db.commit()
        await message.answer("🎉 Оплата успешно получена и подтверждена! Спасибо за заказ. Администратор уведомлён.")
        await message.bot.send_message(OWNER_ID,
            f"💰 Успешная оплата BotCraft\nПредложение №{offer_id} · заявка ID {row[0]}\n"
            f"Сумма: {payment.total_amount / 100:.2f} ₽\nID операции ЮKassa: {payment.provider_payment_charge_id or 'не указан'}")
    except Exception as payment_error:
        db.rollback()
        print(f"Ошибка обработки успешного платежа: {payment_error}")
        await message.bot.send_message(OWNER_ID, f"⚠️ Ошибка обработки успешного платежа: {str(payment_error)[:700]}")



async def console_status_monitor(bot, started_at):
    """Компактный статус в консоли: время, доступность Telegram, ping и uptime."""
    while True:
        now = datetime.now().strftime("%H:%M:%S")
        try:
            ping_started = time.perf_counter()
            await bot.get_me()
            ping_ms = round((time.perf_counter() - ping_started) * 1000)
            ping_text = f"{ping_ms} мс"
            connection_text = "ONLINE"
        except Exception:
            ping_text = "нет связи"
            connection_text = "ОЖИДАНИЕ СВЯЗИ"

        uptime_seconds = max(0, int(asyncio.get_running_loop().time() - started_at))
        hours, remainder = divmod(uptime_seconds, 3600)
        minutes, seconds = divmod(remainder, 60)
        uptime_text = f"{hours:02d}:{minutes:02d}:{seconds:02d}"
        print(
            f"\r[{now}] BotCraft | {connection_text} | Ping: {ping_text} | Работаем: {uptime_text}   ",
            end="",
            flush=True
        )
        await asyncio.sleep(30)


def create_database_backup(keep_last=7):
    """Создаёт согласованную SQLite-копию через backup API, не копируя открытый файл напрямую."""
    backup_dir=os.path.join(os.path.dirname(os.path.abspath(__file__)), "backups")
    os.makedirs(backup_dir, exist_ok=True)
    stamp=datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path=os.path.join(backup_dir, f"orders_{stamp}.db")
    target=sqlite3.connect(backup_path)
    try:
        db.backup(target)
        target.commit()
    finally:
        target.close()
    backups=sorted((os.path.join(backup_dir,name) for name in os.listdir(backup_dir) if name.endswith(".db")), key=os.path.getmtime, reverse=True)
    for old_path in backups[max(1,int(keep_last)):]:
        try: os.remove(old_path)
        except OSError as exc: print(f"Не удалось удалить старую резервную копию {old_path}: {exc}")
    print(f"Резервная копия базы создана: {backup_path}")
    return backup_path


async def database_backup_watcher():
    """Создаёт резервную копию раз в сутки; сохраняет последние семь копий."""
    while True:
        await asyncio.sleep(86400)
        try:
            create_database_backup(7)
        except Exception as exc:
            print(f"Ошибка ежедневного резервного копирования: {exc}")


async def main():
    bot = Bot(token=TOKEN)
    try:
        create_database_backup(7)
    except Exception as backup_error:
        print(f"Не удалось создать резервную копию при запуске: {backup_error}")
    backup_task = asyncio.create_task(database_backup_watcher())
    payment_watcher_task = None

    bot.session.middleware(SaveOutgoingMessages())

    started_at = asyncio.get_running_loop().time()
    status_task = None
    print("\n========== BOTCRAFT ORDERS ==========")
    print("Запуск бота и восстановление данных...")

    edit_cancel_keyboard = InlineKeyboardMarkup(
        inline_keyboard=[[
            InlineKeyboardButton(text="❌ Отменить редактирование", callback_data="cancel_edit")
        ]]
    )
    offer_cancel_keyboard = InlineKeyboardMarkup(inline_keyboard=[[
        InlineKeyboardButton(text="✖️ Отменить создание", callback_data="offer_wizard_cancel")
    ]])

    try:
        cursor.execute(
            """
            SELECT DISTINCT telegram_id, chat_id
            FROM bot_messages
            """
        )
        saved_chats = cursor.fetchall()

        await cleanup_saved_messages(bot)

        for user_id, chat_id in saved_chats:

            try:
                fsm_context = dp.fsm.get_context(
                    bot=bot,
                    chat_id=chat_id,
                    user_id=user_id
                )

                current_state = await fsm_context.get_state()
                state_data = await fsm_context.get_data()

                is_fsm = True

                if current_state == Order.name.state:
                    menu_text = "Как вас зовут?"
                    reply_markup = cancel_keyboard

                elif current_state == Order.phone.state:
                    menu_text = "Напишите ваш номер телефона:"
                    reply_markup = cancel_keyboard

                elif current_state == Order.description.state:
                    menu_text = (
                        "Какой Telegram-бот вам нужен? "
                        "Опишите свою идею."
                    )
                    reply_markup = cancel_keyboard

                elif current_state == Order.reply.state:
                    menu_text = (
                        "✉️ Напиши сообщение, "
                        "которое нужно отправить клиенту:"
                    )
                    reply_markup = cancel_keyboard

                elif current_state == Order.edit_phone.state:
                    order_id = state_data.get("edit_order_id", "")
                    menu_text = (
                        f"✏️ Редактирование телефона заявки №{order_id}\n\n"
                        "Введи новый номер телефона:"
                    )
                    reply_markup = edit_cancel_keyboard

                elif current_state == Order.edit_name.state:
                    order_id = state_data.get("edit_order_id", "")
                    menu_text = (
                        f"✏️ Редактирование имени заявки №{order_id}\n\n"
                        "Введи новое имя клиента:"
                    )
                    reply_markup = edit_cancel_keyboard

                elif current_state == Order.edit_description.state:
                    order_id = state_data.get("edit_order_id", "")
                    menu_text = (
                        f"✏️ Редактирование заказа №{order_id}\n\n"
                        "Введи новое описание заказа:"
                    )
                    reply_markup = edit_cancel_keyboard

                elif current_state == Review.text.state:
                    menu_text = (
                        "⭐ Продолжаем оформление отзыва.\n"
                        "Напишите текст отзыва или отправьте «Пропустить».\n"
                        "Для отмены используйте /cancel, если команда доступна в текущем шаге."
                    )
                    reply_markup = keyboard

                elif current_state == Review.consent.state:
                    menu_text = (
                        "🔒 Выберите, разрешаете ли вы анонимную публикацию отзыва.\n"
                        "Используйте кнопки в предыдущем сообщении. Если они недоступны, "
                        "напишите в поддержку."
                    )
                    reply_markup = keyboard

                elif current_state == OfferCreation.order_id.state:
                    menu_text = "📄 Создание предложения. Отправьте номер заявки клиента или /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == OfferCreation.title.state:
                    menu_text = "📄 Продолжаем создание предложения. Шаг 1/7: напишите название предложения. Для отмены — /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == OfferCreation.description.state:
                    menu_text = "📄 Шаг 2/7: опишите работы, входящие в предложение. Для отмены — /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == OfferCreation.price.state:
                    menu_text = "📄 Шаг 3/7: укажите общую стоимость предложения в рублях. Для отмены — /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == OfferCreation.deadline.state:
                    menu_text = "📄 Шаг 4/7: укажите срок выполнения. Для отмены — /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == OfferCreation.payment_terms.state:
                    menu_text = "📄 Шаг 5/7: укажите условия оплаты. Для отмены — /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == OfferCreation.invoice_amount.state:
                    menu_text = "📄 Шаг 6/7: укажите сумму текущего платежа в рублях. Для отмены — /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == OfferCreation.payment_url.state:
                    menu_text = "📄 Шаг 7/7: отправьте ссылку https:// на оплату или символ —. Для отмены — /cancel."
                    reply_markup = offer_cancel_keyboard

                elif current_state == LavaPayment.email.state:
                    menu_text = "🌋 <b>Продолжаем оплату Lava.top</b>\n\nВведите email для платёжного счёта. Для отмены используйте кнопку возврата."
                    reply_markup = None

                elif current_state == OwnerAdminManagement.add_admin_id.state:
                    menu_text = "🛡 Продолжаем добавление администратора. Отправьте числовой Telegram ID или /cancel."
                    reply_markup = get_admin_reply_keyboard(user_id)

                else:
                    is_fsm = False

                    if user_id in ADMIN_IDS:
                        cursor.execute(
                            """
                            SELECT mode
                            FROM admin_modes
                            WHERE telegram_id = ?
                            """,
                            (user_id,)
                        )

                        result = cursor.fetchone()

                        if result and result[0] == "admin":
                            reply_markup = ReplyKeyboardRemove()
                            menu_text = (
                                "🔐 Администратор, панель восстановлена!"
                            )
                        else:
                            reply_markup = ReplyKeyboardRemove()
                            menu_text = (
                                "Вы находитесь в клиентском режиме. "
                                "Выберите нужный раздел 👇"
                            )

                    else:
                        reply_markup = keyboard
                        menu_text = (
                            "🤖 ГЛАВНОЕ МЕНЮ\n\n"
                            "Рады помочь вам! Выберите нужный раздел 👇"
                        )

                # Удаляем предыдущий вопрос оформления
                if is_fsm:
                    old_message_id = state_data.get(
                        "last_bot_message_id"
                    )

                    if old_message_id:
                        try:
                            await bot.delete_message(
                                chat_id=chat_id,
                                message_id=old_message_id
                            )
                        except Exception:
                            pass

                if is_fsm:
                    await delete_saved_bot_messages(
                        bot,
                        user_id,
                        chat_id,
                        "startup_fsm"
                    )

                elif user_id in ADMIN_IDS:
                    await delete_saved_bot_messages(
                        bot,
                        user_id,
                        chat_id,
                        "startup_menu"
                    )

                # Для обычного клиента постоянное меню не удаляем:
                # cleanup_saved_messages уже удалил временные экраны,
                # а закреплённое главное меню должно остаться на месте.

                # Обычные меню и панели не нужно повторно отправлять
                # каждому пользователю при каждом запуске бота.
                # Reply-клавиатура Telegram сохраняется после перезапуска.
                # Восстанавливаем только незавершённый шаг FSM, иначе
                # появляются лишние сообщения «панель восстановлена»
                # и «главное меню».
                if not is_fsm:
                    continue

                offer_states = {
                    OfferCreation.order_id.state, OfferCreation.title.state,
                    OfferCreation.description.state, OfferCreation.price.state,
                    OfferCreation.deadline.state, OfferCreation.payment_terms.state,
                    OfferCreation.invoice_amount.state, OfferCreation.payment_url.state
                }
                if current_state == LavaPayment.email.state:
                    offer_id = int(state_data.get("lava_offer_id", 0) or 0)
                    if offer_id:
                        await edit_offer_client_card(
                            bot, offer_id, user_id, menu_text,
                            InlineKeyboardMarkup(inline_keyboard=[[
                                InlineKeyboardButton(text="↩️ Назад к предложению", callback_data=f"offer_back_{offer_id}")
                            ]])
                        )
                    continue

                sent_message = await bot.send_message(
                    chat_id=chat_id, text=menu_text, reply_markup=reply_markup,
                    disable_notification=True,
                    parse_mode=ParseMode.HTML if current_state in offer_states else None
                )
                if current_state in offer_states:
                    await fsm_context.update_data(offer_prompt_message_id=sent_message.message_id)
                    await save_bot_message(user_id, chat_id, sent_message.message_id, "offer_wizard")
                else:
                    await fsm_context.update_data(last_bot_message_id=sent_message.message_id)
                    await save_bot_message(user_id, chat_id, sent_message.message_id, "startup_fsm")

            except Exception as e:
                print(
                    f"Не удалось восстановить чат "
                    f"{user_id}: {e}"
                )

        if LAVA_API_KEY:
            payment_watcher_task = asyncio.create_task(lava_payment_watcher(bot))
            payments_status = "Lava.top: включена"
        else:
            payments_status = "Lava.top: выключена"

        print(f"Готово | Администраторов: {len(ADMIN_IDS)} | {payments_status}")
        print("Статус обновляется каждые 30 секунд. Ошибки будут выводиться отдельными строками.")
        status_task = asyncio.create_task(console_status_monitor(bot, started_at))
        await dp.start_polling(bot)

    finally:
        if backup_task:
            backup_task.cancel()
            try:
                await backup_task
            except asyncio.CancelledError:
                pass
        if status_task:
            status_task.cancel()
            try:
                await status_task
            except asyncio.CancelledError:
                pass
        print("\nОстановка BotCraft...")
        if payment_watcher_task:
            payment_watcher_task.cancel()
            try:
                await payment_watcher_task
            except asyncio.CancelledError:
                pass
        await bot.session.close()
        print("BotCraft остановлен.")


if __name__ == "__main__":
    asyncio.run(main())