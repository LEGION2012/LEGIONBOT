from aiohttp import web
import asyncio
import datetime
import os
import aiosqlite
from openpyxl import Workbook
from aiogram import Bot, Dispatcher, F
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)
from aiogram.types.input_file import FSInputFile

BOT_TOKEN = os.getenv("BOT_TOKEN", "8986650262:AAG-TzCHLDLMu8NVSmfRRdJFxF9zjMtbgOw")
ADMIN_ID = int(os.getenv("ADMIN_ID", "6867185405"))
STORE_URL = "https://ваш-магазин.рф"
ANKETA_FILE = "anketa.docx"
DB_PATH = "club_bot.db"

GROUP_SQUAD = "squad"
GROUP_VISITORS = "visitors"

BRANCH_1 = "branch_1"
BRANCH_2 = "branch_2"

ADMIN_ORDER_ENABLED = False


class RegistrationStates(StatesGroup):
    waiting_child_name = State()
    waiting_dob = State()
    waiting_weight = State()


class BroadcastStates(StatesGroup):
    waiting_group_text = State()


class PollStates(StatesGroup):
    waiting_question = State()
    waiting_options = State()


class OrderStates(StatesGroup):
    waiting_gear_details = State()


class PaymentStates(StatesGroup):
    waiting_receipt = State()


def current_month_key() -> str:
    now = datetime.datetime.now()
    return f"{now.year:04d}-{now.month:02d}"


def current_timestamp() -> str:
    return datetime.datetime.now().strftime("%Y-%m-%d %H:%M")


def group_label(group_code: str | None) -> str:
    if group_code == GROUP_SQUAD:
        return "Сборная"
    if group_code == GROUP_VISITORS:
        return "Посетители"
    return "Не распределен"


def branch_label(branch_code: str | None) -> str:
    if branch_code == BRANCH_1:
        return "Легион Малиновского"
    if branch_code == BRANCH_2:
        return "Легион Таирова"
    return "Не выбран"


def audience_label(target: str) -> str:
    if target == "all":
        return "Весь клуб"
    if target == "squad":
        return "Сборная"
    if target.startswith("branch:"):
        return branch_label(target.split(":", 1)[1])
    return target


async def notify_admin(bot: Bot, text: str) -> None:
    try:
        await bot.send_message(ADMIN_ID, text, parse_mode="HTML")
    except Exception:
        pass


async def init_db() -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                tg_id INTEGER PRIMARY KEY,
                full_name TEXT,
                username TEXT,
                branch TEXT DEFAULT NULL,
                group_name TEXT DEFAULT NULL,
                paid_month TEXT DEFAULT NULL,
                paid_at TEXT DEFAULT NULL,
                is_squad INTEGER DEFAULT 0,
                child_name TEXT DEFAULT NULL,
                dob TEXT DEFAULT NULL,
                weight TEXT DEFAULT NULL
            )
            """
        )
        cur = await db.execute("PRAGMA table_info(users)")
        cols = {row[1] for row in await cur.fetchall()}
        if "child_name" not in cols:
            await db.execute("ALTER TABLE users ADD COLUMN child_name TEXT DEFAULT NULL")
        if "dob" not in cols:
            await db.execute("ALTER TABLE users ADD COLUMN dob TEXT DEFAULT NULL")
        if "weight" not in cols:
            await db.execute("ALTER TABLE users ADD COLUMN weight TEXT DEFAULT NULL")

        await db.execute(
            """
            CREATE TABLE IF NOT EXISTS blacklist (
                tg_id INTEGER PRIMARY KEY
            )
            """
        )
        await db.execute(
            """
            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                tg_id INTEGER,
                full_name TEXT,
                username TEXT,
                details TEXT,
                created_at TEXT
            )
            """
        )
        await db.commit()


async def is_blacklisted(tg_id: int) -> bool:
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT 1 FROM blacklist WHERE tg_id = ?", (tg_id,))
        return bool(await cur.fetchone())


async def upsert_user(tg_id: int, full_name: str, username: str | None) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            """
            INSERT INTO users (tg_id, full_name, username)
            VALUES (?, ?, ?)
            ON CONFLICT(tg_id) DO UPDATE SET
                full_name = excluded.full_name,
                username = excluded.username
            """,
            (tg_id, full_name, username),
        )
        await db.commit()


async def set_user_branch(tg_id: int, branch: str) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            "UPDATE users SET branch = ? WHERE tg_id = ?",
            (branch, tg_id),
        )
        await db.commit()


async def set_user_child_info(tg_id: int, child_name: str, dob: str) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            "UPDATE users SET child_name = ?, dob = ? WHERE tg_id = ?",
            (child_name, dob, tg_id),
        )
        await db.commit()


async def delete_and_blacklist_user(tg_id: int) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute("DELETE FROM users WHERE tg_id = ?", (tg_id,))
        await db.execute("INSERT OR IGNORE INTO blacklist (tg_id) VALUES (?)", (tg_id,))
        await db.commit()


async def set_user_group(tg_id: int, group_name: str, is_squad: int) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            "UPDATE users SET group_name = ?, is_squad = ? WHERE tg_id = ?",
            (group_name, is_squad, tg_id),
        )
        await db.commit()


async def set_payment_status(tg_id: int, paid_month: str | None, paid_at: str | None) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            "UPDATE users SET paid_month = ?, paid_at = ? WHERE tg_id = ?",
            (paid_month, paid_at, tg_id),
        )
        await db.commit()


async def toggle_payment(tg_id: int) -> bool:
    month_key = current_month_key()
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT paid_month FROM users WHERE tg_id = ?", (tg_id,))
        row = await cur.fetchone()
        is_paid_now = bool(row and row[0] == month_key)
        new_month = None if is_paid_now else month_key
        new_time = None if is_paid_now else current_timestamp()
        await db.execute(
            "UPDATE users SET paid_month = ?, paid_at = ? WHERE tg_id = ?",
            (new_month, new_time, tg_id),
        )
        await db.commit()
        return not is_paid_now


async def update_squad_data(
    tg_id: int,
    child_name: str | None = None,
    dob: str | None = None,
    weight: str | None = None,
) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        if child_name and dob:
            await db.execute(
                "UPDATE users SET child_name = ?, dob = ?, weight = ? WHERE tg_id = ?",
                (child_name, dob, weight, tg_id),
            )
        else:
            await db.execute(
                "UPDATE users SET weight = ? WHERE tg_id = ?",
                (weight, tg_id),
            )
        await db.commit()


async def save_gear_order(
    tg_id: int,
    full_name: str,
    username: str | None,
    details: str,
) -> None:
    async with aiosqlite.connect(DB_PATH) as db:
        await db.execute(
            """
            INSERT INTO orders (tg_id, full_name, username, details, created_at)
            VALUES (?, ?, ?, ?, ?)
            """,
            (tg_id, full_name, username or "", details, current_timestamp()),
        )
        await db.commit()


async def get_audience_ids(target: str) -> list[int]:
    query = "SELECT tg_id FROM users"
    params: tuple = ()
    if target == "squad":
        query += " WHERE is_squad = 1"
    elif target.startswith("branch:"):
        branch_code = target.split(":", 1)[1]
        query += " WHERE branch = ?"
        params = (branch_code,)

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(query, params)
        rows = await cur.fetchall()
    return [row[0] for row in rows]


async def generate_excel_report(filepath: str = "club_report.xlsx") -> str:
    wb = Workbook()

    ws_users = wb.active
    ws_users.title = "Пользователи и оплаты"
    ws_users.append([
        "TG ID",
        "Имя родителя",
        "Username",
        "Филиал",
        "Группа",
        "ФИО ребенка",
        "Дата рождения",
        "Оплаченный месяц",
        "Дата/время оплаты",
    ])

    ws_squad = wb.create_sheet("Сборная")
    ws_squad.append([
        "TG ID",
        "Имя родителя",
        "Username",
        "Филиал",
        "ФИО ребенка",
        "Дата рождения",
        "Вес (кг)",
    ])

    ws_orders = wb.create_sheet("Заказы экипировки")
    ws_orders.append(["ID заказа", "TG ID", "Имя", "Username", "Состав заказа", "Дата/время"])

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, username, branch, group_name, child_name, dob, paid_month, paid_at FROM users ORDER BY full_name"
        )
        for row in await cur.fetchall():
            ws_users.append([
                row[0],
                row[1],
                row[2] or "",
                branch_label(row[3]),
                group_label(row[4]),
                row[5] or "",
                row[6] or "",
                row[7] or "",
                row[8] or "",
            ])

        cur = await db.execute(
            "SELECT tg_id, full_name, username, branch, child_name, dob, weight FROM users WHERE is_squad = 1 ORDER BY full_name"
        )
        for row in await cur.fetchall():
            ws_squad.append([
                row[0],
                row[1],
                row[2] or "",
                branch_label(row[3]),
                row[4] or "",
                row[5] or "",
                row[6] or "",
            ])

        cur = await db.execute(
            "SELECT id, tg_id, full_name, username, details, created_at FROM orders ORDER BY id DESC"
        )
        for row in await cur.fetchall():
            ws_orders.append(list(row))

    wb.save(filepath)
    return filepath


def select_branch_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(text="📍 Легион Малиновского", callback_data=f"branch:{BRANCH_1}"),
                InlineKeyboardButton(text="📍 Легион Таирова", callback_data=f"branch:{BRANCH_2}"),
            ]
        ]
    )


def main_menu_kb(is_squad: bool) -> InlineKeyboardMarkup:
    keyboard = [
        [InlineKeyboardButton(text="📢 Сообщить об отсутствии", callback_data="user:absent")],
        [InlineKeyboardButton(text="💳 Подтвердить оплату за месяц", callback_data="user:pay")],
        [InlineKeyboardButton(text="🛒 Магазин атрибутики", url=STORE_URL)],
        [InlineKeyboardButton(text="📋 Скачать анкету (Word)", callback_data="user:anketa")],
        [InlineKeyboardButton(text="🛡 Заказ экипировки", callback_data="user:order_menu")],
    ]
    if is_squad:
        keyboard.insert(
            4,
            [InlineKeyboardButton(text="🏆 Записаться на соревнования", callback_data="squad:comp")],
        )
    return InlineKeyboardMarkup(inline_keyboard=keyboard)


def payment_receipt_kb() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="Пропустить (без чека)", callback_data="user:pay_skip_receipt")]
        ]
    )


def admin_assign_kb(target_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="Сборная (Легион Малиновского)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_1}:{GROUP_SQUAD}",
                ),
                InlineKeyboardButton(
                    text="Посетители (Легион Малиновского)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_1}:{GROUP_VISITORS}",
                ),
            ],
            [
                InlineKeyboardButton(
                    text="Сборная (Легион Таирова)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_2}:{GROUP_SQUAD}",
                ),
                InlineKeyboardButton(
                    text="Посетители (Легион Таирова)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_2}:{GROUP_VISITORS}",
                ),
            ],
        ]
    )


def admin_menu_kb() -> InlineKeyboardMarkup:
    order_btn_text = (
        "🛑 Прием заказов экипировки: ВКЛ (выключить)"
        if ADMIN_ORDER_ENABLED
        else "🟢 Прием заказов экипировки: ВЫКЛ (включить)"
    )
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="👥 Новые пользователи", callback_data="adm:new_users")],
            [InlineKeyboardButton(text="💳 Оплаты за текущий месяц", callback_data="adm:payments")],
            [InlineKeyboardButton(text="📨 Рассылка: Весь клуб", callback_data="adm:bcast:all")],
            [InlineKeyboardButton(text="📨 Рассылка: Легион Малиновского", callback_data=f"adm:bcast:branch:{BRANCH_1}")],
            [InlineKeyboardButton(text="📨 Рассылка: Легион Таирова", callback_data=f"adm:bcast:branch:{BRANCH_2}")],
            [InlineKeyboardButton(text="📊 Голосование: Весь клуб", callback_data="adm:poll:all")],
            [InlineKeyboardButton(text="📊 Голосование: Легион Малиновского", callback_data=f"adm:poll:branch:{BRANCH_1}")],
            [InlineKeyboardButton(text="📊 Голосование: Легион Таирова", callback_data=f"adm:poll:branch:{BRANCH_2}")],
            [InlineKeyboardButton(text="📊 Голосование: Сборная", callback_data="adm:poll:squad")],
            [InlineKeyboardButton(text="🏆 Список сборной", callback_data="adm:squad_list")],
            [InlineKeyboardButton(text="📁 Выгрузить отчет (Excel)", callback_data="adm:export_excel")],
            [InlineKeyboardButton(text="🗑 Удалить пользователя (ЧС)", callback_data="adm:delete_menu")],
            [InlineKeyboardButton(text=order_btn_text, callback_data="adm:toggle_order")],
        ]
    )


dp = Dispatcher()


@dp.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext, bot: Bot) -> None:
    user = message.from_user
    if not user:
        return
    if await is_blacklisted(user.id):
        await message.answer("Доступ к боту ограничен администратором.")
        return

    await state.clear()

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT branch, group_name, child_name, dob FROM users WHERE tg_id = ?",
            (user.id,),
        )
        row = await cur.fetchone()

    is_first_time = row is None
    await upsert_user(user.id, user.full_name, user.username)

    if is_first_time:
        await notify_admin(
            bot,
            f"👤 <b>Новый пользователь открыл бота</b>\n"
            f"Родитель: {user.full_name} (@{user.username or 'нет'})\n"
            f"ID: <code>{user.id}</code>",
        )

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT branch, group_name, child_name, dob FROM users WHERE tg_id = ?",
            (user.id,),
        )
        row = await cur.fetchone()

    branch, group_name, child_name, dob = row if row else (None, None, None, None)

    if not branch:
        await message.answer(
            "Здравствуйте! Выберите ваш филиал:",
            reply_markup=select_branch_kb(),
        )
    elif not child_name or not dob:
        await state.update_data(reg_flow=True, branch=branch)
        await state.set_state(RegistrationStates.waiting_child_name)
        await message.answer(
            f"Филиал: <b>{branch_label(branch)}</b>.\n"
            "Для завершения регистрации введите <b>фамилию и имя ребёнка</b>:",
            parse_mode="HTML",
        )
    elif group_name:
        is_squad = bool(group_name == GROUP_SQUAD)
        await message.answer(
            f"Здравствуйте! Вы привязаны к филиалу: <b>{branch_label(branch)}</b>\n"
            f"Ребёнок: <b>{child_name}</b> ({dob}).",
            parse_mode="HTML",
            reply_markup=main_menu_kb(is_squad),
        )
    else:
        await message.answer(
            f"Здравствуйте! Вы привязаны к филиалу: <b>{branch_label(branch)}</b>\n"
            f"Ребёнок: <b>{child_name}</b> ({dob}).\n"
            "Тренер распределит вас в группу в ближайшее время.",
            parse_mode="HTML",
        )


@dp.callback_query(F.data.startswith("branch:"))
async def cb_select_branch(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    if await is_blacklisted(callback.from_user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    branch = callback.data.split(":", 1)[1]
    user = callback.from_user
    await set_user_branch(user.id, branch)

    await state.update_data(reg_flow=True, branch=branch)
    await state.set_state(RegistrationStates.waiting_child_name)

    await callback.message.edit_text(
        f"Вы выбрали <b>{branch_label(branch)}</b>.\n\n"
        "Теперь введите <b>фамилию и имя ребёнка</b>:",
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data == "user:absent")
async def cb_user_absent(callback: CallbackQuery, bot: Bot) -> None:
    if await is_blacklisted(callback.from_user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    user = callback.from_user
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, branch FROM users WHERE tg_id = ?", (user.id,))
        row = await cur.fetchone()
    child_str = f"\nРебенок: {row[0]}" if row and row[0] else ""
    branch_str = f"\nФилиал: {branch_label(row[1])}" if row and row[1] else ""

    await notify_admin(
        bot,
        f"⚠️ <b>Сообщение об отсутствии</b>\n"
        f"Родитель: {user.full_name} (@{user.username or 'нет'}){child_str}{branch_str}",
    )
    await callback.answer("Уведомление отправлено тренеру!", show_alert=True)


@dp.callback_query(F.data == "user:pay")
async def cb_user_pay(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    if await is_blacklisted(callback.from_user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    user = callback.from_user
    month_key = current_month_key()
    paid_at = current_timestamp()

    await set_payment_status(user.id, month_key, paid_at)
    await state.set_state(PaymentStates.waiting_receipt)
    await state.update_data(paid_month=month_key, paid_at=paid_at)

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, branch FROM users WHERE tg_id = ?", (user.id,))
        row = await cur.fetchone()
    child_str = f"\nРебенок: {row[0]}" if row and row[0] else ""
    branch_str = f"\nФилиал: {branch_label(row[1])}" if row and row[1] else ""

    await notify_admin(
        bot,
        f"💳 <b>Подтверждена оплата</b>\n"
        f"Родитель: {user.full_name} (@{user.username or 'нет'}){child_str}{branch_str}\n"
        f"Месяц: {month_key}\n"
        f"Дата/время: {paid_at}",
    )

    await callback.message.answer(
        f"Оплата за <b>{month_key}</b> зафиксирована ({paid_at}).\n"
        "При желании отправьте скриншот или фото чека одним сообщением либо нажмите «Пропустить».",
        reply_markup=payment_receipt_kb(),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data == "user:pay_skip_receipt")
async def cb_user_pay_skip(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    await state.clear()
    user = callback.from_user
    await notify_admin(
        bot,
        f"⏭ <b>Оплата без чека</b>\nРодитель: {user.full_name} (@{user.username or 'нет'}) пропустил отправку чека.",
    )
    await callback.message.edit_text("Оплата подтверждена без прикрепления чека. Спасибо!")
    await callback.answer()


@dp.message(PaymentStates.waiting_receipt, F.photo | F.document)
async def msg_user_pay_receipt(message: Message, state: FSMContext, bot: Bot) -> None:
    data = await state.get_data()
    paid_month = data.get("paid_month", current_month_key())
    paid_at = data.get("paid_at", current_timestamp())
    user = message.from_user
    await state.clear()

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, branch FROM users WHERE tg_id = ?", (user.id,))
        row = await cur.fetchone()
    child_str = f"\nРебенок: {row[0]}" if row and row[0] else ""
    branch_str = f"\nФилиал: {branch_label(row[1])}" if row and row[1] else ""

    caption = (
        f"🧾 <b>Чек об оплате</b>\n"
        f"Родитель: {user.full_name} (@{user.username or 'нет'}){child_str}{branch_str}\n"
        f"Месяц: {paid_month}\n"
        f"Время: {paid_at}"
    )

    try:
        if message.photo:
            await bot.send_photo(ADMIN_ID, photo=message.photo[-1].file_id, caption=caption, parse_mode="HTML")
        elif message.document:
            await bot.send_document(ADMIN_ID, document=message.document.file_id, caption=caption, parse_mode="HTML")
    except Exception:
        pass

    await message.answer("Чек передан тренеру. Спасибо!")


@dp.callback_query(F.data == "user:anketa")
async def cb_user_anketa(callback: CallbackQuery, bot: Bot) -> None:
    if await is_blacklisted(callback.from_user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    if os.path.exists(ANKETA_FILE):
        user = callback.from_user
        await notify_admin(
            bot,
            f"📋 <b>Скачивание анкеты</b>\nРодитель: {user.full_name} (@{user.username or 'нет'})",
        )
        await bot.send_document(chat_id=callback.from_user.id, document=FSInputFile(ANKETA_FILE))
        await callback.answer("Анкета отправлена в чат.")
    else:
        await callback.answer("Ошибка: файл анкеты не найден на сервере.", show_alert=True)


@dp.callback_query(F.data == "user:order_menu")
async def cb_user_order_menu(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    if await is_blacklisted(callback.from_user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    if not ADMIN_ORDER_ENABLED:
        await callback.answer("Временно прием заказов закрыт тренером.", show_alert=True)
        return
    user = callback.from_user
    await notify_admin(
        bot,
        f"🛡 <b>Открыл меню заказа экипировки</b>\nРодитель: {user.full_name} (@{user.username or 'нет'})",
    )
    await state.set_state(OrderStates.waiting_gear_details)
    await callback.message.answer(
        "📝 <b>Заказ экипировки</b>\n\n"
        "Отправьте сообщением список позиций с цветом и размером.\n"
        "Доступно: кимоно, шлем (красный/синий), перчатки боксерские (красные/синие), "
        "накладки на руки, накладки на ноги, защита паха.",
        parse_mode="HTML",
    )
    await callback.answer()


@dp.message(OrderStates.waiting_gear_details)
async def process_gear_order(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.text or await is_blacklisted(message.from_user.id):
        return
    user = message.from_user
    await state.clear()
    await save_gear_order(user.id, user.full_name, user.username, message.text)

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, branch FROM users WHERE tg_id = ?", (user.id,))
        row = await cur.fetchone()
    child_str = f"\nРебенок: {row[0]}" if row and row[0] else ""
    branch_str = f"\nФилиал: {branch_label(row[1])}" if row and row[1] else ""

    await notify_admin(
        bot,
        f"🥋 <b>Новый заказ экипировки:</b>\n"
        f"Родитель: {user.full_name} (@{user.username or 'нет'}){child_str}{branch_str}\n\n"
        f"<pre>{message.text}</pre>",
    )
    await message.answer("Ваш заказ принят и сохранен для тренера!")


@dp.callback_query(F.data == "squad:comp")
async def cb_squad_comp_start(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    if await is_blacklisted(callback.from_user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    user = callback.from_user
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, dob FROM users WHERE tg_id = ?", (user.id,))
        row = await cur.fetchone()

    await notify_admin(
        bot,
        f"🏆 <b>Начал запись на соревнования</b>\n"
        f"Родитель: {user.full_name} (@{user.username or 'нет'})"
        f"{f' | Ребенок: {row[0]}' if row and row[0] else ''}",
    )

    if row and row[0] and row[1]:
        await state.update_data(reg_flow=False, child_name=row[0], dob=row[1])
        await state.set_state(RegistrationStates.waiting_weight)
        await callback.message.answer(
            f"Ребёнок: <b>{row[0]}</b> ({row[1]}).\n"
            "Введите актуальный вес ребёнка (например: 34.5):",
            parse_mode="HTML",
        )
    else:
        await state.update_data(reg_flow=False)
        await state.set_state(RegistrationStates.waiting_child_name)
        await callback.message.answer("Введите фамилию и имя ребёнка:")
    await callback.answer()


@dp.message(RegistrationStates.waiting_child_name)
async def process_child_name(message: Message, state: FSMContext) -> None:
    if not message.text:
        return
    await state.update_data(child_name=message.text.strip())
    await state.set_state(RegistrationStates.waiting_dob)
    await message.answer("Укажите дату рождения ребёнка (ДД.ММ.ГГГГ):")


@dp.message(RegistrationStates.waiting_dob)
async def process_dob(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.text:
        return
    dob = message.text.strip()
    data = await state.get_data()
    child_name = data.get("child_name", "").strip()
    is_reg_flow = data.get("reg_flow", False)

    if is_reg_flow:
        user = message.from_user
        branch = data.get("branch")
        await state.clear()
        await set_user_child_info(user.id, child_name, dob)

        await notify_admin(
            bot,
            f"✅ <b>Регистрация завершена</b>\n"
            f"Филиал: <b>{branch_label(branch)}</b>\n"
            f"Ребёнок: <b>{child_name}</b>\n"
            f"Дата рождения: {dob}\n"
            f"Родитель: {user.full_name} (@{user.username or 'нет'})\n"
            f"ID: <code>{user.id}</code>",
        )

        async with aiosqlite.connect(DB_PATH) as db:
            cur = await db.execute("SELECT group_name FROM users WHERE tg_id = ?", (user.id,))
            row = await cur.fetchone()
        group_name = row[0] if row else None

        if group_name:
            await message.answer(
                f"Спасибо! Данные сохранены:\n"
                f"Ребёнок: <b>{child_name}</b> ({dob}).",
                parse_mode="HTML",
                reply_markup=main_menu_kb(group_name == GROUP_SQUAD),
            )
        else:
            await message.answer(
                f"Спасибо! Данные сохранены:\n"
                f"Филиал: <b>{branch_label(branch)}</b>\n"
                f"Ребёнок: <b>{child_name}</b> ({dob}).\n\n"
                "Тренер распределит вас в группу в ближайшее время.",
                parse_mode="HTML",
            )
    else:
        await state.update_data(dob=dob)
        await state.set_state(RegistrationStates.waiting_weight)
        await message.answer("Укажите текущий вес ребёнка (например: 34.5):")


@dp.message(RegistrationStates.waiting_weight)
async def process_weight(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.text:
        return
    weight = message.text.strip()
    user_data = await state.get_data()
    child_name = user_data.get("child_name")
    dob = user_data.get("dob")
    await state.clear()

    user = message.from_user
    await update_squad_data(user.id, child_name=child_name, dob=dob, weight=weight)
    await notify_admin(
        bot,
        f"🏆 <b>Новая заявка на соревнование:</b>\n"
        f"Ребёнок: <b>{child_name}</b>\n"
        f"Дата рождения: {dob}\n"
        f"Вес: <b>{weight} кг</b>\n"
        f"Родитель: {user.full_name} (@{user.username or 'нет'})",
    )
    await message.answer(
        f"Данные приняты! Вес зафиксирован: <b>{weight} кг</b>.",
        parse_mode="HTML",
    )


@dp.message(Command("admin"))
async def cmd_admin(message: Message, state: FSMContext) -> None:
    await state.clear()
    if message.from_user.id != ADMIN_ID:
        return
    await message.answer("Панель администратора:", reply_markup=admin_menu_kb())


@dp.callback_query(F.data == "adm:new_users")
async def cb_admin_new_users(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, branch, child_name, dob FROM users WHERE group_name IS NULL"
        )
        rows = await cur.fetchall()

    if not rows:
        await callback.message.edit_text("Новых нераспределенных заявок нет.", reply_markup=admin_menu_kb())
        return

    for tg_id, full_name, branch, child_name, dob in rows:
        b_text = branch_label(branch)
        child_text = f"\nРебёнок: <b>{child_name or 'не указано'}</b> ({dob or 'не указана'})"
        await callback.message.answer(
            f"Нераспределенный (<b>{b_text}</b>): <b>{full_name}</b>{child_text}",
            reply_markup=admin_assign_kb(tg_id),
            parse_mode="HTML",
        )
    await callback.answer()


@dp.callback_query(F.data.startswith("adm:set:"))
async def cb_admin_set_group(callback: CallbackQuery, bot: Bot) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    _, _, target_id_str, branch, g_type = callback.data.split(":")
    target_id = int(target_id_str)
    group_name = GROUP_SQUAD if g_type == GROUP_SQUAD else GROUP_VISITORS
    is_squad = 1 if g_type == GROUP_SQUAD else 0

    await set_user_branch(target_id, branch)
    await set_user_group(target_id, group_name, is_squad)
    try:
        await bot.send_message(
            target_id,
            f"Администратор добавил вас в группу: <b>{group_label(group_name)}</b>\n"
            f"Филиал: <b>{branch_label(branch)}</b>",
            parse_mode="HTML",
            reply_markup=main_menu_kb(bool(is_squad)),
        )
    except Exception:
        pass
    await callback.message.edit_text(f"Пользователь добавлен в группу «{group_label(group_name)}».")


@dp.callback_query(F.data == "adm:payments")
async def cb_payments_list(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return

    month_key = current_month_key()

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, child_name, paid_month, paid_at FROM users ORDER BY full_name"
        )
        rows = await cur.fetchall()

    buttons = []
    for tg_id, full_name, child_name, paid_month, paid_at in rows:
        name_str = child_name if child_name else (full_name if full_name else "Без имени")
        if paid_month == month_key:
            time_str = f" ({paid_at})" if paid_at else ""
            label = f"✅ {name_str}{time_str}"
        else:
            label = f"❌ {name_str}"
        buttons.append([InlineKeyboardButton(text=label, callback_data=f"paytog:{tg_id}")])

    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="adm:back")])

    await callback.message.edit_text(
        f"Оплаты за <b>{month_key}</b> (нажмите, чтобы сменить статус):",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
        parse_mode="HTML",
    )


@dp.callback_query(F.data.startswith("paytog:"))
async def cb_toggle_payment(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    target_id = int(callback.data.split(":")[1])
    paid_now = await toggle_payment(target_id)
    await callback.answer("Отмечено: оплачено" if paid_now else "Снято: не оплачено")
    await cb_payments_list(callback)


@dp.callback_query(F.data == "adm:delete_menu")
async def cb_admin_delete_menu(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, child_name, username FROM users ORDER BY full_name"
        )
        rows = await cur.fetchall()

    if not rows:
        await callback.answer("Список пользователей пуст.", show_alert=True)
        return

    buttons = [
        [
            InlineKeyboardButton(
                text=f"🗑 {child or name or 'Без имени'} (@{uname or 'нет'})",
                callback_data=f"adm:del:{tg_id}",
            )
        ]
        for tg_id, name, child, uname in rows
    ]
    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="adm:back")])

    await callback.message.edit_text(
        "Выберите пользователя для удаления и внесения в черный список:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("adm:del:"))
async def cb_admin_delete_user(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    target_id = int(callback.data.split(":")[2])
    await delete_and_blacklist_user(target_id)
    await callback.answer("Пользователь удален и заблокирован.", show_alert=True)
    await cb_admin_delete_menu(callback)


@dp.callback_query(F.data == "adm:export_excel")
async def cb_admin_export_excel(callback: CallbackQuery, bot: Bot) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    path = await generate_excel_report("club_report.xlsx")
    await bot.send_document(ADMIN_ID, document=FSInputFile(path))
    await callback.answer("Excel-отчет сформирован и отправлен.")


@dp.callback_query(F.data.startswith("adm:bcast:"))
async def cb_start_broadcast(callback: CallbackQuery, state: FSMContext) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    args = callback.data.split(":")
    if args[2] == "branch":
        target = f"branch:{args[3]}"
    else:
        target = "all"

    await state.update_data(bcast_target=target)
    await state.set_state(BroadcastStates.waiting_group_text)
    await callback.message.answer(f"Введите текст рассылки для аудитории «{audience_label(target)}»:")
    await callback.answer()


@dp.message(BroadcastStates.waiting_group_text)
async def msg_do_broadcast(message: Message, state: FSMContext, bot: Bot) -> None:
    if message.from_user.id != ADMIN_ID or not message.text:
        return
    data = await state.get_data()
    target = data.get("bcast_target", "all")
    await state.clear()

    user_ids = await get_audience_ids(target)
    sent = 0
    for tg_id in user_ids:
        try:
            await bot.send_message(tg_id, message.text)
            sent += 1
        except Exception:
            pass

    await message.answer(
        f"Рассылка завершена ({audience_label(target)}). Доставлено сообщений: {sent}"
    )


@dp.callback_query(F.data.startswith("adm:poll:"))
async def cb_start_poll(callback: CallbackQuery, state: FSMContext) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    args = callback.data.split(":")
    if args[2] == "branch":
        target = f"branch:{args[3]}"
    elif args[2] == "squad":
        target = "squad"
    else:
        target = "all"

    await state.update_data(poll_target=target)
    await state.set_state(PollStates.waiting_question)
    await callback.message.answer(
        f"Введите вопрос голосования для аудитории «{audience_label(target)}»:"
    )
    await callback.answer()


@dp.message(PollStates.waiting_question)
async def msg_poll_question(message: Message, state: FSMContext) -> None:
    if message.from_user.id != ADMIN_ID or not message.text:
        return
    question = message.text.strip()
    if len(question) > 300:
        await message.answer("Вопрос слишком длинный (максимум 300 символов). Введите короче:")
        return
    await state.update_data(poll_question=question)
    await state.set_state(PollStates.waiting_options)
    await message.answer(
        "Введите варианты ответа (от 2 до 10 вариантов) — каждый с новой строки или через запятую:"
    )


@dp.message(PollStates.waiting_options)
async def msg_poll_options(message: Message, state: FSMContext, bot: Bot) -> None:
    if message.from_user.id != ADMIN_ID or not message.text:
        return
    raw = message.text.replace("\r\n", "\n")
    if "\n" in raw:
        parts = [item.strip() for item in raw.split("\n")]
    else:
        parts = [item.strip() for item in raw.split(",")]
    options = [opt for opt in parts if opt][:10]

    if len(options) < 2:
        await message.answer("Нужно минимум 2 варианта ответа. Введите еще раз:")
        return

    data = await state.get_data()
    target = data.get("poll_target", "all")
    question = data.get("poll_question", "")
    await state.clear()

    user_ids = await get_audience_ids(target)
    sent = 0
    for tg_id in user_ids:
        try:
            await bot.send_poll(
                chat_id=tg_id,
                question=question,
                options=options,
                is_anonymous=False,
            )
            sent += 1
        except Exception:
            pass

    await message.answer(
        f"Голосование отправлено ({audience_label(target)}). Доставлено: {sent}"
    )


@dp.callback_query(F.data == "adm:squad_list")
async def cb_admin_squad_list(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT full_name, child_name, dob, weight, branch FROM users WHERE is_squad = 1"
        )
        rows = await cur.fetchall()

    if not rows:
        await callback.message.edit_text("В сборной пока нет участников.", reply_markup=admin_menu_kb())
        return

    text = "🏆 <b>Список сборной:</b>\n\n"
    for name, child_name, dob, weight, branch in rows:
        b_text = branch_label(branch)
        text += (
            f"Ребенок: {child_name or 'не указано'}\n"
            f"Родитель: {name}\n"
            f"Филиал: {b_text}\n"
            f"Дата рождения: {dob or 'не указана'}\n"
            f"Вес: {weight or 'не указан'} кг\n----\n"
        )

    await callback.message.edit_text(text, parse_mode="HTML", reply_markup=admin_menu_kb())
    await callback.answer()


@dp.callback_query(F.data == "adm:toggle_order")
async def cb_toggle_order(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    global ADMIN_ORDER_ENABLED
    ADMIN_ORDER_ENABLED = not ADMIN_ORDER_ENABLED
    await callback.answer(f"Прием заказов теперь: {'ВКЛ' if ADMIN_ORDER_ENABLED else 'ВЫКЛ'}")
    await callback.message.edit_reply_markup(reply_markup=admin_menu_kb())


@dp.callback_query(F.data == "adm:back")
async def cb_admin_back(callback: CallbackQuery) -> None:
    if callback.from_user.id != ADMIN_ID:
        return
    await callback.message.edit_text("Панель администратора:", reply_markup=admin_menu_kb())


async def automated_reminder_worker() -> None:
    while True:
        now = datetime.datetime.now()
        if now.day == 11 and now.hour == 10 and now.minute == 0:
            month_key = current_month_key()
            bot = Bot(token=BOT_TOKEN)
            async with aiosqlite.connect(DB_PATH) as db:
                cur = await db.execute(
                    "SELECT tg_id FROM users WHERE paid_month IS NULL OR paid_month != ?",
                    (month_key,),
                )
                debtors = await cur.fetchall()

            for (tg_id,) in debtors:
                try:
                    await bot.send_message(
                        tg_id,
                        f"Напоминание! Вы не оплатили абонемент за {month_key}. Пожалуйста, произведите оплату.",
                    )
                except Exception:
                    pass

            await bot.session.close()
            await asyncio.sleep(60)
        else:
            await asyncio.sleep(60)


async def self_ping_worker(port: int) -> None:
    url = os.getenv("RENDER_EXTERNAL_URL")
    if not url:
        url = f"http://127.0.0.1:{port}/"
    elif not url.endswith("/"):
        url = f"{url}/"

    async with web.ClientSession() as session:
        while True:
            await asyncio.sleep(240)
            try:
                async with session.get(url, timeout=10) as resp:
                    await resp.text()
            except Exception:
                pass


async def start_web_server(port: int) -> None:
    app = web.Application()
    app.router.add_get("/", lambda request: web.Response(text="Bot is running"))
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()


async def main() -> None:
    bot = Bot(token=BOT_TOKEN)
    await bot.delete_webhook(drop_pending_updates=True)
    await init_db()
    port = int(os.environ.get("PORT", 8080))
    await start_web_server(port)
    asyncio.create_task(self_ping_worker(port))
    asyncio.create_task(automated_reminder_worker())
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())
