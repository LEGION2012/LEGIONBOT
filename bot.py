import asyncio
import datetime
import logging
import os

import aiosqlite
from aiohttp import web
from aiogram import Bot, Dispatcher, F
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
)
from aiogram.types.input_file import FSInputFile
from openpyxl import Workbook

logging.basicConfig(level=logging.INFO)
logger = logging.getLogger("legionbot")

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
ADMIN_ID = int(os.getenv("ADMIN_ID", "0"))
PORT = int(os.getenv("PORT", "10000"))

STORE_URL = os.getenv("STORE_URL", "https://ваш-магазин.рф")
ANKETA_FILE = os.getenv("ANKETA_FILE", "anketa.docx")
DB_PATH = os.getenv("DB_PATH", "club_bot.db")

GROUP_SQUAD = "squad"
GROUP_VISITORS = "visitors"

BRANCH_1 = "branch_1"  # Легион Малиновского
BRANCH_2 = "branch_2"  # Легион Таирова

BTN_ABSENT = "📢 Сообщить об отсутствии"
BTN_PAY = "💳 Подтвердить оплату за месяц"
BTN_ANKETA = "📋 Скачать анкету (Word)"
BTN_ORDER = "🛡 Заказ экипировки"
BTN_SQUAD_COMP = "🏆 Записаться на соревнования"

BTN_ADM_NEW = "🆕 Новые пользователи"
BTN_ADM_PAY = "💳 Оплаты за месяц"
BTN_ADM_EXCEL = "📊 Выгрузка Excel"
BTN_ADM_SQUAD = "🏆 Список сборной"

admin_order_enabled = False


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
    if branch_code == BRANCH_2:
        return "🔴 Легион Таирова"
    if branch_code == BRANCH_1:
        return "🟡 Легион Малиновского"
    return "⚪ Не выбран"


def audience_label(target: str) -> str:
    if target == "all":
        return "Весь клуб"
    if target == "squad":
        return "Сборная"
    if target.startswith("branch:"):
        return branch_label(target.split(":", 1)[1])
    return target


async def notify_admin(bot: Bot, text: str) -> None:
    if not ADMIN_ID:
        return
    try:
        await bot.send_message(ADMIN_ID, text, parse_mode="HTML")
    except Exception as exc:
        logger.warning("Failed to notify admin: %s", exc)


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
        for col_name, col_sql in (
            ("child_name", "ALTER TABLE users ADD COLUMN child_name TEXT DEFAULT NULL"),
            ("dob", "ALTER TABLE users ADD COLUMN dob TEXT DEFAULT NULL"),
            ("weight", "ALTER TABLE users ADD COLUMN weight TEXT DEFAULT NULL"),
        ):
            if col_name not in cols:
                await db.execute(col_sql)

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
        await db.execute("UPDATE users SET branch = ? WHERE tg_id = ?", (branch, tg_id))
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


async def save_gear_order(tg_id: int, full_name: str, username: str | None, details: str) -> None:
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
                InlineKeyboardButton(text="🔴 Легион Таирова", callback_data=f"branch:{BRANCH_2}"),
                InlineKeyboardButton(text="🟡 Легион Малиновского", callback_data=f"branch:{BRANCH_1}"),
            ]
        ]
    )


def parent_menu_kb(is_squad: bool) -> ReplyKeyboardMarkup:
    rows = [
        [KeyboardButton(text=BTN_ABSENT)],
        [KeyboardButton(text=BTN_PAY), KeyboardButton(text=BTN_ANKETA)],
        [KeyboardButton(text=BTN_ORDER)],
    ]
    if is_squad:
        rows.insert(1, [KeyboardButton(text=BTN_SQUAD_COMP)])
    return ReplyKeyboardMarkup(
        keyboard=rows,
        resize_keyboard=True,
        is_persistent=True,
        input_field_placeholder="Выберите действие в меню...",
    )


def main_menu_kb(is_squad: bool) -> InlineKeyboardMarkup:
    keyboard = [
        [InlineKeyboardButton(text=BTN_ABSENT, callback_data="user:absent")],
        [InlineKeyboardButton(text=BTN_PAY, callback_data="user:pay")],
        [InlineKeyboardButton(text="🛒 Магазин атрибутики", url=STORE_URL)],
        [InlineKeyboardButton(text=BTN_ANKETA, callback_data="user:anketa")],
        [InlineKeyboardButton(text=BTN_ORDER, callback_data="user:order_menu")],
    ]
    if is_squad:
        keyboard.insert(
            4,
            [InlineKeyboardButton(text=BTN_SQUAD_COMP, callback_data="squad:comp")],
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
                    text="🔴 Сборная (Таирова)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_2}:{GROUP_SQUAD}",
                ),
                InlineKeyboardButton(
                    text="🔴 Посетители (Таирова)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_2}:{GROUP_VISITORS}",
                ),
            ],
            [
                InlineKeyboardButton(
                    text="🟡 Сборная (Малиновского)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_1}:{GROUP_SQUAD}",
                ),
                InlineKeyboardButton(
                    text="🟡 Посетители (Малиновского)",
                    callback_data=f"adm:set:{target_id}:{BRANCH_1}:{GROUP_VISITORS}",
                ),
            ],
        ]
    )


def admin_reply_kb() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        keyboard=[
            [KeyboardButton(text=BTN_ADM_NEW), KeyboardButton(text=BTN_ADM_PAY)],
            [KeyboardButton(text=BTN_ADM_SQUAD), KeyboardButton(text=BTN_ADM_EXCEL)],
        ],
        resize_keyboard=True,
        is_persistent=True,
    )


def admin_menu_kb() -> InlineKeyboardMarkup:
    order_btn_text = (
        "🛑 Прием заказов экипировки: ВКЛ (выключить)"
        if admin_order_enabled
        else "🟢 Прием заказов экипировки: ВЫКЛ (включить)"
    )
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text=BTN_ADM_NEW, callback_data="adm:new_users")],
            [InlineKeyboardButton(text=BTN_ADM_PAY, callback_data="adm:payments")],
            [InlineKeyboardButton(text="📨 Рассылка: Весь клуб", callback_data="adm:bcast:all")],
            [InlineKeyboardButton(text="🔴 Рассылка: Легион Таирова", callback_data=f"adm:bcast:branch:{BRANCH_2}")],
            [InlineKeyboardButton(text="🟡 Рассылка: Легион Малиновского", callback_data=f"adm:bcast:branch:{BRANCH_1}")],
            [InlineKeyboardButton(text="📊 Голосование: Весь клуб", callback_data="adm:poll:all")],
            [InlineKeyboardButton(text="🔴 Голосование: Легион Таирова", callback_data=f"adm:poll:branch:{BRANCH_2}")],
            [InlineKeyboardButton(text="🟡 Голосование: Легион Малиновского", callback_data=f"adm:poll:branch:{BRANCH_1}")],
            [InlineKeyboardButton(text="📊 Голосование: Сборная", callback_data="adm:poll:squad")],
            [InlineKeyboardButton(text=BTN_ADM_SQUAD, callback_data="adm:squad_list")],
            [InlineKeyboardButton(text=BTN_ADM_EXCEL, callback_data="adm:export_excel")],
            [InlineKeyboardButton(text="🗑 Удалить пользователя (ЧС)", callback_data="adm:delete_menu")],
            [InlineKeyboardButton(text=order_btn_text, callback_data="adm:toggle_order")],
        ]
    )


dp = Dispatcher()


async def _send_absent_notice(user_id: int, full_name: str, username: str | None, bot: Bot) -> str:
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, branch, group_name FROM users WHERE tg_id = ?", (user_id,))
        row = await cur.fetchone()
    child_str = f"\nРебенок: {row[0]}" if row and row[0] else ""
    branch_str = f"\nФилиал: {branch_label(row[1])}" if row and row[1] else ""
    is_squad = bool(row and row[2] == GROUP_SQUAD)

    await notify_admin(
        bot,
        f"⚠️ <b>Сообщение об отсутствии</b>\n"
        f"Родитель: {full_name} (@{username or 'нет'}){child_str}{branch_str}",
    )
    return "Спасибо, что предупредили!" if not is_squad else "Спасибо, что предупредили! (Сборная)"


async def _send_payment_confirm(
    user_id: int,
    full_name: str,
    username: str | None,
    state: FSMContext,
    bot: Bot,
) -> str:
    month_key = current_month_key()
    paid_at = current_timestamp()
    await set_payment_status(user_id, month_key, paid_at)
    await state.set_state(PaymentStates.waiting_receipt)
    await state.update_data(paid_month=month_key, paid_at=paid_at)

    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, branch FROM users WHERE tg_id = ?", (user_id,))
        row = await cur.fetchone()
    child_str = f"\nРебенок: {row[0]}" if row and row[0] else ""
    branch_str = f"\nФилиал: {branch_label(row[1])}" if row and row[1] else ""

    await notify_admin(
        bot,
        f"💳 <b>Подтверждена оплата</b>\n"
        f"Родитель: {full_name} (@{username or 'нет'}){child_str}{branch_str}\n"
        f"Месяц: {month_key}\n"
        f"Дата/время: {paid_at}",
    )
    return (
        f"Оплата за <b>{month_key}</b> зафиксирована ({paid_at}).\n"
        "При желании отправьте скриншот или фото чека одним сообщением либо нажмите «Пропустить»."
    )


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

    if user.id == ADMIN_ID:
        await message.answer("Панель администратора:", reply_markup=admin_reply_kb())
        await message.answer("Быстрые действия:", reply_markup=admin_menu_kb())
        return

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
    else:
        is_squad = bool(group_name == GROUP_SQUAD)
        status_line = (
            f"Группа: <b>{group_label(group_name)}</b>."
            if group_name
            else "Тренер распределит вас в группу в ближайшее время."
        )
        await message.answer(
            f"Здравствуйте! Вы привязаны к филиалу: <b>{branch_label(branch)}</b>\n"
            f"Ребёнок: <b>{child_name}</b> ({dob}).\n{status_line}",
            parse_mode="HTML",
            reply_markup=parent_menu_kb(is_squad),
        )
        await message.answer("Меню действий:", reply_markup=main_menu_kb(is_squad))


@dp.callback_query(F.data.startswith("branch:"))
async def cb_select_branch(callback: CallbackQuery, state: FSMContext) -> None:
    user = callback.from_user
    if not user or not callback.message:
        return
    if await is_blacklisted(user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    branch = callback.data.split(":", 1)[1]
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
    user = callback.from_user
    if not user:
        return
    if await is_blacklisted(user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    reply_text = await _send_absent_notice(user.id, user.full_name, user.username, bot)
    if callback.message:
        await callback.message.answer(reply_text)
    await callback.answer("Уведомление отправлено тренеру!", show_alert=True)


@dp.callback_query(F.data == "user:pay")
async def cb_user_pay(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    user = callback.from_user
    if not user or not callback.message:
        return
    if await is_blacklisted(user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    text = await _send_payment_confirm(user.id, user.full_name, user.username, state, bot)
    await callback.message.answer(text, reply_markup=payment_receipt_kb(), parse_mode="HTML")
    await callback.answer()


@dp.callback_query(F.data == "user:pay_skip_receipt")
async def cb_user_pay_skip(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    user = callback.from_user
    if not user:
        return
    await state.clear()
    await notify_admin(
        bot,
        f"⏭ <b>Оплата без чека</b>\nРодитель: {user.full_name} (@{user.username or 'нет'}) пропустил отправку чека.",
    )
    if callback.message:
        await callback.message.edit_text("Оплата подтверждена без прикрепления чека. Спасибо!")
    await callback.answer()


@dp.message(PaymentStates.waiting_receipt, F.photo | F.document)
async def msg_user_pay_receipt(message: Message, state: FSMContext, bot: Bot) -> None:
    user = message.from_user
    if not user:
        return
    data = await state.get_data()
    paid_month = data.get("paid_month", current_month_key())
    paid_at = data.get("paid_at", current_timestamp())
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
        if message.photo and ADMIN_ID:
            await bot.send_photo(ADMIN_ID, photo=message.photo[-1].file_id, caption=caption, parse_mode="HTML")
        elif message.document and ADMIN_ID:
            await bot.send_document(ADMIN_ID, document=message.document.file_id, caption=caption, parse_mode="HTML")
    except Exception as exc:
        logger.warning("Failed to forward receipt: %s", exc)

    await message.answer("Чек передан тренеру. Спасибо!")


@dp.callback_query(F.data == "user:anketa")
async def cb_user_anketa(callback: CallbackQuery, bot: Bot) -> None:
    user = callback.from_user
    if not user:
        return
    if await is_blacklisted(user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    if os.path.exists(ANKETA_FILE):
        await notify_admin(
            bot,
            f"📋 <b>Скачивание анкеты</b>\nРодитель: {user.full_name} (@{user.username or 'нет'})",
        )
        await bot.send_document(chat_id=user.id, document=FSInputFile(ANKETA_FILE))
        await callback.answer("Анкета отправлена в чат.")
    else:
        await callback.answer("Ошибка: файл анкеты не найден на сервере.", show_alert=True)


@dp.callback_query(F.data == "user:order_menu")
async def cb_user_order_menu(callback: CallbackQuery, state: FSMContext, bot: Bot) -> None:
    user = callback.from_user
    if not user or not callback.message:
        return
    if await is_blacklisted(user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
    if not admin_order_enabled:
        await callback.answer("Временно прием заказов закрыт тренером.", show_alert=True)
        return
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
    user = message.from_user
    if not user or not message.text or await is_blacklisted(user.id):
        return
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
    user = callback.from_user
    if not user or not callback.message:
        return
    if await is_blacklisted(user.id):
        await callback.answer("Доступ ограничен.", show_alert=True)
        return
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
    user = message.from_user
    if not user or not message.text:
        return
    dob = message.text.strip()
    data = await state.get_data()
    child_name = data.get("child_name", "").strip()
    is_reg_flow = data.get("reg_flow", False)

    if is_reg_flow:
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
            is_squad = group_name == GROUP_SQUAD
            await message.answer(
                f"Спасибо! Данные сохранены:\nРебёнок: <b>{child_name}</b> ({dob}).",
                parse_mode="HTML",
                reply_markup=parent_menu_kb(is_squad),
            )
            await message.answer("Меню действий:", reply_markup=main_menu_kb(is_squad))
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
    user = message.from_user
    if not user or not message.text:
        return
    weight = message.text.strip()
    user_data = await state.get_data()
    child_name = user_data.get("child_name")
    dob = user_data.get("dob")
    await state.clear()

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
    if not message.from_user or message.from_user.id != ADMIN_ID:
        return
    await message.answer("Панель администратора:", reply_markup=admin_reply_kb())
    await message.answer("Выберите действие:", reply_markup=admin_menu_kb())


@dp.message(F.text == BTN_ADM_NEW)
async def msg_admin_new(message: Message) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, branch, child_name, dob FROM users WHERE group_name IS NULL"
        )
        rows = await cur.fetchall()
    if not rows:
        await message.answer("Новых нераспределенных заявок нет.", reply_markup=admin_menu_kb())
        return
    for tg_id, full_name, branch, child_name, dob in rows:
        child_text = f"\nРебёнок: <b>{child_name or 'не указано'}</b> ({dob or 'не указана'})"
        await message.answer(
            f"Нераспределенный (<b>{branch_label(branch)}</b>): <b>{full_name}</b>{child_text}",
            reply_markup=admin_assign_kb(tg_id),
            parse_mode="HTML",
        )


@dp.message(F.text == BTN_ADM_PAY)
async def msg_admin_payments(message: Message) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID:
        return
    month_key = current_month_key()
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, child_name, paid_month, paid_at FROM users ORDER BY full_name"
        )
        rows = await cur.fetchall()
    buttons = []
    for tg_id, full_name, child_name, paid_month, paid_at in rows:
        name_str = child_name or full_name or "Без имени"
        label = (
            f"✅ {name_str} ({paid_at})"
            if paid_month == month_key and paid_at
            else (f"✅ {name_str}" if paid_month == month_key else f"❌ {name_str}")
        )
        buttons.append([InlineKeyboardButton(text=label, callback_data=f"paytog:{tg_id}")])
    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="adm:back")])
    await message.answer(
        f"Оплаты за <b>{month_key}</b> (нажмите для переключения):",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
        parse_mode="HTML",
    )


@dp.message(F.text == BTN_ADM_SQUAD)
async def msg_admin_squad(message: Message) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT branch, child_name, dob, weight, full_name FROM users WHERE is_squad = 1 ORDER BY full_name"
        )
        rows = await cur.fetchall()
    if not rows:
        await message.answer("В сборной пока никого нет.")
        return
    lines = [
        f"• {branch_label(b)} | {c or f} ({d or '-'}, {w or '-'} кг)"
        for b, c, d, w, f in rows
    ]
    await message.answer("<b>Список сборной:</b>\n" + "\n".join(lines), parse_mode="HTML")


@dp.message(F.text == BTN_ADM_EXCEL)
async def msg_admin_excel(message: Message) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID:
        return
    path = await generate_excel_report()
    await message.answer_document(FSInputFile(path), caption="Отчёт клуба")


@dp.message(F.text == BTN_ABSENT)
async def msg_parent_absent(message: Message, bot: Bot) -> None:
    user = message.from_user
    if not user or await is_blacklisted(user.id):
        return
    reply_text = await _send_absent_notice(user.id, user.full_name, user.username, bot)
    await message.answer(reply_text)


@dp.message(F.text == BTN_PAY)
async def msg_parent_pay(message: Message, state: FSMContext, bot: Bot) -> None:
    user = message.from_user
    if not user or await is_blacklisted(user.id):
        return
    text = await _send_payment_confirm(user.id, user.full_name, user.username, state, bot)
    await message.answer(text, reply_markup=payment_receipt_kb(), parse_mode="HTML")


@dp.message(F.text == BTN_ANKETA)
async def msg_parent_anketa(message: Message, bot: Bot) -> None:
    user = message.from_user
    if not user or await is_blacklisted(user.id):
        return
    if os.path.exists(ANKETA_FILE):
        await notify_admin(bot, f"📋 <b>Скачивание анкеты</b>\nРодитель: {user.full_name}")
        await message.answer_document(FSInputFile(ANKETA_FILE))
    else:
        await message.answer("Файл анкеты не найден на сервере.")


@dp.message(F.text == BTN_ORDER)
async def msg_parent_order(message: Message, state: FSMContext, bot: Bot) -> None:
    user = message.from_user
    if not user or await is_blacklisted(user.id):
        return
    if not admin_order_enabled:
        await message.answer("Временно прием заказов закрыт тренером.")
        return
    await notify_admin(bot, f"🛡 <b>Открыл заказ экипировки</b>\nРодитель: {user.full_name}")
    await state.set_state(OrderStates.waiting_gear_details)
    await message.answer("Отправьте список позиций экипировки с цветом и размером.")


@dp.message(F.text == BTN_SQUAD_COMP)
async def msg_parent_comp(message: Message, state: FSMContext) -> None:
    user = message.from_user
    if not user or await is_blacklisted(user.id):
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT child_name, dob FROM users WHERE tg_id = ?", (user.id,))
        row = await cur.fetchone()
    if row and row[0] and row[1]:
        await state.update_data(reg_flow=False, child_name=row[0], dob=row[1])
        await state.set_state(RegistrationStates.waiting_weight)
        await message.answer(f"Ребёнок: <b>{row[0]}</b> ({row[1]}). Введите актуальный вес (кг):", parse_mode="HTML")
    else:
        await state.update_data(reg_flow=False)
        await state.set_state(RegistrationStates.waiting_child_name)
        await message.answer("Введите фамилию и имя ребёнка:")


@dp.callback_query(F.data == "adm:back")
async def cb_admin_back(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    await callback.message.edit_text("Панель администратора:", reply_markup=admin_menu_kb())
    await callback.answer()


@dp.callback_query(F.data == "adm:new_users")
async def cb_admin_new_users(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, branch, child_name, dob FROM users WHERE group_name IS NULL"
        )
        rows = await cur.fetchall()

    if not rows:
        await callback.message.edit_text("Новых нераспределенных заявок нет.", reply_markup=admin_menu_kb())
        await callback.answer()
        return

    for tg_id, full_name, branch, child_name, dob in rows:
        child_text = f"\nРебёнок: <b>{child_name or 'не указано'}</b> ({dob or 'не указана'})"
        await callback.message.answer(
            f"Нераспределенный (<b>{branch_label(branch)}</b>): <b>{full_name}</b>{child_text}",
            reply_markup=admin_assign_kb(tg_id),
            parse_mode="HTML",
        )
    await callback.answer()


@dp.callback_query(F.data.startswith("adm:set:"))
async def cb_admin_set_group(callback: CallbackQuery, bot: Bot) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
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
            reply_markup=parent_menu_kb(bool(is_squad)),
        )
    except Exception as exc:
        logger.warning("Failed to notify user %s: %s", target_id, exc)
    await callback.message.edit_text(f"Пользователь добавлен в группу «{group_label(group_name)}».")
    await callback.answer()


@dp.callback_query(F.data == "adm:payments")
async def cb_payments_list(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return

    month_key = current_month_key()
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT tg_id, full_name, child_name, paid_month, paid_at FROM users ORDER BY full_name"
        )
        rows = await cur.fetchall()

    buttons = []
    for tg_id, full_name, child_name, paid_month, paid_at in rows:
        name_str = child_name or full_name or "Без имени"
        if paid_month == month_key:
            time_str = f" ({paid_at})" if paid_at else ""
            label = f"✅ {name_str}{time_str}"
        else:
            label = f"❌ {name_str}"
        buttons.append([InlineKeyboardButton(text=label, callback_data=f"paytog:{tg_id}")])

    buttons.append([InlineKeyboardButton(text="⬅️ Назад", callback_data="adm:back")])

    await callback.message.edit_text(
        f"Оплаты за <b>{month_key}</b> (нажмите для переключения):",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
        parse_mode="HTML",
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("paytog:"))
async def cb_toggle_payment(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID:
        return
    target_id = int(callback.data.split(":", 1)[1])
    paid_now = await toggle_payment(target_id)
    await callback.answer("Оплачено" if paid_now else "Оплата снята")
    await cb_payments_list(callback)


@dp.callback_query(F.data.startswith("adm:bcast:"))
async def cb_admin_bcast_start(callback: CallbackQuery, state: FSMContext) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    target = callback.data.split("adm:bcast:", 1)[1]
    await state.set_state(BroadcastStates.waiting_group_text)
    await state.update_data(target=target)
    await callback.message.answer(
        f"Введите текст рассылки для аудитории <b>{audience_label(target)}</b>:",
        parse_mode="HTML",
    )
    await callback.answer()


@dp.message(BroadcastStates.waiting_group_text)
async def process_broadcast(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID or not message.text:
        return
    data = await state.get_data()
    target = data.get("target", "all")
    await state.clear()

    ids = await get_audience_ids(target)
    sent = 0
    for uid in ids:
        try:
            await bot.send_message(uid, message.text)
            sent += 1
        except Exception:
            pass
    await message.answer(f"Рассылка завершена. Доставлено: {sent} из {len(ids)}.")


@dp.callback_query(F.data.startswith("adm:poll:"))
async def cb_admin_poll_start(callback: CallbackQuery, state: FSMContext) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    target = callback.data.split("adm:poll:", 1)[1]
    await state.set_state(PollStates.waiting_question)
    await state.update_data(target=target)
    await callback.message.answer(
        f"Введите вопрос голосования для аудитории <b>{audience_label(target)}</b>:",
        parse_mode="HTML",
    )
    await callback.answer()


@dp.message(PollStates.waiting_question)
async def process_poll_question(message: Message, state: FSMContext) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID or not message.text:
        return
    await state.update_data(question=message.text.strip())
    await state.set_state(PollStates.waiting_options)
    await message.answer("Введите варианты ответа через запятую (минимум 2):")


@dp.message(PollStates.waiting_options)
async def process_poll_options(message: Message, state: FSMContext, bot: Bot) -> None:
    if not message.from_user or message.from_user.id != ADMIN_ID or not message.text:
        return
    options = [o.strip() for o in message.text.split(",") if o.strip()]
    if len(options) < 2:
        await message.answer("Нужно минимум 2 варианта через запятую.")
        return
    data = await state.get_data()
    target = data.get("target", "all")
    question = data.get("question", "Опрос")
    await state.clear()

    ids = await get_audience_ids(target)
    sent = 0
    for uid in ids:
        try:
            await bot.send_poll(chat_id=uid, question=question, options=options, is_anonymous=False)
            sent += 1
        except Exception:
            pass
    await message.answer(f"Опрос отправлен: {sent} из {len(ids)}.")


@dp.callback_query(F.data == "adm:squad_list")
async def cb_admin_squad_list(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute(
            "SELECT branch, child_name, dob, weight, full_name FROM users WHERE is_squad = 1 ORDER BY full_name"
        )
        rows = await cur.fetchall()
    if not rows:
        await callback.message.answer("В сборной пока никого нет.")
        await callback.answer()
        return
    lines = [f"• {branch_label(b)} | {c or f} ({d or '-'}, {w or '-'} кг)" for b, c, d, w, f in rows]
    await callback.message.answer("<b>Список сборной:</b>\n" + "\n".join(lines), parse_mode="HTML")
    await callback.answer()


@dp.callback_query(F.data == "adm:export_excel")
async def cb_admin_export_excel(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    path = await generate_excel_report()
    await callback.message.answer_document(FSInputFile(path), caption="Отчёт клуба")
    await callback.answer()


@dp.callback_query(F.data == "adm:delete_menu")
async def cb_admin_delete_menu(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    async with aiosqlite.connect(DB_PATH) as db:
        cur = await db.execute("SELECT tg_id, full_name, child_name FROM users ORDER BY full_name LIMIT 30")
        rows = await cur.fetchall()
    if not rows:
        await callback.message.answer("Пользователей для удаления нет.")
        await callback.answer()
        return
    buttons = [
        [InlineKeyboardButton(text=f"❌ {c or f or uid}", callback_data=f"adm:del:{uid}")]
        for uid, f, c in rows
    ]
    await callback.message.answer(
        "Выберите пользователя для удаления и добавления в ЧС:",
        reply_markup=InlineKeyboardMarkup(inline_keyboard=buttons),
    )
    await callback.answer()


@dp.callback_query(F.data.startswith("adm:del:"))
async def cb_admin_delete_user(callback: CallbackQuery) -> None:
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    target_id = int(callback.data.split(":", 2)[2])
    await delete_and_blacklist_user(target_id)
    await callback.message.edit_text(f"Пользователь <code>{target_id}</code> удалён и добавлен в ЧС.", parse_mode="HTML")
    await callback.answer()


@dp.callback_query(F.data == "adm:toggle_order")
async def cb_admin_toggle_order(callback: CallbackQuery) -> None:
    global admin_order_enabled
    if not callback.from_user or callback.from_user.id != ADMIN_ID or not callback.message:
        return
    admin_order_enabled = not admin_order_enabled
    await callback.message.edit_text("Панель администратора:", reply_markup=admin_menu_kb())
    await callback.answer("Заказы включены" if admin_order_enabled else "Заказы выключены")


async def _health_handler(_request: web.Request) -> web.Response:
    return web.Response(text="OK", status=200)


async def _start_http_server() -> web.AppRunner:
    app = web.Application()
    app.router.add_get("/", _health_handler)
    app.router.add_get("/health", _health_handler)
    runner = web.AppRunner(app)
    await runner.setup()
    site = web.TCPSite(runner, host="0.0.0.0", port=PORT)
    await site.start()
    logger.info("HTTP health server listening on 0.0.0.0:%s", PORT)
    return runner


async def main() -> None:
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN is not set in environment")
    await init_db()
    runner = await _start_http_server()
    bot = Bot(token=BOT_TOKEN)
    try:
        await bot.delete_webhook(drop_pending_updates=False)
        await dp.start_polling(bot)
    finally:
        await runner.cleanup()
        await bot.session.close()


if __name__ == "__main__":
    asyncio.run(main())
