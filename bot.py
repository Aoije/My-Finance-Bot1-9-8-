"""My Finance Bot: aiogram 3 + aiosqlite."""

import asyncio
import calendar
import hashlib
import hmac
import io
import json
import logging
import math
import os
import re
import time
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from finance_utils import (money, parse_amount, scan_amount, parse_money, decimal_amount,
                           MAX_AMOUNT, budget_status, make_csv, make_xlsx, openpyxl)
from finance_storage import DatabaseGate
from webapp_ui import WEBAPP_HTML
from pathlib import Path
from urllib.parse import parse_qsl
from zoneinfo import ZoneInfo

import aiohttp
import aiosqlite
from aiohttp import web
from aiogram import BaseMiddleware, Bot, Dispatcher, F, Router
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import Command, CommandStart, StateFilter
from aiogram.filters.callback_data import CallbackData
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import SimpleEventIsolation
from aiogram.types import (
    BotCommand,
    BufferedInputFile,
    CallbackQuery,
    ErrorEvent,
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    MenuButtonWebApp,
    Message,
    ReplyKeyboardMarkup,
    ReplyKeyboardRemove,
    WebAppInfo,
)
from apscheduler.schedulers.asyncio import AsyncIOScheduler
from matplotlib.backends.backend_pdf import PdfPages
from matplotlib.figure import Figure

try:
    from dotenv import load_dotenv

    load_dotenv()
except ImportError:
    pass




# =====================================
# НАСТРОЙКИ
# =====================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(name)s: %(message)s",
)
log = logging.getLogger("finance_bot")

TOKEN = os.getenv("BOT_TOKEN")


DB_PATH = os.getenv("DB_PATH", "finance.db")
BACKUP_DIR = Path(os.getenv("BACKUP_DIR", "backups"))
ADMIN_ID = int(os.getenv("ADMIN_ID", "0") or 0)
RATES_URL = "https://www.cbr-xml-daily.ru/daily_json.js"
PAGE_SIZE = 5

# Мини-приложение: публичный HTTPS-адрес (например, от cloudflared) и порт сервера
WEBAPP_URL = (os.getenv("WEBAPP_URL") or "").strip().rstrip("/")
WEBAPP_HOST = os.getenv("WEBAPP_HOST", "127.0.0.1")
WEBAPP_PORT = int(os.getenv("WEBAPP_PORT", "8080") or 8080)
UTC = timezone.utc

router = Router()
db: aiosqlite.Connection = None  # type: ignore[assignment]


# =====================================
# ВАЛЮТЫ, ПОЯСА, КОНСТАНТЫ
# =====================================

CURRENCIES = {
    "🇷🇺 RUB": "₽",
    "🇺🇸 USD": "$",
    "🇪🇺 EUR": "€",
    "🇸🇪 SEK": "kr",
}
SYMBOL_TO_CODE = {"₽": "RUB", "$": "USD", "€": "EUR", "kr": "SEK"}
CODE_TO_SYMBOL = {v: k for k, v in SYMBOL_TO_CODE.items()}



CUSTOM_TZ_BUTTON = "🕒 Ввести своё"
TIMEZONES = {
    "🇷🇺 Москва": "Europe/Moscow",
    "Калининград": "Europe/Kaliningrad",
    "Самара": "Europe/Samara",
    "Екатеринбург": "Asia/Yekaterinburg",
    "Омск": "Asia/Omsk",
    "Новосибирск": "Asia/Novosibirsk",
    "Красноярск": "Asia/Krasnoyarsk",
    "Иркутск": "Asia/Irkutsk",
    "Якутск": "Asia/Yakutsk",
    "Владивосток": "Asia/Vladivostok",
    "🇸🇪 Стокгольм": "Europe/Stockholm",
    "🇩🇪 Берлин": "Europe/Berlin",
    "🇬🇧 Лондон": "Europe/London",
    "🇺🇸 Нью-Йорк": "America/New_York",
    "🇹🇷 Стамбул": "Europe/Istanbul",
    "🇦🇪 Дубай": "Asia/Dubai",
}

MONTHS = [
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
]
MONTHS_SHORT = [
    "янв", "фев", "мар", "апр", "май", "июн",
    "июл", "авг", "сен", "окт", "ноя", "дек",
]
WEEKDAYS = ["пн", "вт", "ср", "чт", "пт", "сб", "вс"]

KIND_NAMES = {"income": "Доход", "expense": "Расход", "saving": "Накопление"}
KIND_ICONS = {"income": "📈", "expense": "📉", "saving": "🏦"}


# =====================================
# БАЗА ДАННЫХ
# =====================================

db_gate = DatabaseGate()


async def fetchall(sql, params=()):
    return await db_gate.fetchall(db, sql, params)


async def fetchone(sql, params=()):
    return await db_gate.fetchone(db, sql, params)


async def execute(sql, params=()):
    return await db_gate.execute(db, sql, params)


def write_transaction():
    return db_gate.transaction(db)

async def add_column_if_missing(table, column, ddl):
    cols = [r[1] for r in await fetchall(f"PRAGMA table_info({table})")]
    if column not in cols:
        await db.execute(f"ALTER TABLE {table} ADD COLUMN {column} {ddl}")


async def init_db():
    global db
    db = await aiosqlite.connect(DB_PATH)
    await db.execute("PRAGMA foreign_keys = ON")
    await db.execute("PRAGMA busy_timeout = 5000")
    # SQLite умеет lower() только для ASCII, поэтому своя функция
    await db.create_function(
        "ulower", 1, lambda s: s.lower() if isinstance(s, str) else s
    )

    await db.execute("""
    CREATE TABLE IF NOT EXISTS transactions (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        kind TEXT NOT NULL,
        amount REAL NOT NULL,
        category TEXT NOT NULL,
        created_at TEXT NOT NULL
    )""")
    await db.execute("""
    CREATE TABLE IF NOT EXISTS budgets (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        category TEXT NOT NULL,
        amount REAL NOT NULL,
        UNIQUE(user_id, category)
    )""")
    await db.execute("""
    CREATE TABLE IF NOT EXISTS savings (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        title TEXT NOT NULL,
        target REAL NOT NULL,
        saved REAL NOT NULL DEFAULT 0
    )""")
    await db.execute("""
    CREATE TABLE IF NOT EXISTS user_settings (
        user_id INTEGER PRIMARY KEY,
        currency TEXT NOT NULL,
        timezone_offset INTEGER
    )""")
    await db.execute("""
    CREATE TABLE IF NOT EXISTS recurring (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        user_id INTEGER NOT NULL,
        kind TEXT NOT NULL,
        amount REAL NOT NULL,
        category TEXT NOT NULL,
        day INTEGER NOT NULL,
        last_run TEXT
    )""")

    # Миграции старой схемы
    await add_column_if_missing("transactions", "note", "TEXT NOT NULL DEFAULT ''")
    await add_column_if_missing("transactions", "goal_id", "INTEGER")
    await add_column_if_missing("user_settings", "timezone", "TEXT")
    await add_column_if_missing("user_settings", "remind_daily", "INTEGER NOT NULL DEFAULT 1")
    await add_column_if_missing("user_settings", "remind_weekly", "INTEGER NOT NULL DEFAULT 1")
    await add_column_if_missing("user_settings", "last_daily", "TEXT")
    await add_column_if_missing("user_settings", "last_weekly", "TEXT")

    await db.execute(
        "CREATE INDEX IF NOT EXISTS idx_tx_user_date "
        "ON transactions(user_id, created_at)"
    )
    await db.commit()

    # Старый числовой сдвиг -> строка "UTC+03:00"
    rows = await fetchall(
        "SELECT user_id, timezone_offset FROM user_settings "
        "WHERE timezone IS NULL AND timezone_offset IS NOT NULL"
    )
    for user_id, offset in rows:
        sign = "+" if offset >= 0 else "-"
        h, m = divmod(abs(offset), 60)
        await db.execute(
            "UPDATE user_settings SET timezone = ? WHERE user_id = ?",
            (f"UTC{sign}{h:02d}:{m:02d}", user_id),
        )
    await db.commit()

    # Старые даты "ДД.ММ.ГГГГ ЧЧ:ММ" (местное время) -> ISO в UTC
    rows = await fetchall(
        "SELECT id, user_id, created_at FROM transactions "
        "WHERE created_at LIKE '__.__.____ __:__'"
    )
    tz_cache = {}
    for tx_id, user_id, created_at in rows:
        if user_id not in tz_cache:
            tz_cache[user_id] = await get_tz(user_id)
        try:
            local = datetime.strptime(created_at, "%d.%m.%Y %H:%M")
        except ValueError:
            continue
        local = local.replace(tzinfo=tz_cache[user_id])
        await db.execute(
            "UPDATE transactions SET created_at = ? WHERE id = ?",
            (utc_str(local), tx_id),
        )
    await db.commit()


async def backup_db():
    """Атомарная замена готовой копии; существующий backup не удаляется до успеха."""
    temp = None
    try:
        async with db_gate.access():
            BACKUP_DIR.mkdir(parents=True, exist_ok=True)
            target = BACKUP_DIR / f"finance-{datetime.now(UTC):%Y%m%d}.db"
            temp = target.with_suffix(".tmp")
            temp.unlink(missing_ok=True)
            async with db.execute("VACUUM INTO ?", (str(temp),)):
                pass
            os.chmod(temp, 0o600)
            temp.replace(target)
            for old in sorted(BACKUP_DIR.glob("finance-*.db"))[:-7]:
                old.unlink()
            log.info("Резервная копия: %s", target)
            return target
    except Exception:
        if temp is not None:
            temp.unlink(missing_ok=True)
        log.exception("Не удалось сделать резервную копию")
        return None

# =====================================
# ВРЕМЯ
# =====================================

def parse_tz(name):
    if not name:
        return UTC
    m = re.fullmatch(r"UTC([+-])(\d{2}):(\d{2})", name)
    if m:
        delta = timedelta(hours=int(m[2]), minutes=int(m[3]))
        return timezone(delta if m[1] == "+" else -delta)
    try:
        return ZoneInfo(name)
    except Exception:
        return UTC


async def get_tz(user_id):
    row = await fetchone(
        "SELECT timezone FROM user_settings WHERE user_id = ?", (user_id,)
    )
    return parse_tz(row[0] if row else None)


async def get_currency(user_id):
    row = await fetchone(
        "SELECT currency FROM user_settings WHERE user_id = ?", (user_id,)
    )
    return row[0] if row and row[0] else "₽"


def utc_str(dt):
    return dt.astimezone(UTC).strftime("%Y-%m-%d %H:%M:%S")


def local_dt(s, tz):
    return datetime.strptime(s, "%Y-%m-%d %H:%M:%S").replace(tzinfo=UTC).astimezone(tz)


def fmt_dt(s, tz):
    return local_dt(s, tz).strftime("%d.%m.%Y %H:%M")


def month_start(dt):
    return dt.replace(day=1, hour=0, minute=0, second=0, microsecond=0)


def day_start(dt):
    return dt.replace(hour=0, minute=0, second=0, microsecond=0)


def shift_month(dt, shift):
    idx = dt.year * 12 + dt.month - 1 + shift
    return dt.replace(year=idx // 12, month=idx % 12 + 1, day=1)


# =====================================
# ОБЩИЕ ФУНКЦИИ
# =====================================



_rates = {"ts": 0.0, "data": {"RUB": 1.0}}


async def get_rates():
    if time.time() - _rates["ts"] < 3600 and len(_rates["data"]) > 1:
        return _rates["data"]
    try:
        timeout = aiohttp.ClientTimeout(total=10)
        async with aiohttp.ClientSession(timeout=timeout) as session:
            async with session.get(RATES_URL) as resp:
                resp.raise_for_status()
                data = await resp.json(content_type=None)
        rates = {"RUB": 1.0}
        for code, v in data["Valute"].items():
            rate = float(v["Value"]) / float(v["Nominal"])
            if math.isfinite(rate) and rate > 0:
                rates[code] = rate
        _rates["data"] = rates
        _rates["ts"] = time.time()
    except Exception:
        log.warning("Не удалось получить курсы валют", exc_info=True)
    return _rates["data"]


async def convert(amount, src, dst):
    if src == dst:
        return amount
    rates = await get_rates()
    if src not in rates or dst not in rates:
        return None
    try:
        converted = Decimal(str(amount)) * Decimal(str(rates[src])) / Decimal(str(rates[dst]))
        if not converted.is_finite() or converted <= 0:
            return None
        return float(converted)
    except (InvalidOperation, ZeroDivisionError, OverflowError):
        return None


async def to_main(user_id, amount, code):
    """Переводит сумму в основную валюту. Возвращает (сумма, заметка, ошибка)."""
    main_code = SYMBOL_TO_CODE.get(await get_currency(user_id), "RUB")
    if code is None or code == main_code:
        return amount, "", None
    converted = await convert(amount, code, main_code)
    if converted is None:
        return None, "", (
            "Не удалось получить курс валют. Попробуй позже "
            "или введи сумму в основной валюте."
        )
    rounded = parse_amount(converted)
    if rounded is None:
        return None, "", "Сумма после конвертации вне допустимого диапазона."
    return rounded, f"{amount:g} {code}", None


async def resolve_category(user_id, text):
    """Приводит категорию к уже существующему написанию (без учёта регистра)."""
    text = " ".join(text.split())
    row = await fetchone(
        "SELECT category FROM transactions WHERE user_id = ? "
        "AND ulower(category) = ? LIMIT 1",
        (user_id, text.lower()),
    )
    if row is None:
        row = await fetchone(
            "SELECT category FROM budgets WHERE user_id = ? "
            "AND ulower(category) = ? LIMIT 1",
            (user_id, text.lower()),
        )
    if row:
        return row[0]
    return text[:1].upper() + text[1:]


async def top_categories(user_id, kind, limit=8):
    rows = await fetchall(
        "SELECT category, COUNT(*) AS c FROM transactions "
        "WHERE user_id = ? AND kind = ? "
        "GROUP BY ulower(category) ORDER BY c DESC LIMIT ?",
        (user_id, kind, limit),
    )
    return [r[0] for r in rows]


async def add_tx(user_id, kind, amount, category, note="", goal_id=None):
    return await execute(
        "INSERT INTO transactions "
        "(user_id, kind, amount, category, note, created_at, goal_id) "
        "VALUES (?, ?, ?, ?, ?, ?, ?)",
        (user_id, kind, amount, category, note,
         utc_str(datetime.now(UTC)), goal_id),
    )


async def get_balance(user_id):
    row = await fetchone("""
        SELECT
            ROUND(COALESCE(SUM(CASE WHEN kind = 'income'  THEN amount END), 0), 2),
            ROUND(COALESCE(SUM(CASE WHEN kind = 'expense' THEN amount END), 0), 2),
            ROUND(COALESCE(SUM(CASE WHEN kind = 'saving'  THEN amount END), 0), 2)
        FROM transactions WHERE user_id = ?
    """, (user_id,))
    income, expense, saved = row
    return income, expense, saved, round(income - expense - saved, 2)


async def sum_kind(user_id, kind, start, end, category=None):
    sql = (
        "SELECT ROUND(COALESCE(SUM(amount), 0), 2) FROM transactions "
        "WHERE user_id = ? AND kind = ? AND created_at >= ? AND created_at < ?"
    )
    params = [user_id, kind, utc_str(start), utc_str(end)]
    if category:
        sql += " AND ulower(category) = ?"
        params.append(category.lower())
    return (await fetchone(sql, params))[0]


async def safe_edit(message, text, markup=None):
    try:
        await message.edit_text(text, reply_markup=markup)
    except TelegramBadRequest as e:
        if "message is not modified" not in str(e):
            await message.answer(text, reply_markup=markup)


def progress_bar(pct):
    filled = max(0, min(10, int(pct // 10)))
    bar = "▓" * filled + "░" * (10 - filled)
    return ("🔴 " if pct >= 100 else "") + bar


# =====================================
# КЛАВИАТУРЫ
# =====================================

MAIN_KB = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="➕ Доход"), KeyboardButton(text="➖ Расход")],
        [KeyboardButton(text="💰 Баланс"), KeyboardButton(text="📜 История")],
        [KeyboardButton(text="📊 Статистика"), KeyboardButton(text="🎯 Бюджеты")],
        [KeyboardButton(text="🏦 Накопления"), KeyboardButton(text="🔁 Регулярные")],
        [KeyboardButton(text="⚙️ Настройки")],
    ],
    resize_keyboard=True,
)

CURRENCY_KB = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="🇷🇺 RUB"), KeyboardButton(text="🇺🇸 USD")],
        [KeyboardButton(text="🇪🇺 EUR"), KeyboardButton(text="🇸🇪 SEK")],
    ],
    resize_keyboard=True,
)


def build_tz_kb():
    labels = list(TIMEZONES)
    rows = [
        [KeyboardButton(text=t) for t in labels[i:i + 2]]
        for i in range(0, len(labels), 2)
    ]
    rows.append([KeyboardButton(text=CUSTOM_TZ_BUTTON)])
    return ReplyKeyboardMarkup(keyboard=rows, resize_keyboard=True)


TZ_KB = build_tz_kb()


def btn(text, cd):
    return InlineKeyboardButton(
        text=text, callback_data=cd if isinstance(cd, str) else cd.pack()
    )


def ikb(rows):
    return InlineKeyboardMarkup(inline_keyboard=rows)


class Hist(CallbackData, prefix="h"):
    act: str
    val: str = ""


class Tx(CallbackData, prefix="t"):
    act: str
    id: int = 0


class CatPick(CallbackData, prefix="c"):
    idx: int


class Stat(CallbackData, prefix="s"):
    period: str


class Bud(CallbackData, prefix="b"):
    act: str
    id: int = 0


class Sav(CallbackData, prefix="g"):
    act: str
    id: int = 0


class Rec(CallbackData, prefix="r"):
    act: str
    id: int = 0


class Cfg(CallbackData, prefix="cfg"):
    act: str
    val: str = ""


def skip_kb():
    return ikb([[btn("⏭ Пропустить", "skipnote")]])


def cat_keyboard(options):
    rows = []
    for i in range(0, len(options), 2):
        rows.append([btn(c, CatPick(idx=i + j)) for j, c in enumerate(options[i:i + 2])])
    rows.append([btn("✏️ Другая", CatPick(idx=-1))])
    return ikb(rows)


def tx_actions_kb(tx_id):
    return ikb([[
        btn("✏️ Изменить", Tx(act="open", id=tx_id)),
        btn("↩️ Отменить", Tx(act="del_yes", id=tx_id)),
    ]])


# =====================================
# СОСТОЯНИЯ
# =====================================

class S(StatesGroup):
    currency = State()
    timezone = State()

    amount = State()
    category = State()
    note = State()

    edit_value = State()
    search = State()
    date_range = State()

    budget_category = State()
    budget_amount = State()

    saving_title = State()
    saving_target = State()
    saving_amount = State()

    rec_amount = State()
    rec_category = State()
    rec_day = State()


# =====================================
# MIDDLEWARE И ОБРАБОТКА ОШИБОК
# =====================================

class SetupMiddleware(BaseMiddleware):
    """Пока валюта и часовой пояс не выбраны, работает только /start."""

    async def __call__(self, handler, event, data):
        # Финансовые данные никогда не показываются в группах и каналах.
        msg = event.message if isinstance(event, CallbackQuery) else event
        if getattr(getattr(msg, "chat", None), "type", None) != "private":
            if isinstance(event, CallbackQuery):
                await event.answer("Открой бота в личном чате.", show_alert=True)
            elif isinstance(event, Message) and (event.text or "").startswith("/start"):
                await event.answer("Для работы с финансами открой бота в личном чате.")
            return None
        user = data.get("event_from_user")
        if user is None:
            return None

        if isinstance(event, Message) and (event.text or "").startswith("/start"):
            return await handler(event, data)

        state = data.get("state")
        if state is not None:
            current = await state.get_state()
            if current in (S.currency.state, S.timezone.state):
                return await handler(event, data)

        row = await fetchone(
            "SELECT currency, timezone FROM user_settings WHERE user_id = ?",
            (user.id,),
        )
        if row and row[0] and row[1]:
            return await handler(event, data)

        text = "Сначала настрой бота: /start"
        if isinstance(event, CallbackQuery):
            await event.answer(text, show_alert=True)
        elif isinstance(event, Message):
            await event.answer(text)
        return None


router.message.outer_middleware(SetupMiddleware())
router.callback_query.outer_middleware(SetupMiddleware())


@router.errors()
async def on_error(event: ErrorEvent):
    log.exception("Необработанная ошибка", exc_info=event.exception)
    update = event.update
    try:
        if update.message:
            await update.message.answer("⚠️ Что-то пошло не так. Попробуй ещё раз.")
        elif update.callback_query:
            await update.callback_query.answer("⚠️ Ошибка, попробуй ещё раз", show_alert=True)
    except Exception:
        pass
    return True


# =====================================
# КОМАНДЫ
# =====================================

HELP_TEXT = (
    "ℹ️ Как пользоваться\n\n"
    "Быстрый ввод одной строкой:\n"
    "• «кофе 250» — расход\n"
    "• «+50000 зарплата» — доход\n"
    "• «такси 15 usd #работа» — в другой валюте, с тегом\n"
    "То же работает и после кнопок «➕ Доход» / «➖ Расход»: можно сразу "
    "написать «250 кофе».\n\n"
    "Команды:\n"
    "/settings — настройки, экспорт, сброс\n"
    "/report — PDF-отчёт за месяц или год\n"
    "/heatmap — тепловая карта трат (дни недели × часы)\n"
    "/app — мини-приложение с дашбордом\n"
    "/budget — добавить или изменить бюджет\n"
    "/new_saving — новая цель накопления\n"
    "/export — выгрузка операций (CSV / Excel)\n"
    "/rates — курсы валют ЦБ РФ\n"
    "/cancel — отменить текущий ввод\n"
    "/reset — удалить все данные"
)


@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    row = await fetchone(
        "SELECT currency, timezone FROM user_settings WHERE user_id = ?",
        (message.from_user.id,),
    )

    if row is None or not row[0]:
        await state.set_state(S.currency)
        await state.update_data(onboarding=True)
        await message.answer(
            "👋 Добро пожаловать в My Finance Bot!\n\n"
            "Для начала выбери основную валюту:",
            reply_markup=CURRENCY_KB,
        )
    elif not row[1]:
        await state.set_state(S.timezone)
        await state.update_data(onboarding=True)
        await message.answer(
            "🕒 Выбери свой часовой пояс.\n"
            "Если нужного нет, нажми «Ввести своё».",
            reply_markup=TZ_KB,
        )
    else:
        await message.answer(
            "С возвращением! 💰\n\nВыбери действие или напиши операцию "
            "одной строкой, например «кофе 250».",
            reply_markup=MAIN_KB,
        )


@router.message(Command("help"))
async def cmd_help(message: Message):
    await message.answer(HELP_TEXT, reply_markup=MAIN_KB)


@router.message(Command("cancel"))
async def cmd_cancel(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Отменено.", reply_markup=MAIN_KB)


@router.message(Command("budget"))
async def cmd_budget(message: Message, state: FSMContext):
    await begin_budget(message, state, message.from_user.id)


@router.message(Command("new_saving"))
async def cmd_new_saving(message: Message, state: FSMContext):
    await begin_new_saving(message, state)


@router.message(Command("settings"))
async def cmd_settings(message: Message, state: FSMContext):
    await state.clear()
    text, markup = await render_settings(message.from_user.id)
    await message.answer(text, reply_markup=markup)


@router.message(Command("export"))
async def cmd_export(message: Message, state: FSMContext):
    await state.clear()
    rows = [[btn("📄 CSV", Cfg(act="export", val="csv"))]]
    if openpyxl:
        rows[0].append(btn("📗 Excel", Cfg(act="export", val="xlsx")))
    await message.answer("В каком формате выгрузить операции?", reply_markup=ikb(rows))


@router.message(Command("rates"))
async def cmd_rates(message: Message):
    user_id = message.from_user.id
    main_symbol = await get_currency(user_id)
    main_code = SYMBOL_TO_CODE.get(main_symbol, "RUB")
    rates = await get_rates()
    if len(rates) <= 1:
        await message.answer("Не удалось получить курсы. Попробуй позже.")
        return
    lines = ["💱 Курсы по данным ЦБ РФ:\n"]
    for code in SYMBOL_TO_CODE.values():
        if code == main_code:
            continue
        value = await convert(1, code, main_code)
        if value is not None:
            lines.append(f"1 {code} = {value:.2f} {main_symbol}")
    await message.answer("\n".join(lines))


@router.message(Command("reset"))
async def cmd_reset(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "⚠️ Это удалит ВСЕ твои операции, бюджеты, цели и настройки. "
        "Действие необратимо. Точно удалить?",
        reply_markup=ikb([[
            btn("🗑 Да, удалить всё", Cfg(act="reset_yes")),
            btn("Отмена", Cfg(act="close")),
        ]]),
    )


@router.message(Command("backup"))
async def cmd_backup(message: Message):
    if not ADMIN_ID or message.from_user.id != ADMIN_ID:
        return
    path = await backup_db()
    if path:
        await message.answer_document(FSInputFile(path), caption="Резервная копия базы")
    else:
        await message.answer("Не удалось создать копию, смотри логи.")


# =====================================
# ПЕРВОНАЧАЛЬНАЯ НАСТРОЙКА
# =====================================

@router.message(StateFilter(S.currency))
async def choose_currency(message: Message, state: FSMContext):
    currency = CURRENCIES.get(message.text)
    if currency is None:
        await message.answer("Выбери валюту с помощью кнопок.", reply_markup=CURRENCY_KB)
        return

    await execute(
        "INSERT INTO user_settings (user_id, currency) VALUES (?, ?) "
        "ON CONFLICT(user_id) DO UPDATE SET currency = excluded.currency",
        (message.from_user.id, currency),
    )
    await state.set_state(S.timezone)
    await message.answer(
        "✅ Валюта выбрана!\n\n🕒 Теперь выбери часовой пояс "
        "(по нему считаются даты операций и месяцы).",
        reply_markup=TZ_KB,
    )


@router.message(StateFilter(S.timezone))
async def choose_timezone(message: Message, state: FSMContext):
    text = (message.text or "").strip()

    if text == CUSTOM_TZ_BUTTON:
        await message.answer(
            "Введи название пояса, например Europe/Moscow или Asia/Tokyo,\n"
            "либо текущую местную дату и время: 21.11.2026 21:30"
        )
        return

    tz_name = TIMEZONES.get(text)

    if tz_name is None:
        try:
            ZoneInfo(text)
            tz_name = text
        except Exception:
            try:
                local = datetime.strptime(text, "%d.%m.%Y %H:%M")
            except ValueError:
                await message.answer(
                    "❌ Не понял. Выбери пояс кнопкой, введи название "
                    "вида Europe/Moscow или дату и время: 21.11.2026 21:30"
                )
                return
            utc_now = datetime.now(UTC).replace(tzinfo=None)
            diff = (local - utc_now).total_seconds() / 60
            offset = round(diff / 15) * 15
            if not -12 * 60 <= offset <= 14 * 60:
                await message.answer(
                    "Не удалось определить смещение. Проверь дату и время."
                )
                return
            sign = "+" if offset >= 0 else "-"
            h, m = divmod(abs(offset), 60)
            tz_name = f"UTC{sign}{h:02d}:{m:02d}"

    await execute(
        "UPDATE user_settings SET timezone = ? WHERE user_id = ?",
        (tz_name, message.from_user.id),
    )
    data = await state.get_data()
    await state.clear()

    now = datetime.now(parse_tz(tz_name))
    if data.get("onboarding"):
        currency = await get_currency(message.from_user.id)
        await message.answer(
            "🎉 Настройка завершена!\n\n"
            f"💰 Валюта: {currency}\n"
            f"🕒 Часовой пояс: {tz_name} (сейчас {now:%H:%M})\n\n"
            "Теперь можно вести учёт. Напиши, например, «кофе 250» или "
            "нажми кнопку ниже. Подсказка: /help",
            reply_markup=MAIN_KB,
        )
    else:
        await message.answer(
            f"✅ Часовой пояс: {tz_name} (сейчас {now:%H:%M})",
            reply_markup=MAIN_KB,
        )


# =====================================
# МЕНЮ
# =====================================

async def extract_category(user_id, words):
    """Из слов сообщения выделяет категорию и остаток (заметку).

    Сначала ищет среди уже существующих категорий (в том числе из нескольких
    слов), иначе берёт первое слово. Возвращает (категория, слова_заметки).
    """
    phrase = " ".join(words)
    category, note_words = None, []
    if phrase:
        known = await fetchall(
            "SELECT DISTINCT category FROM transactions WHERE user_id = ? "
            "UNION SELECT category FROM budgets WHERE user_id = ?",
            (user_id, user_id),
        )
        best = ""
        for (known_cat,) in known:
            low = known_cat.lower()
            if (phrase.lower() == low or phrase.lower().startswith(low + " ")) and len(known_cat) > len(best):
                best = known_cat
        if best:
            category = best
            note_words = phrase[len(best):].split()
        else:
            category = words[0]
            note_words = words[1:]
    if not category:
        category = "Без категории"
    category = (await resolve_category(user_id, category))[:50]
    return category, note_words


@router.message(F.text.in_(["➕ Доход", "➖ Расход"]))
async def begin_transaction(message: Message, state: FSMContext):
    await state.clear()
    kind = "income" if message.text == "➕ Доход" else "expense"
    await state.update_data(kind=kind)
    await state.set_state(S.amount)
    await message.answer(
        "Введи сумму. Можно сразу с категорией и заметкой одним сообщением:\n"
        "«250 кофе», «кофе 250 #работа», «15 usd такси»",
        reply_markup=MAIN_KB,
    )


@router.message(F.text == "💰 Баланс")
async def show_balance(message: Message, state: FSMContext):
    await state.clear()
    user_id = message.from_user.id
    income, expense, saved, free = await get_balance(user_id)
    cur = await get_currency(user_id)
    await message.answer(
        "💰 Твой баланс:\n\n"
        f"📈 Доходы: {money(income, cur)}\n"
        f"📉 Расходы: {money(expense, cur)}\n"
        f"🏦 В накоплениях: {money(saved, cur)}\n"
        "━━━━━━━━━━━━\n"
        f"Свободно: {money(free, cur)}"
    )


@router.message(F.text == "📜 История")
async def show_history(message: Message, state: FSMContext):
    await state.clear()
    text, markup = await render_history(message.from_user.id, state, 0)
    await message.answer(text, reply_markup=markup)


@router.message(F.text == "📊 Статистика")
async def show_statistics(message: Message, state: FSMContext):
    await state.clear()
    await send_stats(message, message.from_user.id, "month")


@router.message(F.text == "🎯 Бюджеты")
async def show_budgets(message: Message, state: FSMContext):
    await state.clear()
    text, markup = await render_budgets(message.from_user.id)
    await message.answer(text, reply_markup=markup)


@router.message(F.text == "🏦 Накопления")
async def show_savings(message: Message, state: FSMContext):
    await state.clear()
    text, markup = await render_savings(message.from_user.id)
    await message.answer(text, reply_markup=markup)


@router.message(F.text == "🔁 Регулярные")
async def show_recurring(message: Message, state: FSMContext):
    await state.clear()
    text, markup = await render_recurring(message.from_user.id)
    await message.answer(text, reply_markup=markup)


@router.message(F.text == "⚙️ Настройки")
async def show_settings(message: Message, state: FSMContext):
    await state.clear()
    text, markup = await render_settings(message.from_user.id)
    await message.answer(text, reply_markup=markup)


# =====================================
# ДОХОДЫ И РАСХОДЫ (диалог)
# =====================================

async def ask_category(msg, state, user_id, kind, prompt):
    options = await top_categories(user_id, kind)
    await state.update_data(cat_options=options)
    if options:
        await msg.answer(prompt, reply_markup=cat_keyboard(options))
    else:
        await msg.answer(prompt + "\n(напиши название категории)")


async def proceed_category(msg, state, category):
    current = await state.get_state()
    await state.update_data(category=category)

    if current == S.category.state:
        await state.set_state(S.note)
        await msg.answer(
            f"Категория: {category}\n\n"
            "Добавь заметку или #теги (необязательно):",
            reply_markup=skip_kb(),
        )
    elif current == S.budget_category.state:
        await state.set_state(S.budget_amount)
        await msg.answer(f"Категория «{category}». Введи сумму бюджета на месяц:")
    elif current == S.rec_category.state:
        await state.set_state(S.rec_day)
        await msg.answer("В какой день месяца повторять операцию? (1–31)")


@router.message(StateFilter(S.amount), F.text)
async def get_amount(message: Message, state: FSMContext):
    user_id = message.from_user.id
    tokens = message.text.split()
    found = scan_amount(tokens)
    if found is None:
        await message.answer(
            "Не нашёл сумму. Введи число больше нуля, можно сразу с категорией: "
            "«250 кофе» или «5 usd»."
        )
        return

    _, amount, code, used = found
    rest = [t for i, t in enumerate(tokens) if i not in used]
    tags = [t for t in rest if t.startswith("#") and len(t) > 1]
    words = [t for t in rest if t not in tags]

    amount, orig_note, error = await to_main(user_id, amount, code)
    if error:
        await message.answer(error)
        return

    data = await state.get_data()
    kind = data["kind"]

    if words:
        # Сумма и категория пришли вместе: сохраняем сразу
        category, note_words = await extract_category(user_id, words)
        note = " ".join(x for x in (" ".join(note_words), " ".join(tags)) if x)[:200]
        await state.update_data(amount=amount, orig=orig_note, category=category)
        await finalize_tx(message, state, user_id, note)
        return

    await state.update_data(amount=amount, orig=orig_note, tags=" ".join(tags))
    await state.set_state(S.category)
    await ask_category(message, state, user_id, kind, "Выбери категорию:")


@router.message(StateFilter(S.category, S.budget_category, S.rec_category), F.text)
async def get_category_text(message: Message, state: FSMContext):
    category = " ".join(message.text.split())
    if not category or len(category) > 50:
        await message.answer("Категория должна содержать от 1 до 50 символов.")
        return
    category = await resolve_category(message.from_user.id, category)
    await proceed_category(message, state, category)


@router.callback_query(
    CatPick.filter(), StateFilter(S.category, S.budget_category, S.rec_category)
)
async def pick_category(cb: CallbackQuery, callback_data: CatPick, state: FSMContext):
    data = await state.get_data()
    options = data.get("cat_options", [])
    await cb.answer()
    try:
        await cb.message.edit_reply_markup(reply_markup=None)
    except TelegramBadRequest:
        pass

    if callback_data.idx == -1:
        await cb.message.answer("Введи название категории:")
        return
    if callback_data.idx >= len(options):
        await cb.message.answer("Кнопка устарела, введи категорию текстом.")
        return
    await proceed_category(cb.message, state, options[callback_data.idx])


async def finalize_tx(msg, state, user_id, note):
    data = await state.get_data()
    kind, amount, category = data["kind"], data["amount"], data["category"]
    full_note = " ".join(
        x for x in (data.get("orig", ""), data.get("tags", ""), note) if x
    )[:200]
    tx_id = await add_tx(user_id, kind, amount, category, full_note)
    await state.clear()
    await msg.answer(
        await saved_report(user_id, kind, amount, category, full_note),
        reply_markup=tx_actions_kb(tx_id),
    )


@router.message(StateFilter(S.note), F.text)
async def get_note(message: Message, state: FSMContext):
    note = " ".join(message.text.split())
    if len(note) > 200:
        await message.answer("Заметка слишком длинная (максимум 200 символов).")
        return
    await finalize_tx(message, state, message.from_user.id, note)


@router.callback_query(F.data == "skipnote", StateFilter(S.note))
async def skip_note(cb: CallbackQuery, state: FSMContext):
    await cb.answer()
    try:
        await cb.message.edit_reply_markup(reply_markup=None)
    except TelegramBadRequest:
        pass
    await finalize_tx(cb.message, state, cb.from_user.id, "")


async def budget_alert(user_id, category):
    row = await fetchone(
        "SELECT amount FROM budgets WHERE user_id = ? AND ulower(category) = ?",
        (user_id, category.lower()),
    )
    if not row:
        return ""
    limit = row[0]
    cur = await get_currency(user_id)
    tz = await get_tz(user_id)
    start = month_start(datetime.now(tz))
    spent = await sum_kind(user_id, "expense", start, shift_month(start, 1), category)
    status = budget_status(spent, limit)
    if not status:
        return ""
    detail = f"{money(spent, cur)} из {money(limit, cur)}"
    if status == "превышен":
        return f"\n\n🚨 Лимит бюджета «{category}» превышен: {detail}"
    if status == "достигнут":
        return f"\n\n🎯 Лимит бюджета «{category}» достигнут: {detail}"
    return f"\n\n⚠️ Достигнут порог 80% бюджета «{category}»: {detail}"


async def saved_report(user_id, kind, amount, category, note):
    cur = await get_currency(user_id)
    _, _, _, free = await get_balance(user_id)
    text = (
        f"✅ {KIND_NAMES[kind]} сохранён!\n\n"
        f"Сумма: {money(amount, cur)}\n"
        f"Категория: {category}\n"
    )
    if note:
        text += f"Заметка: {note}\n"
    text += f"\n💰 Свободно: {money(free, cur)}"
    if kind == "expense":
        text += await budget_alert(user_id, category)
    return text


# =====================================
# ИСТОРИЯ
# =====================================

async def render_history(user_id, state, page):
    data = await state.get_data()
    kind = data.get("hist_kind")
    cat = data.get("hist_cat")
    query = data.get("hist_q")

    where = ["user_id = ?"]
    params = [user_id]
    if kind:
        where.append("kind = ?")
        params.append(kind)
    if cat:
        where.append("ulower(category) = ?")
        params.append(cat.lower())
    if query:
        like = f"%{query.lower()}%"
        where.append("(ulower(category) LIKE ? OR ulower(note) LIKE ?)")
        params += [like, like]
    where_sql = " AND ".join(where)

    total = (await fetchone(
        f"SELECT COUNT(*) FROM transactions WHERE {where_sql}", params
    ))[0]
    pages = max(1, math.ceil(total / PAGE_SIZE))
    page = min(max(page, 0), pages - 1)
    await state.update_data(hist_page=page)

    rows = await fetchall(
        f"SELECT id, kind, amount, category, note, created_at "
        f"FROM transactions WHERE {where_sql} "
        f"ORDER BY created_at DESC, id DESC LIMIT ? OFFSET ?",
        params + [PAGE_SIZE, page * PAGE_SIZE],
    )

    cur = await get_currency(user_id)
    tz = await get_tz(user_id)

    header = "📜 История"
    filters = []
    if kind:
        filters.append(KIND_NAMES[kind].lower() + "и" if kind != "saving" else "накопления")
    if cat:
        filters.append(f"категория «{cat}»")
    if query:
        filters.append(f"поиск «{query}»")
    if filters:
        header += "\nФильтр: " + ", ".join(filters)
    header += f"\nВсего: {total}\n"

    lines = [header]
    if not rows:
        lines.append("Ничего не найдено.")
    for n, (tx_id, k, amount, category, note, created_at) in enumerate(rows, 1):
        sign = {"income": "+", "expense": "−"}.get(k, "🏦 ")
        line = f"{n}. {sign}{money(amount, cur)} — {category}\n    📅 {fmt_dt(created_at, tz)}"
        if note:
            line += f"\n    📝 {note}"
        lines.append(line)

    keyboard = []
    if rows:
        keyboard.append([
            btn(str(n), Tx(act="open", id=r[0])) for n, r in enumerate(rows, 1)
        ])

    nav = []
    if page > 0:
        nav.append(btn("◀️", Hist(act="page", val=str(page - 1))))
    nav.append(btn(f"{page + 1}/{pages}", Hist(act="noop")))
    if page < pages - 1:
        nav.append(btn("▶️", Hist(act="page", val=str(page + 1))))
    keyboard.append(nav)

    kind_row = []
    for label, value in (("Все", "all"), ("📈", "income"), ("📉", "expense"), ("🏦", "saving")):
        active = (kind or "all") == value
        kind_row.append(btn(("• " if active else "") + label, Hist(act="kind", val=value)))
    keyboard.append(kind_row)

    tools = []
    if cat:
        tools.append(btn("✖ Категория", Hist(act="clrcat")))
    else:
        tools.append(btn("🗂 Категория", Hist(act="cat")))
    if query:
        tools.append(btn("✖ Поиск", Hist(act="clrsearch")))
    else:
        tools.append(btn("🔎 Поиск", Hist(act="search")))
    keyboard.append(tools)

    return "\n".join(lines), ikb(keyboard)


@router.callback_query(Hist.filter())
async def history_callback(cb: CallbackQuery, callback_data: Hist, state: FSMContext):
    user_id = cb.from_user.id
    act = callback_data.act

    if act == "noop":
        await cb.answer()
        return

    if act == "search":
        await state.set_state(S.search)
        await cb.message.answer("Введи слово для поиска по категории, заметке или #тегу:")
        await cb.answer()
        return

    if act == "cat":
        rows = await fetchall(
            "SELECT DISTINCT category FROM transactions WHERE user_id = ? "
            "ORDER BY category LIMIT 40",
            (user_id,),
        )
        options = [r[0] for r in rows]
        await state.update_data(hist_cat_options=options)
        keyboard = []
        for i in range(0, len(options), 2):
            keyboard.append([
                btn(c, Hist(act="setcat", val=str(i + j)))
                for j, c in enumerate(options[i:i + 2])
            ])
        keyboard.append([btn("⬅️ Назад", Hist(act="page", val="0"))])
        await safe_edit(cb.message, "Выбери категорию:", ikb(keyboard))
        await cb.answer()
        return

    page = 0
    if act == "page":
        page = int(callback_data.val or 0)
    elif act == "kind":
        await state.update_data(
            hist_kind=None if callback_data.val == "all" else callback_data.val
        )
    elif act == "setcat":
        data = await state.get_data()
        options = data.get("hist_cat_options", [])
        idx = int(callback_data.val or 0)
        if idx < len(options):
            await state.update_data(hist_cat=options[idx])
    elif act == "clrcat":
        await state.update_data(hist_cat=None)
    elif act == "clrsearch":
        await state.update_data(hist_q=None)

    text, markup = await render_history(user_id, state, page)
    await safe_edit(cb.message, text, markup)
    await cb.answer()


@router.message(StateFilter(S.search), F.text)
async def history_search(message: Message, state: FSMContext):
    query = " ".join(message.text.split())[:50]
    await state.update_data(hist_q=query)
    await state.set_state(None)
    text, markup = await render_history(message.from_user.id, state, 0)
    await message.answer(text, reply_markup=markup)


# =====================================
# КАРТОЧКА ОПЕРАЦИИ: РЕДАКТИРОВАНИЕ И УДАЛЕНИЕ
# =====================================

async def tx_card(user_id, tx_id, state):
    row = await fetchone(
        "SELECT kind, amount, category, note, created_at FROM transactions "
        "WHERE id = ? AND user_id = ?",
        (tx_id, user_id),
    )
    if row is None:
        return None
    kind, amount, category, note, created_at = row
    cur = await get_currency(user_id)
    tz = await get_tz(user_id)
    data = await state.get_data()
    back = btn("⬅️ К истории", Hist(act="page", val=str(data.get("hist_page", 0))))

    text = (
        f"{KIND_ICONS[kind]} {KIND_NAMES[kind]} №{tx_id}\n\n"
        f"Сумма: {money(amount, cur)}\n"
        f"Категория: {category}\n"
        f"Заметка: {note or '—'}\n"
        f"Дата: {fmt_dt(created_at, tz)}"
    )
    if kind == "saving":
        text += "\n\nНакопления меняются в разделе «🏦 Накопления»."
        return text, ikb([[back]])

    return text, ikb([
        [
            btn("✏️ Сумма", Tx(act="edit_amount", id=tx_id)),
            btn("✏️ Категория", Tx(act="edit_cat", id=tx_id)),
        ],
        [
            btn("✏️ Заметка", Tx(act="edit_note", id=tx_id)),
            btn("🗑 Удалить", Tx(act="del", id=tx_id)),
        ],
        [back],
    ])


@router.callback_query(Tx.filter())
async def tx_callback(cb: CallbackQuery, callback_data: Tx, state: FSMContext):
    user_id = cb.from_user.id
    tx_id = callback_data.id
    act = callback_data.act

    row = await fetchone(
        "SELECT kind FROM transactions WHERE id = ? AND user_id = ?", (tx_id, user_id)
    )
    if row is None:
        await cb.answer("Операция не найдена (возможно, уже удалена)", show_alert=True)
        return
    kind = row[0]

    if act == "open":
        await state.set_state(None)
        card = await tx_card(user_id, tx_id, state)
        if card is None:
            await cb.answer("Операция не найдена", show_alert=True)
            return
        await safe_edit(cb.message, *card)
        await cb.answer()

    elif act in ("edit_amount", "edit_cat", "edit_note"):
        if kind == "saving":
            await cb.answer("Накопления меняются в разделе «Накопления»", show_alert=True)
            return
        prompts = {
            "edit_amount": "Введи новую сумму:",
            "edit_cat": "Введи новую категорию:",
            "edit_note": "Введи новую заметку (или «-», чтобы очистить):",
        }
        await state.set_state(S.edit_value)
        await state.update_data(tx_id=tx_id, field=act)
        await cb.message.answer(prompts[act])
        await cb.answer()

    elif act == "del":
        if kind == "saving":
            await cb.answer("Накопления меняются в разделе «Накопления»", show_alert=True)
            return
        await safe_edit(
            cb.message,
            "Удалить эту операцию?",
            ikb([[
                btn("🗑 Да", Tx(act="del_yes", id=tx_id)),
                btn("Нет", Tx(act="open", id=tx_id)),
            ]]),
        )
        await cb.answer()

    elif act == "del_yes":
        if kind == "saving":
            await cb.answer("Накопления меняются в разделе «Накопления»", show_alert=True)
            return
        await execute(
            "DELETE FROM transactions WHERE id = ? AND user_id = ?", (tx_id, user_id)
        )
        data = await state.get_data()
        await safe_edit(
            cb.message,
            "🗑 Операция удалена.",
            ikb([[btn("⬅️ К истории", Hist(act="page", val=str(data.get("hist_page", 0))))]]),
        )
        await cb.answer()


@router.message(StateFilter(S.edit_value), F.text)
async def apply_edit(message: Message, state: FSMContext):
    user_id = message.from_user.id
    data = await state.get_data()
    tx_id, field = data["tx_id"], data["field"]
    text = " ".join(message.text.split())

    if field == "edit_amount":
        parsed = parse_money(text)
        if parsed is None:
            await message.answer("Введи корректную сумму больше нуля.")
            return
        amount, orig, error = await to_main(user_id, *parsed)
        if error:
            await message.answer(error)
            return
        await execute(
            "UPDATE transactions SET amount = ?, note = SUBSTR(TRIM(note || ' ' || ?), 1, 200) "
            "WHERE id = ? AND user_id = ? AND kind != 'saving'",
            (amount, orig, tx_id, user_id),
        )
    elif field == "edit_cat":
        if not text or len(text) > 50:
            await message.answer("Категория должна содержать от 1 до 50 символов.")
            return
        category = await resolve_category(user_id, text)
        await execute(
            "UPDATE transactions SET category = ? WHERE id = ? AND user_id = ?",
            (category, tx_id, user_id),
        )
    else:
        note = "" if text == "-" else text
        if len(note) > 200:
            await message.answer("Заметка слишком длинная (максимум 200 символов).")
            return
        await execute(
            "UPDATE transactions SET note = ? WHERE id = ? AND user_id = ?",
            (note, tx_id, user_id),
        )

    await state.set_state(None)
    card = await tx_card(user_id, tx_id, state)
    if card:
        await message.answer("✅ Обновлено", reply_markup=MAIN_KB)
        await message.answer(card[0], reply_markup=card[1])


# =====================================
# СТАТИСТИКА
# =====================================

def stat_kb():
    rows = [
        [
            btn("Неделя", Stat(period="week")),
            btn("Месяц", Stat(period="month")),
            btn("Год", Stat(period="year")),
        ],
        [
            btn("12 месяцев", Stat(period="12m")),
            btn("📅 Свой период", Stat(period="custom")),
        ],
        [
            btn("🔥 Тепловая карта", Stat(period="heat")),
            btn("📄 PDF-отчёт", Stat(period="pdf")),
        ],
    ]
    if WEBAPP_URL:
        rows.append([
            InlineKeyboardButton(
                text="📱 Мини-приложение", web_app=WebAppInfo(url=WEBAPP_URL)
            )
        ])
    return ikb(rows)


async def compute_period(user_id, period, custom=None):
    tz = await get_tz(user_id)
    now = datetime.now(tz)
    today = day_start(now)
    one_day = timedelta(days=1)

    if period == "week":
        start = today - timedelta(days=today.weekday())
        end = start + timedelta(days=7)
        pstart, pend = start - timedelta(days=7), start
        label = f"Неделя {start:%d.%m} – {end - one_day:%d.%m.%Y}"
    elif period == "year":
        start = today.replace(month=1, day=1)
        end = start.replace(year=start.year + 1)
        pstart, pend = start.replace(year=start.year - 1), start
        label = f"{start.year} год"
    elif period == "12m":
        this_month = month_start(now)
        start = shift_month(this_month, -11)
        end = shift_month(this_month, 1)
        pstart, pend = shift_month(start, -12), start
        label = "Последние 12 месяцев"
    elif period == "prevmonth":
        start = shift_month(month_start(now), -1)
        end = month_start(now)
        pstart, pend = shift_month(start, -1), start
        label = f"{MONTHS[start.month - 1]} {start.year}"
    elif period == "90d":
        start = today - timedelta(days=89)
        end = today + one_day
        pstart, pend = start - timedelta(days=90), start
        label = "Последние 90 дней"
    elif period == "custom" and custom:
        start, end = custom
        pstart, pend = start - (end - start), start
        label = f"{start:%d.%m.%Y} – {end - one_day:%d.%m.%Y}"
    else:
        start = month_start(now)
        end = shift_month(start, 1)
        pstart, pend = shift_month(start, -1), start
        label = f"{MONTHS[start.month - 1]} {start.year}"
    return tz, start, end, pstart, pend, label


def change_text(current, previous):
    if previous == 0:
        return "" if current == 0 else " (раньше было 0)"
    change = (current - previous) / previous * 100
    arrow = "↑" if change > 0 else "↓"
    return f" ({arrow} {abs(change):.1f}% к прошлому периоду)"


def build_chart(title, categories, labels, values, cur, by_day):
    """Рисует график в отдельном потоке (Figure, без pyplot)."""
    fig = Figure(figsize=(12, 5))
    fig.patch.set_facecolor("#f5f5fa")
    ax_pie, ax_bar = fig.subplots(1, 2, gridspec_kw={"width_ratios": [1, 1.7]})

    items = sorted(categories.items(), key=lambda kv: kv[1], reverse=True)
    if len(items) > 6:
        rest = sum(v for _, v in items[6:])
        items = items[:6] + [("Другое", rest)]
    if items and sum(v for _, v in items) > 0:
        ax_pie.pie(
            [v for _, v in items],
            labels=[(k[:14] + "…") if len(k) > 14 else k for k, _ in items],
            autopct="%1.0f%%",
            startangle=90,
            pctdistance=0.78,
            textprops={"fontsize": 9},
        )
        ax_pie.set_title("Категории расходов", fontsize=12)
    else:
        ax_pie.text(0.5, 0.5, "Нет расходов", ha="center", va="center", fontsize=12)
        ax_pie.axis("off")

    ax_bar.set_facecolor("#ffffff")
    bars = ax_bar.bar(range(len(values)), values, color="#5798e8", width=0.65)
    ax_bar.set_title(
        f"Расходы по {'дням' if by_day else 'месяцам'}, {cur}", fontsize=12
    )
    step = max(1, math.ceil(len(labels) / 16))
    ax_bar.set_xticks(range(0, len(labels), step))
    ax_bar.set_xticklabels(labels[::step], fontsize=8)
    for side in ("top", "right", "left"):
        ax_bar.spines[side].set_visible(False)
    ax_bar.grid(axis="y", alpha=0.2)
    ax_bar.set_axisbelow(True)
    if len(values) <= 16:
        for bar, value in zip(bars, values):
            if value > 0:
                ax_bar.text(
                    bar.get_x() + bar.get_width() / 2, bar.get_height(),
                    f"{value:,.0f}", ha="center", va="bottom", fontsize=8,
                )
    maximum = max(values, default=0)
    ax_bar.set_ylim(0, maximum * 1.2 if maximum > 0 else 1)

    fig.suptitle(title, fontsize=15, fontweight="bold")
    fig.tight_layout(rect=(0, 0, 1, 0.93))
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=130, bbox_inches="tight")
    return buf.getvalue()


async def build_stats(user_id, period, custom=None):
    tz, start, end, pstart, pend, label = await compute_period(user_id, period, custom)
    cur = await get_currency(user_id)

    rows = await fetchall(
        "SELECT kind, amount, category, created_at FROM transactions "
        "WHERE user_id = ? AND kind IN ('income', 'expense') "
        "AND created_at >= ? AND created_at < ?",
        (user_id, utc_str(start), utc_str(end)),
    )

    span_days = (end - start).days
    by_day = span_days <= 62
    buckets = {}
    labels = []
    if by_day:
        d = start
        while d < end:
            buckets[d.date()] = 0.0
            if span_days <= 7:
                labels.append(f"{WEEKDAYS[d.weekday()]}\n{d:%d}")
            else:
                labels.append(f"{d:%d}")
            d += timedelta(days=1)
    else:
        m = month_start(start)
        while m < end:
            buckets[(m.year, m.month)] = 0.0
            labels.append(f"{MONTHS_SHORT[m.month - 1]}\n'{m.year % 100:02d}")
            m = shift_month(m, 1)

    income = expense = 0.0
    categories = {}
    for kind, amount, category, created_at in rows:
        local = local_dt(created_at, tz)
        if kind == "income":
            income += amount
            continue
        expense += amount
        categories[category] = categories.get(category, 0) + amount
        key = local.date() if by_day else (local.year, local.month)
        if key in buckets:
            buckets[key] += amount

    prev_expense = await sum_kind(user_id, "expense", pstart, pend)
    prev_income = await sum_kind(user_id, "income", pstart, pend)
    prev_rows = await fetchall(
        "SELECT category, ROUND(SUM(amount), 2) FROM transactions "
        "WHERE user_id = ? AND kind = 'expense' "
        "AND created_at >= ? AND created_at < ? GROUP BY category",
        (user_id, utc_str(pstart), utc_str(pend)),
    )
    prev_categories = dict(prev_rows)

    lines = [
        f"📊 {label}\n",
        f"📈 Доходы: {money(income, cur)}{change_text(income, prev_income)}",
        f"💸 Расходы: {money(expense, cur)}{change_text(expense, prev_expense)}",
        f"💰 Итог: {money(income - expense, cur)}\n",
        "🏆 ТОП-5 категорий расходов",
    ]
    top = sorted(categories.items(), key=lambda kv: kv[1], reverse=True)[:5]
    if top:
        for i, (category, amount) in enumerate(top, 1):
            share = amount / expense * 100 if expense else 0
            prev = prev_categories.get(category, 0)
            lines.append(
                f"{i}. {category}: {money(amount, cur)} ({share:.0f}%), "
                f"раньше {money(prev, cur)}"
            )
    else:
        lines.append("Расходов за период нет.")

    caption = "\n".join(lines)[:1024]
    png = await asyncio.to_thread(
        build_chart, label, categories, labels, list(buckets.values()), cur, by_day
    )
    return caption, png


async def send_stats(target, user_id, period, custom=None):
    caption, png = await build_stats(user_id, period, custom)
    await target.answer_photo(
        BufferedInputFile(png, filename="statistics.png"),
        caption=caption,
        reply_markup=stat_kb(),
    )


# =====================================
# ДАННЫЕ ДЛЯ ОТЧЁТОВ, ТЕПЛОВАЯ КАРТА, PDF
# =====================================

WEEKDAYS_ON = [
    "понедельникам", "вторникам", "средам", "четвергам",
    "пятницам", "субботам", "воскресеньям",
]
WEEKDAYS_CAP = ["Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс"]
EMOJI_RE = re.compile("[\U00010000-\U0010FFFF☀-➿️‍]")

# Цвета отчётов: один оттенок для величин, серые для текста и сетки
C_INK = "#191919"
C_HINT = "#666666"
C_GRID = "#e3e3e3"
C_BLUE = "#257de0"
C_RED = "#ec4647"


def plain(text):
    """Убирает эмодзи: шрифт matplotlib их не умеет рисовать."""
    return " ".join(EMOJI_RE.sub("", text or "").split())


def fmt_int(value):
    return f"{value:,.0f}".replace(",", " ")


async def collect_data(user_id, period, custom=None):
    """Собирает всё, что нужно для PDF и мини-приложения, за период."""
    tz, start, end, pstart, pend, label = await compute_period(user_id, period, custom)
    cur = await get_currency(user_id)

    rows = await fetchall(
        "SELECT id, kind, amount, category, note, created_at FROM transactions "
        "WHERE user_id = ? AND created_at >= ? AND created_at < ? "
        "ORDER BY created_at DESC, id DESC",
        (user_id, utc_str(start), utc_str(end)),
    )

    span_days = (end - start).days
    by_day = span_days <= 62
    buckets, labels, titles = {}, [], []
    if by_day:
        d = start
        while d < end:
            buckets[d.date()] = 0.0
            labels.append(
                f"{d:%d}" if span_days > 7 else f"{WEEKDAYS[d.weekday()]} {d:%d}"
            )
            titles.append(f"{d:%d.%m.%Y}")
            d += timedelta(days=1)
    else:
        m = month_start(start)
        while m < end:
            buckets[(m.year, m.month)] = 0.0
            labels.append(f"{MONTHS_SHORT[m.month - 1]} '{m.year % 100:02d}")
            titles.append(f"{MONTHS[m.month - 1]} {m.year}")
            m = shift_month(m, 1)

    income = expense = 0.0
    categories = {}
    heat = [[0.0] * 24 for _ in range(7)]
    tx = []
    for tx_id, kind, amount, category, note, created_at in rows:
        local = local_dt(created_at, tz)
        tx.append({
            "id": tx_id,
            "kind": kind,
            "amount": amount,
            "category": category,
            "note": note or "",
            "date": local.strftime("%d.%m.%Y %H:%M"),
        })
        if kind == "income":
            income += amount
        elif kind == "expense":
            expense += amount
            categories[category] = categories.get(category, 0) + amount
            heat[local.weekday()][local.hour] += amount
            key = local.date() if by_day else (local.year, local.month)
            if key in buckets:
                buckets[key] += amount

    prev_income = await sum_kind(user_id, "income", pstart, pend)
    prev_expense = await sum_kind(user_id, "expense", pstart, pend)
    prev_cats = dict(await fetchall(
        "SELECT category, ROUND(SUM(amount), 2) FROM transactions "
        "WHERE user_id = ? AND kind = 'expense' "
        "AND created_at >= ? AND created_at < ? GROUP BY category",
        (user_id, utc_str(pstart), utc_str(pend)),
    ))

    # Бюджеты всегда считаются за текущий месяц
    mstart = month_start(datetime.now(tz))
    mend = shift_month(mstart, 1)
    budgets = []
    for category, limit in await fetchall(
        "SELECT category, amount FROM budgets WHERE user_id = ? ORDER BY category",
        (user_id,),
    ):
        spent = await sum_kind(user_id, "expense", mstart, mend, category)
        budgets.append({
            "category": category, "limit": round(limit, 2), "spent": round(spent, 2),
            "status": budget_status(spent, limit),
        })

    goals = [
        {"title": t, "target": round(g, 2), "saved": round(sv, 2)}
        for t, g, sv in await fetchall(
            "SELECT title, target, saved FROM savings WHERE user_id = ? ORDER BY id",
            (user_id,),
        )
    ]
    _, _, saved_total, free = await get_balance(user_id)

    return {
        "label": label,
        "currency": cur,
        "income": round(income, 2),
        "expense": round(expense, 2),
        "prev_income": round(prev_income, 2),
        "prev_expense": round(prev_expense, 2),
        "free": round(free, 2),
        "saved_total": round(saved_total, 2),
        "categories": [
            {"name": c, "amount": round(a, 2), "prev": round(prev_cats.get(c, 0), 2)}
            for c, a in sorted(categories.items(), key=lambda kv: kv[1], reverse=True)
        ],
        "series": {
            "labels": labels,
            "titles": titles,
            "values": [round(v, 2) for v in buckets.values()],
            "by_day": by_day,
        },
        "heat": [[round(v, 2) for v in row] for row in heat],
        "budgets": budgets,
        "goals": goals,
        "tx": tx,
    }


def heat_insight(heat, cur):
    total = sum(sum(row) for row in heat)
    if total <= 0:
        return "Расходов за период нет."
    by_wd = [sum(row) for row in heat]
    wd = max(range(7), key=by_wd.__getitem__)
    by_h = [sum(heat[d][h] for d in range(7)) for h in range(24)]
    hr = max(range(24), key=by_h.__getitem__)
    d, h = max(
        ((d, h) for d in range(7) for h in range(24)),
        key=lambda dh: heat[dh[0]][dh[1]],
    )
    return (
        f"Больше всего ты тратишь по {WEEKDAYS_ON[wd]} ({money(by_wd[wd], cur)}) "
        f"и в {hr}:00–{hr + 1}:00 ({money(by_h[hr], cur)}). "
        f"Самая «горячая» точка: {WEEKDAYS_CAP[d].lower()}, {h}:00 "
        f"({money(heat[d][h], cur)})."
    )


def draw_heat(ax, fig, heat, cax=None):
    top = max(1.0, max(max(row) for row in heat))
    im = ax.imshow(heat, aspect="auto", cmap="Blues", vmin=0, vmax=top)
    ax.set_xticks(range(0, 24, 1))
    ax.set_xticklabels([str(h) for h in range(24)], fontsize=8, color=C_HINT)
    ax.set_yticks(range(7))
    ax.set_yticklabels(WEEKDAYS_CAP, fontsize=9, color=C_HINT)
    ax.tick_params(length=0)
    for side in ax.spines.values():
        side.set_visible(False)
    ax.set_xlabel("Час суток", fontsize=9, color=C_HINT)
    cb = fig.colorbar(im, ax=ax if cax is None else None, cax=cax, pad=0.02)
    cb.outline.set_visible(False)
    cb.ax.tick_params(labelsize=8, length=0, colors=C_HINT)
    return im


def build_heatmap(heat, title, cur):
    fig = Figure(figsize=(11, 4.6))
    fig.patch.set_facecolor("#ffffff")
    ax = fig.add_subplot(111)
    draw_heat(ax, fig, heat)
    fig.suptitle(f"Когда ты тратишь · {title}", fontsize=14, fontweight="bold", color=C_INK)
    fig.text(0.99, 0.01, f"Сумма расходов, {cur}", ha="right", fontsize=8, color=C_HINT)
    fig.tight_layout(rect=(0, 0.02, 1, 0.94))
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=130, bbox_inches="tight")
    return buf.getvalue()


def _style_bars(ax):
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    ax.spines["left"].set_color(C_GRID)
    ax.spines["bottom"].set_color(C_GRID)
    ax.tick_params(length=0, colors=C_HINT)


def _progress_rows(fig, y, rows, cur, *, budget=False):
    """Рисует строки с полосками прогресса. rows: (название, потрачено, лимит)."""
    from matplotlib.patches import Rectangle

    for name, value, limit in rows:
        if y < 0.06:
            break
        pct = value / limit * 100 if limit else 0
        status = budget_status(value, limit) if budget else ""
        over = status == "превышен"
        fig.text(0.08, y, plain(name)[:26], fontsize=9, color=C_INK, va="center")
        fig.add_artist(Rectangle(
            (0.33, y - 0.007), 0.30, 0.014, transform=fig.transFigure,
            facecolor=C_GRID, edgecolor="none",
        ))
        fig.add_artist(Rectangle(
            (0.33, y - 0.007), 0.30 * min(pct, 100) / 100, 0.014,
            transform=fig.transFigure,
            facecolor=C_RED if over else C_BLUE, edgecolor="none",
        ))
        tail = f"{value:.2f} / {limit:.2f} {cur} · {pct:.0f}%"
        if status:
            tail += " · " + status
        fig.text(0.65, y, tail, fontsize=8.5, color=C_INK, va="center")
        y -= 0.03
    return y


def build_pdf(data):
    """Собирает многостраничный PDF (A4) и возвращает его байты."""
    import textwrap
    from matplotlib.patches import Rectangle

    cur = data["currency"]
    A4 = (8.27, 11.69)
    figs = []

    # ---- Страница 1: итоги, категории, динамика
    fig = Figure(figsize=A4)
    fig.text(0.08, 0.945, "Финансовый отчёт", fontsize=22, fontweight="bold", color=C_INK)
    fig.text(0.08, 0.918, data["label"], fontsize=13, color=C_HINT)

    summary = [
        ("Доходы", data["income"]),
        ("Расходы", data["expense"]),
        ("Итог периода", data["income"] - data["expense"]),
        ("Свободно сейчас", data["free"]),
    ]
    for i, (name, value) in enumerate(summary):
        x = 0.08 + i * 0.225
        fig.text(x, 0.872, name, fontsize=9, color=C_HINT)
        fig.text(x, 0.846, money(value, cur), fontsize=11.5, fontweight="bold", color=C_INK)

    fig.text(
        0.08, 0.815,
        "Расходы " + change_text(data["expense"], data["prev_expense"]).strip(),
        fontsize=9, color=C_HINT,
    )
    fig.text(
        0.08, 0.795,
        "Доходы " + change_text(data["income"], data["prev_income"]).strip(),
        fontsize=9, color=C_HINT,
    )

    ax = fig.add_axes([0.26, 0.46, 0.64, 0.28])
    cats = data["categories"][:8]
    if cats:
        names = [plain(c["name"])[:24] for c in cats][::-1]
        vals = [c["amount"] for c in cats][::-1]
        ax.barh(range(len(vals)), vals, color=C_BLUE, height=0.62)
        ax.set_yticks(range(len(vals)))
        ax.set_yticklabels(names, fontsize=9, color=C_INK)
        total = data["expense"] or 1
        for i, v in enumerate(vals):
            ax.text(v, i, f"  {fmt_int(v)} ({v / total * 100:.0f}%)",
                    va="center", fontsize=8, color=C_INK)
        ax.set_xlim(0, max(vals) * 1.4)
        _style_bars(ax)
        ax.spines["bottom"].set_visible(False)
        ax.tick_params(axis="x", labelbottom=False)
    else:
        ax.axis("off")
        ax.text(0.5, 0.5, "Расходов за период нет", ha="center", va="center",
                transform=ax.transAxes, fontsize=11, color=C_HINT)
    ax.set_title("Расходы по категориям", loc="left", fontsize=12, color=C_INK, pad=10)

    series = data["series"]
    ax2 = fig.add_axes([0.10, 0.09, 0.84, 0.27])
    vals = series["values"]
    ax2.bar(range(len(vals)), vals, color=C_BLUE, width=0.65)
    step = max(1, math.ceil(len(vals) / 16))
    ax2.set_xticks(range(0, len(vals), step))
    ax2.set_xticklabels(series["labels"][::step], fontsize=8)
    ax2.set_ylim(0, max(max(vals, default=0) * 1.15, 1))
    ax2.grid(axis="y", color=C_GRID, linewidth=0.6)
    ax2.set_axisbelow(True)
    _style_bars(ax2)
    ax2.tick_params(axis="y", labelsize=8)
    ax2.set_title(
        f"Расходы по {'дням' if series['by_day'] else 'месяцам'}, {cur}",
        loc="left", fontsize=12, color=C_INK, pad=10,
    )
    figs.append(fig)

    # ---- Страница 2: тепловая карта, бюджеты, цели
    fig = Figure(figsize=A4)
    fig.text(0.08, 0.945, "Когда ты тратишь", fontsize=18, fontweight="bold", color=C_INK)
    fig.text(0.08, 0.918, f"Расходы по дням недели и часам · {data['label']}",
             fontsize=10, color=C_HINT)
    ax = fig.add_axes([0.14, 0.68, 0.70, 0.21])
    cax = fig.add_axes([0.86, 0.68, 0.018, 0.21])
    draw_heat(ax, fig, data["heat"], cax=cax)
    insight = textwrap.fill(heat_insight(data["heat"], cur), 95)
    fig.text(0.08, 0.64, insight, fontsize=9, color=C_INK, va="top")

    y = 0.55
    fig.text(0.08, y, "Бюджеты на текущий месяц", fontsize=13, fontweight="bold", color=C_INK)
    y -= 0.035
    if data["budgets"]:
        y = _progress_rows(
            fig, y,
            [(b["category"], b["spent"], b["limit"]) for b in data["budgets"][:9]],
            cur, budget=True,
        )
    else:
        fig.text(0.08, y, "Бюджеты не заданы", fontsize=9, color=C_HINT)
        y -= 0.03

    y -= 0.03
    if y > 0.12:
        fig.text(0.08, y, "Цели накоплений", fontsize=13, fontweight="bold", color=C_INK)
        y -= 0.035
        if data["goals"]:
            _progress_rows(
                fig, y, [(g["title"], g["saved"], g["target"]) for g in data["goals"][:6]], cur
            )
        else:
            fig.text(0.08, y, "Целей пока нет", fontsize=9, color=C_HINT)
    figs.append(fig)

    # ---- Страницы 3+: список операций
    tx = data["tx"][:1200]
    per_page = 40
    for page_start in range(0, len(tx), per_page):
        fig = Figure(figsize=A4)
        fig.text(0.08, 0.945, "Операции", fontsize=18, fontweight="bold", color=C_INK)
        fig.text(0.08, 0.918, data["label"], fontsize=10, color=C_HINT)
        heads = [(0.08, "Дата", "left"), (0.25, "Тип", "left"),
                 (0.35, "Категория", "left"), (0.57, "Заметка", "left"),
                 (0.93, f"Сумма, {cur}", "right")]
        for x, text, ha in heads:
            fig.text(x, 0.89, text, fontsize=8.5, fontweight="bold", color=C_HINT, ha=ha)
        y = 0.865
        for i, t in enumerate(tx[page_start:page_start + per_page]):
            if i % 2 == 0:
                fig.add_artist(Rectangle(
                    (0.07, y - 0.0085), 0.87, 0.0205, transform=fig.transFigure,
                    facecolor="#f4f4f4", edgecolor="none",
                ))
            sign = {"income": "+", "expense": "−"}.get(t["kind"], "→")
            fig.text(0.08, y, t["date"], fontsize=8, color=C_INK, va="center")
            fig.text(0.25, y, KIND_NAMES[t["kind"]], fontsize=8, color=C_INK, va="center")
            fig.text(0.35, y, plain(t["category"])[:24], fontsize=8, color=C_INK, va="center")
            fig.text(0.57, y, plain(t["note"])[:32], fontsize=8, color=C_HINT, va="center")
            fig.text(0.93, y, f"{sign}{abs(t['amount']):,.2f}".replace(",", " "),
                     fontsize=8, color=C_INK, va="center", ha="right")
            y -= 0.0205
        figs.append(fig)
    if len(data["tx"]) > len(tx):
        figs[-1].text(0.08, 0.04, f"Показаны первые {len(tx)} операций.",
                      fontsize=8, color=C_HINT)

    buf = io.BytesIO()
    with PdfPages(buf) as pdf:
        pdf.infodict()["Title"] = "My Finance Bot report"
        for n, f in enumerate(figs, 1):
            f.text(0.5, 0.02, f"My Finance Bot · {datetime.now(UTC):%d.%m.%Y} · стр. {n}/{len(figs)}",
                   ha="center", fontsize=8, color=C_HINT)
            pdf.savefig(f)
    return buf.getvalue()


class Rep(CallbackData, prefix="rp"):
    period: str


def report_kb():
    return ikb([
        [
            btn("Этот месяц", Rep(period="month")),
            btn("Прошлый месяц", Rep(period="prevmonth")),
        ],
        [btn("Год", Rep(period="year")), btn("12 месяцев", Rep(period="12m"))],
    ])


async def send_report(target, user_id, period):
    data = await collect_data(user_id, period)
    pdf = await asyncio.to_thread(build_pdf, data)
    name = f"report_{period}_{datetime.now(UTC):%Y%m%d}.pdf"
    await target.answer_document(
        BufferedInputFile(pdf, filename=name), caption=f"📄 Отчёт: {data['label']}"
    )


async def send_heatmap(target, user_id):
    data = await collect_data(user_id, "90d")
    png = await asyncio.to_thread(
        build_heatmap, data["heat"], data["label"], data["currency"]
    )
    caption = "🔥 Когда ты тратишь\n" + heat_insight(data["heat"], data["currency"])
    await target.answer_photo(
        BufferedInputFile(png, filename="heatmap.png"),
        caption=caption[:1024],
        reply_markup=stat_kb(),
    )


@router.message(Command("report"))
async def cmd_report(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("📄 За какой период сделать PDF-отчёт?", reply_markup=report_kb())


@router.message(Command("heatmap"))
async def cmd_heatmap(message: Message, state: FSMContext):
    await state.clear()
    await send_heatmap(message, message.from_user.id)


@router.callback_query(Rep.filter())
async def report_callback(cb: CallbackQuery, callback_data: Rep):
    await cb.answer("Готовлю отчёт…")
    await send_report(cb.message, cb.from_user.id, callback_data.period)


# =====================================
# МИНИ-ПРИЛОЖЕНИЕ (Telegram Web App)
# =====================================



WEBAPP_PERIODS = {"week", "month", "prevmonth", "year", "12m", "90d"}

APP_SETUP_TEXT = (
    "📱 Мини-приложение пока не настроено.\n\n"
    "Telegram открывает такие приложения только по публичному HTTPS-адресу. "
    "Самый простой способ: запусти бота, а в соседнем окне терминала туннель\n"
    "cloudflared tunnel --url http://localhost:8080\n\n"
    "Он выдаст адрес вида https://что-то.trycloudflare.com. Впиши его в файл .env "
    "строкой WEBAPP_URL=... и перезапусти бота. Подробности в README."
)


def verify_init_data(init_data, token, max_age=86400):
    """Проверяет подпись Telegram и возвращает id пользователя (или None)."""
    if not init_data:
        return None
    try:
        if len(init_data) > 16384:
            return None
        pairs = parse_qsl(init_data, keep_blank_values=True, strict_parsing=True, max_num_fields=50)
        parsed = dict(pairs)
        if len(pairs) != len(parsed):
            return None
        received = parsed.pop("hash", None)
        if not received:
            return None
        check = "\n".join(f"{k}={v}" for k, v in sorted(parsed.items()))
        secret = hmac.new(b"WebAppData", token.encode(), hashlib.sha256).digest()
        expected = hmac.new(secret, check.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(expected, received):
            return None
        age = time.time() - int(parsed.get("auth_date", "0"))
        if not -60 <= age <= max_age:
            return None
        user_id = json.loads(parsed["user"])["id"]
        return user_id if type(user_id) is int and user_id > 0 else None
    except (ValueError, KeyError, TypeError, OverflowError):
        return None


async def web_index(request):
    return web.Response(
        text=WEBAPP_HTML,
        content_type="text/html",
        charset="utf-8",
        headers={"Cache-Control": "no-store", "X-Content-Type-Options": "nosniff"},
    )


async def web_data(request):
    user_id = verify_init_data(request.headers.get("X-Init-Data", ""), TOKEN)
    if user_id is None:
        return web.json_response({"error": "auth"}, status=401)

    row = await fetchone(
        "SELECT currency, timezone FROM user_settings WHERE user_id = ?", (user_id,)
    )
    if not row or not row[0] or not row[1]:
        return web.json_response({"error": "setup"}, status=403)

    period = request.query.get("period", "month")
    if period not in WEBAPP_PERIODS:
        period = "month"
    data = await collect_data(user_id, period)
    data["recent"] = data.pop("tx")[:40]
    data["period"] = period
    return web.json_response(data, headers={"Cache-Control": "no-store"})


async def start_webapp():
    app = web.Application()
    app.router.add_get("/", web_index)
    app.router.add_get("/api/data", web_data)
    runner = web.AppRunner(app)
    await runner.setup()
    await web.TCPSite(runner, WEBAPP_HOST, WEBAPP_PORT).start()
    log.info("Мини-приложение: сервер на %s:%s, адрес для Telegram: %s",
             WEBAPP_HOST, WEBAPP_PORT, WEBAPP_URL)
    return runner


@router.message(Command("app"))
async def cmd_app(message: Message, state: FSMContext):
    await state.clear()
    if not WEBAPP_URL:
        await message.answer(APP_SETUP_TEXT)
        return
    await message.answer(
        "📱 Мини-приложение: дашборд, графики и тепловая карта.",
        reply_markup=ikb([[
            InlineKeyboardButton(text="📱 Открыть", web_app=WebAppInfo(url=WEBAPP_URL))
        ]]),
    )


@router.callback_query(Stat.filter())
async def stats_callback(cb: CallbackQuery, callback_data: Stat, state: FSMContext):
    await cb.answer()
    if callback_data.period == "heat":
        await send_heatmap(cb.message, cb.from_user.id)
        return
    if callback_data.period == "pdf":
        await cb.message.answer(
            "📄 За какой период сделать PDF-отчёт?", reply_markup=report_kb()
        )
        return
    if callback_data.period == "custom":
        await state.set_state(S.date_range)
        await cb.message.answer(
            "Введи период в формате ДД.ММ.ГГГГ - ДД.ММ.ГГГГ\n"
            "Например: 01.10.2026 - 31.10.2026"
        )
        return
    await send_stats(cb.message, cb.from_user.id, callback_data.period)


@router.message(StateFilter(S.date_range), F.text)
async def get_date_range(message: Message, state: FSMContext):
    m = re.search(
        r"(\d{2}\.\d{2}\.\d{4})\s*[-–—]\s*(\d{2}\.\d{2}\.\d{4})", message.text
    )
    if not m:
        await message.answer("Не понял формат. Пример: 01.10.2026 - 31.10.2026")
        return
    tz = await get_tz(message.from_user.id)
    try:
        start = datetime.strptime(m[1], "%d.%m.%Y").replace(tzinfo=tz)
        end = datetime.strptime(m[2], "%d.%m.%Y").replace(tzinfo=tz) + timedelta(days=1)
    except ValueError:
        await message.answer("Такой даты не существует. Проверь и введи снова.")
        return
    if end <= start:
        await message.answer("Конец периода должен быть не раньше начала.")
        return
    if (end - start).days > 5 * 366:
        await message.answer("Период слишком большой (максимум 5 лет).")
        return
    await state.clear()
    await send_stats(message, message.from_user.id, "custom", (start, end))


# =====================================
# БЮДЖЕТЫ
# =====================================

async def render_budgets(user_id):
    cur = await get_currency(user_id)
    tz = await get_tz(user_id)
    start = month_start(datetime.now(tz))
    end = shift_month(start, 1)

    rows = await fetchall(
        "SELECT id, category, amount FROM budgets WHERE user_id = ? ORDER BY category",
        (user_id,),
    )
    lines = [f"🎯 Бюджеты на {MONTHS[start.month - 1].lower()}:\n"]
    keyboard = []
    if not rows:
        lines.append("Бюджетов пока нет.")
    for bid, category, limit in rows:
        spent = await sum_kind(user_id, "expense", start, end, category)
        pct = spent / limit * 100 if limit else 0
        remaining = round(limit - spent, 2)
        status = budget_status(spent, limit)
        tail = (
            f"Осталось: {money(remaining, cur)}"
            if remaining >= 0 else f"Превышение: {money(-remaining, cur)}"
        )
        lines.append(
            f"📌 {category}\n{progress_bar(pct)} {pct:.0f}%\n"
            f"Потрачено {money(spent, cur)} из {money(limit, cur)}\n{tail}\n"
            + (f"Статус: {status}\n" if status else "")
        )
        keyboard.append([btn(f"🗑 {category[:30]}", Bud(act="del", id=bid))])
    keyboard.append([btn("➕ Добавить / изменить", Bud(act="add"))])
    return "\n".join(lines), ikb(keyboard)


async def begin_budget(msg, state, user_id):
    await state.clear()
    await state.set_state(S.budget_category)
    await ask_category(msg, state, user_id, "expense", "Для какой категории бюджет?")


@router.callback_query(Bud.filter())
async def budget_callback(cb: CallbackQuery, callback_data: Bud, state: FSMContext):
    user_id = cb.from_user.id
    await cb.answer()
    if callback_data.act == "add":
        await begin_budget(cb.message, state, user_id)
    elif callback_data.act == "del":
        await execute(
            "DELETE FROM budgets WHERE id = ? AND user_id = ?",
            (callback_data.id, user_id),
        )
        text, markup = await render_budgets(user_id)
        await safe_edit(cb.message, text, markup)


@router.message(StateFilter(S.budget_amount))
async def save_budget(message: Message, state: FSMContext):
    amount = parse_amount(message.text)
    if amount is None:
        await message.answer("Введи корректную сумму больше нуля.")
        return
    user_id = message.from_user.id
    data = await state.get_data()
    category = data["category"]

    async with write_transaction():
        await execute(
            "DELETE FROM budgets WHERE user_id = ? AND ulower(category) = ?",
            (user_id, category.lower()),
        )
        await execute(
            "INSERT INTO budgets (user_id, category, amount) VALUES (?, ?, ?)",
            (user_id, category, amount),
        )
    await state.clear()
    cur = await get_currency(user_id)
    await message.answer(
        f"✅ Бюджет «{category}» установлен: {money(amount, cur)} в месяц",
        reply_markup=MAIN_KB,
    )


# =====================================
# НАКОПЛЕНИЯ
# =====================================

async def render_savings(user_id):
    cur = await get_currency(user_id)
    rows = await fetchall(
        "SELECT id, title, target, saved FROM savings WHERE user_id = ? ORDER BY id",
        (user_id,),
    )
    lines = ["🏦 Твои цели накоплений:\n"]
    keyboard = []
    if not rows:
        lines.append("Целей пока нет.")
    for goal_id, title, target, saved in rows:
        pct = saved / target * 100 if target else 0
        lines.append(
            f"🎯 {title}\n{progress_bar(pct)} {pct:.1f}%\n"
            f"{money(saved, cur)} из {money(target, cur)}\n"
        )
        keyboard.append([
            btn(f"➕ {title[:18]}", Sav(act="add", id=goal_id)),
            btn("➖", Sav(act="take", id=goal_id)),
            btn("🗑", Sav(act="del", id=goal_id)),
        ])
    keyboard.append([btn("🆕 Новая цель", Sav(act="new"))])
    lines.append("Пополнение уменьшает свободный баланс, снятие возвращает деньги в баланс.")
    return "\n".join(lines), ikb(keyboard)


async def begin_new_saving(msg, state):
    await state.clear()
    await state.set_state(S.saving_title)
    await msg.answer("Введи название цели накопления:")


@router.callback_query(Sav.filter())
async def saving_callback(cb: CallbackQuery, callback_data: Sav, state: FSMContext):
    user_id = cb.from_user.id
    act = callback_data.act

    if act == "new":
        await cb.answer()
        await begin_new_saving(cb.message, state)
        return
    if act == "back":
        await state.clear()
        text, markup = await render_savings(user_id)
        await safe_edit(cb.message, text, markup)
        await cb.answer()
        return

    goal = await fetchone(
        "SELECT title, target, saved FROM savings WHERE id = ? AND user_id = ?",
        (callback_data.id, user_id),
    )
    if goal is None:
        await cb.answer("Цель не найдена", show_alert=True)
        return
    title, _, saved = goal
    cur = await get_currency(user_id)

    if act in ("add", "take"):
        await state.clear()
        await state.set_state(S.saving_amount)
        await state.update_data(goal_id=callback_data.id, mode=act)
        question = (
            f"Сколько добавить к цели «{title}»?"
            if act == "add"
            else f"Сколько снять с цели «{title}»? (накоплено {money(saved, cur)})"
        )
        await cb.message.answer(question)
        await cb.answer()

    elif act == "del":
        await safe_edit(
            cb.message,
            f"Удалить цель «{title}»?\n"
            f"Накопленные {money(saved, cur)} вернутся в свободный баланс.",
            ikb([[
                btn("🗑 Да", Sav(act="del_yes", id=callback_data.id)),
                btn("Нет", Sav(act="back")),
            ]]),
        )
        await cb.answer()

    elif act == "del_yes":
        async with write_transaction():
            await execute(
                "DELETE FROM transactions WHERE goal_id = ? AND user_id = ? AND kind = 'saving'",
                (callback_data.id, user_id),
            )
            await execute(
                "DELETE FROM savings WHERE id = ? AND user_id = ?",
                (callback_data.id, user_id),
            )
        text, markup = await render_savings(user_id)
        await safe_edit(cb.message, text, markup)
        await cb.answer("Цель удалена")




@router.message(StateFilter(S.saving_title))
async def get_saving_title(message: Message, state: FSMContext):
    title = " ".join((message.text or "").split())
    if not title or len(title) > 60:
        await message.answer("Название должно содержать от 1 до 60 символов.")
        return
    await state.update_data(saving_title=title)
    await state.set_state(S.saving_target)
    await message.answer("Введи сумму, которую хочешь накопить:")


@router.message(StateFilter(S.saving_target))
async def save_saving_goal(message: Message, state: FSMContext):
    target = parse_amount(message.text)
    if target is None:
        await message.answer("Введи корректную сумму больше нуля.")
        return
    data = await state.get_data()
    user_id = message.from_user.id
    await execute(
        "INSERT INTO savings (user_id, title, target, saved) VALUES (?, ?, ?, 0)",
        (user_id, data["saving_title"], target),
    )
    await state.clear()
    cur = await get_currency(user_id)
    await message.answer(
        f"✅ Цель «{data['saving_title']}» создана!\n"
        f"Нужно накопить: {money(target, cur)}",
        reply_markup=MAIN_KB,
    )


@router.message(StateFilter(S.saving_amount))
async def change_saving(message: Message, state: FSMContext):
    amount = parse_amount(message.text)
    if amount is None:
        await message.answer("Введи корректную сумму больше нуля.")
        return
    user_id = message.from_user.id
    data = await state.get_data()
    goal_id, mode = data["goal_id"], data["mode"]

    error = None
    async with write_transaction():
        goal = await fetchone(
            "SELECT title, target, saved FROM savings WHERE id = ? AND user_id = ?",
            (goal_id, user_id),
        )
        cur = await get_currency(user_id)
        if goal is None:
            error = "missing"
        else:
            title, target, saved = goal
            delta = amount if mode == "add" else -amount
            new_value = decimal_amount(Decimal(str(saved)) + Decimal(str(delta)))
            if mode == "take" and (new_value is None or new_value < 0):
                error = f"На цели только {money(saved, cur)}. Введи сумму не больше."
            elif new_value is None:
                error = "Слишком большая сумма накоплений."
            else:
                new_saved = float(new_value)
                await execute(
                    "UPDATE savings SET saved = ? WHERE id = ? AND user_id = ?",
                    (new_saved, goal_id, user_id),
                )
                await add_tx(user_id, "saving", delta, f"🏦 {title}", "", goal_id)
    if error == "missing":
        await state.clear()
        await message.answer("Цель не найдена.", reply_markup=MAIN_KB)
        return
    if error:
        await message.answer(error)
        return
    await state.clear()


    _, _, _, free = await get_balance(user_id)
    text = (
        f"✅ {'Добавлено' if mode == 'add' else 'Снято'} {money(amount, cur)}\n\n"
        f"🎯 {title}: {money(new_saved, cur)} из {money(target, cur)}\n"
        f"💰 Свободно: {money(free, cur)}"
    )
    if free < 0:
        text += "\n\n⚠️ Свободный баланс ушёл в минус: возможно, не все доходы внесены."
    if mode == "add" and saved < target <= new_saved:
        text += "\n\n🎉 Цель достигнута! Поздравляю!"
    await message.answer(text, reply_markup=MAIN_KB)


# =====================================
# РЕГУЛЯРНЫЕ ОПЕРАЦИИ
# =====================================

async def render_recurring(user_id):
    cur = await get_currency(user_id)
    rows = await fetchall(
        "SELECT id, kind, amount, category, day FROM recurring "
        "WHERE user_id = ? ORDER BY day, id",
        (user_id,),
    )
    lines = ["🔁 Регулярные операции:\n"]
    keyboard = []
    if not rows:
        lines.append("Пока нет. Добавь зарплату, аренду, подписки: они будут вноситься сами.")
    for rec_id, kind, amount, category, day in rows:
        sign = "+" if kind == "income" else "−"
        lines.append(f"{KIND_ICONS[kind]} {sign}{money(amount, cur)} · {category} · {day}-го числа")
        keyboard.append([btn(f"🗑 {category[:20]} ({day}-го)", Rec(act="del", id=rec_id))])
    keyboard.append([
        btn("➕ Доход", Rec(act="new_income")),
        btn("➕ Расход", Rec(act="new_expense")),
    ])
    return "\n".join(lines), ikb(keyboard)


@router.callback_query(Rec.filter())
async def recurring_callback(cb: CallbackQuery, callback_data: Rec, state: FSMContext):
    user_id = cb.from_user.id
    act = callback_data.act
    await cb.answer()

    if act in ("new_income", "new_expense"):
        await state.clear()
        await state.update_data(kind=act.split("_")[1])
        await state.set_state(S.rec_amount)
        await cb.message.answer("Введи сумму регулярной операции:")
    elif act == "del":
        await execute(
            "DELETE FROM recurring WHERE id = ? AND user_id = ?",
            (callback_data.id, user_id),
        )
        text, markup = await render_recurring(user_id)
        await safe_edit(cb.message, text, markup)


@router.message(StateFilter(S.rec_amount))
async def rec_get_amount(message: Message, state: FSMContext):
    amount = parse_amount(message.text)
    if amount is None:
        await message.answer("Введи корректную сумму больше нуля.")
        return
    data = await state.get_data()
    await state.update_data(amount=amount)
    await state.set_state(S.rec_category)
    await ask_category(message, state, message.from_user.id, data["kind"], "Выбери категорию:")


@router.message(StateFilter(S.rec_day))
async def rec_get_day(message: Message, state: FSMContext):
    text = (message.text or "").strip()
    if not text.isdigit() or not 1 <= int(text) <= 31:
        await message.answer("Введи число от 1 до 31.")
        return
    day = int(text)
    user_id = message.from_user.id
    data = await state.get_data()
    tz = await get_tz(user_id)
    now = datetime.now(tz)
    # Если день этого месяца уже прошёл, первый запуск будет в следующем месяце
    last_run = now.strftime("%Y-%m") if now.day > day else None

    await execute(
        "INSERT INTO recurring (user_id, kind, amount, category, day, last_run) "
        "VALUES (?, ?, ?, ?, ?, ?)",
        (user_id, data["kind"], data["amount"], data["category"], day, last_run),
    )
    await state.clear()
    text, markup = await render_recurring(user_id)
    await message.answer("✅ Добавлено!", reply_markup=MAIN_KB)
    await message.answer(text, reply_markup=markup)


async def apply_recurring(rec_id):
    """Повторная проверка в транзакции защищает от дублирования после сбоя."""
    async with write_transaction():
        row = await fetchone(
            "SELECT r.user_id, r.kind, r.amount, r.category, r.day, r.last_run, s.timezone, s.currency "
            "FROM recurring r JOIN user_settings s ON s.user_id = r.user_id WHERE r.id = ?",
            (rec_id,),
        )
        if row is None:
            return None
        user_id, kind, amount, category, day, last_run, tz_name, cur = row
        now = datetime.now(parse_tz(tz_name))
        ym = now.strftime("%Y-%m")
        if last_run and last_run >= ym:
            return None
        if now.day < min(day, calendar.monthrange(now.year, now.month)[1]):
            return None
        await add_tx(user_id, kind, amount, category, "🔁 регулярная")
        await execute("UPDATE recurring SET last_run = ? WHERE id = ? AND user_id = ?", (ym, rec_id, user_id))
        return user_id, kind, amount, category, cur


async def run_recurring(bot: Bot):
    """Вносит регулярные операции, когда наступил их день."""
    rows = await fetchall("SELECT id FROM recurring")
    for (rec_id,) in rows:
        try:
            result = await apply_recurring(rec_id)
            if result is None:
                continue
            user_id, kind, amount, category, cur = result
            sign = "+" if kind == "income" else "−"
            try:
                await bot.send_message(
                    user_id,
                    f"🔁 Внесена регулярная операция: {sign}{money(amount, cur)} · {category}",
                )
            except Exception:
                log.info("Не удалось уведомить пользователя %s", user_id)
        except Exception:
            log.exception("Ошибка регулярной операции %s", rec_id)

# =====================================
# НАПОМИНАНИЯ
# =====================================

async def run_reminders(bot: Bot):
    users = await fetchall(
        "SELECT user_id, timezone, currency, remind_daily, remind_weekly, "
        "last_daily, last_weekly FROM user_settings WHERE timezone IS NOT NULL"
    )
    for user_id, tz_name, cur, daily, weekly, last_daily, last_weekly in users:
        try:
            tz = parse_tz(tz_name)
            now = datetime.now(tz)
            today = now.strftime("%Y-%m-%d")

            if daily and 21 <= now.hour < 23 and last_daily != today:
                await execute(
                    "UPDATE user_settings SET last_daily = ? WHERE user_id = ?",
                    (today, user_id),
                )
                start = day_start(now)
                count = (await fetchone(
                    "SELECT COUNT(*) FROM transactions WHERE user_id = ? "
                    "AND created_at >= ? AND created_at < ?",
                    (user_id, utc_str(start), utc_str(start + timedelta(days=1))),
                ))[0]
                if count == 0:
                    await bot.send_message(
                        user_id,
                        "🔔 Сегодня ты ещё ничего не вносил. "
                        "Запиши траты, например: «кофе 250».",
                    )

            if weekly and now.weekday() == 6 and now.hour >= 19 and last_weekly != today:
                await execute(
                    "UPDATE user_settings SET last_weekly = ? WHERE user_id = ?",
                    (today, user_id),
                )
                _, start, end, _, _, label = await compute_period(user_id, "week")
                income = await sum_kind(user_id, "income", start, end)
                expense = await sum_kind(user_id, "expense", start, end)
                top = await fetchall(
                    "SELECT category, ROUND(SUM(amount), 2) AS s FROM transactions "
                    "WHERE user_id = ? AND kind = 'expense' "
                    "AND created_at >= ? AND created_at < ? "
                    "GROUP BY category ORDER BY s DESC LIMIT 3",
                    (user_id, utc_str(start), utc_str(end)),
                )
                text = (
                    f"📅 Итоги недели ({label})\n\n"
                    f"📈 Доходы: {money(income, cur)}\n"
                    f"📉 Расходы: {money(expense, cur)}\n"
                    f"💰 Итог: {money(income - expense, cur)}"
                )
                if top:
                    text += "\n\nБольше всего потрачено:\n" + "\n".join(
                        f"• {c}: {money(s, cur)}" for c, s in top
                    )
                await bot.send_message(user_id, text)
        except Exception:
            log.info("Напоминание для %s не отправлено", user_id, exc_info=True)


# =====================================
# НАСТРОЙКИ, ЭКСПОРТ, СБРОС
# =====================================

async def render_settings(user_id):
    row = await fetchone(
        "SELECT currency, timezone, remind_daily, remind_weekly "
        "FROM user_settings WHERE user_id = ?",
        (user_id,),
    )
    cur, tz_name, daily, weekly = row
    now = datetime.now(parse_tz(tz_name))
    text = (
        "⚙️ Настройки\n\n"
        f"💱 Основная валюта: {cur}\n"
        f"🕒 Часовой пояс: {tz_name} (сейчас {now:%H:%M})\n"
        f"🔔 Напоминание о внесении трат (21:00): {'вкл' if daily else 'выкл'}\n"
        f"📅 Итоги недели (воскресенье, 19:00): {'вкл' if weekly else 'выкл'}"
    )
    rows = [
        [btn("💱 Валюта", Cfg(act="currency")), btn("🕒 Часовой пояс", Cfg(act="tz"))],
        [
            btn(f"🔔 Напоминание: {'выкл' if daily else 'вкл'}", Cfg(act="toggle", val="daily")),
            btn(f"📅 Итоги: {'выкл' if weekly else 'вкл'}", Cfg(act="toggle", val="weekly")),
        ],
    ]
    export_row = [btn("📄 Экспорт CSV", Cfg(act="export", val="csv"))]
    if openpyxl:
        export_row.append(btn("📗 Экспорт Excel", Cfg(act="export", val="xlsx")))
    rows.append(export_row)
    rows.append([btn("🗑 Сбросить все данные", Cfg(act="reset"))])
    return text, ikb(rows)


async def export_rows(user_id):
    tz = await get_tz(user_id)
    rows = await fetchall(
        "SELECT created_at, kind, amount, category, note FROM transactions "
        "WHERE user_id = ? ORDER BY created_at, id",
        (user_id,),
    )
    return [
        (fmt_dt(created_at, tz), KIND_NAMES[kind], amount, category, note or "")
        for created_at, kind, amount, category, note in rows
    ]




async def change_currency_data(user_id, factor):
    """Пересчёт в рамках общей транзакции со сменой валюты.
    Храним REAL ради совместимости, но округляем каждое значение Decimal.
    """
    def scaled(value):
        value = Decimal(str(value))
        new = decimal_amount(value * Decimal(str(factor)))
        if new is None or (value != 0 and new == 0):
            raise ValueError("После пересчёта некоторые суммы слишком велики или округляются до нуля.")
        return float(new)

    if not Decimal(str(factor)).is_finite() or Decimal(str(factor)) <= 0:
        raise ValueError("Некорректный курс.")
    async with write_transaction():
        # Не угадываем принадлежность старых операций и не списываем деньги.
        # При расхождении требуется ручная сверка истории на копии базы.
        orphan = await fetchone(
            "SELECT t.id FROM transactions t LEFT JOIN savings s "
            "ON s.id=t.goal_id AND s.user_id=t.user_id "
            "WHERE t.user_id=? AND t.kind='saving' AND s.id IS NULL LIMIT 1", (user_id,))
        goals = await fetchall("SELECT id, target, saved FROM savings WHERE user_id=?", (user_id,))
        if orphan:
            raise ValueError("Есть несвязанные операции накопления. Сначала сверка истории на копии базы.")
        async def goal_total(goal_id):
            rows = await fetchall(
                "SELECT amount FROM transactions WHERE goal_id=? AND user_id=? AND kind='saving'",
                (goal_id, user_id))
            return sum((Decimal(str(row[0])).quantize(Decimal('0.01')) for row in rows), Decimal(0))
        for goal_id, _, saved in goals:
            if await goal_total(goal_id) != Decimal(str(saved)).quantize(Decimal('0.01')):
                raise ValueError("Остаток цели расходится с историей. Сначала сверка на копии базы.")
        for table in ("transactions", "budgets", "recurring"):
            for row_id, amount in await fetchall(f"SELECT id, amount FROM {table} WHERE user_id = ?", (user_id,)):
                await execute(f"UPDATE {table} SET amount = ? WHERE id = ? AND user_id = ?",
                              (scaled(amount), row_id, user_id))
        for goal_id, target, _ in goals:
            total = await goal_total(goal_id)
            if total < 0 or total > MAX_AMOUNT:
                raise ValueError("Пересчёт нарушает баланс цели накопления.")
            await execute("UPDATE savings SET target=?, saved=? WHERE id=? AND user_id=?",
                          (scaled(target), float(total), goal_id, user_id))

@router.callback_query(Cfg.filter())
async def settings_callback(cb: CallbackQuery, callback_data: Cfg, state: FSMContext):
    user_id = cb.from_user.id
    act, val = callback_data.act, callback_data.val

    if act == "close":
        await safe_edit(cb.message, "Отменено.")
        await cb.answer()

    elif act == "toggle":
        column = "remind_daily" if val == "daily" else "remind_weekly"
        await execute(
            f"UPDATE user_settings SET {column} = 1 - {column} WHERE user_id = ?",
            (user_id,),
        )
        text, markup = await render_settings(user_id)
        await safe_edit(cb.message, text, markup)
        await cb.answer()

    elif act == "tz":
        await state.clear()
        await state.set_state(S.timezone)
        await cb.message.answer("Выбери часовой пояс:", reply_markup=TZ_KB)
        await cb.answer()

    elif act == "currency":
        rows = [[btn(label, Cfg(act="cur", val=code)) for label, code in
                 ((k, SYMBOL_TO_CODE[v]) for k, v in list(CURRENCIES.items())[i:i + 2])]
                for i in range(0, len(CURRENCIES), 2)]
        rows.append([btn("⬅️ Назад", Cfg(act="back"))])
        await safe_edit(cb.message, "Выбери новую основную валюту:", ikb(rows))
        await cb.answer()

    elif act == "back":
        text, markup = await render_settings(user_id)
        await safe_edit(cb.message, text, markup)
        await cb.answer()

    elif act == "cur":
        await safe_edit(
            cb.message,
            f"Новая валюта: {CODE_TO_SYMBOL.get(val, val)}\n\n"
            "Пересчитать все суммы по текущему курсу ЦБ или только "
            "поменять обозначение валюты?",
            ikb([
                [btn("💱 Пересчитать по курсу", Cfg(act="curconv", val=val))],
                [btn("🏷 Только обозначение", Cfg(act="curlabel", val=val))],
                [btn("Отмена", Cfg(act="back"))],
            ]),
        )
        await cb.answer()

    elif act in ("curconv", "curlabel"):
        symbol = CODE_TO_SYMBOL.get(val)
        if symbol is None:
            await cb.answer("Неизвестная валюта", show_alert=True)
            return
        old_code = SYMBOL_TO_CODE.get(await get_currency(user_id), "RUB")
        factor = None
        if act == "curconv" and old_code != val:
            factor = await convert(1, old_code, val)
            if factor is None:
                await cb.answer("Не удалось получить курс. Попробуй позже.", show_alert=True)
                return
        try:
            async with write_transaction():
                if SYMBOL_TO_CODE.get(await get_currency(user_id), "RUB") != old_code:
                    raise ValueError("Валюта уже изменилась. Открой настройки ещё раз.")
                if factor is not None:
                    await change_currency_data(user_id, factor)
                await execute(
                    "UPDATE user_settings SET currency = ? WHERE user_id = ?", (symbol, user_id)
                )
        except ValueError as exc:
            await cb.answer(str(exc), show_alert=True)
            return
        await state.clear()
        text, markup = await render_settings(user_id)
        await safe_edit(cb.message, "✅ Валюта изменена.\n\n" + text, markup)
        await cb.answer()

    elif act == "export":
        rows = await export_rows(user_id)
        if not rows:
            await cb.answer("Пока нет операций для выгрузки", show_alert=True)
            return
        stamp = datetime.now(UTC).strftime("%Y%m%d")
        if val == "xlsx" and openpyxl:
            data = await asyncio.to_thread(make_xlsx, rows)
            name = f"finance_{stamp}.xlsx"
        else:
            data = make_csv(rows)
            name = f"finance_{stamp}.csv"
        await cb.message.answer_document(
            BufferedInputFile(data, filename=name),
            caption=f"📤 Выгружено операций: {len(rows)}",
        )
        await cb.answer()

    elif act == "reset":
        await safe_edit(
            cb.message,
            "⚠️ Это удалит ВСЕ твои операции, бюджеты, цели и настройки. "
            "Действие необратимо. Точно удалить?",
            ikb([[
                btn("🗑 Да, удалить всё", Cfg(act="reset_yes")),
                btn("Отмена", Cfg(act="back")),
            ]]),
        )
        await cb.answer()

    elif act == "reset_yes":
        async with write_transaction():
            for table in ("transactions", "budgets", "savings", "recurring", "user_settings"):
                await execute(f"DELETE FROM {table} WHERE user_id = ?", (user_id,))
        await state.clear()
        await safe_edit(cb.message, "Данные сброшены.")
        await cb.message.answer(
            "Напиши /start, чтобы начать заново.", reply_markup=ReplyKeyboardRemove()
        )
        await cb.answer()


# =====================================
# БЫСТРЫЙ ВВОД ОДНОЙ СТРОКОЙ (должен идти последним)
# =====================================

@router.message(StateFilter(None), F.text, ~F.text.startswith("/"))
async def quick_input(message: Message):
    user_id = message.from_user.id
    tokens = message.text.split()
    found = scan_amount(tokens)
    if found is None:
        await message.answer(
            "Не понял 🤔 Напиши операцию одной строкой, например:\n"
            "«кофе 250» или «+50000 зарплата», либо используй кнопки. /help",
            reply_markup=MAIN_KB,
        )
        return

    sign, amount, code, used = found
    kind = "income" if sign == "+" else "expense"
    rest = [t for i, t in enumerate(tokens) if i not in used]
    tags = [t for t in rest if t.startswith("#") and len(t) > 1]
    words = [t for t in rest if t not in tags]

    amount, orig_note, error = await to_main(user_id, amount, code)
    if error:
        await message.answer(error)
        return

    category, note_words = await extract_category(user_id, words)

    note = " ".join(x for x in (orig_note, " ".join(note_words), " ".join(tags)) if x)[:200]
    tx_id = await add_tx(user_id, kind, amount, category, note)
    await message.answer(
        await saved_report(user_id, kind, amount, category, note),
        reply_markup=tx_actions_kb(tx_id),
    )


# =====================================
# ЗАПУСК
# =====================================

async def main():
    if not TOKEN:
        raise RuntimeError("Не задан BOT_TOKEN (переменная окружения или файл .env)")
    await init_db()

    bot = Bot(token=TOKEN)
    dp = Dispatcher(events_isolation=SimpleEventIsolation())
    dp.include_router(router)

    await bot.set_my_commands([
        BotCommand(command="start", description="Запуск и настройка"),
        BotCommand(command="help", description="Как пользоваться"),
        BotCommand(command="settings", description="Настройки"),
        BotCommand(command="budget", description="Добавить бюджет"),
        BotCommand(command="new_saving", description="Новая цель накопления"),
        BotCommand(command="report", description="PDF-отчёт"),
        BotCommand(command="heatmap", description="Тепловая карта трат"),
        BotCommand(command="app", description="Мини-приложение"),
        BotCommand(command="export", description="Экспорт операций"),
        BotCommand(command="rates", description="Курсы валют"),
        BotCommand(command="cancel", description="Отменить ввод"),
        BotCommand(command="reset", description="Удалить все данные"),
    ])

    scheduler = AsyncIOScheduler(timezone="UTC")
    scheduler.add_job(
        run_recurring, "interval", minutes=30, args=[bot],
        next_run_time=datetime.now(UTC), max_instances=1, coalesce=True,
    )
    scheduler.add_job(run_reminders, "cron", minute=5, args=[bot], max_instances=1)
    scheduler.add_job(backup_db, "cron", hour=3, minute=0)
    scheduler.start()

    web_runner = None
    if WEBAPP_URL:
        if not WEBAPP_URL.startswith("https://"):
            log.warning("WEBAPP_URL должен начинаться с https://, иначе Telegram не откроет приложение")
        try:
            web_runner = await start_webapp()
            await bot.set_chat_menu_button(
                menu_button=MenuButtonWebApp(
                    text="Финансы", web_app=WebAppInfo(url=WEBAPP_URL)
                )
            )
        except Exception:
            log.exception("Не удалось запустить мини-приложение")
    else:
        log.info("WEBAPP_URL не задан: мини-приложение отключено")

    try:
        log.info("My Finance Bot запущен!")
        await dp.start_polling(bot)
    finally:
        if web_runner:
            await web_runner.cleanup()
        scheduler.shutdown(wait=False)
        await bot.session.close()
        await db.close()


if __name__ == "__main__":
    asyncio.run(main())
