# bot.py
# Telegram-бот записи на услуги с локальным хранением в Excel.
# Стек: Python 3.10+, aiogram 3.x, openpyxl, python-dotenv, apscheduler.

import asyncio
import hashlib
import html
import json
import logging
import os
from datetime import datetime, date, time as dt_time, timedelta

from aiogram import Bot, Dispatcher, Router, F
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    Message,
    CallbackQuery,
    InlineKeyboardMarkup,
    BotCommand,
    BotCommandScopeDefault,
    BotCommandScopeChat,
)
from aiogram.utils.keyboard import InlineKeyboardBuilder
from apscheduler.schedulers.asyncio import AsyncIOScheduler
from apscheduler.triggers.interval import IntervalTrigger
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook

# ----------------------------- НАСТРОЙКИ -----------------------------

load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN")
ADMIN_ID_RAW = os.getenv("ADMIN_ID")

if not BOT_TOKEN or not ADMIN_ID_RAW:
    raise SystemExit("Заполните BOT_TOKEN и ADMIN_ID в файле .env")

try:
    ADMIN_ID = int(ADMIN_ID_RAW)
except ValueError:
    raise SystemExit("ADMIN_ID в .env должен быть числом")

SCHEDULE_FILE = "schedule.xlsx"
BOOKINGS_FILE = "bookings.xlsx"
REPORTS_FILE = "reports.xlsx"
REMINDERS_FILE = "reminders.json"

SCHEDULE_HEADERS = ["Дата", "Время", "Услуга", "Макс. чел.", "Забронировано"]
BOOKINGS_HEADERS = ["Дата", "Время", "Услуга", "Имя", "Телефон", "Telegram ID"]
REPORTS_HEADERS = ["Дата", "Имя", "Телефон", "Telegram ID", "Текст"]

# Окно напоминаний (в секундах)
DAY_REMINDER_HOUR = 9          # за день напоминаем после 9:00
HOUR_REMINDER_MIN = 1800       # за час: 30 минут .. 60 минут до записи
HOUR_REMINDER_MAX = 3600
REMINDER_INTERVAL_MIN = 5      # проверка каждые 5 минут

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger(__name__)

router = Router()

# ----------------------------- FSM -----------------------------

class BookingStates(StatesGroup):
    name = State()
    phone = State()

class ReportStates(StatesGroup):
    name = State()
    phone = State()
    text = State()


class AddScheduleStates(StatesGroup):
    date = State()
    service = State()
    service_name = State()
    max_people = State()
    slots_count = State()
    times = State()


class EditSlotStates(StatesGroup):
    max_people = State()
class AdminReplyStates(StatesGroup):
    text = State()

# ----------------------------- EXCEL HELPERS -----------------------------

def ensure_excel_files() -> None:
    """Создаёт Excel-файлы с заголовками, если их нет."""
    if not os.path.exists(SCHEDULE_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Schedule"
        ws.append(SCHEDULE_HEADERS)
        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 10
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 12
        ws.column_dimensions["E"].width = 16
        wb.save(SCHEDULE_FILE)
        logger.info("Создан файл %s", SCHEDULE_FILE)

    if not os.path.exists(BOOKINGS_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Bookings"
        ws.append(BOOKINGS_HEADERS)
        ws.column_dimensions["A"].width = 14
        ws.column_dimensions["B"].width = 10
        ws.column_dimensions["C"].width = 30
        ws.column_dimensions["D"].width = 25
        ws.column_dimensions["E"].width = 20
        ws.column_dimensions["F"].width = 18
        wb.save(BOOKINGS_FILE)
        logger.info("Создан файл %s", BOOKINGS_FILE)
    if not os.path.exists(REPORTS_FILE):
        wb = Workbook()
        ws = wb.active
        ws.title = "Reports"
        ws.append(REPORTS_HEADERS)
        ws.column_dimensions["A"].width = 16
        ws.column_dimensions["B"].width = 20
        ws.column_dimensions["C"].width = 20
        ws.column_dimensions["D"].width = 15
        ws.column_dimensions["E"].width = 50
        wb.save(REPORTS_FILE)
        logger.info("Создан файл %s", REPORTS_FILE)


def save_workbook(wb, path: str) -> bool:
    """Безопасное сохранение Excel с обработкой PermissionError."""
    try:
        wb.save(path)
        return True
    except PermissionError:
        logger.error("Файл %s открыт в Excel. Сохранение невозможно.", path)
        return False
    except Exception:
        logger.exception("Ошибка сохранения файла %s", path)
        return False


def to_int(value, default: int = 0) -> int:
    if value is None or value == "":
        return default
    try:
        if isinstance(value, str):
            value = value.replace(",", ".").strip()
        return int(float(value))
    except (ValueError, TypeError):
        return default


def normalize_date(value) -> str:
    """Приводит дату из Excel к строке ДД.ММ.ГГГГ."""
    if isinstance(value, datetime):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, date):
        return value.strftime("%d.%m.%Y")
    if isinstance(value, str):
        s = value.strip()
        for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(s, fmt).strftime("%d.%m.%Y")
            except ValueError:
                continue
        return s
    return str(value).strip() if value is not None else ""


def normalize_time(value) -> str:
    """Приводит время из Excel к строке ЧЧ:ММ."""
    if isinstance(value, datetime):
        return value.strftime("%H:%M")
    if isinstance(value, dt_time):
        return value.strftime("%H:%M")
    if isinstance(value, str):
        s = value.strip()
        for fmt in ("%H:%M", "%H:%M:%S"):
            try:
                return datetime.strptime(s, fmt).strftime("%H:%M")
            except ValueError:
                continue
        return s
    return str(value).strip() if value is not None else ""


def parse_date_input(text: str) -> str | None:
    s = (text or "").strip()
    for fmt in ("%d.%m.%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return None


def parse_time_input(text: str) -> str | None:
    s = (text or "").strip()
    for fmt in ("%H:%M", "%H:%M:%S"):
        try:
            return datetime.strptime(s, fmt).strftime("%H:%M")
        except ValueError:
            continue
    return None


def parse_dt(date_str: str, time_str: str) -> datetime | None:
    """Дата + время → datetime. None, если формат не распознан."""
    try:
        return datetime.strptime(f"{date_str} {time_str}", "%d.%m.%Y %H:%M")
    except ValueError:
        return None


def short_hash(*parts) -> str:
    """Короткий стабильный ID для callback_data."""
    raw = "|".join(str(p) for p in parts)
    return hashlib.sha1(raw.encode("utf-8")).hexdigest()[:12]


def iter_schedule(ws):
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not any(row):
            continue
        yield {
            "date": normalize_date(row[0]),
            "time": normalize_time(row[1]),
            "service": str(row[2]).strip() if row[2] is not None else "",
            "max_people": to_int(row[3] if len(row) > 3 else 0),
            "booked": to_int(row[4] if len(row) > 4 else 0),
        }


def iter_bookings(ws):
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not any(row):
            continue
        yield {
            "date": normalize_date(row[0]),
            "time": normalize_time(row[1]),
            "service": str(row[2]).strip() if row[2] is not None else "",
            "name": str(row[3]).strip() if row[3] is not None else "",
            "phone": str(row[4]).strip() if row[4] is not None else "",
            "tg_id": str(row[5]).strip() if len(row) > 5 and row[5] is not None else "",
        }


def get_services_with_availability() -> dict[str, bool]:
    """{услуга: есть_ли_свободные_места}."""
    wb = load_workbook(SCHEDULE_FILE)
    ws = wb.active
    services: dict[str, bool] = {}
    for rec in iter_schedule(ws):
        service = rec["service"]
        if not service:
            continue
        if service not in services:
            services[service] = False
        if rec["booked"] < rec["max_people"]:
            services[service] = True
    return services


def get_service_by_hash(h: str) -> str | None:
    for service in get_services_with_availability().keys():
        if short_hash(service) == h:
            return service
    return None


def get_available_slots(service: str) -> list[dict]:
    wb = load_workbook(SCHEDULE_FILE)
    ws = wb.active
    result = [rec for rec in iter_schedule(ws)
              if rec["service"] == service and rec["booked"] < rec["max_people"]]

    def sort_key(rec):
        try:
            d = datetime.strptime(rec["date"], "%d.%m.%Y")
        except ValueError:
            d = datetime.max
        try:
            t = datetime.strptime(rec["time"], "%H:%M").time()
        except ValueError:
            t = dt_time.max
        return d, t

    result.sort(key=sort_key)
    return result


def get_slot_by_hash(h: str) -> dict | None:
    wb = load_workbook(SCHEDULE_FILE)
    ws = wb.active
    for rec in iter_schedule(ws):
        if short_hash(rec["service"], rec["date"], rec["time"]) == h:
            return rec
    return None


def get_all_schedule_slots() -> list[dict]:
    """Все слоты расписания, отсортированные по дате/времени."""
    wb = load_workbook(SCHEDULE_FILE)
    ws = wb.active
    slots = list(iter_schedule(ws))

    def sort_key(rec):
        try:
            d = datetime.strptime(rec["date"], "%d.%m.%Y")
        except ValueError:
            d = datetime.max
        try:
            t = datetime.strptime(rec["time"], "%H:%M").time()
        except ValueError:
            t = dt_time.max
        return d, t

    slots.sort(key=sort_key)
    return slots


def find_schedule_row(ws, service: str, date_str: str, time_str: str):
    """Возвращает (номер_строки, запись) для слота."""
    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=False), start=2):
        values = [c.value for c in row]
        if not values or not any(values):
            continue
        rec = {
            "date": normalize_date(values[0]),
            "time": normalize_time(values[1]),
            "service": str(values[2]).strip() if values[2] is not None else "",
            "max_people": to_int(values[3] if len(values) > 3 else 0),
            "booked": to_int(values[4] if len(values) > 4 else 0),
        }
        if rec["service"] == service and rec["date"] == date_str and rec["time"] == time_str:
            return row_idx, rec
    return None, None


def check_slot_exists(date_str: str, time_str: str, service: str) -> bool:
    wb = load_workbook(SCHEDULE_FILE)
    ws = wb.active
    row_idx, _ = find_schedule_row(ws, service, date_str, time_str)
    return row_idx is not None


def check_booking_exists(tg_id: int, date_str: str, time_str: str, service: str) -> bool:
    wb = load_workbook(BOOKINGS_FILE)
    ws = wb.active
    for b in iter_bookings(ws):
        if (b["tg_id"] == str(tg_id) and b["date"] == date_str
                and b["time"] == time_str and b["service"] == service):
            return True
    return False


def booking_hash(b: dict) -> str:
    return short_hash(b["date"], b["time"], b["service"], b["tg_id"])


def get_booking_by_hash(h: str) -> dict | None:
    wb = load_workbook(BOOKINGS_FILE)
    ws = wb.active
    for b in iter_bookings(ws):
        if booking_hash(b) == h:
            return b
    return None


def create_booking(service, date_str, time_str, name, phone, tg_id):
    """Сначала bookings.xlsx, затем +1 к счётчику. С откатом при ошибке."""
    try:
        s_wb = load_workbook(SCHEDULE_FILE)
        s_ws = s_wb.active
    except Exception:
        logger.exception("Ошибка открытия %s", SCHEDULE_FILE)
        return False, "Не удалось открыть файл расписания."

    row_idx, rec = find_schedule_row(s_ws, service, date_str, time_str)
    if row_idx is None:
        return False, "Такой слот не найден."
    if rec["booked"] >= rec["max_people"]:
        return False, "На это время уже нет свободных мест."
    if check_booking_exists(tg_id, date_str, time_str, service):
        return False, "Вы уже записаны на это время."

    try:
        b_wb = load_workbook(BOOKINGS_FILE)
        b_ws = b_wb.active
    except Exception:
        logger.exception("Ошибка открытия %s", BOOKINGS_FILE)
        return False, "Не удалось открыть файл записей."

    b_ws.append([date_str, time_str, service, name, phone, str(tg_id)])
    if not save_workbook(b_wb, BOOKINGS_FILE):
        return False, "Файл bookings.xlsx открыт в Excel. Закройте его и попробуйте снова."

    s_ws.cell(row=row_idx, column=5).value = rec["booked"] + 1
    if not save_workbook(s_wb, SCHEDULE_FILE):
        try:
            rollback_wb = load_workbook(BOOKINGS_FILE)
            rollback_ws = rollback_wb.active
            if rollback_ws.max_row > 1:
                rollback_ws.delete_rows(rollback_ws.max_row, 1)
            save_workbook(rollback_wb, BOOKINGS_FILE)
        except Exception:
            logger.exception("Не удалось откатить запись в %s", BOOKINGS_FILE)
        return False, "Файл schedule.xlsx открыт в Excel. Закройте его и попробуйте снова."

    return True, "OK"


def cancel_booking_by_hash(h: str, tg_id: int | None = None):
    """Отменяет запись. Если tg_id задан — только для этого пользователя."""
    try:
        b_wb = load_workbook(BOOKINGS_FILE)
        b_ws = b_wb.active
    except Exception:
        logger.exception("Ошибка открытия %s", BOOKINGS_FILE)
        return False, "Не удалось открыть файл записей.", None

    found_row = None
    found_booking = None

    for row_idx, row in enumerate(b_ws.iter_rows(min_row=2, values_only=False), start=2):
        values = [c.value for c in row]
        if not values or not any(values):
            continue
        b = {
            "date": normalize_date(values[0]),
            "time": normalize_time(values[1]),
            "service": str(values[2]).strip() if values[2] is not None else "",
            "name": str(values[3]).strip() if values[3] is not None else "",
            "phone": str(values[4]).strip() if values[4] is not None else "",
            "tg_id": str(values[5]).strip() if len(values) > 5 and values[5] is not None else "",
        }
        if booking_hash(b) == h and (tg_id is None or b["tg_id"] == str(tg_id)):
            found_row = row_idx
            found_booking = b
            break

    if found_row is None or found_booking is None:
        return False, "Запись не найдена.", None

    try:
        s_wb = load_workbook(SCHEDULE_FILE)
        s_ws = s_wb.active
        s_row, s_rec = find_schedule_row(
            s_ws, found_booking["service"],
            found_booking["date"], found_booking["time"],
        )
    except Exception:
        logger.exception("Ошибка открытия %s", SCHEDULE_FILE)
        return False, "Не удалось открыть файл расписания.", None

    if s_row is not None and s_rec is not None:
        old_booked = to_int(s_ws.cell(row=s_row, column=5).value)
        s_ws.cell(row=s_row, column=5).value = max(0, old_booked - 1)
        if not save_workbook(s_wb, SCHEDULE_FILE):
            return False, "Файл schedule.xlsx открыт в Excel. Закройте его и попробуйте снова.", None

    b_ws.delete_rows(found_row, 1)
    if not save_workbook(b_wb, BOOKINGS_FILE):
        if s_row is not None and s_rec is not None:
            try:
                rollback_wb = load_workbook(SCHEDULE_FILE)
                rollback_ws = rollback_wb.active
                r_row, r_rec = find_schedule_row(
                    rollback_ws, found_booking["service"],
                    found_booking["date"], found_booking["time"],
                )
                if r_row is not None and r_rec is not None:
                    current = to_int(rollback_ws.cell(row=r_row, column=5).value)
                    rollback_ws.cell(row=r_row, column=5).value = current + 1
                    save_workbook(rollback_wb, SCHEDULE_FILE)
            except Exception:
                logger.exception("Не удалось откатить счётчик в %s", SCHEDULE_FILE)
        return False, "Файл bookings.xlsx открыт в Excel. Закройте его и попробуйте снова.", None

    return True, "Запись удалена.", found_booking


def add_schedule_rows(date_str: str, service: str, max_people: int, times: list[str]) -> bool:
    try:
        wb = load_workbook(SCHEDULE_FILE)
        ws = wb.active
        for t in times:
            ws.append([date_str, t, service, max_people, 0])
        return save_workbook(wb, SCHEDULE_FILE)
    except Exception:
        logger.exception("Ошибка добавления расписания")
        return False


def delete_schedule_slot(date_str: str, time_str: str, service: str) -> tuple[bool, str]:
    """Удаляет слот из расписания. Только если на нём нет записей."""
    try:
        wb = load_workbook(SCHEDULE_FILE)
        ws = wb.active
    except Exception:
        logger.exception("Ошибка открытия %s", SCHEDULE_FILE)
        return False, "Не удалось открыть файл расписания."

    row_idx, rec = find_schedule_row(ws, service, date_str, time_str)
    if row_idx is None or rec is None:
        return False, "Слот не найден."
    if rec["booked"] > 0:
        return False, (
            f"На это время уже записано {rec['booked']} клиент(ов). "
            "Сначала отмените их записи в разделе «Записи клиентов»."
        )

    ws.delete_rows(row_idx, 1)
    if not save_workbook(wb, SCHEDULE_FILE):
        return False, "Файл schedule.xlsx открыт в Excel. Закройте его и попробуйте снова."
    return True, "Слот удалён."


def update_slot_max_people(date_str: str, time_str: str, service: str, new_max: int) -> tuple[bool, str]:
    """Меняет лимит клиентов на слоте. Нельзя ниже уже записанных."""
    try:
        wb = load_workbook(SCHEDULE_FILE)
        ws = wb.active
    except Exception:
        logger.exception("Ошибка открытия %s", SCHEDULE_FILE)
        return False, "Не удалось открыть файл расписания."

    row_idx, rec = find_schedule_row(ws, service, date_str, time_str)
    if row_idx is None or rec is None:
        return False, "Слот не найден."
    if new_max < rec["booked"]:
        return False, (
            f"Нельзя установить {new_max}: уже записано {rec['booked']} клиент(ов). "
            "Сначала отмените часть записей."
        )

    ws.cell(row=row_idx, column=4).value = new_max
    if not save_workbook(wb, SCHEDULE_FILE):
        return False, "Файл schedule.xlsx открыт в Excel. Закройте его и попробуйте снова."
    return True, f"Лимит обновлён: {rec['booked']}/{new_max}."

# ----------------------------- REMINDERS -----------------------------

def iter_reports(ws):
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not any(row):
            continue
        yield {
            "date": normalize_date(row[0]),
            "name": str(row[1]).strip() if row[1] is not None else "",
            "phone": str(row[2]).strip() if row[2] is not None else "",
            "tg_id": str(row[3]).strip() if len(row) > 3 and row[3] is not None else "",
            "text": str(row[4]).strip() if len(row) > 4 and row[4] is not None else "",
        }

def save_report(name: str, phone: str, tg_id: int, text: str):
    try:
        wb = load_workbook(REPORTS_FILE)
        ws = wb.active
        date_str = datetime.now().strftime("%d.%m.%Y %H:%M")
        ws.append([date_str, name, phone, str(tg_id), text])
        save_workbook(wb, REPORTS_FILE)
    except Exception:
        logger.exception("Не удалось сохранить репорт в Excel")

def report_hash(rep: dict) -> str:
    return short_hash(rep["date"], rep["tg_id"], rep["text"])

def get_report_by_hash(h: str) -> dict | None:
    wb = load_workbook(REPORTS_FILE)
    ws = wb.active
    for rep in iter_reports(ws):
        if report_hash(rep) == h:
            return rep
    return None

def delete_report_by_hash(h: str) -> bool:
    try:
        wb = load_workbook(REPORTS_FILE)
        ws = wb.active
        for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=False), start=2):
            values = [c.value for c in row]
            if not values or not any(values):
                continue
            rep = {
                "date": normalize_date(values[0]),
                "name": str(values[1]).strip() if values[1] is not None else "",
                "phone": str(values[2]).strip() if values[2] is not None else "",
                "tg_id": str(values[3]).strip() if len(values) > 3 and values[3] is not None else "",
                "text": str(values[4]).strip() if len(values) > 4 and values[4] is not None else "",
            }
            if report_hash(rep) == h:
                ws.delete_rows(row_idx, 1)
                return save_workbook(wb, REPORTS_FILE)
    except Exception:
        logger.exception("Ошибка удаления репорта")
    return False


def load_reminders() -> set[str]:
    """Читает отправленные напоминания (множество ключей)."""
    if not os.path.exists(REMINDERS_FILE):
        return set()
    try:
        with open(REMINDERS_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, list):
            return set(str(x) for x in data)
        return set()
    except Exception:
        logger.exception("Не удалось прочитать %s", REMINDERS_FILE)
        return set()


def save_reminders(sent: set[str]) -> None:
    """Сохраняет отправленные напоминания."""
    try:
        with open(REMINDERS_FILE, "w", encoding="utf-8") as f:
            json.dump(sorted(sent), f, ensure_ascii=False, indent=2)
    except Exception:
        logger.exception("Не удалось сохранить %s", REMINDERS_FILE)


def cleanup_old_reminders(sent: set[str]) -> set[str]:
    """Удаляет из напоминаний ключи, чья дата уже прошла."""
    today = date.today()
    result: set[str] = set()
    for key in sent:
        parts = key.split("|")
        if len(parts) < 2:
            continue
        try:
            d = datetime.strptime(parts[0], "%d.%m.%Y").date()
        except ValueError:
            continue
        if d >= today:
            result.add(key)
    return result


async def check_and_send_reminders(bot: Bot) -> None:
    """Проверяет ближайшие записи и отправляет напоминания за день и за час."""
    try:
        wb = load_workbook(BOOKINGS_FILE)
        ws = wb.active
        bookings = list(iter_bookings(ws))
    except Exception:
        logger.exception("Не удалось прочитать %s для напоминаний", BOOKINGS_FILE)
        return

    now = datetime.now()
    tomorrow = (now + timedelta(days=1)).date()
    sent = load_reminders()
    changed = False

    for b in bookings:
        if not b["tg_id"]:
            continue
        dt_target = parse_dt(b["date"], b["time"])
        if not dt_target:
            continue

        diff_sec = (dt_target - now).total_seconds()
        if diff_sec <= 0:
            continue  # запись уже прошла — не напоминаем

        key_base = f"{b['date']}|{b['time']}|{b['service']}|{b['tg_id']}"
        target_date = dt_target.date()

        # --- За день: запись завтра и уже не раннее утро ---
        if target_date == tomorrow and now.hour >= DAY_REMINDER_HOUR:
            key = f"{key_base}|day"
            if key not in sent:
                text = (
                    "🔔 <b>Напоминание</b>\n\n"
                    f"Завтра в <b>{b['time']}</b> у вас запись.\n"
                    f"Услуга: <b>{html.escape(b['service'])}</b>\n"
                    f"Дата: <b>{b['date']}</b>"
                )
                try:
                    await bot.send_message(int(b["tg_id"]), text, parse_mode=ParseMode.HTML)
                    sent.add(key)
                    changed = True
                except Exception:
                    logger.exception(
                        "Не удалось отправить напоминание клиенту %s", b["tg_id"]
                    )

        # --- За час: 30 минут < до записи <= 60 минут ---
        elif HOUR_REMINDER_MIN < diff_sec <= HOUR_REMINDER_MAX:
            key = f"{key_base}|hour"
            if key not in sent:
                text = (
                    "🔔 <b>Напоминание</b>\n\n"
                    f"Через час в <b>{b['time']}</b> у вас запись.\n"
                    f"Услуга: <b>{html.escape(b['service'])}</b>\n"
                    f"Дата: <b>{b['date']}</b>"
                )
                try:
                    await bot.send_message(int(b["tg_id"]), text, parse_mode=ParseMode.HTML)
                    sent.add(key)
                    changed = True
                except Exception:
                    logger.exception(
                        "Не удалось отправить напоминание клиенту %s", b["tg_id"]
                    )

    if changed:
        save_reminders(sent)

# ----------------------------- KEYBOARDS -----------------------------

def main_menu_kb() -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="📅 Записаться на услугу", callback_data="menu_book")
    builder.button(text="📋 Мои записи", callback_data="menu_my")
    builder.adjust(1)
    return builder.as_markup()


def cancel_kb() -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="❌ Отменить запись", callback_data="cancel_fsm")
    builder.adjust(1)
    return builder.as_markup()


def cancel_report_kb() -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="❌ Отменить обращение", callback_data="cancel_fsm")
    builder.adjust(1)
    return builder.as_markup()


def services_kb() -> InlineKeyboardMarkup:
    services = get_services_with_availability()
    builder = InlineKeyboardBuilder()
    for service, has_free in services.items():
        text = f"✅ {service}" if has_free else f"❌ {service} (нет мест)"
        builder.button(text=text, callback_data=f"svc:{short_hash(service)}")
    builder.button(text="⬅️ В меню", callback_data="menu_main")
    builder.adjust(1)
    return builder.as_markup()


def slots_kb(service: str) -> InlineKeyboardMarkup:
    slots = get_available_slots(service)
    builder = InlineKeyboardBuilder()
    for rec in slots:
        free = rec["max_people"] - rec["booked"]
        builder.button(
            text=f"{rec['date']} {rec['time']} (свободно: {free})",
            callback_data=f"slot:{short_hash(rec['service'], rec['date'], rec['time'])}",
        )
    builder.button(text="⬅️ Назад", callback_data="menu_book")
    builder.adjust(1)
    return builder.as_markup()


def my_bookings_kb(tg_id: int) -> tuple[InlineKeyboardMarkup | None, str]:
    wb = load_workbook(BOOKINGS_FILE)
    ws = wb.active
    bookings = [b for b in iter_bookings(ws) if b["tg_id"] == str(tg_id)]

    if not bookings:
        return None, "У вас нет активных записей."

    builder = InlineKeyboardBuilder()
    for b in bookings:
        builder.button(
            text=f"📄 {b['date']} {b['time']} — {b['service']}",
            callback_data=f"mybooking:{booking_hash(b)}",
        )
    builder.button(text="⬅️ В меню", callback_data="menu_main")
    builder.adjust(1)
    return builder.as_markup(), "Ваши записи (нажмите, чтобы открыть):"


def my_booking_detail_kb(h: str) -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="🗑 Отменить запись", callback_data=f"mycancel_do:{h}")
    builder.button(text="⬅️ К моим записям", callback_data="menu_my")
    builder.adjust(1)
    return builder.as_markup()


def admin_root_kb() -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="📋 Записи клиентов", callback_data="admin_view_bookings")
    builder.button(text="📅 Управление расписанием", callback_data="admin_view_schedule")
    builder.button(text="➕ Добавить расписание", callback_data="admin_add")
    builder.button(text="📩 Обращения", callback_data="admin_view_reports")
    builder.adjust(1)
    return builder.as_markup()


def admin_bookings_kb() -> tuple[InlineKeyboardMarkup | None, str]:
    wb = load_workbook(BOOKINGS_FILE)
    ws = wb.active
    bookings = list(iter_bookings(ws))

    if not bookings:
        return None, "Активных записей нет."

    builder = InlineKeyboardBuilder()
    for b in bookings:
        text = f"📄 {b['date']} {b['time']} | {b['service']} | {b['name']} | {b['phone']}"
        builder.button(text=text[:64], callback_data=f"adminbooking:{booking_hash(b)}")
    builder.button(text="⬅️ Назад", callback_data="admin_root")
    builder.adjust(1)
    return builder.as_markup(), "Все активные записи (нажмите, чтобы открыть):"


def admin_booking_detail_kb(h: str) -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="🗑 Удалить запись", callback_data=f"admincancel:{h}")
    builder.button(text="⬅️ К записям", callback_data="admin_view_bookings")
    builder.adjust(1)
    return builder.as_markup()


def admin_schedule_kb() -> tuple[InlineKeyboardMarkup | None, str]:
    slots = get_all_schedule_slots()
    if not slots:
        return None, "Расписание пусто."

    builder = InlineKeyboardBuilder()
    for rec in slots:
        mark = "✅" if rec["booked"] < rec["max_people"] else "❌"
        text = f"{mark} {rec['date']} {rec['time']} — {rec['service']} ({rec['booked']}/{rec['max_people']})"
        builder.button(
            text=text[:64],
            callback_data=f"adminslot:{short_hash(rec['service'], rec['date'], rec['time'])}",
        )
    builder.button(text="⬅️ Назад", callback_data="admin_root")
    builder.adjust(1)
    return builder.as_markup(), "Расписание (✅ есть места, ❌ нет мест):"


def admin_slot_detail_kb(rec: dict) -> InlineKeyboardMarkup:
    h = short_hash(rec["service"], rec["date"], rec["time"])
    builder = InlineKeyboardBuilder()
    builder.button(text="✏️ Изменить лимит клиентов", callback_data=f"adminedit:{h}")
    builder.button(text="🗑 Удалить слот", callback_data=f"admindel_confirm:{h}")
    builder.button(text="⬅️ К расписанию", callback_data="admin_schedule")
    builder.adjust(1)
    return builder.as_markup()


def admin_del_confirm_kb(h: str) -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="✅ Да, удалить", callback_data=f"admindel_do:{h}")
    builder.button(text="⬅️ Отмена", callback_data=f"adminslot:{h}")
    builder.adjust(1)
    return builder.as_markup()

def admin_reports_kb() -> tuple[InlineKeyboardMarkup | None, str]:
    wb = load_workbook(REPORTS_FILE)
    ws = wb.active
    reports = list(iter_reports(ws))

    if not reports:
        return None, "Новых обращений нет."

    builder = InlineKeyboardBuilder()
    for rep in reports:
        text = f"📩 {rep['date']} | {rep['name']} | {rep['text'][:20]}..."
        builder.button(text=text[:60], callback_data=f"adminreport:{report_hash(rep)}")
    
    builder.button(text="⬅️ Назад", callback_data="admin_root")
    builder.adjust(1)
    return builder.as_markup(), "Все обращения (нажмите, чтобы открыть):"

def admin_report_detail_kb(h: str) -> InlineKeyboardMarkup:
    builder = InlineKeyboardBuilder()
    builder.button(text="✍️ Ответить клиенту", callback_data=f"adminreply:{h}")
    builder.button(text="🗑 Удалить обращение", callback_data=f"adminreportdel:{h}")
    builder.button(text="⬅️ К обращениям", callback_data="admin_view_reports")
    builder.adjust(1)
    return builder.as_markup()

# ----------------------------- COMMANDS -----------------------------

@router.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    await message.answer("Здравствуйте! Выберите действие:", reply_markup=main_menu_kb())


@router.message(Command("cancel"))
async def cmd_cancel(message: Message, state: FSMContext):
    await state.clear()
    if message.from_user.id == ADMIN_ID:
        await message.answer("Действие отменено.", reply_markup=admin_root_kb())
    else:
        await message.answer("Действие отменено. Главное меню:", reply_markup=main_menu_kb())


@router.message(Command("getid"))
async def cmd_getid(message: Message):
    await message.answer(f"Ваш Telegram ID: <code>{message.from_user.id}</code>")

@router.message(Command("report"))
async def cmd_report(message: Message, state: FSMContext):
    await state.clear()
    await state.set_state(ReportStates.name)
    await message.answer(
        "Вы хотите отправить обращение администратору.\n\n"
        "Пожалуйста, введите ваше имя:",
        reply_markup=cancel_report_kb() # <-- ИЗМЕНИТЬ ЗДЕСЬ
    )

@router.message(ReportStates.name)
async def report_name(message: Message, state: FSMContext):
    if not message.text or not message.text.strip():
        await message.answer("Пожалуйста, введите имя текстом:", reply_markup=cancel_report_kb()) # <-- ИЗМЕНИТЬ ЗДЕСЬ
        return
    
    await state.update_data(report_name=message.text.strip())
    await state.set_state(ReportStates.phone)
    await message.answer(
        "Введите ваш номер телефона (чтобы админ мог с вами связаться):",
        reply_markup=cancel_report_kb() # <-- ИЗМЕНИТЬ ЗДЕСЬ
    )

@router.message(ReportStates.phone)
async def report_phone(message: Message, state: FSMContext):
    if not message.text or len(message.text.strip()) < 5:
        await message.answer("Введите корректный номер телефона:", reply_markup=cancel_report_kb()) # <-- ИЗМЕНИТЬ ЗДЕСЬ
        return
    
    await state.update_data(report_phone=message.text.strip())
    await state.set_state(ReportStates.text)
    await message.answer(
        "Опишите вашу проблему или вопрос одним сообщением:",
        reply_markup=cancel_report_kb() # <-- ИЗМЕНИТЬ ЗДЕСЬ
    )

@router.message(ReportStates.text)
async def report_text(message: Message, state: FSMContext):
    if not message.text:
        await message.answer("Пожалуйста, отправьте текст сообщения:", reply_markup=cancel_report_kb()) # <-- ИЗМЕНИТЬ ЗДЕСЬ
        return

    data = await state.get_data()
    name = data.get("report_name")
    phone = data.get("report_phone")
    report_text = message.text.strip()
    
    # Ограничим длину текста, чтобы сообщение точно прошло (лимит ТГ 4096)
    if len(report_text) > 3000:
        report_text = report_text[:3000] + "..."

    admin_text = (
        "📩 <b>Новое обращение от клиента</b>\n\n"
        f"Имя: <b>{html.escape(name)}</b>\n"
        f"Телефон: <b>{html.escape(phone)}</b>\n"
        f"Telegram ID: <code>{message.from_user.id}</code>\n"
        f'<a href="tg://user?id={message.from_user.id}">Открыть профиль</a>\n\n'
        f"<b>Текст обращения:</b>\n{html.escape(report_text)}"
    )

        # ... выше идет формирование текста admin_text ...

    try:
        # 1. Сначала сохраняем в файл reports.xlsx для админ-панели
        save_report(name, phone, message.from_user.id, report_text) 
        
        # 2. Затем отправляем уведомление вам в чат
        await message.bot.send_message(ADMIN_ID, admin_text, parse_mode=ParseMode.HTML)
    except Exception:
        logger.exception("Не удалось сохранить или отправить репорт")
        await message.answer("❌ Произошла ошибка при отправке. Попробуйте позже.", reply_markup=main_menu_kb())
        await state.clear()
        return

    await state.clear()
    await message.answer(
        "✅ Ваше обращение успешно отправлено администратору. "
        "Мы свяжемся с вами в ближайшее время.",
        reply_markup=main_menu_kb()
    )

@router.message(Command("admin"))
async def cmd_admin(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await message.answer("У вас нет доступа к админ-панели.")
        return
    await state.clear()
    await message.answer("🛠 Админ-панель:", reply_markup=admin_root_kb())

# ----------------------------- ADMIN CALLBACKS -----------------------------

@router.callback_query(F.data == "admin_root")
async def cb_admin_root(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    await call.message.edit_text("🛠 Админ-панель:", reply_markup=admin_root_kb())
    await call.answer()


@router.callback_query(F.data == "admin_add")
async def cb_admin_add(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    await state.set_state(AddScheduleStates.date)
    await call.message.edit_text(
        "Введите дату в формате <b>ДД.ММ.ГГГГ</b>:",
        reply_markup=cancel_kb(),
    )
    await call.answer()


@router.callback_query(F.data == "admin_view_bookings")
async def cb_admin_view_bookings(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    kb, text = admin_bookings_kb()
    if kb is None:
        builder = InlineKeyboardBuilder()
        builder.button(text="⬅️ Назад", callback_data="admin_root")
        await call.message.edit_text(text, reply_markup=builder.as_markup())
    else:
        await call.message.edit_text(text, reply_markup=kb)
    await call.answer()


@router.callback_query(F.data.startswith("adminbooking:"))
async def cb_admin_booking_detail(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()

    h = call.data.split(":", 1)[1]
    b = get_booking_by_hash(h)
    if not b:
        await call.answer("Запись не найдена (возможно, уже удалена).", show_alert=True)
        return

    if b["tg_id"]:
        tg_part = (
            f"Telegram ID: <code>{b['tg_id']}</code>\n"
            f'<a href="tg://user?id={b["tg_id"]}">Открыть профиль</a>'
        )
    else:
        tg_part = "Telegram ID: —"

    text = (
        "<b>Запись клиента</b>\n\n"
        f"Услуга: <b>{html.escape(b['service'])}</b>\n"
        f"Дата: <b>{b['date']}</b>\n"
        f"Время: <b>{b['time']}</b>\n"
        f"Имя: <b>{html.escape(b['name'])}</b>\n"
        f"Телефон: <b>{html.escape(b['phone'])}</b>\n"
        f"{tg_part}"
    )
    await call.message.edit_text(text, reply_markup=admin_booking_detail_kb(h))
    await call.answer()

@router.callback_query(F.data == "admin_view_reports")
async def cb_admin_view_reports(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    kb, text = admin_reports_kb()
    if kb is None:
        builder = InlineKeyboardBuilder()
        builder.button(text="⬅️ Назад", callback_data="admin_root")
        await call.message.edit_text(text, reply_markup=builder.as_markup())
    else:
        await call.message.edit_text(text, reply_markup=kb)
    await call.answer()

@router.callback_query(F.data.startswith("adminreport:"))
async def cb_admin_report_detail(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()

    h = call.data.split(":", 1)[1]
    rep = get_report_by_hash(h)
    if not rep:
        await call.answer("Обращение не найдено (возможно, уже удалено).", show_alert=True)
        return

    tg_part = f"Telegram ID: <code>{rep['tg_id']}</code>\n<a href='tg://user?id={rep['tg_id']}'>Открыть профиль</a>" if rep['tg_id'] else ""

    text = (
        f"<b>Обращение от {html.escape(rep['name'])}</b>\n\n"
        f"Дата: <b>{rep['date']}</b>\n"
        f"Телефон: <b>{html.escape(rep['phone'])}</b>\n"
        f"{tg_part}\n\n"
        f"<b>Текст:</b>\n{html.escape(rep['text'])}"
    )
    await call.message.edit_text(text, reply_markup=admin_report_detail_kb(h))
    await call.answer()

@router.callback_query(F.data.startswith("adminreportdel:"))
async def cb_admin_report_del(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return

    h = call.data.split(":", 1)[1]
    if delete_report_by_hash(h):
        await call.answer("Обращение удалено.", show_alert=True)
        kb, text = admin_reports_kb()
        if kb is None:
            builder = InlineKeyboardBuilder()
            builder.button(text="⬅️ Назад", callback_data="admin_root")
            await call.message.edit_text(text, reply_markup=builder.as_markup())
        else:
            await call.message.edit_text(text, reply_markup=kb)
    else:
        await call.answer("Ошибка удаления.", show_alert=True)

@router.callback_query(F.data.startswith("adminreply:"))
async def cb_admin_reply_start(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    
    h = call.data.split(":", 1)[1]
    rep = get_report_by_hash(h)
    if not rep:
        await call.answer("Обращение не найдено.", show_alert=True)
        return

    await state.set_state(AdminReplyStates.text)
    await state.update_data(reply_hash=h, reply_tg_id=rep["tg_id"])
    
    await call.message.edit_text(
        f"Введите текст ответа для <b>{html.escape(rep['name'])}</b>:\n"
        f"(Текст будет отправлен клиенту в личные сообщения)",
        reply_markup=cancel_kb()
    )
    await call.answer()

@router.message(AdminReplyStates.text)
async def admin_reply_text(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await state.clear()
        return
    if not message.text:
        await message.answer("Пожалуйста, отправьте текст ответа.", reply_markup=cancel_kb())
        return

    data = await state.get_data()
    h = data.get("reply_hash")
    tg_id = data.get("reply_tg_id")
    
    if not h or not tg_id:
        await state.clear()
        await message.answer("Сессия устарела.", reply_markup=admin_root_kb())
        return

    client_text = (
        "📩 <b>Ответ администратора:</b>\n\n"
        f"{html.escape(message.text.strip())}"
    )

    try:
        await message.bot.send_message(int(tg_id), client_text, parse_mode=ParseMode.HTML)
        delete_report_by_hash(h) 
        await message.answer("✅ Ответ отправлен, обращение закрыто.", reply_markup=admin_root_kb())
    except Exception as e:
        logger.error(f"Не удалось отправить ответ клиенту {tg_id}: {e}")
        await message.answer(
            "❌ Ошибка: клиент заблокировал бота. Обращение сохранено.", 
            reply_markup=admin_root_kb()
        )
    
    await state.clear()


@router.callback_query(F.data == "admin_schedule")
async def cb_admin_schedule(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()
    kb, text = admin_schedule_kb()
    if kb is None:
        builder = InlineKeyboardBuilder()
        builder.button(text="⬅️ Назад", callback_data="admin_root")
        await call.message.edit_text(text, reply_markup=builder.as_markup())
    else:
        await call.message.edit_text(text, reply_markup=kb)
    await call.answer()


@router.callback_query(F.data == "admin_view_schedule")
async def cb_admin_view_schedule(call: CallbackQuery, state: FSMContext):
    await cb_admin_schedule(call, state)


@router.callback_query(F.data.startswith("adminslot:"))
async def cb_admin_slot_detail(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.clear()

    h = call.data.split(":", 1)[1]
    rec = get_slot_by_hash(h)
    if not rec:
        await call.answer("Слот не найден (возможно, уже удалён).", show_alert=True)
        return

    free = max(0, rec["max_people"] - rec["booked"])
    text = (
        f"<b>Слот</b>\n\n"
        f"Услуга: <b>{html.escape(rec['service'])}</b>\n"
        f"Дата: <b>{rec['date']}</b>\n"
        f"Время: <b>{rec['time']}</b>\n"
        f"Записано: <b>{rec['booked']}</b> / {rec['max_people']}\n"
        f"Свободно мест: <b>{free}</b>"
    )
    await call.message.edit_text(text, reply_markup=admin_slot_detail_kb(rec))
    await call.answer()


@router.callback_query(F.data.startswith("admindel_confirm:"))
async def cb_admin_del_confirm(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return

    h = call.data.split(":", 1)[1]
    rec = get_slot_by_hash(h)
    if not rec:
        await call.answer("Слот не найден.", show_alert=True)
        return

    if rec["booked"] > 0:
        await call.answer(
            f"Нельзя удалить: на это время записано {rec['booked']} клиент(ов). "
            "Сначала отмените их в разделе «Записи клиентов».",
            show_alert=True,
        )
        return

    await call.message.edit_text(
        f"Удалить слот?\n\n"
        f"<b>{html.escape(rec['service'])}</b>\n"
        f"{rec['date']} в {rec['time']}",
        reply_markup=admin_del_confirm_kb(h),
    )
    await call.answer()


@router.callback_query(F.data.startswith("admindel_do:"))
async def cb_admin_del_do(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return

    h = call.data.split(":", 1)[1]
    rec = get_slot_by_hash(h)
    if not rec:
        await call.answer("Слот не найден.", show_alert=True)
        return

    ok, msg = delete_schedule_slot(rec["date"], rec["time"], rec["service"])
    if not ok:
        await call.answer(msg, show_alert=True)
        return

    await call.answer("Слот удалён.", show_alert=True)
    kb, text = admin_schedule_kb()
    if kb is None:
        builder = InlineKeyboardBuilder()
        builder.button(text="⬅️ Назад", callback_data="admin_root")
        await call.message.edit_text(text, reply_markup=builder.as_markup())
    else:
        await call.message.edit_text(text, reply_markup=kb)


@router.callback_query(F.data.startswith("adminedit:"))
async def cb_admin_edit(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return

    h = call.data.split(":", 1)[1]
    rec = get_slot_by_hash(h)
    if not rec:
        await call.answer("Слот не найден.", show_alert=True)
        return

    await state.set_state(EditSlotStates.max_people)
    await state.update_data(edit_hash=h)
    await call.message.edit_text(
        f"Слот: <b>{html.escape(rec['service'])}</b>, "
        f"{rec['date']} {rec['time']}\n"
        f"Сейчас записано: <b>{rec['booked']}</b> / {rec['max_people']}\n\n"
        f"Сколько клиентов можно записать на это время? "
        f"(не меньше {rec['booked']})",
        reply_markup=cancel_kb(),
    )
    await call.answer()


@router.message(EditSlotStates.max_people)
async def edit_max_people_step(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await state.clear()
        return

    if not message.text:
        await message.answer("Введите целое число текстом:", reply_markup=cancel_kb())
        return

    try:
        new_max = int(message.text.strip())
        if new_max <= 0:
            raise ValueError
    except ValueError:
        await message.answer("Введите целое число больше 0:", reply_markup=cancel_kb())
        return

    data = await state.get_data()
    h = data.get("edit_hash")
    if not h:
        await state.clear()
        await message.answer("Сессия устарела. Откройте слот заново из /admin.",
                             reply_markup=admin_root_kb())
        return

    rec = get_slot_by_hash(h)
    if not rec:
        await state.clear()
        await message.answer("Слот не найден (возможно, уже удалён).",
                             reply_markup=admin_root_kb())
        return

    ok, msg = update_slot_max_people(rec["date"], rec["time"], rec["service"], new_max)
    await state.clear()

    if not ok:
        await message.answer(f"❌ {msg}", reply_markup=admin_root_kb())
        return

    await message.answer(f"✅ {msg}", reply_markup=admin_root_kb())

# ----------------------------- CLIENT CALLBACKS -----------------------------

@router.callback_query(F.data == "menu_main")
async def cb_menu_main(call: CallbackQuery, state: FSMContext):
    await state.clear()
    await call.message.edit_text("Главное меню:", reply_markup=main_menu_kb())
    await call.answer()


@router.callback_query(F.data == "cancel_fsm")
async def cb_cancel_fsm(call: CallbackQuery, state: FSMContext):
    await state.clear()
    if call.from_user.id == ADMIN_ID:
        await call.message.edit_text("🛠 Админ-панель:", reply_markup=admin_root_kb())
    else:
        await call.message.edit_text("Действие отменено. Главное меню:", reply_markup=main_menu_kb())
    await call.answer()


@router.callback_query(F.data == "menu_book")
async def cb_menu_book(call: CallbackQuery, state: FSMContext):
    await state.clear()
    services = get_services_with_availability()
    if not services:
        await call.answer("Расписание пока пусто.", show_alert=True)
        return
    await call.message.edit_text("Выберите услугу:", reply_markup=services_kb())
    await call.answer()


@router.callback_query(F.data.startswith("svc:"))
async def cb_select_service(call: CallbackQuery, state: FSMContext):
    h = call.data.split(":", 1)[1]
    service = get_service_by_hash(h)
    if not service:
        await call.answer("Услуга не найдена.", show_alert=True)
        return
    slots = get_available_slots(service)
    if not slots:
        await call.answer("На эту услугу нет свободных мест.", show_alert=True)
        return
    await call.message.edit_text(
        f"Услуга: <b>{html.escape(service)}</b>\nВыберите дату и время:",
        reply_markup=slots_kb(service),
    )
    await call.answer()


@router.callback_query(F.data.startswith("slot:"))
async def cb_select_slot(call: CallbackQuery, state: FSMContext):
    h = call.data.split(":", 1)[1]
    rec = get_slot_by_hash(h)
    if not rec:
        await call.answer("Слот не найден.", show_alert=True)
        return
    if rec["booked"] >= rec["max_people"]:
        await call.answer("На это время уже нет мест.", show_alert=True)
        return

    await state.update_data(service=rec["service"], date=rec["date"], time=rec["time"])
    await state.set_state(BookingStates.name)

    await call.message.edit_text(
        f"Вы выбрали:\n"
        f"Услуга: <b>{html.escape(rec['service'])}</b>\n"
        f"Дата: <b>{rec['date']}</b>\n"
        f"Время: <b>{rec['time']}</b>\n\n"
        f"Введите ваше имя:",
        reply_markup=cancel_kb(),
    )
    await call.answer()


@router.callback_query(F.data == "menu_my")
async def cb_menu_my(call: CallbackQuery, state: FSMContext):
    await state.clear()
    kb, text = my_bookings_kb(call.from_user.id)
    if kb is None:
        await call.message.edit_text(text, reply_markup=main_menu_kb())
    else:
        await call.message.edit_text(text, reply_markup=kb)
    await call.answer()


@router.callback_query(F.data.startswith("mybooking:"))
async def cb_my_booking_detail(call: CallbackQuery, state: FSMContext):
    await state.clear()
    h = call.data.split(":", 1)[1]
    b = get_booking_by_hash(h)
    if not b or b["tg_id"] != str(call.from_user.id):
        await call.answer("Запись не найдена.", show_alert=True)
        return

    text = (
        "<b>Ваша запись</b>\n\n"
        f"Услуга: <b>{html.escape(b['service'])}</b>\n"
        f"Дата: <b>{b['date']}</b>\n"
        f"Время: <b>{b['time']}</b>\n"
        f"Имя: <b>{html.escape(b['name'])}</b>\n"
        f"Телефон: <b>{html.escape(b['phone'])}</b>"
    )
    await call.message.edit_text(text, reply_markup=my_booking_detail_kb(h))
    await call.answer()


@router.callback_query(F.data.startswith("mycancel_do:"))
async def cb_my_cancel_do(call: CallbackQuery, state: FSMContext):
    h = call.data.split(":", 1)[1]
    ok, msg, _ = cancel_booking_by_hash(h, tg_id=call.from_user.id)
    if not ok:
        await call.answer(msg, show_alert=True)
        return
    await call.answer("Запись отменена.", show_alert=True)
    kb, text = my_bookings_kb(call.from_user.id)
    if kb is None:
        await call.message.edit_text(text, reply_markup=main_menu_kb())
    else:
        await call.message.edit_text(text, reply_markup=kb)


@router.callback_query(F.data.startswith("admincancel:"))
async def cb_admin_cancel(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    
    h = call.data.split(":", 1)[1]
    # Получаем статус, сообщение и данные удаленной записи
    ok, msg, deleted_booking = cancel_booking_by_hash(h, tg_id=None)
    
    if not ok:
        await call.answer(msg, show_alert=True)
        return
        
    # --- НОВОЕ: Уведомление клиента ---
    if deleted_booking and deleted_booking.get("tg_id"):
        try:
            client_id = int(deleted_booking["tg_id"])
            client_text = (
                "⚠️ <b>Ваша запись отменена</b>\n\n"
                f"Услуга: <b>{html.escape(deleted_booking['service'])}</b>\n"
                f"Дата: <b>{deleted_booking['date']}</b>\n"
                f"Время: <b>{deleted_booking['time']}</b>\n\n"
                "Если это произошло по ошибке или у вас есть вопросы, "
                "пожалуйста, свяжитесь с нами."
            )
            await call.bot.send_message(client_id, client_text, parse_mode=ParseMode.HTML)
        except Exception as e:
            # Если клиент заблокировал бота или удалил аккаунт — просто пишем в лог
            logger.error(f"Не удалось уведомить клиента {deleted_booking.get('tg_id')} об отмене: {e}")
    # ----------------------------------

    await call.answer("Запись удалена, клиент уведомлен.", show_alert=True)
    
    # Обновляем список записей у админа
    kb, text = admin_bookings_kb()
    if kb is None:
        builder = InlineKeyboardBuilder()
        builder.button(text="⬅️ Назад", callback_data="admin_root")
        await call.message.edit_text(text, reply_markup=builder.as_markup())
    else:
        await call.message.edit_text(text, reply_markup=kb)

# ----------------------------- BOOKING FSM -----------------------------

@router.message(BookingStates.name)
async def booking_name(message: Message, state: FSMContext):
    if not message.text:
        await message.answer("Пожалуйста, введите имя текстом.", reply_markup=cancel_kb())
        return
    name = message.text.strip()
    if not name:
        await message.answer("Имя не может быть пустым. Введите имя:", reply_markup=cancel_kb())
        return
    if len(name) > 100:
        await message.answer("Слишком длинное имя. Введите не более 100 символов:", reply_markup=cancel_kb())
        return
    await state.update_data(name=name)
    await state.set_state(BookingStates.phone)
    await message.answer(
        "Введите номер телефона (например, +7 999 123-45-67):",
        reply_markup=cancel_kb(),
    )


@router.message(BookingStates.phone)
async def booking_phone(message: Message, state: FSMContext):
    if not message.text:
        await message.answer("Пожалуйста, введите телефон текстом.", reply_markup=cancel_kb())
        return
    phone = message.text.strip()
    if len(phone) < 5:
        await message.answer("Телефон слишком короткий. Введите номер ещё раз:", reply_markup=cancel_kb())
        return
    if len(phone) > 30:
        await message.answer("Слишком длинный номер. Введите номер ещё раз:", reply_markup=cancel_kb())
        return

    data = await state.get_data()
    service = data.get("service")
    date_str = data.get("date")
    time_str = data.get("time")
    name = data.get("name")

    if not all([service, date_str, time_str, name]):
        await state.clear()
        await message.answer("Сессия записи устарела. Начните заново.", reply_markup=main_menu_kb())
        return

    ok, msg = create_booking(
        service=service, date_str=date_str, time_str=time_str,
        name=name, phone=phone, tg_id=message.from_user.id,
    )
    if not ok:
        await state.clear()
        await message.answer(f"❌ Не удалось записаться: {msg}", reply_markup=main_menu_kb())
        return

    await state.clear()
    await message.answer(
        "✅ Вы успешно записаны!\n\n"
        f"Услуга: <b>{html.escape(service)}</b>\n"
        f"Дата: <b>{date_str}</b>\n"
        f"Время: <b>{time_str}</b>\n"
        f"Имя: <b>{html.escape(name)}</b>\n"
        f"Телефон: <b>{html.escape(phone)}</b>\n\n"
        f"🔔 Мы напомним вам за день и за час до записи.",
        reply_markup=main_menu_kb(),
    )

    admin_text = (
        "🆕 <b>Новая запись</b>\n\n"
        f"Услуга: <b>{html.escape(service)}</b>\n"
        f"Дата: <b>{date_str}</b>\n"
        f"Время: <b>{time_str}</b>\n"
        f"Имя: <b>{html.escape(name)}</b>\n"
        f"Телефон: <b>{html.escape(phone)}</b>\n"
        f"Telegram ID: <code>{message.from_user.id}</code>\n"
        f'<a href="tg://user?id={message.from_user.id}">Открыть профиль клиента</a>'
    )
    try:
        await message.bot.send_message(ADMIN_ID, admin_text, parse_mode=ParseMode.HTML)
    except Exception:
        logger.exception("Не удалось отправить уведомление администратору")

# ----------------------------- ADMIN /add FSM -----------------------------

@router.message(Command("add"))
async def cmd_add(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await message.answer("У вас нет доступа к этой команде.")
        return
    await state.clear()
    await state.set_state(AddScheduleStates.date)
    await message.answer("Введите дату в формате <b>ДД.ММ.ГГГГ</b>:", reply_markup=cancel_kb())


@router.message(AddScheduleStates.date)
async def add_date(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await state.clear()
        return
    if not message.text:
        await message.answer("Введите дату текстом в формате ДД.ММ.ГГГГ:", reply_markup=cancel_kb())
        return
    date_str = parse_date_input(message.text)
    if not date_str:
        await message.answer("Неверный формат. Введите дату в формате ДД.ММ.ГГГГ:", reply_markup=cancel_kb())
        return
    await state.update_data(date=date_str)

    services = list(get_services_with_availability().keys())
    builder = InlineKeyboardBuilder()
    for s in services:
        builder.button(text=s, callback_data=f"addsvc:{short_hash(s)}")
    builder.button(text="➕ Новая услуга", callback_data="addsvc_new")
    builder.button(text="❌ Отмена", callback_data="cancel_fsm")
    builder.adjust(1)

    await state.set_state(AddScheduleStates.service)
    await message.answer(
        f"Дата: <b>{date_str}</b>\nВыберите услугу из списка или добавьте новую:",
        reply_markup=builder.as_markup(),
    )


@router.callback_query(F.data == "addsvc_new")
async def add_service_new(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    await state.set_state(AddScheduleStates.service_name)
    await call.message.edit_text("Введите название новой услуги:", reply_markup=cancel_kb())
    await call.answer()


@router.callback_query(F.data.startswith("addsvc:"))
async def add_service_existing(call: CallbackQuery, state: FSMContext):
    if call.from_user.id != ADMIN_ID:
        await call.answer("Нет доступа.", show_alert=True)
        return
    h = call.data.split(":", 1)[1]
    service = get_service_by_hash(h)
    if not service:
        await call.answer("Услуга не найдена.", show_alert=True)
        return
    await state.update_data(service=service)
    await state.set_state(AddScheduleStates.max_people)
    await call.message.edit_text(
        f"Услуга: <b>{html.escape(service)}</b>\n"
        f"Сколько клиентов можно записать на одно время? (например, 1)",
        reply_markup=cancel_kb(),
    )
    await call.answer()


@router.message(AddScheduleStates.service_name)
async def add_service_name(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await state.clear()
        return
    if not message.text:
        await message.answer("Введите название услуги текстом:", reply_markup=cancel_kb())
        return
    service = message.text.strip()
    if not service:
        await message.answer("Название не может быть пустым. Введите название услуги:", reply_markup=cancel_kb())
        return
    await state.update_data(service=service)
    await state.set_state(AddScheduleStates.max_people)
    await message.answer(
        f"Услуга: <b>{html.escape(service)}</b>\n"
        f"Сколько клиентов можно записать на одно время? (например, 1)",
        reply_markup=cancel_kb(),
    )


@router.message(AddScheduleStates.max_people)
async def add_max_people(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await state.clear()
        return
    if not message.text:
        await message.answer("Введите число текстом:", reply_markup=cancel_kb())
        return
    try:
        max_people = int(message.text.strip())
        if max_people <= 0:
            raise ValueError
    except ValueError:
        await message.answer("Введите целое число больше 0:", reply_markup=cancel_kb())
        return
    await state.update_data(max_people=max_people)
    await state.set_state(AddScheduleStates.slots_count)
    await message.answer(
        "Сколько временных слотов нужно добавить на этот день? "
        "Введите целое число больше 0:",
        reply_markup=cancel_kb(),
    )


@router.message(AddScheduleStates.slots_count)
async def add_slots_count(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await state.clear()
        return
    if not message.text:
        await message.answer("Введите число текстом:", reply_markup=cancel_kb())
        return
    try:
        slots_total = int(message.text.strip())
        if slots_total <= 0:
            raise ValueError
    except ValueError:
        await message.answer("Введите целое число больше 0:", reply_markup=cancel_kb())
        return
    await state.update_data(slots_total=slots_total, times=[])
    await state.set_state(AddScheduleStates.times)
    await message.answer(
        f"Введите время <b>1 из {slots_total}</b> в формате <b>ЧЧ:ММ</b>:",
        reply_markup=cancel_kb(),
    )


@router.message(AddScheduleStates.times)
async def add_times(message: Message, state: FSMContext):
    if message.from_user.id != ADMIN_ID:
        await state.clear()
        return
    if not message.text:
        await message.answer("Введите время текстом в формате ЧЧ:ММ:", reply_markup=cancel_kb())
        return
    time_str = parse_time_input(message.text)
    if not time_str:
        await message.answer("Неверный формат. Введите время в формате ЧЧ:ММ:", reply_markup=cancel_kb())
        return

    data = await state.get_data()
    date_str = data.get("date")
    service = data.get("service")
    max_people = data.get("max_people")
    slots_total = data.get("slots_total", 0)
    times = data.get("times", [])

    if not all([date_str, service, max_people, slots_total]):
        await state.clear()
        await message.answer("Сессия устарела. Начните заново: /add", reply_markup=admin_root_kb())
        return

    if time_str in times:
        await message.answer(
            "Это время уже добавлено в текущем списке. Введите другое время:",
            reply_markup=cancel_kb(),
        )
        return
    if check_slot_exists(date_str, time_str, service):
        await message.answer(
            "Такой слот уже существует в расписании. Введите другое время:",
            reply_markup=cancel_kb(),
        )
        return

    times.append(time_str)

    if len(times) < slots_total:
        await state.update_data(times=times)
        await message.answer(
            f"Введите время <b>{len(times) + 1} из {slots_total}</b> в формате <b>ЧЧ:ММ</b>:",
            reply_markup=cancel_kb(),
        )
        return

    if add_schedule_rows(date_str, service, max_people, times):
        await state.clear()
        lines = "\n".join(
            f"• {date_str} {t} — {html.escape(service)} (макс. {max_people})"
            for t in times
        )
        await message.answer(
            f"✅ Расписание добавлено:\n\n{lines}",
            reply_markup=admin_root_kb(),
        )
    else:
        await state.clear()
        await message.answer(
            "❌ Не удалось сохранить schedule.xlsx. "
            "Возможно, файл открыт в Excel. Закройте его и повторите /add.",
            reply_markup=admin_root_kb(),
        )

# ----------------------------- SET COMMANDS -----------------------------

async def set_bot_commands(bot: Bot) -> None:
    default_commands = [
        BotCommand(command="start", description="Запустить бота"),
        BotCommand(command="cancel", description="Отменить действие"),
    ]
    admin_commands = [
        BotCommand(command="start", description="Запустить бота"),
        BotCommand(command="cancel", description="Отменить действие"),
        BotCommand(command="add", description="Добавить расписание"),
        BotCommand(command="admin", description="Админ-панель"),
        BotCommand(command="getid", description="Показать Telegram ID"),
    ]
    await bot.set_my_commands(default_commands, scope=BotCommandScopeDefault())
    try:
        await bot.set_my_commands(admin_commands, scope=BotCommandScopeChat(chat_id=ADMIN_ID))
    except Exception:
        logger.warning(
            "Не удалось установить команды для ADMIN_ID. "
            "Убедитесь, что админ хотя бы раз запустил бота."
        )

# ----------------------------- MAIN -----------------------------

async def main() -> None:
    ensure_excel_files()

    # Чистим старые напоминания при старте
    old = load_reminders()
    cleaned = cleanup_old_reminders(old)
    if cleaned != old:
        save_reminders(cleaned)

    bot = Bot(token=BOT_TOKEN, default=DefaultBotProperties(parse_mode=ParseMode.HTML))
    dp = Dispatcher(storage=MemoryStorage())
    dp.include_router(router)
    await set_bot_commands(bot)

    # Планировщик напоминаний
    scheduler = AsyncIOScheduler()
    scheduler.add_job(
        check_and_send_reminders,
        trigger=IntervalTrigger(minutes=REMINDER_INTERVAL_MIN),
        args=(bot,),
        id="reminders",
        replace_existing=True,
        next_run_time=datetime.now() + timedelta(seconds=15),
    )
    scheduler.start()
    logger.info("Планировщик напоминаний запущен (каждые %d мин)", REMINDER_INTERVAL_MIN)

    try:
        await bot.delete_webhook(drop_pending_updates=True)
    except Exception:
        logger.exception("Не удалось удалить webhook")

    logger.info("Бот запущен")
    try:
        await dp.start_polling(bot)
    finally:
        scheduler.shutdown(wait=False)
        logger.info("Планировщик остановлен")

if __name__ == "__main__":
    asyncio.run(main())
