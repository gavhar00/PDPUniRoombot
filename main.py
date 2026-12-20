import asyncio
import html
import logging
import os
import re
import sqlite3
from contextlib import suppress
from datetime import date, datetime, time, timedelta
from zoneinfo import ZoneInfo

from aiohttp import web
import openpyxl
from dotenv import load_dotenv
from aiogram import Bot, Dispatcher, F
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ParseMode
from aiogram.exceptions import TelegramBadRequest
from aiogram.filters import Command, CommandStart
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.fsm.storage.memory import MemoryStorage
from aiogram.types import (
    CallbackQuery,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    Message,
)

# =========================
# SOZLAMALAR
# =========================
load_dotenv()
BOT_TOKEN = os.getenv("BOT_TOKEN")
if not BOT_TOKEN:
    raise ValueError("BOT_TOKEN topilmadi! .env faylini tekshiring.")

DB_PATH = "pdpuniroom.db"
EXCEL_PATH = "TimeTable 2026_2027.xlsx"

# Administratorlar: .env dagi ADMIN_IDS=123,456 (botga /id yuborsangiz ID chiqadi)
ADMIN_IDS: set[int] = {
    int(v.strip())
    for v in os.getenv("ADMIN_IDS", "").split(",")
    if v.strip().isdigit()
}

# Universitet vaqt zonasi. Server qayerda turishidan qat'i nazar shu vaqt ishlatiladi
# (Railway va aksariyat hostinglar UTC da ishlaydi — Toshkentdan 5 soat orqada).
TZ = ZoneInfo(os.getenv("TIMEZONE", "Asia/Tashkent"))

# Xodim nazorati vaqtlari (daqiqada)
OPEN_REMINDER_MINUTES = 10     # dars boshlanishidan necha daqiqa oldin xodimga eslatma
FEEDBACK_DELAY_MINUTES = 5     # boshlanishidan necha daqiqa keyin talabadan so'rash
FEEDBACK_ANSWER_HOURS = 24     # javob qabul qilinadigan muddat
PROBLEM_REMINDER_MINUTES = 10  # yopilmagan murojaat bo'yicha takroriy eslatma
PROBLEM_MAX_REMINDERS = 3      # ko'pi bilan nechta takroriy eslatma
SCHEDULER_SECONDS = 30         # rejalashtiruvchi necha soniyada bir tekshiradi

SCHEDULE_SHEETS = [
    ("1-kurs 1-semestr", "1-kurs"),
    ("2-kurs 1-semestr", "2-kurs"),
    ("3-kurs 1-semestr", "3-kurs"),
    ("4-kurs 1-semestr", "4-kurs"),
    ("1-kurs ingliz tili jadvali", "1-kurs (EN)"),
    ("2-kurs ingliz tili jadvali", "2-kurs (EN)"),
]

DAYS_EN_TO_UZ = {
    "Monday": "Dushanba",
    "Tuesday": "Seshanba",
    "Wednesday": "Chorshanba",
    "Thursday": "Payshanba",
    "Friday": "Juma",
    "Saturday": "Shanba",
    "Sunday": "Yakshanba",
}

WEEKDAY_NAMES_EN = [
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
    "Saturday",
    "Sunday",
]

DAYS_ORDER = list(DAYS_EN_TO_UZ.keys())

TIME_SLOTS = [
    "1. 08:00 - 09:20",
    "2. 09:30 - 10:50",
    "3. 11:00 - 12:20",
    "4. 13:30 - 14:50",
    "5. 15:00 - 16:20",
    "6. 16:30 - 17:50",
    "7. 18:00 - 19:20",
    "8. 19:30 - 20:50",
]

SLOT_SHORT = {
    idx: slot.split(". ", 1)[1] for idx, slot in enumerate(TIME_SLOTS, start=1)
}

MONTHS_UZ = {
    1: "yanvar", 2: "fevral", 3: "mart", 4: "aprel",
    5: "may", 6: "iyun", 7: "iyul", 8: "avgust",
    9: "sentabr", 10: "oktabr", 11: "noyabr", 12: "dekabr",
}

WELCOME_TEXT = (
    "Assalomu alaykum! 👋\n\n"
    "<b>PDPUniRoom botiga xush kelibsiz!</b>\n\n"
    "Universitetdagi xonalarni onlayn bron qiling.\n\n"
    "🏢 Bo‘sh xonalarni toping.\n\n"
    "🗓️ Dars jadvalini tekshiring.\n\n"
    "🎟️ Bronlaringizni boshqaring.\n\n"
    "Kerakli bo‘limni tanlang:"
)


# =========================
# VAQT (universitet vaqt zonasida)
# =========================
def now() -> datetime:
    """Universitet vaqt zonasidagi hozirgi vaqt (tzinfo'siz, taqqoslash uchun qulay)."""
    return datetime.now(TZ).replace(tzinfo=None)


def today() -> date:
    return now().date()


def slot_bounds(d: date, slot_idx: int) -> tuple[datetime, datetime]:
    """Par raqamidan boshlanish va tugash vaqtini qaytaradi."""
    oraliq = SLOT_SHORT[slot_idx]                      # "08:00 - 09:20"
    boshi, oxiri = [p.strip() for p in oraliq.split("-")]
    h1, m1 = (int(x) for x in boshi.split(":"))
    h2, m2 = (int(x) for x in oxiri.split(":"))
    return (
        datetime.combine(d, time(h1, m1)),
        datetime.combine(d, time(h2, m2)),
    )


# =========================
# MA'LUMOTLAR BAZASI (SQLite)
# =========================
def get_conn() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def normalize_room_num(room_raw: str) -> str:
    m = re.match(r"^(\d+)", room_raw.strip())
    return m.group(1) if m else room_raw.strip()


def infer_room_label(room_num: str, raw_labels: set[str]) -> str:
    labels = sorted(raw_labels)
    for lbl in labels:
        if "Lecture" in lbl and len(labels) == 1:
            return f"{room_num} (Lecture)"
    if any("Lab" in lbl for lbl in labels):
        return f"{room_num} (Lab)"
    if any("Lecture" in lbl for lbl in labels):
        return f"{room_num} (Lecture)"
    return f"{room_num}-xona"


def init_db() -> None:
    with get_conn() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS rooms (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                room_num TEXT UNIQUE NOT NULL,
                label TEXT NOT NULL,
                floor INTEGER NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS lessons (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                sheet_label TEXT NOT NULL,
                group_name TEXT NOT NULL,
                day_en TEXT NOT NULL,
                slot_idx INTEGER NOT NULL,
                time_slot TEXT NOT NULL,
                room_num TEXT NOT NULL,
                subject TEXT NOT NULL,
                teacher TEXT NOT NULL,
                groups_merged TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS bookings (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                user_name TEXT NOT NULL,
                room_num TEXT NOT NULL,
                booking_date TEXT NOT NULL,
                slot_idx INTEGER NOT NULL,
                purpose TEXT NOT NULL,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                status TEXT NOT NULL DEFAULT 'active',
                cancelled_at TEXT,
                staff_notified_at TEXT,
                open_reminded_at TEXT,
                opened_at TEXT,
                opened_by INTEGER,
                feedback TEXT,
                feedback_sent_at TEXT,
                feedback_answered_at TEXT,
                problem_notified_at TEXT,
                problem_reminders INTEGER NOT NULL DEFAULT 0,
                problem_resolved_at TEXT
            )
            """
        )
        # Ro'yxatdan o'tgan foydalanuvchilar
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS users (
                user_id INTEGER PRIMARY KEY,
                first_name TEXT NOT NULL,
                last_name TEXT NOT NULL,
                group_name TEXT,
                role TEXT NOT NULL DEFAULT 'student',
                created_at TEXT DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
        # Mas'ul xodimlar. floor NULL bo'lsa — butun bino bo'yicha mas'ul.
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS staff (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_id INTEGER NOT NULL,
                floor INTEGER,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                UNIQUE(user_id, floor)
            )
            """
        )
        conn.commit()
    _migrate_db()


def _migrate_db() -> None:
    """Oldingi versiyada yaratilgan bazani yangi sxemaga keltiradi.

    Mavjud bronlar saqlanib qoladi: faqat yetishmayotgan ustunlar qo'shiladi va
    jadval darajasidagi UNIQUE cheklovi qisman indeks bilan almashtiriladi
    (bekor qilingan bron tarixda qolishi uchun).
    """
    yangi_ustunlar = {
        "status": "TEXT NOT NULL DEFAULT 'active'",
        "cancelled_at": "TEXT",
        "staff_notified_at": "TEXT",
        "open_reminded_at": "TEXT",
        "opened_at": "TEXT",
        "opened_by": "INTEGER",
        "feedback": "TEXT",
        "feedback_sent_at": "TEXT",
        "feedback_answered_at": "TEXT",
        "problem_notified_at": "TEXT",
        "problem_reminders": "INTEGER NOT NULL DEFAULT 0",
        "problem_resolved_at": "TEXT",
    }
    with get_conn() as conn:
        mavjud = {r[1] for r in conn.execute('PRAGMA table_info("bookings")')}
        for nom, tarif in yangi_ustunlar.items():
            if nom not in mavjud:
                conn.execute(f"ALTER TABLE bookings ADD COLUMN {nom} {tarif}")

        # Jadval ichidagi UNIQUE(room_num, booking_date, slot_idx) bekor qilingan
        # bronni ham to'sadi. Uni qisman indeksga almashtiramiz.
        jadval_sql = conn.execute(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name='bookings'"
        ).fetchone()
        if jadval_sql and "UNIQUE" in jadval_sql[0].upper():
            _rebuild_bookings(conn)

        conn.execute(
            """
            CREATE UNIQUE INDEX IF NOT EXISTS idx_bookings_active_slot
            ON bookings (room_num, booking_date, slot_idx)
            WHERE status = 'active'
            """
        )
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_bookings_user ON bookings (user_id, booking_date)"
        )
        conn.commit()


def _rebuild_bookings(conn: sqlite3.Connection) -> None:
    """UNIQUE cheklovisiz yangi jadval yaratib, ma'lumotni ko'chiradi."""
    ustunlar = [r[1] for r in conn.execute('PRAGMA table_info("bookings")')]
    royxat = ", ".join(ustunlar)
    conn.execute("ALTER TABLE bookings RENAME TO bookings_eski")
    conn.execute(
        """
        CREATE TABLE bookings (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            user_name TEXT NOT NULL,
            room_num TEXT NOT NULL,
            booking_date TEXT NOT NULL,
            slot_idx INTEGER NOT NULL,
            purpose TEXT NOT NULL,
            created_at TEXT DEFAULT CURRENT_TIMESTAMP,
            status TEXT NOT NULL DEFAULT 'active',
            cancelled_at TEXT,
            staff_notified_at TEXT,
            open_reminded_at TEXT,
            opened_at TEXT,
            opened_by INTEGER,
            feedback TEXT,
            feedback_sent_at TEXT,
            feedback_answered_at TEXT,
            problem_notified_at TEXT,
            problem_reminders INTEGER NOT NULL DEFAULT 0,
            problem_resolved_at TEXT
        )
        """
    )
    conn.execute(f"INSERT INTO bookings ({royxat}) SELECT {royxat} FROM bookings_eski")
    conn.execute("DROP TABLE bookings_eski")
    logging.info("bookings jadvali yangi sxemaga ko'chirildi.")


def import_excel_timetable(excel_path: str = EXCEL_PATH) -> tuple[int, int]:
    """Excel fayldan barcha xonalar va darslarni SQLite bazasiga yuklaydi."""
    if not os.path.exists(excel_path):
        raise FileNotFoundError(
            f"'{excel_path}' fayli topilmadi! Uni main.py bilan bitta papkaga joylang."
        )

    wb = openpyxl.load_workbook(excel_path, data_only=True)
    room_labels: dict[str, set[str]] = {}
    lesson_rows = []

    for sheet_name, sheet_label in SCHEDULE_SHEETS:
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]

        col_map: dict[int, tuple[str, int, str]] = {}
        current_day = None
        for c in range(2, ws.max_column + 1):
            d_val = ws.cell(1, c).value
            if d_val is not None and str(d_val).strip():
                current_day = str(d_val).strip()
            t_val = ws.cell(2, c).value
            if current_day in DAYS_EN_TO_UZ and t_val is not None and str(t_val).strip():
                t_str = str(t_val).strip()
                m_slot = re.match(r"^(\d+)\.", t_str)
                slot_idx = int(m_slot.group(1)) if m_slot else 0
                if 1 <= slot_idx <= 8:
                    col_map[c] = (current_day, slot_idx, TIME_SLOTS[slot_idx - 1])

        for r in range(3, ws.max_row + 1, 4):
            grp_val = ws.cell(r, 1).value
            if grp_val is None or not str(grp_val).strip():
                continue
            group_name = str(grp_val).strip()

            for c, (day_en, slot_idx, time_slot) in col_map.items():
                subj_val = ws.cell(r, c).value
                if subj_val is None or not str(subj_val).strip():
                    continue
                room_val = ws.cell(r + 2, c).value
                if room_val is None or not str(room_val).strip():
                    continue

                teacher_val = ws.cell(r + 1, c).value
                merged_val = ws.cell(r + 3, c).value

                subject = str(subj_val).strip()
                teacher = str(teacher_val).strip() if teacher_val is not None else ""
                room_raw = str(room_val).strip()
                room_num = normalize_room_num(room_raw)
                groups_merged = (
                    str(merged_val).strip() if merged_val is not None else group_name
                )

                room_labels.setdefault(room_num, set()).add(room_raw)
                lesson_rows.append(
                    (
                        sheet_label,
                        group_name,
                        day_en,
                        slot_idx,
                        time_slot,
                        room_num,
                        subject,
                        teacher,
                        groups_merged,
                    )
                )

    with get_conn() as conn:
        conn.execute("DELETE FROM rooms")
        conn.execute("DELETE FROM lessons")

        for room_num in sorted(room_labels.keys()):
            label = infer_room_label(room_num, room_labels[room_num])
            floor = int(room_num[0]) if room_num and room_num[0].isdigit() else 1
            conn.execute(
                "INSERT INTO rooms (room_num, label, floor) VALUES (?, ?, ?)",
                (room_num, label, floor),
            )

        conn.executemany(
            """
            INSERT INTO lessons (
                sheet_label, group_name, day_en, slot_idx, time_slot,
                room_num, subject, teacher, groups_merged
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            lesson_rows,
        )
        conn.commit()

    return len(room_labels), len(lesson_rows)


def ensure_data_loaded() -> None:
    init_db()
    with get_conn() as conn:
        room_count = conn.execute("SELECT COUNT(*) FROM rooms").fetchone()[0]
    if room_count == 0:
        n_rooms, n_lessons = import_excel_timetable()
        logging.info(f"Excel yuklandi: {n_rooms} ta xona, {n_lessons} ta dars qatori.")


def get_all_rooms() -> list[sqlite3.Row]:
    with get_conn() as conn:
        return conn.execute(
            "SELECT room_num, label, floor FROM rooms ORDER BY floor, room_num"
        ).fetchall()


def get_room_label(room_num: str) -> str:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT label FROM rooms WHERE room_num = ?", (room_num,)
        ).fetchone()
    return row["label"] if row else f"{room_num}-xona"


def get_room_occupancy(target_date: date, slot_idx: int) -> dict[str, dict]:
    """Ma'lum sana va par uchun band xonalarni (dars + bron) qaytaradi."""
    day_en = WEEKDAY_NAMES_EN[target_date.weekday()]
    date_str = target_date.isoformat()
    occupied: dict[str, dict] = {}

    with get_conn() as conn:
        lessons = conn.execute(
            """
            SELECT room_num, subject, teacher, groups_merged
            FROM lessons
            WHERE day_en = ? AND slot_idx = ?
            """,
            (day_en, slot_idx),
        ).fetchall()
        for l in lessons:
            rnum = l["room_num"]
            if rnum not in occupied:
                occupied[rnum] = {
                    "type": "lesson",
                    "subject": l["subject"],
                    "teacher": l["teacher"],
                    "groups": l["groups_merged"],
                }

        bookings = conn.execute(
            """
            SELECT room_num, user_name, purpose
            FROM bookings
            WHERE booking_date = ? AND slot_idx = ? AND status = 'active'
            """,
            (date_str, slot_idx),
        ).fetchall()
        for b in bookings:
            occupied[b["room_num"]] = {
                "type": "booking",
                "user_name": b["user_name"],
                "purpose": b["purpose"],
            }

    return occupied


def create_booking(
    user_id: int,
    user_name: str,
    room_num: str,
    booking_date: str,
    slot_idx: int,
    purpose: str,
) -> tuple[int | None, str]:
    """Bron yaratadi. Muvaffaqiyatli bo'lsa (bron_id, "") qaytaradi."""
    d_obj = date.fromisoformat(booking_date)
    occ = get_room_occupancy(d_obj, slot_idx)
    if room_num in occ:
        if occ[room_num]["type"] == "lesson":
            return None, "Bu vaqtda ushbu xonada dars bor!"
        return None, "Bu xona ushbu vaqtga allaqachon bron qilingan!"

    boshi, _ = slot_bounds(d_obj, slot_idx)
    if boshi <= now():
        return None, "Bu vaqt o'tib ketgan."

    try:
        with get_conn() as conn:
            cur = conn.execute(
                """
                INSERT INTO bookings (user_id, user_name, room_num, booking_date, slot_idx, purpose)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (user_id, user_name, room_num, booking_date, slot_idx, purpose),
            )
            conn.commit()
            return cur.lastrowid, ""
    except sqlite3.IntegrityError:
        return None, "Bu xona hozirgina boshqa foydalanuvchi tomonidan band qilindi."


def get_user_bookings(user_id: int, only_active: bool = False) -> list[sqlite3.Row]:
    """Foydalanuvchining bronlari. only_active=True bo'lsa faqat kelayotganlari."""
    with get_conn() as conn:
        if only_active:
            return conn.execute(
                """
                SELECT * FROM bookings
                WHERE user_id = ? AND status = 'active' AND booking_date >= ?
                ORDER BY booking_date, slot_idx
                """,
                (user_id, today().isoformat()),
            ).fetchall()
        return conn.execute(
            """
            SELECT * FROM bookings WHERE user_id = ?
            ORDER BY booking_date DESC, slot_idx DESC
            LIMIT 100
            """,
            (user_id,),
        ).fetchall()


def booking_state(b: sqlite3.Row) -> str:
    """Ko'rsatish uchun holat: active / done / cancelled."""
    if b["status"] != "active":
        return "cancelled"
    _, oxiri = slot_bounds(date.fromisoformat(b["booking_date"]), b["slot_idx"])
    return "done" if oxiri <= now() else "active"


def get_booking(booking_id: int) -> sqlite3.Row | None:
    with get_conn() as conn:
        return conn.execute(
            "SELECT * FROM bookings WHERE id = ?", (booking_id,)
        ).fetchone()


def cancel_booking(booking_id: int, user_id: int) -> tuple[bool, str]:
    """Talaba o'z bronini boshlanishidan oldin bekor qiladi."""
    b = get_booking(booking_id)
    if b is None or b["user_id"] != user_id:
        return False, "Bron topilmadi."
    if b["status"] != "active":
        return False, "Bu bron allaqachon bekor qilingan."
    boshi, _ = slot_bounds(date.fromisoformat(b["booking_date"]), b["slot_idx"])
    if boshi <= now():
        return False, "Bron vaqti boshlangan — bekor qilib bo'lmaydi."
    with get_conn() as conn:
        conn.execute(
            "UPDATE bookings SET status = 'cancelled', cancelled_at = ? WHERE id = ?",
            (now().isoformat(sep=" ", timespec="seconds"), booking_id),
        )
        conn.commit()
    return True, "Bron bekor qilindi."


def mark_opened(booking_id: int, staff_id: int) -> tuple[bool, str]:
    """Xodim «Xonani ochdim» tugmasini bosdi. Faqat bron vaqti ichida qabul qilinadi."""
    b = get_booking(booking_id)
    if b is None:
        return False, "Bron topilmadi."
    if b["opened_at"]:
        return False, "Ochilgani allaqachon qayd etilgan."
    boshi, oxiri = slot_bounds(date.fromisoformat(b["booking_date"]), b["slot_idx"])
    hozir = now()
    if hozir < boshi - timedelta(minutes=OPEN_REMINDER_MINUTES):
        return False, "Hali erta — bron vaqti boshlanmadi."
    if hozir > oxiri:
        return False, "Bron vaqti tugagan."
    with get_conn() as conn:
        conn.execute(
            "UPDATE bookings SET opened_at = ?, opened_by = ? WHERE id = ? AND opened_at IS NULL",
            (hozir.isoformat(sep=" ", timespec="seconds"), staff_id, booking_id),
        )
        conn.commit()
    kechikish = max(0, int((hozir - boshi).total_seconds() // 60))
    return True, f"Qayd etildi. Kechikish: {kechikish} daqiqa."


def save_feedback(booking_id: int, user_id: int, answer: str) -> tuple[bool, str]:
    """Talabaning «o'z vaqtida ochildimi?» javobi. Bir marta qabul qilinadi."""
    b = get_booking(booking_id)
    if b is None or b["user_id"] != user_id:
        return False, "Bron topilmadi."
    if b["feedback"]:
        return False, "Javobingiz allaqachon qabul qilingan."
    if b["feedback_sent_at"]:
        yuborilgan = datetime.fromisoformat(b["feedback_sent_at"])
        if now() - yuborilgan > timedelta(hours=FEEDBACK_ANSWER_HOURS):
            return False, "Javob muddati tugagan."
    with get_conn() as conn:
        conn.execute(
            """
            UPDATE bookings SET feedback = ?, feedback_answered_at = ?
            WHERE id = ? AND feedback IS NULL
            """,
            (answer, now().isoformat(sep=" ", timespec="seconds"), booking_id),
        )
        conn.commit()
    return True, "Javobingiz qabul qilindi."


def resolve_problem(booking_id: int) -> bool:
    with get_conn() as conn:
        cur = conn.execute(
            """
            UPDATE bookings SET problem_resolved_at = ?
            WHERE id = ? AND problem_resolved_at IS NULL
            """,
            (now().isoformat(sep=" ", timespec="seconds"), booking_id),
        )
        conn.commit()
        return cur.rowcount > 0


def get_statistics() -> dict:
    """Administrator uchun xizmat sifati statistikasi."""
    with get_conn() as conn:
        umumiy = conn.execute(
            """
            SELECT
                COUNT(*) AS jami,
                SUM(CASE WHEN status = 'active' THEN 1 ELSE 0 END) AS faol,
                SUM(CASE WHEN status = 'cancelled' THEN 1 ELSE 0 END) AS bekor
            FROM bookings
            """
        ).fetchone()
        sorov = conn.execute(
            """
            SELECT
                COUNT(*) AS sorovlar,
                SUM(CASE WHEN feedback = 'YES' THEN 1 ELSE 0 END) AS ha,
                SUM(CASE WHEN feedback = 'NO' THEN 1 ELSE 0 END) AS yoq,
                SUM(CASE WHEN feedback IS NULL THEN 1 ELSE 0 END) AS javobsiz
            FROM bookings WHERE feedback_sent_at IS NOT NULL
            """
        ).fetchone()
        xodimlar = conn.execute(
            """
            SELECT b.opened_by AS user_id, u.first_name, u.last_name,
                   COUNT(*) AS ochgan,
                   SUM(CASE WHEN b.feedback = 'NO' THEN 1 ELSE 0 END) AS shikoyat
            FROM bookings b LEFT JOIN users u ON u.user_id = b.opened_by
            WHERE b.opened_by IS NOT NULL
            GROUP BY b.opened_by
            ORDER BY ochgan DESC
            """
        ).fetchall()
        qayd_etilmagan = conn.execute(
            """
            SELECT COUNT(*) FROM bookings
            WHERE status = 'active' AND feedback_sent_at IS NOT NULL AND opened_at IS NULL
            """
        ).fetchone()[0]
        ochiq = conn.execute(
            """
            SELECT COUNT(*) FROM bookings
            WHERE feedback = 'NO' AND problem_resolved_at IS NULL
            """
        ).fetchone()[0]
    return {
        "umumiy": umumiy,
        "sorov": sorov,
        "xodimlar": xodimlar,
        "qayd_etilmagan": qayd_etilmagan,
        "ochiq_murojaat": ochiq,
    }




# ---------- Foydalanuvchilar va xodimlar ----------
def get_user(user_id: int) -> sqlite3.Row | None:
    with get_conn() as conn:
        return conn.execute(
            "SELECT * FROM users WHERE user_id = ?", (user_id,)
        ).fetchone()


def is_registered(user_id: int) -> bool:
    return get_user(user_id) is not None


def save_user(user_id: int, first_name: str, last_name: str, group_name: str | None) -> None:
    with get_conn() as conn:
        conn.execute(
            """
            INSERT INTO users (user_id, first_name, last_name, group_name)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(user_id) DO UPDATE SET
                first_name = excluded.first_name,
                last_name = excluded.last_name,
                group_name = excluded.group_name
            """,
            (user_id, first_name, last_name, group_name),
        )
        conn.commit()


def user_display_name(user_id: int, fallback: str = "Foydalanuvchi") -> str:
    u = get_user(user_id)
    if u is None:
        return fallback
    ism = f"{u['first_name']} {u['last_name']}".strip()
    return f"{ism} ({u['group_name']})" if u["group_name"] else ism


def is_admin(user_id: int) -> bool:
    if user_id in ADMIN_IDS:
        return True
    u = get_user(user_id)
    return u is not None and u["role"] == "admin"


def is_staff(user_id: int) -> bool:
    with get_conn() as conn:
        return conn.execute(
            "SELECT 1 FROM staff WHERE user_id = ? LIMIT 1", (user_id,)
        ).fetchone() is not None


def add_staff(user_id: int, floor: int | None) -> bool:
    """Xodimni biriktiradi. Allaqachon biriktirilgan bo'lsa False."""
    try:
        with get_conn() as conn:
            conn.execute(
                "INSERT INTO staff (user_id, floor) VALUES (?, ?)", (user_id, floor)
            )
            conn.execute(
                "UPDATE users SET role = 'staff' WHERE user_id = ? AND role = 'student'",
                (user_id,),
            )
            conn.commit()
        return True
    except sqlite3.IntegrityError:
        return False


def remove_staff(staff_id: int) -> bool:
    with get_conn() as conn:
        cur = conn.execute("DELETE FROM staff WHERE id = ?", (staff_id,))
        conn.commit()
        return cur.rowcount > 0


def get_staff_list() -> list[sqlite3.Row]:
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT s.id, s.user_id, s.floor, u.first_name, u.last_name
            FROM staff s LEFT JOIN users u ON u.user_id = s.user_id
            ORDER BY s.floor IS NULL DESC, s.floor, s.id
            """
        ).fetchall()


def room_floor(room_num: str) -> int | None:
    with get_conn() as conn:
        row = conn.execute(
            "SELECT floor FROM rooms WHERE room_num = ?", (room_num,)
        ).fetchone()
    return row["floor"] if row else None


def responsible_staff(room_num: str) -> list[int]:
    """Xona uchun mas'ul xodimlarning Telegram ID lari.

    Avval shu qavat mas'uli, bo'lmasa butun bino mas'uli (floor IS NULL).
    Hech kim biriktirilmagan bo'lsa — bo'sh ro'yxat (xabar administratorga boradi).
    """
    qavat = room_floor(room_num)
    with get_conn() as conn:
        qatorlar = conn.execute(
            "SELECT user_id FROM staff WHERE floor = ?", (qavat,)
        ).fetchall()
        if not qatorlar:
            qatorlar = conn.execute(
                "SELECT user_id FROM staff WHERE floor IS NULL"
            ).fetchall()
    return [r["user_id"] for r in qatorlar]


def notify_targets(room_num: str) -> list[int]:
    """Xabar yuboriladigan manzillar: mas'ul xodim, bo'lmasa administratorlar."""
    kimga = responsible_staff(room_num)
    return kimga if kimga else sorted(ADMIN_IDS)


def get_groups_by_sheet(sheet_label: str) -> list[str]:
    with get_conn() as conn:
        rows = conn.execute(
            """
            SELECT DISTINCT group_name
            FROM lessons
            WHERE sheet_label = ?
            ORDER BY group_name
            """,
            (sheet_label,),
        ).fetchall()
    return [r["group_name"] for r in rows]


def get_group_lessons(sheet_label: str, group_name: str, day_en: str) -> list[sqlite3.Row]:
    with get_conn() as conn:
        return conn.execute(
            """
            SELECT slot_idx, time_slot, room_num, subject, teacher
            FROM lessons
            WHERE sheet_label = ? AND group_name = ? AND day_en = ?
            ORDER BY slot_idx
            """,
            (sheet_label, group_name, day_en),
        ).fetchall()


# =========================
# FSM HOLATLARI
# =========================
class BookingState(StatesGroup):
    waiting_purpose = State()


class RegistrationState(StatesGroup):
    first_name = State()
    last_name = State()
    group_manual = State()


class AdminState(StatesGroup):
    staff_input = State()


# =========================
# YORDAMCHI FUNKSIYALAR
# =========================
def format_date_uz(d: date) -> str:
    day_uz = DAYS_EN_TO_UZ[WEEKDAY_NAMES_EN[d.weekday()]]
    return f"{d.day}-{MONTHS_UZ[d.month]} ({day_uz})"


def main_menu_keyboard(user_id: int | None = None) -> InlineKeyboardMarkup:
    boshqaruv = []
    if user_id is not None and (is_admin(user_id) or is_staff(user_id)):
        boshqaruv = [
            [
                InlineKeyboardButton(
                    text="🛠 Boshqaruv" if is_admin(user_id) else "🧰 Xodim paneli",
                    callback_data="manage",
                )
            ]
        ]
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🏢 Xonalarni ko‘rish", callback_data="rooms"
                ),
                InlineKeyboardButton(
                    text="🗓️ Mening dars jadvalim", callback_data="schedule"
                ),
            ],
            [
                InlineKeyboardButton(
                    text="🔑 Xona bron qilish", callback_data="book_room"
                ),
                InlineKeyboardButton(
                    text="📋 Mening bronlarim", callback_data="my_bookings"
                ),
            ],
            [
                InlineKeyboardButton(text="🆘 Yordam", callback_data="help"),
            ],
            *boshqaruv,
        ]
    )


def reg_cancel_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="❌ Bekor qilish", callback_data="reg|cancel")]
        ]
    )


def reg_courses_keyboard() -> InlineKeyboardMarkup:
    """Ro'yxatdan o'tishda kurs tanlash."""
    rows = []
    for idx, (_, sheet_label) in enumerate(SCHEDULE_SHEETS):
        if get_groups_by_sheet(sheet_label):
            rows.append(
                [InlineKeyboardButton(text=f"📘 {sheet_label}", callback_data=f"reg|c|{idx}")]
            )
    rows.append(
        [InlineKeyboardButton(text="✍️ Guruhim ro'yxatda yo'q", callback_data="reg|manual")]
    )
    rows.append([InlineKeyboardButton(text="❌ Bekor qilish", callback_data="reg|cancel")])
    return InlineKeyboardMarkup(inline_keyboard=rows)


REG_GROUPS_PER_PAGE = 10


def reg_groups_keyboard(course_idx: int, page: int) -> tuple[InlineKeyboardMarkup, int, int]:
    sheet_label = SCHEDULE_SHEETS[course_idx][1]
    guruhlar = get_groups_by_sheet(sheet_label)
    sahifalar = max(1, (len(guruhlar) + REG_GROUPS_PER_PAGE - 1) // REG_GROUPS_PER_PAGE)
    page = max(0, min(page, sahifalar - 1))
    boshi = page * REG_GROUPS_PER_PAGE
    rows = [
        [InlineKeyboardButton(text=f"👥 {g}", callback_data=f"reg|g|{g}")]
        for g in guruhlar[boshi:boshi + REG_GROUPS_PER_PAGE]
    ]
    sahifa = []
    if page > 0:
        sahifa.append(
            InlineKeyboardButton(text="⬅️ Oldingi", callback_data=f"reg|c|{course_idx}|{page - 1}")
        )
    if page + 1 < sahifalar:
        sahifa.append(
            InlineKeyboardButton(text="Keyingi ➡️", callback_data=f"reg|c|{course_idx}|{page + 1}")
        )
    if sahifa:
        rows.append(sahifa)
    rows.append([InlineKeyboardButton(text="🔙 Kursni o'zgartirish", callback_data="reg|courses")])
    return InlineKeyboardMarkup(inline_keyboard=rows), page, sahifalar


def back_to_menu_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🔙 Asosiy menyu", callback_data="main_menu")]
        ]
    )


async def safe_edit(
    callback: CallbackQuery,
    text: str,
    reply_markup: InlineKeyboardMarkup | None = None,
) -> None:
    try:
        await callback.message.edit_text(text=text, reply_markup=reply_markup)
    except TelegramBadRequest:
        pass


def dates_keyboard(prefix: str, back_cb: str = "main_menu") -> InlineKeyboardMarkup:
    bugun = today()
    buttons = []
    for offset in range(7):
        d = bugun + timedelta(days=offset)
        if offset == 0:
            label = f"Bugun — {format_date_uz(d)}"
        elif offset == 1:
            label = f"Ertaga — {format_date_uz(d)}"
        else:
            label = format_date_uz(d)
        buttons.append(
            [InlineKeyboardButton(text=f"📅 {label}", callback_data=f"{prefix}|{d.isoformat()}")]
        )
    buttons.append([InlineKeyboardButton(text="🔙 Orqaga", callback_data=back_cb)])
    return InlineKeyboardMarkup(inline_keyboard=buttons)


def slots_keyboard(prefix: str, date_str: str, back_cb: str) -> InlineKeyboardMarkup:
    buttons = []
    row = []
    for idx, short_time in SLOT_SHORT.items():
        row.append(
            InlineKeyboardButton(
                text=f"{idx}. {short_time}",
                callback_data=f"{prefix}|{date_str}|{idx}",
            )
        )
        if len(row) == 2:
            buttons.append(row)
            row = []
    if row:
        buttons.append(row)
    buttons.append([InlineKeyboardButton(text="🔙 Orqaga", callback_data=back_cb)])
    return InlineKeyboardMarkup(inline_keyboard=buttons)


# =========================
# HANDLERLAR
# =========================
dp = Dispatcher(storage=MemoryStorage())


def welcome_for(user_id: int) -> str:
    """Bosh sahifa matni. Ro'yxatdan o'tgan bo'lsa — ism bilan salomlashadi."""
    u = get_user(user_id)
    if u is None:
        return WELCOME_TEXT
    return WELCOME_TEXT.replace(
        "Assalomu alaykum! 👋",
        f"Assalomu alaykum, <b>{html.escape(u['first_name'])}</b>! 👋",
        1,
    )


async def show_main_menu(message: Message, user_id: int) -> None:
    """Bosh menyuni yangi xabar sifatida yuboradi.

    user_id alohida uzatiladi: callback ichida message.from_user — bot,
    foydalanuvchi emas.
    """
    await message.answer(
        text=welcome_for(user_id),
        reply_markup=main_menu_keyboard(user_id),
    )


# ---------- 0. RO'YXATDAN O'TISH ----------
@dp.message(CommandStart())
async def cmd_start(message: Message, state: FSMContext):
    await state.clear()
    if is_registered(message.from_user.id):
        await show_main_menu(message, message.from_user.id)
        return
    await state.set_state(RegistrationState.first_name)
    await message.answer(
        "Assalomu alaykum! 👋\n\n"
        "<b>PDPUniRoom botiga xush kelibsiz!</b>\n\n"
        "Xona bron qilishdan oldin qisqa ro'yxatdan o'tamiz.\n\n"
        "<b>1/3 — Ismingiz</b>\n"
        "Ismingizni yozib yuboring:",
        reply_markup=reg_cancel_keyboard(),
    )


@dp.message(RegistrationState.first_name, F.text)
async def reg_first_name(message: Message, state: FSMContext):
    ism = message.text.strip()
    if not 1 <= len(ism) <= 50:
        await message.answer("Ism 1–50 ta belgi bo'lsin. Qayta yozing:")
        return
    await state.update_data(first_name=ism)
    await state.set_state(RegistrationState.last_name)
    await message.answer(
        f"Rahmat, <b>{html.escape(ism)}</b>!\n\n"
        "<b>2/3 — Familiyangiz</b>\n"
        "Familiyangizni yozib yuboring:",
        reply_markup=reg_cancel_keyboard(),
    )


@dp.message(RegistrationState.last_name, F.text)
async def reg_last_name(message: Message, state: FSMContext):
    familiya = message.text.strip()
    if not 1 <= len(familiya) <= 50:
        await message.answer("Familiya 1–50 ta belgi bo'lsin. Qayta yozing:")
        return
    await state.update_data(last_name=familiya)
    await state.set_state(None)
    await message.answer(
        "<b>3/3 — Guruhingiz</b>\n"
        "Avval kursni tanlang:",
        reply_markup=reg_courses_keyboard(),
    )


@dp.message(RegistrationState.group_manual, F.text)
async def reg_group_manual(message: Message, state: FSMContext):
    guruh = message.text.strip()
    if not 1 <= len(guruh) <= 50:
        await message.answer("Guruh nomi 1–50 ta belgi bo'lsin. Qayta yozing:")
        return
    await finish_registration(message, state, guruh, message.from_user.id)


async def finish_registration(
    message: Message, state: FSMContext, guruh: str | None, user_id: int
) -> None:
    data = await state.get_data()
    ism = data.get("first_name", "").strip()
    familiya = data.get("last_name", "").strip()
    if not ism or not familiya:
        await state.clear()
        await message.answer(
            "Ro'yxatdan o'tish uzilib qoldi. /start bosib qaytadan boshlang."
        )
        return
    save_user(user_id, ism, familiya, guruh)
    await state.clear()
    await message.answer(
        "✅ <b>Ro'yxatdan o'tdingiz!</b>\n\n"
        f"👤 {html.escape(ism)} {html.escape(familiya)}\n"
        + (f"👥 Guruh: <b>{html.escape(guruh)}</b>\n" if guruh else "")
        + "\nEndi xona bron qilishingiz mumkin."
    )
    await show_main_menu(message, user_id)


@dp.callback_query(F.data.startswith("reg|"))
async def reg_navigation(callback: CallbackQuery, state: FSMContext):
    await callback.answer()
    bolaklar = callback.data.split("|", 2)
    amal = bolaklar[1]

    if amal == "cancel":
        await state.clear()
        await safe_edit(
            callback,
            "Ro'yxatdan o'tish bekor qilindi.\n/start bosib qaytadan boshlashingiz mumkin.",
        )
        return

    if amal == "courses":
        await safe_edit(callback, "<b>3/3 — Guruhingiz</b>\nAvval kursni tanlang:", reg_courses_keyboard())
        return

    if amal == "manual":
        await state.set_state(RegistrationState.group_manual)
        await safe_edit(
            callback,
            "<b>3/3 — Guruhingiz</b>\nGuruhingiz nomini yozib yuboring "
            "(masalan: <code>26-201 (UZ)</code>):",
            reg_cancel_keyboard(),
        )
        return

    if amal == "c":
        qism = bolaklar[2].split("|")
        course_idx = int(qism[0])
        page = int(qism[1]) if len(qism) > 1 else 0
        if not 0 <= course_idx < len(SCHEDULE_SHEETS):
            return
        kb, page, sahifalar = reg_groups_keyboard(course_idx, page)
        sheet_label = SCHEDULE_SHEETS[course_idx][1]
        sarlavha = f"{sheet_label} · {page + 1}/{sahifalar}" if sahifalar > 1 else sheet_label
        await safe_edit(callback, f"<b>{sarlavha}</b>\nGuruhingizni tanlang:", kb)
        return

    if amal == "g":
        await finish_registration(
            callback.message, state, bolaklar[2], callback.from_user.id
        )
        return


@dp.message(Command("cancel"))
async def cmd_cancel(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "Amal bekor qilindi.",
        reply_markup=main_menu_keyboard(message.from_user.id),
    )


@dp.message(Command("reload"))
async def cmd_reload(message: Message):
    """Excel fayl yangilanganda qayta yuklash (faqat administrator)."""
    if ADMIN_IDS and not is_admin(message.from_user.id):
        await message.answer("Bu buyruq faqat administrator uchun.")
        return
    try:
        n_rooms, n_lessons = import_excel_timetable()
        await message.answer(
            f"✅ Dars jadvali yangilandi!\n"
            f"🏢 Xonalar: <b>{n_rooms} ta</b>\n"
            f"📚 Dars yozuvlari: <b>{n_lessons} ta</b>"
        )
    except Exception as exc:
        await message.answer(f"❌ Xatolik: {html.escape(str(exc))}")


@dp.callback_query(F.data == "main_menu")
async def go_main_menu(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await callback.answer()
    await safe_edit(callback, welcome_for(callback.from_user.id), main_menu_keyboard(callback.from_user.id))


# ---------- 1. XONALARNI KO'RISH (BO'SH / BAND) ----------
@dp.callback_query(F.data == "rooms")
async def rooms_choose_date(callback: CallbackQuery):
    await callback.answer()
    await safe_edit(
        callback,
        "<b>🏢 Bo‘sh xonalarni ko‘rish</b>\n\n"
        "Darsi yo‘q, bo‘sh xonalarni ko‘rsataman.\n\nSanani tanlang:",
        dates_keyboard("rdate", "main_menu"),
    )


@dp.callback_query(F.data.startswith("rdate|"))
async def rooms_choose_slot(callback: CallbackQuery):
    await callback.answer()
    date_str = callback.data.split("|", 1)[1]
    d_obj = date.fromisoformat(date_str)
    await safe_edit(
        callback,
        f"<b>🏢 Xonalar holati</b>\n📅 Sana: <b>{format_date_uz(d_obj)}</b>\n\n"
        "Par (vaqt oralig‘i) ni tanlang:",
        slots_keyboard("rslot", date_str, "rooms"),
    )


@dp.callback_query(F.data.startswith("rslot|"))
async def rooms_show_status(callback: CallbackQuery):
    """Tanlangan sana va par uchun FAQAT bo'sh xonalarni ko'rsatadi.

    Darsi bor yoki bron qilingan xonalar ro'yxatda umuman chiqmaydi — talabaga
    faqat haqiqatan band qilsa bo'ladigan xonalar kerak.
    """
    await callback.answer()
    _, date_str, slot_str = callback.data.split("|")
    slot_idx = int(slot_str)
    d_obj = date.fromisoformat(date_str)

    all_rooms = get_all_rooms()
    occupied = get_room_occupancy(d_obj, slot_idx)
    free_rooms = [r for r in all_rooms if r["room_num"] not in occupied]

    boshi_vaqt, _ = slot_bounds(d_obj, slot_idx)
    otgan = boshi_vaqt <= now()

    sarlavha = (
        "<b>🟢 Bo‘sh xonalar</b>\n"
        f"📅 {format_date_uz(d_obj)}\n"
        f"⏰ {TIME_SLOTS[slot_idx - 1]}\n"
    )

    if not free_rooms:
        matn = (
            sarlavha
            + "\n😔 Bu vaqtda bo‘sh xona qolmagan.\n"
            "Boshqa par yoki boshqa kunni tanlab ko‘ring."
        )
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="⏰ Boshqa par", callback_data=f"rdate|{date_str}")],
                [InlineKeyboardButton(text="📅 Boshqa kun", callback_data="rooms")],
                [InlineKeyboardButton(text="🏠 Asosiy menyu", callback_data="main_menu")],
            ]
        )
        await safe_edit(callback, matn, kb)
        return

    # Qavatlar bo'yicha guruhlab chiqaramiz — talaba qayerga borishini biladi
    qavatlar: dict[int, list[str]] = {}
    for r in free_rooms:
        qavatlar.setdefault(r["floor"], []).append(r["label"])

    qatorlar = [
        sarlavha,
        f"{len(all_rooms)} xonadan <b>{len(free_rooms)} tasi bo‘sh</b>:\n",
    ]
    for qavat in sorted(qavatlar):
        xonalar = ", ".join(qavatlar[qavat])
        qatorlar.append(f"<b>{qavat}-qavat</b> — {xonalar}")

    if otgan:
        qatorlar.append(
            "\n⚠️ Bu vaqt o‘tib ketgan — bron qilib bo‘lmaydi, "
            "faqat ma’lumot uchun ko‘rsatilyapti."
        )
    else:
        qatorlar.append("\nBron qilish uchun xonani tanlang:")

    buttons: list[list[InlineKeyboardButton]] = []
    if not otgan:
        row: list[InlineKeyboardButton] = []
        for r in free_rooms:
            row.append(
                InlineKeyboardButton(
                    text=f"🔑 {r['label']}",
                    callback_data=f"broom|{date_str}|{slot_idx}|{r['room_num']}",
                )
            )
            if len(row) == 2:
                buttons.append(row)
                row = []
        if row:
            buttons.append(row)

    buttons.append(
        [
            InlineKeyboardButton(text="⏰ Boshqa par", callback_data=f"rdate|{date_str}"),
            InlineKeyboardButton(text="📅 Boshqa kun", callback_data="rooms"),
        ]
    )
    buttons.append([InlineKeyboardButton(text="🏠 Asosiy menyu", callback_data="main_menu")])

    await safe_edit(
        callback,
        "\n".join(qatorlar),
        InlineKeyboardMarkup(inline_keyboard=buttons),
    )


# ---------- 2. DARS JADVALI ----------
@dp.callback_query(F.data == "schedule")
async def schedule_choose_course(callback: CallbackQuery):
    await callback.answer()
    buttons = []
    row = []
    for _, sheet_label in SCHEDULE_SHEETS:
        row.append(
            InlineKeyboardButton(text=sheet_label, callback_data=f"scourse|{sheet_label}")
        )
        if len(row) == 2:
            buttons.append(row)
            row = []
    if row:
        buttons.append(row)
    buttons.append([InlineKeyboardButton(text="🔙 Asosiy menyu", callback_data="main_menu")])

    await safe_edit(
        callback,
        "<b>🗓️ Dars jadvali</b>\n\nKursni tanlang:",
        InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("scourse|"))
async def schedule_choose_group(callback: CallbackQuery):
    await callback.answer()
    sheet_label = callback.data.split("|", 1)[1]
    groups = get_groups_by_sheet(sheet_label)

    if not groups:
        await safe_edit(callback, "Guruhlar topilmadi.", back_to_menu_keyboard())
        return

    buttons = []
    row = []
    for idx, g in enumerate(groups):
        row.append(
            InlineKeyboardButton(
                text=g,
                callback_data=f"sgrp|{sheet_label}|{idx}",
            )
        )
        if len(row) == 2:
            buttons.append(row)
            row = []
    if row:
        buttons.append(row)
    buttons.append([InlineKeyboardButton(text="🔙 Kurslar", callback_data="schedule")])

    await safe_edit(
        callback,
        f"<b>🗓️ {sheet_label}</b>\n\nGuruhni tanlang:",
        InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("sgrp|"))
async def schedule_choose_day(callback: CallbackQuery):
    await callback.answer()
    _, sheet_label, grp_idx_str = callback.data.split("|")
    grp_idx = int(grp_idx_str)
    groups = get_groups_by_sheet(sheet_label)
    if grp_idx >= len(groups):
        await safe_edit(callback, "Guruh topilmadi.", back_to_menu_keyboard())
        return
    group_name = groups[grp_idx]
    today_en = WEEKDAY_NAMES_EN[today().weekday()]

    buttons = [
        [
            InlineKeyboardButton(
                text=f"📅 Bugun ({DAYS_EN_TO_UZ[today_en]})",
                callback_data=f"sday|{sheet_label}|{grp_idx}|{today_en}",
            )
        ]
    ]
    row = []
    for d_en in DAYS_ORDER:
        row.append(
            InlineKeyboardButton(
                text=DAYS_EN_TO_UZ[d_en],
                callback_data=f"sday|{sheet_label}|{grp_idx}|{d_en}",
            )
        )
        if len(row) == 2:
            buttons.append(row)
            row = []
    if row:
        buttons.append(row)
    buttons.append(
        [InlineKeyboardButton(text="🔙 Guruhlar", callback_data=f"scourse|{sheet_label}")]
    )

    await safe_edit(
        callback,
        f"<b>🗓️ {group_name}</b> ({sheet_label})\n\nHafta kunini tanlang:",
        InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("sday|"))
async def schedule_show_lessons(callback: CallbackQuery):
    await callback.answer()
    _, sheet_label, grp_idx_str, day_en = callback.data.split("|")
    grp_idx = int(grp_idx_str)
    groups = get_groups_by_sheet(sheet_label)
    if grp_idx >= len(groups):
        await safe_edit(callback, "Guruh topilmadi.", back_to_menu_keyboard())
        return
    group_name = groups[grp_idx]
    lessons = get_group_lessons(sheet_label, group_name, day_en)
    day_uz = DAYS_EN_TO_UZ[day_en]

    if not lessons:
        text = f"<b>🗓️ {group_name} — {day_uz}</b>\n\nBu kuni dars yo‘q. 🎉"
    else:
        lines = [f"<b>🗓️ {group_name} — {day_uz}</b>\n"]
        for l in lessons:
            subj = html.escape(l["subject"])
            teacher = html.escape(l["teacher"])
            rlabel = get_room_label(l["room_num"])
            t_line = f" | 👤 {teacher}" if teacher else ""
            lines.append(
                f"⏰ <b>{l['time_slot']}</b>\n"
                f"   📘 {subj}\n"
                f"   🏢 <b>{rlabel}</b>{t_line}"
            )
        text = "\n\n".join(lines)

    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [
                InlineKeyboardButton(
                    text="🔙 Boshqa kun", callback_data=f"sgrp|{sheet_label}|{grp_idx}"
                ),
                InlineKeyboardButton(text="🏠 Menyu", callback_data="main_menu"),
            ]
        ]
    )
    await safe_edit(callback, text, kb)


# ---------- 3. XONA BRON QILISH ----------
@dp.callback_query(F.data == "book_room")
async def book_choose_date(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await callback.answer()
    if not is_registered(callback.from_user.id):
        await safe_edit(
            callback,
            "Bron qilish uchun avval ro'yxatdan o'tish kerak.\n"
            "<b>/start</b> bosing — uch qadamda tugaydi.",
        )
        return
    await safe_edit(
        callback,
        "<b>🔑 Xona bron qilish</b>\n\n1-qadam: Sanani tanlang:",
        dates_keyboard("bdate", "main_menu"),
    )


@dp.callback_query(F.data.startswith("bdate|"))
async def book_choose_slot(callback: CallbackQuery):
    await callback.answer()
    date_str = callback.data.split("|", 1)[1]
    d_obj = date.fromisoformat(date_str)
    await safe_edit(
        callback,
        f"<b>🔑 Xona bron qilish</b>\n📅 Sana: <b>{format_date_uz(d_obj)}</b>\n\n"
        "2-qadam: Vaqt oralig‘ini tanlang:",
        slots_keyboard("bslot", date_str, "book_room"),
    )


@dp.callback_query(F.data.startswith("bslot|"))
async def book_choose_free_room(callback: CallbackQuery):
    await callback.answer()
    _, date_str, slot_str = callback.data.split("|")
    slot_idx = int(slot_str)
    d_obj = date.fromisoformat(date_str)

    all_rooms = get_all_rooms()
    occupied = get_room_occupancy(d_obj, slot_idx)
    free_rooms = [r for r in all_rooms if r["room_num"] not in occupied]

    if not free_rooms:
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="🔙 Boshqa par tanlash", callback_data=f"bdate|{date_str}")],
                [InlineKeyboardButton(text="🏠 Asosiy menyu", callback_data="main_menu")],
            ]
        )
        await safe_edit(
            callback,
            f"😔 <b>{format_date_uz(d_obj)}</b>, <b>{TIME_SLOTS[slot_idx - 1]}</b> da "
            "barcha xonalar band.",
            kb,
        )
        return

    buttons = []
    row = []
    for r in free_rooms:
        row.append(
            InlineKeyboardButton(
                text=f"🟢 {r['label']}",
                callback_data=f"broom|{date_str}|{slot_idx}|{r['room_num']}",
            )
        )
        if len(row) == 2:
            buttons.append(row)
            row = []
    if row:
        buttons.append(row)
    buttons.append(
        [InlineKeyboardButton(text="🔙 Orqaga", callback_data=f"bdate|{date_str}")]
    )

    await safe_edit(
        callback,
        f"<b>🔑 Xona bron qilish</b>\n"
        f"📅 {format_date_uz(d_obj)} | ⏰ <b>{TIME_SLOTS[slot_idx - 1]}</b>\n\n"
        f"3-qadam: Bo‘sh xonani tanlang (<b>{len(free_rooms)} ta</b> bo‘sh):",
        InlineKeyboardMarkup(inline_keyboard=buttons),
    )


@dp.callback_query(F.data.startswith("broom|"))
async def book_ask_purpose(callback: CallbackQuery, state: FSMContext):
    await callback.answer()
    if not is_registered(callback.from_user.id):
        await safe_edit(
            callback,
            "Bron qilish uchun avval ro'yxatdan o'tish kerak.\n"
            "<b>/start</b> bosing — uch qadamda tugaydi.",
        )
        return
    _, date_str, slot_str, room_num = callback.data.split("|")
    slot_idx = int(slot_str)
    d_obj = date.fromisoformat(date_str)
    rlabel = get_room_label(room_num)

    await state.update_data(
        booking_date=date_str,
        slot_idx=slot_idx,
        room_num=room_num,
        room_label=rlabel,
    )
    await state.set_state(BookingState.waiting_purpose)

    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="❌ Bekor qilish", callback_data="main_menu")]
        ]
    )
    await safe_edit(
        callback,
        f"<b>🔑 Xona bron qilish</b>\n"
        f"🏢 Xona: <b>{rlabel}</b>\n"
        f"📅 Sana: <b>{format_date_uz(d_obj)}</b>\n"
        f"⏰ Vaqt: <b>{TIME_SLOTS[slot_idx - 1]}</b>\n\n"
        "4-qadam: Bron qilish maqsadini yozib yuboring\n"
        "<i>(Masalan: Guruh yig‘ilishi, seminar, loyiha muhokamasi)</i>:",
        kb,
    )


@dp.message(BookingState.waiting_purpose, F.text)
async def book_save(message: Message, state: FSMContext):
    purpose = message.text.strip()
    if not purpose or len(purpose) > 200:
        await message.answer("Iltimos, maqsadni 1 dan 200 ta belgigacha qilib yozing.")
        return

    data = await state.get_data()
    user_name = user_display_name(
        message.from_user.id, message.from_user.full_name or "Foydalanuvchi"
    )

    booking_id, err_msg = create_booking(
        user_id=message.from_user.id,
        user_name=user_name,
        room_num=data["room_num"],
        booking_date=data["booking_date"],
        slot_idx=data["slot_idx"],
        purpose=purpose,
    )
    await state.clear()

    if booking_id is None:
        await message.answer(
            f"😔 {err_msg}\nIltimos, boshqa xona yoki vaqt tanlang.",
            reply_markup=main_menu_keyboard(message.from_user.id),
        )
        return

    d_obj = date.fromisoformat(data["booking_date"])
    yetkazildi = await notify_staff_new_booking(message.bot, booking_id)
    chek = (
        "✅ <b>Xona muvaffaqiyatli bron qilindi!</b>\n\n"
        f"🏢 Xona: <b>{data['room_label']}</b>\n"
        f"📅 Sana: <b>{format_date_uz(d_obj)}</b>\n"
        f"⏰ Vaqt: <b>{TIME_SLOTS[data['slot_idx'] - 1]}</b>\n"
        f"📝 Maqsad: <i>{html.escape(purpose)}</i>\n"
        f"🔖 Bron raqami: <b>#{booking_id}</b>"
    )
    boshi_vaqt, _ = slot_bounds(d_obj, data["slot_idx"])
    sorov_vaqti = (boshi_vaqt + timedelta(minutes=FEEDBACK_DELAY_MINUTES)).strftime("%H:%M")
    if yetkazildi:
        chek += (
            "\n\nMas'ul xodimga xabar yuborildi — u xonani o'z vaqtida ochadi. "
            f"<b>{sorov_vaqti}</b> da sizdan xona vaqtida ochib berilgani haqida so'raymiz."
        )
    else:
        chek += (
            "\n\n⚠️ Mas'ul xodim biriktirilmagan — xona ochilishi kafolatlanmaydi. "
            "Administrator bilan bog'laning.\n"
            f"<b>{sorov_vaqti}</b> da sizdan xona vaqtida ochib berilgani haqida so'raymiz."
        )
    await message.answer(chek, reply_markup=main_menu_keyboard(message.from_user.id))


@dp.message(BookingState.waiting_purpose)
async def book_purpose_invalid(message: Message):
    await message.answer("Iltimos, bron qilish maqsadini matn ko‘rinishida yuboring.")


# =========================
# XODIM NAZORATI: xabar, eslatma, fikr so'rovi
# =========================
def booking_summary(b: sqlite3.Row) -> str:
    d_obj = date.fromisoformat(b["booking_date"])
    return (
        f"🏢 Xona: <b>{get_room_label(b['room_num'])}</b>\n"
        f"📅 Sana: <b>{format_date_uz(d_obj)}</b>\n"
        f"⏰ Vaqt: <b>{TIME_SLOTS[b['slot_idx'] - 1]}</b>\n"
        f"👤 Talaba: <b>{html.escape(b['user_name'])}</b>\n"
        f"📝 Maqsad: <i>{html.escape(b['purpose'])}</i>"
    )


async def send_to(bot: Bot, user_ids: list[int], text: str, kb=None) -> int:
    """Ro'yxatdagi har bir manzilga yuboradi. Nechtasiga yetib borgani qaytadi."""
    yetdi = 0
    for uid in user_ids:
        try:
            await bot.send_message(uid, text, reply_markup=kb)
            yetdi += 1
        except Exception as exc:  # bloklagan, chat ochmagan va h.k.
            logging.warning("Xabar %s ga yetmadi: %s", uid, exc)
    return yetdi


def open_keyboard(booking_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🔓 Xonani ochdim", callback_data=f"opened|{booking_id}")]
        ]
    )


def feedback_keyboard(booking_id: int) -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="✅ Ha, ochib berildi", callback_data=f"fb|{booking_id}|YES")],
            [InlineKeyboardButton(text="❌ Yo'q, ochilmadi", callback_data=f"fb|{booking_id}|NO")],
        ]
    )


def problem_keyboard(booking_id: int, can_open: bool) -> InlineKeyboardMarkup:
    rows = []
    if can_open:
        rows.append(
            [InlineKeyboardButton(text="🔓 Xonani ochdim", callback_data=f"opened|{booking_id}")]
        )
    rows.append(
        [InlineKeyboardButton(text="✔️ Hal qilindi", callback_data=f"resolved|{booking_id}")]
    )
    return InlineKeyboardMarkup(inline_keyboard=rows)


async def notify_staff_new_booking(bot: Bot, booking_id: int) -> bool:
    """Yangi bron haqida mas'ul xodimga xabar yuboradi."""
    b = get_booking(booking_id)
    if b is None:
        return False
    kimga = notify_targets(b["room_num"])
    if not kimga:
        return False
    matn = f"🔔 <b>Yangi bron · #{booking_id}</b>\n\n{booking_summary(b)}"
    yetdi = await send_to(bot, kimga, matn)
    if yetdi:
        with get_conn() as conn:
            conn.execute(
                "UPDATE bookings SET staff_notified_at = ? WHERE id = ?",
                (now().isoformat(sep=" ", timespec="seconds"), booking_id),
            )
            conn.commit()
    return yetdi > 0


async def scheduler_tick(bot: Bot) -> None:
    """Har daqiqada: ochish eslatmasi, fikr so'rovi, yopilmagan murojaat eslatmasi."""
    hozir = now()
    bugun = hozir.date()
    # Faqat bugungi va ertangi faol bronlar bilan ishlaymiz
    with get_conn() as conn:
        bronlar = conn.execute(
            """
            SELECT * FROM bookings
            WHERE status = 'active' AND booking_date BETWEEN ? AND ?
            """,
            ((bugun - timedelta(days=1)).isoformat(), (bugun + timedelta(days=1)).isoformat()),
        ).fetchall()

    for b in bronlar:
        boshi, oxiri = slot_bounds(date.fromisoformat(b["booking_date"]), b["slot_idx"])

        # 1) Boshlanishdan OPEN_REMINDER_MINUTES oldin — xodimga «xonani oching»
        if (
            b["open_reminded_at"] is None
            and boshi - timedelta(minutes=OPEN_REMINDER_MINUTES) <= hozir < boshi
        ):
            kimga = notify_targets(b["room_num"])
            if kimga:
                daqiqa = max(0, int((boshi - hozir).total_seconds() // 60))
                await send_to(
                    bot, kimga,
                    f"⏰ <b>Xonani ochish vaqti · #{b['id']}</b>\n\n"
                    f"{daqiqa} daqiqadan keyin boshlanadi.\n\n{booking_summary(b)}",
                    open_keyboard(b["id"]),
                )
            with get_conn() as conn:
                conn.execute(
                    "UPDATE bookings SET open_reminded_at = ? WHERE id = ?",
                    (hozir.isoformat(sep=" ", timespec="seconds"), b["id"]),
                )
                conn.commit()

        # 2) Boshlanganidan FEEDBACK_DELAY_MINUTES keyin — talabadan so'rash
        if (
            b["feedback_sent_at"] is None
            and hozir >= boshi + timedelta(minutes=FEEDBACK_DELAY_MINUTES)
            and hozir <= oxiri + timedelta(hours=FEEDBACK_ANSWER_HOURS)
        ):
            yetdi = await send_to(
                bot, [b["user_id"]],
                f"❓ <b>{get_room_label(b['room_num'])}</b> xona vaqtida "
                "ochib berildimi?\n\n"
                f"📅 {format_date_uz(date.fromisoformat(b['booking_date']))} · "
                f"⏰ {TIME_SLOTS[b['slot_idx'] - 1]}",
                feedback_keyboard(b["id"]),
            )
            if yetdi:
                with get_conn() as conn:
                    conn.execute(
                        "UPDATE bookings SET feedback_sent_at = ? WHERE id = ?",
                        (hozir.isoformat(sep=" ", timespec="seconds"), b["id"]),
                    )
                    conn.commit()

        # 3) «Yo'q» javobi yopilmagan bo'lsa — takroriy eslatma
        if (
            b["feedback"] == "NO"
            and b["problem_resolved_at"] is None
            and b["problem_notified_at"] is not None
            and b["problem_reminders"] < PROBLEM_MAX_REMINDERS
        ):
            oxirgi = datetime.fromisoformat(b["problem_notified_at"])
            if hozir - oxirgi >= timedelta(minutes=PROBLEM_REMINDER_MINUTES):
                kimga = notify_targets(b["room_num"]) + sorted(ADMIN_IDS)
                await send_to(
                    bot, sorted(set(kimga)),
                    f"🔁 <b>Hal qilinmagan murojaat · #{b['id']}</b>\n\n"
                    f"Talaba xona ochilmaganini bildirgan.\n\n{booking_summary(b)}",
                    problem_keyboard(b["id"], can_open=hozir <= oxiri and not b["opened_at"]),
                )
                with get_conn() as conn:
                    conn.execute(
                        """
                        UPDATE bookings
                        SET problem_notified_at = ?, problem_reminders = problem_reminders + 1
                        WHERE id = ?
                        """,
                        (hozir.isoformat(sep=" ", timespec="seconds"), b["id"]),
                    )
                    conn.commit()


async def scheduler_loop(bot: Bot) -> None:
    while True:
        try:
            await scheduler_tick(bot)
        except Exception:
            logging.exception("Rejalashtiruvchida xatolik")
        await asyncio.sleep(SCHEDULER_SECONDS)


@dp.callback_query(F.data.startswith("opened|"))
async def staff_mark_opened(callback: CallbackQuery):
    booking_id = int(callback.data.split("|", 1)[1])
    if not (is_staff(callback.from_user.id) or is_admin(callback.from_user.id)):
        await callback.answer("Bu amal faqat mas'ul xodim uchun.", show_alert=True)
        return
    ok, xabar = mark_opened(booking_id, callback.from_user.id)
    await callback.answer(xabar, show_alert=True)
    if ok:
        b = get_booking(booking_id)
        try:
            await callback.message.edit_reply_markup(reply_markup=None)
        except TelegramBadRequest:
            pass
        await send_to(
            callback.message.bot, [b["user_id"]],
            f"🔓 <b>{get_room_label(b['room_num'])}</b> ochildi — "
            "mas'ul xodim xonani ochganini qayd etdi.",
        )


@dp.callback_query(F.data.startswith("fb|"))
async def student_feedback(callback: CallbackQuery):
    _, bid_str, javob = callback.data.split("|")
    booking_id = int(bid_str)
    ok, xabar = save_feedback(booking_id, callback.from_user.id, javob)
    await callback.answer(xabar, show_alert=True)
    if not ok:
        return
    try:
        await callback.message.edit_reply_markup(reply_markup=None)
    except TelegramBadRequest:
        pass

    b = get_booking(booking_id)
    if javob == "YES":
        await callback.message.answer(
            "Rahmat! Javobingiz qayd etildi. 🙏",
            reply_markup=main_menu_keyboard(callback.from_user.id),
        )
        return

    # «Yo'q» — xodim va administratorga darhol ogohlantirish
    _, oxiri = slot_bounds(date.fromisoformat(b["booking_date"]), b["slot_idx"])
    kimga = sorted(set(notify_targets(b["room_num"]) + sorted(ADMIN_IDS)))
    await send_to(
        callback.message.bot, kimga,
        f"🚨 <b>Zudlik bilan · #{booking_id}</b>\n\n"
        f"Talaba xona o'z vaqtida ochilmaganini bildirdi.\n\n{booking_summary(b)}",
        problem_keyboard(booking_id, can_open=now() <= oxiri and not b["opened_at"]),
    )
    with get_conn() as conn:
        conn.execute(
            "UPDATE bookings SET problem_notified_at = ? WHERE id = ?",
            (now().isoformat(sep=" ", timespec="seconds"), booking_id),
        )
        conn.commit()
    await callback.message.answer(
        "Javobingiz qabul qilindi. Mas'ul xodimga xabar yuborildi — "
        "iltimos, u bilan bog'lanishingizni kuting.",
        reply_markup=main_menu_keyboard(callback.from_user.id),
    )


@dp.callback_query(F.data.startswith("resolved|"))
async def staff_resolve_problem(callback: CallbackQuery):
    booking_id = int(callback.data.split("|", 1)[1])
    if not (is_staff(callback.from_user.id) or is_admin(callback.from_user.id)):
        await callback.answer("Bu amal faqat mas'ul xodim uchun.", show_alert=True)
        return
    if resolve_problem(booking_id):
        await callback.answer("Murojaat yopildi.", show_alert=True)
        b = get_booking(booking_id)
        try:
            await callback.message.edit_reply_markup(reply_markup=None)
        except TelegramBadRequest:
            pass
        await send_to(
            callback.message.bot, [b["user_id"]],
            f"✔️ <b>#{booking_id}</b> bo'yicha murojaatingiz hal qilindi.",
        )
    else:
        await callback.answer("Bu murojaat allaqachon yopilgan.", show_alert=True)


# ---------- 4. MENING BRONLARIM ----------
@dp.callback_query(F.data == "my_bookings")
async def show_my_bookings(callback: CallbackQuery):
    await callback.answer()
    bookings = get_user_bookings(callback.from_user.id)

    if not bookings:
        kb = InlineKeyboardMarkup(
            inline_keyboard=[
                [InlineKeyboardButton(text="🔑 Xona bron qilish", callback_data="book_room")],
                [InlineKeyboardButton(text="🔙 Asosiy menyu", callback_data="main_menu")],
            ]
        )
        await safe_edit(
            callback,
            "<b>📋 Mening bronlarim</b>\n\nSizda hozircha bronlar yo'q.",
            kb,
        )
        return

    guruhlar = {"active": [], "done": [], "cancelled": []}
    for b in bookings:
        guruhlar[booking_state(b)].append(b)

    sarlavhalar = {
        "active": "🟢 Tasdiqlangan",
        "done": "🔵 Yakunlangan",
        "cancelled": "🔴 Bekor qilingan",
    }
    lines = [f"<b>📋 Mening bronlarim</b> — jami {len(bookings)} ta\n"]
    buttons = []
    for kalit in ("active", "done", "cancelled"):
        guruh = guruhlar[kalit]
        if not guruh:
            continue
        lines.append(f"\n<b>{sarlavhalar[kalit]} ({len(guruh)})</b>")
        for b in guruh[:10]:
            d_obj = date.fromisoformat(b["booking_date"])
            rlabel = get_room_label(b["room_num"])
            t_str = SLOT_SHORT[b["slot_idx"]]
            qator = (
                f"• <b>#{b['id']}</b> {rlabel} — {format_date_uz(d_obj)}, <b>{t_str}</b>\n"
                f"  <i>{html.escape(b['purpose'])}</i>"
            )
            if b["feedback"] == "NO":
                qator += "\n  ⚠️ Xona o'z vaqtida ochilmagan"
            elif b["opened_at"]:
                qator += f"\n  🔓 Ochilgan: {b['opened_at'][11:16]}"
            lines.append(qator)
            if kalit == "active":
                buttons.append(
                    [
                        InlineKeyboardButton(
                            text=f"🗑 Bekor qilish: #{b['id']} {rlabel} ({t_str})",
                            callback_data=f"del_b|{b['id']}",
                        )
                    ]
                )
        if len(guruh) > 10:
            lines.append(f"  <i>… va yana {len(guruh) - 10} ta</i>")

    buttons.append([InlineKeyboardButton(text="🔙 Asosiy menyu", callback_data="main_menu")])
    await safe_edit(callback, "\n".join(lines), InlineKeyboardMarkup(inline_keyboard=buttons))


@dp.callback_query(F.data.startswith("del_b|"))
async def cancel_user_booking(callback: CallbackQuery):
    booking_id = int(callback.data.split("|", 1)[1])
    ok, xabar = cancel_booking(booking_id, callback.from_user.id)
    await callback.answer(xabar, show_alert=True)
    if ok:
        b = get_booking(booking_id)
        kimga = notify_targets(b["room_num"])
        if kimga:
            await send_to(
                callback.message.bot, kimga,
                f"🚫 <b>Bron bekor qilindi · #{booking_id}</b>\n\n{booking_summary(b)}",
            )
    await show_my_bookings(callback)


# =========================
# BOSHQARUV: administrator va xodim paneli
# =========================
def admin_panel_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="📊 Statistika", callback_data="adm|stats")],
            [InlineKeyboardButton(text="👷 Xodimlar", callback_data="adm|staff")],
            [InlineKeyboardButton(text="📌 Bugungi bronlar", callback_data="adm|today")],
            [InlineKeyboardButton(text="🔙 Asosiy menyu", callback_data="main_menu")],
        ]
    )


def staff_panel_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="📌 Bugungi bronlar", callback_data="adm|today")],
            [InlineKeyboardButton(text="⚠️ Ochiq murojaatlar", callback_data="adm|problems")],
            [InlineKeyboardButton(text="🔙 Asosiy menyu", callback_data="main_menu")],
        ]
    )


@dp.message(Command("id"))
async def cmd_id(message: Message):
    await message.answer(
        "<b>Telegram ID</b>\n\n"
        f"Sizning ID: <code>{message.from_user.id}</code>\n\n"
        "Bu raqamni administratorga yuboring — u sizni mas'ul xodim qilib "
        "biriktira oladi."
    )


@dp.message(Command("admin"))
async def cmd_admin(message: Message, state: FSMContext):
    await state.clear()
    if is_admin(message.from_user.id):
        await message.answer("<b>🛠 Boshqaruv paneli</b>", reply_markup=admin_panel_keyboard())
    elif is_staff(message.from_user.id):
        await message.answer("<b>🧰 Xodim paneli</b>", reply_markup=staff_panel_keyboard())
    else:
        await message.answer("Bu bo'lim faqat administrator va mas'ul xodimlar uchun.")


@dp.callback_query(F.data == "manage")
async def open_manage(callback: CallbackQuery, state: FSMContext):
    await state.clear()
    await callback.answer()
    if is_admin(callback.from_user.id):
        await safe_edit(callback, "<b>🛠 Boshqaruv paneli</b>", admin_panel_keyboard())
    elif is_staff(callback.from_user.id):
        await safe_edit(callback, "<b>🧰 Xodim paneli</b>", staff_panel_keyboard())
    else:
        await callback.answer("Ruxsat yo'q.", show_alert=True)


def manage_back_keyboard() -> InlineKeyboardMarkup:
    return InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="🔙 Boshqaruv", callback_data="manage")],
            [InlineKeyboardButton(text="🏠 Asosiy menyu", callback_data="main_menu")],
        ]
    )


@dp.callback_query(F.data.startswith("adm|"))
async def admin_navigation(callback: CallbackQuery, state: FSMContext):
    await callback.answer()
    admin = is_admin(callback.from_user.id)
    xodim = is_staff(callback.from_user.id)
    if not (admin or xodim):
        await callback.answer("Ruxsat yo'q.", show_alert=True)
        return
    amal = callback.data.split("|", 1)[1]

    if amal == "stats":
        if not admin:
            await callback.answer("Statistika faqat administrator uchun.", show_alert=True)
            return
        st = get_statistics()
        u, so = st["umumiy"], st["sorov"]
        lines = [
            "<b>📊 Statistika</b>\n",
            f"Jami bronlar: <b>{u['jami'] or 0}</b>",
            f"  🟢 Faol: {u['faol'] or 0}",
            f"  🔴 Bekor qilingan: {u['bekor'] or 0}",
            "",
            f"Ochish so'rovlari: <b>{so['sorovlar'] or 0}</b>",
            f"  ✅ O'z vaqtida ochilgan: {so['ha'] or 0}",
            f"  ❌ Ochilmagan: {so['yoq'] or 0}",
            f"  ⏳ Javobsiz: {so['javobsiz'] or 0}",
            "",
            f"Qayd etilmagan ochilishlar: <b>{st['qayd_etilmagan']}</b>",
            f"Hal qilinmagan murojaatlar: <b>{st['ochiq_murojaat']}</b>",
        ]
        if st["xodimlar"]:
            lines.append("\n<b>Xodimlar bo'yicha</b>")
            for x in st["xodimlar"]:
                ism = f"{x['first_name'] or ''} {x['last_name'] or ''}".strip() or f"ID {x['user_id']}"
                lines.append(f"• {html.escape(ism)} — ochgan: {x['ochgan']}, shikoyat: {x['shikoyat']}")
        await safe_edit(callback, "\n".join(lines), manage_back_keyboard())
        return

    if amal == "staff":
        if not admin:
            await callback.answer("Faqat administrator uchun.", show_alert=True)
            return
        royxat = get_staff_list()
        lines = ["<b>👷 Mas'ul xodimlar</b>\n"]
        buttons = []
        if not royxat:
            lines.append("Hali hech kim biriktirilmagan.")
        for x in royxat:
            ism = f"{x['first_name'] or ''} {x['last_name'] or ''}".strip() or f"ID {x['user_id']}"
            joy = f"{x['floor']}-qavat" if x["floor"] is not None else "butun bino"
            lines.append(f"• {html.escape(ism)} — <b>{joy}</b> (ID {x['user_id']})")
            buttons.append(
                [
                    InlineKeyboardButton(
                        text=f"🗑 O'chirish: {ism} ({joy})",
                        callback_data=f"adm|delstaff|{x['id']}",
                    )
                ]
            )
        lines.append(
            "\n<b>Biriktirish:</b> «➕ Xodim qo'shish» tugmasini bosing. "
            "Xodim avval botga /start yuborgan bo'lishi kerak."
        )
        buttons.append([InlineKeyboardButton(text="➕ Xodim qo'shish", callback_data="adm|addstaff")])
        buttons.append([InlineKeyboardButton(text="🔙 Boshqaruv", callback_data="manage")])
        await safe_edit(callback, "\n".join(lines), InlineKeyboardMarkup(inline_keyboard=buttons))
        return

    if amal == "addstaff":
        if not admin:
            await callback.answer("Faqat administrator uchun.", show_alert=True)
            return
        await state.set_state(AdminState.staff_input)
        await safe_edit(
            callback,
            "<b>➕ Xodim qo'shish</b>\n\n"
            "Quyidagi ko'rinishda yuboring:\n"
            "<code>telegram_id|qavat</code>\n\n"
            "Masalan:\n"
            "<code>123456789|2</code> — 2-qavat mas'uli\n"
            "<code>123456789|*</code> — butun bino mas'uli\n\n"
            "Xodim o'z ID sini <code>/id</code> buyrug'i orqali biladi.",
            InlineKeyboardMarkup(
                inline_keyboard=[
                    [InlineKeyboardButton(text="🔙 Orqaga", callback_data="adm|staff")]
                ]
            ),
        )
        return

    if amal.startswith("delstaff|"):
        if not admin:
            await callback.answer("Faqat administrator uchun.", show_alert=True)
            return
        staff_id = int(amal.split("|", 1)[1])
        await callback.answer(
            "Xodim o'chirildi." if remove_staff(staff_id) else "Topilmadi.", show_alert=True
        )
        callback.data = "adm|staff"
        await admin_navigation(callback, state)
        return

    if amal == "today":
        bugun = today().isoformat()
        with get_conn() as conn:
            qatorlar = conn.execute(
                """
                SELECT * FROM bookings
                WHERE booking_date = ? AND status = 'active'
                ORDER BY slot_idx
                """,
                (bugun,),
            ).fetchall()
        if not xodim or admin:
            korinadigan = qatorlar
        else:
            # Xodim faqat o'z qavati bronlarini ko'radi
            korinadigan = [
                b for b in qatorlar if callback.from_user.id in notify_targets(b["room_num"])
            ]
        lines = [f"<b>📌 Bugungi bronlar</b> — {len(korinadigan)} ta\n"]
        if not korinadigan:
            lines.append("Bugunga bron yo'q.")
        for b in korinadigan:
            holat = "🔓 ochilgan" if b["opened_at"] else "⏳ ochilmagan"
            if b["feedback"] == "NO":
                holat = "🚨 shikoyat bor"
            lines.append(
                f"• <b>#{b['id']}</b> {get_room_label(b['room_num'])} · "
                f"{SLOT_SHORT[b['slot_idx']]} · {holat}\n"
                f"  {html.escape(b['user_name'])} — <i>{html.escape(b['purpose'])}</i>"
            )
        await safe_edit(callback, "\n".join(lines), manage_back_keyboard())
        return

    if amal == "problems":
        with get_conn() as conn:
            qatorlar = conn.execute(
                """
                SELECT * FROM bookings
                WHERE feedback = 'NO' AND problem_resolved_at IS NULL
                ORDER BY booking_date DESC, slot_idx DESC
                """
            ).fetchall()
        if not admin:
            qatorlar = [
                b for b in qatorlar if callback.from_user.id in notify_targets(b["room_num"])
            ]
        lines = [f"<b>⚠️ Hal qilinmagan murojaatlar</b> — {len(qatorlar)} ta\n"]
        buttons = []
        if not qatorlar:
            lines.append("Ochiq murojaat yo'q. 👍")
        for b in qatorlar[:10]:
            lines.append(f"• <b>#{b['id']}</b>\n{booking_summary(b)}")
            buttons.append(
                [
                    InlineKeyboardButton(
                        text=f"✔️ Hal qilindi: #{b['id']}",
                        callback_data=f"resolved|{b['id']}",
                    )
                ]
            )
        buttons.append([InlineKeyboardButton(text="🔙 Boshqaruv", callback_data="manage")])
        await safe_edit(callback, "\n\n".join(lines), InlineKeyboardMarkup(inline_keyboard=buttons))
        return


@dp.message(AdminState.staff_input, F.text)
async def admin_add_staff(message: Message, state: FSMContext):
    if not is_admin(message.from_user.id):
        await state.clear()
        return
    matn = message.text.strip()
    if "|" not in matn:
        await message.answer("Format: <code>telegram_id|qavat</code>. Masalan: <code>123456789|2</code>")
        return
    id_qism, qavat_qism = (p.strip() for p in matn.split("|", 1))
    if not id_qism.isdigit():
        await message.answer("Telegram ID faqat raqamlardan iborat bo'lsin.")
        return
    user_id = int(id_qism)
    if qavat_qism in ("*", "hammasi", "butun"):
        qavat = None
    elif qavat_qism.isdigit():
        qavat = int(qavat_qism)
    else:
        await message.answer("Qavat raqam yoki <code>*</code> bo'lsin.")
        return

    if get_user(user_id) is None:
        await message.answer(
            "Bu foydalanuvchi hali botda ro'yxatdan o'tmagan. "
            "Avval unga <b>/start</b> bosishni ayting."
        )
        return
    await state.clear()
    if add_staff(user_id, qavat):
        joy = f"{qavat}-qavat" if qavat is not None else "butun bino"
        await message.answer(
            f"✅ Xodim biriktirildi: <b>{html.escape(user_display_name(user_id))}</b> — {joy}",
            reply_markup=admin_panel_keyboard(),
        )
        await send_to(
            message.bot, [user_id],
            f"🧰 Siz <b>{joy}</b> bo'yicha mas'ul xodim etib tayinlandingiz.\n"
            "Yangi bronlar haqida xabar olasiz va xonani ochishni qayd etasiz.",
        )
    else:
        await message.answer("Bu xodim shu joyga allaqachon biriktirilgan.", reply_markup=admin_panel_keyboard())


# ---------- 5. YORDAM ----------
@dp.callback_query(F.data == "help")
async def show_help(callback: CallbackQuery):
    await callback.answer()
    text = (
        "🆘 <b>Yordam bo‘limi</b>\n\n"
        "Xona bron qilish yoki botdan foydalanishda muammoga duch keldingizmi?\n"
        "Administrator bilan bog'laning: @gavharsayfillayeva\n\n"
        "<b>Qanday ishlaydi</b>\n"
        "1. Xona, sana va bo'sh parni tanlaysiz.\n"
        "2. Bron darhol tasdiqlanadi, mas'ul xodimga xabar boradi.\n"
        "3. Dars boshlanishidan oldin xodimga xonani ochish eslatiladi.\n"
        "4. Boshlangach bot sizdan xona o'z vaqtida ochilgani haqida so'raydi.\n\n"
        "<b>Buyruqlar</b>\n"
        "/start — Asosiy menyu\n"
        "/cancel — Joriy amalni bekor qilish\n"
        "/id — Telegram ID raqamingiz\n"
        "/reload — Dars jadvalini Excel'dan qayta yuklash (admin)"
    )
    kb = InlineKeyboardMarkup(
        inline_keyboard=[
            [InlineKeyboardButton(text="✍️ Administratorga yozish", url="https://t.me/gavharsayfillayeva")],
            [InlineKeyboardButton(text="🔙 Asosiy menyu", callback_data="main_menu")],
        ]
    )
    await safe_edit(callback, text, kb)


async def start_dummy_web_server() -> None:
    app = web.Application()
    app.router.add_get("/", lambda request: web.Response(text="PDPUniRoom bot is running"))
    runner = web.AppRunner(app)
    await runner.setup()
    port = int(os.getenv("PORT", "10000"))
    site = web.TCPSite(runner, "0.0.0.0", port)
    await site.start()


async def main() -> None:
    ensure_data_loaded()
    await start_dummy_web_server()
    bot = Bot(
        token=BOT_TOKEN,
        default=DefaultBotProperties(parse_mode=ParseMode.HTML),
    )
    if not ADMIN_IDS:
        logging.warning(
            "ADMIN_IDS bo'sh! .env ga ADMIN_IDS=<sizning ID> yozing, aks holda "
            "mas'ul xodim biriktirib bo'lmaydi va ogohlantirishlar hech kimga bormaydi."
        )
    nazorat = asyncio.create_task(scheduler_loop(bot))
    try:
        await dp.start_polling(bot)
    finally:
        nazorat.cancel()
        with suppress(asyncio.CancelledError):
            await nazorat


if __name__ == "__main__":
    logging.basicConfig(level=logging.INFO)
    asyncio.run(main())