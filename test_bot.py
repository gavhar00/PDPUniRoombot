"""PDPUniRoom botini Telegramsiz sinaydi.

    python test_bot.py

Token kerak emas: Telegram o'rniga yozib boruvchi soxta bot, soat esa qo'lda
suriladi. Sinov vaqtinchalik papkada ishlaydi — asosiy `pdpuniroom.db` ga
tegmaydi.
"""
from __future__ import annotations

import asyncio
import os
import shutil
import sys
import tempfile
from datetime import date, datetime, timedelta

os.environ.setdefault("BOT_TOKEN", "sinov")
os.environ.setdefault("ADMIN_IDS", "999")

LOYIHA = os.path.dirname(os.path.abspath(__file__))
ISH = tempfile.mkdtemp(prefix="pdpuniroom-sinov-")
shutil.copy(os.path.join(LOYIHA, "TimeTable 2026_2027.xlsx"), ISH)
os.chdir(ISH)
sys.path.insert(0, LOYIHA)

import main as M  # noqa: E402

TALABA, TALABA2, XODIM, XODIM2, ADMIN = 111, 222, 333, 444, 999

NATIJA: list[tuple[str, bool, str]] = []


def tekshir(nom: str, shart, izoh: str = "") -> None:
    ok = bool(shart)
    NATIJA.append((nom, ok, izoh))
    print(f"  [{'OK ' if ok else 'XATO'}] {nom}" + (f" — {izoh}" if izoh and not ok else ""))


# --- Soxta soat ---------------------------------------------------------------
class Soat:
    hozir = datetime(2026, 12, 21, 7, 0)  # dushanba 07:00

    @classmethod
    def qoy(cls, matn: str) -> None:
        cls.hozir = datetime.strptime(matn, "%Y-%m-%d %H:%M")


M.now = lambda: Soat.hozir
M.today = lambda: Soat.hozir.date()


# --- Soxta Telegram -----------------------------------------------------------
class SoxtaBot:
    def __init__(self) -> None:
        self.yuborilgan: list[tuple[int, str, object]] = []

    async def send_message(self, chat_id: int, text: str, reply_markup=None):
        self.yuborilgan.append((chat_id, text, reply_markup))
        return SoxtaXabar(chat_id, text)

    def kimga(self, user_id: int, ichida: str = "") -> list[str]:
        return [t for c, t, _ in self.yuborilgan if c == user_id and ichida in t]

    def oxirgi(self, user_id: int):
        for c, t, kb in reversed(self.yuborilgan):
            if c == user_id:
                return t, kb
        return None

    def tozala(self) -> None:
        self.yuborilgan.clear()


BOT = SoxtaBot()


class SoxtaFoydalanuvchi:
    def __init__(self, uid: int, full_name: str = "Telegram Ismi") -> None:
        self.id = uid
        self.full_name = full_name


class SoxtaXabar:
    def __init__(self, uid: int, text: str = "") -> None:
        self.from_user = SoxtaFoydalanuvchi(uid)
        self.text = text
        self.bot = BOT
        self.javoblar: list[tuple[str, object]] = []

    async def answer(self, text: str, reply_markup=None, **kw):
        self.javoblar.append((text, reply_markup))
        BOT.yuborilgan.append((self.from_user.id, text, reply_markup))
        return SoxtaXabar(self.from_user.id, text)

    async def edit_text(self, text: str, reply_markup=None, **kw):
        self.javoblar.append((text, reply_markup))
        BOT.yuborilgan.append((self.from_user.id, text, reply_markup))

    async def edit_reply_markup(self, reply_markup=None, **kw):
        return None


class SoxtaCallback:
    def __init__(self, uid: int, data: str) -> None:
        self.from_user = SoxtaFoydalanuvchi(uid)
        self.data = data
        self.message = SoxtaXabar(uid)
        self.ogohlantirishlar: list[str] = []

    async def answer(self, text: str = "", show_alert: bool = False, **kw):
        if text:
            self.ogohlantirishlar.append(text)


class SoxtaState:
    """FSMContext o'rnini bosadi."""

    def __init__(self) -> None:
        self._data: dict = {}
        self._state = None

    async def clear(self):
        self._data, self._state = {}, None

    async def set_state(self, state):
        self._state = state

    async def get_state(self):
        return self._state

    async def update_data(self, **kw):
        self._data.update(kw)

    async def get_data(self):
        return dict(self._data)


def tugma_data(kb) -> list[str]:
    if kb is None:
        return []
    return [b.callback_data for row in kb.inline_keyboard for b in row if b.callback_data]


def tugma_matn(kb) -> list[str]:
    if kb is None:
        return []
    return [b.text for row in kb.inline_keyboard for b in row]


# --- Yordamchi ------------------------------------------------------------------
async def royxatdan_otkaz(uid: int, ism: str, familiya: str, guruh: str | None) -> None:
    st = SoxtaState()
    await M.cmd_start(SoxtaXabar(uid), st)
    await M.reg_first_name(SoxtaXabar(uid, ism), st)
    await M.reg_last_name(SoxtaXabar(uid, familiya), st)
    if guruh is None:
        cb = SoxtaCallback(uid, "reg|manual")
        await M.reg_navigation(cb, st)
        await M.reg_group_manual(SoxtaXabar(uid, "Mehmon"), st)
    else:
        cb = SoxtaCallback(uid, f"reg|g|{guruh}")
        await M.reg_navigation(cb, st)


def bron_yarat(uid: int, xona: str, sana: str, slot: int, maqsad: str = "Sinov"):
    return M.create_booking(uid, M.user_display_name(uid), xona, sana, slot, maqsad)


# ============================================================================
# SSENARIYLAR
# ============================================================================
async def s1_royxatdan_otish():
    print("\n=== 1. Ro'yxatdan o'tish ===")
    M.ensure_data_loaded()
    xonalar = M.get_all_rooms()
    tekshir("Excel'dan xonalar yuklandi", len(xonalar) >= 20, f"{len(xonalar)} ta")
    guruhlar = M.get_groups_by_sheet("1-kurs")
    tekshir("1-kurs guruhlari bor", len(guruhlar) > 0, f"{len(guruhlar)} ta")

    st = SoxtaState()
    await M.cmd_start(SoxtaXabar(TALABA), st)
    tekshir("ro'yxatdan o'tmagan foydalanuvchidan ism so'raladi",
            any("Ismingiz" in t for t in BOT.kimga(TALABA)), str(BOT.oxirgi(TALABA))[:80])

    await M.reg_first_name(SoxtaXabar(TALABA, "Ali"), st)
    await M.reg_last_name(SoxtaXabar(TALABA, "Valiyev"), st)
    oxirgi = BOT.oxirgi(TALABA)
    tekshir("familiyadan keyin kurs tanlash so'raladi", "kursni tanlang" in oxirgi[0].lower())
    tekshir("kurs tugmalari bor",
            any(d.startswith("reg|c|") for d in tugma_data(oxirgi[1])), str(tugma_data(oxirgi[1])))

    cb = SoxtaCallback(TALABA, "reg|c|0")
    await M.reg_navigation(cb, st)
    oxirgi = BOT.oxirgi(TALABA)
    guruh_tugma = [d for d in tugma_data(oxirgi[1]) if d.startswith("reg|g|")]
    tekshir("guruhlar ro'yxati chiqdi", len(guruh_tugma) > 0, str(guruh_tugma[:3]))

    tanlangan = guruh_tugma[0].split("|", 2)[2]
    await M.reg_navigation(SoxtaCallback(TALABA, f"reg|g|{tanlangan}"), st)
    u = M.get_user(TALABA)
    tekshir("foydalanuvchi saqlandi",
            u is not None and u["first_name"] == "Ali" and u["last_name"] == "Valiyev"
            and u["group_name"] == tanlangan,
            str(dict(u)) if u else "yo'q")
    tekshir("ism guruh bilan ko'rsatiladi",
            M.user_display_name(TALABA) == f"Ali Valiyev ({tanlangan})",
            M.user_display_name(TALABA))

    BOT.tozala()
    await M.cmd_start(SoxtaXabar(TALABA), SoxtaState())
    oxirgi = BOT.oxirgi(TALABA)
    tekshir("ro'yxatdan o'tgan foydalanuvchiga darhol menyu", "xush kelibsiz" in oxirgi[0].lower())
    tekshir("salomlashuvda ism bor", "Ali" in oxirgi[0])
    tekshir("menyuda beshta bo'lim",
            tugma_data(oxirgi[1])[:5] == ["rooms", "schedule", "book_room", "my_bookings", "help"],
            str(tugma_data(oxirgi[1])))

    await royxatdan_otkaz(TALABA2, "Laylo", "Karimova", None)
    tekshir("qo'lda guruh kiritish ishlaydi",
            M.get_user(TALABA2) is not None and M.get_user(TALABA2)["group_name"] == "Mehmon")

    await royxatdan_otkaz(XODIM, "Sardor", "Xodimov", None)
    await royxatdan_otkaz(XODIM2, "Bekzod", "Navbatchi", None)
    await royxatdan_otkaz(ADMIN, "Bosh", "Admin", None)


async def s2_bron_va_tosiqlar():
    print("\n=== 2. Bron qilish va to'siqlar ===")
    Soat.qoy("2026-12-21 07:00")
    ertaga = (Soat.hozir.date() + timedelta(days=1)).isoformat()

    # Dars bor xonani topamiz (dushanba 1-par)
    band = M.get_room_occupancy(date(2026, 12, 21), 1)
    darsli = next((r for r, v in band.items() if v["type"] == "lesson"), None)
    tekshir("dars jadvalidan band xona topildi", darsli is not None, str(list(band)[:3]))
    bid, xato = bron_yarat(TALABA, darsli, "2026-12-21", 1)
    tekshir("dars bor vaqtga bron tushmadi", bid is None and "dars bor" in xato, xato)

    bosh = next(r["room_num"] for r in M.get_all_rooms() if r["room_num"] not in band)
    Soat.qoy("2026-12-21 12:00")          # 1-par (08:00) allaqachon o'tdi
    bid, xato = bron_yarat(TALABA, bosh, "2026-12-21", 1)
    tekshir("o'tgan vaqtga bron tushmadi", bid is None and "o'tib ketgan" in xato, xato)
    Soat.qoy("2026-12-21 07:00")

    bid, xato = bron_yarat(TALABA, bosh, ertaga, 5)
    tekshir("bo'sh xonaga bron o'tdi", bid is not None, xato)
    globals()["BRON1"] = bid

    bid2, xato2 = bron_yarat(TALABA2, bosh, ertaga, 5)
    tekshir("bir slotga ikkinchi bron tushmadi", bid2 is None, xato2)

    bid3, _ = bron_yarat(TALABA2, bosh, ertaga, 6)
    tekshir("boshqa par bo'sh — bron o'tdi", bid3 is not None)

    ok, xabar = M.cancel_booking(bid3, TALABA)
    tekshir("boshqaning bronini bekor qilib bo'lmaydi", not ok, xabar)
    ok, xabar = M.cancel_booking(bid3, TALABA2)
    tekshir("o'z bronini bekor qildi", ok, xabar)
    tekshir("bekor qilingan bron tarixda qoldi",
            M.get_booking(bid3)["status"] == "cancelled")

    bid4, _ = bron_yarat(TALABA, bosh, ertaga, 6)
    tekshir("bo'shagan slotni boshqa talaba oldi", bid4 is not None)


async def s3_xodim_biriktirish():
    print("\n=== 3. Xodim biriktirish ===")
    tekshir("boshida xodim yo'q", M.get_staff_list() == [])
    xona = M.get_all_rooms()[0]["room_num"]
    tekshir("xodim yo'q bo'lsa xabar administratorga boradi",
            M.notify_targets(xona) == [ADMIN], str(M.notify_targets(xona)))

    st = SoxtaState()
    await M.admin_add_staff(SoxtaXabar(ADMIN, f"{XODIM}|2"), st)
    tekshir("2-qavat mas'uli biriktirildi", len(M.get_staff_list()) == 1)
    tekshir("xodimga xabar yuborildi", any("mas'ul xodim" in t for t in BOT.kimga(XODIM)))

    ikkinchi_qavat = next(r["room_num"] for r in M.get_all_rooms() if r["floor"] == 2)
    tekshir("2-qavat xonasi uchun mas'ul topildi",
            M.notify_targets(ikkinchi_qavat) == [XODIM], str(M.notify_targets(ikkinchi_qavat)))

    uchinchi = next((r["room_num"] for r in M.get_all_rooms() if r["floor"] == 3), None)
    if uchinchi:
        tekshir("boshqa qavatda mas'ul yo'q — administratorga boradi",
                M.notify_targets(uchinchi) == [ADMIN], str(M.notify_targets(uchinchi)))
        await M.admin_add_staff(SoxtaXabar(ADMIN, f"{XODIM2}|*"), SoxtaState())
        tekshir("butun bino mas'uli biriktirildi", len(M.get_staff_list()) == 2)
        tekshir("endi 3-qavat xonasi butun bino mas'uliga boradi",
                M.notify_targets(uchinchi) == [XODIM2], str(M.notify_targets(uchinchi)))
        tekshir("2-qavat baribir o'z mas'ulida qoldi",
                M.notify_targets(ikkinchi_qavat) == [XODIM])

    await M.admin_add_staff(SoxtaXabar(ADMIN, "12345|2"), SoxtaState())
    tekshir("ro'yxatdan o'tmagan odamni biriktirib bo'lmaydi",
            any("ro'yxatdan o'tmagan" in t for t in BOT.kimga(ADMIN)))

    tekshir("xodim is_staff bo'ldi", M.is_staff(XODIM))
    tekshir("admin is_admin bo'ldi", M.is_admin(ADMIN))
    tekshir("talaba na xodim na admin",
            not M.is_staff(TALABA) and not M.is_admin(TALABA))


async def s4_nazorat_oqimi():
    print("\n=== 4. Ochish eslatmasi, fikr so'rovi, shikoyat ===")
    BOT.tozala()
    Soat.qoy("2026-12-22 07:00")
    xona = next(r["room_num"] for r in M.get_all_rooms() if r["floor"] == 2)
    band = M.get_room_occupancy(date(2026, 12, 22), 7)
    if xona in band:
        xona = next(r["room_num"] for r in M.get_all_rooms()
                    if r["floor"] == 2 and r["room_num"] not in band)
    bid, xato = bron_yarat(TALABA, xona, "2026-12-22", 7, "Loyiha muhokamasi")
    tekshir("7-parga bron yaratildi", bid is not None, xato)

    yetdi = await M.notify_staff_new_booking(BOT, bid)
    tekshir("yangi bron haqida xodimga xabar ketdi",
            yetdi and any(f"#{bid}" in t for t in BOT.kimga(XODIM, "Yangi bron")))
    tekshir("xabar vaqti bazaga yozildi", M.get_booking(bid)["staff_notified_at"] is not None)

    # Hali erta — eslatma yo'q
    BOT.tozala()
    Soat.qoy("2026-12-22 17:00")
    await M.scheduler_tick(BOT)
    tekshir("vaqtidan oldin eslatma yuborilmaydi", BOT.kimga(XODIM, "Xonani ochish") == [])

    # Boshlanishdan 10 daqiqa oldin (18:00 - 10 daq)
    Soat.qoy("2026-12-22 17:52")
    await M.scheduler_tick(BOT)
    eslatma = BOT.kimga(XODIM, "Xonani ochish vaqti")
    tekshir("xodimga ochish eslatmasi keldi", len(eslatma) == 1, str(len(eslatma)))
    tekshir("eslatmada «Xonani ochdim» tugmasi",
            any("opened|" in d for d in tugma_data(BOT.oxirgi(XODIM)[1])))

    await M.scheduler_tick(BOT)
    tekshir("eslatma takrorlanmaydi", len(BOT.kimga(XODIM, "Xonani ochish vaqti")) == 1)

    # Erta bosilgan «Xonani ochdim» qabul qilinmaydi
    Soat.qoy("2026-12-22 17:30")
    ok, xabar = M.mark_opened(bid, XODIM)
    tekshir("juda erta «ochdim» qabul qilinmaydi", not ok, xabar)

    # Vaqt ichida bosilgani qayd etiladi
    Soat.qoy("2026-12-22 18:05")
    cb = SoxtaCallback(XODIM, f"opened|{bid}")
    await M.staff_mark_opened(cb)
    b = M.get_booking(bid)
    tekshir("ochilgani qayd etildi", b["opened_at"] is not None and b["opened_by"] == XODIM)
    tekshir("kechikish hisoblandi", any("5 daqiqa" in a for a in cb.ogohlantirishlar),
            str(cb.ogohlantirishlar))
    tekshir("talabaga xona ochilgani haqida xabar", BOT.kimga(TALABA, "ochildi") != [])

    ok, xabar = M.mark_opened(bid, XODIM)
    tekshir("ikkinchi marta qayd etilmaydi", not ok, xabar)

    # Talabaga fikr so'rovi
    BOT.tozala()
    Soat.qoy("2026-12-22 18:10")
    await M.scheduler_tick(BOT)
    sorov = BOT.kimga(TALABA, "o'z vaqtida")
    tekshir("talabadan so'raldi", len(sorov) == 1, str(len(sorov)))
    tekshir("so'rovda ikkita tugma",
            sorted(tugma_data(BOT.oxirgi(TALABA)[1])) == [f"fb|{bid}|NO", f"fb|{bid}|YES"])
    await M.scheduler_tick(BOT)
    tekshir("so'rov takrorlanmaydi", len(BOT.kimga(TALABA, "o'z vaqtida")) == 1)

    cb = SoxtaCallback(TALABA, f"fb|{bid}|YES")
    await M.student_feedback(cb)
    tekshir("«Ha» javobi saqlandi", M.get_booking(bid)["feedback"] == "YES")
    cb2 = SoxtaCallback(TALABA, f"fb|{bid}|NO")
    await M.student_feedback(cb2)
    tekshir("javob bir marta qabul qilinadi",
            M.get_booking(bid)["feedback"] == "YES"
            and any("allaqachon" in a for a in cb2.ogohlantirishlar), str(cb2.ogohlantirishlar))


async def s5_shikoyat_oqimi():
    print("\n=== 5. «Yo'q» javobi va eskalatsiya ===")
    BOT.tozala()
    Soat.qoy("2026-12-23 07:00")
    band = M.get_room_occupancy(date(2026, 12, 23), 8)
    xona = next(r["room_num"] for r in M.get_all_rooms()
                if r["floor"] == 2 and r["room_num"] not in band)
    bid, _ = bron_yarat(TALABA, xona, "2026-12-23", 8, "Seminar")

    Soat.qoy("2026-12-23 19:45")
    await M.scheduler_tick(BOT)          # fikr so'rovi
    cb = SoxtaCallback(TALABA, f"fb|{bid}|NO")
    await M.student_feedback(cb)
    tekshir("«Yo'q» saqlandi", M.get_booking(bid)["feedback"] == "NO")
    tekshir("xodimga zudlik bilan ogohlantirish",
            BOT.kimga(XODIM, "Zudlik bilan") != [])
    tekshir("administratorga ham ogohlantirish",
            BOT.kimga(ADMIN, "Zudlik bilan") != [])
    tekshir("ogohlantirish vaqti yozildi",
            M.get_booking(bid)["problem_notified_at"] is not None)

    BOT.tozala()
    Soat.qoy("2026-12-23 19:50")
    await M.scheduler_tick(BOT)
    tekshir("9 daqiqada takroriy eslatma yo'q", BOT.kimga(XODIM, "Hal qilinmagan") == [])

    Soat.qoy("2026-12-23 19:56")
    await M.scheduler_tick(BOT)
    tekshir("10 daqiqadan keyin eslatma keldi", len(BOT.kimga(XODIM, "Hal qilinmagan")) == 1)

    for daqiqa in (6, 12, 18, 24):
        Soat.qoy(f"2026-12-23 {20 + (56 + daqiqa) // 60:02d}:{(56 + daqiqa) % 60:02d}")
        await M.scheduler_tick(BOT)
    tekshir("eslatmalar soni cheklangan",
            len(BOT.kimga(XODIM, "Hal qilinmagan")) <= M.PROBLEM_MAX_REMINDERS,
            str(len(BOT.kimga(XODIM, "Hal qilinmagan"))))

    BOT.tozala()
    cb = SoxtaCallback(XODIM, f"resolved|{bid}")
    await M.staff_resolve_problem(cb)
    tekshir("murojaat yopildi", M.get_booking(bid)["problem_resolved_at"] is not None)
    tekshir("talabaga hal qilingani haqida xabar", BOT.kimga(TALABA, "hal qilindi") != [])

    cb2 = SoxtaCallback(XODIM, f"resolved|{bid}")
    await M.staff_resolve_problem(cb2)
    tekshir("ikkinchi marta yopib bo'lmaydi",
            any("allaqachon" in a for a in cb2.ogohlantirishlar), str(cb2.ogohlantirishlar))

    BOT.tozala()
    Soat.qoy("2026-12-23 21:30")
    await M.scheduler_tick(BOT)
    tekshir("yopilgan murojaat bo'yicha eslatma yo'q", BOT.kimga(XODIM, "Hal qilinmagan") == [])

    cb3 = SoxtaCallback(TALABA, f"resolved|{bid}")
    await M.staff_resolve_problem(cb3)
    tekshir("talaba murojaatni yopa olmaydi",
            any("faqat mas'ul xodim" in a for a in cb3.ogohlantirishlar), str(cb3.ogohlantirishlar))


async def s6_bronlarim_va_panel():
    print("\n=== 6. Bronlarim va boshqaruv paneli ===")
    BOT.tozala()
    Soat.qoy("2026-12-24 09:00")
    cb = SoxtaCallback(TALABA, "my_bookings")
    await M.show_my_bookings(cb)
    matn = BOT.oxirgi(TALABA)[0]
    tekshir("yakunlangan bronlar alohida", "🔵 Yakunlangan" in matn, matn[:160])
    tekshir("shikoyatli bron belgilangan", "o'z vaqtida ochilmagan" in matn, matn[:200])

    # TALABA2 da bekor qilingan bron bor
    cb2 = SoxtaCallback(TALABA2, "my_bookings")
    await M.show_my_bookings(cb2)
    matn2 = BOT.oxirgi(TALABA2)[0]
    tekshir("bekor qilingan bron tarixda ko'rinadi", "🔴 Bekor qilingan" in matn2, matn2[:200])
    tekshir("faqat o'z bronlari ko'rinadi",
            "Seminar" not in matn2, matn2[:200])

    cb = SoxtaCallback(ADMIN, "manage")
    await M.open_manage(cb, SoxtaState())
    tekshir("administratorga boshqaruv paneli",
            "Boshqaruv" in BOT.oxirgi(ADMIN)[0])
    tekshir("panelda statistika tugmasi",
            "adm|stats" in tugma_data(BOT.oxirgi(ADMIN)[1]))

    await M.admin_navigation(SoxtaCallback(ADMIN, "adm|stats"), SoxtaState())
    stat = BOT.oxirgi(ADMIN)[0]
    tekshir("statistikada ochish so'rovlari bor", "Ochish so'rovlari" in stat, stat[:160])
    tekshir("statistikada xodim natijasi bor", "Xodimlar bo'yicha" in stat, stat[:200])

    cb = SoxtaCallback(XODIM, "manage")
    await M.open_manage(cb, SoxtaState())
    tekshir("xodimga xodim paneli", "Xodim paneli" in BOT.oxirgi(XODIM)[0])
    tekshir("xodim panelida statistika yo'q",
            "adm|stats" not in tugma_data(BOT.oxirgi(XODIM)[1]),
            str(tugma_data(BOT.oxirgi(XODIM)[1])))

    cb = SoxtaCallback(TALABA, "manage")
    await M.open_manage(cb, SoxtaState())
    tekshir("talabaga boshqaruv berilmaydi",
            any("Ruxsat yo'q" in a for a in cb.ogohlantirishlar), str(cb.ogohlantirishlar))

    cb = SoxtaCallback(XODIM, "adm|stats")
    await M.admin_navigation(cb, SoxtaState())
    tekshir("xodim statistikani ocha olmaydi",
            any("administrator" in a for a in cb.ogohlantirishlar), str(cb.ogohlantirishlar))

    menyu = M.main_menu_keyboard(TALABA)
    tekshir("talaba menyusida boshqaruv tugmasi yo'q", "manage" not in tugma_data(menyu))
    tekshir("admin menyusida boshqaruv tugmasi bor",
            "manage" in tugma_data(M.main_menu_keyboard(ADMIN)))


async def s7_bron_royxatsiz():
    print("\n=== 7. Ro'yxatsiz bron qilib bo'lmaydi ===")
    BOT.tozala()
    YANGI = 777
    cb = SoxtaCallback(YANGI, "book_room")
    await M.book_choose_date(cb, SoxtaState())
    tekshir("ro'yxatdan o'tmaganga ogohlantirish",
            "ro'yxatdan o'tish" in BOT.oxirgi(YANGI)[0].lower(), BOT.oxirgi(YANGI)[0][:80])
    tekshir("sana tugmalari ko'rsatilmadi",
            not any(d.startswith("bdate|") for d in tugma_data(BOT.oxirgi(YANGI)[1])))


async def s8_faqat_bosh_xonalar():
    print("\n=== 8. Xonalar bo'limida faqat bo'sh xonalar ===")
    BOT.tozala()
    Soat.qoy("2026-12-21 07:00")
    sana = "2026-12-21"
    band = M.get_room_occupancy(date(2026, 12, 21), 1)
    darsli = [r for r, v in band.items() if v["type"] == "lesson"]
    tekshir("sinov uchun darsli xona bor", len(darsli) >= 3, str(darsli[:5]))

    cb = SoxtaCallback(TALABA, f"rslot|{sana}|1")
    await M.rooms_show_status(cb)
    matn, kb = BOT.oxirgi(TALABA)

    hamma = M.get_all_rooms()
    bosh = [r["room_num"] for r in hamma if r["room_num"] not in band]

    tekshir("sarlavha «Bo'sh xonalar»", "Bo‘sh xonalar" in matn, matn[:60])
    tekshir("darsi bor xonalarning yorlig'i matnda yo'q",
            not any(M.get_room_label(r) in matn for r in darsli),
            str([M.get_room_label(r) for r in darsli[:3]]))
    tekshir("dars nomi ham, «Band» so'zi ham yo'q",
            "Dars:" not in matn and "Band" not in matn, matn[:200])
    tekshir("bo'sh xonalar ro'yxatda bor",
            all(M.get_room_label(r) in matn for r in bosh), matn[:300])
    tekshir("qavatlar bo'yicha guruhlangan", "-qavat" in matn, matn[:300])
    tekshir("nechta bo'sh ekani yozilgan", f"{len(bosh)} tasi bo‘sh" in matn, matn[:200])

    tugmalar = [d for d in tugma_data(kb) if d.startswith("broom|")]
    tekshir("har bir bo'sh xona uchun bron tugmasi",
            len(tugmalar) == len(bosh), f"{len(tugmalar)} tugma / {len(bosh)} xona")
    tekshir("tugmalar faqat bo'sh xonalarga",
            all(d.split("|")[3] in bosh for d in tugmalar))

    # Tugmani bosganda to'g'ri xonaga o'tadi
    st = SoxtaState()
    cb2 = SoxtaCallback(TALABA, tugmalar[0])
    await M.book_ask_purpose(cb2, st)
    data = await st.get_data()
    tekshir("tugma bosilganda bron qadamiga o'tdi",
            data.get("room_num") == tugmalar[0].split("|")[3], str(data))
    tekshir("maqsad so'raladi", "maqsadini" in BOT.oxirgi(TALABA)[0], BOT.oxirgi(TALABA)[0][:80])

    # O'tgan vaqt uchun bron tugmalari bo'lmasligi kerak
    BOT.tozala()
    Soat.qoy("2026-12-21 12:00")
    await M.rooms_show_status(SoxtaCallback(TALABA, f"rslot|{sana}|1"))
    matn3, kb3 = BOT.oxirgi(TALABA)
    tekshir("o'tgan vaqtda bron tugmasi yo'q",
            not any(d.startswith("broom|") for d in tugma_data(kb3)), str(tugma_data(kb3)))
    tekshir("o'tgan vaqt haqida ogohlantirish", "o‘tib ketgan" in matn3, matn3[-120:])

    # Hamma xona band bo'lgan holat
    BOT.tozala()
    Soat.qoy("2026-12-21 07:00")
    asl = M.get_room_occupancy
    M.get_room_occupancy = lambda d, s: {r["room_num"]: {"type": "lesson"} for r in M.get_all_rooms()}
    try:
        await M.rooms_show_status(SoxtaCallback(TALABA, f"rslot|{sana}|1"))
        matn4, kb4 = BOT.oxirgi(TALABA)
        tekshir("bo'sh xona bo'lmasa tushunarli xabar", "bo‘sh xona qolmagan" in matn4, matn4[:120])
        tekshir("bu holda bron tugmasi yo'q",
                not any(d.startswith("broom|") for d in tugma_data(kb4)))
        tekshir("boshqa par/kun tugmalari bor",
                any(d.startswith("rdate|") for d in tugma_data(kb4))
                and "rooms" in tugma_data(kb4))
    finally:
        M.get_room_occupancy = asl


async def hammasi():
    for ssenariy in (
        s1_royxatdan_otish, s2_bron_va_tosiqlar, s3_xodim_biriktirish,
        s4_nazorat_oqimi, s5_shikoyat_oqimi, s6_bronlarim_va_panel, s7_bron_royxatsiz,
        s8_faqat_bosh_xonalar,
    ):
        await ssenariy()


if __name__ == "__main__":
    print(f"Sinov papkasi: {ISH}")
    asyncio.run(hammasi())
    otdi = sum(1 for _, ok, _ in NATIJA if ok)
    print(f"\nJAMI: {otdi} / {len(NATIJA)} tekshiruv o'tdi")
    if otdi != len(NATIJA):
        for nom, ok, izoh in NATIJA:
            if not ok:
                print(f"  O'TMADI: {nom} — {izoh}")
        sys.exit(1)
