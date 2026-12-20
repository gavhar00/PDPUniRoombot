# PDPUniRoom

PDP University auditoriyalarini Telegram orqali bron qilish boti.
Talaba bo'sh xonani topadi va bron qiladi, mas'ul xodim xonani o'z vaqtida
ochadi, bot esa talabadan xona ochilgani haqida so'rab, natijani administrator
statistikasiga yozadi.

Python 3.11+, aiogram 3, SQLite. Dars jadvali `TimeTable 2026_2027.xlsx`
faylidan o'qiladi.

## Ishga tushirish

```
python -m venv venv
source venv/bin/activate          # Windows: venv\Scripts\activate
pip install -r requirements.txt
cp .env.example .env              # Windows: copy .env.example .env
```

`.env` ni to'ldiring:

| O'zgaruvchi | Nima |
|---|---|
| `BOT_TOKEN` | @BotFather bergan token |
| `ADMIN_IDS` | Administratorlarning Telegram ID lari, vergul bilan. Botga `/id` yuborsangiz ID chiqadi |
| `TIMEZONE` | Vaqt zonasi, sukut bo'yicha `Asia/Tashkent` |

Keyin:

```
python main.py
```

Birinchi ishga tushganda bot bazani yaratadi va Excel'dan xonalar bilan dars
jadvalini yuklaydi.

> **`ADMIN_IDS` ni albatta to'ldiring.** U bo'sh bo'lsa mas'ul xodim biriktirib
> bo'lmaydi va «xona ochilmadi» shikoyatlari hech kimga bormaydi. Bot ishga
> tushganda bu haqda ogohlantiradi.

## Birinchi sozlash

1. Botga `/start` yuboring va ro'yxatdan o'ting.
2. `/id` yuboring — ID raqamingizni `.env` dagi `ADMIN_IDS` ga yozing, botni
   qayta ishga tushiring.
3. Mas'ul xodim ham botga `/start` yuborsin (ro'yxatdan o'tmagan odamni
   biriktirib bo'lmaydi).
4. `/admin` → **👷 Xodimlar** → **➕ Xodim qo'shish** → `telegram_id|qavat`
   ko'rinishida yuboring:
   - `123456789|2` — 2-qavat mas'uli
   - `123456789|*` — butun bino mas'uli

Xona uchun avval o'sha qavat mas'uli qidiriladi; topilmasa butun bino mas'uli;
u ham bo'lmasa xabar administratorlarga boradi.

## Bot bo'limlari

`/start` — bitta xabar: salomlashuv va beshta bo'lim.

| Bo'lim | Nima qiladi |
|---|---|
| 🏢 Xonalarni ko'rish | Sana va par tanlaysiz → **faqat bo'sh xonalar**, qavatlar bo'yicha guruhlangan. Darsi bor yoki bron qilingan xonalar ro'yxatda umuman chiqmaydi. Xona tugmasini bossangiz, to'g'ridan-to'g'ri bron qilishga o'tasiz |
| 🗓️ Mening dars jadvalim | Kurs → guruh → kun → o'sha kunning darslari: vaqt, fan, xona, o'qituvchi |
| 🔑 Xona bron qilish | Sana → par → bo'sh xona → maqsad. Bron darhol tasdiqlanadi |
| 📋 Mening bronlarim | 🟢 Tasdiqlangan, 🔵 Yakunlangan, 🔴 Bekor qilingan. Boshlanmagan bronni bekor qilish mumkin |
| 🆘 Yordam | Administrator aloqasi va buyruqlar |

Administrator va mas'ul xodimga menyuda qo'shimcha **🛠 Boshqaruv** /
**🧰 Xodim paneli** tugmasi chiqadi.

## Ro'yxatdan o'tish

Birinchi `/start` da uch qadam: ism → familiya → guruh. Guruh dars jadvalidan
tanlanadi (kurs → guruh), ro'yxatda bo'lmasa qo'lda yoziladi. Ro'yxatdan
o'tmagan foydalanuvchi bron qila olmaydi — bron kimga tegishli ekani aniq
bo'lishi uchun.

## Xona ochilishini nazorat qilish

| Qachon | Nima bo'ladi |
|---|---|
| Bron yaratilganda | Mas'ul xodimga bron ma'lumotlari yuboriladi |
| Boshlanishdan 10 daqiqa oldin | Xodimga «Xonani ochish vaqti» eslatmasi va **🔓 Xonani ochdim** tugmasi |
| Xodim tugmani bosganda | Ochilgan vaqt va kechikish qayd etiladi, talabaga xabar boradi |
| Boshlanganidan 10 daqiqa keyin | Talabadan so'raladi: «xona o'z vaqtida ochib berildimi?» — **Ha** / **Yo'q** |
| Talaba «Yo'q» desa | Xodim va administratorga zudlik bilan ogohlantirish. Murojaat **✔️ Hal qilindi** bosilmaguncha ochiq turadi |
| Murojaat yopilmasa | Har 10 daqiqada takroriy eslatma, ko'pi bilan 3 marta |

Qoidalar:

- «Xonani ochdim» faqat bron vaqti ichida qabul qilinadi, shuning uchun kech
  bosilgan tugma kechikish statistikasini buzmaydi.
- Talabaning javobi bir marta qabul qilinadi va hech qachon avtomatik «Ha»
  bo'lmaydi — javob berilmasa javobsiz bo'lib qoladi.
- Javob 24 soat ichida qabul qilinadi.

## Nega faqat bo'sh xonalar ko'rinadi

«Xonalarni ko'rish» bo'limi band xonalarni umuman ko'rsatmaydi: talabaga
faqat haqiqatan band qila oladigan xonalar kerak, qolgani ro'yxatni
uzaytiradi xolos. Band xonalarni dars jadvali bilan solishtirib ko'rish
kerak bo'lsa, **🗓️ Mening dars jadvalim** bo'limida ko'rinadi.

O'tib ketgan vaqt tanlansa, xonalar ko'rsatiladi (ma'lumot uchun), lekin
bron tugmalari chiqmaydi.

Vaqtlarni `main.py` boshidagi `OPEN_REMINDER_MINUTES`, `FEEDBACK_DELAY_MINUTES`
va shunga o'xshash o'zgaruvchilardan sozlash mumkin.

## Administrator paneli

`/admin` yoki menyudagi **🛠 Boshqaruv**:

- **📊 Statistika** — jami bronlar, bekor qilinganlar, ochish so'rovlari
  (o'z vaqtida ochilgan / ochilmagan / javobsiz), qayd etilmagan ochilishlar,
  hal qilinmagan murojaatlar va har bir xodim bo'yicha natija.
- **👷 Xodimlar** — biriktirish va o'chirish.
- **📌 Bugungi bronlar** — har bir bron bo'yicha holat (ochilgan / ochilmagan /
  shikoyat bor).

Xodim panelida bugungi bronlar va ochiq murojaatlar ko'rinadi — faqat o'zi
mas'ul bo'lgan xonalar bo'yicha.

## Dars jadvalini yangilash

Yangi semestrda `TimeTable 2026_2027.xlsx` faylini almashtiring va botga
`/reload` yuboring (faqat administrator). Xonalar va darslar qaytadan yuklanadi;
bronlarga tegilmaydi.

## Vaqt zonasi

Bot barcha vaqtni `TIMEZONE` bo'yicha hisoblaydi. Bu muhim: Railway va
ko'pchilik hostinglar UTC da ishlaydi — Toshkentdan 5 soat orqada. Vaqt zonasi
belgilanmasa «Bugun» tugmasi ham, eslatmalar ham noto'g'ri vaqtda ishlaydi.

## Railway'ga qo'yish

1. Loyihani GitHub'ga yuklang (`.gitignore` `.env` va `*.db` ni chiqarib
   tashlaydi).
2. Railway → **New Project → Deploy from GitHub repo**.
3. **Variables**: `BOT_TOKEN`, `ADMIN_IDS`, `TIMEZONE=Asia/Tashkent`.
4. Ishga tushirish buyrug'i `Procfile` da yozilgan: `worker: python main.py`.
   Port ochish shart emas — bot Telegram'ga o'zi ulanadi (polling).

Bitta token bilan bot faqat bitta joyda ishlashi kerak: serverga qo'ygach
kompyuterdagi nusxani to'xtating.

> SQLite fayli konteyner bilan birga o'chadi. Bronlar deploy orasida saqlanishi
> uchun Railway'da **Volume** ulab, uni `pdpuniroom.db` turgan papkaga
> biriktiring.

## Sinovlar

Bot Telegramsiz, soxta soat bilan sinaladi — token kerak emas:

```
python test_bot.py
```

Vaqtinchalik papkada ishlaydi, asosiy bazaga tegmaydi. 96 ta tekshiruv:
ro'yxatdan o'tish, bron to'siqlari (dars, band slot, o'tgan vaqt), xodim
biriktirish va qavat bo'yicha yo'naltirish, ochish eslatmasi, fikr so'rovi,
shikoyat eskalatsiyasi va takroriy eslatmalar, bronlar tarixi, panellar va
ruxsatlar, hamda xonalar bo'limida faqat bo'sh xonalar chiqishi.

## Eski bazadan o'tish

Avvalgi versiyada yaratilgan `pdpuniroom.db` o'zi yangilanadi: yetishmayotgan
ustunlar qo'shiladi, `UNIQUE(room_num, booking_date, slot_idx)` cheklovi esa
qisman indeksga almashtiriladi — bekor qilingan bron tarixda qolishi va o'sha
vaqtni boshqa talaba band qila olishi uchun. Mavjud bronlar saqlanib qoladi.

## Fayllar

| Fayl | Vazifasi |
|---|---|
| `main.py` | Botning hammasi: baza, handlerlar, rejalashtiruvchi |
| `TimeTable 2026_2027.xlsx` | Dars jadvali manbasi |
| `test_bot.py` | Avtomatik sinovlar |
| `.env.example` | Sozlamalar namunasi |
| `Procfile` | Serverda ishga tushirish buyrug'i |
