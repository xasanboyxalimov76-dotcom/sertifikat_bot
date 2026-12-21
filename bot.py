

import asyncio
import io
import logging
import os
import sqlite3
import zipfile
from datetime import date, datetime, timedelta, timezone
from string import capwords

from aiogram import Bot, Dispatcher, F, Router
from aiogram.filters import Command
from aiogram.fsm.context import FSMContext
from aiogram.fsm.state import State, StatesGroup
from aiogram.types import (
    BufferedInputFile,
    KeyboardButton,
    Message,
    ReplyKeyboardMarkup,
    ReplyKeyboardRemove,
)
from openpyxl import load_workbook
from PIL import Image, ImageDraw, ImageFont


ADMIN_IDS = [8090420618,5616006343,368959240,6094051871]
RAQAM_BOSHLANISH = 394
RAQAM_PREFIKS = "IC"
SERTIFIKAT_FORMATI = "pdf"


BOT_TOKEN = os.getenv("BOT_TOKEN", "6128747426:AAHfezMqnEMn83kZ2TV-hUVgSgYCRwlicP4").strip(" \"'")


_env_admins = os.getenv("ADMIN_IDS", "").strip(" \"'")
if _env_admins:
    ADMIN_IDS = [int(x) for x in _env_admins.replace(" ", "").split(",") if x.isdigit()]
ADMIN_IDS = set(int(x) for x in ADMIN_IDS)

BASE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(BASE, "templates", "sertifikat.png")  # toza shablon (954x680)
FONT_ISM = os.path.join(BASE, "fonts", "ism.otf")
FONT_MATN = os.path.join(BASE, "fonts", "matn.ttf")
FONT_SANA = os.path.join(BASE, "fonts", "sana.ttf")
DB_FILE = os.path.join(BASE, "sertifikatlar.db")   # berilgan sertifikatlar bazasi

TZ = timezone(timedelta(hours=5))  # Toshkent (UTC+5)
MAX_EXCEL_ROWS = 200

# Bo'lim tugmasi -> sertifikatga yoziladigan yo'nalish nomi
COURSES = {
    "Savodxonlik": "Kompyuter Savodxonlik",
    "Backend": "Backend Dasturlash",
    "Frontend": "Frontend Dasturlash",
}

# Matn joylashuvi (shablon 954x680 piksel uchun). Surilish kerak bo'lsa shu yerni o'zgartiring.
# cx = matn markazi (x), by = matn chizig'i (baseline, y)
ISM = dict(cx=478, by=287, size=44, max_width=560, color=(0, 0, 0))
MATN = dict(cx=478, by=391, size=29, color=(9, 9, 10), gap=6)   # "<Yo'nalish> kursini muvaffaqqiyatli"
YONALISH_RANGI = (62, 94, 135)                                    # yo'nalish nomi rangi (ko'k)
RAQAM = dict(cx=456, by=585, size=26, color=(60, 60, 60))
SANA = dict(cx=646, by=585, size=26, color=(60, 60, 60))

# ---------------------------------------------------------------------------
# TUGMALAR (faqat admin uchun)
# ---------------------------------------------------------------------------
tugmalar = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="Savodxonlik"), KeyboardButton(text="Backend")],
        [KeyboardButton(text="Frontend"), KeyboardButton(text="chiqish")],
    ],
    resize_keyboard=True,
)
tugmalar2 = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="Ism familya orqali"), KeyboardButton(text="Excel fayl orqali")],
        [KeyboardButton(text="chiqish")],
    ],
    resize_keyboard=True,
)


class Holat(StatesGroup):
    bolim_tanlandi = State()
    ism_kutilmoqda = State()
    excel_kutilmoqda = State()


dp = Dispatcher()
admin_router = Router()   # faqat adminlar uchun
user_router = Router()    # oddiy foydalanuvchilar uchun
admin_router.message.filter(F.from_user.id.in_(ADMIN_IDS))


# ---------------------------------------------------------------------------
# BAZA (SQLite) -- berilgan sertifikatlar shu yerda saqlanadi
# ---------------------------------------------------------------------------
def _db() -> sqlite3.Connection:
    con = sqlite3.connect(DB_FILE)
    con.execute(
        """CREATE TABLE IF NOT EXISTS sertifikatlar (
               raqam      INTEGER PRIMARY KEY,
               ism        TEXT NOT NULL,
               bolim      TEXT NOT NULL,
               sana       TEXT NOT NULL,
               yaratilgan TEXT NOT NULL
           )"""
    )
    return con


def raqam_matni(n: int) -> str:
    return f"{RAQAM_PREFIKS}{n:04d}"


def idni_oqish(matn: str):
    """'IC0393', 'ic 393' yoki '393' -> 393. Noto'g'ri bo'lsa None."""
    t = (matn or "").strip().upper().replace(" ", "")
    if t.startswith(RAQAM_PREFIKS.upper()):
        t = t[len(RAQAM_PREFIKS):]
    if t.isdigit() and len(t) <= 9:
        return int(t)
    return None


def yangi_yozuv(ism: str, bolim: str, sana: str) -> int:
    """Keyingi raqamni band qilib, bazaga yozadi va raqamni qaytaradi."""
    con = _db()
    try:
        with con:
            oxirgi = con.execute("SELECT MAX(raqam) FROM sertifikatlar").fetchone()[0] or 0
            raqam = max(oxirgi + 1, RAQAM_BOSHLANISH)
            con.execute(
                "INSERT INTO sertifikatlar (raqam, ism, bolim, sana, yaratilgan) VALUES (?,?,?,?,?)",
                (raqam, ism, bolim, sana, datetime.now(TZ).isoformat(timespec="seconds")),
            )
        return raqam
    finally:
        con.close()


def yozuvni_olish(raqam: int):
    con = _db()
    try:
        return con.execute(
            "SELECT ism, bolim, sana FROM sertifikatlar WHERE raqam=?", (raqam,)
        ).fetchone()
    finally:
        con.close()


def yozuvlarni_ochirish(raqamlar) -> None:
    con = _db()
    try:
        with con:
            con.executemany("DELETE FROM sertifikatlar WHERE raqam=?", [(r,) for r in raqamlar])
    finally:
        con.close()


def oxirgi_yozuvlar(n: int = 20):
    con = _db()
    try:
        return con.execute(
            "SELECT raqam, ism, bolim, sana FROM sertifikatlar ORDER BY raqam DESC LIMIT ?", (n,)
        ).fetchall()
    finally:
        con.close()


# ---------------------------------------------------------------------------
# SERTIFIKAT YASASH
# ---------------------------------------------------------------------------
def sertifikat_yasash(bolim: str, ism: str, sana: str, raqam: str) -> bytes:
    img = Image.open(TEMPLATE).convert("RGB")
    d = ImageDraw.Draw(img)

    # 1) Ism familya (uzun bo'lsa shrift kichrayadi)
    size = ISM["size"]
    while True:
        f = ImageFont.truetype(FONT_ISM, size)
        if d.textlength(ism, font=f) <= ISM["max_width"] or size <= 20:
            break
        size -= 1
    d.text((ISM["cx"], ISM["by"]), ism, font=f, fill=ISM["color"], anchor="ms")

    # 2) "<Yo'nalish> kursini muvaffaqqiyatli" -- yo'nalish ko'k, qolgani qora, butun qator markazda
    f = ImageFont.truetype(FONT_MATN, MATN["size"])
    yonalish = COURSES.get(bolim, bolim)
    qolgan = " kursini muvaffaqqiyatli"
    w1 = d.textlength(yonalish, font=f)
    w2 = d.textlength(qolgan, font=f)
    gap = MATN["gap"]
    x0 = MATN["cx"] - (w1 + gap + w2) / 2
    d.text((x0, MATN["by"]), yonalish, font=f, fill=YONALISH_RANGI, anchor="ls")
    d.text((x0 + w1 + gap, MATN["by"]), qolgan, font=f, fill=MATN["color"], anchor="ls")

    # 3) Sana va raqam
    f = ImageFont.truetype(FONT_SANA, SANA["size"])
    d.text((SANA["cx"], SANA["by"]), sana, font=f, fill=SANA["color"], anchor="ms")
    d.text((RAQAM["cx"], RAQAM["by"]), raqam, font=f, fill=RAQAM["color"], anchor="ms")

    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return buf.getvalue()


def pdf_ga(png_bytes: bytes) -> bytes:
    """PNG sertifikatni A4 albom (gorizontal) o'lchamdagi PDF ga aylantiradi."""
    img = Image.open(io.BytesIO(png_bytes)).convert("RGB")
    buf = io.BytesIO()
    img.save(buf, format="PDF", resolution=img.width / 11.69)  # A4 albom eni = 11.69 dyuym
    return buf.getvalue()


def chiqish_fayllari(nom: str, png_bytes: bytes) -> list:
    """SERTIFIKAT_FORMATI ga qarab yuboriladigan fayllar: [(fayl_nomi, bytes), ...]"""
    fmt = SERTIFIKAT_FORMATI.lower()
    fayllar = []
    if fmt in ("pdf", "ikkalasi"):
        fayllar.append((f"{nom}.pdf", pdf_ga(png_bytes)))
    if fmt in ("png", "ikkalasi"):
        fayllar.append((f"{nom}.png", png_bytes))
    return fayllar


def bugungi_sana() -> str:
    return datetime.now(TZ).strftime("%d.%m.%Y")


def sanani_formatlash(qiymat) -> str:
    """Excel B ustunidagi sanani dd.mm.yyyy ko'rinishiga keltiradi."""
    if isinstance(qiymat, (datetime, date)):
        return qiymat.strftime("%d.%m.%Y")
    return str(qiymat).strip()


def ismni_tozalash(matn: str) -> str:
    return capwords(" ".join(matn.split()))


def fayl_nomi(ism: str) -> str:
    xavfsiz = "".join(c if c.isalnum() or c in " _-" else "_" for c in ism)
    return xavfsiz.strip().replace(" ", "_") or "sertifikat"


# ---------------------------------------------------------------------------
# UMUMIY: ID bo'yicha sertifikatni qayta yuborish (admin ham, foydalanuvchi ham)
# ---------------------------------------------------------------------------
async def id_bilan_yuborish(message: Message, matn: str):
    n = idni_oqish(matn)
    if n is None:
        return await message.answer(
            "ID noto'g'ri ko'rinishda.\n"
            f"Sertifikatingizdagi ID raqamni yuboring, masalan: {raqam_matni(RAQAM_BOSHLANISH)}"
        )
    yozuv = yozuvni_olish(n)
    if not yozuv:
        return await message.answer(
            f"❌ {raqam_matni(n)} raqamli sertifikat topilmadi.\n"
            "ID ni tekshirib, qayta yuboring."
        )
    ism, bolim, sana = yozuv
    wait = await message.answer("⏳ Sertifikat tayyorlanmoqda...")
    try:
        rasm = await asyncio.to_thread(sertifikat_yasash, bolim, ism, sana, raqam_matni(n))
    except Exception:
        logging.exception("Sertifikatni qayta yasashda xatolik")
        await wait.delete()
        return await message.answer("Xatolik yuz berdi. Keyinroq qayta urinib ko'ring.")
    await wait.delete()
    chiqish = chiqish_fayllari(fayl_nomi(ism), rasm)
    caption = f"✅ {ism} — {COURSES.get(bolim, bolim)}\n№ {raqam_matni(n)} | {sana}"
    for i, (nom, data) in enumerate(chiqish):
        await message.answer_document(
            BufferedInputFile(data, filename=nom),
            caption=caption if i == len(chiqish) - 1 else None,
        )


# ---------------------------------------------------------------------------
# HAMMA UCHUN: /id  (o'zingizning Telegram ID ingizni bilish)
# ---------------------------------------------------------------------------
@dp.message(Command("id"))
async def mening_idim(message: Message):
    await message.answer(f"Sizning Telegram ID ingiz: <code>{message.from_user.id}</code>", parse_mode="HTML")


# ---------------------------------------------------------------------------
# ADMIN HANDLERLARI
# ---------------------------------------------------------------------------
@admin_router.message(Command("start"))
async def admin_start(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "Assalomu aleykum, admin. Kerakli bo'limni tanlang.\n\n"
        "Berilgan sertifikatlarni ko'rish: /royxat\n"
        "ID bo'yicha qayta yuklash: ID ni yozib yuboring (masalan IC0393)",
        reply_markup=tugmalar,
    )


@admin_router.message(Command("royxat"))
async def admin_royxat(message: Message):
    qatorlar = oxirgi_yozuvlar(20)
    if not qatorlar:
        return await message.answer("Hali sertifikat berilmagan.")
    matn = "Oxirgi sertifikatlar:\n\n" + "\n".join(
        f"{raqam_matni(r)} — {ism} — {bolim} — {sana}" for r, ism, bolim, sana in qatorlar
    )
    await message.answer(matn)


@admin_router.message(F.text.lower() == "chiqish")
async def admin_chiqish(message: Message, state: FSMContext):
    data = await state.get_data()
    await state.clear()
    if data.get("bolim"):
        await message.answer("Asosiy menyu", reply_markup=tugmalar)
    else:
        await message.answer("Xayr! Qayta boshlash uchun /start bosing.", reply_markup=ReplyKeyboardRemove())


@admin_router.message(F.text.in_(COURSES.keys()))
async def bolim_tanlash(message: Message, state: FSMContext):
    await state.clear()
    await state.update_data(bolim=message.text)
    await state.set_state(Holat.bolim_tanlandi)
    await message.answer(f"«{message.text}» bo'limi. Kerakli usulni tanlang", reply_markup=tugmalar2)


@admin_router.message(F.text == "Ism familya orqali")
async def ism_usuli(message: Message, state: FSMContext):
    if not (await state.get_data()).get("bolim"):
        return await message.answer("Avval bo'limni tanlang", reply_markup=tugmalar)
    await state.set_state(Holat.ism_kutilmoqda)
    await message.answer("Ism familyani kiriting")


@admin_router.message(F.text == "Excel fayl orqali")
async def excel_usuli(message: Message, state: FSMContext):
    if not (await state.get_data()).get("bolim"):
        return await message.answer("Avval bo'limni tanlang", reply_markup=tugmalar)
    await state.set_state(Holat.excel_kutilmoqda)
    await message.answer(
        "Excel faylni (.xlsx) yuboring.\n\n"
        "• A ustun — ism familya (har qatorda bittadan)\n"
        "• B ustun — sana (ixtiyoriy). Bo'sh qolsa bugungi sana yoziladi."
    )


@admin_router.message(Holat.ism_kutilmoqda, F.text)
async def ism_qabul(message: Message, state: FSMContext):
    # Admin ism o'rniga ID yozib yuborsa (masalan IC0394) -- bu ism emas, qayta yuklash so'rovi
    if idni_oqish(message.text) is not None:
        return await id_bilan_yuborish(message, message.text)
    ism = ismni_tozalash(message.text)
    if len(ism) < 3 or len(ism) > 60:
        return await message.answer("Ism familya 3 dan 60 gacha belgi bo'lishi kerak. Qayta kiriting.")

    bolim = (await state.get_data())["bolim"]
    sana = bugungi_sana()
    wait = await message.answer("⏳ Sertifikat tayyorlanmoqda...")
    n = yangi_yozuv(ism, bolim, sana)
    try:
        rasm = await asyncio.to_thread(sertifikat_yasash, bolim, ism, sana, raqam_matni(n))
    except Exception:
        logging.exception("Sertifikat yasashda xatolik")
        yozuvlarni_ochirish([n])
        await wait.delete()
        return await message.answer("Xatolik yuz berdi. Shablon va shriftlar o'z joyida ekanini tekshiring.")

    await wait.delete()
    chiqish = chiqish_fayllari(fayl_nomi(ism), rasm)
    caption = (
        f"✅ {ism} — {COURSES[bolim]}\n"
        f"ID: {raqam_matni(n)} | {sana}\n\n"
        "Foydalanuvchi shu ID orqali sertifikatini qayta yuklab olishi mumkin.\n"
        "Yana ism yuborishingiz mumkin."
    )
    for i, (nom, data) in enumerate(chiqish):
        await message.answer_document(
            BufferedInputFile(data, filename=nom),
            caption=caption if i == len(chiqish) - 1 else None,
        )


@admin_router.message(Holat.excel_kutilmoqda, F.document)
async def excel_qabul(message: Message, state: FSMContext, bot: Bot):
    doc = message.document
    if not (doc.file_name or "").lower().endswith(".xlsx"):
        return await message.answer("Faqat .xlsx formatdagi fayl yuboring.")

    bolim = (await state.get_data())["bolim"]
    wait = await message.answer("⏳ Fayl o'qilmoqda...")
    buf = io.BytesIO()
    await bot.download(doc, destination=buf)
    buf.seek(0)

    try:
        wb = load_workbook(buf, read_only=True, data_only=True)
        ws = wb.active
        royxat = []  # (ism, sana)
        for i, row in enumerate(ws.iter_rows(min_row=1, max_col=2, values_only=True)):
            ism_q = row[0] if len(row) > 0 else None
            sana_q = row[1] if len(row) > 1 else None
            if ism_q is None or not str(ism_q).strip():
                continue
            matn = str(ism_q).strip()
            if i == 0 and matn.lower() in ("ism", "ism familya", "ism familyasi", "fio", "f.i.o", "name", "full name"):
                continue
            sana = sanani_formatlash(sana_q) if sana_q not in (None, "") else bugungi_sana()
            royxat.append((ismni_tozalash(matn), sana))
        wb.close()
    except Exception:
        logging.exception("Excel o'qishda xatolik")
        await wait.delete()
        return await message.answer("Faylni o'qib bo'lmadi. To'g'ri .xlsx fayl ekanini tekshiring.")

    if not royxat:
        await wait.delete()
        return await message.answer("Faylda ism topilmadi. Ismlar A ustunida bo'lishi kerak.")
    if len(royxat) > MAX_EXCEL_ROWS:
        await wait.delete()
        return await message.answer(f"Bir martada {MAX_EXCEL_ROWS} tadan ko'p ism mumkin emas (sizda {len(royxat)} ta).")

    await wait.edit_text(f"⏳ {len(royxat)} ta sertifikat tayyorlanmoqda...")

    band_raqamlar = []
    try:
        fayllar, ishlatilgan = [], {}
        for ism, sana in royxat:
            n = yangi_yozuv(ism, bolim, sana)
            band_raqamlar.append(n)
            rasm = await asyncio.to_thread(sertifikat_yasash, bolim, ism, sana, raqam_matni(n))
            nom = fayl_nomi(ism)
            ishlatilgan[nom] = ishlatilgan.get(nom, 0) + 1
            if ishlatilgan[nom] > 1:
                nom = f"{nom}_{ishlatilgan[nom]}"
            fayllar.extend(chiqish_fayllari(nom, rasm))
    except Exception:
        logging.exception("Sertifikat yasashda xatolik")
        yozuvlarni_ochirish(band_raqamlar)
        await wait.delete()
        return await message.answer("Xatolik yuz berdi. Shablon va shriftlar o'z joyida ekanini tekshiring.")

    await wait.delete()
    oraliq = f"{raqam_matni(band_raqamlar[0])} — {raqam_matni(band_raqamlar[-1])}"

    if len(fayllar) <= 10:
        for nom, rasm in fayllar:
            await message.answer_document(BufferedInputFile(rasm, filename=nom))
        await message.answer(f"✅ ID lar: {oraliq}")
    else:
        zip_buf = io.BytesIO()
        with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for nom, rasm in fayllar:
                zf.writestr(nom, rasm)
        await message.answer_document(
            BufferedInputFile(zip_buf.getvalue(), filename=f"{bolim}_sertifikatlar.zip"),
            caption=f"✅ {len(royxat)} ta sertifikat tayyor (ZIP arxiv)\nID lar: {oraliq}",
        )
    await message.answer("Ro'yxatni /royxat orqali ko'rishingiz mumkin. Yana fayl yuborishingiz yoki «chiqish» ni bosishingiz mumkin.")


@admin_router.message(Holat.excel_kutilmoqda)
async def excel_notogri(message: Message):
    await message.answer("Iltimos, .xlsx faylni yuboring.")


@admin_router.message(F.text)
async def admin_boshqa(message: Message):
    # Admin ham ID yozib sertifikatni qayta yuklab olishi mumkin
    if idni_oqish(message.text) is not None:
        return await id_bilan_yuborish(message, message.text)
    await message.answer("Tugmalardan foydalaning yoki /start bosing.")


# ---------------------------------------------------------------------------
# ODDIY FOYDALANUVCHI HANDLERLARI -- faqat ID orqali qayta yuklash
# ---------------------------------------------------------------------------
@user_router.message(Command("start"))
async def user_start(message: Message, state: FSMContext):
    await state.clear()
    await message.answer(
        "Assalomu aleykum! 👋\n\n"
        "Sertifikatingizni olish uchun uning <b>ID raqamini</b> yuboring.\n"
        f"Masalan: <code>{raqam_matni(RAQAM_BOSHLANISH)}</code>",
        parse_mode="HTML",
        reply_markup=ReplyKeyboardRemove(),
    )


@user_router.message(F.text)
async def user_id_qabul(message: Message):
    await id_bilan_yuborish(message, message.text)


@user_router.message()
async def user_boshqa(message: Message):
    await message.answer("Iltimos, sertifikatingiz ID raqamini matn ko'rinishida yuboring (masalan IC0393).")


# ---------------------------------------------------------------------------
dp.include_router(admin_router)
dp.include_router(user_router)


async def main():
    if not BOT_TOKEN:
        raise SystemExit("BOT_TOKEN o'rnatilmagan! Masalan:  set BOT_TOKEN=123:ABC...")
    logging.basicConfig(level=logging.INFO)
    if not ADMIN_IDS:
        print("DIQQAT: ADMIN_IDS bo'sh! Botga /id yuborib o'z ID ingizni bilib oling va bot.py ning tepasiga yozing.")
    else:
        print(f"Adminlar: {sorted(ADMIN_IDS)}")
    _db().close()  # bazani tayyorlab qo'yish
    bot = Bot(token=BOT_TOKEN)
    print("Bot ishladi")
    await dp.start_polling(bot)


if __name__ == "__main__":
    asyncio.run(main())