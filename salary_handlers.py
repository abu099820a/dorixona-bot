"""
salary_handlers.py — Oylik fayllarni mudirlariga yuborish moduli
# v2.6 — ish vaqti avtomatik, manzil RU tarjima, koordinator ismi fix

Jarayon:
1. Admin /send_salaries yozadi
2. Bot ZIP faylni so'raydi
3. Admin ZIP yuboradi
4. Bot ZIP ochadi → har bir .xlsx faylni topadi
5. Fayl nomi → Filial nomi → Mudir TelegramID → yuboradi
6. Natija xabarini adminга qaytaradi

Fayl nomi formatlari qabul qilinadi:
- АСКАЯ.xlsx → "АСКАЯ" filiali
- 1-ГОР БОЛЬНИ....xlsx → "1-ГОР БОЛЬНИЦА" filiali
"""

import os
import io
import re
import json
import asyncio
import zipfile
import logging

from telegram import (
    Update, ReplyKeyboardMarkup, ReplyKeyboardRemove,
    InlineKeyboardMarkup, InlineKeyboardButton, KeyboardButton,
)
from telegram.ext import (
    MessageHandler, CommandHandler, CallbackQueryHandler,
    ContextTypes, filters, ConversationHandler,
)
from google.oauth2.service_account import Credentials
import gspread
from attendance import run_read, run_write

logger = logging.getLogger(__name__)

# ─── Sozlamalar ───────────────────────────────────────────────────────────────

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

PHARMACY_SHEET_ID = os.getenv("PHARMACY_SHEET_ID", "")
SALARY_SHEET_ID = os.getenv("SALARY_SHEET_ID", "")
FIRMS_SHEET_ID = os.getenv("FIRMS_SHEET_ID", "")
SHEETS_ID = os.getenv("SHEETS_ID", "1CfuogH-yY--y5kiBK0qXsl5AFi_Hmzj_onWcA-Qyvco")
SUPER_ADMIN_ID = 709544046   # Bosh admin — o'zgartirilmaydi
ADMIN_IDS = {SUPER_ADMIN_ID}  # Mutable set — botstart da Sheet dan to'ldiriladi
APPEAL_NOTIFY_CHAT_ID = -1004461834831  # VAKSINA MED AXBOROT Chat — faqat shu chatga yuboriladi
# Permission matrix: {telegram_id: set_of_panel_keys}
# Panel keys: "davomat", "royxat", "hisobot", "eksklyuziv", "murojaat"
ADMIN_PERMISSIONS: dict = {}
PAYMENTS_PAROL = "офис"  # Davomat bo'limi bilan bir xil umumiy parol
FIRM_UPLOAD_PAROL = os.getenv("FIRM_UPLOAD_PAROL", "офис")  # Firma otchyot yuklash paroli
PAYMENT_GROUP_ID = int(os.getenv("PAYMENT_GROUP_ID", "0"))  # Оплата хисоботи юбориладиган гуруҳ ID

# Conversation states
SAL_WAIT_ZIP = 500
REPORTS_MENU = 501
PAYMENTS_MENU = 502
PAYMENTS_PASSWORD = 503
SALARY_PHONE_WAIT = 504
FIRM_WAIT_ZIP = 505
FIRM_REG_NAME = 506
FIRM_REG_PHONE = 507
ADMIN_FIRM_LOOKUP = 508
APPEAL_MENU = 509
APPEAL_FIRM_MSG = 510
APPEAL_DORIXONA_MSG = 511
APPEAL_FIRM_TARGET = 512
APPEAL_DORIXONA_TARGET = 513
APPEAL_FIRM_NAMES = 514
APPEAL_DORIXONA_NAMES = 515
APPEAL_PASSWORD_STATE = 516
APPEAL_KOORD_CONFIRM = 580   # Koordinatorga ham yuborilsinmi? inline Ha/Yo'q
FIRM_REPORT_WAIT = 517   # Admin xlsx fayl (firma otchyoti) kutish holati
FIRM_MONTH_SELECT = 518  # Postawchik oy tanlash holati
# 519 = FIRM_REPORTS_MENU (bot.py da aniqlangan — bu yerda import qilinmaydi)
FIRM_CONTRACT_SELECT = 520     # Upload vaqtida birdan ko'p shartnoma tanlash
ADMIN_FIRM_REPORT_SEARCH = 521  # Admin firma hisobotini qidirish (ism/INN kiritadi)
ADMIN_FIRM_REPORT_CONTRACT = 522  # Admin bir necha shartnomadan birini tanlaydi
FIRM_SUPPLIER_CONTRACT_SELECT = 523  # Postawchik bir necha shartnomadan birini tanlaydi (hisobot uchun)
FIRM_PHONE_WAIT = 524               # Postawchik telefon raqamini yuborishi kutilmoqda
FIRM_ADD_NAME = 525                 # Admin yangi firma nomini kiritmoqda
FIRM_ADD_CONTRACT = 536             # Admin yangi firma shartnoma raqamini kiritmoqda
FIRM_ADD_USERNAME = 526             # Admin firma vakili @username ni kiritmoqda
OPLATA_FILE = 527                   # Oплата: admin xlsx fayl yuborishi kutilmoqda
OPLATA_KARZ = 528                   # Оплата: admin карз miqdorini kiritishi kutilmoqda
FIRM_UPLOAD_MONTH_PICK = 529        # Admin qaysi oy uchun fayl yuklayotganini tanlaydi
FIRM_GET_MONTH_PICK = 530           # Firma/admin qaysi oy hisobotini olmoqchi tanlaydi
FIRMA_TID_SELECT = 531              # Postawchik bir nechta firma orasidan birini tanlaydi (TelegramID bo'yicha)
ADMIN_LIST_STATE = 532              # Super admin adminlar ro'yxatini boshqaradi
FIRMA_PHONE_CONTRACT_SELECT = 535   # Postawchik telefon orqali kirganda bir nechta shartnomadan birini tanlaydi
ADMIN_NEW_ID = 533                  # Super admin yangi admin ID kiritadi
ADMIN_NEW_NAME = 534                # Super admin yangi admin ismini kiritadi
DORIXONA_ADD_STEP = 537             # Admin yangi dorixona (filial) qo'shmoqda — qadam-qadam
DORIXONA_EDIT_SELECT = 538          # Admin tahrirlash uchun filial tanlaydi
DORIXONA_EDIT_FIELD = 539           # Admin qaysi maydonni o'zgartirish kerakligini tanlaydi
DORIXONA_EDIT_VALUE = 540           # Admin yangi qiymat kiritadi (matn yoki lokatsiya)
DORIXONA_KANAL_STEP = 541           # Admin kanalga yuborish uchun filial raqam kiritadi


# ─── Google Sheets ────────────────────────────────────────────────────────────

_CACHED_CLIENT = None

def _get_client():
    global _CACHED_CLIENT
    if _CACHED_CLIENT is not None:
        return _CACHED_CLIENT
    creds_json = os.getenv("GOOGLE_CREDENTIALS")
    if creds_json:
        info = json.loads(creds_json)
        creds = Credentials.from_service_account_info(info, scopes=SCOPES)
    else:
        creds = Credentials.from_service_account_file("credentials.json", scopes=SCOPES)
    _CACHED_CLIENT = gspread.authorize(creds)
    return _CACHED_CLIENT


# ─── Admin boshqaruvi (Permission matrix) ────────────────────────────────────
# "Adminlar" varaq tuzilishi:
#   A: TelegramID | B: Ismi | C: Davomat | D: Ro'yxat |
#   E: Hisobot olish | F: Hisobot yuklash | G: Firma qo'shish |
#   H: Eksklyuziv | I: Murojaat | J: Email (ixtiyoriy)
# Panel * belgisi bo'lgan ustun o'sha adminga ko'rinadi.
# J: Email — adminning Claude'ga kiradigan Gmail'i. Claude «Claude_vazifa» varag'ining
#    «Kim yaratdi» ustuniga Telegram ID o'rniga shu email'ni yozsa ham bo'ladi.
PANEL_COLS = {
    "davomat":         2,   # ustun indeksi (0-indexed)
    "royxat":          3,
    "hisobot_olish":   4,
    "hisobot_yuklash": 5,
    "firma_qoshish":   6,
    "eksklyuziv":      7,
    "murojaat":        8,
}
PANEL_HEADERS = [
    "TelegramID", "Ismi", "Davomat", "Ro'yxat",
    "Hisobot olish", "Hisobot yuklash", "Firma qo'shish",
    "Eksklyuziv", "Murojaat"
]


def _get_adminlar_ws():
    """SHEETS_ID → 'Adminlar' varag'ini qaytaradi. Yo'q bo'lsa yaratadi."""
    client = _get_client()
    sh = client.open_by_key(SHEETS_ID)
    try:
        ws = sh.worksheet("Adminlar")
        # Sarlavha yangiligini tekshiramiz (eski 4-ustunli format bo'lsa kengaytiramiz)
        first_row = ws.row_values(1)
        if len(first_row) < len(PANEL_HEADERS):
            ws.resize(rows=200, cols=len(PANEL_HEADERS))
            ws.update("A1", [PANEL_HEADERS])
            logger.info("[ADMIN] Adminlar varag'i yangi formatga o'tkazildi")
        return ws
    except Exception:
        ws = sh.add_worksheet(title="Adminlar", rows=200, cols=len(PANEL_HEADERS))
        ws.append_row(PANEL_HEADERS)
        return ws


def reload_admin_permissions():
    """
    SHEETS_ID → 'Adminlar' varag'idan ruxsatlar matritsasini yuklab
    ADMIN_PERMISSIONS va ADMIN_IDS ni yangilaydi.
    Bot ishga tushganda va o'zgarishlardan keyin chaqiriladi.
    """
    global ADMIN_PERMISSIONS
    try:
        ws = _get_adminlar_ws()
        rows = ws.get_all_values()
        new_ids = {SUPER_ADMIN_ID}
        new_perms = {}
        for row in rows[1:]:
            if not row or not row[0].strip().lstrip("-").isdigit():
                continue
            tid = int(row[0].strip())
            new_ids.add(tid)
            panels = set()
            for panel_key, col_idx in PANEL_COLS.items():
                if len(row) > col_idx and str(row[col_idx]).strip() == "*":
                    panels.add(panel_key)
            new_perms[tid] = panels
        ADMIN_IDS.clear()
        ADMIN_IDS.update(new_ids)
        ADMIN_PERMISSIONS.clear()
        ADMIN_PERMISSIONS.update(new_perms)
        logger.info(f"[ADMIN] {len(new_ids)} ta admin, ruxsatlar: {new_perms}")
    except Exception as e:
        logger.error(f"[ADMIN] reload_admin_permissions xato: {e}")


# Qadimiy nom bilan ham chaqirish mumkin bo'lsin (bot.py import uchun)
def reload_admin_ids():
    reload_admin_permissions()


def has_panel(uid: int, panel: str) -> bool:
    """
    uid ushbu panelni ko'ra oladimi?
    Super admin har doim ko'radi.
    Boshqa adminlar — faqat ADMIN_PERMISSIONS da * bo'lsa.
    """
    if uid == SUPER_ADMIN_ID:
        return True
    return panel in ADMIN_PERMISSIONS.get(uid, set())


ADMIN_EMAIL_COL = 9   # J ustun (0-indexed). PANEL_HEADERS ga qo'shilmaydi — resize ishlamasin.


def get_admin_email_map() -> dict:
    """{'email@gmail.com': telegram_id} — «Adminlar» varag'ining J (Email) ustunidan."""
    out = {}
    try:
        for row in _get_adminlar_ws().get_all_values()[1:]:
            if len(row) > ADMIN_EMAIL_COL and row[0].strip().lstrip("-").isdigit():
                for em in re.findall(r"[\w.+-]+@[\w-]+(?:\.[\w-]+)+", row[ADMIN_EMAIL_COL]):
                    out[em.lower()] = int(row[0].strip())
    except Exception as e:
        logger.error(f"[ADMIN] get_admin_email_map xato: {e}")
    return out


def add_admin_to_sheet(telegram_id: int, name: str) -> bool:
    """Yangi adminni 'Adminlar' varag'iga qo'shadi va ruxsatlarni yangilaydi."""
    try:
        ws = _get_adminlar_ws()
        rows = ws.get_all_values()
        for row in rows[1:]:
            if row and row[0].strip() == str(telegram_id):
                return False  # Allaqachon bor
        # Yangi qator: ID, Ismi, va barcha panel ustunlari bo'sh (panal tanlash admin zimmasida)
        new_row = [str(telegram_id), name] + [""] * len(PANEL_COLS)
        ws.append_row(new_row)
        ADMIN_IDS.add(telegram_id)
        logger.info(f"[ADMIN] Yangi admin qo'shildi: {name} ({telegram_id})")
        return True
    except Exception as e:
        logger.error(f"[ADMIN] add_admin_to_sheet xato: {e}")
        return False


def remove_admin_from_sheet(telegram_id: int) -> bool:
    """Adminni 'Adminlar' varag'idan o'chiradi va ma'lumotlarini tozalaydi."""
    try:
        if telegram_id == SUPER_ADMIN_ID:
            return False  # Super adminni o'chirib bo'lmaydi
        ws = _get_adminlar_ws()
        rows = ws.get_all_values()
        for i, row in enumerate(rows[1:], start=2):
            if row and row[0].strip() == str(telegram_id):
                ws.delete_rows(i)
                ADMIN_IDS.discard(telegram_id)
                ADMIN_PERMISSIONS.pop(telegram_id, None)
                logger.info(f"[ADMIN] Admin o'chirildi: {telegram_id}")
                return True
        return False
    except Exception as e:
        logger.error(f"[ADMIN] remove_admin_from_sheet xato: {e}")
        return False


def get_admin_list_from_sheet() -> list:
    """[(telegram_id, ismi, panel_set)] ro'yxatini qaytaradi."""
    try:
        ws = _get_adminlar_ws()
        rows = ws.get_all_values()
        result = []
        for row in rows[1:]:
            if row and row[0].strip().lstrip("-").isdigit():
                tid = int(row[0].strip())
                name = row[1].strip() if len(row) > 1 else "Noma'lum"
                panels = set()
                for panel_key, col_idx in PANEL_COLS.items():
                    if len(row) > col_idx and str(row[col_idx]).strip() == "*":
                        panels.add(panel_key)
                result.append((tid, name, panels))
        return result
    except Exception as e:
        logger.error(f"[ADMIN] get_admin_list_from_sheet xato: {e}")
        return []


def admin_list_keyboard(language):
    return ReplyKeyboardMarkup([
        ["➕ Admin qo'shish" if language == "uz" else "➕ Добавить админа"],
        ["➖ Admin o'chirish" if language == "uz" else "➖ Удалить админа"],
        ["⬅️ Orqaga" if language == "uz" else "⬅️ Назад"],
    ], resize_keyboard=True)


async def admin_list_enter(update, ctx):
    """'👥 Adminlar' tugmasi bosilganda — faqat super admin."""
    language = ctx.user_data.get("lang", "uz")
    uid = update.effective_user.id
    if uid != SUPER_ADMIN_ID:
        return None

    # "Adminlar" varag'ida qo'lda qilingan o'zgarishlar (* belgilar) shu zahoti kuchga kirsin
    await run_read(reload_admin_permissions)
    admins = await run_read(get_admin_list_from_sheet)
    # DIQQAT: panel kalitlarida "_" bor (hisobot_olish ...) — Markdown'da xabar rad etilib,
    # bot javob bermay qolardi. Shuning uchun hammasi chiroyli nomga o'giriladi va
    # xato bo'lsa oddiy matn bilan yuboriladi.
    panel_name_map = {
        "davomat": "Davomat", "royxat": "Ro'yxat",
        "hisobot_olish": "Hisobot olish", "hisobot_yuklash": "Hisobot yuklash",
        "firma_qoshish": "Firma qo'shish", "hisobot": "Hisobot",
        "eksklyuziv": "Eksklyuziv", "murojaat": "Murojaat",
    }
    lines = [f"👑 Super admin: {SUPER_ADMIN_ID} (siz)"]
    for tid, name, panels in admins:
        panel_str = ", ".join(panel_name_map.get(p, p.replace("_", " ")) for p in sorted(panels)) if panels else "—"
        lines.append(f"👤 {name} — `{tid}`\n   Panellar: {panel_str}")
    text = "*👥 Adminlar ro'yxati:*\n\n" + "\n".join(lines) if language == "uz" \
        else "*👥 Список админов:*\n\n" + "\n".join(lines)

    try:
        await update.message.reply_text(
            text, parse_mode="Markdown",
            reply_markup=admin_list_keyboard(language)
        )
    except Exception:
        await update.message.reply_text(
            text.replace("*", "").replace("`", ""),
            reply_markup=admin_list_keyboard(language)
        )
    return ADMIN_LIST_STATE


async def admin_list_handler(update, ctx):
    language = ctx.user_data.get("lang", "uz")
    txt = update.message.text
    uid = update.effective_user.id
    from bot import main_keyboard, get_lang, MENU, ADMIN_PANEL, admin_panel_keyboard, T as BT

    if uid != SUPER_ADMIN_ID:
        return MENU

    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"
    add_txt  = "➕ Admin qo'shish" if language == "uz" else "➕ Добавить админа"
    del_txt  = "➖ Admin o'chirish" if language == "uz" else "➖ Удалить админа"

    if txt == back_txt:
        await update.message.reply_text(
            BT[language]["admin_panel_menu"],
            parse_mode="Markdown",
            reply_markup=admin_panel_keyboard(language, is_super=True)
        )
        return ADMIN_PANEL

    elif txt == add_txt:
        await update.message.reply_text(
            "Yangi adminning *Telegram ID* sini yozing, *kontaktini* yuboring "
            "yoki uning biror xabarini *forward* qiling:\n_(Botga /start bosgan bo'lishi kerak)_"
            if language == "uz" else
            "Отправьте *Telegram ID* нового админа, его *контакт* "
            "или *перешлите* его сообщение:\n_(Должен был нажать /start боту)_",
            parse_mode="Markdown",
            reply_markup=ReplyKeyboardMarkup([["⬅️ Orqaga" if language == "uz" else "⬅️ Назад"]],
                                              resize_keyboard=True)
        )
        return ADMIN_NEW_ID

    elif txt == del_txt:
        admins = await run_read(get_admin_list_from_sheet)
        if not admins:
            await update.message.reply_text("Qo'shilgan adminlar yo'q." if language == "uz"
                                             else "Нет добавленных админов.")
            return ADMIN_LIST_STATE
        kb_rows = []
        for tid, name, _ in admins:
            kb_rows.append([InlineKeyboardButton(
                f"🗑 {name} ({tid})",
                callback_data=f"deladmin:{tid}"
            )])
        from telegram import InlineKeyboardMarkup as IKM
        await update.message.reply_text(
            "O'chirish uchun adminni tanlang:" if language == "uz"
            else "Выберите админа для удаления:",
            reply_markup=IKM(kb_rows)
        )
        return ADMIN_LIST_STATE

    return ADMIN_LIST_STATE


async def admin_new_id_handler(update, ctx):
    language = ctx.user_data.get("lang", "uz")
    msg = update.message
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"
    suggested_name = ""

    # 1) Kontakt yuborilgan bo'lsa — undan Telegram ID olinadi
    if msg.contact:
        new_id = msg.contact.user_id
        suggested_name = " ".join(x for x in [msg.contact.first_name, msg.contact.last_name] if x).strip()
        if not new_id:
            await msg.reply_text(
                "❌ Bu kontaktda Telegram ID yo'q (raqam Telegram'ga ulanmagan yoki "
                "telefoningizda saqlanmagan).\nID raqamini yozib yuboring yoki "
                "xodimning xabarini forward qiling."
                if language == "uz" else
                "❌ В этом контакте нет Telegram ID.\nОтправьте ID цифрами или перешлите сообщение сотрудника."
            )
            return ADMIN_NEW_ID
    # 2) Xodimning xabari forward qilingan bo'lsa
    elif (getattr(msg, "forward_date", None) or getattr(msg, "forward_origin", None)
          or getattr(msg, "forward_sender_name", None)):
        sender = getattr(msg, "forward_from", None)          # PTB 20.x
        if sender is None and getattr(msg, "forward_origin", None) is not None:
            sender = getattr(msg.forward_origin, "sender_user", None)   # PTB 21+
        if not sender:
            await msg.reply_text(
                "❌ Xodim maxfiylik sozlamasi tufayli ID ko'rinmadi.\nKontakt yoki ID raqamini yuboring."
                if language == "uz" else
                "❌ ID скрыт настройками приватности.\nОтправьте контакт или ID цифрами."
            )
            return ADMIN_NEW_ID
        new_id = sender.id
        suggested_name = (sender.full_name or "").strip()
    # 3) Oddiy matn — ID raqam
    else:
        txt = (msg.text or "").strip()
        if txt == back_txt:
            return await admin_list_enter(update, ctx)
        try:
            new_id = int(txt.lstrip("-"))
        except ValueError:
            await msg.reply_text(
                "❌ ID raqamini (masalan: 123456789) yoki kontaktni yuboring."
                if language == "uz" else
                "❌ Отправьте ID цифрами (например: 123456789) или контакт."
            )
            return ADMIN_NEW_ID

    if new_id == SUPER_ADMIN_ID:
        await update.message.reply_text("✅ Bu allaqachon super admin.")
        return ADMIN_LIST_STATE

    ctx.user_data["new_admin_id"] = new_id
    kb_rows = [[suggested_name]] if suggested_name else []
    kb_rows.append([back_txt])
    await update.message.reply_text(
        f"ID: `{new_id}`\n\nAdmin *ismini* kiriting"
        + (" yoki pastdagi tugmani bosing:" if suggested_name else ":")
        if language == "uz" else
        f"ID: `{new_id}`\n\nВведите *имя* админа"
        + (" или нажмите кнопку ниже:" if suggested_name else ":"),
        parse_mode="Markdown",
        reply_markup=ReplyKeyboardMarkup(kb_rows, resize_keyboard=True)
    )
    return ADMIN_NEW_NAME


async def admin_new_name_handler(update, ctx):
    language = ctx.user_data.get("lang", "uz")
    txt = (update.message.text or "").strip()
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"

    if txt == back_txt:
        return await admin_list_enter(update, ctx)

    new_id = ctx.user_data.pop("new_admin_id", None)
    if not new_id:
        return await admin_list_enter(update, ctx)

    ok = await run_write(add_admin_to_sheet, new_id, txt)
    if ok:
        await update.message.reply_text(
            f"✅ *{txt}* admin sifatida qo'shildi!" if language == "uz"
            else f"✅ *{txt}* добавлен как админ!",
            parse_mode="Markdown"
        )
    else:
        await update.message.reply_text("⚠️ Bu admin allaqachon ro'yxatda." if language == "uz"
                                         else "⚠️ Этот админ уже в списке.")
    return await admin_list_enter(update, ctx)


async def admin_delete_callback(update, ctx):
    """'🗑 Admin' inline tugmasi bosilganda."""
    query = update.callback_query
    await query.answer()
    language = ctx.user_data.get("lang", "uz")
    _, tid_str = query.data.split(":", 1)
    tid = int(tid_str)

    ok = await run_write(remove_admin_from_sheet, tid)
    if ok:
        await query.edit_message_text(
            f"✅ Admin `{tid}` o'chirildi." if language == "uz"
            else f"✅ Админ `{tid}` удалён.",
            parse_mode="Markdown"
        )
    else:
        await query.edit_message_text("❌ O'chirib bo'lmadi (super admin yoki topilmadi).")


def get_admin_mgmt_states():
    from telegram.ext import MessageHandler, CallbackQueryHandler, filters
    return {
        ADMIN_LIST_STATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_list_handler)],
        ADMIN_NEW_ID:     [MessageHandler((filters.TEXT | filters.CONTACT | filters.FORWARDED) & ~filters.COMMAND,
                                          admin_new_id_handler)],
        ADMIN_NEW_NAME:   [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_new_name_handler)],
    }


def get_admin_mgmt_callbacks():
    from telegram.ext import CallbackQueryHandler
    return [CallbackQueryHandler(admin_delete_callback, pattern=r"^deladmin:")]


def get_mudir_map() -> dict:
    """
    Farmatsevtlar Sheets dan filial nomi → mudir TelegramID lug'atini qaytaradi.
    Faqat "Dorixona mudiri" lavozimli xodimlar.
    
    Returns: {"АСКАЯ": "123456789", "АНТЕЙ": "987654321", ...}
    """
    try:
        client = _get_client()
        ws = client.open_by_key(PHARMACY_SHEET_ID).worksheet("Farmatsevtlar")
        records = ws.get_all_records()

        mudir_map = {}
        for row in records:
            lavozim = str(row.get("Lavozim", "")).strip().lower()
            if "mudiri" not in lavozim and "директор" not in lavozim.lower():
                continue

            filial_full = str(row.get("Filial", "")).strip()
            telegram_id = str(row.get("TelegramID", "")).strip()

            if not filial_full or not telegram_id or telegram_id in ("", "0"):
                continue

            # Filial nomidan "0 - АСКАЯ" → "АСКАЯ" ajratish
            # Ham to'liq nom, ham qisqa nom bilan saqlash
            mudir_map[filial_full.upper()] = telegram_id

            # Raqamsiz nom ham (masalan: "АСКАЯ")
            short = re.sub(r"^\d+\s*[-–]\s*", "", filial_full).strip().upper()
            if short:
                mudir_map[short] = telegram_id

        logger.info(f"[SAL] {len(mudir_map)} ta mudir topildi")
        return mudir_map

    except Exception as e:
        logger.error(f"[SAL] Mudir map xato: {e}")
        return {}


def find_telegram_id(filename: str, mudir_map: dict) -> str | None:
    """
    Fayl nomidan filial nomini topadi va TelegramID ni qaytaradi.
    
    "АСКАЯ.xlsx" → "АСКАЯ" → TelegramID
    "1-ГОР БОЛЬНИ....xlsx" → shunga o'xshash nom qidiradi
    """
    # .xlsx kengaytmasini olib tashlash
    name = re.sub(r"\.xlsx?$", "", filename, flags=re.IGNORECASE).strip().upper()

    # To'g'ridan-to'g'ri mos kelsa
    if name in mudir_map:
        return mudir_map[name]

    # Qisman mos kelishni qidirish (fayl nomi qisqartirilgan bo'lishi mumkin)
    for key, tid in mudir_map.items():
        if name in key or key in name:
            return tid

    # Birinchi so'z bo'yicha qidirish
    first_word = name.split()[0] if name.split() else ""
    if first_word:
        for key, tid in mudir_map.items():
            if key.startswith(first_word):
                return tid

    return None


SALARY_WS_NAME = "Oylik"
AKSIYA_WS_NAME = "Aksiya"

# Maosh jadvalidagi ustunlar (pozitsiya bo'yicha, 1-indeksda) — YANGI format
# (Davomat jadvaliga o'xshab, alohida Filial/Ismi/Telefon ustunlari bilan):
# A=1 Filial (raqam bilan, "1 - ТАШМИ-1") | B=2 Ismi | C=3 Telefon
# D=4 Reja(keyingi oy) | E=5 Reja(joriy oy) | F=6 Savdo | G=7 Rejadan farq
# H=8 Foiz | I=9 Oylik % (bonus) | J=10 Fiksa | K=11 Reja bonusi
# L=12 Avans | M=13 Pereuchyot shtraf | N=14 Kech/erta shtraf
# O=15 Srok shtraf | P=16 Umumiy summa | Q=17 Plastik kartaga tushadigan
SAL_COL_FILIAL = 1
SAL_COL_ISMI = 2
SAL_COL_TELEFON = 3
SAL_COL_REJA_KEYINGI = 4
SAL_COL_REJA_JORIY = 5
SAL_COL_SAVDO = 6
SAL_COL_FARQ = 7
SAL_COL_FOIZ = 8
SAL_COL_OYLIK_PERCENT = 9
SAL_COL_FIKSA = 10
SAL_COL_REJA_BONUS = 11
SAL_COL_AVANS = 12
SAL_COL_SHTRAF_PEREUCHYOT = 13
SAL_COL_SHTRAF_VAQT = 14
SAL_COL_SHTRAF_SROK = 15
SAL_COL_JAMI = 16
SAL_COL_KARTA = 17
SAL_COL_AKSIYA = 18  # Yangi: Aksiya endi alohida varaq emas, shu ustunda


def _sal_normalize_phone(phone) -> str:
    digits = re.sub(r"\D", "", str(phone))
    if digits.startswith("998"):
        return digits
    if digits.startswith("0"):
        return "998" + digits[1:]
    if len(digits) == 9:
        return "998" + digits
    return digits


def _get_phone_by_telegram_id(telegram_id) -> str:
    """Farmatsevtlar jadvalidan TelegramID bo'yicha telefon raqamini topadi."""
    try:
        client = _get_client()
        ws = client.open_by_key(PHARMACY_SHEET_ID).worksheet("Farmatsevtlar")
        records = ws.get_all_records()
        tid = str(telegram_id).strip()
        for row in records:
            if str(row.get("TelegramID", "")).strip() == tid:
                return str(row.get("Telefon", "")).strip()
        return ""
    except Exception as e:
        logger.error(f"[MAOSH] Telefon qidirish xato: {e}")
        return ""


def _filial_kod(filial: str) -> str:
    """'6 - ЮНУСАБАД 7' → '6'"""
    m = re.match(r"^(\d+)", str(filial).strip())
    return m.group(1) if m else ""


def _sync_one_sheet(ws, farmatsevtlar: list) -> dict:
    """
    Berilgan varaqqa (Oylik yoki Aksiya) Farmatsevtlar ro'yxatidagi
    xodimlardan hali mavjud bo'lmaganlarini qo'shadi, ishdan bo'shaganlarni
    (Farmatsevtlar jadvalida endi topilmaydiganlarni) qatorini butunlay
    o'chiradi, va har bir xodim ismini krilcha "Familya Ism" formatiga
    o'tkazadi (name_utils.normalize_name — allaqachon jadvalda bo'lgan
    eski yozuvlarga ham qo'llanadi, faqat yangilariga emas).

    MUHIM: bu funksiya BUTUN jadval mazmunini XOTIRADA (Python ichida)
    qayta quradi va faqat OXIRIDA 1-2 ta Google Sheets so'rovi yuboradi
    (bitta "yozish" + kerak bo'lsa bitta "tozalash"). Avvalgi versiya
    har bir xodim uchun alohida-alohida so'rov yuborar edi — bu ko'p
    xodimda Google'ning "daqiqasiga so'rov" kvotasidan (429 xato) oshib
    ketishga va, jarayon yarim yo'lda uzilib qolsa, jadval tartibi
    buzilib qolishiga sabab bo'lgan edi.

    Qaytaradi: {"added": [...], "removed": [...], "skipped": int}
    """
    from name_utils import normalize_name

    all_values = ws.get_all_values()
    header = all_values[0] if all_values else []
    data_rows = [list(r) for r in all_values[1:]]
    ncols = max(len(header), 17)
    original_row_count = len(data_rows)

    def _pad(row):
        row = list(row) + [""] * (ncols - len(row))
        return row[:ncols]

    data_rows = [_pad(r) for r in data_rows]

    # TA'MIRLASH: A ustuni (Filial) bo'sh qolgan qatorlarni (avvalgi
    # buzilgan "merge" operatsiyasi tufayli) yuqoridagi oxirgi ko'ringan
    # filial nomi bilan to'ldiramiz ("forward-fill"). Bu shu safargi
    # sinxronizatsiya davomida barcha eski yo'qolgan xodimlarni ham
    # tiklab beradi, chunki keyinroq bu ma'lumot qaytadan yozib qo'yiladi.
    effective_filial = ""
    repaired_count = 0
    for row in data_rows:
        if row[0]:
            effective_filial = row[0]
        elif row[1] and effective_filial:
            row[0] = effective_filial
            repaired_count += 1
    if repaired_count:
        print(f"[MAOSH] {ws.title}: {repaired_count} ta qatorda bo'sh Filial katagi tiklandi")

    # ISHDAN BO'SHAGANLARNI O'CHIRISH: Farmatsevtlar jadvalida endi
    # topilmaydigan (telefon raqami bo'yicha) xodimlar qatorini butunlay
    # olib tashlaymiz.
    #
    # XAVFSIZLIK: agar `farmatsevtlar` ro'yxati bo'sh yoki jadvaldagi
    # xodimlar sonidan kutilmaganda ancha kam bo'lib qolsa (masalan
    # Google Sheets/API vaqtinchalik xato qaytargani uchun) — bu HAQIQIY
    # ommaviy ishdan bo'shash emas, balki uzilish belgisi bo'lishi mumkin.
    # Bunday holatda o'chirish UMUMAN bajarilmaydi (faqat qo'shish davom
    # etadi) — aks holda hammaning qatori xato bilan o'chirilib ketishi
    # mumkin edi.
    current_employee_rows = sum(1 for r in data_rows if r[1])
    safe_to_remove = bool(farmatsevtlar) and (
        current_employee_rows == 0
        or len(farmatsevtlar) >= current_employee_rows * 0.5
    )

    removed = []
    if safe_to_remove:
        active_phones = {
            _sal_normalize_phone(f["telefon"]) for f in farmatsevtlar if f.get("telefon")
        }
        kept = []
        for row in data_rows:
            ismi = row[1].strip() if row[1] else ""
            phone_cell = row[2].strip() if row[2] else ""
            if ismi and phone_cell:
                phone_norm = _sal_normalize_phone(phone_cell)
                if phone_norm and phone_norm not in active_phones:
                    removed.append(ismi)
                    continue
            kept.append(row)
        data_rows = kept
        if removed:
            print(f"[MAOSH] {ws.title}: {len(removed)} ta ishdan bo'shagan xodim qatori o'chirildi: {removed}")
    elif farmatsevtlar or current_employee_rows:
        logger.warning(
            f"[MAOSH] {ws.title}: xavfsizlik uchun o'chirish o'tkazib yuborildi "
            f"(Farmatsevtlar: {len(farmatsevtlar)} ta, jadvalda: {current_employee_rows} ta xodim)"
        )

    # Mavjud telefon raqamlari (o'chirishdan KEYINGI ro'yxat bo'yicha)
    existing_phones = set()
    for row in data_rows:
        if row[2]:
            existing_phones.add(_sal_normalize_phone(row[2]))

    # Filial bo'yicha guruhlab, qo'shilishi kerak bo'lganlarni ajratamiz
    to_add_by_filial = {}
    added = []
    for f in farmatsevtlar:
        phone_norm = _sal_normalize_phone(f["telefon"])
        if not phone_norm or phone_norm in existing_phones:
            continue
        kod = _filial_kod(f["filial"])
        to_add_by_filial.setdefault(kod, []).append(f)
        existing_phones.add(phone_norm)
        added.append(f["ismi"])

    # Yangi ro'yxatni original tartibni SAQLAGAN holda quramiz: mavjud
    # qatorlar orasidan, har bir filial guruhi TUGAGAN joyda, o'sha
    # filialga tegishli yangi xodimlarni qo'shib chiqamiz
    new_rows = []
    n = len(data_rows)
    i = 0
    while i < n:
        row = data_rows[i]
        new_rows.append(row)
        cur_kod = _filial_kod(row[0]) if row[0] else None
        next_kod = None
        if i + 1 < n and data_rows[i + 1][0]:
            next_kod = _filial_kod(data_rows[i + 1][0])
        if cur_kod and cur_kod != next_kod and cur_kod in to_add_by_filial:
            for f in to_add_by_filial.pop(cur_kod):
                new_rows.append(_pad([f["filial"], normalize_name(f["ismi"]), f["telefon"]]))
        i += 1

    # Jadvalda umuman topilmagan filiallar (masalan yangi filial) — oxiriga
    for kod, flist in to_add_by_filial.items():
        for f in flist:
            new_rows.append(_pad([f["filial"], normalize_name(f["ismi"]), f["telefon"]]))

    # NOM-FORMATLASH: nafaqat yangi qo'shilgan, balki ALLAQACHON jadvalda
    # bo'lgan barcha xodimlar ismini ham krilcha "Familya Ism" formatiga
    # o'tkazamiz (allaqachon to'g'ri formatdagilar o'zgarishsiz qoladi).
    renamed = 0
    for row in new_rows:
        if row[1]:
            fixed = normalize_name(row[1])
            if fixed and fixed != row[1]:
                row[1] = fixed
                renamed += 1
    if renamed:
        print(f"[MAOSH] {ws.title}: {renamed} ta xodim ismi krilcha 'Familya Ism' formatiga o'tkazildi")

    # Butun ma'lumotni (ta'mirlangan + o'chirilgan + yangi qo'shilgan +
    # nom-formatlangan) BITTA so'rov bilan yozib qo'yamiz — bu HAR DOIM
    # bajariladi, chunki ta'mirlash/nom-formatlash har safar kerak bo'lishi
    # mumkin, hatto yangi/o'chirilgan xodim bo'lmasa ham.
    if new_rows:
        # XAVFSIZLIK TO'SIG'I: yangi qatorlar soni (o'chirishdan keyingi
        # asl holatidan + qo'shilgan xodimlar sonidan) kam bo'lib qolsa —
        # ma'lumot kutilmaganda yo'qolib ketmasligi uchun yozishni
        # to'xtatamiz.
        expected_min = len(data_rows) + len(added)
        if len(new_rows) < expected_min:
            logger.error(
                f"[MAOSH] XAVFSIZLIK: qatorlar soni ({len(new_rows)}) kutilganidan "
                f"({expected_min}) kam — yozish bekor qilindi."
            )
            return {"added": [], "removed": [], "skipped": len(farmatsevtlar), "error": "xavfsizlik to'sig'i ishga tushdi"}

        needed_rows = 1 + len(new_rows)
        if ws.row_count < needed_rows:
            ws.resize(rows=needed_rows)
        ws.update(
            f"A2:{col_letter(ncols)}{needed_rows}",
            new_rows, value_input_option="USER_ENTERED"
        )

        # Agar yangi ro'yxat (o'chirishlar tufayli) ASL jadvaldan QISQA
        # bo'lib qolgan bo'lsa — ortib qolgan eski qatorlarni tozalaymiz,
        # aks holda ular jadval oxirida "arvoh" yozuv sifatida qolib ketadi.
        old_last_row = 1 + original_row_count
        new_last_row = needed_rows
        if old_last_row > new_last_row:
            ws.batch_clear([f"A{new_last_row + 1}:{col_letter(ncols)}{old_last_row}"])
    elif original_row_count > 0:
        # Barcha qatorlar o'chirilgan (juda kam ehtimol) — baribir tozalaymiz.
        ws.batch_clear([f"A2:{col_letter(ncols)}{1 + original_row_count}"])

    # MUHIM: endi katakchalarni MERGE qilmaymiz — chunki Google Sheets
    # merge qilinganda guruhning birinchi qatoridan boshqa barcha
    # qatorlardagi qiymatni HAQIQATAN o'chirib tashlaydi (API orqali
    # o'qiganda ham bo'sh chiqadi), bu esa filialning boshqa xodimlari
    # "yo'qolib qolishiga" olib kelgan edi.

    return {"added": added, "removed": removed, "skipped": len(farmatsevtlar) - len(added)}


def col_letter(n: int) -> str:
    """1 -> A, 2 -> B, 27 -> AA ..."""
    result = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        result = chr(65 + r) + result
    return result


def _merge_all_filial_groups(ws, data_rows: list):
    """
    A ustunidagi filial guruhlarini (yonma-yon bir xil kodli qatorlarni)
    BITTA batch_update so'rovi bilan qayta merge qiladi (avval butun
    ustunni unmerge qilib, so'ng har bir guruhni alohida merge qilish
    so'rovlarini bitta so'rovga jamlab yuboradi).
    """
    n = len(data_rows)
    if n == 0:
        return
    requests = [{"unmergeCells": {"range": {
        "sheetId": ws.id,
        "startRowIndex": 1, "endRowIndex": 1 + n,
        "startColumnIndex": 0, "endColumnIndex": 1,
    }}}]

    i = 0
    while i < n:
        kod = _filial_kod(data_rows[i][0]) if data_rows[i][0] else None
        j = i
        while j + 1 < n:
            next_kod = _filial_kod(data_rows[j + 1][0]) if data_rows[j + 1][0] else None
            if next_kod != kod:
                break
            j += 1
        if kod and j > i:
            requests.append({"mergeCells": {"range": {
                "sheetId": ws.id,
                "startRowIndex": 1 + i, "endRowIndex": 1 + j + 1,
                "startColumnIndex": 0, "endColumnIndex": 1,
            }, "mergeType": "MERGE_ALL"}})
        i = j + 1

    try:
        ws.spreadsheet.batch_update({"requests": requests})
    except Exception as e:
        logger.error(f"[MAOSH] Merge xato: {e}")


def sync_oylik_sheet() -> dict:
    """
    Farmatsevtlar jadvalidagi BARCHA xodimlarni "Oylik" va "Aksiya"
    varaqlariga (hali mavjud bo'lmaganlarini, telefon raqami bo'yicha)
    qo'shib chiqadi. Admin buyrug'i orqali (masalan bir martalik
    "orqaga qoldirilgan" ro'yxatdan o'tganlarni to'ldirish uchun) ishga
    tushiriladi.
    """
    result = {"oylik": {"added": [], "skipped": 0}, "aksiya": {"added": [], "skipped": 0}, "error": None}
    try:
        client = _get_client()

        ph_ws = client.open_by_key(PHARMACY_SHEET_ID).worksheet("Farmatsevtlar")
        all_ph_values = ph_ws.get_all_values()
        ph_headers = all_ph_values[0] if all_ph_values else []
        print(f"[SYNC] Farmatsevtlar sarlavhalari: {ph_headers}")

        records = ph_ws.get_all_records()
        print(f"[SYNC] Jami qatorlar (get_all_records): {len(records)}")
        if records:
            print(f"[SYNC] Birinchi qator namunasi: {records[0]}")

        farmatsevtlar = []
        for row in records:
            ismi = str(row.get("Ismi", "")).strip()
            filial = str(row.get("Filial", "")).strip()
            telefon = str(row.get("Telefon", "")).strip()
            if ismi and filial and telefon:
                farmatsevtlar.append({"ismi": ismi, "filial": filial, "telefon": telefon})

        print(f"[SYNC] Filtrlangandan keyin: {len(farmatsevtlar)} ta xodim. "
              f"Birinchi 3 tasi: {farmatsevtlar[:3]}")

        sh = client.open_by_key(SALARY_SHEET_ID)
        mavjud_varaqlar = [w.title for w in sh.worksheets()]

        try:
            ws_oylik = sh.worksheet(SALARY_WS_NAME)
            result["oylik"] = _sync_one_sheet(ws_oylik, farmatsevtlar)
        except gspread.exceptions.WorksheetNotFound:
            result["error"] = (
                f"'{SALARY_WS_NAME}' varag'i topilmadi. "
                f"Mavjud varaqlar: {', '.join(mavjud_varaqlar)}"
            )

        try:
            ws_aksiya = sh.worksheet(AKSIYA_WS_NAME)
            result["aksiya"] = _sync_one_sheet(ws_aksiya, farmatsevtlar)
        except gspread.exceptions.WorksheetNotFound:
            result["aksiya_error"] = (
                f"'{AKSIYA_WS_NAME}' varag'i topilmadi. "
                f"Mavjud varaqlar: {', '.join(mavjud_varaqlar)}"
            )

        return result

    except Exception as e:
        logger.error(f"[MAOSH] sync_oylik_sheet xato: {e}")
        result["error"] = str(e)
        return result


async def cmd_sync_oylik(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """/sync_oylik — Farmatsevtlar ro'yxatidagi hammani Oylik/Aksiya varaqlariga qo'shadi (admin)."""
    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text("❌ Ruxsat yo'q.")
        return
    msg = await update.message.reply_text("⏳ Sinxronizatsiya boshlanmoqda...")
    try:
        res = await run_write(sync_oylik_sheet)
        if res.get("error"):
            await msg.edit_text(f"❌ Xato: {res['error']}")
            return
        lines = ["✅ *Sinxronizatsiya tugadi!*\n"]
        lines.append(
            f"📄 Oylik: +{len(res['oylik']['added'])} qo'shildi, "
            f"-{len(res['oylik'].get('removed', []))} o'chirildi"
        )
        if res.get("aksiya_error"):
            lines.append(f"⚠️ Aksiya: {res['aksiya_error']}")
        else:
            lines.append(
                f"🎁 Aksiya: +{len(res['aksiya']['added'])} qo'shildi, "
                f"-{len(res['aksiya'].get('removed', []))} o'chirildi"
            )
        await msg.edit_text("\n".join(lines), parse_mode="Markdown")
    except Exception as e:
        await msg.edit_text(f"❌ Xato: {e}")


def get_farmatsevt_salary_by_phone(phone: str) -> dict | None:
    """
    Berilgan TELEFON RAQAMI orqali (TelegramID orqali EMAS) "Oylik" va
    "Aksiya" varaqlaridan (SALARY_SHEET_ID) mos qatorlarni qidiradi va
    ikkalasini birlashtirib to'liq hisobotni qaytaradi.

    MUHIM: bu funksiya Farmatsevtlar jadvalidagi TelegramID ustuniga
    umuman bog'liq emas — faqat berilgan telefon raqamini Oylik/Aksiya
    jadvalidagi C ustuni bilan solishtiradi. Shuning uchun, agar
    foydalanuvchining TelegramID'si Farmatsevtlar jadvalida to'g'ri
    saqlanmagan bo'lsa ham (masalan qo'lda qo'shilgan xodim), telefon
    raqami to'g'ri bo'lsa — natija topiladi.

    Jadval tuzilishi (ikkala varaqda ham bir xil, Davomat kabi):
        A: Filial (raqam bilan) | B: Ismi | C: Telefon
        D: Reja(keyingi oy) | E: Reja(joriy oy) | F: Savdo | G: Farq
        H: Foiz | I: Oylik % (bonus) | J: Fiksa | K: Reja bonusi
        L: Avans | M/N/O: shtraflar | P: Umumiy summa | Q: Karta

    Qaytaradi to'liq breakdown dict yoki None (topilmasa).
    """
    def _find_row_by_phone(ws, target_phone):
        all_values = ws.get_all_values()
        seen_phones = []
        effective_filial = ""
        for row in all_values[1:]:
            if row and row[0]:
                effective_filial = str(row[0]).strip()
            if not row or len(row) < 2 or not row[1]:
                continue  # bo'sh qator yoki Ismi yo'q — xodim emas

            def _cell(col, _row=row):
                idx = col - 1
                return _row[idx] if idx < len(_row) else ""

            telefon_cell = str(_cell(SAL_COL_TELEFON)).strip()
            if not telefon_cell:
                continue
            norm = _sal_normalize_phone(telefon_cell)
            seen_phones.append((telefon_cell, norm))
            if norm != target_phone:
                continue
            print(f"[MAOSH] MOS TOPILDI: xom='{telefon_cell}' normalized='{norm}'")

            def _num(col, _row=row):
                v = _row[col - 1] if col - 1 < len(_row) else ""
                if v == "" or v is None:
                    return 0
                try:
                    return float(re.sub(r"\s+", "", str(v)).replace(",", "."))
                except Exception:
                    return 0

            return {
                "ismi": str(_cell(SAL_COL_ISMI)).strip(),
                "filial": effective_filial,
                "reja_keyingi": _num(SAL_COL_REJA_KEYINGI),
                "reja_joriy": _num(SAL_COL_REJA_JORIY),
                "savdo": _num(SAL_COL_SAVDO),
                "reja_farq": _num(SAL_COL_FARQ),
                "foiz": _num(SAL_COL_FOIZ),
                "oylik_percent_bonus": _num(SAL_COL_OYLIK_PERCENT),
                "fiksa": _num(SAL_COL_FIKSA),
                "reja_bonus": _num(SAL_COL_REJA_BONUS),
                "avans": _num(SAL_COL_AVANS),
                "shtraf_pereuchyot": _num(SAL_COL_SHTRAF_PEREUCHYOT),
                "shtraf_vaqt": _num(SAL_COL_SHTRAF_VAQT),
                "shtraf_srok": _num(SAL_COL_SHTRAF_SROK),
                "jami": _num(SAL_COL_JAMI),
                "karta": _num(SAL_COL_KARTA),
                "aksiya": _num(SAL_COL_AKSIYA),
            }
        print(f"[MAOSH] '{ws.title}' da mos topilmadi. Ko'rilgan telefon(lar) "
              f"(xom -> normalized), birinchi 15 tasi: {seen_phones[:15]}")
        return None

    try:
        if not phone:
            return None
        target_phone = _sal_normalize_phone(phone)
        print(f"[MAOSH] Qidirilayotgan telefon: '{target_phone}'")

        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        mavjud_varaqlar = [w.title for w in sh.worksheets()]
        print(f"[MAOSH] SALARY_SHEET_ID dagi varaqlar: {mavjud_varaqlar}")

        oylik_data = None
        try:
            ws_oylik = sh.worksheet(SALARY_WS_NAME)
            oylik_data = _find_row_by_phone(ws_oylik, target_phone)
            print(f"[MAOSH] '{SALARY_WS_NAME}' da topildimi: {oylik_data is not None}")
        except gspread.exceptions.WorksheetNotFound:
            print(f"[MAOSH] '{SALARY_WS_NAME}' varag'i topilmadi. Mavjudlar: {mavjud_varaqlar}")

        if not oylik_data:
            return None

        result = dict(oylik_data)
        result["aksiya_jami"] = oylik_data.get("aksiya", 0)
        result["oylik_jami"] = oylik_data.get("jami", 0)
        result["yakuniy_jami"] = result["oylik_jami"] + result["aksiya_jami"]
        return result

    except Exception as e:
        logger.error(f"[MAOSH] get_farmatsevt_salary_by_phone xato: {e}")
        return None


def get_farmatsevt_salary(telegram_id) -> dict | None:
    """
    ESKI (zaxira) yo'l: TelegramID orqali Farmatsevtlar jadvalidan
    telefon raqamini topib, so'ng get_farmatsevt_salary_by_phone() ni
    chaqiradi. Endi asosiy oqim buni ishlatmaydi (o'rniga foydalanuvchi
    telefon raqamini to'g'ridan-to'g'ri kiritadi/ulashadi) — lekin
    boshqa joylarda kerak bo'lib qolishi mumkinligi uchun saqlanmoqda.
    """
    phone = _get_phone_by_telegram_id(telegram_id)
    print(f"[MAOSH] (zaxira yo'l) TelegramID={telegram_id} -> telefon='{phone}'")
    if not phone:
        return None
    return get_farmatsevt_salary_by_phone(phone)


def get_firma_map() -> dict:
    """
    PHARMACY_SHEET_ID → "To'lovlar" varag'idan firma nomi -> TelegramID lug'atini qaytaradi.
    Jadval tuzilishi:
      A (0): Firma nomi | B (1): ... | C (2): ... | D (3): Telefon | E (4): TelegramID
    Bitta firmaning bir necha qatori bo'lsa — birinchi TelegramID olinadi.
    """
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, "To'lovlar")
        all_values = ws.get_all_values()

        firma_map = {}
        for row in all_values[1:]:   # sarlavhani o'tkazib yuboramiz
            if len(row) < 5:
                continue
            firma = str(row[0]).strip()   # Col A — firma nomi
            tid   = str(row[4]).strip()   # Col E — TelegramID
            try:
                tid_int = str(int(float(tid))) if tid and tid not in ("", "0") else ""
            except ValueError:
                tid_int = ""
            if firma and tid_int and firma.upper() not in firma_map:
                firma_map[firma.upper()] = tid_int   # birinchi to'ldirilgan qator qoladi

        logger.info(f"[FIRMS] To'lovlar dan {len(firma_map)} ta firma topildi")
        return firma_map
    except Exception as e:
        logger.error(f"[FIRMS] get_firma_map xato: {e}")
        return {}


def save_firma_file(firma_nomi: str, file_id: str, file_name: str,
                    month: str | None = None, oplata_text: str = "",
                    caption: str = "") -> bool:
    """
    Firmalar varag'i col-4 ga JSON formatida fayl ma'lumotlarini saqlaydi.
    Oxirgi 3 oy saqlanadi. Format:
      {"2026-10": {"file_id": "...", "file_name": "..."}, ...}
    month ko'rsatilmasa — _prev_month_key() ishlatiladi.
    """
    try:
        import json as _j
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        all_values = ws.get_all_values()
        if not month:
            month = _prev_month_key()

        for i, row in enumerate(all_values[1:], start=2):
            if row and _norm_firma_nomi(row[0]) == _norm_firma_nomi(firma_nomi):
                raw = row[3] if len(row) > 3 else ""
                files_dict = _parse_firma_files_json(raw)
                files_dict[month] = {"file_id": file_id, "file_name": file_name}
                if oplata_text:
                    files_dict[month]["oplata"] = oplata_text   # "ОПЛАТА ҲИСОБОТИ" matni
                if caption:
                    files_dict[month]["caption"] = caption      # fayl izohi (Оплата: ... сум)
                # Oxirgi 3 oyni saqla
                sorted_months = sorted(files_dict.keys(), reverse=True)[:3]
                files_dict = {m: files_dict[m] for m in sorted_months}
                ws.update_cell(i, 4, _j.dumps(files_dict, ensure_ascii=False))
                return True
        return False
    except Exception as e:
        logger.error(f"[FIRMS] save_firma_file xato: {e}")
        return False


def get_firma_file_by_telegram_id(telegram_id) -> dict | None:
    """
    Berilgan TelegramID bo'yicha "Firmalar" varag'idan firma qatorini
    topib, saqlangan fayl ma'lumotini (file_id, file_name, firma_nomi)
    qaytaradi. Fayl hali yuklanmagan bo'lsa — file_id bo'sh bo'ladi.
    """
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        tid = str(telegram_id).strip()

        for row in records:
            if str(row.get("TelegramID", "")).strip() == tid:
                raw = str(row.get("FileID", "")).strip()
                months = _parse_firma_files_json(raw)
                # Backward compat: eski format — bitta file_id
                if not months and raw and not raw.startswith('{'):
                    fn = str(row.get("FileName", "")).strip()
                    fm = str(row.get("FileMonth", "")).strip() or LEGACY_MONTH_KEY
                    months = {fm: {"file_id": raw, "file_name": fn}}
                return {
                    "firma_nomi": str(row.get("Firma nomi", "")).strip(),
                    "months":     months,
                }
        return None
    except Exception as e:
        logger.error(f"[FIRMS] get_firma_file_by_telegram_id xato: {e}")
        return None


def get_contracts_by_firma_nomi(firma_nomi: str) -> list:
    """
    Firma nomi bo'yicha SALARY_SHEET_ID → To'lovlar varag'idan barcha shartnomalarni qaytaradi.
    (To'lovlar: A=Firma nomi, B=Shartnoma raqami, C=INN, D=Тел рақами, E=ID)
    Har bir element: {"shartnoma": str, "phone": str, "tid": str, "_row_idx": int, "_sheet": str}
    """
    results = []
    target = _norm_firma_nomi(firma_nomi)

    # Asosiy manba: SALARY_SHEET_ID → To'lovlar (shartnoma + telefon + ID bor)
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
        all_values = ws.get_all_values()
        for i, row in enumerate(all_values[1:], start=2):
            if not row or _norm_firma_nomi(row[0]) != target:
                continue
            shartnoma = row[1].strip() if len(row) > 1 else ""
            phone     = row[3].strip() if len(row) > 3 else ""
            tid       = row[4].strip() if len(row) > 4 else ""
            results.append({
                "shartnoma": shartnoma,
                "phone":     phone,
                "tid":       tid,
                "_row_idx":  i,
                "_sheet":    "tolovlar",
            })
    except Exception as e:
        logger.error(f"[FIRMS] get_contracts_by_firma_nomi To'lovlar xato: {e}")

    # Zaxira: PHARMACY_SHEET_ID → Firmalar (agar To'lovlar da topilmasa)
    if not results:
        try:
            from register_handlers import _get_firmalar_ws
            ws1 = _get_firmalar_ws()
            records1 = ws1.get_all_records()
            for i, row in enumerate(records1, start=2):
                if _norm_firma_nomi(str(row.get("Firma nomi", ""))) == target:
                    results.append({
                        "shartnoma": str(row.get("Shartnoma raqami", "")).strip(),
                        "phone":     str(row.get("Telefon",          "")).strip(),
                        "tid":       str(row.get("TelegramID",       "")).strip(),
                        "_row_idx":  i,
                        "_sheet":    "pharmacy",
                    })
        except Exception as e:
            logger.error(f"[FIRMS] get_contracts_by_firma_nomi PHARMACY xato: {e}")

    return results


def get_all_firma_files_by_tid(telegram_id) -> list:
    """
    Berilgan TelegramID bo'yicha "Firmalar" varag'idan BARCHA mos
    firma qatorlarini ro'yxat sifatida qaytaradi.
    Har bir element: {firma_nomi, shartnoma, inn, months}
    Bir ID → bir nechta firma bo'lsa, foydalanuvchiga tanlov ko'rsatiladi.
    """
    tid = str(telegram_id).strip()
    results = []
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        for row in records:
            if str(row.get("TelegramID", "")).strip() == tid:
                raw = str(row.get("FileID", "")).strip()
                months = _parse_firma_files_json(raw)
                if not months and raw and not raw.startswith('{'):
                    fn = str(row.get("FileName",  "")).strip()
                    fm = str(row.get("FileMonth", "")).strip() or LEGACY_MONTH_KEY
                    months = {fm: {"file_id": raw, "file_name": fn}}
                results.append({
                    "firma_nomi": str(row.get("Firma nomi",       "")).strip(),
                    "shartnoma":  str(row.get("Shartnoma raqami", "")).strip(),
                    "inn":        str(row.get("INN",              "")).strip(),
                    "months":     months,
                })
    except Exception as e:
        logger.error(f"[FIRMS] get_all_firma_files_by_tid xato: {e}")
    return results


def _norm_firma_nomi(s: str) -> str:
    """
    Firma nomini solishtirish uchun "normallashtiradi": bosh/oxiridagi
    va ortiqcha ichki bo'shliqlarni, ko'rinmas belgilarni (NBSP va h.k.)
    olib tashlaydi, katta harfga o'tkazadi. Ikkita jadvaldagi bir xil
    nom turlicha bo'shliq/formatlanish tufayli mos kelmay qolishining
    oldini oladi.
    """
    s = str(s)
    s = re.sub(r"[\s\u00a0\u200b\u200c\u200d\ufeff]+", " ", s)
    return s.strip().upper()


def _norm_phone_for_firma(phone: str) -> str:
    """Telefon raqamini solishtirish uchun normallashtiradi: faqat raqamlar, 998 prefiksi."""
    digits = re.sub(r"\D", "", str(phone))
    if not digits:
        return ""
    if digits.startswith("998") and len(digits) >= 12:
        return digits[:12]
    if digits.startswith("0") and len(digits) >= 9:
        return "998" + digits[1:10]
    if len(digits) == 9:
        return "998" + digits
    return digits


def get_firma_file_by_phone(phone: str) -> dict | None:
    """
    Telefon raqami bo'yicha 'Firmalar' varag'idan firma qatorini topadi.
    Admin Google Sheets ga firma vakilining telefon raqamini kiritadi,
    shu raqam bilan Telegram'ga kirgan foydalanuvchi hisobot ola oladi.
    Jadval tuzilishi: Firma nomi | Telefon | TelegramID | FileID | FileName
    """
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        target = _norm_phone_for_firma(phone)
        if not target:
            return None
        for row in records:
            row_phone = _norm_phone_for_firma(str(row.get("Telefon", "")))
            if row_phone and row_phone == target:
                raw = str(row.get("FileID", "")).strip()
                months = _parse_firma_files_json(raw)
                if not months and raw and not raw.startswith('{'):
                    fn = str(row.get("FileName", "")).strip()
                    fm = str(row.get("FileMonth", "")).strip() or LEGACY_MONTH_KEY
                    months = {fm: {"file_id": raw, "file_name": fn}}
                return {
                    "firma_nomi": str(row.get("Firma nomi", "")).strip(),
                    "months":     months,
                }
        return None
    except Exception as e:
        logger.error(f"[FIRMS] get_firma_file_by_phone xato: {e}")
        return None


def get_all_firma_files_by_phone(phone: str) -> list:
    """
    Telefon raqami bo'yicha 'Firmalar' varag'idan BARCHA mos
    firma qatorlarini ro'yxat sifatida qaytaradi.
    Har bir element: {firma_nomi, shartnoma, inn, months, _row_idx}
    _row_idx — TelegramID ni aniq shu qatorga yozish uchun ishlatiladi.
    """
    results = []
    target = _norm_phone_for_firma(phone)
    if not target:
        return results
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        for i, row in enumerate(records, start=2):
            row_phone = _norm_phone_for_firma(str(row.get("Telefon", "")))
            if row_phone and row_phone == target:
                raw = str(row.get("FileID", "")).strip()
                months = _parse_firma_files_json(raw)
                if not months and raw and not raw.startswith('{'):
                    fn = str(row.get("FileName",  "")).strip()
                    fm = str(row.get("FileMonth", "")).strip() or LEGACY_MONTH_KEY
                    months = {fm: {"file_id": raw, "file_name": fn}}
                results.append({
                    "firma_nomi": str(row.get("Firma nomi",       "")).strip(),
                    "shartnoma":  str(row.get("Shartnoma raqami", "")).strip(),
                    "inn":        str(row.get("INN",              "")).strip(),
                    "months":     months,
                    "_row_idx":   i,
                })
    except Exception as e:
        logger.error(f"[FIRMS] get_all_firma_files_by_phone xato: {e}")
    return results


def save_firma_telegram_id_by_row(row_idx: int, telegram_id: int,
                                   sheet: str = "pharmacy",
                                   phone: str = "") -> bool:
    """
    Berilgan qator indeksiga TelegramID (va ixtiyoriy telefon) yozadi.
    sheet='tolovlar'  → SALARY_SHEET_ID To'lovlar (D=Тел, E=ID)
    sheet='pharmacy'  → PHARMACY_SHEET_ID Firmalar (TelegramID ustuni)
    sheet='sheets_id' → SHEETS_ID Firmalar (TelegramID ustuni)
    """
    try:
        if sheet == "tolovlar":
            client = _get_client()
            sh = client.open_by_key(SALARY_SHEET_ID)
            ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
            batch = []
            if phone:
                batch.append({"range": f"D{row_idx}", "values": [[phone]]})
            if telegram_id:
                batch.append({"range": f"E{row_idx}", "values": [[str(telegram_id)]]})
            if batch:
                ws.batch_update(batch)
            return True
        elif sheet == "sheets_id" and SHEETS_ID:
            gc = _get_client()
            ws = gc.open_by_key(SHEETS_ID).worksheet("Firmalar")
            headers = ws.row_values(1)
            try:
                col = headers.index("TelegramID") + 1
            except ValueError:
                col = 3
            ws.update_cell(row_idx, col, str(telegram_id))
            return True
        else:
            from register_handlers import _get_firmalar_ws
            ws = _get_firmalar_ws()
            headers = ws.row_values(1)
            try:
                col = headers.index("TelegramID") + 1
            except ValueError:
                col = 3
            ws.update_cell(row_idx, col, str(telegram_id))
            return True
    except Exception as e:
        logger.error(f"[FIRMS] save_firma_telegram_id_by_row xato: {e}")
        return False


def save_firma_telegram_id_by_phone(phone: str, telegram_id: int) -> bool:
    """
    Telefon raqami orqali topilgan firma qatoriga TelegramID ni yozadi
    (keyingi safar TelegramID orqali tezroq topish uchun).
    Faqat bitta mos qator bo'lsa ishlatiladi.
    """
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        target = _norm_phone_for_firma(phone)
        for i, row in enumerate(records, start=2):  # 1-qator sarlavha
            row_phone = _norm_phone_for_firma(str(row.get("Telefon", "")))
            if row_phone and row_phone == target:
                # TelegramID ustuni — 3-ustun (C)
                ws.update_cell(i, 3, str(telegram_id))
                return True
        return False
    except Exception as e:
        logger.error(f"[FIRMS] save_firma_telegram_id_by_phone xato: {e}")
        return False


def get_firma_file_by_name(firma_nomi: str) -> dict | None:
    """Berilgan firma NOMI bo'yicha "Firmalar" varag'idan saqlangan faylni topadi (admin uchun)."""
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        target = _norm_firma_nomi(firma_nomi)

        for row in records:
            if _norm_firma_nomi(row.get("Firma nomi", "")) == target:
                raw = str(row.get("FileID", "")).strip()
                months = _parse_firma_files_json(raw)
                if not months and raw and not raw.startswith('{'):
                    fn = str(row.get("FileName", "")).strip()
                    fm = str(row.get("FileMonth", "")).strip() or LEGACY_MONTH_KEY
                    months = {fm: {"file_id": raw, "file_name": fn}}
                return {
                    "firma_nomi":  str(row.get("Firma nomi", "")).strip(),
                    "months":      months,
                    "telegram_id": str(row.get("TelegramID", "")).strip(),
                    "username":    str(row.get("Username", "")).strip(),
                }
        return None
    except Exception as e:
        logger.error(f"[FIRMS] get_firma_file_by_name xato: {e}")
        return None


def _norm_username(username: str) -> str:
    """@username ni normallashtiradi: @ belgisini olib, kichik harfga o'tkazadi."""
    return str(username).strip().lstrip("@").lower()


def get_firma_file_by_username(username: str) -> dict | None:
    """
    Telegram @username bo'yicha 'Firmalar' varag'idan firma qatorini topadi.
    Firmalar varag'ida 'Username' ustuni bo'lishi kerak (6-ustun).
    """
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        target = _norm_username(username)
        if not target:
            return None
        for row in records:
            row_uname = _norm_username(str(row.get("Username", "")))
            if row_uname and row_uname == target:
                raw = str(row.get("FileID", "")).strip()
                months = _parse_firma_files_json(raw)
                if not months and raw and not raw.startswith('{'):
                    fn = str(row.get("FileName", "")).strip()
                    fm = str(row.get("FileMonth", "")).strip() or LEGACY_MONTH_KEY
                    months = {fm: {"file_id": raw, "file_name": fn}}
                return {
                    "firma_nomi": str(row.get("Firma nomi", "")).strip(),
                    "months":     months,
                }
        return None
    except Exception as e:
        logger.error(f"[FIRMS] get_firma_file_by_username xato: {e}")
        return None


def save_firma_telegram_id_by_username(username: str, telegram_id: int) -> bool:
    """
    @username orqali topilgan firma qatoriga TelegramID ni yozadi
    (keyingi safar TelegramID orqali tezroq topish uchun).
    """
    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        records = ws.get_all_records()
        target = _norm_username(username)
        for i, row in enumerate(records, start=2):
            row_uname = _norm_username(str(row.get("Username", "")))
            if row_uname and row_uname == target:
                ws.update_cell(i, 3, str(telegram_id))  # TelegramID — 3-ustun
                return True
        return False
    except Exception as e:
        logger.error(f"[FIRMS] save_firma_telegram_id_by_username xato: {e}")
        return False


def save_new_firma(firma_nomi: str, username: str = "",
                   phone: str = "", telegram_id=None,
                   shartnoma: str = "") -> bool:
    """
    Firmalar varag'iga firma qo'shadi yoki yangilaydi (upsert).
    Yagona kalit: Firma nomi + Shartnoma raqami
    - Topilsa → Telefon, TelegramID, Username ni yangilaydi
    - Topilmasa → yangi qator qo'shadi.
    Ustun tartibi: Firma nomi | Shartnoma raqami | Telefon | TelegramID | FileID | FileName | Username
    (eski tartib: Firma nomi | Telefon | TelegramID | FileID | FileName | Username — mos keltiriladi)
    """
    def _find_col(headers, name):
        """Sarlavha qatoridan ustun indeksini topadi (1-bazali)."""
        for idx, h in enumerate(headers, start=1):
            if h.strip().lower() == name.lower():
                return idx
        return None

    try:
        from register_handlers import _get_firmalar_ws
        ws = _get_firmalar_ws()
        uname = _norm_username(username) if username else ""
        tid   = str(telegram_id) if telegram_id else ""
        ph    = _norm_phone_for_firma(phone) if phone else ""
        sh    = shartnoma.strip()

        all_values = ws.get_all_values()
        if not all_values:
            return False

        headers = all_values[0]
        # Ustun indekslarini dinamik topish
        col_shartnoma = _find_col(headers, "Shartnoma raqami")
        col_phone     = _find_col(headers, "Telefon")
        col_tid       = _find_col(headers, "TelegramID")
        col_username  = _find_col(headers, "Username")

        # Ustun topilmasa eski joylashuvni qo'llash (fallback)
        if col_phone   is None: col_phone   = 2
        if col_tid     is None: col_tid     = 3
        if col_username is None: col_username = 6

        target_name = _norm_firma_nomi(firma_nomi)
        target_sh   = sh.lower().strip()

        for i, row in enumerate(all_values[1:], start=2):
            if not row or _norm_firma_nomi(row[0]) != target_name:
                continue
            # Shartnoma bo'yicha ham tekshirish
            row_sh = ""
            if col_shartnoma and len(row) >= col_shartnoma:
                row_sh = str(row[col_shartnoma - 1]).strip().lower()
            if sh and row_sh and row_sh != target_sh:
                continue   # Boshqa shartnoma — o'tkazib yuborish

            # Mos qator topildi — yangilaymiz
            batch = []
            if ph and col_phone:
                batch.append({"range": f"{_col_letter(col_phone)}{i}", "values": [[ph]]})
            if tid and col_tid:
                batch.append({"range": f"{_col_letter(col_tid)}{i}", "values": [[tid]]})
            if uname and col_username:
                batch.append({"range": f"{_col_letter(col_username)}{i}", "values": [[uname]]})
            if sh and col_shartnoma:
                batch.append({"range": f"{_col_letter(col_shartnoma)}{i}", "values": [[sh]]})
            if batch:
                ws.batch_update(batch)
            logger.info(f"[FIRMS] Firma yangilandi: '{firma_nomi}' shartnoma='{sh}' — {i}-qator")
            return True

        # Yangi qator qo'shish
        # Sarlavhalarga mos yangi qator tuzamiz
        new_row = [""] * max(len(headers), 7)
        new_row[0] = firma_nomi
        if col_shartnoma: new_row[col_shartnoma - 1] = sh
        if col_phone:     new_row[col_phone - 1]     = ph
        if col_tid:       new_row[col_tid - 1]        = tid
        if col_username:  new_row[col_username - 1]   = uname
        _append_row_at_end(ws, new_row, all_values)
        logger.info(f"[FIRMS] Yangi firma qo'shildi: '{firma_nomi}' shartnoma='{sh}'")

        # SHEETS_ID → "Firmalar" ga ham yozish
        try:
            if SHEETS_ID:
                gc2 = _get_client()
                sh2 = gc2.open_by_key(SHEETS_ID)
                ws2 = sh2.worksheet("Firmalar")
                all2 = ws2.get_all_values()
                headers2 = all2[0] if all2 else []
                col_sh2  = _find_col(headers2, "Shartnoma raqami")
                col_ph2  = _find_col(headers2, "Telefon")  or 2
                col_t2   = _find_col(headers2, "TelegramID") or 3
                col_u2   = _find_col(headers2, "Username")   or 6
                target2  = _norm_firma_nomi(firma_nomi)
                found2   = False
                for i2, row2 in enumerate(all2[1:], start=2):
                    if not row2 or _norm_firma_nomi(row2[0]) != target2:
                        continue
                    row_sh2 = str(row2[col_sh2 - 1]).strip().lower() if col_sh2 and len(row2) >= col_sh2 else ""
                    if sh and row_sh2 and row_sh2 != target_sh:
                        continue
                    batch2 = []
                    if ph:  batch2.append({"range": f"{_col_letter(col_ph2)}{i2}", "values": [[ph]]})
                    if tid: batch2.append({"range": f"{_col_letter(col_t2)}{i2}",  "values": [[tid]]})
                    if uname: batch2.append({"range": f"{_col_letter(col_u2)}{i2}", "values": [[uname]]})
                    if sh and col_sh2: batch2.append({"range": f"{_col_letter(col_sh2)}{i2}", "values": [[sh]]})
                    if batch2:
                        ws2.batch_update(batch2)
                    found2 = True
                    break
                if not found2:
                    nr2 = [""] * max(len(headers2), 7)
                    nr2[0] = firma_nomi
                    if col_sh2: nr2[col_sh2 - 1] = sh
                    nr2[col_ph2 - 1] = ph
                    nr2[col_t2  - 1] = tid
                    nr2[col_u2  - 1] = uname
                    _append_row_at_end(ws2, nr2, all2)
        except Exception as e2:
            logger.error(f"[FIRMS2] SHEETS_ID yozishda xato: {e2}")

        return True
    except Exception as e:
        logger.error(f"[FIRMS] save_new_firma xato: {e}")
        return False


def _append_row_at_end(ws, row: list, all_values: list | None = None) -> int:
    """Qatorni varaqning ENG OXIRGI to'ldirilgan qatoridan keyin yozadi
    (append_row ba'zan jadval o'rtasidagi bo'sh qatorga yozib qo'yardi).
    Yozilgan qator raqamini qaytaradi."""
    if all_values is None:
        all_values = ws.get_all_values()
    last = 0
    for i, r in enumerate(all_values, start=1):
        if any(str(c).strip() for c in r):
            last = i
    idx = last + 1
    if idx > ws.row_count:
        ws.add_rows(idx - ws.row_count + 50)
    end_col = _col_letter(max(len(row), 1))
    ws.update(f"A{idx}:{end_col}{idx}", [row], value_input_option="USER_ENTERED")
    return idx


def _col_letter(n: int) -> str:
    """1-bazali ustun raqamini Excel harfiga aylantiradi (1→A, 26→Z, 27→AA)."""
    s = ""
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def save_firma_contact_to_tolovlar(firma_nomi: str, phone: str = "",
                                   telegram_id=None) -> int:
    """
    To'lovlar varag'ida firma nomi bo'yicha mos qatorlarni topib,
    D ustun (Тел рақами) va E ustun (ID) ni yangilaydi.
    Bir firma uchun bir nechta shartnoma qatori bo'lsa — hammasini yangilaydi.
    Barcha o'zgarishlarni BITTA batch_update da yuboradi (rate-limit xavfsiz).
    Yangilangan qatorlar sonini qaytaradi.
    """
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
        all_values = ws.get_all_values()
        target = _norm_firma_nomi(firma_nomi)
        ph  = _norm_phone_for_firma(phone) if phone else ""
        tid = str(telegram_id) if telegram_id else ""

        batch = []  # batch_update uchun ro'yxat
        updated = 0
        for i, row in enumerate(all_values[1:], start=2):  # 1-satr sarlavha
            if row and _norm_firma_nomi(row[0]) == target:
                if ph:
                    batch.append({"range": f"D{i}", "values": [[ph]]})
                if tid:
                    batch.append({"range": f"E{i}", "values": [[tid]]})
                updated += 1

        if batch:
            ws.batch_update(batch)  # 1 ta API call — rate-limit muammosi yo'q
        logger.info(f"[FIRMS] To'lovlar yangilandi: '{firma_nomi}' — {updated} qator")
        return updated
    except Exception as e:
        logger.error(f"[FIRMS] save_firma_contact_to_tolovlar xato: {e}")
        return 0


TOLOVLAR_WS_NAME = "To'lovlar"


def upsert_firma_to_tolovlar(firma_nomi: str, shartnoma: str = "",
                             phone: str = "", telegram_id=None) -> str:
    """
    Firmani SALARY_SHEET_ID → "To'lovlar" varag'iga yozadi:
      - Firma (va shartnoma) allaqachon bor bo'lsa → shu qator(lar)da
        Тел рақами va ID yangilanadi (bo'sh shartnoma bo'lsa to'ldiriladi);
      - Yo'q bo'lsa → varaqning ENG OXIRIGA yangi qator qo'shiladi.
    Ustunlar sarlavha bo'yicha topiladi (A Firma nomi | B Shartnoma raqami |
    C INN | D Тел рақами | E ID — topilmasa shu tartib ishlatiladi).
    Qaytaradi: "yangilandi" | "qo'shildi" | "xato".
    """
    try:
        sh_ = _get_client().open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh_, TOLOVLAR_WS_NAME)
        allv = ws.get_all_values()
        headers = [str(h).strip().lower() for h in (allv[0] if allv else [])]

        def _col(pred, default):
            for i, h in enumerate(headers, start=1):
                if pred(h):
                    return i
            return default
        c_name = _col(lambda h: "firma" in h or "фирма" in h, 1)
        c_sh   = _col(lambda h: "shartnoma" in h or "договор" in h or "шартнома" in h, 2)
        c_ph   = _col(lambda h: "тел" in h or "tel" in h, 4)
        c_id   = _col(lambda h: h in ("id", "telegramid", "telegram id", "ид"), 5)

        ph  = _norm_phone_for_firma(phone) if phone else ""
        tid = str(telegram_id) if telegram_id else ""
        sh  = (shartnoma or "").strip()
        target = _norm_firma_nomi(firma_nomi)

        def _cell(r, c):
            return str(r[c - 1]).strip() if len(r) >= c else ""

        rows = [(i, r) for i, r in enumerate(allv[1:], start=2)
                if r and _norm_firma_nomi(_cell(r, c_name)) == target]
        if sh:
            same = [(i, r) for i, r in rows
                    if _cell(r, c_sh).lower() in ("", sh.lower())]
        else:
            same = rows

        if same:
            batch = []
            for i, r in same:
                if ph:
                    batch.append({"range": f"{_col_letter(c_ph)}{i}", "values": [[ph]]})
                if tid:
                    batch.append({"range": f"{_col_letter(c_id)}{i}", "values": [[tid]]})
                if sh and not _cell(r, c_sh):
                    batch.append({"range": f"{_col_letter(c_sh)}{i}", "values": [[sh]]})
            if batch:
                ws.batch_update(batch)
            logger.info(f"[FIRMS] To'lovlar: '{firma_nomi}' yangilandi ({len(same)} qator)")
            return "yangilandi"

        width = max(len(allv[0]) if allv else 0, c_name, c_sh, c_ph, c_id)
        new_row = [""] * width
        new_row[c_name - 1] = firma_nomi
        new_row[c_sh - 1]   = sh
        new_row[c_ph - 1]   = ph
        new_row[c_id - 1]   = tid
        idx = _append_row_at_end(ws, new_row, allv)
        logger.info(f"[FIRMS] To'lovlar: '{firma_nomi}' oxiriga qo'shildi ({idx}-qator)")
        return "qo'shildi"
    except Exception as e:
        logger.error(f"[FIRMS] upsert_firma_to_tolovlar xato: {e}")
        return "xato"


def _find_worksheet_flexible(sh, target_name: str):
    """
    Varaqni nomi bo'yicha topadi — apostrof belgisi turlicha yozilishi
    ('/'/ʻ/`) va katta-kichik harfga sezgir emas holda qidiradi.
    Bevosita mos kelmasa, barcha varaq nomlarini "normallashtirib"
    solishtiradi.
    """
    def _norm(s):
        s = str(s).strip().lower()
        for ch in ["'", "’", "ʻ", "`", "‘"]:
            s = s.replace(ch, "'")
        return s

    target_norm = _norm(target_name)
    for ws in sh.worksheets():
        if _norm(ws.title) == target_norm:
            return ws
    raise gspread.exceptions.WorksheetNotFound(target_name)


def get_firm_summa(firma_nomi: str) -> dict | None:
    """
    SALARY_SHEET_ID ichidagi "To'lovlar" varag'idan berilgan firma uchun
    to'liq ma'lumotni qaytaradi: shartnoma, INN, to'lov holati va
    hisobot (sotuv, priod, ostatok, yangilangan sana).
    """
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
        print(f"[FIRMS] '{TOLOVLAR_WS_NAME}' varag'i topildi: '{ws.title}'")
        records = ws.get_all_records()
        target = _norm_firma_nomi(firma_nomi)
        for row in records:
            firma = str(row.get("Firma nomi", "")).strip()
            if _norm_firma_nomi(firma) == target:
                print(f"[FIRMS] MOS TOPILDI: qator={row}")
                return {
                    "shartnoma": str(row.get("Shartnoma raqami", "")).strip(),
                    "inn":       str(row.get("INN", "")).strip(),
                    "dogovor":   str(row.get("Договор", "")).strip(),
                    "summa":     row.get("Summa", ""),
                    "holati":    str(row.get("Holati", "")).strip(),
                    # Admin tomonidan yuklangan hisobot ma'lumotlari
                    "sotuv":     str(row.get("Sotuv (so'm)", "")).strip(),
                    "priod":     str(row.get("Priod (so'm)", "")).strip(),
                    "ostatok":   str(row.get("Ostatok (so'm)", "")).strip(),
                    "yangilangan": str(row.get("Yangilangan", "")).strip(),
                }
        print(f"[FIRMS] Mos firma topilmadi: '{firma_nomi}'")
        return None
    except gspread.exceptions.WorksheetNotFound:
        try:
            titles = [w.title for w in client.open_by_key(SALARY_SHEET_ID).worksheets()]
        except Exception:
            titles = ["(SALARY_SHEET_ID o'zi ochilmadi)"]
        logger.error(f"[FIRMS] '{TOLOVLAR_WS_NAME}' varag'i topilmadi. Mavjud varaqlar: {titles}")
        return None
    except Exception as e:
        logger.error(f"[FIRMS] get_firm_summa xato: {e}")
        return None


def get_firms_report() -> list:
    """
    "Firmalar to'lovlari" Google Sheets'idan (FIRMS_SHEET_ID) barcha
    firmalar ro'yxatini o'qiydi.

    Jadval tuzilishi (SALARY_SHEET_ID ichidagi "To'lovlar" varag'i):
        Firma nomi | Summa | Holati

    Qaytaradi: [{"firma", "summa", "holati"}, ...]
    """
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
        records = ws.get_all_records()

        result = []
        for row in records:
            firma = str(row.get("Firma nomi", "")).strip()
            if not firma:
                continue
            result.append({
                "firma": firma,
                "shartnoma": str(row.get("Shartnoma raqami", "")).strip(),
                "inn": str(row.get("INN", "")).strip(),
                "summa": row.get("Summa", ""),
                "holati": str(row.get("Holati", "")).strip(),
            })
        return result

    except gspread.exceptions.WorksheetNotFound:
        logger.error(f"[FIRMS] '{TOLOVLAR_WS_NAME}' varag'i topilmadi (SALARY_SHEET_ID)")
        return []
    except Exception as e:
        logger.error(f"[FIRMS] get_firms_report xato: {e}")
        return []


def payments_keyboard(language: str = "uz", is_admin: bool = False):
    from telegram import ReplyKeyboardMarkup
    if language == "ru":
        rows = [
            ["📤 Отправить файлы фирмам"],
            ["📊 Получить мой отчёт"],
        ]
        if is_admin:
            rows.append(["📥 Загрузить отчёт фирмы"])
        rows.append(["⬅️ Назад"])
        return ReplyKeyboardMarkup(rows, resize_keyboard=True)
    rows = [
        ["📤 Firmalarga fayl yuborish"],
        ["📊 Hisobotimni olish"],
    ]
    if is_admin:
        rows.append(["📥 Firma otchyotini yuklash"])
    rows.append(["⬅️ Orqaga"])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)


async def payments_menu_enter(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    text = (
        "📊 *Отчёт и оплаты*\n\nВыберите раздел:" if language == "ru"
        else "📊 *Отчёт va to'lovlar*\n\nBo'limni tanlang:"
    )
    await update.message.reply_text(
        text, parse_mode="Markdown", reply_markup=payments_keyboard(language, is_admin)
    )
    return PAYMENTS_MENU


async def payments_menu_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = update.message.text.strip() if update.message and update.message.text else ""

    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    firm_send_txt = "📤 Отправить файлы фирмам" if language == "ru" else "📤 Firmalarga fayl yuborish"
    my_report_txt = "📊 Получить мой отчёт" if language == "ru" else "📊 Hisobotimni olish"
    upload_report_txt = "📥 Загрузить отчёт фирмы" if language == "ru" else "📥 Firma otchyotini yuklash"

    if txt == back_txt:
        await update.message.reply_text(
            "📊 *Hisobotlar va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
            else "📊 *Отчёты и оплаты*\n\nВыберите раздел:",
            parse_mode="Markdown",
            reply_markup=reports_keyboard(language),
        )
        return REPORTS_MENU

    elif txt == firm_send_txt:
        if not is_admin:
            await update.message.reply_text(
                "❌ Bu bo'lim faqat administrator uchun.",
                reply_markup=payments_keyboard(language, is_admin),
            )
            return PAYMENTS_MENU
        return await cmd_send_firm_files(update, ctx)

    elif txt == my_report_txt:
        if is_admin:
            from telegram import ReplyKeyboardMarkup
            await update.message.reply_text(
                "🏢 Qaysi firma? Firma nomini kiriting:",
                reply_markup=ReplyKeyboardMarkup([[back_txt]], resize_keyboard=True),
            )
            return ADMIN_FIRM_LOOKUP
        await get_my_report_handler(update, ctx)
        return PAYMENTS_MENU

    elif txt == upload_report_txt:
        if not is_admin:
            await update.message.reply_text(
                "❌ Bu bo'lim faqat administrator uchun.",
                reply_markup=payments_keyboard(language, is_admin),
            )
            return PAYMENTS_MENU
        return await firm_report_enter(update, ctx)

    # Tanilmagan matn
    await update.message.reply_text(
        "📊 *Отчёт va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
        else "📊 *Отчёт и оплаты*\n\nВыберите раздел:",
        parse_mode="Markdown",
        reply_markup=payments_keyboard(language, is_admin),
    )
    return PAYMENTS_MENU


async def payments_password_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = ctx.user_data.get("lang", "uz")
    txt = update.message.text.strip() if update.message and update.message.text else ""
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"

    if txt == back_txt:
        await update.message.reply_text(
            "📊 *Отчёт va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
            else "📊 *Отчёт и оплаты*\n\nВыберите раздел:",
            parse_mode="Markdown",
            reply_markup=payments_keyboard(language, True),
        )
        return PAYMENTS_MENU

    if txt == PAYMENTS_PAROL:
        ctx.user_data["payments_auth"] = True
        return await _show_firms_report(update, ctx)
    else:
        await update.message.reply_text(
            "❌ Parol noto'g'ri. Qayta urinib ko'ring:" if language == "uz"
            else "❌ Неверный пароль. Попробуйте снова:",
        )
        return PAYMENTS_PASSWORD


async def _show_firms_report(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = ctx.user_data.get("lang", "uz")
    firms = await run_read(get_firms_report)

    if not firms:
        text = (
            "❌ Hozircha firmalar ro'yxati topilmadi." if language == "uz"
            else "❌ Список фирм пока не найден."
        )
        await update.message.reply_text(text, reply_markup=payments_keyboard(language, True))
        return PAYMENTS_MENU

    lines = ["🏢 *Firmalarga to'lovlar hisoboti*\n"] if language == "uz" \
        else ["🏢 *Отчёт по оплатам фирмам*\n"]

    for f in firms:
        holati = f["holati"].strip().lower()
        if holati in ("to'langan", "оплачено", "✅", "ha", "да"):
            belgi = "✅"
        elif holati in ("to'lanmagan", "не оплачено", "❌", "yo'q", "нет"):
            belgi = "❌"
        else:
            belgi = "⏳"
        lines.append(f"{belgi} *{f['firma']}* — {f['summa']} ({f['holati']})")

    await update.message.reply_text(
        "\n".join(lines), parse_mode="Markdown", reply_markup=payments_keyboard(language, True)
    )
    return PAYMENTS_MENU


def reports_keyboard(language: str = "uz"):
    """Hisobotlar va to'lovlar bo'limining pastki menyusi."""
    from telegram import ReplyKeyboardMarkup
    if language == "ru":
        return ReplyKeyboardMarkup([
            ["💰 Зарплата и бонусы"],
            ["📊 Отчёт и оплаты"],
            ["⬅️ Назад"],
        ], resize_keyboard=True)
    return ReplyKeyboardMarkup([
        ["💰 Maosh va aksiyalar"],
        ["📊 Отчёт va to'lovlar"],
        ["⬅️ Orqaga"],
    ], resize_keyboard=True)


async def reports_menu_enter(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """'📊 Hisobotlar va to'lovlar' tugmasi bosilganda chaqiriladi."""
    language = ctx.user_data.get("lang", "uz")
    text = (
        "📊 *Отчёты и оплаты*\n\nВыберите раздел:" if language == "ru"
        else "📊 *Hisobotlar va to'lovlar*\n\nBo'limni tanlang:"
    )
    await update.message.reply_text(
        text, parse_mode="Markdown", reply_markup=reports_keyboard(language)
    )
    return REPORTS_MENU


async def reports_menu_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Hisobotlar va to'lovlar pastki menyusidagi tugmalarni ishlaydi."""
    from bot import main_keyboard, T, MENU
    language = ctx.user_data.get("lang", "uz")
    txt = update.message.text.strip() if update.message and update.message.text else ""

    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    salary_txt = "💰 Зарплата и бонусы" if language == "ru" else "💰 Maosh va aksiyalar"
    payments_txt = "📊 Отчёт и оплаты" if language == "ru" else "📊 Отчёт va to'lovlar"

    if txt == back_txt:
        await update.message.reply_text(
            T[language]["menu"], reply_markup=main_keyboard(language), parse_mode="Markdown"
        )
        return MENU

    elif txt == salary_txt:
        # 1) Avval sessiyada bormi tekshiramiz (tezroq)
        phone = ctx.user_data.get("salary_phone") or ctx.user_data.get("att_phone")

        # 2) Bo'lmasa — Farmatsevtlar jadvalidan TelegramID orqali avtomatik
        #    topishga harakat qilamiz (bu DOIMIY manba, bot qayta ishga
        #    tushsa ham yo'qolmaydi — foydalanuvchi har safar qayta telefon
        #    yubormasligi uchun)
        if not phone:
            user_id = update.effective_user.id
            phone = await run_read(_get_phone_by_telegram_id, user_id)
            if phone:
                ctx.user_data["salary_phone"] = phone

        if phone:
            return await _show_salary_report(update, ctx, phone)

        # 3) Faqat shu ikkalasi ham muvaffaqiyatsiz bo'lsa — telefon so'raymiz
        #    (masalan ro'yxatdan o'tish yozuvi buzilgan/topilmagan hollarda)
        from telegram import ReplyKeyboardMarkup, KeyboardButton
        kb = ReplyKeyboardMarkup([
            [KeyboardButton("📱 Telefon raqamimni yuborish", request_contact=True)],
            [back_txt],
        ], resize_keyboard=True)
        await update.message.reply_text(
            "📱 Maosh ma'lumotingizni ko'rish uchun telefon raqamingizni yuboring:"
            if language == "uz" else
            "📱 Отправьте номер телефона, чтобы посмотреть данные о зарплате:",
            reply_markup=kb,
        )
        return SALARY_PHONE_WAIT

    elif txt == payments_txt:
        user_id = update.effective_user.id
        all_firms = await run_read(get_all_firma_files_by_tid, user_id)
        if all_firms:
            if len(all_firms) == 1:
                return await _send_firm_direct_report(update, ctx, all_firms[0])
            # Bir nechta firma — tanlash so'rash
            ctx.user_data["tid_firma_choices"] = all_firms
            btns = []
            for f in all_firms:
                label = f["firma_nomi"]
                if f.get("shartnoma"):
                    label += f" ({f['shartnoma']})"
                btns.append([label])
            btns.append(["⬅️ Orqaga" if language == "uz" else "⬅️ Назад"])
            from telegram import ReplyKeyboardMarkup as _RKM
            await update.message.reply_text(
                "🏢 Bir nechta firma topildi. Qaysi firma hisobotini ko'rmoqchisiz?"
                if language == "uz" else
                "🏢 Найдено несколько фирм. По какой фирме хотите отчёт?",
                reply_markup=_RKM(btns, resize_keyboard=True, one_time_keyboard=True),
            )
            return FIRMA_TID_SELECT
        if user_id in ADMIN_IDS:
            return await payments_menu_enter(update, ctx)
        await update.message.reply_text(
            "❌ Siz ro'yxatdan o'tmagansiz.\n\n"
            "Agar siz firma vakili bo'lsangiz, avval \"📝 Ro'yxatdan o'tish\" → "
            "\"🏢 Firma uchun ro'yxatdan o'tish\" orqali ro'yxatdan o'ting."
            if language == "uz" else
            "❌ Вы не зарегистрированы.\n\n"
            "Если вы представитель фирмы, сначала зарегистрируйтесь через "
            "\"📝 Регистрация\" → \"🏢 Регистрация как фирма\".",
            reply_markup=reports_keyboard(language),
        )
        return REPORTS_MENU

    # Tanilmagan matn — menyuni qayta ko'rsatamiz
    await update.message.reply_text(
        "📊 *Hisobotlar va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
        else "📊 *Отчёты и оплаты*\n\nВыберите раздел:",
        parse_mode="Markdown",
        reply_markup=reports_keyboard(language),
    )
    return REPORTS_MENU


async def _show_salary_report(update: Update, ctx: ContextTypes.DEFAULT_TYPE, phone: str):
    """Berilgan telefon raqami bo'yicha maosh hisobotini topib ko'rsatadi."""
    language = ctx.user_data.get("lang", "uz")
    data = await run_read(get_farmatsevt_salary_by_phone, phone)

    if not data:
        msg = (
            "❌ Sizning telefon raqamingiz bo'yicha joriy oy uchun maosh "
            "ma'lumoti topilmadi.\n\nAgar siz ro'yxatdan o'tgan xodim "
            "bo'lsangiz, buxgalteriya hali ma'lumotni kiritmagan bo'lishi "
            "mumkin — birozdan so'ng qayta urinib ko'ring yoki "
            "administratorga murojaat qiling."
        )
        await update.message.reply_text(msg, reply_markup=reports_keyboard(language))
        return REPORTS_MENU

    def _fmt(n):
        try:
            n = float(n)
            if n == int(n):
                return f"{int(n):,}".replace(",", " ")
            return f"{n:,.2f}".replace(",", " ")
        except Exception:
            return str(n)

    g = lambda k, d=0: data.get(k, d)

    lines = [
        f"💰 *Maosh va aksiyalar*\n",
        f"👤 {data['ismi']}",
        f"🏪 Filial: {data['filial']}\n",
    ]

    reja_joriy = g("reja_joriy")
    savdo = g("savdo")
    if reja_joriy:
        bajarildi_foiz = (savdo / reja_joriy) * 100
        lines.append(f"🎯 Reja (joriy oy): {_fmt(reja_joriy)} so'm")
        lines.append(f"📊 Savdo: {_fmt(savdo)} so'm")
        lines.append(f"✅ Bajarildi: *{bajarildi_foiz:.1f}%*")
        if g("reja_farq"):
            farq = g("reja_farq")
            belgi = "🔺" if farq >= 0 else "🔻"
            lines.append(f"{belgi} Rejadan farq: {_fmt(farq)} so'm")
    else:
        lines.append(f"📊 Savdo: {_fmt(savdo)} so'm")

    if g("reja_keyingi"):
        lines.append(f"📅 Reja (keyingi oy): {_fmt(g('reja_keyingi'))} so'm")

    lines.append("")
    if g("foiz"):
        lines.append(f"📈 Foiz: {g('foiz') * 100:.1f}%")
    if g("oylik_percent_bonus"):
        lines.append(f"🎁 Savdodan bonus: {_fmt(g('oylik_percent_bonus'))} so'm")
    if g("fiksa"):
        lines.append(f"💵 Fiksa (asosiy oylik): {_fmt(g('fiksa'))} so'm")
    if g("reja_bonus"):
        lines.append(f"🏆 Rejaga chiqqani uchun bonus: {_fmt(g('reja_bonus'))} so'm")

    deductions = []
    if g("avans"):
        deductions.append(f"➖ Avans: {_fmt(g('avans'))} so'm")
    if g("shtraf_pereuchyot"):
        deductions.append(f"➖ Pereuchyot shtrafi: {_fmt(g('shtraf_pereuchyot'))} so'm")
    if g("shtraf_vaqt"):
        deductions.append(f"➖ Kech ochilgan/erta yopilgan shtrafi: {_fmt(g('shtraf_vaqt'))} so'm")
    if g("shtraf_srok"):
        deductions.append(f"➖ Srok shtrafi: {_fmt(g('shtraf_srok'))} so'm")
    if deductions:
        lines.append("")
        lines.extend(deductions)

    lines.append("")
    lines.append(f"💵 Oylik: {_fmt(g('oylik_jami'))} so'm")
    lines.append(f"🎁 Aksiya: {_fmt(g('aksiya_jami'))} so'm")
    lines.append(f"💰 *JAMI: {_fmt(g('yakuniy_jami'))} so'm*")
    if g("karta"):
        lines.append(f"💳 Plastik kartaga: {_fmt(g('karta'))} so'm")

    text = "\n".join(lines)
    await update.message.reply_text(
        text, parse_mode="Markdown", reply_markup=reports_keyboard(language)
    )
    return REPORTS_MENU


async def salary_phone_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """SALARY_PHONE_WAIT holatida: telefon raqamini (kontakt orqali) qabul qiladi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"

    if update.message.text == back_txt:
        await update.message.reply_text(
            "📊 *Отчёт va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
            else "📊 *Отчёт и оплаты*\n\nВыберите раздел:",
            parse_mode="Markdown",
            reply_markup=reports_keyboard(language),
        )
        return REPORTS_MENU

    contact = update.message.contact
    if not contact:
        await update.message.reply_text(
            "❌ Iltimos, tugma orqali telefon raqamingizni yuboring."
            if language == "uz" else
            "❌ Пожалуйста, отправьте номер телефона через кнопку."
        )
        return SALARY_PHONE_WAIT

    phone = contact.phone_number
    ctx.user_data["salary_phone"] = phone
    return await _show_salary_report(update, ctx, phone)


# ─── Handlerlar ───────────────────────────────────────────────────────────────

async def cmd_send_salaries(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """/send_salaries — Admin buyrug'i: ZIP faylni so'raydi."""
    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text("❌ Ruxsat yo'q.")
        return

    await update.message.reply_text(
        "📦 *Oylik fayllar ZIP arxivini yuboring*\n\n"
        "Fayl nomlari filial nomiga mos bo'lishi kerak:\n"
        "`АСКАЯ.xlsx`, `АНТЕЙ.xlsx` va h.k.",
        parse_mode="Markdown",
    )
    return SAL_WAIT_ZIP


async def sal_receive_zip(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """ZIP faylni qabul qiladi va mudirlariga yuboradi."""
    if update.effective_user.id not in ADMIN_IDS:
        return

    if not update.message.document:
        await update.message.reply_text("❌ Iltimos, ZIP fayl yuboring.")
        return SAL_WAIT_ZIP

    doc = update.message.document
    if not doc.file_name.lower().endswith(".zip"):
        await update.message.reply_text("❌ Faqat ZIP fayl qabul qilinadi.")
        return SAL_WAIT_ZIP

    msg = await update.message.reply_text("⏳ ZIP ochilmoqda va fayllar yuborilmoqda...")

    try:
        # ZIP faylni yuklab olish
        file = await doc.get_file()
        zip_bytes = await file.download_as_bytearray()

        # Mudirlar ro'yxatini olish
        mudir_map = await run_read(get_mudir_map)
        if not mudir_map:
            await msg.edit_text("❌ Mudirlar ro'yxati topilmadi. Farmatsevtlar Sheets ni tekshiring.")
            return

        # ZIP ochish va yuborish
        sent = 0
        not_found = 0
        errors = 0
        not_found_list = []

        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            xlsx_files = [
                name for name in zf.namelist()
                if name.lower().endswith(".xlsx") and not name.startswith("__")
            ]

            total = len(xlsx_files)
            await msg.edit_text(f"⏳ {total} ta fayl topildi. Yuborilmoqda...")

            for i, fname in enumerate(xlsx_files):
                # Fayl nomidan papka yo'lini olib tashlash
                base_name = os.path.basename(fname)

                # TelegramID topish
                tid = find_telegram_id(base_name, mudir_map)

                if not tid:
                    not_found += 1
                    not_found_list.append(base_name)
                    logger.warning(f"[SAL] Topilmadi: {base_name}")
                    continue

                try:
                    # Faylni o'qish va yuborish
                    file_data = zf.read(fname)
                    file_io = io.BytesIO(file_data)
                    file_io.name = base_name

                    await ctx.bot.send_document(
                        chat_id=int(tid),
                        document=file_io,
                        filename=base_name,
                        caption=f"📊 Oylik hisobot\n📁 {base_name}",
                    )
                    sent += 1
                    logger.info(f"[SAL] Yuborildi: {base_name} → {tid}")

                except Exception as e:
                    errors += 1
                    logger.error(f"[SAL] Yuborishda xato {base_name}: {e}")

                # Har 10 faylda progress yangilash
                if (i + 1) % 10 == 0:
                    await msg.edit_text(
                        f"⏳ Yuborilmoqda... {i+1}/{total}\n"
                        f"✅ Yuborildi: {sent} ta"
                    )

        # Yakuniy natija
        lines = [
            f"✅ *Yuborish tugadi!*\n",
            f"📤 Yuborildi: *{sent}* ta",
            f"❌ Xato: *{errors}* ta",
            f"🔍 Topilmadi: *{not_found}* ta",
        ]

        if not_found_list:
            lines.append(f"\n*Topilmagan fayllar:*")
            for name in not_found_list[:20]:
                lines.append(f"  • {name}")
            if len(not_found_list) > 20:
                lines.append(f"  ... va yana {len(not_found_list)-20} ta")

        await msg.edit_text("\n".join(lines), parse_mode="Markdown")

    except zipfile.BadZipFile:
        await msg.edit_text("❌ ZIP fayl buzilgan yoki noto'g'ri format.")
    except Exception as e:
        await msg.edit_text(f"❌ Xato: {e}")
        logger.error(f"[SAL] Umumiy xato: {e}")


async def sal_cancel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Bekor qilish."""
    from bot import main_keyboard, get_lang, MENU
    await update.message.reply_text(
        "❌ Bekor qilindi.",
        reply_markup=main_keyboard(get_lang(ctx))
    )
    return MENU


# ─── Firmalarga fayl yuborish (ZIP) ────────────────────────────────────────────

async def cmd_send_firm_files(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Admin: avval qaysi oy uchun ekanini tanlaydi, keyin ZIP/xlsx so'rаydi."""
    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text("❌ Ruxsat yo'q.")
        return

    months = _recent_months(4)
    btns = [[m + " — " + _month_display(m, "uz")] for m in months]
    btns.append(["❌ Bekor qilish"])
    from telegram import ReplyKeyboardMarkup as _RKM
    await update.message.reply_text(
        "📅 *Qaysi oy hisoboti yuklanmoqda?*\n\nOyni tanlang:",
        parse_mode="Markdown",
        reply_markup=_RKM(btns, resize_keyboard=True, one_time_keyboard=True),
    )
    return FIRM_UPLOAD_MONTH_PICK


async def firm_upload_month_pick_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Admin oy tanlagandan so'ng — faylni kutadi."""
    from bot import main_keyboard, get_lang, MENU
    text = update.message.text.strip()

    if "Bekor" in text or "❌" in text:
        await update.message.reply_text(
            "❌ Bekor qilindi.",
            reply_markup=main_keyboard(get_lang(ctx)),
        )
        return MENU

    # "2026-10 — Oktyabr 2026" → "2026-10"
    month_key = text.split(" — ")[0].strip()
    import re as _re
    if not _re.match(r"^\d{4}-\d{2}$", month_key):
        await update.message.reply_text("❌ Oy noto'g'ri tanlandi. Qayta urinib ko'ring.")
        return FIRM_UPLOAD_MONTH_PICK

    ctx.user_data["upload_month"] = month_key
    month_label = _month_display(month_key, "uz")

    # Agar individual upload flow bo'lsa — firm_report_enter ga yo'naltirish
    if ctx.user_data.pop("upload_flow", None) == "individual":
        from telegram import ReplyKeyboardMarkup as _RKM
        back_txt = "⬅️ Orqaga"
        await update.message.reply_text(
            f"✅ *{month_label}* oyi tanlandi.\n\n"
            "📥 *Firma otchyotini yuklash*\n\n"
            "Aylanma hisoboti (.xlsx) faylini yuboring.\n"
            "Fayl *izohiga* (caption) firma *nomini* yoki *INN raqamini* yozing.\n\n"
            "Misol izoh: `АВЕНСИС ГРУПП` yoki `123456789`",
            parse_mode="Markdown",
            reply_markup=_RKM([[back_txt]], resize_keyboard=True),
        )
        return FIRM_REPORT_WAIT

    from telegram import ReplyKeyboardMarkup as _RKM
    await update.message.reply_text(
        f"✅ *{month_label}* oyi tanlandi.\n\n"
        "📦 Endi *ZIP arxiv* yoki bitta *.xlsx fayl* yuboring.\n\n"
        "Fayl nomlari firma nomiga mos bo'lishi kerak:\n"
        "`ООО Фарм Импекс.xlsx`, `Дори-Дармон.xlsx` va h.k.\n\n"
        "Faqat ro'yxatdan o'tgan firmalarga yuboriladi.",
        parse_mode="Markdown",
        reply_markup=_RKM([["❌ Bekor qilish"]], resize_keyboard=True),
    )
    return FIRM_WAIT_ZIP


async def firm_receive_zip(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """ZIP yoki bitta .xlsx faylni qabul qiladi va ro'yxatdan o'tgan firmalarga yuboradi."""
    if update.effective_user.id not in ADMIN_IDS:
        return

    if not update.message.document:
        await update.message.reply_text("❌ Iltimos, ZIP yoki .xlsx fayl yuboring.")
        return FIRM_WAIT_ZIP

    doc = update.message.document
    fname_lower = doc.file_name.lower()

    if fname_lower.endswith(".xlsx"):
        return await _firm_receive_single_xlsx(update, ctx, doc)

    if not fname_lower.endswith(".zip"):
        await update.message.reply_text("❌ Faqat ZIP yoki .xlsx fayl qabul qilinadi.")
        return FIRM_WAIT_ZIP

    from bot import main_keyboard, get_lang, MENU
    msg = await update.message.reply_text("⏳ ZIP ochilmoqda va fayllar yuborilmoqda...")

    try:
        file = await doc.get_file()
        zip_bytes = await file.download_as_bytearray()

        firma_map = await run_read(get_firma_map)
        if not firma_map:
            await msg.edit_text(
                "❌ Ro'yxatdan o'tgan firma topilmadi. Firmalar avval botda "
                "\"Ro'yxatdan o'tish\" → \"Firma uchun ro'yxatdan o'tish\" orqali ro'yxatdan o'tishi kerak."
            )
            await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
            return MENU

        sent = 0
        not_found = 0
        errors = 0
        not_found_list = []

        with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
            xlsx_files = [
                name for name in zf.namelist()
                if name.lower().endswith(".xlsx") and not name.startswith("__")
            ]
            total = len(xlsx_files)
            await msg.edit_text(f"⏳ {total} ta fayl topildi. Yuborilmoqda...")

            for i, fname in enumerate(xlsx_files):
                base_name = os.path.basename(fname)
                tid = find_telegram_id(base_name, firma_map)

                if not tid:
                    not_found += 1
                    not_found_list.append(base_name)
                    logger.warning(f"[FIRMS] Topilmadi: {base_name}")
                    continue

                try:
                    file_data = zf.read(fname)
                    file_io = io.BytesIO(file_data)
                    file_io.name = base_name

                    sent_msg = await ctx.bot.send_document(
                        chat_id=int(tid),
                        document=file_io,
                        filename=base_name,
                        caption=f"📊 Hisobot\n📁 {base_name}",
                    )
                    sent += 1
                    logger.info(f"[FIRMS] Yuborildi: {base_name} → {tid}")

                    # Kelajakda firma o'zi so'rasa qayta yuborish uchun
                    # file_id'ni saqlab qo'yamiz
                    try:
                        matched_firma = next(
                            (k for k, v in firma_map.items() if v == tid), None
                        )
                        if matched_firma and sent_msg.document:
                            _upload_month = ctx.user_data.get("upload_month") or _prev_month_key()
                            await run_write(
                                save_firma_file, matched_firma,
                                sent_msg.document.file_id, base_name, _upload_month,
                            )
                    except Exception as e:
                        logger.error(f"[FIRMS] file_id saqlash xato: {e}")

                except Exception as e:
                    errors += 1
                    logger.error(f"[FIRMS] Yuborishda xato {base_name}: {e}")

                if (i + 1) % 10 == 0:
                    await msg.edit_text(f"⏳ Yuborilmoqda... {i+1}/{total}\n✅ Yuborildi: {sent} ta")

        lines = [
            f"✅ *Yuborish tugadi!*\n",
            f"📤 Yuborildi: *{sent}* ta",
            f"❌ Xato: *{errors}* ta",
            f"🔍 Topilmadi (ro'yxatdan o'tmagan): *{not_found}* ta",
        ]
        if not_found_list:
            lines.append(f"\n*Topilmagan/ro'yxatdan o'tmagan firmalar:*")
            for name in not_found_list[:20]:
                lines.append(f"  • {name}")
            if len(not_found_list) > 20:
                lines.append(f"  ... va yana {len(not_found_list)-20} ta")

        await msg.edit_text("\n".join(lines), parse_mode="Markdown")

    except zipfile.BadZipFile:
        await msg.edit_text("❌ ZIP fayl buzilgan yoki noto'g'ri format.")
    except Exception as e:
        await msg.edit_text(f"❌ Xato: {e}")
        logger.error(f"[FIRMS] Umumiy xato: {e}")

    await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
    return MENU


async def _firm_receive_single_xlsx(update: Update, ctx: ContextTypes.DEFAULT_TYPE, doc):
    """
    Bitta .xlsx fayl to'g'ridan-to'g'ri yuborilganda (ZIP'siz) — fayl
    nomidan firma nomini topib, o'sha firmaga darhol yuboradi va
    kelajakda o'zi olishi uchun file_id'ni saqlaydi.
    """
    from bot import main_keyboard, get_lang, MENU
    msg = await update.message.reply_text("⏳ Fayl qayta ishlanmoqda...")

    try:
        base_name = doc.file_name
        firma_map = await run_read(get_firma_map)
        tid = find_telegram_id(base_name, firma_map) if firma_map else None

        if not tid:
            await msg.edit_text(
                f"❌ *{base_name}* nomiga mos, ro'yxatdan o'tgan firma topilmadi.\n\n"
                "Fayl nomi firma nomiga mos bo'lishi va firma avval botda "
                "ro'yxatdan o'tgan bo'lishi kerak.",
                parse_mode="Markdown",
            )
            await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
            return MENU

        file = await doc.get_file()
        file_bytes = await file.download_as_bytearray()
        file_io = io.BytesIO(file_bytes)
        file_io.name = base_name

        sent_msg = await ctx.bot.send_document(
            chat_id=int(tid),
            document=file_io,
            filename=base_name,
            caption=f"📊 Hisobot\n📁 {base_name}",
        )

        matched_firma = next((k for k, v in firma_map.items() if v == tid), None)
        if matched_firma and sent_msg.document:
            _upload_month = ctx.user_data.get("upload_month") or _prev_month_key()
            await run_write(save_firma_file, matched_firma, sent_msg.document.file_id,
                            base_name, _upload_month)

        await msg.edit_text(f"✅ *{matched_firma or base_name}* ga yuborildi va saqlandi!", parse_mode="Markdown")

    except Exception as e:
        logger.error(f"[FIRMS] Bitta fayl yuborish xato: {e}")
        await msg.edit_text(f"❌ Xato: {e}")

    await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
    return MENU


async def firm_zip_cancel(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Bekor qilish."""
    from bot import main_keyboard, get_lang, MENU
    await update.message.reply_text(
        "❌ Bekor qilindi.",
        reply_markup=main_keyboard(get_lang(ctx))
    )
    return MENU


async def firm_get_month_pick_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    Firma/admin qaysi oy hisobotini olmoqchi ekanini tanlaydi.
    ctx.user_data["firm_get_months"] da mavjud oylar saqlanadi.
    """
    from bot import main_keyboard, get_lang, MENU, FIRM_REPORTS_MENU
    language = ctx.user_data.get("lang", "uz")
    text     = update.message.text.strip()
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"

    if back_txt in text or "⬅️" in text:
        from bot import firm_reports_keyboard
        is_admin = update.effective_user.id in ADMIN_IDS
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    _months   = ctx.user_data.get("firm_get_months", {})
    firm_info = ctx.user_data.get("firm_get_firm_info", {})

    # "Oktyabr 2026 (2026-10)" → "2026-10"
    import re as _re
    _m = _re.search(r"\((\d{4}-\d{2})\)", text)
    if not _m:
        # Faqat "YYYY-MM" shakli bo'lishi mumkin
        _m2 = _re.search(r"(\d{4}-\d{2})", text)
        month_key = _m2.group(1) if _m2 else None
    else:
        month_key = _m.group(1)

    if month_key and month_key not in _months and month_key == ctx.user_data.get("firm_get_expected"):
        # Kutilgan oy (masalan noyabr) hali joylanmagan
        from telegram import ReplyKeyboardMarkup as _RKM
        _btns = ctx.user_data.get("firm_get_btns") or [[back_txt]]
        await update.message.reply_text(
            _not_uploaded_text(month_key, language),
            parse_mode="Markdown",
            reply_markup=_RKM(_btns, resize_keyboard=True, one_time_keyboard=True),
        )
        return FIRM_GET_MONTH_PICK

    if not month_key or month_key not in _months:
        await update.message.reply_text(
            "❌ Oy topilmadi. Qayta tanlang."
            if language == "uz" else
            "❌ Месяц не найден. Выберите снова."
        )
        return FIRM_GET_MONTH_PICK

    fdata      = _months[month_key]
    month_lbl  = _month_display(month_key, language)
    firma_nomi = firm_info.get("firma_nomi", "")

    _sent = False
    _cap = (f"📊 {firma_nomi} — {month_lbl} hisoboti" if language == "uz"
            else f"📊 {firma_nomi} — Отчёт за {month_lbl}")
    try:
        await _send_saved_oplata(ctx, update.effective_chat.id, fdata)
        await ctx.bot.send_document(
            chat_id=update.effective_chat.id,
            document=fdata["file_id"],
            filename=fdata.get("file_name") or "hisobot.xlsx",
            caption=fdata.get("caption") or _cap,
        )
        _sent = True
    except Exception as e:
        logger.error(f"[FIRMS] Oy fayl yuborish xato: {e}")
        await update.message.reply_text("❌ Faylni yuborishda xatolik yuz berdi.")

    # VAKSINA MED AXBOROT Chat ga "Hisobot olindi" (admin o'zi ko'rganda yuborilmaydi)
    if _sent and not ctx.user_data.get("firm_report_for_admin"):
        try:
            _user = update.effective_user
            _uname = " ".join(filter(None, [_user.first_name, _user.last_name])).strip() or f"@{_user.username or _user.id}"
            await ctx.bot.send_message(
                chat_id=APPEAL_NOTIFY_CHAT_ID,
                text=f"📥 Hisobot olindi\n\n🏢 Firma: {firma_nomi}\n👤 Kim oldi: {_uname}\n📅 Oy: {month_lbl}",
            )
        except Exception as _ne:
            logger.warning(f"[NOTIFY] Firma hisobot xabari xato: {_ne}")

    # Asosiy menyuga qaytish
    from bot import firm_reports_keyboard
    is_admin = update.effective_user.id in ADMIN_IDS
    await update.message.reply_text(
        "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
        reply_markup=firm_reports_keyboard(language, is_admin),
    )
    return FIRM_REPORTS_MENU


# ─── Firma o'zi hisobotini olishi (self-service) ───────────────────────────────

def _round_summa_to_million(summa_str: str) -> tuple:
    """Summani eng yaqin 500 000 ga yaxlitlaydi (13 249 000 → 13 000 000, 13 251 000 → 13 500 000).
    Qaytaradi: (yaxlitlangan_str, asl_str)
    Misol: "39 891 299" → ("40 000 000", "39 891 299"); "39 700 000" → ("39 500 000", ...)
    Vergul/nuqtali kasr qismini (,45 yoki .45) oldin olib tashlanadi.
    """
    import re as _re
    s = str(summa_str).strip()
    # Kasr qismini olib tashlash: oxiridagi ,45 yoki .45 ni olib tashla
    s = _re.sub(r"[,\.]\d{1,2}$", "", s)
    # Qolgan raqam bo'lmagan belgilarni (bo'shliq, apostrof...) olib tashlash
    digits = _re.sub(r"[^\d]", "", s)
    if not digits:
        return summa_str, summa_str
    amount = int(digits)
    # Asl son bo'shliq bilan formatlash
    asl = f"{amount:,}".replace(",", " ")
    q, remainder = divmod(amount, 500_000)
    if remainder >= 250_000:
        q += 1
    rounded = q * 500_000
    return f"{rounded:,}".replace(",", " "), asl


async def _send_firm_direct_report(
    update: Update, ctx: ContextTypes.DEFAULT_TYPE, firm_info: dict,
    from_menu: bool = False, summa_info_override: dict | None = None
) -> int:
    """
    Firma vakili "Отчёт va to'lovlar" bosganda — faylini va hisobotini yuboradi.
    Oylik ma'lumotlar mavjud bo'lsa, oy tanlash klaviaturasini ko'rsatadi.

    from_menu=True bo'lsa (asosiy menyudan chaqirilganda):
        - 0/1 oylik: ma'lumotni ko'rsatib MENU ga qaytadi
        - 2+ oylik: oy tanlash holatiga o'tadi, "from_menu" belgisini saqlaydi
    Qaytaradi: FIRM_MONTH_SELECT (tanlash kutilsa), yoki MENU / REPORTS_MENU.
    """
    from telegram import ReplyKeyboardMarkup, ReplyKeyboardRemove
    language    = ctx.user_data.get("lang", "uz")
    firma_nomi  = firm_info.get("firma_nomi", "")
    back_txt    = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"

    # ── 1. To'lovlar / shartnoma ma'lumotlari (ERTA — file yuborishdan oldin) ──
    if summa_info_override is not None:
        summa_info = summa_info_override
        inn_val    = summa_info.get("inn", "")
    else:
        all_rows = await run_read(_find_all_firm_rows_in_tolovlar, firma_nomi)
        if len(all_rows) > 1:
            # Bir necha shartnoma — postawchikdan tanlash so'rash
            ctx.user_data["supplier_firm_info"]     = firm_info
            ctx.user_data["supplier_contract_rows"] = all_rows
            if from_menu:
                ctx.user_data["firm_report_from_menu"] = True
            back_txt_s = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"
            contract_btns = [
                [f"📄 {r['shartnoma'] or ('Shartnoma #' + str(i + 1))}"]
                for i, r in enumerate(all_rows)
            ]
            contract_btns.append([back_txt_s])
            from telegram import ReplyKeyboardMarkup as _RKM
            await update.message.reply_text(
                "Bir nechta shartnoma topildi. Qaysi shartnoma hisobotini ko'rmoqchisiz?"
                if language == "uz" else
                "Найдено несколько договоров. По какому хотите посмотреть отчёт?",
                reply_markup=_RKM(contract_btns, resize_keyboard=True),
            )
            return FIRM_SUPPLIER_CONTRACT_SELECT
        elif len(all_rows) == 1:
            summa_info = _entry_to_summa_info(all_rows[0])
            inn_val    = all_rows[0]["inn"]
        else:
            summa_info = None
            inn_val    = ""

    # ── 2. Oylik varaqlar ro'yxati (file yuborishdan OLDIN) ──────────────────
    available_months = await run_read(_list_monthly_sheets_for_firm, firma_nomi, inn_val)

    # ── 3. Hisobot faylini yuborish (faqat oy tanlash kerak bo'lmasa) ─────────
    # Agar available_months > 1 bo'lsa — faylni YUBORMAY qo'yamiz:
    # firm_month_select_handler o'zi tanlangan oy faylini yuboradi.
    from datetime import date as _date
    _today_day = _date.today().day
    _months    = firm_info.get("months", {})  # {"2026-10": {"file_id":..., "file_name":...}, ...}

    _expected_month = _prev_month_key()
    _for_admin = bool(ctx.user_data.get("firm_report_for_admin"))
    # Firmaga har doim faqat "📋 ОПЛАТА ҲИСОБОТИ" + Excel fayl yuboriladi
    # (Firmalar varag'idagi saqlangan fayllar bo'yicha). Oylik varaqlardagi
    # "Sotish hisoboti / Ta'minotchilar" ko'rinishi firmaga endi yuborilmaydi.
    if True:
        # Oy tanlash yo'q — faylni hoziroq yuborish
        if not _months:
            await update.message.reply_text(_not_uploaded_text(_expected_month, language),
                                            parse_mode="Markdown")
        elif len(_months) == 1 and _expected_month in _months:
            _only_month    = _expected_month
            _fdata         = _months[_only_month]
            _month_lbl     = _month_display(_only_month, language)
            await _send_saved_oplata(ctx, update.effective_chat.id, _fdata)
            await ctx.bot.send_document(
                chat_id=update.effective_chat.id,
                document=_fdata["file_id"],
                filename=_fdata.get("file_name") or "hisobot.xlsx",
                caption=_fdata.get("caption") or (f"📊 {_month_lbl} hisoboti" if language == "uz" else f"📊 Отчёт за {_month_lbl}"),
            )
            # Notify chat ga xabar (admin o'zi ko'rganda yuborilmaydi)
            if not _for_admin:
                try:
                    _user = update.effective_user
                    _uname = " ".join(filter(None, [_user.first_name, _user.last_name])).strip() or f"@{_user.username or _user.id}"
                    await ctx.bot.send_message(
                        chat_id=APPEAL_NOTIFY_CHAT_ID,
                        text=f"📥 Hisobot olindi\n\n🏢 Firma: {firma_nomi}\n👤 Kim oldi: {_uname}\n📅 Oy: {_month_lbl}",
                    )
                except Exception as _ne:
                    logger.warning(f"[NOTIFY] Firma hisobot xabari xato: {_ne}")
        else:
            # Oy tanlash (FIRM_GET_MONTH_PICK). Kutilgan oy (masalan noyabr) hali
            # joylanmagan bo'lsa ham ro'yxatda turadi — bosilsa "5-sanadan keyin" deydi.
            _sorted_months = sorted(set(_months.keys()) | {_expected_month}, reverse=True)
            _btns = [
                [_month_display(m, language) + f" ({m})"]
                for m in _sorted_months
            ]
            _btns.append(["⬅️ Orqaga" if language == "uz" else "⬅️ Назад"])
            from telegram import ReplyKeyboardMarkup as _RKM
            ctx.user_data["firm_get_months"]    = _months
            ctx.user_data["firm_get_firm_info"] = firm_info
            ctx.user_data["firm_get_from_menu"] = from_menu
            ctx.user_data["firm_get_expected"]  = _expected_month
            ctx.user_data["firm_get_btns"]      = _btns
            await update.message.reply_text(
                "📅 *Qaysi oy hisobotini olmoqchisiz?*"
                if language == "uz" else
                "📅 *За какой месяц хотите получить отчёт?*",
                parse_mode="Markdown",
                reply_markup=_RKM(_btns, resize_keyboard=True, one_time_keyboard=True),
            )
            return FIRM_GET_MONTH_PICK
        # Firmaga faqat 2 narsa: "📋 ОПЛАТА ҲИСОБОТИ" + Excel fayl.
        # Firma/Summa/INN/Shartnoma va sotuv bloklari endi yuborilmaydi.
        if from_menu:
            from bot import main_keyboard, T, MENU
            is_admin = update.effective_user.id in ADMIN_IDS
            await update.message.reply_text(
                T[language]["menu"],
                parse_mode="Markdown",
                reply_markup=main_keyboard(language, is_admin),
            )
            return MENU
        return REPORTS_MENU
    # else: available_months > 1 → fayl firm_month_select_handler da yuboriladi

    # ── 4. Shartnoma / INN / To'lov bloki ────────────────────────────────────
    _summa_raw    = (summa_info or {}).get("summa", "")
    _summa_rounded, _summa_asl = _round_summa_to_million(_summa_raw) if _summa_raw else ("", "")
    _inn_disp     = (summa_info or {}).get("inn", "")
    _dogovor_disp = ((summa_info or {}).get("dogovor") or (summa_info or {}).get("shartnoma", ""))

    if language == "uz":
        lines = [f"*Firma:* `{firma_nomi}`"]
        if _summa_rounded:
            _summa_line = f"*Summa:* `{_summa_rounded}`"
            if _summa_asl and _summa_asl != _summa_rounded:
                _summa_line += f" ({_summa_asl})"
            lines.append(_summa_line)
        if _inn_disp:
            lines.append(f"*INN:* `{_inn_disp}`")
        if _dogovor_disp:
            lines.append(f"*Shartnoma:* `{_dogovor_disp}`")
        lines.append("реализация")
    else:
        lines = [f"*Фирма:* `{firma_nomi}`"]
        if _summa_rounded:
            _summa_line = f"*Сумма:* `{_summa_rounded}`"
            if _summa_asl and _summa_asl != _summa_rounded:
                _summa_line += f" ({_summa_asl})"
            lines.append(_summa_line)
        if _inn_disp:
            lines.append(f"*ИНН:* `{_inn_disp}`")
        if _dogovor_disp:
            lines.append(f"*Договор:* `{_dogovor_disp}`")
        lines.append("реализация")

    # ── 5. Hisobot bloki ─────────────────────────────────────────────────────
    if len(available_months) == 0:
        # Oylik varaq yo'q — To'lovlar'dan eski ma'lumotni ko'rsat
        sotuv   = (summa_info or {}).get("sotuv", "")
        priod   = (summa_info or {}).get("priod", "")
        ostatok = (summa_info or {}).get("ostatok", "")
        yangi   = (summa_info or {}).get("yangilangan", "")
        lines.append("")
        if sotuv or ostatok:
            lines.append("📊 *Sotish hisoboti:*" if language == "uz" else "📊 *Отчёт по продажам:*")
            if sotuv:
                lines.append(f"  💰 {'Sotuv' if language == 'uz' else 'Продажи'}: *{sotuv}*")
            if ostatok:
                lines.append(f"  📦 {'Qoldiq' if language == 'uz' else 'Остаток'}: *{ostatok}*")
            if yangi:
                lines.append(f"  🕐 {'Yangilangan' if language == 'uz' else 'Обновлено'}: {yangi}")
        else:
            lines.append(
                "📊 Sotish hisoboti hali yuklanmagan." if language == "uz"
                else "📊 Отчёт по продажам ещё не загружен."
            )
        await update.message.reply_text("\n".join(lines), parse_mode="Markdown")
        if from_menu:
            from bot import main_keyboard, T, MENU
            is_admin = update.effective_user.id in ADMIN_IDS
            await update.message.reply_text(
                T[language]["menu"],
                parse_mode="Markdown",
                reply_markup=main_keyboard(language, is_admin),
            )
            return MENU
        return REPORTS_MENU

    elif len(available_months) == 1 and available_months[0] == _expected_month:
        # Faqat bitta oy (va u kutilgan oy) — to'g'ridan-to'g'ri ko'rsat
        mk     = available_months[0]
        mdata  = await run_read(_get_firm_monthly_data, firma_nomi, inn_val, mk)
        mdisp  = _month_display(mk, language)
        lines.append("")
        lines.append(
            f"📊 *Sotish hisoboti ({mdisp}):*" if language == "uz"
            else f"📊 *Отчёт по продажам ({mdisp}):*"
        )

        # Ta'minotchilar bo'yicha taqsimot — faylni qayta tahlil qilamiz
        by_supplier: dict = {}
        _fid = (mdata or {}).get("file_id", "") or firm_info.get("file_id", "")
        if _fid:
            try:
                _fobj   = await ctx.bot.get_file(_fid)
                _fbytes = bytes(await _fobj.download_as_bytearray())
                _parsed = await run_read(_parse_report_xlsx_totals, _fbytes)
                by_supplier = _parsed.get("by_supplier", {})
            except Exception as _pe:
                logger.warning(f"[FIRMS] Faylni qayta tahlil xato: {_pe}")

        if mdata:
            if mdata.get("sotuv"):
                lines.append(f"  💰 {'Sotuv' if language == 'uz' else 'Продажи'}: *{mdata['sotuv']}*")
            if mdata.get("ostatok"):
                lines.append(f"  📦 {'Qoldiq' if language == 'uz' else 'Остаток'}: *{mdata['ostatok']}*")
            if mdata.get("yangilangan"):
                lines.append(f"  🕐 {'Yangilangan' if language == 'uz' else 'Обновлено'}: {mdata['yangilangan']}")
        else:
            lines.append("  ❌ Ma'lumot topilmadi." if language == "uz" else "  ❌ Данные не найдены.")

        def _fmt_s(n: float) -> str:
            return f"{int(round(n)):,}".replace(",", " ")

        _sup_lines = _format_supplier_lines(by_supplier, _fmt_s, language)
        if _sup_lines:
            lines.append("")
            lines.append(
                "🏭 Ta'minotchilar bo'yicha:" if language == "uz"
                else "🏭 По поставщикам:"
            )
            lines.append(_sup_lines)

        await update.message.reply_text("\n".join(lines), parse_mode="Markdown")

        # Admin xabardorligi — firma hisobot olganda
        _sotuv_str  = (mdata or {}).get("sotuv", "—")
        _ostatok_str = (mdata or {}).get("ostatok", "—")
        _notif_text = (
            f"📩 *Firma hisobot oldi*\n🏢 {firma_nomi}\n📅 {mdisp}\n"
            f"💰 Sotuv: *{_sotuv_str}*\n📦 Qoldiq: *{_ostatok_str}*"
            if language == "uz" else
            f"📩 *Фирма запросила отчёт*\n🏢 {firma_nomi}\n📅 {mdisp}\n"
            f"💰 Продажи: *{_sotuv_str}*\n📦 Остаток: *{_ostatok_str}*"
        )
        if PAYMENT_GROUP_ID and not _for_admin:
            try:
                await ctx.bot.send_message(chat_id=PAYMENT_GROUP_ID, text=_notif_text, parse_mode="Markdown")
            except Exception as _ne:
                logger.warning(f"[FIRMS] Guruh xabardorlik xato: {_ne}")

        if from_menu:
            from bot import main_keyboard, T, MENU
            is_admin = update.effective_user.id in ADMIN_IDS
            await update.message.reply_text(
                T[language]["menu"],
                parse_mode="Markdown",
                reply_markup=main_keyboard(language, is_admin),
            )
            return MENU
        return REPORTS_MENU

    else:
        # Bir necha oy — oy tanlash klaviaturasi
        lines.append("")
        lines.append(
            "📅 Qaysi oy hisobotini ko'rmoqchisiz?" if language == "uz"
            else "📅 Отчёт за какой месяц хотите посмотреть?"
        )
        await update.message.reply_text("\n".join(lines), parse_mode="Markdown")

        # Klaviatura: har bir oy alohida tugma. Kutilgan oy (masalan noyabr) hali
        # joylanmagan bo'lsa ham ro'yxatda turadi — bosilsa "5-sanadan keyin" deydi.
        month_buttons = [
            [_month_display(mk, language)]
            for mk in sorted(set(available_months) | {_expected_month}, reverse=True)
        ]
        month_buttons.append([back_txt])
        kb = ReplyKeyboardMarkup(month_buttons, resize_keyboard=True)

        await update.message.reply_text(
            "📅 Oyni tanlang:" if language == "uz" else "📅 Выберите месяц:",
            reply_markup=kb,
        )

        # Holatni saqlash
        ctx.user_data["report_firma_nomi"]    = firma_nomi
        ctx.user_data["report_inn"]           = inn_val
        ctx.user_data["report_available_months"] = available_months
        ctx.user_data["report_expected"]      = _expected_month
        if from_menu:
            ctx.user_data["firm_report_from_menu"] = True
        return FIRM_MONTH_SELECT


def appeal_keyboard(language: str = "uz"):
    from telegram import ReplyKeyboardMarkup
    if language == "ru":
        return ReplyKeyboardMarkup([
            ["🏢 Фирмам"],
            ["💊 Аптекам (заведующим)"],
            ["📋 Неотвеченные обращения"],
            ["⬅️ Назад"],
        ], resize_keyboard=True)
    return ReplyKeyboardMarkup([
        ["🏢 Firmalarga"],
        ["💊 Dorixonalarga (mudirlarga)"],
        ["📋 Javob berilmagan murojaatlar"],
        ["⬅️ Orqaga"],
    ], resize_keyboard=True)


def appeal_target_keyboard(language: str = "uz"):
    from telegram import ReplyKeyboardMarkup
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    if language == "ru":
        return ReplyKeyboardMarkup([
            ["👥 Всем"],
            ["☑️ Выбранным"],
            [back_txt],
        ], resize_keyboard=True)
    return ReplyKeyboardMarkup([
        ["👥 Hammaga"],
        ["☑️ Bir nechtaga (tanlab)"],
        [back_txt],
    ], resize_keyboard=True)


# Murojaat paroli: Railway → Variables → APPEAL_PAROL; bo'lmasa FIRM_UPLOAD_PAROL; bo'lmasa — "офис".
# Parol o'zgarsa, oldin kirganlardan ham yangi parol so'raladi.
APPEAL_PAROL = (os.getenv("APPEAL_PAROL", "") or os.getenv("FIRM_UPLOAD_PAROL", "") or "офис").strip()


# ─── Firma otchyotini yuklash (Admin xlsx → Google Sheets) ─────────────────────

def _parse_report_xlsx_totals(xlsx_bytes: bytes) -> dict:
    """
    Aylanma hisoboti xlsx faylidan jami sotuv summasi, oxirgi qoldiq va
    har bir поставщик (производитель) bo'yicha alohida natijalarni qaytaradi.

    Ikki format qo'llab-quvvatlanadi:

    13-ustunli format (klassik "Оборот по сети"):
      [0]  наименование  [1] производитель  [2] филиал
      [3]  ост нач кол   [4]  ост нач сум
      [5]  покупка кол   [6]  покупка сум
      [7]  продажа кол   [8]  продажа сум   ← sotuv
      [9]  перемещение к [10] перемещение с
      [11] ост кон кол   [12] ост кон сум   ← ostatok

    17-ustunli format (возврат va инвентаризация ustunlari bilan):
      [0]  наименование  [1] производитель  [2] филиал
      [3]  ост нач кол   [4]  ост нач сум
      [5]  покупка кол   [6]  покупка сум
      [7]  продажа кол   [8]  продажа сум   ← sotuv
      [9]  возврат кол   [10] возврат сум
      [11] инвент кол    [12] инвент сум
      [13] перемещение к [14] перемещение с
      [15] ост кон кол   [16] ост кон сум   ← ostatok

    Har ikki formatda ham:
    - "по сети" qatori dori bloki uchun umumiy summani ko'rsatadi (ustuvor)
    - "по сети" yo'q bo'lsa, barcha filial qatorlari yig'iladi
    - "склад" va "инвентаризация" filiallar ham umumiy summaga qo'shiladi
    - Производитель (ustun 1) bo'yicha alohida hisobot by_supplier da qaytariladi

    Qaytaradi: {
        "sotuv": float, "priod": float, "ostatok": float, "products": int,
        "by_supplier": {sup_name: {"sotuv": float, "ostatok": float}, ...}
    }
    """
    import openpyxl
    import io as _io
    from collections import defaultdict

    wb = openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), data_only=True)

    total_sotuv   = 0.0
    total_priod   = 0.0
    total_ostatok = 0.0
    products_found = 0

    # Barcha varaqlar bo'yicha поставщик yig'masi
    all_sup_net: dict = defaultdict(lambda: {"sotuv": 0.0, "ostatok": 0.0})
    all_sup_fil: dict = defaultdict(lambda: {"sotuv": 0.0, "ostatok": 0.0})
    all_sup_net_keys: set = set()  # "по сети" qatori bo'lgan поставщиклар

    for ws in wb.worksheets:
        rows = list(ws.iter_rows(min_row=1, values_only=True))
        if len(rows) < 3:
            continue

        # ── Sarlavha qatorlaridan ustun indekslarini aniqlash ─────────────
        h1 = [str(c).strip().lower() if c is not None else "" for c in rows[0]]
        h2 = [str(c).strip().lower() if c is not None else "" for c in rows[1]]

        def _find_sum_col(keyword: str) -> int | None:
            """h1 dagi 'keyword' sarlavhasi ostidagi 'сумма' subustun indeksini qaytaradi."""
            start = next((i for i, v in enumerate(h1) if keyword in v), None)
            if start is None:
                return None
            for i in range(start, min(start + 4, len(h2))):
                if "сум" in h2[i]:
                    return i
            return None

        sotuv_col   = _find_sum_col("продажа")
        priod_col   = _find_sum_col("покупка")
        ostatok_col = _find_sum_col("остаток на конец") or _find_sum_col("остаток к")

        if sotuv_col   is None: sotuv_col   = 8
        if priod_col   is None: priod_col   = 6
        if ostatok_col is None: ostatok_col = 16

        # ── Filial va поставщик ustunlarini sarlavhadan aniqlash ──────────
        # Ba'zi fayllarda: наимен(0) | произв(1) | поставщик(2) | филиал(3)
        # Standart format:  наимен(0) | произв(1) | филиал(2)
        filial_col = next(
            (i for i, v in enumerate(h1) if "филиал" in v),
            None,
        )
        if filial_col is None:
            filial_col = next(
                (i for i, v in enumerate(h2) if "филиал" in v),
                2,
            )
        numeric_check_col = filial_col + 1

        # поставщик ustuni: headerda topilsa — u, yo'q bo'lsa — произв (col 1)
        supplier_col = next(
            (i for i, v in enumerate(h1) if "поставщик" in v),
            None,
        )
        if supplier_col is None:
            supplier_col = next(
                (i for i, v in enumerate(h2) if "поставщик" in v),
                1,   # zaxira: производитель (col 1)
            )

        # ── Ma'lumot qatorlarini qayta ishlash ────────────────────────────
        # Kalit: (dori_nomi, поставщик) — har bir juftlik alohida blok
        drug_sup_blocks: dict = {}
        current_drug     = None
        current_supplier = "—"

        def _block(drug: str, sup: str) -> dict:
            key = (drug, sup)
            if key not in drug_sup_blocks:
                drug_sup_blocks[key] = {
                    "net_sotuv":   None, "net_priod":   None, "net_ostatok":  None,
                    "fil_sotuv":   0.0,  "fil_priod":   0.0,  "fil_ostatok":  0.0,
                    "has_filials": False,
                }
            return drug_sup_blocks[key]

        for r in rows[2:]:
            if not r or len(r) <= filial_col:
                continue
            filial = r[filial_col]
            if not filial:
                continue
            num_val = r[numeric_check_col] if numeric_check_col < len(r) else None
            if not isinstance(num_val, (int, float)):
                continue

            if r[0]:
                current_drug = str(r[0]).strip()
            if supplier_col < len(r) and r[supplier_col]:
                current_supplier = str(r[supplier_col]).strip()
            if current_drug is None:
                continue

            blk = _block(current_drug, current_supplier)

            def _v(col, _r=r):
                v = _r[col] if col < len(_r) else None
                return float(v) if isinstance(v, (int, float)) else 0.0

            sotuv_sum   = abs(_v(sotuv_col))
            priod_sum   = abs(_v(priod_col))
            ostatok_sum =     _v(ostatok_col)

            filial_lower = str(filial).strip().lower()
            if filial_lower == "по сети":
                # "по сети" — ustuvor manba; bir xil kalit bo'lsa yig'amiz
                if blk["net_sotuv"] is None:
                    blk["net_sotuv"]   = sotuv_sum
                    blk["net_priod"]   = priod_sum
                    blk["net_ostatok"] = ostatok_sum
                else:
                    blk["net_sotuv"]   += sotuv_sum
                    blk["net_priod"]   += priod_sum
                    blk["net_ostatok"] += ostatok_sum
                # Поставщик bo'yicha "по сети" yig'ma
                all_sup_net[current_supplier]["sotuv"]   += sotuv_sum
                all_sup_net[current_supplier]["ostatok"] += ostatok_sum
                all_sup_net_keys.add(current_supplier)
            else:
                # Barcha filiallar: "склад", "инвентаризация" va boshqalar
                # hammasi umumiy summaga kiradi
                blk["fil_sotuv"]   += sotuv_sum
                blk["fil_priod"]   += priod_sum
                blk["fil_ostatok"] += ostatok_sum
                blk["has_filials"]  = True
                all_sup_fil[current_supplier]["sotuv"]   += sotuv_sum
                all_sup_fil[current_supplier]["ostatok"] += ostatok_sum

        # ── Natijalarni dori bo'yicha yig'amiz ───────────────────────────
        drug_net_s: dict = defaultdict(float)
        drug_net_p: dict = defaultdict(float)
        drug_net_o: dict = defaultdict(float)
        drug_fil_s: dict = defaultdict(float)
        drug_fil_p: dict = defaultdict(float)
        drug_fil_o: dict = defaultdict(float)
        drug_has_n: set  = set()
        drug_has_f: set  = set()

        for (drug, _sup), blk in drug_sup_blocks.items():
            if blk["net_sotuv"] is not None:
                drug_net_s[drug] += blk["net_sotuv"]
                drug_net_p[drug] += blk["net_priod"]   or 0.0
                drug_net_o[drug] += blk["net_ostatok"] or 0.0
                drug_has_n.add(drug)
            if blk["has_filials"]:
                drug_fil_s[drug] += blk["fil_sotuv"]
                drug_fil_p[drug] += blk["fil_priod"]
                drug_fil_o[drug] += blk["fil_ostatok"]
                drug_has_f.add(drug)

        for drug in drug_has_n | drug_has_f:
            products_found += 1
            if drug in drug_has_n:
                total_sotuv   += drug_net_s[drug]
                total_priod   += drug_net_p[drug]
                total_ostatok += drug_net_o[drug]
            else:
                total_sotuv   += drug_fil_s[drug]
                total_priod   += drug_fil_p[drug]
                total_ostatok += drug_fil_o[drug]

    # ── Поставщик bo'yicha yig'ma ─────────────────────────────────────────
    # "по сети" qatori bor поставщик uchun all_sup_net ishlatiladi (aniqroq).
    # Faqat filial qatorlari bo'lgan поставщик uchun all_sup_fil (zaxira).
    by_supplier: dict = {}
    for sup, vals in all_sup_net.items():
        if vals["sotuv"] or vals["ostatok"]:
            by_supplier[sup] = {"sotuv": vals["sotuv"], "ostatok": vals["ostatok"]}
    for sup, vals in all_sup_fil.items():
        if sup not in all_sup_net_keys and (vals["sotuv"] or vals["ostatok"]):
            by_supplier[sup] = {"sotuv": vals["sotuv"], "ostatok": vals["ostatok"]}

    return {
        "sotuv":       total_sotuv,
        "priod":       total_priod,
        "ostatok":     total_ostatok,
        "products":    products_found,
        "by_supplier": by_supplier,
    }


def _build_xulosа_sheet(
    xlsx_bytes: bytes,
    by_supplier: dict,
    sotuv: float,
    ostatok: float,
) -> bytes:
    """
    xlsx_bytes ichiga 'Хулоса' nomli yangi лист qo'shadi —
    ta'minotchilar bo'yicha sotuv/qoldiq jadvali va jami summalar.
    Qaytaradi: yangilangan xlsx bytes.
    """
    import openpyxl as _xl
    import io as _io
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = _xl.load_workbook(_io.BytesIO(xlsx_bytes), data_only=True)

    if "Хулоса" in wb.sheetnames:
        del wb["Хулоса"]
    ws = wb.create_sheet("Хулоса")

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20

    thin   = Side(style="thin", color="AAAAAA")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    h_font = Font(bold=True, color="FFFFFF", size=11)
    h_fill = PatternFill("solid", fgColor="2E5E8E")
    t_font = Font(bold=True, size=11)
    t_fill = PatternFill("solid", fgColor="D6E4F0")
    row_fills = [PatternFill("solid", fgColor="EBF3FB"),
                 PatternFill("solid", fgColor="FFFFFF")]
    center = Alignment(horizontal="center", vertical="center")
    right  = Alignment(horizontal="right",  vertical="center")
    left   = Alignment(horizontal="left",   vertical="center")

    def _fmt(n: float) -> str:
        return f"{int(round(n)):,}".replace(",", " ")

    r = 1
    ws.merge_cells(f"A{r}:C{r}")
    cell = ws.cell(row=r, column=1, value="Таъминотчилар бўйича хулоса")
    cell.font = Font(bold=True, size=13, color="1A3A5C")
    cell.alignment = center
    ws.row_dimensions[r].height = 26
    r += 1

    for col, txt in enumerate(
        ["Таъминотчи", "Sotuv (so'm)", "Qoldiq (so'm)"], 1
    ):
        cell = ws.cell(row=r, column=col, value=txt)
        cell.font = h_font
        cell.fill = h_fill
        cell.alignment = center
        cell.border = border
    ws.row_dimensions[r].height = 20
    r += 1

    sorted_items = sorted(
        [(sup, v.get("sotuv", 0.0), v.get("ostatok", 0.0))
         for sup, v in by_supplier.items()],
        key=lambda x: (-x[1], -x[2]),
    )
    for i, (sup, s, o) in enumerate(sorted_items):
        fill = row_fills[i % 2]
        a = ws.cell(row=r, column=1, value=sup)
        b = ws.cell(row=r, column=2, value=_fmt(s) if s else "—")
        c = ws.cell(row=r, column=3, value=_fmt(o) if o else "—")
        for cell in (a, b, c):
            cell.fill = fill
            cell.border = border
        a.alignment = left
        b.alignment = right
        c.alignment = right
        r += 1

    # Jami
    a = ws.cell(row=r, column=1, value="JAMI SOTUV / QOLDIQ")
    b = ws.cell(row=r, column=2, value=_fmt(sotuv))
    c = ws.cell(row=r, column=3, value=_fmt(ostatok))
    for cell in (a, b, c):
        cell.font = t_font
        cell.fill = t_fill
        cell.border = border
    a.alignment = left
    b.alignment = right
    c.alignment = right
    ws.row_dimensions[r].height = 20

    out = _io.BytesIO()
    wb.save(out)
    return out.getvalue()


def _format_supplier_lines(by_supplier: dict, fmt_fn, language: str,
                            max_suppliers: int = 15) -> str:
    """
    Ta'minotchilar bo'yicha jadval (admin xabari va auto-caption uchun).

    Format (monospace kod blok, dinamik ustun kengliklari):
        Ta'minotchi          Sotuv         Qoldiq
        ─────────────────────────────────────────
        махмаджон нурафшон   19 325 023    78 267 062
        склад                 1 323 432     4 996 981
        гранд фарм               64 185             —

    Tartib: sotuv bo'yicha kamayish, sotuv teng bo'lsa qoldiq bo'yicha.
    Sotuv yoki qoldiq = 0 bo'lsa "—" ko'rsatiladi.
    Bo'sh string qaytarilsa — ma'lumot yo'q.
    """
    if not by_supplier:
        return ""

    s_lbl    = "Sotuv"       if language == "uz" else "Продажи"
    o_lbl    = "Qoldiq"      if language == "uz" else "Остаток"
    name_lbl = "Ta'minotchi" if language == "uz" else "Поставщик"

    # 1) Filtrlash va saralash: sotuv bo'yicha kamayish, keyin qoldiq bo'yicha
    rows = [
        (sup, vals.get("sotuv", 0.0), vals.get("ostatok", 0.0))
        for sup, vals in by_supplier.items()
        if vals.get("sotuv", 0) or vals.get("ostatok", 0)
    ]
    rows.sort(key=lambda x: (-x[1], -x[2]))

    shown  = rows[:max_suppliers]
    hidden = len(rows) - len(shown)

    def _val(v: float) -> str:
        return fmt_fn(v) if v else "—"

    # 2) Ustun kengliklari — ma'lumotlarga qarab dinamik hisoblanadi
    s_vals = [_val(s) for _, s, _ in shown]
    o_vals = [_val(o) for _, _, o in shown]

    NAME_W = max(len(name_lbl), max((len(sup) for sup, *_ in shown), default=0))
    NAME_W = min(NAME_W, 22)          # maksimum 22 belgi
    S_W    = max(len(s_lbl), max((len(v) for v in s_vals), default=0))
    O_W    = max(len(o_lbl), max((len(v) for v in o_vals), default=0))

    def _trunc(s: str, n: int) -> str:
        return s if len(s) <= n else s[:n - 1] + "…"

    # 3) Jadval qatorlari
    hdr  = f"{name_lbl.ljust(NAME_W)}  {s_lbl.rjust(S_W)}  {o_lbl.rjust(O_W)}"
    sep  = "─" * len(hdr)

    body_lines = [hdr, sep]
    for (sup, s, o), sv, ov in zip(shown, s_vals, o_vals):
        name = _trunc(sup, NAME_W).ljust(NAME_W)
        body_lines.append(f"{name}  {sv.rjust(S_W)}  {ov.rjust(O_W)}")

    if hidden:
        tail = (f"... va yana {hidden} ta ta'minotchi"
                if language == "uz" else
                f"... и ещё {hidden} поставщик(а)")
        body_lines.append(tail)

    # 4) Monospace blok (Telegram Markdown)
    return "```\n" + "\n".join(body_lines) + "\n```"


def _find_firm_row_in_tolovlar(caption: str):
    """
    "To'lovlar" varag'idan firma qatorini caption orqali topadi.
    Caption INN (raqam) yoki firma nomi bo'lishi mumkin.

    Qaytaradi: (gspread.Worksheet, row_index_1based, row_dict) yoki None.
    """
    import re as _re
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
        all_values = ws.get_all_values()
        if not all_values:
            return None
        header = all_values[0]

        caption_clean = caption.strip()
        # INN: bo'shliqlarni olib tashlagan holda faqat raqamlardan iborat (9-12 ta belgi)
        caption_digits = _re.sub(r"\s+", "", caption_clean)
        is_inn = bool(_re.fullmatch(r"\d{9,12}", caption_digits))
        if is_inn:
            caption_clean = caption_digits  # bo'shliqsiz raqam bilan solishtirish
        norm_caption = _norm_firma_nomi(caption_clean)

        inn_col = next((i for i, h in enumerate(header) if "inn" in h.lower()), None)
        name_col = next(
            (i for i, h in enumerate(header) if "firma" in h.lower() or "нomi" in h.lower()),
            None,
        )
        if name_col is None:
            name_col = 0  # birinchi ustun

        for row_i, row in enumerate(all_values[1:], start=2):
            if is_inn and inn_col is not None:
                # Sheetdagi INN ni ham bo'shliqsiz solishtirish
                cell_inn = _re.sub(r"\s+", "", str(row[inn_col]).strip()) if inn_col < len(row) else ""
                if cell_inn == caption_clean:
                    return ws, row_i, dict(zip(header, row))
            else:
                cell_name = str(row[name_col]).strip() if name_col < len(row) else ""
                if _norm_firma_nomi(cell_name) == norm_caption:
                    return ws, row_i, dict(zip(header, row))

        # Topilmadi — fuzzy search
        from thefuzz import process as _fuzz_proc, fuzz as _fuzz
        names_list = [
            str(row[name_col]).strip()
            for row in all_values[1:]
            if name_col < len(row) and row[name_col]
        ]
        best = _fuzz_proc.extractOne(caption_clean, names_list, scorer=_fuzz.token_sort_ratio)
        if best and best[1] >= 75:
            matched_name = _norm_firma_nomi(best[0])
            for row_i, row in enumerate(all_values[1:], start=2):
                cell_name = str(row[name_col]).strip() if name_col < len(row) else ""
                if _norm_firma_nomi(cell_name) == matched_name:
                    return ws, row_i, dict(zip(header, row))

        return None
    except Exception as e:
        logger.error(f"[FIRM_REPORT] _find_firm_row_in_tolovlar xato: {e}")
        return None


def _find_all_firm_rows_in_tolovlar(caption: str) -> list:
    """
    "To'lovlar" varag'idan berilgan caption (firma nomi yoki INN) ga mos
    barcha qatorlarni qaytaradi — bir xil firma nomiga ikki xil shartnoma
    mavjud bo'lsa, ikkisi ham topiladi.

    Qaytaradi: [{"row_i": int, "firma_nomi": str, "shartnoma": str, "inn": str,
                  "holati": str, "summa": str, "sotuv": str, "ostatok": str,
                  "yangilangan": str}, ...]
    Topilmasa: bo'sh ro'yxat []
    """
    import re as _re
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
        all_values = ws.get_all_values()
        if not all_values:
            return []
        header = all_values[0]

        caption_clean = caption.strip()
        caption_digits = _re.sub(r"\s+", "", caption_clean)
        is_inn = bool(_re.fullmatch(r"\d{9,12}", caption_digits))
        if is_inn:
            caption_clean = caption_digits
        norm_caption = _norm_firma_nomi(caption_clean)

        inn_col = next((i for i, h in enumerate(header) if "inn" in h.lower()), None)
        name_col = next(
            (i for i, h in enumerate(header) if "firma" in h.lower() or "нomi" in h.lower()),
            0,
        )

        def _row_to_entry(row_i, row):
            rd = dict(zip(header, row))
            return {
                "row_i":       row_i,
                "firma_nomi":  str(rd.get("Firma nomi", "")).strip(),
                "shartnoma":   str(rd.get("Shartnoma raqami", "")).strip(),
                "inn":         str(rd.get("INN", "")).strip(),
                "holati":      str(rd.get("Holati", "")).strip(),
                "summa":       str(rd.get("Summa", "")).strip(),
                "sotuv":       str(rd.get("Sotuv (so'm)", "")).strip(),
                "ostatok":     str(rd.get("Ostatok (so'm)", "")).strip(),
                "yangilangan": str(rd.get("Yangilangan", "")).strip(),
            }

        results = []
        for row_i, row in enumerate(all_values[1:], start=2):
            if is_inn and inn_col is not None:
                cell_inn = _re.sub(r"\s+", "", str(row[inn_col]).strip()) if inn_col < len(row) else ""
                if cell_inn == caption_clean:
                    results.append(_row_to_entry(row_i, row))
            else:
                cell_name = str(row[name_col]).strip() if name_col < len(row) else ""
                if _norm_firma_nomi(cell_name) == norm_caption:
                    results.append(_row_to_entry(row_i, row))

        # Aniq topilmasa — fuzzy qidirish (bitta eng yaxshi moslikni topib shu nom bo'yicha barcha qatorni qaytarish)
        if not results and not is_inn:
            from thefuzz import process as _fuzz_proc, fuzz as _fuzz
            names_list = [
                str(row[name_col]).strip()
                for row in all_values[1:]
                if name_col < len(row) and row[name_col]
            ]
            best = _fuzz_proc.extractOne(caption_clean, names_list, scorer=_fuzz.token_sort_ratio)
            if best and best[1] >= 75:
                matched_norm = _norm_firma_nomi(best[0])
                for row_i, row in enumerate(all_values[1:], start=2):
                    cell_name = str(row[name_col]).strip() if name_col < len(row) else ""
                    if _norm_firma_nomi(cell_name) == matched_norm:
                        results.append(_row_to_entry(row_i, row))

        return results
    except Exception as e:
        logger.error(f"[FIRM_REPORT] _find_all_firm_rows_in_tolovlar xato: {e}")
        return []


def _entry_to_summa_info(entry: dict) -> dict:
    """
    _find_all_firm_rows_in_tolovlar natijasidagi bir qatorni
    get_firm_summa() qaytaruviga o'xshash dict ga aylantiradi.
    Postawchik bir necha shartnomadan birini tanlaganidan keyin
    _send_firm_direct_report ga uzatish uchun ishlatiladi.
    """
    return {
        "shartnoma":   entry.get("shartnoma", ""),
        "inn":         entry.get("inn", ""),
        "dogovor":     entry.get("shartnoma", ""),
        "summa":       entry.get("summa", ""),
        "holati":      entry.get("holati", ""),
        "sotuv":       entry.get("sotuv", ""),
        "priod":       "",
        "ostatok":     entry.get("ostatok", ""),
        "yangilangan": entry.get("yangilangan", ""),
    }


def _update_firm_totals_by_row_index(row_i: int, sotuv: float, priod: float, ostatok: float) -> str:
    """
    "To'lovlar" varag'ining row_i-qatoriga sotuv va ostatok yozadi.
    ws ni qayta ochadi — contract_select kabi kechiktirilgan yozish uchun ishlatiladi.
    """
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _find_worksheet_flexible(sh, TOLOVLAR_WS_NAME)
        return _update_firm_totals_in_sheet(ws, row_i, sotuv, priod, ostatok)
    except Exception as e:
        logger.error(f"[FIRM_REPORT] _update_firm_totals_by_row_index xato: {e}")
        return str(e)


def _update_firm_totals_in_sheet(
    ws, row_i: int, sotuv: float, priod: float, ostatok: float
) -> str:
    """
    "To'lovlar" varag'ining row_i-qatoriga sotuv, priod va ostatok summasini yozadi.
    Ustunlar mavjud bo'lmasa, sarlavhaga avtomatik qo'shiladi.

    Qaytaradi: "ok" yoki xato xabari.
    """
    import datetime as _dt
    try:
        all_values = ws.get_all_values()
        header = list(all_values[0]) if all_values else []

        def _get_or_create_col(col_name: str) -> int:
            """Ustun indeksini (1-based) qaytaradi; yo'q bo'lsa oxiriga qo'shadi."""
            nonlocal header
            for i, h in enumerate(header):
                if h.strip().lower() == col_name.strip().lower():
                    return i + 1
            new_col = len(header) + 1
            header.append(col_name)
            ws.update_cell(1, new_col, col_name)
            return new_col

        sotuv_col   = _get_or_create_col("Sotuv (so'm)")
        ostatok_col = _get_or_create_col("Ostatok (so'm)")
        date_col    = _get_or_create_col("Yangilangan")

        today = _dt.date.today().strftime("%d.%m.%Y")

        def _fmt(n: float) -> str:
            return f"{int(round(n)):,}".replace(",", " ")

        ws.update_cell(row_i, sotuv_col,   _fmt(sotuv))
        ws.update_cell(row_i, ostatok_col, _fmt(ostatok))
        ws.update_cell(row_i, date_col,    today)
        return "ok"
    except Exception as e:
        logger.error(f"[FIRM_REPORT] _update_firm_totals_in_sheet xato: {e}")
        return str(e)


# ─── Oylik varaqlar (monthly sheets) ──────────────────────────────────────────

_MONTHS_UZ = {
    1: "Yanvar", 2: "Fevral", 3: "Mart", 4: "Aprel",
    5: "May", 6: "Iyun", 7: "Iyul", 8: "Avgust",
    9: "Sentabr", 10: "Oktabr", 11: "Noyabr", 12: "Dekabr",
}
_MONTHS_RU = {
    1: "Январь", 2: "Февраль", 3: "Март", 4: "Апрель",
    5: "Май", 6: "Июнь", 7: "Июль", 8: "Август",
    9: "Сентябрь", 10: "Октябрь", 11: "Ноябрь", 12: "Декабрь",
}

MONTHLY_SHEET_COLUMNS = [
    "Firma nomi", "INN", "Sotuv (so'm)", "Ostatok (so'm)", "Yangilangan", "FileID", "FileName"
]


# Oyi yozilmagan eski formatdagi fayllar (Firmalar varag'ida faqat file_id) — "Eski hisobot".
# Ilgari bunday fayl har doim "o'tgan oy" deb ko'rsatilardi va eski fayl yangi oy hisoboti bo'lib chiqardi.
LEGACY_MONTH_KEY = "2000-01"


def _month_key() -> str:
    """Hozirgi oy uchun 'YYYY-MM' kalitini qaytaradi."""
    import datetime as _dt
    return _dt.date.today().strftime("%Y-%m")


def _prev_month_key() -> str:
    """Oldingi oy uchun 'YYYY-MM' kalitini qaytaradi.
    Hisobot har doim OLDINGI oy uchun yuklanadi (masalan, sentabrda yuklansa → avgust)."""
    import datetime as _dt
    today = _dt.date.today()
    first_of_month = today.replace(day=1)
    prev_last = first_of_month - _dt.timedelta(days=1)
    return prev_last.strftime("%Y-%m")


def _recent_months(n: int = 4) -> list[str]:
    """Oxirgi n oyni 'YYYY-MM' formatida (yangi → eski tartibda) qaytaradi."""
    import datetime as _dt
    result = []
    today = _dt.date.today()
    for i in range(n):
        first = today.replace(day=1)
        for _ in range(i):
            first = (first - _dt.timedelta(days=1)).replace(day=1)
        result.append(first.strftime("%Y-%m"))
    return result


def _parse_firma_files_json(raw: str) -> dict:
    """
    Firmalar varag'idagi JSON qatorini parse qiladi.
    Format: {"2026-10": {"file_id": "...", "file_name": "..."}, ...}
    Eski fayl_id string bo'lsa yoki bo'sh bo'lsa — {} qaytaradi.
    """
    if not raw or not str(raw).strip():
        return {}
    raw = str(raw).strip()
    if not raw.startswith('{'):
        return {}  # eski format (raw file_id) — bo'sh dict
    try:
        import json as _j
        return _j.loads(raw)
    except Exception:
        return {}


async def _send_saved_oplata(ctx, chat_id, fdata: dict):
    """Hisobot yuklanganda saqlangan "📋 ОПЛАТА ҲИСОБОТИ" matnini firmaga yuboradi."""
    txt = (fdata or {}).get("oplata")
    if not txt:
        return
    try:
        await ctx.bot.send_message(chat_id=chat_id, text=txt, parse_mode="Markdown")
    except Exception:
        try:
            await ctx.bot.send_message(chat_id=chat_id, text=txt.replace("*", "").replace("_", ""))
        except Exception as e:
            logger.warning(f"[FIRMS] Oplata matnini yuborishda xato: {e}")


def _month_display(month_key: str, language: str = "uz") -> str:
    """'2026-08' → 'Avgust 2026' yoki 'Август 2026'."""
    if month_key == LEGACY_MONTH_KEY:
        return "Старый отчёт" if language == "ru" else "Eski hisobot"
    try:
        year, month = int(month_key[:4]), int(month_key[5:7])
        names = _MONTHS_RU if language == "ru" else _MONTHS_UZ
        return f"{names.get(month, month_key)} {year}"
    except Exception:
        return month_key


def _not_uploaded_text(month_key: str, language: str = "uz") -> str:
    """Kutilgan oy hisoboti hali joylanmagan bo'lsa — firma va adminga bir xil matn."""
    lbl = _month_display(month_key, language)
    if language == "ru":
        return (f"📭 Отчёт за *{lbl}* ещё не загружен.\n\n"
                f"🗓 Отчёт загружается *после 5-го числа* каждого месяца.\n"
                f"Попробуйте снова после этой даты.")
    return (f"📭 *{lbl}* hisoboti hali joylanmagan.\n\n"
            f"🗓 Hisobot har oyning *5-sanasidan keyin* joylanadi.\n"
            f"Shu kundan keyin qayta harakat qilib ko'ring.")


def _month_key_from_display(display: str, language: str = "uz") -> str | None:
    """'Avgust 2026' → '2026-08' (yoki None)."""
    names = _MONTHS_RU if language == "ru" else _MONTHS_UZ
    rev = {v.lower(): k for k, v in names.items()}
    parts = display.strip().split()
    if len(parts) >= 2:
        try:
            year = int(parts[-1])
            month_name = " ".join(parts[:-1]).lower()
            month = rev.get(month_name)
            if month:
                return f"{year:04d}-{month:02d}"
        except ValueError:
            pass
    return None


def _get_or_create_monthly_sheet(sh, month_key: str):
    """'YYYY-MM' nomli varaqni topadi yoki yangi yaratadi.
    Yangi varaq ochilganda avval 'туловлар' varag'idan, yo'q bo'lsa oldingi
    oylik varaqdan firmalar tartibini ko'chiradi (summalarsiz)."""
    try:
        return sh.worksheet(month_key)
    except gspread.exceptions.WorksheetNotFound:
        ws = sh.add_worksheet(title=month_key, rows=200, cols=10)
        ws.append_row(MONTHLY_SHEET_COLUMNS)

        # Shablon varaqni topish: avval "туловлар", yo'q bo'lsa oldingi oy
        template_ws = None
        template_name = ""

        # 1-urinish: "туловлар" varag'i
        for candidate in ["To'lovlar", "to'lovlar", "TO'LOVLAR", "туловлар", "Туловлар", "ТУЛОВЛАР", "tulovlar", "Tulovlar", "Tolovlar", "tolovlar"]:
            try:
                template_ws = sh.worksheet(candidate)
                template_name = candidate
                break
            except gspread.exceptions.WorksheetNotFound:
                continue

        # 2-urinish: oldingi oy (YYYY-MM)
        if template_ws is None:
            try:
                year, month = map(int, month_key.split("-"))
                if month == 1:
                    prev_year, prev_month = year - 1, 12
                else:
                    prev_year, prev_month = year, month - 1
                prev_key = f"{prev_year:04d}-{prev_month:02d}"
                template_ws = sh.worksheet(prev_key)
                template_name = prev_key
            except (ValueError, gspread.exceptions.WorksheetNotFound):
                pass

        if template_ws is None:
            logger.info(f"[MONTHLY] Shablon varaq topilmadi — {month_key} bo'sh boshlanadi")
            return ws

        # Shablon varaqdan firma nomi + INN ko'chirish
        try:
            tmpl_vals = template_ws.get_all_values()
            if len(tmpl_vals) > 1:
                tmpl_header = tmpl_vals[0]
                firma_col = next((i for i, h in enumerate(tmpl_header)
                                  if "firma" in h.strip().lower()), 0)
                inn_col   = next((i for i, h in enumerate(tmpl_header)
                                  if "inn" in h.strip().lower()), 1)
                rows_to_add = []
                for row in tmpl_vals[1:]:
                    firma = row[firma_col] if firma_col < len(row) else ""
                    inn   = row[inn_col]   if inn_col   < len(row) else ""
                    if firma or inn:
                        rows_to_add.append([firma, inn, "", "", "", "", ""])
                if rows_to_add:
                    ws.append_rows(rows_to_add)
                    logger.info(
                        f"[MONTHLY] '{template_name}' dan {len(rows_to_add)} ta firma "
                        f"{month_key} ga ko'chirildi"
                    )
        except Exception as _e:
            logger.warning(f"[MONTHLY] Shablon ko'chirishda xato: {_e}")

        return ws


def _save_to_monthly_sheet(
    firma_nomi: str, inn: str, month_key: str,
    sotuv: float, priod: float, ostatok: float,
    file_id: str = "", file_name: str = "",
) -> str:
    """
    SALARY_SHEET_ID dagi 'YYYY-MM' varaqda firma qatorini yangilaydi yoki yangi qo'shadi.
    file_id / file_name — Telegram fayl identifikatori (ixtiyoriy).
    Qaytaradi: "ok" yoki xato xabari.
    """
    import datetime as _dt
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = _get_or_create_monthly_sheet(sh, month_key)
        all_values = ws.get_all_values()
        header = list(all_values[0]) if all_values else MONTHLY_SHEET_COLUMNS[:]

        def _col(name: str) -> int:
            for i, h in enumerate(header):
                if h.strip().lower() == name.strip().lower():
                    return i + 1
            new_col = len(header) + 1
            header.append(name)
            ws.update_cell(1, new_col, name)
            return new_col

        name_col     = _col("Firma nomi")
        inn_col      = _col("INN")
        sotuv_col    = _col("Sotuv (so'm)")
        ostatok_col  = _col("Ostatok (so'm)")
        date_col     = _col("Yangilangan")
        fileid_col   = _col("FileID")
        filename_col = _col("FileName")

        today = _dt.date.today().strftime("%d.%m.%Y")
        def _fmt(n: float) -> str:
            return f"{int(round(n)):,}".replace(",", " ")

        norm_firma = _norm_firma_nomi(firma_nomi)
        row_i = None
        for i, row in enumerate(all_values[1:], start=2):
            cell_name = str(row[name_col - 1]).strip() if name_col - 1 < len(row) else ""
            cell_inn  = str(row[inn_col - 1]).strip()  if inn_col  - 1 < len(row) else ""
            if (inn and cell_inn == inn) or _norm_firma_nomi(cell_name) == norm_firma:
                row_i = i
                break

        batch = []
        def _bc(col, val):
            batch.append({"range": f"{_col_letter(col)}{row_i or 0}", "values": [[val]]})

        if row_i is None:
            new_row = [""] * len(header)
            new_row[name_col     - 1] = firma_nomi
            new_row[inn_col      - 1] = inn or ""
            new_row[sotuv_col    - 1] = _fmt(sotuv)
            new_row[ostatok_col  - 1] = _fmt(ostatok)
            new_row[date_col     - 1] = today
            new_row[fileid_col   - 1] = file_id   or ""
            new_row[filename_col - 1] = file_name or ""
            ws.append_row(new_row)
        else:
            upd = [
                {"range": f"{_col_letter(name_col)}{row_i}",    "values": [[firma_nomi]]},
                {"range": f"{_col_letter(inn_col)}{row_i}",     "values": [[inn or ""]]},
                {"range": f"{_col_letter(sotuv_col)}{row_i}",   "values": [[_fmt(sotuv)]]},
                {"range": f"{_col_letter(ostatok_col)}{row_i}", "values": [[_fmt(ostatok)]]},
                {"range": f"{_col_letter(date_col)}{row_i}",    "values": [[today]]},
            ]
            if file_id:
                upd.append({"range": f"{_col_letter(fileid_col)}{row_i}",   "values": [[file_id]]})
                upd.append({"range": f"{_col_letter(filename_col)}{row_i}", "values": [[file_name or ""]]})
            ws.batch_update(upd)

        return "ok"
    except Exception as e:
        logger.error(f"[MONTHLY] _save_to_monthly_sheet xato: {e}")
        return str(e)


def _col_letter(col: int) -> str:
    """1 → 'A', 2 → 'B', ..., 26 → 'Z', 27 → 'AA'"""
    s = ""
    while col > 0:
        col, r = divmod(col - 1, 26)
        s = chr(65 + r) + s
    return s


def _list_monthly_sheets_for_firm(firma_nomi: str, inn: str) -> list:
    """
    SALARY_SHEET_ID dagi 'YYYY-MM' nomli varaqlardan berilgan firma uchun
    ma'lumot mavjud bo'lgan oylar ro'yxatini qaytaradi (yangi → eski tartibda).
    """
    import re as _re
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        norm_firma = _norm_firma_nomi(firma_nomi)
        month_pat = _re.compile(r"^\d{4}-\d{2}$")

        result = []
        for ws_meta in sh.worksheets():
            if not month_pat.match(ws_meta.title):
                continue
            ws = sh.worksheet(ws_meta.title)
            all_values = ws.get_all_values()
            if len(all_values) < 2:
                continue
            header = all_values[0]
            try:
                name_idx = next(i for i, h in enumerate(header) if "firma" in h.lower())
                inn_idx  = next((i for i, h in enumerate(header) if "inn"   in h.lower()), None)
            except StopIteration:
                continue
            for row in all_values[1:]:
                cell_name = str(row[name_idx]).strip() if name_idx < len(row) else ""
                cell_inn  = str(row[inn_idx ]).strip() if inn_idx is not None and inn_idx < len(row) else ""
                if (inn and cell_inn == inn) or _norm_firma_nomi(cell_name) == norm_firma:
                    result.append(ws_meta.title)
                    break

        result.sort(reverse=True)  # yangi oylar avval
        return result
    except Exception as e:
        logger.error(f"[MONTHLY] _list_monthly_sheets_for_firm xato: {e}")
        return []


def _get_firm_monthly_data(firma_nomi: str, inn: str, month_key: str) -> dict | None:
    """
    'YYYY-MM' varaqdan berilgan firma uchun bir oylik ma'lumotni qaytaradi.
    """
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        ws = sh.worksheet(month_key)
        all_values = ws.get_all_values()
        if len(all_values) < 2:
            return None
        header = all_values[0]
        norm_firma = _norm_firma_nomi(firma_nomi)
        try:
            name_idx = next(i for i, h in enumerate(header) if "firma" in h.lower())
            inn_idx  = next((i for i, h in enumerate(header) if "inn"   in h.lower()), None)
        except StopIteration:
            return None
        for row in all_values[1:]:
            cell_name = str(row[name_idx]).strip() if name_idx < len(row) else ""
            cell_inn  = str(row[inn_idx ]).strip() if inn_idx is not None and inn_idx < len(row) else ""
            if (inn and cell_inn == inn) or _norm_firma_nomi(cell_name) == norm_firma:
                record = dict(zip(header, row))
                return {
                    "sotuv":       str(record.get("Sotuv (so'm)",   "")).strip(),
                    "priod":       str(record.get("Priod (so'm)",   "")).strip(),
                    "ostatok":     str(record.get("Ostatok (so'm)", "")).strip(),
                    "yangilangan": str(record.get("Yangilangan",    "")).strip(),
                    "file_id":     str(record.get("FileID",         "")).strip(),
                    "file_name":   str(record.get("FileName",       "")).strip(),
                }
        return None
    except gspread.exceptions.WorksheetNotFound:
        return None
    except Exception as e:
        logger.error(f"[MONTHLY] _get_firm_monthly_data xato: {e}")
        return None


def _cleanup_old_monthly_sheets(keep: int = 3) -> str:
    """
    SALARY_SHEET_ID dagi YYYY-MM nomli varaqlardan eng so'nggi `keep` tasini saqlaydi,
    qolganlarini (eski oylarni) o'chiradi.
    """
    import re as _re
    try:
        client = _get_client()
        sh = client.open_by_key(SALARY_SHEET_ID)
        month_pat = _re.compile(r"^\d{4}-\d{2}$")
        month_sheets = sorted(
            [ws for ws in sh.worksheets() if month_pat.match(ws.title)],
            key=lambda w: w.title,
            reverse=True,   # yangi → eski tartib
        )
        deleted = []
        for ws in month_sheets[keep:]:
            sh.del_worksheet(ws)
            deleted.append(ws.title)
        if deleted:
            logger.info(f"[MONTHLY] O'chirilgan eski varaqlar: {deleted}")
        return "ok"
    except Exception as e:
        logger.error(f"[MONTHLY] _cleanup_old_monthly_sheets xato: {e}")
        return str(e)


# ─────────────────────────────────────────────────────────────────────────────

async def firm_report_enter(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """'Firma otchyotini yuklash' bosganda chaqiriladi — avval parol so'raydi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    from telegram import ReplyKeyboardMarkup
    is_admin = update.effective_user.id in ADMIN_IDS

    # Admin bo'lsa yoki allaqachon parol kiritilgan bo'lsa — to'g'ri fayl yuklashga o'tish
    if is_admin or ctx.user_data.get("firm_upload_auth"):
        text = (
            "📥 *Firma otchyotini yuklash*\n\n"
            "Aylanma hisoboti (.xlsx) faylini yuboring.\n"
            "Fayl *izohiga* (caption) firma *nomini* yoki *INN raqamini* yozing.\n\n"
            "Misol izoh: `АВЕНСИС ГРУПП` yoki `123456789`"
            if language == "uz" else
            "📥 *Загрузить отчёт фирмы*\n\n"
            "Отправьте файл оборота (.xlsx).\n"
            "В *описании* (caption) файла укажите *название* фирмы или *ИНН*.\n\n"
            "Пример: `АВЕНСИС ГРУПП` или `123456789`"
        )
        ctx.user_data.pop("firm_upload_awaiting_password", None)
        await update.message.reply_text(
            text,
            parse_mode="Markdown",
            reply_markup=ReplyKeyboardMarkup([[back_txt]], resize_keyboard=True),
        )
        return FIRM_REPORT_WAIT

    # Parol so'rash
    ctx.user_data["firm_upload_awaiting_password"] = True
    await update.message.reply_text(
        "🔐 Parolni kiriting:" if language == "uz" else "🔐 Введите пароль:",
        reply_markup=ReplyKeyboardMarkup([[back_txt]], resize_keyboard=True),
    )
    return FIRM_REPORT_WAIT


async def firm_report_receive_file(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_REPORT_WAIT holatida — parol, faylni (xlsx) yoki 'Orqaga' matni qabul qiladi.
    """
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS

    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    txt = update.message.text.strip() if update.message and update.message.text else ""

    # ── Parol kutilmoqda ────────────────────────────────────────────────────
    if ctx.user_data.get("firm_upload_awaiting_password") and not update.message.document:
        if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
            ctx.user_data.pop("firm_upload_awaiting_password", None)
            ctx.user_data.pop("firm_upload_auth", None)
            from_new = ctx.user_data.pop("firm_upload_from_new_menu", False)
            if from_new:
                from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
                await update.message.reply_text(
                    "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
                    reply_markup=firm_reports_keyboard(language, is_admin),
                )
                return FIRM_REPORTS_MENU
            await update.message.reply_text(
                "📊 *Отчёт va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
                else "📊 *Отчёт и оплаты*\n\nВыберите раздел:",
                parse_mode="Markdown",
                reply_markup=payments_keyboard(language, is_admin),
            )
            return PAYMENTS_MENU

        if txt == FIRM_UPLOAD_PAROL:
            ctx.user_data["firm_upload_auth"] = True
            ctx.user_data.pop("firm_upload_awaiting_password", None)
            from telegram import ReplyKeyboardMarkup
            upload_text = (
                "✅ Parol to'g'ri!\n\n"
                "📥 *Firma otchyotini yuklash*\n\n"
                "Aylanma hisoboti (.xlsx) faylini yuboring.\n"
                "Fayl *izohiga* (caption) firma *nomini* yoki *INN raqamini* yozing.\n\n"
                "Misol izoh: `АВЕНСИС ГРУПП` yoki `123456789`"
                if language == "uz" else
                "✅ Пароль верный!\n\n"
                "📥 *Загрузить отчёт фирмы*\n\n"
                "Отправьте файл оборота (.xlsx).\n"
                "В *описании* (caption) файла укажите *название* фирмы или *ИНН*.\n\n"
                "Пример: `АВЕНСИС ГРУПП` или `123456789`"
            )
            await update.message.reply_text(
                upload_text,
                parse_mode="Markdown",
                reply_markup=ReplyKeyboardMarkup([[back_txt]], resize_keyboard=True),
            )
            return FIRM_REPORT_WAIT
        else:
            await update.message.reply_text(
                "❌ Parol noto'g'ri. Qayta kiriting:"
                if language == "uz" else
                "❌ Неверный пароль. Введите снова:"
            )
            return FIRM_REPORT_WAIT
    # ── Parol kutilmoqda tugadi ─────────────────────────────────────────────

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        from_new = ctx.user_data.pop("firm_upload_from_new_menu", False)
        if from_new:
            from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
            await update.message.reply_text(
                "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
                reply_markup=firm_reports_keyboard(language, is_admin),
            )
            return FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 *Отчёт va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
            else "📊 *Отчёт и оплаты*\n\nВыберите раздел:",
            parse_mode="Markdown",
            reply_markup=payments_keyboard(language, is_admin),
        )
        return PAYMENTS_MENU

    if not update.message.document:
        await update.message.reply_text(
            "❌ Iltimos, .xlsx fayl yuboring (caption da firma nomi yoki INN bilan)."
            if language == "uz" else
            "❌ Пожалуйста, отправьте .xlsx файл (с названием фирмы или ИНН в описании)."
        )
        return FIRM_REPORT_WAIT

    doc = update.message.document
    caption = (update.message.caption or "").strip()

    if not caption:
        await update.message.reply_text(
            "❌ Fayl izohiga (caption) firma nomini yoki INN ni yozing va qayta yuboring."
            if language == "uz" else
            "❌ Укажите название фирмы или ИНН в описании (caption) файла и отправьте снова."
        )
        return FIRM_REPORT_WAIT

    if not doc.file_name.lower().endswith(".xlsx"):
        await update.message.reply_text(
            "❌ Faqat .xlsx format qabul qilinadi." if language == "uz"
            else "❌ Принимается только формат .xlsx."
        )
        return FIRM_REPORT_WAIT

    msg = await update.message.reply_text(
        "⏳ Fayl tahlil qilinmoqda..." if language == "uz" else "⏳ Анализирую файл..."
    )

    try:
        # 1) Faylni yuklab olish
        file_obj = await ctx.bot.get_file(doc.file_id)
        xlsx_bytes = bytes(await file_obj.download_as_bytearray())

        # 2) Sotuv, priod va ostatok summalarini hisoblash
        totals      = await run_read(_parse_report_xlsx_totals, xlsx_bytes)
        sotuv       = totals["sotuv"]
        priod       = totals["priod"]
        ostatok     = totals["ostatok"]
        n_prod      = totals["products"]
        by_supplier = totals.get("by_supplier", {})

        # 2b) Хулоса лист — ta'minotchilar jadvalini xlsx ga qo'shamiz
        # Yangilangan faylni Telegram ga yuklab, yangi file_id olamiz
        new_file_id   = doc.file_id
        new_file_name = doc.file_name
        if by_supplier and n_prod > 0:
            try:
                _mod_bytes = await run_read(
                    _build_xulosа_sheet, xlsx_bytes, by_supplier, sotuv, ostatok
                )
                _upload_msg = await update.message.reply_document(
                    document=io.BytesIO(_mod_bytes),
                    filename=doc.file_name or "hisobot.xlsx",
                    caption=None,
                )
                new_file_id   = _upload_msg.document.file_id
                new_file_name = _upload_msg.document.file_name or doc.file_name
                await _upload_msg.delete()
            except Exception as _be:
                logger.warning(f"[FIRM_REPORT] Хулоса list qo'shishda xato: {_be}")

        if n_prod == 0:
            await msg.edit_text(
                "❌ Fayl ichida hech qanday ma'lumot topilmadi. Format to'g'riligini tekshiring."
                if language == "uz" else
                "❌ В файле не найдено данных. Проверьте формат."
            )
            return FIRM_REPORT_WAIT

        # 3) Firmani Google Sheets dan topish (barcha shartnomalar)
        all_rows = await run_read(_find_all_firm_rows_in_tolovlar, caption)
        def _fmt(n): return f"{int(round(n)):,}".replace(",", " ")
        if not all_rows:
            await msg.edit_text(
                f"⚠️ *{caption}* nomi/INN bo'yicha firma topilmadi.\n\n"
                f"📊 Hisoblangan natijalar:\n"
                f"  💰 Sotuv: *{_fmt(sotuv)} so'm*\n"
                f"  📦 Qoldiq: *{_fmt(ostatok)} so'm*\n\n"
                f"Firma nomini To'lovlar varag'ida tekshiring."
                if language == "uz" else
                f"⚠️ Фирма *{caption}* не найдена (по названию/ИНН).\n\n"
                f"📊 Рассчитанные данные:\n"
                f"  💰 Продажи: *{_fmt(sotuv)} сум*\n"
                f"  📦 Остаток: *{_fmt(ostatok)} сум*\n\n"
                f"Проверьте название фирмы в листе «To'lovlar».",
                parse_mode="Markdown",
            )
            from_new = ctx.user_data.pop("firm_upload_from_new_menu", False)
            if from_new:
                from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
                await update.message.reply_text(
                    "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
                    reply_markup=firm_reports_keyboard(language, True),
                )
                return FIRM_REPORTS_MENU
            await update.message.reply_text(
                "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
                reply_markup=payments_keyboard(language, True),
            )
            return PAYMENTS_MENU

        # Agar birdan ko'p shartnoma topilsa — tanlash so'rash
        if len(all_rows) > 1:
            await msg.delete()
            ctx.user_data["firm_upload_totals"] = {
                "sotuv": sotuv, "priod": priod, "ostatok": ostatok,
                "n_prod": n_prod, "by_supplier": by_supplier,
            }
            ctx.user_data["firm_upload_contracts"] = all_rows
            ctx.user_data["firm_upload_doc"] = {
                "file_id": new_file_id, "file_name": new_file_name
            }
            firma_nomi_display = all_rows[0]["firma_nomi"] or caption
            back_txt = "⬅️ Nazad" if language == "ru" else "⬅️ Orqaga"
            contract_btns = [
                [f"📄 {r['shartnoma'] or ('Shartnoma #' + str(i+1))}"]
                for i, r in enumerate(all_rows)
            ]
            contract_btns.append([back_txt])
            from telegram import ReplyKeyboardMarkup as _RKM
            await update.message.reply_text(
                f"🏢 *{firma_nomi_display}* — bir nechta shartnoma topildi.\n\n"
                f"📊 Hisoblangan: 💰 Sotuv *{_fmt(sotuv)} so'm* | 📦 Qoldiq *{_fmt(ostatok)} so'm*\n\n"
                f"Qaysi shartnomaga yozilsin?"
                if language == "uz" else
                f"🏢 *{firma_nomi_display}* — найдено несколько договоров.\n\n"
                f"📊 Рассчитано: 💰 Продажи *{_fmt(sotuv)} сум* | 📦 Остаток *{_fmt(ostatok)} сум*\n\n"
                f"По какому договору записать?",
                parse_mode="Markdown",
                reply_markup=_RKM(contract_btns, resize_keyboard=True),
            )
            return FIRM_CONTRACT_SELECT

        # Faqat bitta shartnoma
        entry = all_rows[0]
        row_i      = entry["row_i"]
        firma_nomi = entry["firma_nomi"] or caption
        inn_val    = entry["inn"]

        # Avvalgi ma'lumot bor-yo'qligini tekshirish
        existing_sotuv = entry["sotuv"]
        already_filled = bool(existing_sotuv and existing_sotuv not in ("0", "-"))

        # 4a) To'lovlar varag'ini yangilash
        err = await run_write(_update_firm_totals_by_row_index, row_i, sotuv, priod, ostatok)

        # 4a-2) Firmalar varag'iga FileID va FileName saqlash
        #        (firma vakili keyinchalik "Hisobot olish" bosganda shu fayl yuboriladi)
        cur_month = ctx.user_data.get("upload_month") or _prev_month_key()
        try:
            await run_write(save_firma_file, firma_nomi, new_file_id, new_file_name, cur_month)
        except Exception as _fe:
            logger.warning(f"[FIRM_REPORT] FileID saqlashda xato: {_fe}")

        # 4b) Oylik varaqqa yozish (oldingi oy — hisobot har doim o'tgan oy uchun)
        month_err  = await run_write(_save_to_monthly_sheet, firma_nomi, inn_val, cur_month, sotuv, priod, ostatok,
                                     new_file_id, new_file_name)
        if month_err != "ok":
            logger.warning(f"[FIRM_REPORT] Oylik varaqqa yozish xato: {month_err}")

        # 4c) 3 tadan ortiq eski oylik varaqlarni o'chirish
        await run_write(_cleanup_old_monthly_sheets, 3)

        if err == "ok":
            month_disp = _month_display(cur_month, language)
            _sup_lines = _format_supplier_lines(by_supplier, _fmt, language)
            if already_filled:
                # Avval to'ldirilgan bo'lsa — ogohlantirish bilan qayta yozildi
                warn1 = "Bu firma hisobi avval allaqachon to'ldirilgan edi." if language == "uz" else "Данные этой фирмы уже были заполнены ранее."
                warn2 = "Eski qiymat ustiga yangi ma'lumot yozildi." if language == "uz" else "Старые данные перезаписаны новыми."
                oy_lbl = "Oy" if language == "uz" else "Месяц"
                lines = [
                    f"♻️ *{firma_nomi}* — qayta yozildi!",
                    f"📅 {oy_lbl}: {month_disp}",
                    f"⚠️ {warn1}",
                    warn2,
                    "",
                    f"📦 Dorilar soni: {n_prod} ta" if language == "uz" else f"📦 Позиций: {n_prod}",
                ]
            else:
                lines = [
                    f"✅ *{firma_nomi}* — yangilandi!",
                    f"📅 {'Oy' if language == 'uz' else 'Месяц'}: {month_disp}",
                    "",
                    f"📦 Dorilar soni: {n_prod} ta" if language == "uz" else f"📦 Позиций: {n_prod}",
                ]
            if _sup_lines:
                lines.append("")
                lines.append(
                    "🏭 Ta'minotchilar bo'yicha:" if language == "uz"
                    else "🏭 По поставщикам:"
                )
                lines.append(_sup_lines)
                lines.append("")
                lines.append(
                    f"💰 *Jami sotuv: {_fmt(sotuv)} so'm*"
                    if language == "uz" else
                    f"💰 *Итого продажи: {_fmt(sotuv)} сум*"
                )
                lines.append(
                    f"📦 *Jami qoldiq: {_fmt(ostatok)} so'm*"
                    if language == "uz" else
                    f"📦 *Итого остаток: {_fmt(ostatok)} сум*"
                )
            else:
                lines.append(
                    f"💰 Sotuv: *{_fmt(sotuv)} so'm*"
                    if language == "uz" else
                    f"💰 Продажи: *{_fmt(sotuv)} сум*"
                )
                lines.append(
                    f"📦 Qoldiq: *{_fmt(ostatok)} so'm*"
                    if language == "uz" else
                    f"📦 Остаток: *{_fmt(ostatok)} сум*"
                )
            if month_err != "ok":
                lines.append("")
                lines.append(
                    f"⚠️ Oylik varaqqa yozishda xato: {month_err}"
                    if language == "uz" else
                    f"⚠️ Ошибка записи в месячный лист: {month_err}"
                )
            await msg.edit_text("\n".join(lines), parse_mode="Markdown")

            # ── Оплата: поставчик танлаш клавиатурасини кўрсатиш ────────────
            # Auto-yuborish firma vakiliga — поставчик танлангандан КЕЙИН
            # (фильтрланган файл билан) amalga oshiriladi. Shu sababli bu
            # yerda faqat telegram_id olamiz va oplata'ga saqlaymiz.
            if err == "ok" and by_supplier:
                _firm_tid = ""
                try:
                    _fc = await run_read(get_firma_file_by_name, firma_nomi)
                    _firm_tid = str((_fc or {}).get("telegram_id", "")).strip()
                    if not _firm_tid.lstrip("-").isdigit():
                        _firm_tid = ""
                except Exception:
                    pass
                _next = await _show_oplata_supplier_keyboard(
                    update, ctx, by_supplier,
                    firma_nomi, inn_val, entry.get("shartnoma", ""),
                    new_file_id, new_file_name,
                    sotuv, ostatok,
                    firm_telegram_id=_firm_tid,
                    month_disp=month_disp,
                    language=language,
                )
                if _next == OPLATA_KARZ:
                    ctx.user_data.pop("firm_upload_from_new_menu", None)
                    return OPLATA_KARZ
            # ────────────────────────────────────────────────────────────────

        else:
            await msg.edit_text(
                f"⚠️ Firma topildi lekin yozishda xato: {err}"
                if language == "uz" else
                f"⚠️ Фирма найдена, но ошибка при записи: {err}",
            )

        from_new = ctx.user_data.pop("firm_upload_from_new_menu", False)
        if from_new:
            from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
            await update.message.reply_text(
                "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
                reply_markup=firm_reports_keyboard(language, True),
            )
            return FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=payments_keyboard(language, True),
        )

    except Exception as e:
        logger.error(f"[FIRM_REPORT] firm_report_receive_file xato: {e}")
        await msg.edit_text(
            f"❌ Xato yuz berdi: {e}" if language == "uz" else f"❌ Ошибка: {e}",
        )
        from_new = ctx.user_data.pop("firm_upload_from_new_menu", False)
        if from_new:
            from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
            await update.message.reply_text(
                "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
                reply_markup=firm_reports_keyboard(language, True),
            )
            return FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=payments_keyboard(language, True),
        )

    return PAYMENTS_MENU


async def firm_contract_select_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_CONTRACT_SELECT holatida — admin qaysi shartnomaga yozilishini tanlaydi.
    user_data da firm_upload_contracts va firm_upload_totals saqlanган bo'lishi kerak.
    """
    from telegram import ReplyKeyboardMarkup as _RKM
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = (update.message.text or "").strip()
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Nazad"

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("firm_upload_contracts", None)
        ctx.user_data.pop("firm_upload_totals", None)
        from_new = ctx.user_data.pop("firm_upload_from_new_menu", False)
        if from_new:
            from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
            await update.message.reply_text(
                "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
                reply_markup=firm_reports_keyboard(language, is_admin),
            )
            return FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=payments_keyboard(language, is_admin),
        )
        return PAYMENTS_MENU

    contracts   = ctx.user_data.get("firm_upload_contracts", [])
    totals      = ctx.user_data.get("firm_upload_totals", {})
    sotuv       = totals.get("sotuv", 0.0)
    priod       = totals.get("priod", 0.0)
    ostatok     = totals.get("ostatok", 0.0)
    n_prod      = totals.get("n_prod", 0)
    by_supplier = totals.get("by_supplier", {})

    def _fmt(n): return f"{int(round(n)):,}".replace(",", " ")

    # Tanlangan shartnomani topish
    selected = None
    for entry in contracts:
        shart = entry.get("shartnoma", "")
        btn_label = f"📄 {shart}" if shart else None
        if btn_label and txt == btn_label:
            selected = entry
            break
    # Agar 📄 prefiksi bilan mos kelmasa — to'g'ridan shartnoma raqami orqali qidirish
    if selected is None:
        clean_txt = txt.lstrip("📄 ").strip()
        for entry in contracts:
            if entry.get("shartnoma", "").strip() == clean_txt:
                selected = entry
                break

    if selected is None:
        await update.message.reply_text(
            "❌ Shartnoma topilmadi. Ro'yxatdan tanlang." if language == "uz"
            else "❌ Договор не найден. Выберите из списка."
        )
        return FIRM_CONTRACT_SELECT

    row_i      = selected["row_i"]
    firma_nomi = selected["firma_nomi"]
    inn_val    = selected["inn"]
    shartnoma  = selected["shartnoma"]
    existing_sotuv = selected.get("sotuv", "")
    already_filled = bool(existing_sotuv and existing_sotuv not in ("0", "-"))

    msg = await update.message.reply_text(
        "⏳ Yozilmoqda..." if language == "uz" else "⏳ Записываю..."
    )

    try:
        err = await run_write(_update_firm_totals_by_row_index, row_i, sotuv, priod, ostatok)

        # Firmalar varag'iga FileID saqlash (firma vakili hisobot olishi uchun)
        cur_month = ctx.user_data.get("upload_month") or _prev_month_key()
        try:
            doc_ctx = ctx.user_data.get("firm_upload_doc")
            if doc_ctx:
                await run_write(save_firma_file, firma_nomi, doc_ctx["file_id"],
                                doc_ctx["file_name"], cur_month)
        except Exception as _fe:
            logger.warning(f"[FIRM_CONTRACT] FileID saqlashda xato: {_fe}")
        _doc_ctx  = ctx.user_data.get("firm_upload_doc", {})
        month_err = await run_write(_save_to_monthly_sheet, firma_nomi, inn_val, cur_month, sotuv, priod, ostatok,
                                    _doc_ctx.get("file_id", ""), _doc_ctx.get("file_name", ""))
        await run_write(_cleanup_old_monthly_sheets, 3)

        month_disp = _month_display(cur_month, language)
        shartnoma_lbl = f"📄 {'Shartnoma' if language == 'uz' else 'Договор'}: {shartnoma}" if shartnoma else ""

        if err == "ok":
            _sup_lines = _format_supplier_lines(by_supplier, _fmt, language)
            if already_filled:
                warn1 = "Bu firma/shartnoma avval to'ldirilgan edi." if language == "uz" else "Данные этой фирмы/договора уже были заполнены ранее."
                warn2 = "Eski qiymat ustiga yangi ma'lumot yozildi." if language == "uz" else "Старые данные перезаписаны новыми."
                lines = [
                    f"♻️ *{firma_nomi}* — qayta yozildi!",
                    shartnoma_lbl,
                    f"📅 {'Oy' if language == 'uz' else 'Месяц'}: {month_disp}",
                    f"⚠️ {warn1}",
                    warn2,
                    "",
                    f"📦 Dorilar soni: {n_prod} ta" if language == "uz" else f"📦 Позиций: {n_prod}",
                ]
            else:
                lines = [
                    f"✅ *{firma_nomi}* — yangilandi!",
                    shartnoma_lbl,
                    f"📅 {'Oy' if language == 'uz' else 'Месяц'}: {month_disp}",
                    "",
                    f"📦 Dorilar soni: {n_prod} ta" if language == "uz" else f"📦 Позиций: {n_prod}",
                ]
            if _sup_lines:
                lines.append("")
                lines.append(
                    "🏭 Ta'minotchilar bo'yicha:" if language == "uz"
                    else "🏭 По поставщикам:"
                )
                lines.append(_sup_lines)
                lines.append("")
                lines.append(
                    f"💰 *Jami sotuv: {_fmt(sotuv)} so'm*"
                    if language == "uz" else
                    f"💰 *Итого продажи: {_fmt(sotuv)} сум*"
                )
                lines.append(
                    f"📦 *Jami qoldiq: {_fmt(ostatok)} so'm*"
                    if language == "uz" else
                    f"📦 *Итого остаток: {_fmt(ostatok)} сум*"
                )
            else:
                lines.append(
                    f"💰 Sotuv: *{_fmt(sotuv)} so'm*"
                    if language == "uz" else
                    f"💰 Продажи: *{_fmt(sotuv)} сум*"
                )
                lines.append(
                    f"📦 Qoldiq: *{_fmt(ostatok)} so'm*"
                    if language == "uz" else
                    f"📦 Остаток: *{_fmt(ostatok)} сум*"
                )
            if month_err != "ok":
                lines.append(f"⚠️ Oylik varaqqa yozishda xato: {month_err}" if language == "uz" else f"⚠️ Ошибка записи в месячный лист: {month_err}")
            await msg.edit_text("\n".join(l for l in lines if l is not None), parse_mode="Markdown")
        else:
            await msg.edit_text(f"⚠️ Topildi lekin yozishda xato: {err}" if language == "uz" else f"⚠️ Найден, но ошибка при записи: {err}")

    except Exception as e:
        logger.error(f"[FIRM_CONTRACT] firm_contract_select_handler xato: {e}")
        await msg.edit_text(f"❌ Xato: {e}" if language == "uz" else f"❌ Ошибка: {e}")

    # Tozalash
    ctx.user_data.pop("firm_upload_contracts", None)
    ctx.user_data.pop("firm_upload_totals", None)
    ctx.user_data.pop("firm_upload_from_new_menu", None)

    # ── Оплата: поставчик танлаш (мувафаққиятли сақлангандан кейин) ─────────
    _doc_saved = ctx.user_data.get("firm_upload_doc", {})
    if err == "ok" and by_supplier:
        _firm_tid2 = ""
        try:
            _fc2 = await run_read(get_firma_file_by_name, firma_nomi)
            _firm_tid2 = str((_fc2 or {}).get("telegram_id", "")).strip()
            if not _firm_tid2.lstrip("-").isdigit():
                _firm_tid2 = ""
        except Exception:
            pass
        _next = await _show_oplata_supplier_keyboard(
            update, ctx, by_supplier,
            firma_nomi, inn_val, shartnoma,
            _doc_saved.get("file_id", ""), _doc_saved.get("file_name", ""),
            sotuv, ostatok,
            firm_telegram_id=_firm_tid2,
            month_disp=_month_display(_prev_month_key(), language),
            language=language,
        )
        if _next == OPLATA_KARZ:
            return OPLATA_KARZ
    # ────────────────────────────────────────────────────────────────────────

    from_new = False  # already popped above
    if from_new:
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU
    await update.message.reply_text(
        "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
        reply_markup=payments_keyboard(language, is_admin),
    )
    return PAYMENTS_MENU


async def appeal_menu_enter(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """'📩 Murojaat' bosilganda — faqat admin uchun, parol bilan."""
    from telegram import ReplyKeyboardMarkup
    language = ctx.user_data.get("lang", "uz")
    from bot import main_keyboard, get_lang, MENU

    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text(
            "❌ Bu bo'lim faqat administrator uchun." if language == "uz"
            else "❌ Этот раздел только для администратора.",
            reply_markup=main_keyboard(get_lang(ctx)),
        )
        return MENU

    if ctx.user_data.get("appeal_auth") == APPEAL_PAROL:   # eski parol bilan kirgan bo'lsa — qayta so'raladi
        await update.message.reply_text(
            "📩 *Murojaat*\n\nKimga xabar yubormoqchisiz?" if language == "uz"
            else "📩 *Обращение*\n\nКому хотите отправить сообщение?",
            parse_mode="Markdown",
            reply_markup=appeal_keyboard(language),
        )
        return APPEAL_MENU

    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    await update.message.reply_text(
        "🔐 Parolni kiriting:" if language == "uz" else "🔐 Введите пароль:",
        reply_markup=ReplyKeyboardMarkup([[back_txt]], resize_keyboard=True),
    )
    return APPEAL_PASSWORD_STATE


async def appeal_password_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Murojaat bo'limi uchun parolni tekshiradi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    txt = update.message.text.strip() if update.message.text else ""

    if txt == back_txt:
        from bot import main_keyboard, get_lang, MENU
        await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
        return MENU

    if txt == APPEAL_PAROL:
        ctx.user_data["appeal_auth"] = APPEAL_PAROL
        await update.message.reply_text(
            "📩 *Murojaat*\n\nKimga xabar yubormoqchisiz?" if language == "uz"
            else "📩 *Обращение*\n\nКому хотите отправить сообщение?",
            parse_mode="Markdown",
            reply_markup=appeal_keyboard(language),
        )
        return APPEAL_MENU

    await update.message.reply_text(
        "❌ Parol noto'g'ri. Qayta urinib ko'ring:" if language == "uz"
        else "❌ Неверный пароль. Попробуйте снова:",
    )
    return APPEAL_PASSWORD_STATE


async def appeal_menu_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = ctx.user_data.get("lang", "uz")
    txt = update.message.text.strip() if update.message and update.message.text else ""

    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    firm_txt = "🏢 Фирмам" if language == "ru" else "🏢 Firmalarga"
    dorixona_txt = "💊 Аптекам (заведующим)" if language == "ru" else "💊 Dorixonalarga (mudirlarga)"
    pending_txt = "📋 Неотвеченные обращения" if language == "ru" else "📋 Javob berilmagan murojaatlar"

    if txt == back_txt:
        from bot import main_keyboard, get_lang, MENU
        await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
        return MENU

    if txt == pending_txt:
        pending_list = await run_read(get_pending_murojaatlar)
        if not pending_list:
            await update.message.reply_text(
                "✅ Hozircha javob berilmagan murojaatlar yo'q." if language == "uz"
                else "✅ Нет необращённых обращений.",
                reply_markup=appeal_keyboard(language),
            )
            return APPEAL_MENU

        # TelegramID o'rniga Filial + Ismi ko'rsatish uchun — barcha kerakli
        # ID lar bo'yicha BITTA so'rov bilan (Farmatsevtlar jadvalidan) topamiz.
        tids = [str(r.get("TelegramID", "")).strip() for r in pending_list[:30]]
        info_map = await run_read(get_farmatsevt_info_by_ids, tids)

        lines = ["📋 *Javob berilmagan murojaatlar:*\n"] if language == "uz" else ["📋 *Необращённые обращения:*\n"]
        for r in pending_list[:30]:
            sana = r.get("Sana", "")
            tid = str(r.get("TelegramID", "")).strip()
            xabar = str(r.get("Xabar", ""))[:60]
            info = info_map.get(tid)
            if info and (info.get("filial") or info.get("ismi")):
                who = f"🏪 {info.get('filial','')} — 👤 {info.get('ismi','')}".strip(" —")
            else:
                who = f"🆔 {tid}"
            lines.append(f"🕐 {sana} | {who}\n📝 {xabar}\n")
        if len(pending_list) > 30:
            lines.append(f"... va yana {len(pending_list) - 30} ta")

        await update.message.reply_text(
            "\n".join(lines), parse_mode="Markdown", reply_markup=appeal_keyboard(language)
        )
        return APPEAL_MENU

    if txt == firm_txt:
        ctx.user_data["appeal_kind"] = "firm"
        await update.message.reply_text(
            "🏢 Firmalarga qanday yubormoqchisiz?" if language == "uz"
            else "🏢 Как хотите отправить фирмам?",
            reply_markup=appeal_target_keyboard(language),
        )
        return APPEAL_FIRM_TARGET

    if txt == dorixona_txt:
        # Oddiy murojaat / Skladga vozvrat / Peremeshenie tanlash (vozvrat_handlers.py)
        from vozvrat_handlers import show_dorixona_type_menu
        return await show_dorixona_type_menu(update, ctx)

    await update.message.reply_text("Iltimos, tugmalardan birini tanlang.", reply_markup=appeal_keyboard(language))
    return APPEAL_MENU


async def appeal_firm_target_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Firmalar uchun: Hammaga yoki tanlab yuborishni so'raydi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    hammaga_txt = "👥 Всем" if language == "ru" else "👥 Hammaga"
    tanlab_txt = "☑️ Выбранным" if language == "ru" else "☑️ Bir nechtaga (tanlab)"
    txt = update.message.text.strip() if update.message.text else ""

    if txt == back_txt:
        await update.message.reply_text(
            "📩 *Murojaat*\n\nKimga xabar yubormoqchisiz?" if language == "uz"
            else "📩 *Обращение*\n\nКому хотите отправить сообщение?",
            parse_mode="Markdown",
            reply_markup=appeal_keyboard(language),
        )
        return APPEAL_MENU

    if txt == hammaga_txt:
        ctx.user_data["appeal_names"] = None  # None = hammaga
        await update.message.reply_text(
            "✍️ Firmalarga yuboriladigan xabar matnini kiriting:"
            if language == "uz" else
            "✍️ Введите текст сообщения для фирм:",
            reply_markup=ReplyKeyboardMarkup_back(back_txt),
        )
        return APPEAL_FIRM_MSG

    if txt == tanlab_txt:
        await update.message.reply_text(
            "🏢 Firma nomlarini kiriting (har birini yangi qatordan yoki vergul bilan ajratib):"
            if language == "uz" else
            "🏢 Введите названия фирм (каждое с новой строки или через запятую):",
            reply_markup=ReplyKeyboardMarkup_back(back_txt),
        )
        return APPEAL_FIRM_NAMES

    await update.message.reply_text("Iltimos, tugmalardan birini tanlang.", reply_markup=appeal_target_keyboard(language))
    return APPEAL_FIRM_TARGET


async def appeal_dorixona_target_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Dorixonalar uchun: Hammaga yoki tanlab yuborishni so'raydi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    hammaga_txt = "👥 Всем" if language == "ru" else "👥 Hammaga"
    tanlab_txt = "☑️ Выбранным" if language == "ru" else "☑️ Bir nechtaga (tanlab)"
    txt = update.message.text.strip() if update.message.text else ""

    if txt == back_txt:
        await update.message.reply_text(
            "📩 *Murojaat*\n\nKimga xabar yubormoqchisiz?" if language == "uz"
            else "📩 *Обращение*\n\nКому хотите отправить сообщение?",
            parse_mode="Markdown",
            reply_markup=appeal_keyboard(language),
        )
        return APPEAL_MENU

    if txt == hammaga_txt:
        ctx.user_data["appeal_names"] = None
        await update.message.reply_text(
            "✍️ Dorixona mudirlariga yuboriladigan xabar matnini kiriting:"
            if language == "uz" else
            "✍️ Введите текст сообщения для заведующих:",
            reply_markup=ReplyKeyboardMarkup_back(back_txt),
        )
        return APPEAL_DORIXONA_MSG

    if txt == tanlab_txt:
        await update.message.reply_text(
            "💊 Dorixona (filial) nomlarini kiriting (har birini yangi qatordan yoki vergul bilan ajratib):"
            if language == "uz" else
            "💊 Введите названия аптек (каждое с новой строки или через запятую):",
            reply_markup=ReplyKeyboardMarkup_back(back_txt),
        )
        return APPEAL_DORIXONA_NAMES

    await update.message.reply_text("Iltimos, tugmalardan birini tanlang.", reply_markup=appeal_target_keyboard(language))
    return APPEAL_DORIXONA_TARGET


def ReplyKeyboardMarkup_back(back_txt: str):
    from telegram import ReplyKeyboardMarkup
    return ReplyKeyboardMarkup([[back_txt]], resize_keyboard=True)


async def appeal_firm_names_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Tanlangan firma nomlarini qabul qiladi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    txt = update.message.text.strip() if update.message.text else ""

    if txt == back_txt:
        await update.message.reply_text(
            "🏢 Firmalarga qanday yubormoqchisiz?" if language == "uz"
            else "🏢 Как хотите отправить фирмам?",
            reply_markup=appeal_target_keyboard(language),
        )
        return APPEAL_FIRM_TARGET

    names = [n.strip() for n in re.split(r"[,\n]", txt) if n.strip()]
    if not names:
        await update.message.reply_text("❌ Kamida bitta nom kiriting:")
        return APPEAL_FIRM_NAMES

    ctx.user_data["appeal_names"] = names
    await update.message.reply_text(
        f"✅ Tanlandi: {', '.join(names)}\n\n✍️ Endi xabar matnini kiriting:"
        if language == "uz" else
        f"✅ Выбрано: {', '.join(names)}\n\n✍️ Введите текст сообщения:",
        reply_markup=ReplyKeyboardMarkup_back(back_txt),
    )
    return APPEAL_FIRM_MSG


async def appeal_dorixona_names_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Tanlangan dorixona (filial) nomlarini qabul qiladi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    txt = update.message.text.strip() if update.message.text else ""

    if txt == back_txt:
        await update.message.reply_text(
            "💊 Dorixonalarga qanday yubormoqchisiz?" if language == "uz"
            else "💊 Как хотите отправить аптекам?",
            reply_markup=appeal_target_keyboard(language),
        )
        return APPEAL_DORIXONA_TARGET

    names = [n.strip() for n in re.split(r"[,\n]", txt) if n.strip()]
    if not names:
        await update.message.reply_text("❌ Kamida bitta nom kiriting:")
        return APPEAL_DORIXONA_NAMES

    ctx.user_data["appeal_names"] = names
    ctx.user_data.pop("koord_yuborish", None)  # Oldingi qiymatni tozalash

    from telegram import InlineKeyboardMarkup, InlineKeyboardButton
    koord_kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Ha", callback_data="koord_confirm:ha"),
        InlineKeyboardButton("❌ Yo'q", callback_data="koord_confirm:yoq"),
    ]])
    names_txt = ", ".join(names)
    await update.message.reply_text(
        f"✅ Tanlandi: {names_txt}\n\n👤 Koordinatorga ham ushbu murojaat yuborilsinmi?",
        reply_markup=koord_kb,
    )
    return APPEAL_KOORD_CONFIRM


async def appeal_koord_confirm_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Ha yoki Yo'q bosilgach — koordinator tanlovini saqlaydi va xabar so'raydi."""
    query = update.callback_query
    await query.answer()

    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"

    action = query.data.split(":")[1]  # "ha" yoki "yoq"
    ctx.user_data["koord_yuborish"] = (action == "ha")

    label = "✅ Ha, koordinatorlarga ham yuboriladi." if action == "ha" else "❌ Faqat dorixonalarga yuboriladi."
    await query.edit_message_text(
        f"{query.message.text}\n\n{label}\n\n✍️ Endi xabar matnini kiriting:",
    )
    return APPEAL_DORIXONA_MSG


MUROJAATLAR_WS_NAME = "Murojaatlar"


def _get_murojaatlar_ws():
    """PHARMACY_SHEET_ID ichidagi "Murojaatlar" jurnalini qaytaradi (bo'lmasa yaratadi)."""
    client = _get_client()
    sh = client.open_by_key(PHARMACY_SHEET_ID)
    try:
        return sh.worksheet(MUROJAATLAR_WS_NAME)
    except Exception:
        ws = sh.add_worksheet(title=MUROJAATLAR_WS_NAME, rows=500, cols=7)
        ws.update("A1:G1", [["Sana", "TelegramID", "Xabar", "Holati", "Javob", "JavobSana", "JavobBerdi"]])
        return ws


def log_murojaat(telegram_id, xabar: str) -> int:
    """
    Yangi yuborilgan murojaatni jurnalga "Kutilmoqda" holatida yozadi.
    Qaytaradi: yozilgan qator raqami (kelajakda shu qatorni yangilash
    uchun), yoki xato bo'lsa -1.
    """
    try:
        from datetime import datetime
        from attendance import UZ_TZ
        ws = _get_murojaatlar_ws()
        now_str = datetime.now(UZ_TZ).strftime("%d.%m.%Y %H:%M")
        ws.append_row(
            [now_str, str(telegram_id), xabar[:300], "Kutilmoqda", "", "", ""],
            value_input_option="USER_ENTERED"
        )
        return len(ws.get_all_values())
    except Exception as e:
        logger.error(f"[MUROJAAT] log_murojaat xato: {e}")
        return -1


def mark_murojaat_answered(row_index: int, javob: str, javob_berdi: str, holati_label: str) -> bool:
    """Berilgan jurnal qatorini javob bilan yangilaydi (Kutilmoqda -> javob berilgan)."""
    try:
        from datetime import datetime
        from attendance import UZ_TZ
        if not row_index or row_index < 2:
            return False
        ws = _get_murojaatlar_ws()
        now_str = datetime.now(UZ_TZ).strftime("%d.%m.%Y %H:%M")
        ws.update_cell(row_index, 4, holati_label)
        ws.update_cell(row_index, 5, javob)
        ws.update_cell(row_index, 6, now_str)
        ws.update_cell(row_index, 7, javob_berdi)
        return True
    except Exception as e:
        logger.error(f"[MUROJAAT] mark_murojaat_answered xato: {e}")
        return False


def get_pending_murojaatlar() -> list:
    """Hali javob berilmagan ("Kutilmoqda" holatidagi) murojaatlar ro'yxatini qaytaradi."""
    try:
        ws = _get_murojaatlar_ws()
        records = ws.get_all_records()
        return [r for r in records if str(r.get("Holati", "")).strip() == "Kutilmoqda"]
    except Exception as e:
        logger.error(f"[MUROJAAT] get_pending_murojaatlar xato: {e}")
        return []


def get_farmatsevt_info_by_ids(telegram_ids: list) -> dict:
    """
    Berilgan TelegramID lar ro'yxati uchun Farmatsevtlar jadvalidan
    Ismi va Filial ma'lumotini BITTA so'rov bilan (hammasi uchun birga)
    topib qaytaradi: {"123456789": {"ismi": "...", "filial": "..."}}.

    Har bir murojaat uchun alohida-alohida Sheets so'rovi yubormaslik
    uchun ishlatiladi (masalan 30 ta murojaat bo'lsa ham — bitta so'rov).
    Topilmagan TelegramID lar natijada umuman bo'lmaydi.
    """
    try:
        wanted = {str(t).strip() for t in telegram_ids if str(t).strip()}
        if not wanted:
            return {}
        client = _get_client()
        ws = client.open_by_key(PHARMACY_SHEET_ID).worksheet("Farmatsevtlar")
        records = ws.get_all_records()
        result = {}
        for row in records:
            tid = str(row.get("TelegramID", "")).strip()
            if tid and tid in wanted:
                result[tid] = {
                    "ismi": str(row.get("Ismi", "")).strip(),
                    "filial": str(row.get("Filial", "")).strip(),
                }
        return result
    except Exception as e:
        logger.error(f"[MUROJAAT] get_farmatsevt_info_by_ids xato: {e}")
        return {}


async def _broadcast_send(update, ctx, ids: list, text: str) -> tuple:
    """
    Berilgan TelegramID ro'yxatiga xabar yuboradi. Xabar kimdan
    kelayotgani aniq ko'rinishi uchun, yuboruvchining Telegram profil
    ismi (ism + familiya, bo'lmasa username) xabar boshiga qo'shiladi.

    Har bir xabarga "✅ Bajarildi" / "❌ Bekor qilish" inline tugmalari
    biriktiriladi — qabul qiluvchi bosganda izoh yozishi so'raladi, va
    bu izoh yuboruvchi admin(ga qaytariladi (ikki tomonlama aloqa).

    Qaytaradi: (sent, failed)
    """
    from telegram import InlineKeyboardMarkup, InlineKeyboardButton

    user = update.effective_user
    sender_name = " ".join(filter(None, [user.first_name, user.last_name])).strip()
    if not sender_name:
        sender_name = f"@{user.username}" if user.username else "Administrator"
    admin_chat_id = update.effective_chat.id

    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Bajarildi", callback_data=f"appealresp:done:{admin_chat_id}"),
        InlineKeyboardButton("❌ Bekor qilish", callback_data=f"appealresp:cancel:{admin_chat_id}"),
    ]])

    sent, failed = 0, 0
    log_rows = ctx.bot_data.setdefault("appeal_log_rows", {})
    for tid in ids:
        try:
            await ctx.bot.send_message(
                chat_id=int(tid),
                text=f"📩 Murojaat\n👤 Kimdan: {sender_name}\n\n{text}",
                reply_markup=kb,
            )
            sent += 1
            row_idx = await run_write(log_murojaat, tid, text)
            if row_idx and row_idx > 0:
                log_rows[int(tid)] = row_idx
        except Exception as e:
            failed += 1
            logger.warning(f"[APPEAL] Yuborilmadi ({tid}): {e}")
    return sent, failed


# ─── Murojaatga ikki tomonlama javob (Bajarildi/Bekor qilish + izoh) ──────────
#
# MUHIM: bu ikki handler ConversationHandler'ning ICHIGA emas, balki
# bot.py'da ALOHIDA, YUQORI ustuvorlikdagi guruhga qo'shiladi. Sabab —
# avvalgi tajribamiz shuni ko'rsatdiki, asosiy suhbat oqimiga aralashtirib
# qo'yilgan handlerlar butun botning ishlashini buzishi mumkin. Bu yerda
# holat ctx.user_data (suhbat holati) orqali EMAS, balki ctx.bot_data
# (butun bot uchun umumiy, vaqtinchalik xotira) orqali kuzatiladi — bu
# hech qanday foydalanuvchi suhbat holatiga ta'sir qilmaydi.

def _get_sender_org_label(user_id: int) -> str:
    """
    TelegramID bo'yicha firma yoki apteka nomini topadi.
    Firma → '🏢 Firma: Ремеди Интер Фарм'
    Apteka → '🏥 Apteka: 5 - АНТЕЙ'
    Topilmasa — bo'sh qaytaradi.
    """
    uid_str = str(user_id)
    # 1) Firma
    try:
        firma_map = get_firma_map()
        for nomi, tid in firma_map.items():
            if tid == uid_str:
                return f"🏢 Firma: {nomi.title()}"
    except Exception:
        pass
    # 2) Farmatsevtlar varag'idan (mudir)
    try:
        mudir_map = get_mudir_map()
        for filial, tid in mudir_map.items():
            if tid == uid_str:
                return f"🏥 Apteka: {filial}"
    except Exception:
        pass
    # 3) Sheet1 — "Zav.apteka Telegram ID" ustunidan (asosiy manba)
    try:
        client = _get_client()
        ws = client.open_by_key(PHARMACY_SHEET_ID).worksheet("Sheet1")
        for row in ws.get_all_records():
            tid = str(row.get("Zav.apteka Telegram ID", "")).strip()
            if tid and tid not in ("0", "0.0") and tid == uid_str:
                filial_no = str(row.get("Filial №", "")).strip().replace(".0", "")
                nomi = str(row.get("Nomi (UZ)", "")).strip() or str(row.get("Nomi (RU)", "")).strip()
                label = f"{filial_no} - {nomi}" if filial_no else nomi
                return f"🏥 Apteka: {label}"
    except Exception:
        pass
    return ""


async def appeal_response_button(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Qabul qiluvchi 'Bajarildi'/'Bekor qilish' tugmasini bosganda — izoh so'raydi."""
    query = update.callback_query
    await query.answer()

    try:
        _, action, admin_chat_id = query.data.split(":")
    except Exception:
        return

    label = "✅ Bajarildi" if action == "done" else "❌ Bekor qilish"
    user = update.effective_user
    responder_name = " ".join(filter(None, [user.first_name, user.last_name])).strip()
    if not responder_name:
        responder_name = f"@{user.username}" if user.username else "Noma'lum"
    if user.username:
        responder_name = f"{responder_name} (@{user.username})"

    # Firma yoki apteka nomini aniqlash
    # 1) Avval yuborilgan murojaatlar xotirasidan qidir (ishonchli)
    tid_names = ctx.bot_data.get("appeal_tid_names", {})
    cached_name = tid_names.get(user.id)
    if cached_name:
        org_label = f"🏥 Apteka: {cached_name}"
    else:
        org_label = await run_read(_get_sender_org_label, user.id)

    pending = ctx.bot_data.setdefault("appeal_pending", {})
    row_idx = ctx.bot_data.get("appeal_log_rows", {}).get(user.id)
    pending[user.id] = {
        "admin_chat_id": int(admin_chat_id),
        "action": action,
        "label": label,
        "responder_name": responder_name,
        "org_label": org_label,
        "row_index": row_idx,
    }

    try:
        await query.edit_message_reply_markup(reply_markup=None)
    except Exception:
        pass

    await ctx.bot.send_message(
        chat_id=user.id,
        text=f"{label}\n\n✍️ Izohingizni yozing (yoki \"-\" deb o'tkazib yuboring):",
    )


async def appeal_comment_catcher(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    Foydalanuvchi 'Bajarildi'/'Bekor qilish' bosgandan keyingi birinchi
    xabarini ushlab, izoh sifatida admin(lar)ga yuboradi. Agar bu
    foydalanuvchi uchun kutilayotgan murojaat javobi bo'lmasa — hech
    narsa qilmaydi, va xabar ODATDAGIDEK botning asosiy oqimiga o'tadi.
    """
    if not update.message or not update.message.text:
        return

    pending = ctx.bot_data.get("appeal_pending", {})
    user_id = update.effective_user.id
    info = pending.get(user_id)
    if not info:
        return  # kutilayotgan murojaat javobi yo'q — oddiy xabar, aralashmaymiz

    del pending[user_id]

    comment = update.message.text.strip()
    if comment == "-":
        comment = "(izohsiz)"

    await update.message.reply_text("✅ Javobingiz yuborildi. Rahmat!")

    try:
        org_line = f"{info['org_label']}\n" if info.get("org_label") else ""
        notify_text = (
            f"📩 Murojaatga javob\n\n"
            f"{org_line}"
            f"👤 Kimdan: {info['responder_name']}\n"
            f"{info['label']}\n"
            f"💬 Izoh: {comment}"
        )
        # Faqat VAKSINA MED AXBOROT Chat ga yuborish (bot chati emas)
        if APPEAL_NOTIFY_CHAT_ID:
            try:
                await ctx.bot.send_message(
                    chat_id=APPEAL_NOTIFY_CHAT_ID,
                    text=notify_text,
                )
            except Exception as e2:
                logger.warning(f"[APPEAL] Notify chat ga yuborishda xato: {e2}")
    except Exception as e:
        logger.warning(f"[APPEAL] Notify chat ga yuborishda xato: {e}")

    if info.get("row_index"):
        await run_write(mark_murojaat_answered, info["row_index"], comment, info["responder_name"], info["label"])

    # MUHIM: shu yerda to'xtatamiz — aks holda xabar yana asosiy
    # ConversationHandler tomonidan ham qayta ishlanib, ikki marta
    # javob berish xatosiga olib kelishi mumkin edi (avvalgi tajriba).
    from telegram.ext import ApplicationHandlerStop
    raise ApplicationHandlerStop


def _resolve_target_ids(name_map: dict, selected_names) -> list:
    """
    name_map: {NOM(upper): telegram_id}. selected_names: None (hammaga)
    yoki tanlangan nomlar ro'yxati. Qisman moslikni ham qidiradi.
    """
    if selected_names is None:
        return list(set(name_map.values()))

    ids = set()
    for wanted in selected_names:
        wanted_u = wanted.strip().upper()
        if wanted_u in name_map:
            ids.add(name_map[wanted_u])
            continue
        for key, tid in name_map.items():
            if wanted_u in key or key in wanted_u:
                ids.add(tid)
                break
    return list(ids)


def _resolve_target_pairs(name_map: dict, selected_names) -> list:
    """
    name_map: {NOM(upper): telegram_id}. selected_names: None (hammaga)
    yoki tanlangan nomlar ro'yxati. Qisman moslikni ham qidiradi.
    (firma_nomi, telegram_id) juftliklari ro'yxatini qaytaradi — Excel
    hisoboti uchun firma nomini saqlab qolish maqsadida ishlatiladi.
    """
    if selected_names is None:
        seen = set()
        pairs = []
        for name, tid in name_map.items():
            if tid not in seen:
                pairs.append((name, tid))
                seen.add(tid)
        return pairs

    pairs = []
    seen_ids = set()
    for wanted in selected_names:
        wanted_u = wanted.strip().upper()
        if wanted_u in name_map:
            tid = name_map[wanted_u]
            if tid not in seen_ids:
                pairs.append((wanted_u, tid))
                seen_ids.add(tid)
            continue
        for key, tid in name_map.items():
            if wanted_u in key or key in wanted_u:
                if tid not in seen_ids:
                    pairs.append((key, tid))
                    seen_ids.add(tid)
                break
    return pairs


async def appeal_firm_msg_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Firmalarga yuboriladigan xabar matni qabul qilinadi, yuboriladi va Excel hisobot hosil qilinadi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    from bot import main_keyboard, get_lang, MENU

    if update.message.text == back_txt:
        await update.message.reply_text(
            "📩 *Murojaat*\n\nKimga xabar yubormoqchisiz?" if language == "uz"
            else "📩 *Обращение*\n\nКому хотите отправить сообщение?",
            parse_mode="Markdown",
            reply_markup=appeal_keyboard(language),
        )
        return APPEAL_MENU

    text = update.message.text.strip()
    if len(text) < 2:
        await update.message.reply_text("❌ Xabar matnini to'liq kiriting:")
        return APPEAL_FIRM_MSG

    msg = await update.message.reply_text("⏳ Yuborilmoqda...")
    firma_map = await run_read(get_firma_map)
    selected_names = ctx.user_data.get("appeal_names")
    firma_pairs = _resolve_target_pairs(firma_map, selected_names) if firma_map else []

    if not firma_pairs:
        await msg.edit_text("❌ Mos firma topilmadi.")
    else:
        # ── Xabar yuborish + per-firma natija kuzatish ──────────────────────
        from telegram import InlineKeyboardMarkup, InlineKeyboardButton
        user = update.effective_user
        sender_name = " ".join(filter(None, [user.first_name, user.last_name])).strip()
        if not sender_name:
            sender_name = f"@{user.username}" if user.username else "Administrator"
        admin_chat_id = update.effective_chat.id

        kb = InlineKeyboardMarkup([[
            InlineKeyboardButton("✅ Bajarildi", callback_data=f"appealresp:done:{admin_chat_id}"),
            InlineKeyboardButton("❌ Bekor qilish", callback_data=f"appealresp:cancel:{admin_chat_id}"),
        ]])

        log_rows = ctx.bot_data.setdefault("appeal_log_rows", {})
        results = []   # [(firma_nomi, holat_emoji)]
        sent, failed = 0, 0

        for firma_nomi, tid in firma_pairs:
            try:
                await ctx.bot.send_message(
                    chat_id=int(tid),
                    text=f"📩 Murojaat\n👤 Kimdan: {sender_name}\n\n{text}",
                    reply_markup=kb,
                )
                sent += 1
                results.append((firma_nomi, "✅ Yuborildi"))
                row_idx = await run_write(log_murojaat, tid, text)
                if row_idx and row_idx > 0:
                    log_rows[int(tid)] = row_idx
            except Exception as exc:
                failed += 1
                exc_short = str(exc)[:80]
                results.append((firma_nomi, f"❌ Yuborilmadi: {exc_short}"))
                logger.warning(f"[APPEAL] Yuborilmadi ({firma_nomi}/{tid}): {exc}")

        await msg.edit_text(f"✅ Yuborildi: {sent} ta\n❌ Yuborilmadi: {failed} ta")

        # ── Excel hisobot ────────────────────────────────────────────────────
        try:
            import openpyxl
            from openpyxl.styles import Font, PatternFill, Alignment
            import io as _io
            from datetime import datetime as _dt

            wb = openpyxl.Workbook()
            ws_xl = wb.active
            ws_xl.title = "Xabar hisoboti"

            # Sarlavha
            headers = ["Firma nomi", "Holat", "Xabar matni"]
            ws_xl.append(headers)
            for col_idx in range(1, 4):
                cell = ws_xl.cell(row=1, column=col_idx)
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="1F4E79")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

            # Ma'lumotlar
            for firma_nomi, holat in results:
                ws_xl.append([firma_nomi, holat, text])

            # Qator balandligi va ustun kengligi
            ws_xl.row_dimensions[1].height = 22
            ws_xl.column_dimensions["A"].width = 42
            ws_xl.column_dimensions["B"].width = 50
            ws_xl.column_dimensions["C"].width = 60

            # Ma'lumot qatorlarini formatlash
            green_fill = PatternFill("solid", fgColor="E2EFDA")
            red_fill   = PatternFill("solid", fgColor="FCE4D6")
            for row_cells in ws_xl.iter_rows(min_row=2, max_col=3):
                holat_val = row_cells[1].value or ""
                bg = green_fill if holat_val.startswith("✅") else red_fill
                for cell in row_cells:
                    cell.fill = bg
                    cell.alignment = Alignment(vertical="center", wrap_text=True)

            buf = _io.BytesIO()
            wb.save(buf)
            buf.seek(0)

            fname = f"murojaat_hisobot_{_dt.now().strftime('%Y%m%d_%H%M')}.xlsx"
            from telegram import InputFile as _IF
            await ctx.bot.send_document(
                chat_id=update.effective_chat.id,
                document=_IF(buf, filename=fname),
                caption=(
                    f"📊 *Xabar yuborish hisoboti*\n\n"
                    f"✅ Yuborildi: *{sent}* ta\n"
                    f"❌ Yuborilmadi: *{failed}* ta"
                ),
                parse_mode="Markdown",
            )
        except Exception as exc_xl:
            logger.error(f"[APPEAL] Excel hisobot xatosi: {exc_xl}")

    ctx.user_data.pop("appeal_names", None)
    ctx.user_data.pop("appeal_kind", None)
    await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
    return MENU


def get_all_dorixonalar_for_broadcast(selected_names=None) -> list:
    """
    Sheet1 (asosiy dorixonalar jadvali) dan BARCHA filiallarni o'qiydi.
    Har bir filial uchun: {filial_no, nomi, tid, mudir_tel} ni qaytaradi.

    selected_names=None → hammasi.
    selected_names=[...] → faqat mos kelganlar (nomi bo'yicha qisman moslik).

    TID ustuni: "Zav.apteka Telegram ID"
    Tel ustuni:  "Dorixona mudiri tel"
    """
    try:
        client = _get_client()
        sh = client.open_by_key(PHARMACY_SHEET_ID)
        ws = sh.worksheet("Sheet1")
        records = ws.get_all_records()
    except Exception as e:
        logger.error(f"[BROADCAST] get_all_dorixonalar xato: {e}")
        return []

    result = []
    for row in records:
        filial_no  = str(row.get("Filial №", "")).strip().replace(".0", "")
        nomi_uz    = str(row.get("Nomi (UZ)", "")).strip()
        nomi_ru    = str(row.get("Nomi (RU)", "")).strip()
        nomi       = nomi_uz or nomi_ru
        tid        = str(row.get("Zav.apteka Telegram ID", "")).strip()
        mudir_tel  = str(row.get("Dorixona mudiri tel", "")).strip()
        # TID 0 yoki bo'sh — yo'q deb hisoblash
        if tid in ("0", "0.0", ""):
            tid = ""

        if not nomi:
            continue

        # selected_names filtri
        if selected_names is not None:
            match = False
            nomi_up = nomi.upper()
            for wanted in selected_names:
                wu = wanted.strip().upper()
                if wu in nomi_up or nomi_up in wu:
                    match = True
                    break
            if not match:
                continue

        koord_tid  = str(row.get("Koordinator Telegram ID", "")).strip()
        koord_ismi = str(row.get("Koordinator ismi", "")).strip()
        if koord_tid in ("0", "0.0", ""):
            koord_tid = ""

        result.append({
            "filial_no":  filial_no,
            "nomi":       nomi,
            "tid":        tid,
            "mudir_tel":  mudir_tel,
            "koord_tid":  koord_tid,
            "koord_ismi": koord_ismi,
        })

    return result


def _tg_error_reason(exc: Exception) -> str:
    """Telegram xato xabarini qisqa, tushunarli ko'rinishga keltiradi."""
    s = str(exc).lower()
    if "blocked" in s:
        return "Bot bloklangan"
    if "deactivated" in s:
        return "Akkaunt o'chirilgan"
    if "chat not found" in s or "user not found" in s:
        return "Botga /start bosmagan (yoki ID noto'g'ri)"
    if "not enough rights" in s or "forbidden" in s:
        return "Ruxsat yo'q"
    if "too many requests" in s:
        return "Cheklov (rate limit)"
    return str(exc)[:60]


async def appeal_dorixona_msg_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    Dorixona mudirlariga xabar yuboradi va batafsil hisobot hosil qiladi.

    Hisobotda:
    ✅ Yuborildi   — TID bor, xabar yetdi
    ❌ Yuborilmadi — TID bor, lekin xato (sababi ko'rsatiladi)
    ⚠️ TID yo'q    — TID kiritilmagan (tel bor/yo'qligi ham ko'rsatiladi)
    """
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    from bot import main_keyboard, get_lang, MENU

    if update.message.text == back_txt:
        await update.message.reply_text(
            "📩 *Murojaat*\n\nKimga xabar yubormoqchisiz?" if language == "uz"
            else "📩 *Обращение*\n\nКому хотите отправить сообщение?",
            parse_mode="Markdown",
            reply_markup=appeal_keyboard(language),
        )
        return APPEAL_MENU

    text = update.message.text.strip()
    if len(text) < 2:
        await update.message.reply_text("❌ Xabar matnini to'liq kiriting:")
        return APPEAL_DORIXONA_MSG

    msg = await update.message.reply_text("⏳ Yuborilmoqda...")

    selected_names = ctx.user_data.get("appeal_names")
    dorixonalar = await run_read(get_all_dorixonalar_for_broadcast, selected_names)

    if not dorixonalar:
        await msg.edit_text("❌ Mos dorixona topilmadi.")
        ctx.user_data.pop("appeal_names", None)
        ctx.user_data.pop("appeal_kind", None)
        await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
        return MENU

    # ── Xabar yuborish ───────────────────────────────────────────────────────
    from telegram import InlineKeyboardMarkup, InlineKeyboardButton
    user = update.effective_user
    sender_name = " ".join(filter(None, [user.first_name, user.last_name])).strip()
    if not sender_name:
        sender_name = f"@{user.username}" if user.username else "Administrator"
    admin_chat_id = update.effective_chat.id

    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Bajarildi", callback_data=f"appealresp:done:{admin_chat_id}"),
        InlineKeyboardButton("❌ Bekor qilish", callback_data=f"appealresp:cancel:{admin_chat_id}"),
    ]])

    log_rows  = ctx.bot_data.setdefault("appeal_log_rows", {})
    tid_names = ctx.bot_data.setdefault("appeal_tid_names", {})  # int(tid) → apteka nomi

    # results: [(filial_no, nomi, holat_emoji, sabab)]
    results = []
    sent = failed = no_tid = 0

    # Dublikat TID larni bir marta yuborish
    seen_tids: set = set()

    for d in dorixonalar:
        filial_no = d["filial_no"]
        nomi      = d["nomi"]
        tid       = d["tid"]
        mudir_tel = d["mudir_tel"]

        if not tid:
            no_tid += 1
            if mudir_tel:
                sabab = f"TID yo'q (tel: {mudir_tel})"
            else:
                sabab = "TID yo'q, tel ham yo'q"
            results.append((filial_no, nomi, "⚠️", sabab))
            continue

        if tid in seen_tids:
            # Bir xil TID — allaqachon yuborilgan, natijani takrorlash
            # (keyingi qator oldingi holat bilan bir xil bo'ladi — log qilamiz)
            results.append((filial_no, nomi, "⚠️", f"TID takrorlanadi ({tid})"))
            continue
        seen_tids.add(tid)

        try:
            await ctx.bot.send_message(
                chat_id=int(tid),
                text=f"📩 Murojaat\n👤 Kimdan: {sender_name}\n\n{text}",
                reply_markup=kb,
            )
            sent += 1
            results.append((filial_no, nomi, "✅", "Yuborildi"))
            tid_names[int(tid)] = f"{filial_no} - {nomi}" if filial_no else nomi
            row_idx = await run_write(log_murojaat, tid, text)
            if row_idx and row_idx > 0:
                log_rows[int(tid)] = row_idx
        except Exception as exc:
            failed += 1
            sabab = _tg_error_reason(exc)
            results.append((filial_no, nomi, "❌", sabab))
            logger.warning(f"[APPEAL] Yuborilmadi ({nomi}/{tid}): {exc}")

    total = len(dorixonalar)
    summary = (
        f"📊 *Xabar yuborish natijasi*\n\n"
        f"✅ Yuborildi: *{sent}* ta\n"
        f"❌ Yuborilmadi: *{failed}* ta\n"
        f"⚠️ TID yo'q: *{no_tid}* ta\n\n"
        f"📋 Jami dorixona: *{total}* ta"
    )
    await msg.edit_text(summary, parse_mode="Markdown")

    # ── Excel batafsil hisobot ────────────────────────────────────────────────
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
        import io as _io
        from datetime import datetime as _dt

        wb = openpyxl.Workbook()
        ws_xl = wb.active
        ws_xl.title = "Xabar hisoboti"

        headers = ["Filial №", "Dorixona nomi", "Holat", "Sabab / Izoh", "Xabar matni"]
        ws_xl.append(headers)
        for col_idx in range(1, len(headers) + 1):
            cell = ws_xl.cell(row=1, column=col_idx)
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F4E79")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        green_fill  = PatternFill("solid", fgColor="E2EFDA")  # ✅ yuborildi
        red_fill    = PatternFill("solid", fgColor="FCE4D6")  # ❌ yuborilmadi
        yellow_fill = PatternFill("solid", fgColor="FFEB9C")  # ⚠️ TID yo'q

        for filial_no, nomi, emoji, sabab in results:
            ws_xl.append([filial_no, nomi, emoji, sabab, text])
            row_num = ws_xl.max_row
            if emoji == "✅":
                bg = green_fill
            elif emoji == "❌":
                bg = red_fill
            else:
                bg = yellow_fill
            for col_idx in range(1, len(headers) + 1):
                c = ws_xl.cell(row=row_num, column=col_idx)
                c.fill = bg
                c.alignment = Alignment(vertical="center", wrap_text=True)

        ws_xl.row_dimensions[1].height = 22
        ws_xl.column_dimensions["A"].width = 10
        ws_xl.column_dimensions["B"].width = 32
        ws_xl.column_dimensions["C"].width = 8
        ws_xl.column_dimensions["D"].width = 45
        ws_xl.column_dimensions["E"].width = 55
        ws_xl.freeze_panes = "A2"

        buf = _io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        fname = f"murojaat_dorixona_{_dt.now().strftime('%Y%m%d_%H%M')}.xlsx"
        from telegram import InputFile as _IF
        await ctx.bot.send_document(
            chat_id=update.effective_chat.id,
            document=_IF(buf, filename=fname),
            caption=(
                f"📊 *Dorixonalarga xabar hisoboti*\n\n"
                f"✅ Yuborildi: *{sent}* ta\n"
                f"❌ Yuborilmadi: *{failed}* ta\n"
                f"⚠️ TID yo'q: *{no_tid}* ta"
            ),
            parse_mode="Markdown",
        )
    except Exception as exc_xl:
        logger.error(f"[APPEAL] Excel hisobot xatosi: {exc_xl}")

    # Koordinatorlarga yuborish (foydalanuvchi Ha tanlagan bo'lsa)
    if ctx.user_data.get("koord_yuborish"):
        from collections import defaultdict as _dd
        koord_map      = _dd(list)
        koord_name_map = {}
        for d in dorixonalar:
            ktid = d.get("koord_tid", "")
            if ktid:
                koord_map[ktid].append(d["nomi"])
                if d.get("koord_ismi"):
                    koord_name_map[ktid] = d["koord_ismi"]

        sent_k = failed_k = 0
        for ktid, dlist in koord_map.items():
            koord_ismi = koord_name_map.get(ktid, "Koordinator")
            dlines = "\n".join(f"• {n}" for n in dlist)
            kmsg = (
                f"📩 Murojaat\n\n"
                f"👤 {koord_ismi}, sizga tegishli quyidagi dorixonalarga murojaat yuborildi:\n\n"
                f"{dlines}\n\n"
                f"💬 Murojaat matni:\n{text}"
            )
            try:
                await ctx.bot.send_message(chat_id=int(ktid), text=kmsg)
                sent_k += 1
            except Exception as exc_k:
                failed_k += 1
                logger.warning(f"[APPEAL KOORD] Yuborilmadi ({ktid}): {exc_k}")

        if koord_map:
            await update.message.reply_text(
                f"👤 Koordinatorlarga: ✅ {sent_k} ta yuborildi"
                + (f", ❌ {failed_k} ta yuborilmadi" if failed_k else ""),
                parse_mode="Markdown",
            )
        else:
            await update.message.reply_text("⚠️ Tanlangan dorixonalarda koordinator TID topilmadi.")

    ctx.user_data.pop("appeal_names", None)
    ctx.user_data.pop("appeal_kind", None)
    ctx.user_data.pop("koord_yuborish", None)
    await update.message.reply_text("📋 Asosiy menyu", reply_markup=main_keyboard(get_lang(ctx)))
    return MENU


def _format_admin_firm_report_lines(entry: dict, language: str) -> list:
    """
    To'lovlar varag'idan olingan bitta firma/shartnoma ma'lumotini
    matn qatorlari ro'yxati sifatida formatlaydi (admin hisobot ko'rish uchun).
    """
    firma_nomi = entry.get("firma_nomi", "")
    shartnoma  = entry.get("shartnoma", "")
    inn        = entry.get("inn", "")
    holati     = entry.get("holati", "").strip().lower()
    summa      = entry.get("summa", "")
    sotuv      = entry.get("sotuv", "")
    ostatok    = entry.get("ostatok", "")
    yangi      = entry.get("yangilangan", "")

    belgi = "✅" if holati in ("to'langan", "оплачено", "✅") else \
            "❌" if holati in ("to'lanmagan", "не оплачено", "❌") else "⏳"

    lines = [f"🏢 *{firma_nomi}*", ""]
    if shartnoma:
        lines.append(f"📄 {'Shartnoma' if language == 'uz' else 'Договор'}: {shartnoma}")
    if inn:
        lines.append(f"🆔 INN: {inn}")
    if summa or holati:
        lines.append("")
        lines.append(
            f"{belgi} To'lov: {summa or '—'} ({entry.get('holati','—')})"
            if language == "uz" else
            f"{belgi} Оплата: {summa or '—'} ({entry.get('holati','—')})"
        )
    lines.append("")
    if sotuv or ostatok:
        lines.append("📊 *Sotish hisoboti:*" if language == "uz" else "📊 *Отчёт по продажам:*")
        if sotuv:
            lines.append(f"  💰 {'Sotuv' if language == 'uz' else 'Продажи'}: *{sotuv}*")
        if ostatok:
            lines.append(f"  📦 {'Qoldiq' if language == 'uz' else 'Остаток'}: *{ostatok}*")
        if yangi:
            lines.append(f"  🕐 {'Yangilangan' if language == 'uz' else 'Обновлено'}: {yangi}")
    else:
        lines.append(
            "📊 Sotish hisoboti hali yuklanmagan." if language == "uz"
            else "📊 Отчёт по продажам ещё не загружен."
        )
    return lines


async def admin_firm_report_search_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    ADMIN_FIRM_REPORT_SEARCH holatida: admin firma nomi yoki INN ni kiritadi,
    bot To'lovlar varag'idan topib hisobotni ko'rsatadi.
    Birdan ko'p shartnoma bo'lsa → ADMIN_FIRM_REPORT_CONTRACT ga o'tadi.
    """
    from telegram import ReplyKeyboardMarkup as _RKM
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = (update.message.text or "").strip()
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    msg = await update.message.reply_text(
        "⏳ Qidirilmoqda..." if language == "uz" else "⏳ Поиск..."
    )

    try:
        all_rows = await run_read(_find_all_firm_rows_in_tolovlar, txt)
    except Exception as e:
        logger.error(f"[ADMIN_REPORT] qidirishda xato: {e}")
        all_rows = []

    if not all_rows:
        await msg.edit_text(
            f"❌ *{txt}* nomi/INN bo'yicha firma topilmadi.\n\n"
            f"To'lovlar varag'ida tekshiring yoki boshqa nom kiriting."
            if language == "uz" else
            f"❌ Фирма *{txt}* не найдена (по названию/ИНН).\n\n"
            f"Проверьте в листе «To'lovlar» или введите другое название.",
            parse_mode="Markdown",
        )
        return ADMIN_FIRM_REPORT_SEARCH

    if len(all_rows) == 1:
        try:
            await msg.delete()
        except Exception:
            pass
        return await _admin_firm_report_as_firm(update, ctx, all_rows[0], txt)

    # Birdan ko'p shartnoma — tanlash so'rash
    await msg.delete()
    ctx.user_data["admin_report_rows"] = all_rows
    firma_nomi_display = all_rows[0]["firma_nomi"] or txt
    contract_btns = [
        [f"📄 {r['shartnoma'] or ('Shartnoma #' + str(i+1))}"]
        for i, r in enumerate(all_rows)
    ]
    contract_btns.append([back_txt])
    await update.message.reply_text(
        f"🏢 *{firma_nomi_display}* — bir nechta shartnoma topildi.\n\nQaysi shartnoma hisobotini ko'rmoqchisiz?"
        if language == "uz" else
        f"🏢 *{firma_nomi_display}* — найдено несколько договоров.\n\nПо какому договору хотите посмотреть отчёт?",
        parse_mode="Markdown",
        reply_markup=_RKM(contract_btns, resize_keyboard=True),
    )
    return ADMIN_FIRM_REPORT_CONTRACT


async def admin_firm_report_contract_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    ADMIN_FIRM_REPORT_CONTRACT holatida — admin shartnomani tanlaydi va
    shu shartnoma uchun hisobotni ko'rsatadi.
    """
    from telegram import ReplyKeyboardMarkup as _RKM
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = (update.message.text or "").strip()
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("admin_report_rows", None)
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    rows = ctx.user_data.get("admin_report_rows", [])
    selected = None
    for entry in rows:
        shart = entry.get("shartnoma", "")
        if txt == f"📄 {shart}" or txt == shart:
            selected = entry
            break

    if selected is None:
        await update.message.reply_text(
            "❌ Shartnoma topilmadi. Ro'yxatdan tanlang." if language == "uz"
            else "❌ Договор не найден. Выберите из списка."
        )
        return ADMIN_FIRM_REPORT_CONTRACT

    ctx.user_data.pop("admin_report_rows", None)
    return await _admin_firm_report_as_firm(update, ctx, selected, selected.get("firma_nomi", ""))


async def _admin_firm_report_as_firm(update: Update, ctx: ContextTypes.DEFAULT_TYPE,
                                     row: dict, fallback_name: str = "") -> int:
    """Admin firma hisobotini so'raganda — firma o'zi ko'radigan hisobotning AYNAN o'zini ko'rsatadi
    (oylar ro'yxati, "hali joylanmagan" xabari, fayl, summa/INN/shartnoma bloki)."""
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    firma_nomi = row.get("firma_nomi", "") or fallback_name
    info = await run_read(get_firma_file_by_name, firma_nomi) or {}
    info = dict(info)
    info["firma_nomi"] = info.get("firma_nomi") or firma_nomi
    info.setdefault("months", {})

    ctx.user_data["firm_report_for_admin"] = True   # guruhga "firma hisobot oldi" xabari ketmasin
    try:
        state = await _send_firm_direct_report(update, ctx, info,
                                               summa_info_override=_entry_to_summa_info(row))
    except Exception as e:
        logger.error(f"[ADMIN_REPORT] firma ko'rinishidagi hisobot xato: {e}")
        await update.message.reply_text("❌ Hisobotni ko'rsatishda xatolik yuz berdi." if language == "uz"
                                        else "❌ Ошибка при показе отчёта.")
        state = REPORTS_MENU

    if state == REPORTS_MENU:   # hisobot tugadi — admin "Firmalar hisoboti" menyusiga qaytadi
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU
    return state   # oy tanlash holati (firma bilan bir xil)


async def admin_firm_lookup_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Admin firma nomini kiritadi — bot shu firmaning faylini va to'lovini topib beradi."""
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    txt = update.message.text.strip() if update.message.text else ""

    if txt == back_txt:
        await update.message.reply_text(
            "📊 *Отчёт va to'lovlar*\n\nBo'limni tanlang:" if language == "uz"
            else "📊 *Отчёт и оплаты*\n\nВыберите раздел:",
            parse_mode="Markdown",
            reply_markup=payments_keyboard(language, True),
        )
        return PAYMENTS_MENU

    info = await run_read(get_firma_file_by_name, txt)
    if not info:
        await update.message.reply_text(
            f"❌ *{txt}* nomli firma \"Firmalar\" ro'yxatida topilmadi.\n\nQayta kiriting:",
            parse_mode="Markdown",
        )
        return ADMIN_FIRM_LOOKUP

    return await _send_firm_direct_report(update, ctx, info)


async def get_my_report_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    Firma vakili "📊 Hisobotimni olish" tugmasini bosganda — uning
    TelegramID'si bo'yicha faylni VA shu oylik to'lov summasini yuboradi
    (xuddi "Отчёт va to'lovlar" to'g'ridan-to'g'ri bosilganidek).
    """
    language = ctx.user_data.get("lang", "uz")
    user_id = update.effective_user.id

    info = await run_read(get_firma_file_by_telegram_id, user_id)

    if not info:
        await update.message.reply_text(
            "❌ Siz firma sifatida ro'yxatdan o'tmagansiz.\n\n"
            "Avval \"Ro'yxatdan o'tish\" → \"Firma uchun ro'yxatdan o'tish\" "
            "orqali ro'yxatdan o'ting."
            if language == "uz" else
            "❌ Вы не зарегистрированы как фирма."
        )
        return

    await _send_firm_direct_report(update, ctx, info)


# ─── Postawchik telefon orqali aniqlanish handler ────────────────────────────

async def firm_phone_wait_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_PHONE_WAIT holatida — foydalanuvchi telefon raqamini (contact) yuboradi.
    Bot Firmalar varag'idan shu raqamni qidirib, hisobot yuboradi.
    """
    from telegram import KeyboardButton, ReplyKeyboardMarkup as _RKM
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"

    # Orqaga tugmasi
    txt = (update.message.text or "").strip()
    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    # Contact yuborilganmi?
    contact = update.message.contact
    if not contact:
        # Contact yuborilmasa — qaytadan so'rash
        kb = _RKM(
            [[KeyboardButton("📱 Raqamni yuborish" if language == "uz" else "📱 Отправить номер",
                             request_contact=True)],
             [back_txt]],
            resize_keyboard=True,
        )
        await update.message.reply_text(
            "❌ Iltimos, *tugmani* bosib telefon raqamingizni yuboring." if language == "uz"
            else "❌ Пожалуйста, нажмите *кнопку* для отправки номера.",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return FIRM_PHONE_WAIT

    phone = contact.phone_number or ""
    msg = await update.message.reply_text(
        "⏳ Qidirilmoqda..." if language == "uz" else "⏳ Поиск..."
    )

    all_firms = await run_read(get_all_firma_files_by_phone, phone)
    if not all_firms:
        await msg.edit_text(
            f"❌ *{phone}* raqami bilan bog'liq firma topilmadi.\n\n"
            "📞 Administratsiyaga murojaat qiling."
            if language == "uz" else
            f"❌ Фирма с номером *{phone}* не найдена.\n\n"
            "📞 Обратитесь к администрации.",
            parse_mode="Markdown",
        )
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    await msg.delete()

    # Faqat bitta firma topilsa — to'g'ridan to'g'ri hisobot
    if len(all_firms) == 1:
        firm_info = all_firms[0]
        try:
            await run_write(save_firma_telegram_id_by_row, firm_info["_row_idx"], update.effective_user.id)
        except Exception:
            pass
        return await _send_firm_direct_report(update, ctx, firm_info, from_menu=True)

    # Bir nechta firma topildi — tanlash menyusini ko'rsatish
    ctx.user_data["phone_firma_choices"] = all_firms
    ctx.user_data["phone_firma_phone"] = phone

    buttons = []
    for f in all_firms:
        label = f["firma_nomi"]
        if f.get("shartnoma"):
            label += f" ({f['shartnoma']})"
        buttons.append([label])
    buttons.append([back_txt])

    from telegram import ReplyKeyboardMarkup as _RKM2
    kb = _RKM2(buttons, resize_keyboard=True)
    await update.message.reply_text(
        "🏢 Bir nechta shartnoma topildi. Qaysi birini tanlaysiz?" if language == "uz"
        else "🏢 Найдено несколько договоров. Какой выбрать?",
        reply_markup=kb,
    )
    return FIRMA_PHONE_CONTRACT_SELECT


# ─── Telefon orqali topilgan bir nechta shartnomadan tanlash handler ──────────

async def firma_phone_contract_select_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRMA_PHONE_CONTRACT_SELECT holatida — foydalanuvchi telefon orqali kirishda
    bir nechta shartnoma topilganda, qaysi firmani tanlashini kutadi.
    Tanlagandan so'ng shu qatorga TelegramID yoziladi va hisobot yuboriladi.
    """
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = (update.message.text or "").strip()

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("phone_firma_choices", None)
        ctx.user_data.pop("phone_firma_phone", None)
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    all_firms = ctx.user_data.get("phone_firma_choices", [])
    selected = None
    for f in all_firms:
        label = f["firma_nomi"]
        label_full = label + (f" ({f['shartnoma']})" if f.get("shartnoma") else "")
        if txt in (label_full, label):
            selected = f
            break

    if not selected:
        # Noto'g'ri tanlov — qaytadan ko'rsatish
        buttons = []
        for f in all_firms:
            label = f["firma_nomi"]
            if f.get("shartnoma"):
                label += f" ({f['shartnoma']})"
            buttons.append([label])
        buttons.append([back_txt])
        from telegram import ReplyKeyboardMarkup as _RKM3
        kb = _RKM3(buttons, resize_keyboard=True)
        await update.message.reply_text(
            "❓ Iltimos, ro'yxatdan tanlang:" if language == "uz"
            else "❓ Пожалуйста, выберите из списка:",
            reply_markup=kb,
        )
        return FIRMA_PHONE_CONTRACT_SELECT

    # Tanlandi — TelegramID ni aniq shu qatorga yozamiz
    ctx.user_data.pop("phone_firma_choices", None)
    ctx.user_data.pop("phone_firma_phone", None)
    try:
        await run_write(save_firma_telegram_id_by_row, selected["_row_idx"], update.effective_user.id)
    except Exception:
        pass

    return await _send_firm_direct_report(update, ctx, selected, from_menu=True)


# ─── Bir nechta firma orasidan tanlash handler (bir TelegramID → ko'p firma) ──

async def firma_tid_select_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRMA_TID_SELECT holatida — foydalanuvchi o'z firmalaridan birini tanlaydi.
    Bir TelegramID bir nechta firma qatoriga bog'langan bo'lsa chaqiriladi.
    """
    language = ctx.user_data.get("lang", "uz")
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    txt = (update.message.text or "").strip()

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("tid_firma_choices", None)
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=reports_keyboard(language),
        )
        return REPORTS_MENU

    all_firms = ctx.user_data.get("tid_firma_choices", [])
    selected = None
    for f in all_firms:
        label = f["firma_nomi"]
        label_full = label + (f" ({f['shartnoma']})" if f.get("shartnoma") else "")
        if txt in (label_full, label):
            selected = f
            break

    if not selected:
        btns = []
        for f in all_firms:
            label = f["firma_nomi"]
            if f.get("shartnoma"):
                label += f" ({f['shartnoma']})"
            btns.append([label])
        btns.append(["⬅️ Orqaga" if language == "uz" else "⬅️ Назад"])
        from telegram import ReplyKeyboardMarkup as _RKM
        await update.message.reply_text(
            "❌ Noma'lum tanlov. Ro'yxatdan birini tanlang:"
            if language == "uz" else
            "❌ Неверный выбор. Выберите из списка:",
            reply_markup=_RKM(btns, resize_keyboard=True, one_time_keyboard=True),
        )
        return FIRMA_TID_SELECT

    ctx.user_data.pop("tid_firma_choices", None)
    return await _send_firm_direct_report(update, ctx, selected)


# ─── Postawchik shartnoma tanlash handler ────────────────────────────────────

async def firm_supplier_contract_select_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_SUPPLIER_CONTRACT_SELECT holatida — postawchik qaysi shartnoma
    hisobotini ko'rmoqchi ekanini tanlaydi (hisobotni ko'rish uchun).
    """
    language = ctx.user_data.get("lang", "uz")
    txt = (update.message.text or "").strip()
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"
    is_admin = update.effective_user.id in ADMIN_IDS

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("supplier_firm_info", None)
        ctx.user_data.pop("supplier_contract_rows", None)
        from_menu = ctx.user_data.pop("firm_report_from_menu", False)
        if from_menu:
            from bot import main_keyboard, T, MENU
            await update.message.reply_text(
                T[language]["menu"],
                parse_mode="Markdown",
                reply_markup=main_keyboard(language, is_admin),
            )
            return MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=payments_keyboard(language, is_admin),
        )
        return PAYMENTS_MENU

    rows = ctx.user_data.get("supplier_contract_rows", [])
    selected = None
    for entry in rows:
        shart = entry.get("shartnoma", "")
        if txt == f"📄 {shart}" or txt == shart:
            selected = entry
            break
    # "📄 " prefiksi bo'lmagan holda ham qidirish
    if selected is None:
        clean_txt = txt.lstrip("📄 ").strip()
        for entry in rows:
            if entry.get("shartnoma", "").strip() == clean_txt:
                selected = entry
                break

    if selected is None:
        await update.message.reply_text(
            "❌ Shartnoma topilmadi. Ro'yxatdan tanlang." if language == "uz"
            else "❌ Договор не найден. Выберите из списка."
        )
        return FIRM_SUPPLIER_CONTRACT_SELECT

    firm_info  = ctx.user_data.pop("supplier_firm_info", {})
    ctx.user_data.pop("supplier_contract_rows", None)
    from_menu  = ctx.user_data.pop("firm_report_from_menu", False)
    summa_info = _entry_to_summa_info(selected)

    return await _send_firm_direct_report(
        update, ctx, firm_info,
        from_menu=from_menu,
        summa_info_override=summa_info,
    )


# ─── Oy tanlash handler ──────────────────────────────────────────────────────

async def firm_month_select_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_MONTH_SELECT holatida — foydalanuvchi oy tanlashini qayta ishlaydi.
    """
    from telegram import ReplyKeyboardRemove
    language = ctx.user_data.get("lang", "uz")
    txt      = (update.message.text or "").strip()
    back_txt = "⬅️ Назад" if language == "ru" else "⬅️ Orqaga"
    is_admin = update.effective_user.id in ADMIN_IDS

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        from_menu = ctx.user_data.pop("firm_report_from_menu", False)
        if from_menu:
            from bot import main_keyboard, T, MENU
            await update.message.reply_text(
                T[language]["menu"],
                parse_mode="Markdown",
                reply_markup=main_keyboard(language, is_admin),
            )
            return MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=payments_keyboard(language, is_admin),
        )
        return PAYMENTS_MENU

    firma_nomi       = ctx.user_data.get("report_firma_nomi", "")
    inn_val          = ctx.user_data.get("report_inn", "")
    available_months = ctx.user_data.get("report_available_months", [])

    # Tanlangan oy nomini kalit (YYYY-MM) ga aylantirish
    month_key = _month_key_from_display(txt, language)

    # Agar avtomatik aylantirish bo'lmasa, available_months orqali qidirish
    if not month_key:
        for mk in available_months:
            if _month_display(mk, language).lower() == txt.lower():
                month_key = mk
                break

    if month_key and month_key not in available_months and month_key == ctx.user_data.get("report_expected"):
        # Kutilgan oy (masalan noyabr) hali joylanmagan
        await update.message.reply_text(_not_uploaded_text(month_key, language), parse_mode="Markdown")
        return FIRM_MONTH_SELECT

    if not month_key or month_key not in available_months:
        await update.message.reply_text(
            "❌ Noma'lum oy. Iltimos, ro'yxatdan tanlang." if language == "uz"
            else "❌ Неизвестный месяц. Пожалуйста, выберите из списка."
        )
        return FIRM_MONTH_SELECT

    msg = await update.message.reply_text(
        "⏳ Ma'lumot yuklanmoqda..." if language == "uz" else "⏳ Загружаю данные..."
    )

    try:
        mdata = await run_read(_get_firm_monthly_data, firma_nomi, inn_val, month_key)
        mdisp = _month_display(month_key, language)

        # Ta'minotchilar bo'yicha taqsimot — faylni qayta tahlil qilamiz
        by_supplier: dict = {}
        _fid = (mdata or {}).get("file_id", "")
        if _fid:
            try:
                _fobj   = await ctx.bot.get_file(_fid)
                _fbytes = bytes(await _fobj.download_as_bytearray())
                _parsed = await run_read(_parse_report_xlsx_totals, _fbytes)
                by_supplier = _parsed.get("by_supplier", {})
            except Exception as _pe:
                logger.warning(f"[MONTHLY] Faylni qayta tahlil xato: {_pe}")

        def _fmt(n: float) -> str:
            return f"{int(round(n)):,}".replace(",", " ")

        lines = [
            f"🏢 *{firma_nomi}*",
            f"📅 {'Oy' if language == 'uz' else 'Месяц'}: {mdisp}",
            "",
            "📊 *Sotish hisoboti:*" if language == "uz" else "📊 *Отчёт по продажам:*",
        ]
        if mdata:
            if mdata.get("sotuv"):
                lines.append(f"  💰 {'Sotuv' if language == 'uz' else 'Продажи'}: *{mdata['sotuv']}*")
            if mdata.get("ostatok"):
                lines.append(f"  📦 {'Qoldiq' if language == 'uz' else 'Остаток'}: *{mdata['ostatok']}*")
            if mdata.get("yangilangan"):
                lines.append(f"  🕐 {'Yangilangan' if language == 'uz' else 'Обновлено'}: {mdata['yangilangan']}")
        else:
            lines.append("  ❌ Ma'lumot topilmadi." if language == "uz" else "  ❌ Данные не найдены.")

        _sup_lines = _format_supplier_lines(by_supplier, _fmt, language)
        if _sup_lines:
            lines.append("")
            lines.append(
                "🏭 Ta'minotchilar bo'yicha:" if language == "uz"
                else "🏭 По поставщикам:"
            )
            lines.append(_sup_lines)

        await msg.edit_text("\n".join(lines), parse_mode="Markdown")

        # Oylik varaqdan fayl yuborish — caption ga ta'minotchilar va summalar
        fid   = (mdata or {}).get("file_id", "")
        fname = (mdata or {}).get("file_name", "") or f"hisobot_{month_key}.xlsx"
        if fid:
            _s = (mdata or {}).get("sotuv", "")
            _o = (mdata or {}).get("ostatok", "")
            _sup_cap = _format_supplier_lines(by_supplier, _fmt, language, max_suppliers=10)
            if language == "uz":
                if _sup_cap:
                    _cap_fin = (
                        f"\n🏭 Ta'minotchilar:\n{_sup_cap}\n\n"
                        f"💰 *Jami sotuv: {_s} so'm*\n"
                        f"📦 *Jami qoldiq: {_o} so'm*"
                    )
                else:
                    _cap_fin = (
                        f"\n💰 Sotuv: *{_s} so'm*\n📦 Qoldiq: *{_o} so'm*"
                        if (_s or _o) else ""
                    )
                _file_cap = f"📊 *{firma_nomi}* — {mdisp} hisoboti{_cap_fin}"
            else:
                if _sup_cap:
                    _cap_fin = (
                        f"\n🏭 По поставщикам:\n{_sup_cap}\n\n"
                        f"💰 *Итого продажи: {_s} сум*\n"
                        f"📦 *Итого остаток: {_o} сум*"
                    )
                else:
                    _cap_fin = (
                        f"\n💰 Продажи: *{_s} сум*\n📦 Остаток: *{_o} сум*"
                        if (_s or _o) else ""
                    )
                _file_cap = f"📊 *{firma_nomi}* — отчёт за {mdisp}{_cap_fin}"
            if len(_file_cap) > 1020:
                _file_cap = _file_cap[:1020] + "…"
            await update.message.reply_document(
                document=fid,
                filename=fname,
                caption=_file_cap,
                parse_mode="Markdown",
            )
        else:
            await update.message.reply_text(
                f"📭 *{mdisp}* uchun hisobot fayli hali yuklanmagan.\n\n"
                "🗓 Hisobot har oyning *5-sanasidan 10-sanasigacha* yuklanadi.\n"
                "Shu oraliqda qayta harakat qilib ko'ring."
                if language == "uz" else
                f"📭 Файл отчёта за *{mdisp}* ещё не загружен.\n\n"
                "🗓 Отчёт загружается с *5 по 10 число* каждого месяца.\n"
                "Попробуйте снова в этот период.",
                parse_mode="Markdown",
            )

        # Admin xabardorligi — firma hisobot olganda
        _sotuv_str   = (mdata or {}).get("sotuv", "—")
        _ostatok_str = (mdata or {}).get("ostatok", "—")
        _notif_text2 = (
            f"📩 *Firma hisobot oldi*\n🏢 {firma_nomi}\n📅 {mdisp}\n"
            f"💰 Sotuv: *{_sotuv_str}*\n📦 Qoldiq: *{_ostatok_str}*"
            if language == "uz" else
            f"📩 *Фирма запросила отчёт*\n🏢 {firma_nomi}\n📅 {mdisp}\n"
            f"💰 Продажи: *{_sotuv_str}*\n📦 Остаток: *{_ostatok_str}*"
        )
        if PAYMENT_GROUP_ID and not ctx.user_data.get("firm_report_for_admin"):
            try:
                await ctx.bot.send_message(chat_id=PAYMENT_GROUP_ID, text=_notif_text2, parse_mode="Markdown")
            except Exception as _ne:
                logger.warning(f"[MONTHLY] Guruh xabardorlik xato: {_ne}")

    except Exception as e:
        logger.error(f"[MONTHLY] firm_month_select_handler xato: {e}")
        await msg.edit_text(f"❌ Xato: {e}" if language == "uz" else f"❌ Ошибка: {e}")

    from_menu = ctx.user_data.pop("firm_report_from_menu", False)
    if from_menu:
        from bot import main_keyboard, T, MENU
        await update.message.reply_text(
            T[language]["menu"],
            parse_mode="Markdown",
            reply_markup=main_keyboard(language, is_admin),
        )
        return MENU
    await update.message.reply_text(
        "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
        reply_markup=payments_keyboard(language, is_admin),
    )
    return PAYMENTS_MENU


# ─── Оплата ёзиш модули (Admin: Excel → поставчик танлаш → оплата) ──────────

def _round_500k(n: float) -> int:
    """Eng yaqin 500 000 ga yaxlitlash:
    13 249 000 → 13 000 000;  13 251 000 → 13 500 000;
    13 749 000 → 13 500 000;  13 751 000 → 14 000 000."""
    n = int(round(n))
    sign = -1 if n < 0 else 1
    a = abs(n)
    q, r = divmod(a, 500_000)
    if r >= 250_000:
        q += 1
    return sign * q * 500_000


def _fmt_oplata(n: float) -> str:
    """Оплата учун рақам форматлаш: 10 234 567"""
    return f"{int(round(n)):,}".replace(",", " ")


def _filter_xlsx_by_suppliers(xlsx_bytes: bytes, selected_names: set) -> bytes:
    """
    Excel фaйлдан фақат selected_names да бор поставчик қаторларини қолдиради.
    Қолганларини ўчириб, янги bytes қайтаради.
    """
    import openpyxl as _xl
    import io as _io

    wb = _xl.load_workbook(_io.BytesIO(xlsx_bytes), data_only=True)
    norm = {str(n).strip().lower() for n in selected_names}
    import logging as _log
    _log.getLogger(__name__).info("[FILTER] selected_names norm=%s", norm)

    for ws in wb.worksheets:
        if ws.title == "Хулоса":
            continue
        rows = list(ws.iter_rows(values_only=True))
        if len(rows) < 3:
            continue

        h1 = [str(c).strip().lower() if c is not None else "" for c in rows[0]]
        h2 = [str(c).strip().lower() if c is not None else "" for c in rows[1]]

        # Ўқиш функцияси билан бир хил: "поставщик" устунини ахтарамиз
        sup_col = next((i for i, v in enumerate(h1) if "поставщик" in v), None)
        if sup_col is None:
            sup_col = next((i for i, v in enumerate(h2) if "поставщик" in v), 1)

        _log.getLogger(__name__).info(
            "[FILTER] sheet=%s sup_col=%s h1=%s", ws.title, sup_col, h1
        )

        # Ўчириладиган қаторлар — data rows 3-қатордан бошлайди
        to_delete = []
        for r_idx in range(3, ws.max_row + 1):
            cell_val = ws.cell(row=r_idx, column=sup_col + 1).value
            if cell_val is None:
                continue
            cell_str = str(cell_val).strip().lower()
            if not cell_str:
                continue
            # Тўлиқ мос ёки қисман мос (иккала томондан)
            matched = any(
                n == cell_str or n in cell_str or cell_str in n
                for n in norm
            )
            if not matched:
                to_delete.append(r_idx)

        _log.getLogger(__name__).info(
            "[FILTER] sheet=%s total_rows=%d deleting=%d norm=%s",
            ws.title, ws.max_row, len(to_delete), norm
        )
        for r_idx in reversed(to_delete):
            ws.delete_rows(r_idx)

    out = _io.BytesIO()
    wb.save(out)
    return out.getvalue()


async def _show_oplata_supplier_keyboard(
    update,
    ctx,
    by_supplier: dict,
    firma_nomi: str,
    inn: str,
    shartnoma: str,
    file_id: str,
    file_name: str,
    sotuv: float,
    ostatok: float,
    firm_telegram_id: str = "",
    month_disp: str = "",
    language: str = "uz",
) -> int:
    """
    Хисобот сақлангандан кейин поставчик танлаш inline клавиатурасини кўрсатади.
    user_data["oplata"] га маълумотларни сақлайди.
    OPLATA_KARZ ҳолатини қайтаради.
    """
    from telegram import InlineKeyboardMarkup, InlineKeyboardButton

    sup_list = [
        {"name": name, "sotuv": vals.get("sotuv", 0.0), "ostatok": vals.get("ostatok", 0.0)}
        for name, vals in sorted(by_supplier.items(), key=lambda x: -x[1].get("ostatok", 0))
        if vals.get("sotuv", 0) or vals.get("ostatok", 0)
    ]

    if not sup_list:
        return -1  # Поставчик йўқ — ўтказиб юборамиз

    ctx.user_data["oplata"] = {
        "suppliers":        sup_list,
        "selected":         set(range(len(sup_list))),  # Дастлаб ҳаммаси танланган
        "firma_nomi":       firma_nomi,
        "inn":              inn,
        "shartnoma":        shartnoma,
        "file_id":          file_id,
        "file_name":        file_name,
        "firm_telegram_id": firm_telegram_id,
        "month_disp":       month_disp,
        "language":         language,
        "confirmed":        False,
    }

    buttons = []
    for idx, sup in enumerate(sup_list):
        o_str = _fmt_oplata(sup["ostatok"])
        s_str = _fmt_oplata(sup["sotuv"])
        label = f"☑️ {sup['name']}  (Q:{o_str} | S:{s_str})"
        buttons.append([InlineKeyboardButton(label, callback_data=f"opt_t:{idx}")])

    buttons.append([
        InlineKeyboardButton("✅ Тасдиқлаш",        callback_data="opt_confirm"),
        InlineKeyboardButton("⏭ Ўтказиб юбориш",   callback_data="opt_skip"),
    ])

    await update.message.reply_text(
        "💳 *Оплата — поставчикларни танланг*\n\n"
        "Ҳисобга олинмайдиганларни белгидан олинг.\n"
        "_Тасдиқлаб, карз суммасини киритасиз._",
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(buttons),
    )
    return OPLATA_KARZ


def _build_oplata_keyboard(suppliers: list, selected: set, karz: float) -> tuple:
    """
    Поставчиклар танлаш inline клавиатурасини яратади.

    suppliers: [{"name": str, "sotuv": float, "ostatok": float}, ...]
    selected: set of indices (int) that are checked
    karz: total debt amount

    Returns: (summary_text, InlineKeyboardMarkup)
    """
    from telegram import InlineKeyboardMarkup, InlineKeyboardButton

    total_ostatok = sum(
        suppliers[i]["ostatok"] for i in selected if i < len(suppliers)
    )
    total_sotuv = sum(
        suppliers[i]["sotuv"] for i in selected if i < len(suppliers)
    )
    qolgan = karz - total_ostatok

    buttons = []
    for idx, sup in enumerate(suppliers):
        mark = "☑️" if idx in selected else "☐"
        o_str = _fmt_oplata(sup["ostatok"])
        s_str = _fmt_oplata(sup["sotuv"])
        label = f"{mark} {sup['name']}  (Q:{o_str} | S:{s_str})"
        # Callback data: opt_t:<index>
        buttons.append([InlineKeyboardButton(label, callback_data=f"opt_t:{idx}")])

    # Tanlanganlar yig'masi
    n_sel = len(selected)
    summary = (
        f"📋 *Оплата хисоби*\n\n"
        f"💳 Карз: *{_fmt_oplata(karz)}* сум\n"
        f"📦 Танланган остаток: *{_fmt_oplata(total_ostatok)}* сум"
        + (f"\n💰 Танланган соtuв: *{_fmt_oplata(total_sotuv)}* сум" if total_sotuv else "")
        + f"\n━━━━━━━━━━━━━━━━━━━━\n"
        f"📊 Карз − Остаток: *{_fmt_oplata(qolgan)}* сум\n"
        f"✅ Танланган: {n_sel} та поставчик\n\n"
        f"_Поставчикни танлаш/бекор қилиш учун тугмага босинг_"
    )

    # Bottom buttons
    buttons.append([
        InlineKeyboardButton(
            f"✅ Тасдиқлаш ({n_sel} та)",
            callback_data="opt_confirm"
        ),
        InlineKeyboardButton("❌ Бекор", callback_data="opt_cancel"),
    ])

    return summary, InlineKeyboardMarkup(buttons)


async def oplata_enter(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    Оплата жараёни бошланиши: adminга Excel фaйл юборишни сўрайди.
    bot.py дан чақирилади (OPLATA_FILE holatiga o'tish).
    """
    uid = update.effective_user.id
    if uid not in ADMIN_IDS:
        await update.message.reply_text("⛔ Рухсат йўқ.")
        return ConversationHandler.END

    ctx.user_data["oplata"] = {}
    await update.message.reply_text(
        "📤 *Оплата ёзиш*\n\n"
        "Фирма айланма ҳисоботи Excel фaйлини юборинг.\n"
        "Бот поставчиклар рўйхатини чиқаради.",
        parse_mode="Markdown",
    )
    return OPLATA_FILE


async def oplata_file_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    OPLATA_FILE: admin Excel faylni yuboradi → parse qilib поставчик рўйхатини чиқаради.
    Keyin карз миқдорини сўрайди.
    """
    uid = update.effective_user.id
    if uid not in ADMIN_IDS:
        return ConversationHandler.END

    msg = update.message
    if not msg.document:
        await msg.reply_text(
            "⚠️ Илтимос, Excel (.xlsx) фaйл юборинг.\n"
            "/bekor — бекор қилиш"
        )
        return OPLATA_FILE

    fname = msg.document.file_name or ""
    if not fname.lower().endswith((".xlsx", ".xls")):
        await msg.reply_text(
            "⚠️ Фақат Excel (.xlsx) файл қабул қилинади.\n"
            "/bekor — бекор қилиш"
        )
        return OPLATA_FILE

    wait = await msg.reply_text("⏳ Файл таҳлил қилинмоқда...")

    try:
        fobj = await ctx.bot.get_file(msg.document.file_id)
        xlsx_bytes = bytes(await fobj.download_as_bytearray())
        totals = await run_read(_parse_report_xlsx_totals, xlsx_bytes)
    except Exception as e:
        logger.error(f"[OPLATA] Файл ўқиш хато: {e}")
        await wait.edit_text(f"❌ Файл ўқишда хато: {e}")
        return OPLATA_FILE

    by_supplier = totals.get("by_supplier", {})
    if not by_supplier:
        await wait.edit_text(
            "⚠️ Файлда поставчик маълумоти топилмади.\n"
            "Тўғри Excel форматда экани текширинг."
        )
        return OPLATA_FILE

    # Поставчиклар рўйхатини index билан сақлаймиз
    sup_list = [
        {"name": name, "sotuv": vals.get("sotuv", 0.0), "ostatok": vals.get("ostatok", 0.0)}
        for name, vals in sorted(by_supplier.items(), key=lambda x: -x[1].get("ostatok", 0))
        if vals.get("sotuv", 0) or vals.get("ostatok", 0)
    ]

    ctx.user_data["oplata"] = {
        "suppliers": sup_list,
        "selected": set(range(len(sup_list))),  # Дастлаб ҳаммаси танланган
        "sotuv": totals.get("sotuv", 0.0),
        "ostatok": totals.get("ostatok", 0.0),
    }

    # Жами қисқача кўрсатиш
    lines = [f"  {i+1}. {s['name']}  (остаток: {_fmt_oplata(s['ostatok'])})" for i, s in enumerate(sup_list)]
    preview = "\n".join(lines[:20])
    if len(sup_list) > 20:
        preview += f"\n  ... ва яна {len(sup_list)-20} та"

    await wait.edit_text(
        f"✅ *{len(sup_list)} та поставчик топилди:*\n\n"
        f"{preview}\n\n"
        f"💳 Энди *карз миқдорини* (сумда) киритинг:\n"
        f"_Мисол: 10500000_",
        parse_mode="Markdown",
    )
    return OPLATA_KARZ


async def oplata_karz_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    OPLATA_KARZ: admin карз суммасини матн сифатида киритади.
    Поставчик танлаш тасдиқланган бўлиши керак (opt_confirm bosилган).
    Тасдиқланмаган бўлса — эслатма кўрсатади.
    Тасдиқланган бўлса: Excel фильтрлаш → гуруҳга юбориш.
    """
    from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
    uid = update.effective_user.id
    if uid not in ADMIN_IDS and not ctx.user_data.get("firm_upload_auth"):
        return ConversationHandler.END

    language = ctx.user_data.get("lang", "uz")
    is_admin = uid in ADMIN_IDS

    # Callback query update — update.message is None, faqat matn xabarlari qayta ishlanadi
    if not update.message:
        return OPLATA_KARZ

    txt = (update.message.text or "").strip()

    # Орқага тугмалари
    if txt in ("⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("oplata", None)
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    oplata = ctx.user_data.get("oplata", {})
    if not oplata:
        # Маълумот йўқ — менюга
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    if not oplata.get("confirmed"):
        await update.message.reply_text(
            "⚠️ Аввал поставчикларни белгилаб *Тасдиқлаш* тугмасини босинг.",
            parse_mode="Markdown",
        )
        return OPLATA_KARZ

    # Карз суммасини parse қилиш
    karz_str = txt.replace(" ", "").replace(",", "").replace(".", "")
    try:
        karz = float(karz_str)
        if karz <= 0:
            raise ValueError
    except ValueError:
        await update.message.reply_text(
            "⚠️ Нотўғри сумма. Рақам киритинг (масалан: 10500000)."
        )
        return OPLATA_KARZ

    # ── Маълумотларни олиш ────────────────────────────────────────────────
    sup_list          = oplata.get("suppliers", [])
    selected          = oplata.get("selected", set())
    firma_nomi        = oplata.get("firma_nomi", "")
    inn               = oplata.get("inn", "")
    shartnoma         = oplata.get("shartnoma", "")
    file_id           = oplata.get("file_id", "")
    file_name         = oplata.get("file_name", "hisobot.xlsx")
    firm_telegram_id  = oplata.get("firm_telegram_id", "")
    month_disp        = oplata.get("month_disp", "")
    lang              = oplata.get("language", language)

    chosen = [sup_list[i] for i in sorted(selected) if i < len(sup_list)]
    if not chosen:
        await update.message.reply_text("⚠️ Поставчик танланмаган.")
        return OPLATA_KARZ

    total_ostatok = sum(s["ostatok"] for s in chosen)
    total_sotuv   = sum(s["sotuv"]   for s in chosen)
    oplatа_summa  = karz - total_ostatok

    # ── Тўлиқ хисобот матни (биринчи хабар) ─────────────────────────────
    sup_lines = "\n".join(
        f"• {s['name']} — остаток: *{_fmt_oplata(s['ostatok'])}* сум"
        for s in chosen
    )
    total_sotuv_chosen = sum(s["sotuv"] for s in chosen)
    report_text = (
        f"📋 *ОПЛАТА ҲИСОБОТИ*\n"
        f"🏢 Фирма: *{firma_nomi}*\n"
        f"💳 Карз: *{_fmt_oplata(karz)}* сум\n"
        f"📦 Поставчиклар ({len(chosen)} та):\n"
        f"{sup_lines}\n"
        f"📦 Жами остаток: *{_fmt_oplata(total_ostatok)}* сум\n"
        f"📈 Жами продажа: *{_fmt_oplata(total_sotuv_chosen)}* сум\n"
        f"💰 *ОПЛАТА: {_fmt_oplata(_round_500k(oplatа_summa))} сум*"
    )

    # ── Қисқа хабар — лейбл оддий, қиймат bold (қалин) ──────────────────
    _opl_int = _fmt_oplata(_round_500k(oplatа_summa))
    _fn  = firma_nomi.replace("*", "").replace("_", "").replace("`", "")
    _inn = inn.replace("*", "").replace("_", "").replace("`", "")
    _dog = (shartnoma or "—").replace("*", "").replace("_", "").replace("`", "")
    short_text = (
        f"Фирма: {_fn}\n"
        f"Сумма: {_opl_int}\n"
        f"ИНН: {_inn}\n"
        f"Договор: {_dog}"
    )

    wait = await update.message.reply_text("⏳ Юборилмоқда...")

    # ── Excel файлни фильтрлаш (танланмаган поставчиклар ўчирилади) ──────
    sent_to_group = False
    try:
        selected_names = {s["name"] for s in chosen}
        fobj   = await ctx.bot.get_file(file_id)
        fbytes = bytes(await fobj.download_as_bytearray())
        filtered_bytes = await run_read(_filter_xlsx_by_suppliers, fbytes, selected_names)

        import io as _io
        filtered_doc = _io.BytesIO(filtered_bytes)
        filtered_doc.name = file_name or "hisobot.xlsx"

        # ── Гуруҳга юбориш (фақат PAYMENT_GROUP_ID ўрнатилган бўлса) ─────
        _sent_filtered_msg = None
        if PAYMENT_GROUP_ID:
            await ctx.bot.send_message(
                chat_id=PAYMENT_GROUP_ID,
                text=report_text,
                parse_mode="Markdown",
            )
            filtered_doc.seek(0)
            _sent_filtered_msg = await ctx.bot.send_document(
                chat_id=PAYMENT_GROUP_ID,
                document=filtered_doc,
                filename=file_name or "hisobot.xlsx",
                caption=f"📊 {firma_nomi} — {shartnoma or ''} | Оплата: {_fmt_oplata(_round_500k(oplatа_summa))} сум",
            )

        # ── Файл ва қисқа хабар юбориш ────────────────────────────────────
        # Агар PAYMENT_GROUP_ID ўрнатилган бўлса — фақат гуруҳга юборилди,
        # бошқа чатга юборилмайди (ноадмин профиллар ҳам шундай).
        # Агар PAYMENT_GROUP_ID йўқ бўлса — жорий чатга юборилади.
        _result_chat = PAYMENT_GROUP_ID if PAYMENT_GROUP_ID else update.effective_chat.id
        if not PAYMENT_GROUP_ID:
            # Гуруҳ йўқ — жорий чатга файл юборамиз
            filtered_doc.seek(0)
            _sent_filtered_msg = await ctx.bot.send_document(
                chat_id=update.effective_chat.id,
                document=filtered_doc,
                filename=file_name or "hisobot.xlsx",
                caption=f"📊 {firma_nomi} — {shartnoma or ''} | Оплата: {_fmt_oplata(_round_500k(oplatа_summa))} сум",
            )

        # ── Фильтрланган файл file_id ни "Firmalar" листига сақлаш ──────
        # (Фирма кейин рўйхатдан ўтганда ўша файлни олади)
        if _sent_filtered_msg and _sent_filtered_msg.document:
            try:
                _op_month = ctx.user_data.get("upload_month") or _prev_month_key()
                await run_write(
                    save_firma_file,
                    firma_nomi,
                    _sent_filtered_msg.document.file_id,
                    file_name or "hisobot.xlsx",
                    _op_month,
                    report_text,
                    f"📊 {firma_nomi} — {shartnoma or ''} | Оплата: {_fmt_oplata(_round_500k(oplatа_summa))} сум",
                )
            except Exception as _sf_e:
                logger.warning(f"[OPLATA] save_firma_file xato: {_sf_e}")
        # ── Қисқа хабар алоҳида ───────────────────────────────────────────
        await ctx.bot.send_message(
            chat_id=_result_chat,
            text=short_text,
        )
        sent_to_group = True

        # ── Фирмага фильтрланган файл юбориш ───────────────────────────
        if firm_telegram_id:
            try:
                # Янги BytesIO — seek() ишламаслиги мумкин
                firm_doc = _io.BytesIO(filtered_bytes)
                firm_doc.name = file_name or "hisobot.xlsx"
                # Фирмага: 1) ОПЛАТА ҲИСОБОТИ матни, 2) фильтрланган Excel
                await ctx.bot.send_message(
                    chat_id=int(firm_telegram_id),
                    text=report_text,
                    parse_mode="Markdown",
                )
                await ctx.bot.send_document(
                    chat_id=int(firm_telegram_id),
                    document=firm_doc,
                    filename=file_name or "hisobot.xlsx",
                    caption=f"📊 {firma_nomi} — {shartnoma or ''} | Оплата: {_fmt_oplata(_round_500k(oplatа_summa))} сум",
                )
            except Exception as _fe:
                logger.warning(f"[OPLATA] Фирмага юборишда хато: {_fe}")
    except Exception as _ge:
        logger.error(f"[OPLATA] Гуруҳга юборишда хато: {_ge}")

    # ── Adminга тасдиқ ────────────────────────────────────────────────────
    grp_line  = "✅ Чатга юборилди" if sent_to_group else "⚠️ Юборилмади (хато текширинг)"
    if PAYMENT_GROUP_ID and sent_to_group:
        grp_line = "✅ Гуруҳга ва чатга юборилди"
    firm_line = (f"✉️ Фирмага юборилди (ID: {firm_telegram_id})" if firm_telegram_id
                 else "ℹ️ Фирма Telegram ID топилмади — фирмага юборилмади")
    await wait.edit_text(
        f"{grp_line}\n{firm_line}",
        parse_mode="Markdown",
    )

    ctx.user_data.pop("oplata", None)

    await update.message.reply_text(
        "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
        reply_markup=firm_reports_keyboard(language, is_admin),
    )
    return FIRM_REPORTS_MENU


async def oplata_toggle_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    opt_t:<idx> callback — поставчикни танлайди/бекор қилади ва хабарни янгилайди.
    """
    query = update.callback_query
    await query.answer()

    uid = query.from_user.id
    if uid not in ADMIN_IDS and not ctx.user_data.get("firm_upload_auth"):
        return

    data = query.data or ""
    if not data.startswith("opt_t:"):
        return

    try:
        idx = int(data.split(":")[1])
    except (IndexError, ValueError):
        return

    oplata = ctx.user_data.get("oplata", {})
    sup_list = oplata.get("suppliers", [])
    selected: set = oplata.get("selected", set())
    karz = oplata.get("karz", 0.0)

    if idx < 0 or idx >= len(sup_list):
        return

    # Танлашни алмаштирамиз
    if idx in selected:
        selected.discard(idx)
    else:
        selected.add(idx)
    oplata["selected"] = selected
    ctx.user_data["oplata"] = oplata

    summary, kb = _build_oplata_keyboard(sup_list, selected, karz)
    try:
        await query.edit_message_text(
            summary,
            parse_mode="Markdown",
            reply_markup=kb,
        )
    except Exception as _e:
        logger.warning("oplata_toggle edit_message_text error: %s", _e)


async def oplata_confirm_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    opt_confirm callback — поставчиклар тасдиқланди, карз суммасини сўрайди.
    """
    query = update.callback_query
    await query.answer()

    uid = query.from_user.id
    if uid not in ADMIN_IDS and not ctx.user_data.get("firm_upload_auth"):
        return

    oplata = ctx.user_data.get("oplata", {})
    sup_list = oplata.get("suppliers", [])
    selected: set = oplata.get("selected", set())

    if not selected:
        await query.answer("⚠️ Ҳеч бир поставчик танланмаган!", show_alert=True)
        return

    chosen = [sup_list[i] for i in sorted(selected) if i < len(sup_list)]
    total_ostatok = sum(s["ostatok"] for s in chosen)

    lines = "\n".join(f"  • {s['name']} — {_fmt_oplata(s['ostatok'])} сум" for s in chosen)

    oplata["confirmed"] = True
    ctx.user_data["oplata"] = oplata

    try:
        await query.edit_message_text(
            f"✅ *{len(chosen)} та поставчик танланди*\n\n"
            f"{lines}\n\n"
            f"📦 Жами остаток: *{_fmt_oplata(total_ostatok)}* сум\n\n"
            f"💳 Энди *карз суммасини* (сумда) киритинг:\n"
            f"_Мисол: 10500000_",
            parse_mode="Markdown",
        )
    except Exception:
        pass


async def oplata_skip_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """opt_skip callback — оплата қадамини ўтказиб юборади."""
    query = update.callback_query
    await query.answer("Ўтказиб юборилди.")
    ctx.user_data.pop("oplata", None)
    try:
        await query.edit_message_text("⏭ Оплата ўтказиб юборилди.")
    except Exception:
        pass


async def oplata_cancel_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """opt_cancel / opt_new callback — жараённи бекор қилади."""
    query = update.callback_query
    await query.answer("Бекор қилинди.")
    ctx.user_data.pop("oplata", None)
    try:
        await query.edit_message_text("❌ Оплата ҳисоби бекор қилинди.")
    except Exception:
        pass


# ─── Admin: Firma qo'shish handlerlari ───────────────────────────────────────

async def firm_add_name_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_ADD_NAME holatida — admin yangi firma nomini yozadi.
    Nomni saqlab, @username so'rash uchun FIRM_ADD_USERNAME ga o'tadi.
    """
    from telegram import ReplyKeyboardMarkup as _RKM
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = (update.message.text or "").strip()
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    # Kontakt karta yuborilsa — firma nomi matn bo'lishi kerakligi haqida xabar
    if update.message.contact:
        await update.message.reply_text(
            "⚠️ Bu yerda *firma nomini* matn sifatida kiriting.\n"
            "(Kontakt kartani keyingi qadamda yuboring)"
            if language == "uz" else
            "⚠️ Здесь введите *название фирмы* текстом.\n"
            "(Контакт отправите на следующем шаге)",
            parse_mode="Markdown",
        )
        return FIRM_ADD_NAME

    if not txt:
        await update.message.reply_text(
            "❌ Firma nomini kiriting." if language == "uz" else "❌ Введите название фирмы."
        )
        return FIRM_ADD_NAME

    ctx.user_data["new_firma_nomi"] = txt
    import html as _html

    # Sheetdan mavjud shartnomalarni qidirish
    msg_wait = await update.message.reply_text(
        "⏳ Qidirilmoqda..." if language == "uz" else "⏳ Поиск..."
    )
    existing = await run_read(get_contracts_by_firma_nomi, txt)
    await msg_wait.delete()

    new_btn  = "➕ Yangi shartnoma" if language == "uz" else "➕ Новый договор"

    if existing:
        # Mavjud shartnomalar bor — ro'yxatini ko'rsat
        ctx.user_data["existing_contracts"] = existing
        buttons = []
        for c in existing:
            sh = c["shartnoma"] or ("(shartnoma yo'q)" if language == "uz" else "(без договора)")
            tid_mark = " ✅" if c["tid"] else " ⚠️"
            buttons.append([f"📄 {sh}{tid_mark}"])
        buttons.append([new_btn])
        buttons.append([back_txt])

        lines = []
        for c in existing:
            sh  = c["shartnoma"] or "—"
            tid = c["tid"]  or "—"
            ph  = c["phone"] or "—"
            lines.append(f"• <b>{sh}</b> | ID: {tid} | Tel: {ph}")
        contracts_txt = "\n".join(lines)

        await update.message.reply_text(
            f"🏢 <b>{_html.escape(txt)}</b> bo'yicha mavjud shartnomalar:\n\n"
            f"{contracts_txt}\n\n"
            "✅ — TelegramID ulangan\n"
            "⚠️ — TelegramID yo'q\n\n"
            "Qaysi shartnomaga vakil ulaysiz?"
            if language == "uz" else
            f"🏢 Существующие договора по <b>{_html.escape(txt)}</b>:\n\n"
            f"{contracts_txt}\n\n"
            "✅ — TelegramID подключён\n"
            "⚠️ — TelegramID не указан\n\n"
            "К какому договору привязать представителя?",
            parse_mode="HTML",
            reply_markup=_RKM(buttons, resize_keyboard=True),
        )
    else:
        # Yangi firma — shartnoma raqamini so'rash
        ctx.user_data.pop("existing_contracts", None)
        await update.message.reply_text(
            f"✅ Firma nomi: <b>{_html.escape(txt)}</b>\n\n"
            "📄 Shartnoma raqamini kiriting:\n"
            "<i>(Masalan: №69Ж yoki 3530)\n"
            "Shartnoma yo'q bo'lsa — «Yo'q» deb yozing</i>"
            if language == "uz" else
            f"✅ Название фирмы: <b>{_html.escape(txt)}</b>\n\n"
            "📄 Введите номер договора:\n"
            "<i>(Например: №69Ж или 3530)\n"
            "Если договора нет — напишите «Нет»</i>",
            parse_mode="HTML",
            reply_markup=_RKM([[back_txt]], resize_keyboard=True),
        )
    return FIRM_ADD_CONTRACT


async def firm_add_contract_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_ADD_CONTRACT holatida — admin shartnoma raqamini kiritadi.
    So'ngra vakil kontaktini so'rash uchun FIRM_ADD_USERNAME ga o'tadi.
    """
    from telegram import ReplyKeyboardMarkup as _RKM
    import html as _html
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"
    txt = (update.message.text or "").strip()

    new_btn  = "➕ Yangi shartnoma" if language == "uz" else "➕ Новый договор"
    existing = ctx.user_data.get("existing_contracts", [])

    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("new_firma_nomi", None)
        ctx.user_data.pop("existing_contracts", None)
        ctx.user_data.pop("awaiting_new_contract", None)
        from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    if update.message.contact:
        await update.message.reply_text(
            "⚠️ Bu yerda *shartnoma raqamini* matn sifatida kiriting."
            if language == "uz" else
            "⚠️ Здесь введите *номер договора* текстом.",
            parse_mode="Markdown",
        )
        return FIRM_ADD_CONTRACT

    if not txt:
        return FIRM_ADD_CONTRACT

    firma_nomi = ctx.user_data.get("new_firma_nomi", "")

    # ── "Yangi shartnoma" tugmasi bosildi ────────────────────────────────────
    if txt in (new_btn, "➕ Yangi shartnoma", "➕ Новый договор"):
        ctx.user_data["awaiting_new_contract"] = True
        await update.message.reply_text(
            "📄 Yangi shartnoma raqamini kiriting:\n"
            "<i>(Masalan: №69Ж yoki 3530)\n"
            "Shartnoma yo'q bo'lsa — «Yo'q» deb yozing</i>"
            if language == "uz" else
            "📄 Введите номер нового договора:\n"
            "<i>(Например: №69Ж или 3530)\n"
            "Если договора нет — напишите «Нет»</i>",
            parse_mode="HTML",
            reply_markup=_RKM([[back_txt]], resize_keyboard=True),
        )
        return FIRM_ADD_CONTRACT

    # ── Foydalanuvchi shartnoma raqamini yozdi yoki mavjud birini tanladi ────
    awaiting_new = ctx.user_data.pop("awaiting_new_contract", False)

    if awaiting_new:
        # Yangi shartnoma raqami kiritildi
        no_words = {"yo'q", "yoq", "нет", "net", "-", "—"}
        shartnoma = "" if txt.lower() in no_words else txt
        ctx.user_data.pop("existing_contracts", None)
    else:
        # Mavjud shartnomadan tanlandi — "📄 №69Ж ✅" kabi matndan raqamni ajratamiz
        clean = txt.lstrip("📄 ").rstrip(" ✅⚠️").strip()
        matched = None
        for c in existing:
            sh = c["shartnoma"] or ""
            sh_display = sh or ("(shartnoma yo'q)" if language == "uz" else "(без договора)")
            if clean in (sh, sh_display, f"📄 {sh_display} ✅", f"📄 {sh_display} ⚠️"):
                matched = c
                break
            if clean == sh_display or clean == sh:
                matched = c
                break
        if not matched:
            # Aniq mos kelmasa — matnni shartnoma sifatida qabul qilish
            shartnoma = clean
        else:
            shartnoma = matched["shartnoma"]
            # Mavjud qator indeksini va qaysi sheetdan ekanini saqlash
            ctx.user_data["existing_row_idx"]  = matched["_row_idx"]
            ctx.user_data["existing_row_sheet"] = matched.get("_sheet", "pharmacy")
        ctx.user_data.pop("existing_contracts", None)

    ctx.user_data["new_shartnoma"] = shartnoma

    shartnoma_txt = (
        f"📄 Shartnoma: <b>{_html.escape(shartnoma)}</b>\n\n"
        if shartnoma else
        "📄 Shartnoma: <i>ko'rsatilmagan</i>\n\n"
    ) if language == "uz" else (
        f"📄 Договор: <b>{_html.escape(shartnoma)}</b>\n\n"
        if shartnoma else
        "📄 Договор: <i>не указан</i>\n\n"
    )

    from telegram import KeyboardButton
    kb = _RKM(
        [[KeyboardButton(
            "📱 Kontaktni yuborish" if language == "uz" else "📱 Отправить контакт",
            request_contact=True
        )],
         [back_txt]],
        resize_keyboard=True,
    )
    await update.message.reply_text(
        f"✅ Firma: <b>{_html.escape(firma_nomi)}</b>\n"
        f"{shartnoma_txt}"
        "👤 Endi vakil kontaktini yuboring yoki <b>@username</b> kiriting:"
        if language == "uz" else
        f"✅ Фирма: <b>{_html.escape(firma_nomi)}</b>\n"
        f"{shartnoma_txt}"
        "👤 Теперь отправьте контакт представителя или введите <b>@username</b>:",
        parse_mode="HTML",
        reply_markup=kb,
    )
    return FIRM_ADD_USERNAME


async def firm_add_username_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    FIRM_ADD_USERNAME holatida — admin firma vakili ma'lumotini yuboradi.
    Ikkita variant qabul qilinadi:
      1. Kontakt karta (filters.CONTACT) — telefon va TelegramID olinadi
      2. Matn (@username yoki username matn sifatida)
    Firmalar varag'iga yangi qator qo'shib, menyuga qaytadi.
    """
    import html as _html
    from bot import firm_reports_keyboard, FIRM_REPORTS_MENU
    language = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS
    back_txt = "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"
    txt = (update.message.text or "").strip()

    # Orqaga
    if txt in (back_txt, "⬅️ Orqaga", "⬅️ Назад"):
        ctx.user_data.pop("new_firma_nomi", None)
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    firma_nomi       = ctx.user_data.pop("new_firma_nomi",      "").strip()
    shartnoma        = ctx.user_data.pop("new_shartnoma",       "").strip()
    existing_row_idx = ctx.user_data.pop("existing_row_idx",   None)
    existing_row_sh  = ctx.user_data.pop("existing_row_sheet", "pharmacy")

    # Agar firma nomi yo'q bo'lsa (bot redeploydan keyin user_data yo'qolgan)
    if not firma_nomi:
        await update.message.reply_text(
            "⚠️ Sessiya tugadi. Iltimos, qaytadan bosing."
            if language == "uz" else
            "⚠️ Сессия истекла. Пожалуйста, начните заново.",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    msg = await update.message.reply_text(
        "⏳ Saqlanmoqda..." if language == "uz" else "⏳ Сохраняется..."
    )

    # ── 1-variant: kontakt karta ──────────────────────────────────────────────
    contact = update.message.contact
    if contact:
        phone     = contact.phone_number or ""
        tid       = contact.user_id        # None bo'lishi mumkin
        full_name = (
            f"{contact.first_name or ''} {contact.last_name or ''}".strip() or phone
        )
        # Mavjud qator tanlangan bo'lsa — FAQAT shu qatorga yozamiz
        if existing_row_idx:
            ok = await run_write(save_firma_telegram_id_by_row,
                                 existing_row_idx, tid or 0, existing_row_sh, phone)
            # PHARMACY_SHEET_ID Firmalar ga ham auth uchun yangilaymiz
            if ok:
                await run_write(save_new_firma, firma_nomi, "", phone, tid, shartnoma)
                # To'lovlar: shu firma+shartnoma qatori yangilanadi, yo'q bo'lsa oxiriga qo'shiladi
                await run_write(upsert_firma_to_tolovlar, firma_nomi, shartnoma, phone, tid)
        else:
            # Yangi firma — To'lovlar dagi barcha mos qatorlarga yozish mumkin
            ok = await run_write(save_new_firma, firma_nomi, "", phone, tid, shartnoma)
            if ok:
                # To'lovlar: bor bo'lsa yangilanadi, yo'q bo'lsa ENG OXIRIGA qo'shiladi
                await run_write(upsert_firma_to_tolovlar, firma_nomi, shartnoma, phone, tid)

        if ok:
            if tid:
                tid_note = (
                    f"\n🆔 TelegramID: <b>{tid}</b>\n✅ Hisobot avtomatik yuboriladi!"
                    if language == "uz" else
                    f"\n🆔 TelegramID: <b>{tid}</b>\n✅ Отчёт будет отправлен автоматически!"
                )
            else:
                tid_note = (
                    "\n📞 TelegramID yo'q — hisobot so'ralganda telefon orqali aniqlanadi."
                    if language == "uz" else
                    "\n📞 TelegramID нет — будет определён по телефону при запросе отчёта."
                )
            sh_note = f"\n📄 Shartnoma: <b>{_html.escape(shartnoma)}</b>" if shartnoma else ""
            await msg.edit_text(
                f"✅ <b>{_html.escape(firma_nomi)}</b> — saqlandi!\n\n"
                f"👤 <b>{_html.escape(full_name)}</b>\n"
                f"📱 {_html.escape(phone)}"
                f"{sh_note}"
                f"{tid_note}"
                if language == "uz" else
                f"✅ <b>{_html.escape(firma_nomi)}</b> — сохранена!\n\n"
                f"👤 <b>{_html.escape(full_name)}</b>\n"
                f"📱 {_html.escape(phone)}"
                f"{sh_note}"
                f"{tid_note}",
                parse_mode="HTML",
            )
        else:
            await msg.edit_text(
                "❌ Saqlashda xato. Qayta urinib ko'ring."
                if language == "uz" else
                "❌ Ошибка сохранения. Попробуйте ещё раз."
            )
        await update.message.reply_text(
            "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
            reply_markup=firm_reports_keyboard(language, is_admin),
        )
        return FIRM_REPORTS_MENU

    # ── 2-variant: matn (@username) ───────────────────────────────────────────
    username = _norm_username(txt)
    if not username:
        await msg.delete()
        await update.message.reply_text(
            "❌ Noto'g'ri username. Masalan: @sardormed\n\n"
            "Yoki firma vakilining kontakt kartasini yuboring."
            if language == "uz" else
            "❌ Неверный username. Например: @sardormed\n\n"
            "Или отправьте контактную карточку представителя."
        )
        ctx.user_data["new_firma_nomi"] = firma_nomi
        return FIRM_ADD_USERNAME

    ok = await run_write(save_new_firma, firma_nomi, username, shartnoma=shartnoma)
    if ok:
        await run_write(upsert_firma_to_tolovlar, firma_nomi, shartnoma)
        await msg.edit_text(
            f"✅ <b>{_html.escape(firma_nomi)}</b> — qo'shildi!\n\n"
            f"👤 Telegram: <b>@{_html.escape(username)}</b>\n\n"
            "ℹ️ Firma vakili 'Hisobot olish' bosganida username orqali aniqlanadi."
            if language == "uz" else
            f"✅ <b>{_html.escape(firma_nomi)}</b> — добавлена!\n\n"
            f"👤 Telegram: <b>@{_html.escape(username)}</b>\n\n"
            "ℹ️ Представитель будет определён по username при запросе отчёта.",
            parse_mode="HTML",
        )
    else:
        await msg.edit_text(
            "❌ Saqlashda xato. Qayta urinib ko'ring."
            if language == "uz" else
            "❌ Ошибка сохранения. Попробуйте ещё раз."
        )

    await update.message.reply_text(
        "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
        reply_markup=firm_reports_keyboard(language, is_admin),
    )
    return FIRM_REPORTS_MENU


# ─── Оплата callback handlers (ConversationHandler'dan tashqarida) ────────────

def get_oplata_callback_handlers():
    """
    bot.py da Application'ga qo'shiladigan оплата callback handler'lari.
    ConversationHandler'dan tashqarida ishlaydi (faqat callback_data bo'yicha).
    """
    from telegram.ext import CallbackQueryHandler
    return [
        CallbackQueryHandler(oplata_toggle_callback,  pattern=r"^opt_t:\d+$"),
        CallbackQueryHandler(oplata_confirm_callback, pattern=r"^opt_confirm$"),
        CallbackQueryHandler(oplata_cancel_callback,  pattern=r"^opt_cancel$"),
        CallbackQueryHandler(oplata_cancel_callback,  pattern=r"^opt_new$"),
        CallbackQueryHandler(oplata_skip_callback,    pattern=r"^opt_skip$"),
    ]


# ─── States ───────────────────────────────────────────────────────────────────

def get_sal_states():
    return {
        SAL_WAIT_ZIP: [
            MessageHandler(filters.Document.ALL, sal_receive_zip),
            MessageHandler(filters.TEXT & ~filters.COMMAND, sal_cancel),
        ],
        PAYMENTS_MENU: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, payments_menu_handler),
        ],
        PAYMENTS_PASSWORD: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, payments_password_handler),
        ],
        SALARY_PHONE_WAIT: [
            MessageHandler(filters.CONTACT, salary_phone_handler),
            MessageHandler(filters.TEXT & ~filters.COMMAND, salary_phone_handler),
        ],
        FIRM_UPLOAD_MONTH_PICK: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_upload_month_pick_handler),
        ],
        FIRM_WAIT_ZIP: [
            MessageHandler(filters.Document.ALL, firm_receive_zip),
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_zip_cancel),
        ],
        FIRM_GET_MONTH_PICK: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_get_month_pick_handler),
        ],
        ADMIN_FIRM_LOOKUP: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, admin_firm_lookup_handler),
        ],
        FIRM_REPORT_WAIT: [
            MessageHandler(filters.Document.ALL, firm_report_receive_file),
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_report_receive_file),
        ],
        FIRM_MONTH_SELECT: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_month_select_handler),
        ],
        FIRM_CONTRACT_SELECT: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_contract_select_handler),
        ],
        FIRM_PHONE_WAIT: [
            MessageHandler(filters.CONTACT, firm_phone_wait_handler),
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_phone_wait_handler),
        ],
        FIRM_SUPPLIER_CONTRACT_SELECT: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_supplier_contract_select_handler),
        ],
        FIRMA_TID_SELECT: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, firma_tid_select_handler),
        ],
        FIRMA_PHONE_CONTRACT_SELECT: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, firma_phone_contract_select_handler),
        ],
        FIRM_ADD_NAME: [
            MessageHandler(filters.CONTACT, firm_add_name_handler),
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_add_name_handler),
        ],
        FIRM_ADD_CONTRACT: [
            MessageHandler(filters.CONTACT, firm_add_contract_handler),
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_add_contract_handler),
        ],
        FIRM_ADD_USERNAME: [
            MessageHandler(filters.CONTACT, firm_add_username_handler),
            MessageHandler(filters.TEXT & ~filters.COMMAND, firm_add_username_handler),
        ],
        OPLATA_KARZ: [
            # Callback handlers — ConversationHandler ичида ҳам ишлаши учун
            CallbackQueryHandler(oplata_toggle_callback,  pattern=r"^opt_t:\d+$"),
            CallbackQueryHandler(oplata_confirm_callback, pattern=r"^opt_confirm$"),
            CallbackQueryHandler(oplata_skip_callback,    pattern=r"^opt_skip$"),
            CallbackQueryHandler(oplata_cancel_callback,  pattern=r"^opt_cancel$"),
            CallbackQueryHandler(oplata_cancel_callback,  pattern=r"^opt_new$"),
            MessageHandler(filters.TEXT & ~filters.COMMAND, oplata_karz_handler),
        ],
        ADMIN_FIRM_REPORT_SEARCH: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, admin_firm_report_search_handler),
        ],
        ADMIN_FIRM_REPORT_CONTRACT: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, admin_firm_report_contract_handler),
        ],
        APPEAL_MENU: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_menu_handler),
        ],
        APPEAL_PASSWORD_STATE: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_password_handler),
        ],
        APPEAL_FIRM_TARGET: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_firm_target_handler),
        ],
        APPEAL_DORIXONA_TARGET: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_dorixona_target_handler),
        ],
        APPEAL_FIRM_NAMES: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_firm_names_handler),
        ],
        APPEAL_DORIXONA_NAMES: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_dorixona_names_handler),
        ],
        APPEAL_KOORD_CONFIRM: [
            CallbackQueryHandler(appeal_koord_confirm_callback, pattern="^koord_confirm:"),
        ],
        APPEAL_FIRM_MSG: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_firm_msg_handler),
        ],
        APPEAL_DORIXONA_MSG: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_dorixona_msg_handler),
        ],
        DORIXONA_ADD_STEP: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, dorixona_add_step_handler),
            MessageHandler(filters.LOCATION, dorixona_add_step_handler),
            MessageHandler(filters.CONTACT, dorixona_add_step_handler),
        ],
        DORIXONA_EDIT_SELECT: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, dorixona_edit_select_handler),
        ],
        DORIXONA_EDIT_FIELD: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, dorixona_edit_field_handler),
        ],
        DORIXONA_EDIT_VALUE: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, dorixona_edit_value_handler),
            MessageHandler(filters.LOCATION, dorixona_edit_value_handler),
            MessageHandler(filters.CONTACT, dorixona_edit_value_handler),
        ],
        DORIXONA_KANAL_STEP: [
            MessageHandler(filters.TEXT & ~filters.COMMAND, dorixona_kanal_send_handler),
        ],
        # 📦 Skladga vozvrat / 🔄 Peremeshenie (vozvrat_handlers.py)
        **_get_vozvrat_states(),
    }


def _get_vozvrat_states():
    from vozvrat_handlers import get_vozvrat_states
    return get_vozvrat_states()


# ═══════════════════════════════════════════════════════════════════════════════
# DORIXONA QO'SHISH — Admin yangi filial qo'shish oqimi
# ═══════════════════════════════════════════════════════════════════════════════

# Hudud: o'zbek nomi → (UZ to'liq, RU to'liq)
_HUDUD_MAP = {
    # Toshkent shahri tumanlari
    "yunusobod":       ("Yunusobod tumani",          "Юнусабадский район"),
    "chilonzor":       ("Chilonzor tumani",           "Чиланзарский район"),
    "mirobod":         ("Mirobod tumani",             "Мирабадский район"),
    "mirzo ulugbek":   ("Mirzo Ulug'bek tumani",      "Мирзо-Улугбекский район"),
    "mirzo ulug'bek":  ("Mirzo Ulug'bek tumani",      "Мирзо-Улугбекский район"),
    "shayxontohur":    ("Shayxontohur tumani",        "Шайхантахурский район"),
    "olmazor":         ("Olmazor tumani",             "Алмазарский район"),
    "uchtepa":         ("Uchtepa tumani",             "Учтепинский район"),
    "yakkasaroy":      ("Yakkasaroy tumani",          "Яккасарайский район"),
    "bektemir":        ("Bektemir tumani",            "Бектемирский район"),
    "sergeli":         ("Sergeli tumani",             "Сергелийский район"),
    # Viloyatlar va shaharlar
    "toshkent":        ("Toshkent shahri",            "г. Ташкент"),
    "toshkent viloyati":("Toshkent viloyati",         "Ташкентская область"),
    "samarqand":       ("Samarqand",                  "Самарканд"),
    "buxoro":          ("Buxoro",                     "Бухара"),
    "namangan":        ("Namangan",                   "Наманган"),
    "andijon":         ("Andijon",                    "Андижан"),
    "fargona":         ("Farg'ona",                   "Фергана"),
    "farg'ona":        ("Farg'ona",                   "Фергана"),
    "qashqadaryo":     ("Qashqadaryo",                "Кашкадарья"),
    "surxondaryo":     ("Surxondaryo",                "Сурхандарья"),
    "navoiy":          ("Navoiy",                     "Навои"),
    "xorazm":          ("Xorazm",                     "Хорезм"),
    "sirdaryo":        ("Sirdaryo",                   "Сырдарья"),
    "jizzax":          ("Jizzax",                     "Джизак"),
    "qoraqalpog'iston":("Qoraqalpog'iston",           "Каракалпакстан"),
    "nukus":           ("Nukus",                      "Нукус"),
}

def _translate_uz_to_ru(text: str) -> str:
    """O'zbek matnini rus tiliga tarjima qiladi (deep-translator orqali).
    Xato bo'lsa asl matni qaytaradi."""
    if not text or not text.strip():
        return text
    try:
        from deep_translator import GoogleTranslator
        result = GoogleTranslator(source="uz", target="ru").translate(text.strip())
        logger.debug(f"[TRANSLATE] '{text[:40]}' → '{result[:40] if result else ''}'")
        return result or text
    except Exception as e:
        logger.warning(f"[TRANSLATE] Xato: {e} | matn: '{text[:40]}'")
        return text


def _hudud_translate(raw: str):
    """Hudud matnini normallashtiradi va RU ekvivalentini qaytaradi.
    Qaytaradi: (hudud_uz, hudud_ru)"""
    key = raw.strip().lower().replace("tumani", "").replace("shahri", "").replace("viloyati", "").strip()
    # Avval kalit so'z bilan qidirish
    for k, (uz, ru) in _HUDUD_MAP.items():
        if k in key or key in k:
            return uz, ru
    # Topilmasa — xom qiymatni ikki tomonga ham qaytarish
    return raw.strip(), raw.strip()


# Maydonlar: (kalit, sarlavha, savol)
DORIXONA_ADD_FIELDS = [
    ("filial_no",        "Filial №",           "Filial raqamini kiriting (masalan: 42):"),
    ("nomi",             "Nomi",               "Dorixona nomini kiriting:"),
    ("hudud",            "Hudud",              "Hududni kiriting (masalan: Yunusobod):"),
    ("manzil",           "Manzil",             "Manzilni kiriting (o'zbek tilida):"),
    ("orientir",         "Orientir",           "Mo'ljalni kiriting:"),
    ("telefon",          "Telefon",            "Telefon raqamini kiriting:"),
    ("lokatsiya",        "Lokatsiya",          "📍 Dorixonaning joylashuvini yuboring (pastdagi tugmani bosing):"),
    ("koordinator_tid",  "Koordinator",    "👤 Koordinator kontaktini yuboring (telefon + TG ID avtomatik olinadi).\nYoki faqat TG ID kiriting:"),
    ("mudir_tid",        "Zav.apteka",     "👤 Zav.apteka kontaktini yuboring (telefon + TG ID avtomatik olinadi).\nYoki faqat TG ID kiriting:"),
]

_DEFAULT_ISH_VAQTI = "08:00–00:00"

# Google Sheets ustun sarlavhalari (asl format: UZ va RU alohida)
DORIXONA_WS_NAME = "Sheet1"
DORIXONA_WS_HEADERS = [
    "Filial №", "Nomi (UZ)", "Nomi (RU)",
    "Hudud (UZ)", "Hudud (RU)",
    "Manzil (UZ)", "Manzil (RU)",
    "Orientir (UZ)", "Orientir (RU)",
    "Ish vaqti (UZ)", "Ish vaqti (RU)",
    "Telefon", "Latitude", "Longitude",
    "Koordinator ismi", "Koordinator tel", "Koordinator Telegram ID",
    "Dorixona mudiri tel", "Zav.apteka Telegram ID",
]


_KOORDINATORLAR_WS = "Координаторлар"


def _lookup_koordinator_name(phone: str) -> str:
    """'Координаторлар' listidan telefon raqami bo'yicha ism topadi.
    Ustunlar: A=Ismi, B=Raqami. Topilmasa bo'sh satr qaytaradi."""
    if not phone:
        return ""
    try:
        client = _get_client()
        sh = client.open_by_key(PHARMACY_SHEET_ID)
        ws = sh.worksheet(_KOORDINATORLAR_WS)
        records = ws.get_all_values()
        # Qidirish: B ustunidagi raqamni solishtirish (raqamlardagi bo'shliq/+ farqi)
        norm = lambda p: "".join(c for c in p if c.isdigit())
        target = norm(phone)
        for row in records[1:]:  # 1-qator sarlavha
            if len(row) >= 2:
                if norm(row[1]) == target:
                    return row[0].strip()
        return ""
    except Exception as e:
        logger.warning(f"[KOORDINATOR LOOKUP] Xato: {e}")
        return ""


def _reset_filial_cache():
    """bot.load_df() keshini tozalaydi — qo'shilgan/tahrirlangan filial qidiruvda darhol ko'rinsin."""
    try:
        from bot import _DF_CACHE
        _DF_CACHE["df"] = None
    except Exception:
        pass


def _save_dorixona_to_sheet(data: dict) -> bool:
    """Yangi dorixona ma'lumotlarini PHARMACY_SHEET_ID → Sheet1 ga yozadi."""
    try:
        client = _get_client()
        sh = client.open_by_key(PHARMACY_SHEET_ID)
        ws = sh.worksheet(DORIXONA_WS_NAME)

        # Hudud: avtomatik RU tarjimasi
        hudud_uz, hudud_ru = _hudud_translate(data.get("hudud", ""))

        # Koordinator ismi: Координаторлар listidan avtomatik topish
        # Barcha mavjud spreadsheet larda qidiradi
        koord_tel = data.get("koordinator_tel", "")
        koord_ismi = ""
        norm = lambda p: "".join(c for c in p if c.isdigit())
        target = norm(koord_tel)
        _all_sheet_ids = [sid for sid in [PHARMACY_SHEET_ID, SALARY_SHEET_ID, SHEETS_ID, FIRMS_SHEET_ID] if sid]
        for _sid in _all_sheet_ids:
            try:
                _ksh = client.open_by_key(_sid)
                _kws = _ksh.worksheet(_KOORDINATORLAR_WS)
                _krecords = _kws.get_all_values()
                for row_ in _krecords[1:]:
                    if len(row_) >= 2 and norm(row_[1]) == target:
                        koord_ismi = row_[0].strip()
                        break
                if koord_ismi:
                    break
            except Exception as e:
                logger.debug(f"[KOORDINATOR] {_sid}: {e}")
        logger.info(f"[KOORDINATOR LOOKUP] tel={koord_tel} → ismi={koord_ismi!r}")

        # Ustun nomlari bo'yicha lug'at — tartib farqiga chidamli
        row_dict = {
            "Filial №":               data.get("filial_no", ""),
            "Nomi (UZ)":              data.get("nomi", ""),
            "Nomi (RU)":              data.get("nomi", ""),
            "Hudud (UZ)":             hudud_uz,
            "Hudud (RU)":             hudud_ru,
            "Manzil (UZ)":            data.get("manzil", ""),
            "Manzil (RU)":            _translate_uz_to_ru(data.get("manzil", "")),
            "Orientir (UZ)":          data.get("orientir", ""),
            "Orientir (RU)":          _translate_uz_to_ru(data.get("orientir", "")),
            "Ish vaqti (UZ)":         _DEFAULT_ISH_VAQTI,
            "Ish vaqti (RU)":         _DEFAULT_ISH_VAQTI,
            "Telefon":                data.get("telefon", ""),
            "Latitude":               data.get("latitude", ""),
            "Longitude":              data.get("longitude", ""),
            "Koordinator ismi":       koord_ismi,
            "Koordinator tel":        koord_tel,
            "Koordinator Telegram ID": data.get("koordinator_tid", ""),
            "Dorixona mudiri tel":    data.get("mudir_tel", ""),
            "Zav.apteka Telegram ID": data.get("mudir_tid", ""),
        }
        # Haqiqiy sarlavhalarni o'qib, ustun tartibini aniqlash
        actual_headers = ws.row_values(1)
        if not actual_headers:
            # Sarlavha yo'q — avval header qo'shamiz
            ws.append_row(DORIXONA_WS_HEADERS)
            actual_headers = list(DORIXONA_WS_HEADERS)
        else:
            # Yetishmayotgan ustunlarni oxiriga qo'shish
            missing = [h for h in DORIXONA_WS_HEADERS if h not in actual_headers]
            if missing:
                extended = actual_headers + missing
                # 1-qatorni to'liq yangilash
                ws.update("1:1", [extended])
                actual_headers = extended
                logger.info(f"[DORIXONA] Yetishmayotgan ustunlar qo'shildi: {missing}")
        # Haqiqiy sarlavhalarga mos kelgan qiymatlar ro'yxatini tuzish
        row = [str(row_dict.get(h, "")) for h in actual_headers]
        ws.append_row(row)
        logger.info(f"[DORIXONA] Yangi filial saqlandi: {data.get('nomi','')}")
        _reset_filial_cache()
        return True
    except Exception as e:
        logger.error(f"[DORIXONA] Saqlash xato: {e}")
        return False


def _dorixona_progress_text(step: int) -> str:
    """Qaysi qadamda ekanini ko'rsatuvchi progress satri."""
    total = len(DORIXONA_ADD_FIELDS)
    filled = "▓" * step + "░" * (total - step)
    return f"[{filled}] {step}/{total}"


async def dorixona_add_start(update, ctx):
    """
    'Dorixona qo'shish' tugmasidan chaqiriladi.
    Faqat adminlarga ruxsat — birinchi savolni beradi.
    """
    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text("❌ Ruxsat yo'q.")
        return

    ctx.user_data["dorixona_add_step"] = 0
    ctx.user_data["dorixona_add_data"] = {}

    from telegram import ReplyKeyboardMarkup
    cancel_kb = ReplyKeyboardMarkup([["❌ Bekor qilish"]], resize_keyboard=True)
    field = DORIXONA_ADD_FIELDS[0]
    await update.message.reply_text(
        f"➕ *Yangi dorixona qo'shish*\n\n"
        f"{_dorixona_progress_text(0)}\n\n"
        f"📌 *{field[1]}*\n{field[2]}",
        parse_mode="Markdown",
        reply_markup=cancel_kb,
    )
    return DORIXONA_ADD_STEP


async def dorixona_add_step_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Har bir qadam uchun javobni qabul qiladi va keyingi savolni beradi.
    'lokatsiya' maydoni uchun Telegram Location xabari qabul qilinadi."""
    from telegram import ReplyKeyboardMarkup, ReplyKeyboardRemove, KeyboardButton

    # Kontakt yuborilsa — telefon va TID ajratib olinadi
    _contact_phone = None
    _contact_tid = None
    if update.message.contact:
        _p = update.message.contact.phone_number or ""
        if _p and not _p.startswith("+"):
            _p = "+" + _p
        _contact_phone = _p
        if update.message.contact.user_id:
            _contact_tid = str(update.message.contact.user_id)
        # TID maydonlarida kontakt yuborilsa — TID ni txt qilamiz
        step = ctx.user_data.get("dorixona_add_step", 0)
        if step < len(DORIXONA_ADD_FIELDS):
            _fk = DORIXONA_ADD_FIELDS[step][0]
            if _fk in ("koordinator_tid", "mudir_tid") and _contact_tid:
                txt = _contact_tid
            else:
                txt = _contact_phone
        else:
            txt = _contact_phone
    else:
        txt = (update.message.text or "").strip()

    if txt == "❌ Bekor qilish":
        ctx.user_data.pop("dorixona_add_step", None)
        ctx.user_data.pop("dorixona_add_data", None)
        from bot import main_keyboard, MENU
        lang = ctx.user_data.get("lang", "uz")
        is_admin = update.effective_user.id in ADMIN_IDS
        await update.message.reply_text(
            "❌ Bekor qilindi.",
            reply_markup=main_keyboard(lang, is_admin),
        )
        return MENU

    step = ctx.user_data.get("dorixona_add_step", 0)
    data = ctx.user_data.get("dorixona_add_data", {})
    total = len(DORIXONA_ADD_FIELDS)
    _skip = (txt == "⏭ Keyingisi")

    # Joriy maydonni saqlash
    field_key = DORIXONA_ADD_FIELDS[step][0]

    if field_key == "lokatsiya" and not _skip:
        # Telegram Location xabarini kutamiz
        loc = update.message.location
        if not loc:
            # Matn yuborildi, lokatsiya emas — qayta so'raymiz
            loc_kb = ReplyKeyboardMarkup(
                [[KeyboardButton("📍 Lokatsiyani yuborish", request_location=True)],
                 ["⏭ Keyingisi", "❌ Bekor qilish"]],
                resize_keyboard=True,
            )
            await update.message.reply_text(
                "⚠️ Iltimos, *📍 Lokatsiyani yuborish* tugmasini bosib joylashuvni yuboring:\n"
                "(Ma'lumot bo'lmasa ⏭ Keyingisi ni bosing)",
                parse_mode="Markdown",
                reply_markup=loc_kb,
            )
            return DORIXONA_ADD_STEP
        data["latitude"] = str(loc.latitude)
        data["longitude"] = str(loc.longitude)
    elif not _skip:
        if field_key in ("koordinator_tid", "mudir_tid"):
            _err = _validate_tid_input(txt, from_contact_without_id=bool(update.message.contact and not _contact_tid))
            if _err:
                await update.message.reply_text(_err, parse_mode="Markdown")
                return DORIXONA_ADD_STEP
        data[field_key] = txt
        # Kontakt yuborilganda telefon raqamini ham saqlash
        if _contact_phone and field_key == "koordinator_tid":
            data["koordinator_tel"] = _contact_phone
        elif _contact_phone and field_key == "mudir_tid":
            data["mudir_tel"] = _contact_phone
    # _skip bo'lsa — maydon bo'sh qoladi (data ga yozilmaydi)

    ctx.user_data["dorixona_add_data"] = data
    next_step = step + 1

    if next_step >= total:
        # Barcha maydonlar to'ldirildi — saqlash
        ok = await run_write(_save_dorixona_to_sheet, data)
        from bot import main_keyboard, MENU
        lang = ctx.user_data.get("lang", "uz")
        is_admin = update.effective_user.id in ADMIN_IDS

        # Xulosa xabari
        summary_lines = [f"✅ *Yangi dorixona qo'shildi!*\n"]
        for fkey, flabel, _ in DORIXONA_ADD_FIELDS:
            if fkey == "lokatsiya":
                lat = data.get("latitude", "—")
                lng = data.get("longitude", "—")
                summary_lines.append(f"*{flabel}:* {lat}, {lng}")
            else:
                val = data.get(fkey, "—")
                summary_lines.append(f"*{flabel}:* {val}")
        summary = "\n".join(summary_lines)

        if not ok:
            summary += "\n\n⚠️ Google Sheets ga saqlashda xato yuz berdi!"

        ctx.user_data.pop("dorixona_add_step", None)
        ctx.user_data.pop("dorixona_add_data", None)

        await update.message.reply_text(
            summary,
            parse_mode="Markdown",
            reply_markup=main_keyboard(lang, is_admin),
        )
        if ok:
            for _k in ("mudir_tid", "koordinator_tid"):
                if data.get(_k):
                    _warn = await _tid_reach_warning(ctx.bot, data[_k])
                    if _warn:
                        _who = "Zav.apteka" if _k == "mudir_tid" else "Koordinator"
                        await update.message.reply_text(f"👤 {_who}: {_warn}", parse_mode="Markdown")
        return MENU

    # Keyingi savol
    ctx.user_data["dorixona_add_step"] = next_step
    next_field = DORIXONA_ADD_FIELDS[next_step]

    # Klaviatura: maydon turiga qarab
    if next_field[0] == "lokatsiya":
        reply_kb = ReplyKeyboardMarkup(
            [[KeyboardButton("📍 Lokatsiyani yuborish", request_location=True)],
             ["⏭ Keyingisi", "❌ Bekor qilish"]],
            resize_keyboard=True,
        )
    else:
        reply_kb = ReplyKeyboardMarkup(
            [["⏭ Keyingisi", "❌ Bekor qilish"]],
            resize_keyboard=True,
        )

    await update.message.reply_text(
        f"{_dorixona_progress_text(next_step)}\n\n"
        f"📌 *{next_field[1]}*\n{next_field[2]}",
        parse_mode="Markdown",
        reply_markup=reply_kb,
    )
    return DORIXONA_ADD_STEP


# ─── Dorixona tahrirlash (edit) oqimi ─────────────────────────────────────────

# Maydon kaliti → Google Sheets ustun nomi(lari)
_DORIXONA_COL_MAP = {
    "filial_no":        ["Filial №"],
    "nomi":             ["Nomi (UZ)", "Nomi (RU)"],
    "hudud":            ["Hudud (UZ)", "Hudud (RU)"],
    "manzil":           ["Manzil (UZ)", "Manzil (RU)"],
    "orientir":         ["Orientir (UZ)", "Orientir (RU)"],
    "ish_vaqti":        ["Ish vaqti (UZ)", "Ish vaqti (RU)"],
    "telefon":          ["Telefon"],
    "lokatsiya":        ["Latitude", "Longitude"],   # 2 ta ustun; qiymat (lat, lng)
    "latitude":         ["Latitude"],
    "longitude":        ["Longitude"],
    "koordinator_ismi": ["Koordinator ismi"],
    "koordinator_tel":  ["Koordinator tel"],
    "koordinator_tid":  ["Koordinator Telegram ID"],
    "mudir_tel":        ["Dorixona mudiri tel"],
    "mudir_tid":        ["Zav.apteka Telegram ID"],
}

# Joriy qiymatni ko'rsatish uchun: maydon kaliti → asosiy ustun nomi
_DORIXONA_DISPLAY_COL = {
    "filial_no":        "Filial №",
    "nomi":             "Nomi (UZ)",
    "hudud":            "Hudud (UZ)",
    "manzil":           "Manzil (UZ)",
    "orientir":         "Orientir (UZ)",
    "ish_vaqti":        "Ish vaqti (UZ)",
    "telefon":          "Telefon",
    "lokatsiya":        None,          # Latitude + Longitude birgalikda
    "koordinator_ismi": "Koordinator ismi",
    "koordinator_tel":  "Koordinator tel",
    "koordinator_tid":  "Koordinator Telegram ID",
    "mudir_tel":        "Dorixona mudiri tel",
    "mudir_tid":        "Zav.apteka Telegram ID",
}


def _get_dorixona_list() -> list:
    """Filiallar varag'idagi barcha dorixonalar ro'yxatini (dict list) qaytaradi."""
    try:
        client = _get_client()
        sh = client.open_by_key(PHARMACY_SHEET_ID)
        ws = sh.worksheet(DORIXONA_WS_NAME)
        return ws.get_all_records()
    except Exception as e:
        logger.error(f"[DORIXONA] Ro'yxat olishda xato: {e}")
        return []


def _update_dorixona_field(filial_no: str, field_key: str, new_value) -> bool:
    """Mavjud dorixonaning bitta (yoki bir nechta) ustunini yangilaydi.
    new_value: odatda str; lokatsiya uchun (lat_str, lng_str) tuple."""
    col_names = _DORIXONA_COL_MAP.get(field_key, [])
    if not col_names:
        logger.error(f"[DORIXONA] Noma'lum maydon: {field_key}")
        return False
    try:
        client = _get_client()
        sh = client.open_by_key(PHARMACY_SHEET_ID)
        ws = sh.worksheet(DORIXONA_WS_NAME)

        # Filial № bo'yicha qator topish
        col_a = ws.col_values(1)
        row_idx = None
        for i, val in enumerate(col_a[1:], start=2):   # 1-chi qator sarlavha
            if str(val).strip() == str(filial_no).strip():
                row_idx = i
                break
        if not row_idx:
            logger.error(f"[DORIXONA] Filial № {filial_no} topilmadi")
            return False

        headers = ws.row_values(1)

        if field_key == "lokatsiya" and isinstance(new_value, tuple):
            lat_str, lng_str = new_value
            for col_name, val in zip(["Latitude", "Longitude"], [lat_str, lng_str]):
                if col_name in headers:
                    ws.update_cell(row_idx, headers.index(col_name) + 1, val)
        else:
            for col_name in col_names:
                if col_name in headers:
                    ws.update_cell(row_idx, headers.index(col_name) + 1, str(new_value))

        logger.info(f"[DORIXONA] Filial {filial_no} → {field_key} yangilandi")
        _reset_filial_cache()
        return True
    except Exception as e:
        logger.error(f"[DORIXONA] Yangilashda xato: {e}")
        return False


def _dorixona_btn_label(fkey: str, flabel: str, row: dict) -> str:
    """Tahrirlash klaviaturasi uchun: 'Maydon nomi: joriy qiymat' tugma matni."""
    dcol = _DORIXONA_DISPLAY_COL.get(fkey)
    if fkey == "lokatsiya":
        lat = str(row.get("Latitude", "")).strip()
        lng = str(row.get("Longitude", "")).strip()
        cur = f"{lat}, {lng}" if (lat or lng) else "—"
    elif dcol:
        cur = str(row.get(dcol, "")).strip() or "—"
    else:
        cur = "—"
    if len(cur) > 25:
        cur = cur[:22] + "…"
    return f"✏️ {flabel}: {cur}"


async def dorixona_edit_start(update, ctx):
    """'✏️ Dorixona tahrirlash' tugmasidan chaqiriladi — filial ro'yxatini ko'rsatadi."""
    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text("❌ Ruxsat yo'q.")
        return

    rows = await run_read(_get_dorixona_list)
    if not rows:
        await update.message.reply_text("❌ Dorixonalar ro'yxati bo'sh yoki xato yuz berdi.")
        return

    ctx.user_data["dorixona_edit_rows"] = rows

    buttons = []
    for row in rows:
        filial_no = str(row.get("Filial №", "?")).strip()
        nomi = str(row.get("Nomi (UZ)", "?")).strip()
        buttons.append([f"🏥 {filial_no}: {nomi}"])
    buttons.append(["❌ Bekor qilish"])

    from telegram import ReplyKeyboardMarkup
    kb = ReplyKeyboardMarkup(buttons, resize_keyboard=True)
    await update.message.reply_text(
        "✏️ *Qaysi dorixonani tahrirlash kerak?*\n\nFilial tanlang:",
        parse_mode="Markdown",
        reply_markup=kb,
    )
    return DORIXONA_EDIT_SELECT


async def dorixona_edit_select_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Foydalanuvchi filial tanlagandan keyin maydonlar ro'yxatini ko'rsatadi."""
    from telegram import ReplyKeyboardMarkup
    txt = (update.message.text or "").strip()

    if txt == "❌ Bekor qilish":
        ctx.user_data.pop("dorixona_edit_rows", None)
        from bot import main_keyboard, MENU
        lang = ctx.user_data.get("lang", "uz")
        is_admin = update.effective_user.id in ADMIN_IDS
        await update.message.reply_text("❌ Bekor qilindi.", reply_markup=main_keyboard(lang, is_admin))
        return MENU

    rows = ctx.user_data.get("dorixona_edit_rows", [])
    selected = None
    txt_low = txt.lower()
    for row in rows:
        filial_no = str(row.get("Filial №", "?")).strip()
        nomi = str(row.get("Nomi (UZ)", "?")).strip()
        # Tugma matni bilan aniq moslik
        if txt == f"🏥 {filial_no}: {nomi}":
            selected = row
            break
        # Filial raqami bilan qidirish
        if txt == filial_no:
            selected = row
            break
        # Nomi bo'yicha qidirish (kichik harfda, qisman)
        if txt_low and txt_low in nomi.lower():
            selected = row
            break

    if not selected:
        await update.message.reply_text(
            "❌ Topilmadi. Filial raqami (masalan: 61) yoki nomi (masalan: БЕЛТЕПА) kiriting, yoki pastdagi ro'yxatdan tanlang."
        )
        return DORIXONA_EDIT_SELECT

    ctx.user_data["dorixona_edit_filial"] = str(selected.get("Filial №", "")).strip()
    ctx.user_data["dorixona_edit_row"] = selected

    # Maydonlar ro'yxatini ko'rsatish
    buttons = []
    for fkey, flabel, _ in DORIXONA_ADD_FIELDS:
        btn = _dorixona_btn_label(fkey, flabel, selected)
        buttons.append([btn])
    buttons.append(["❌ Bekor qilish"])

    kb = ReplyKeyboardMarkup(buttons, resize_keyboard=True)
    nomi = str(selected.get("Nomi (UZ)", "?")).strip()
    filno = str(selected.get("Filial №", "?")).strip()
    await update.message.reply_text(
        f"✏️ *{filno}: {nomi}*\n\nQaysi maydonni o'zgartirish kerak?",
        parse_mode="Markdown",
        reply_markup=kb,
    )
    return DORIXONA_EDIT_FIELD


async def dorixona_edit_field_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Foydalanuvchi maydon tanlagandan keyin yangi qiymat so'raydi."""
    from telegram import ReplyKeyboardMarkup, KeyboardButton
    txt = (update.message.text or "").strip()

    if txt == "❌ Bekor qilish":
        ctx.user_data.pop("dorixona_edit_filial", None)
        ctx.user_data.pop("dorixona_edit_row", None)
        ctx.user_data.pop("dorixona_edit_rows", None)
        from bot import main_keyboard, MENU
        lang = ctx.user_data.get("lang", "uz")
        is_admin = update.effective_user.id in ADMIN_IDS
        await update.message.reply_text("❌ Bekor qilindi.", reply_markup=main_keyboard(lang, is_admin))
        return MENU

    # Qaysi maydon tanlandi?
    selected_field = None
    selected_row = ctx.user_data.get("dorixona_edit_row", {})
    for fkey, flabel, _ in DORIXONA_ADD_FIELDS:
        btn = _dorixona_btn_label(fkey, flabel, selected_row)
        if txt == btn:
            selected_field = (fkey, flabel)
            break

    if not selected_field:
        await update.message.reply_text("❌ Noma'lum tanlov, qayta urinib ko'ring.")
        return DORIXONA_EDIT_FIELD

    fkey, flabel = selected_field
    ctx.user_data["dorixona_edit_field"] = fkey

    # Lokatsiya uchun maxsus klaviatura
    if fkey == "lokatsiya":
        kb = ReplyKeyboardMarkup(
            [[KeyboardButton("📍 Lokatsiyani yuborish", request_location=True)],
             ["❌ Bekor qilish"]],
            resize_keyboard=True,
        )
        await update.message.reply_text(
            f"📌 *{flabel}*\n📍 Yangi joylashuvni yuboring:",
            parse_mode="Markdown",
            reply_markup=kb,
        )
    else:
        kb = ReplyKeyboardMarkup([["❌ Bekor qilish"]], resize_keyboard=True)
        _, _, savol = next(f for f in DORIXONA_ADD_FIELDS if f[0] == fkey)
        await update.message.reply_text(
            f"📌 *{flabel}*\n{savol}",
            parse_mode="Markdown",
            reply_markup=kb,
        )
    return DORIXONA_EDIT_VALUE


def _validate_tid_input(txt: str, from_contact_without_id: bool = False) -> str:
    """TID maydoniga kiritilgan qiymatni tekshiradi. Xato bo'lsa — xabar matni, aks holda ''."""
    if from_contact_without_id:
        return ("⚠️ Bu kontaktda *Telegram ID yo'q* (odam Telegramda boshqa raqam bilan "
                "ro'yxatdan o'tgan yoki maxfiylik sozlamasi yopiq).\n\n"
                "Telefon raqami TID o'rniga saqlanmadi. Iltimos, zavning o'zidan bot orqali "
                "kontakt yuborishini so'rang yoki TID ni raqam bilan qo'lda kiriting.")
    t = str(txt or "").strip()
    if t.startswith("+") and t[1:].isdigit():
        t = t[1:]
        if t.startswith("998"):
            return ("⚠️ Bu *telefon raqam*, Telegram ID emas.\n"
                    "Zav kontaktini yuboring (📎 → Kontakt) yoki to'g'ri TID ni kiriting:")
    if not t.isdigit():
        return "⚠️ TID faqat raqamlardan iborat bo'lishi kerak (masalan: `8378435569`). Qaytadan kiriting:"
    if t.startswith("998") and len(t) == 12:
        return ("⚠️ Bu *telefon raqam*ga o'xshaydi, Telegram ID emas.\n"
                "Zav kontaktini yuboring (📎 → Kontakt) yoki to'g'ri TID ni kiriting:")
    return ""


async def _tid_reach_warning(bot, tid) -> str:
    """Bot shu TID ga xabar yubora oladimi? Yubora olmasa — ogohlantirish matni."""
    try:
        await bot.get_chat(int(str(tid).strip()))
        return ""
    except Exception as e:
        s = str(e).lower()
        try:
            me = await bot.get_me()
            link = f"https://t.me/{me.username}"
        except Exception:
            link = "botga"
        if "chat not found" in s or "user not found" in s:
            return ("✅ TID saqlandi, lekin ⚠️ *bu odam botga hali /start bosmagan* — "
                    "unga murojaat va vozvrat xabarlari BORMAYDI.\n\n"
                    f"Unga shu linkni yuboring va *Start* ni bossin:\n{link}")
        if "blocked" in s:
            return ("✅ TID saqlandi, lekin ⚠️ *bu odam botni bloklagan*.\n"
                    f"U botni blokdan chiqarib, Start bosishi kerak: {link}")
        return ""


async def dorixona_edit_value_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Yangi qiymatni qabul qilib, Google Sheets da yangilaydi."""
    from telegram import ReplyKeyboardMarkup, KeyboardButton
    # Kontakt yuborilsa — telefon VA TID olamiz
    _contact_phone = None
    _contact_tid   = None
    if update.message.contact:
        _p = update.message.contact.phone_number or ""
        if _p and not _p.startswith("+"):
            _p = "+" + _p
        _contact_phone = _p or None
        if update.message.contact.user_id:
            _contact_tid = str(update.message.contact.user_id)
        fkey_now = ctx.user_data.get("dorixona_edit_field", "")
        # TID maydon uchun — TID ni asosiy qiymat qilamiz
        if fkey_now in ("koordinator_tid", "mudir_tid") and _contact_tid:
            txt = _contact_tid
        else:
            txt = _contact_phone or ""
    else:
        txt = (update.message.text or "").strip()

    if txt == "❌ Bekor qilish":
        ctx.user_data.pop("dorixona_edit_filial", None)
        ctx.user_data.pop("dorixona_edit_row", None)
        ctx.user_data.pop("dorixona_edit_rows", None)
        ctx.user_data.pop("dorixona_edit_field", None)
        from bot import main_keyboard, MENU
        lang = ctx.user_data.get("lang", "uz")
        is_admin = update.effective_user.id in ADMIN_IDS
        await update.message.reply_text("❌ Bekor qilindi.", reply_markup=main_keyboard(lang, is_admin))
        return MENU

    filial_no = ctx.user_data.get("dorixona_edit_filial", "")
    fkey = ctx.user_data.get("dorixona_edit_field", "")

    if fkey == "lokatsiya":
        loc = update.message.location
        if not loc:
            kb = ReplyKeyboardMarkup(
                [[KeyboardButton("📍 Lokatsiyani yuborish", request_location=True)],
                 ["❌ Bekor qilish"]],
                resize_keyboard=True,
            )
            await update.message.reply_text(
                "⚠️ Iltimos, *📍 Lokatsiyani yuborish* tugmasini bosing:",
                parse_mode="Markdown",
                reply_markup=kb,
            )
            return DORIXONA_EDIT_VALUE
        new_value = (str(loc.latitude), str(loc.longitude))
        display_val = f"{loc.latitude}, {loc.longitude}"
    else:
        # TID maydonlari: telefon raqami TID o'rniga yozilib qolmasligi uchun tekshiramiz
        if fkey in ("koordinator_tid", "mudir_tid"):
            _err = _validate_tid_input(txt, from_contact_without_id=bool(update.message.contact and not _contact_tid))
            if _err:
                await update.message.reply_text(_err, parse_mode="Markdown")
                return DORIXONA_EDIT_VALUE
        new_value = txt
        display_val = txt

    ok = await run_write(_update_dorixona_field, filial_no, fkey, new_value)

    # TID saqlangach — bot bu odamga xabar yubora oladimi, darhol tekshiramiz
    if ok and fkey in ("koordinator_tid", "mudir_tid"):
        _warn = await _tid_reach_warning(ctx.bot, new_value)
        if _warn:
            await update.message.reply_text(_warn, parse_mode="Markdown")

    # Kontakt yuborilganda telefon raqamini ham saqlash
    if ok and _contact_phone:
        if fkey == "koordinator_tid":
            await run_write(_update_dorixona_field, filial_no, "koordinator_tel", _contact_phone)
        elif fkey == "mudir_tid":
            await run_write(_update_dorixona_field, filial_no, "mudir_tel", _contact_phone)

    ctx.user_data.pop("dorixona_edit_filial", None)
    ctx.user_data.pop("dorixona_edit_row", None)
    ctx.user_data.pop("dorixona_edit_rows", None)
    ctx.user_data.pop("dorixona_edit_field", None)

    from bot import main_keyboard, MENU
    lang = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS

    if ok:
        flabel = next((f[1] for f in DORIXONA_ADD_FIELDS if f[0] == fkey), fkey)
        tid_info = f"\n🆔 TG ID: `{new_value}`\n📞 Tel: `{_contact_phone}`" if _contact_phone and fkey in ("koordinator_tid","mudir_tid") else f"\n📝 Yangi qiymat: `{display_val}`"
        await update.message.reply_text(
            f"✅ *{flabel}* yangilandi!{tid_info}",
            parse_mode="Markdown",
            reply_markup=main_keyboard(lang, is_admin),
        )
    else:
        await update.message.reply_text(
            "⚠️ Saqlashda xato yuz berdi. Qayta urinib ko'ring.",
            reply_markup=main_keyboard(lang, is_admin),
        )
    return MENU


# ═══════════════════════════════════════════════════════════════════════════════
# 📢 KANALGA DORIXONA KARTASI YUBORISH
# ═══════════════════════════════════════════════════════════════════════════════

VAKSINA_CHANNEL = "@Vaksina_med_axborot"


def _build_pharmacy_card_text(row: dict) -> str:
    """Sheet1 qatoridan chiroyli kanal kartasi matni tuzadi (xuddi kanalda ko'rinadigan format)."""
    filial_no = str(row.get("Filial №", "")).strip().replace(".0", "")
    nomi_uz   = str(row.get("Nomi (UZ)", "")).strip()
    nomi_ru   = str(row.get("Nomi (RU)", "")).strip()
    nomi      = nomi_uz or nomi_ru
    hudud_uz  = str(row.get("Hudud (UZ)", "")).strip()
    hudud_ru  = str(row.get("Hudud (RU)", "")).strip()
    manzil_uz = str(row.get("Manzil (UZ)", "")).strip()
    manzil_ru = str(row.get("Manzil (RU)", "")).strip()
    orientir  = str(row.get("Orientir (UZ)", "")).strip()
    ish_vaqti = str(row.get("Ish vaqti (UZ)", "")).strip()
    telefon   = str(row.get("Telefon", "")).strip()

    # Sarlavha: apteka nomi
    lines = [f"🏥 {nomi_uz}" if nomi_uz else f"🏥 {nomi_ru}"]
    # Filial raqami
    if filial_no:
        lines.append(f"🔢 Filial: #{filial_no}")
    # Hudud (RU — kanalda rus tilida ko'rsatiladi)
    if hudud_ru:
        lines.append(f"🏙 {hudud_ru}")
    elif hudud_uz:
        lines.append(f"🏙 {hudud_uz}")
    # Manzil (ikki tilda)
    if manzil_ru:
        lines.append(f"📍 {manzil_ru}")
    if manzil_uz and manzil_uz != manzil_ru:
        lines.append(f"📍 {manzil_uz}")
    # Orientir
    if orientir:
        lines.append(f"🔴 {orientir}")
    # Ish vaqti
    if ish_vaqti:
        lines.append(f"🕐 {ish_vaqti}")
    # Telefon
    if telefon:
        lines.append(f"📞 {telefon}")
    return "\n".join(lines)


def _get_pharmacy_row_by_filial(filial_no_str: str) -> dict | None:
    """Sheet1 dan filial raqami bo'yicha qatorni topadi. Topilmasa None qaytaradi."""
    try:
        client = _get_client()
        sh = client.open_by_key(PHARMACY_SHEET_ID)
        ws = sh.worksheet("Sheet1")
        for row in ws.get_all_records():
            fn = str(row.get("Filial №", "")).strip().replace(".0", "")
            if fn == filial_no_str.strip():
                return row
        return None
    except Exception as e:
        logger.error(f"[KANAL] Sheet1 o'qishda xato: {e}")
        return None


def _get_pharmacy_rows_in_range(start: int, end: int) -> list:
    """Sheet1 dan filial raqami start..end oralig'idagi qatorlarni qaytaradi (tartibda)."""
    try:
        client = _get_client()
        sh = client.open_by_key(PHARMACY_SHEET_ID)
        ws = sh.worksheet("Sheet1")
        result = []
        for row in ws.get_all_records():
            fn_str = str(row.get("Filial №", "")).strip().replace(".0", "")
            try:
                fn_int = int(fn_str)
            except ValueError:
                continue
            if start <= fn_int <= end:
                result.append(row)
        result.sort(key=lambda r: int(str(r.get("Filial №", "0")).strip().replace(".0", "") or "0"))
        return result
    except Exception as e:
        logger.error(f"[KANAL] Sheet1 oraliq o'qishda xato: {e}")
        return []


async def _send_one_pharmacy_to_channel(bot, row: dict):
    """Bitta apteka kartasini kanalga yuboradi: send_venue + send_message."""
    import asyncio
    from telegram import InlineKeyboardButton, InlineKeyboardMarkup

    nomi_uz   = str(row.get("Nomi (UZ)", "")).strip()
    nomi_ru   = str(row.get("Nomi (RU)", "")).strip()
    manzil_uz = str(row.get("Manzil (UZ)", "")).strip()
    manzil_ru = str(row.get("Manzil (RU)", "")).strip()
    manzil    = manzil_ru or manzil_uz
    telefon   = str(row.get("Telefon", "")).strip()

    lat_str = str(row.get("Latitude", "")).strip()
    lon_str = str(row.get("Longitude", "")).strip()
    has_coords = False
    lat = lon = 0.0
    try:
        if lat_str and lon_str and lat_str not in ("0", "0.0", "") and lon_str not in ("0", "0.0", ""):
            lat = float(lat_str)
            lon = float(lon_str)
            has_coords = True
    except Exception:
        pass

    card_text = _build_pharmacy_card_text(row)

    buttons = []
    if has_coords:
        yandex_url = f"https://maps.yandex.ru/?pt={lon},{lat}&z=17&l=map"
        google_url = f"https://maps.google.com/?q={lat},{lon}"
        buttons.append([
            InlineKeyboardButton("🗺 Yandex Maps", url=yandex_url),
            InlineKeyboardButton("🗺 Google Maps", url=google_url),
        ])
    if telefon:
        digits = "".join(c for c in telefon if c.isdigit())
        if digits:
            if not digits.startswith("998"):
                digits = "998" + digits.lstrip("0")
            buttons.append([InlineKeyboardButton("💬 Telegram", url=f"https://t.me/+{digits}")])
    reply_markup = InlineKeyboardMarkup(buttons) if buttons else None

    if has_coords:
        await bot.send_venue(
            chat_id=VAKSINA_CHANNEL,
            latitude=lat,
            longitude=lon,
            title=nomi_uz or nomi_ru or "VAKSINA MED",
            address=manzil or "",
        )
        await asyncio.sleep(0.5)

    await bot.send_message(
        chat_id=VAKSINA_CHANNEL,
        text=card_text,
        reply_markup=reply_markup,
    )


async def dorixona_kanal_start(update, ctx):
    """Admin '📢 Kanalga yuborish' tugmasini bosdi — filial raqam yoki oraliq so'raydi."""
    if update.effective_user.id not in ADMIN_IDS:
        await update.message.reply_text("❌ Ruxsat yo'q.")
        return
    from telegram import ReplyKeyboardMarkup
    kb = ReplyKeyboardMarkup([["❌ Bekor qilish"]], resize_keyboard=True)
    await update.message.reply_text(
        "📢 *Kanalga yuborish*\n\n"
        "Bitta filial uchun raqam kiriting:\n"
        "  *87*\n\n"
        "Yoki oraliq kiriting (yangi filiallar):\n"
        "  *101-140*",
        parse_mode="Markdown",
        reply_markup=kb,
    )
    return DORIXONA_KANAL_STEP


async def dorixona_kanal_send_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Admin filial raqami yoki oraliq kiritdi — kanalga yuboradi."""
    import asyncio
    from telegram import InlineKeyboardButton, InlineKeyboardMarkup
    txt = (update.message.text or "").strip()
    from bot import main_keyboard, MENU
    lang = ctx.user_data.get("lang", "uz")
    is_admin = update.effective_user.id in ADMIN_IDS

    if txt == "❌ Bekor qilish":
        await update.message.reply_text(
            "❌ Bekor qilindi.",
            reply_markup=main_keyboard(lang, is_admin),
        )
        return MENU

    # Oraliqmi yoki bitta raqam?
    is_range = "-" in txt and not txt.startswith("-")
    if is_range:
        parts = txt.split("-", 1)
        try:
            start_fn = int(parts[0].strip())
            end_fn   = int(parts[1].strip())
        except ValueError:
            await update.message.reply_text(
                "⚠️ Noto'g'ri format. Masalan: *101-140* yoki *87*",
                parse_mode="Markdown",
            )
            return DORIXONA_KANAL_STEP

        if start_fn > end_fn:
            start_fn, end_fn = end_fn, start_fn

        rows = await run_read(_get_pharmacy_rows_in_range, start_fn, end_fn)
        if not rows:
            await update.message.reply_text(
                f"⚠️ {start_fn}–{end_fn} oralig'ida filial topilmadi.",
                parse_mode="Markdown",
            )
            return DORIXONA_KANAL_STEP

        total = len(rows)
        progress_msg = await update.message.reply_text(
            f"⏳ {total} ta filial kanalga yuborilmoqda...\n0 / {total}",
        )

        sent = failed = 0
        for i, row in enumerate(rows, 1):
            fn  = str(row.get("Filial №", "")).strip().replace(".0", "")
            nom = str(row.get("Nomi (UZ)", "")).strip() or str(row.get("Nomi (RU)", "")).strip()
            try:
                await _send_one_pharmacy_to_channel(ctx.bot, row)
                sent += 1
            except Exception as e:
                failed += 1
                logger.warning(f"[KANAL] {fn} - {nom} yuborishda xato: {e}")
            # Progress yangilash (har 5 ta da bir)
            if i % 5 == 0 or i == total:
                try:
                    await progress_msg.edit_text(
                        f"⏳ Yuborilmoqda... {i} / {total}"
                    )
                except Exception:
                    pass
            # Telegram flood limitdan himoya
            await asyncio.sleep(1.5)

        await progress_msg.edit_text(
            f"✅ Kanalga yuborildi: *{sent}* ta\n"
            f"{'❌ Xato: ' + str(failed) + ' ta' if failed else ''}",
            parse_mode="Markdown",
        )
        await update.message.reply_text(
            f"📢 {VAKSINA_CHANNEL}",
            reply_markup=main_keyboard(lang, is_admin),
        )
        return MENU

    else:
        # Bitta filial raqami
        row = await run_read(_get_pharmacy_row_by_filial, txt)
        if not row:
            await update.message.reply_text(
                f"⚠️ *{txt}* raqamli filial topilmadi.\n\nQaytadan kiriting yoki ❌ Bekor qilish:",
                parse_mode="Markdown",
            )
            return DORIXONA_KANAL_STEP

        filial_no = str(row.get("Filial №", "")).strip().replace(".0", "")
        nomi = str(row.get("Nomi (UZ)", "")).strip() or str(row.get("Nomi (RU)", "")).strip()

        try:
            await _send_one_pharmacy_to_channel(ctx.bot, row)
            await update.message.reply_text(
                f"✅ *{filial_no} - {nomi}* kartasi kanalga yuborildi!\n\n"
                f"📢 {VAKSINA_CHANNEL}",
                parse_mode="Markdown",
                reply_markup=main_keyboard(lang, is_admin),
            )
        except Exception as e:
            logger.error(f"[KANAL] Kanalga yuborishda xato: {e}")
            await update.message.reply_text(
                f"❌ Kanalga yuborishda xato:\n`{e}`\n\n"
                f"Bot kanalga admin qilib qo'shilganmi?",
                parse_mode="Markdown",
                reply_markup=main_keyboard(lang, is_admin),
            )
        return MENU


# ═══════════════════════════════════════════════════════════════════════════════
# 📸 RASM ORQALI FILIAL ANIQLASH (Tesseract OCR)
# ═══════════════════════════════════════════════════════════════════════════════

def _ocr_read_image(image_bytes: bytes) -> str:
    """
    Bytes dan PIL Image ochib, Tesseract OCR bilan matn chiqaradi.
    Tesseract o'rnatilmagan bo'lsa ImportError ko'taradi.
    Rus + Uzbek lotin/kirill uchun optimallashtirilgan.
    """
    import pytesseract
    from PIL import Image, ImageFilter, ImageEnhance
    import io as _io
    import sys

    # Windows uchun Tesseract yo'li (Linux/Mac da shart emas)
    if sys.platform == "win32":
        import os
        tess_path = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
        if os.path.exists(tess_path):
            pytesseract.pytesseract.tesseract_cmd = tess_path

    img = Image.open(_io.BytesIO(image_bytes))

    # Grayscale + kontrast oshirish → OCR aniqligini yaxshilaydi
    img = img.convert("L")
    img = ImageEnhance.Contrast(img).enhance(2.0)
    img = img.filter(ImageFilter.SHARPEN)

    # Tesseract config: jadval/list uchun yaxshi (PSM 6 = "uniform block of text")
    config = r"--oem 1 --psm 6"
    for lang in ("rus+uzb", "rus"):
        try:
            return pytesseract.image_to_string(img, lang=lang, config=config)
        except Exception:
            continue
    return pytesseract.image_to_string(img, config=config)


def _match_lines_to_dorixonalar(lines: list, all_dorixonalar: list) -> tuple:
    """
    OCR qatorlarini dorixonalar ro'yxatiga moslashtiradi.
    Returns: (matched: list[dict], unmatched_lines: list[str])
    """
    seen_nomlar = set()
    matched = []
    unmatched = []

    for line in lines:
        line_clean = re.sub(r"[^\w\s]", " ", line).strip()
        line_up = re.sub(r"\s+", " ", line_clean.upper())
        if len(line_up) < 3:
            continue

        best_d = None
        best_score = 0.0

        for d in all_dorixonalar:
            nomi_up = d["nomi"].upper()

            if line_up == nomi_up:
                best_d = d
                best_score = 1.0
                break

            # Qisman moslik: OCR ba'zan harflarni chalkashtirib yuboradi
            # Ikki yo'nalishda substring tekshirish
            if line_up in nomi_up or nomi_up in line_up:
                score = min(len(line_up), len(nomi_up)) / max(len(line_up), len(nomi_up))
                if score > best_score:
                    best_score = score
                    best_d = d

            # So'zma-so'z moslik (tartib muhim emas)
            if best_score < 0.6:
                words_line = set(line_up.split())
                words_nomi = set(nomi_up.split())
                if words_line and words_nomi:
                    common = words_line & words_nomi
                    if common:
                        score = len(common) / max(len(words_line), len(words_nomi))
                        if score > best_score:
                            best_score = score
                            best_d = d

        if best_d and best_score >= 0.5 and best_d["nomi"] not in seen_nomlar:
            seen_nomlar.add(best_d["nomi"])
            matched.append(best_d)
        elif not best_d or best_score < 0.5:
            unmatched.append(line.strip())

    return matched, unmatched


async def photo_filial_detector(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    Foydalanuvchi Excel/jadval screenshotini yuborganda ishga tushadi.
    OCR bilan filial nomlarini o'qib, dorixonalar bazasidan moslarini topadi.
    Topilgan filiallar uchun murojaat yuborish imkoniyatini beradi.
    """
    # Faqat adminlar va murojaat paneli bor foydalanuvchilar uchun
    uid = update.effective_user.id
    try:
        from bot import ADMIN_IDS, has_panel
        if uid not in ADMIN_IDS and not has_panel(uid, "murojaat"):
            return  # Ruxsat yo'q — boshqa handlerga o'tkazamiz
    except Exception:
        return

    msg = await update.message.reply_text("🔍 Rasm tahlil qilinmoqda...")

    # Fotoni yuklab olish
    try:
        photo = update.message.photo[-1]  # eng katta o'lcham
        tg_file = await ctx.bot.get_file(photo.file_id)
        image_bytes = await tg_file.download_as_bytearray()
    except Exception as e:
        await msg.edit_text(f"❌ Rasmni yuklab bo'lmadi: {e}")
        return

    # OCR
    try:
        ocr_text = await asyncio.to_thread(_ocr_read_image, bytes(image_bytes))
    except ImportError:
        await msg.edit_text(
            "❌ *Tesseract o'rnatilmagan.*\n\n"
            "Serverda quyidagi buyruqlarni bajaring:\n"
            "```\n"
            "sudo apt install tesseract-ocr tesseract-ocr-rus -y\n"
            "pip install pytesseract pillow --break-system-packages\n"
            "```",
            parse_mode="Markdown",
        )
        return
    except Exception as e:
        await msg.edit_text(f"❌ OCR xato: {e}")
        return

    lines = [l.strip() for l in ocr_text.split("\n") if l.strip()]

    if not lines:
        await msg.edit_text("⚠️ Rasmdan matn o'qilmadi. Aniqroq rasm yuboring.")
        return

    # Dorixonalar bazasidan moslarini topish
    all_dorixonalar = await run_read(get_all_dorixonalar_for_broadcast)
    matched, unmatched = await asyncio.to_thread(_match_lines_to_dorixonalar, lines, all_dorixonalar)

    if not matched:
        ocr_preview = "\n".join(f"• {l}" for l in lines[:12])
        await msg.edit_text(
            f"⚠️ Rasmdan {len(lines)} ta qator o'qildi, "
            f"lekin birorta ham dorixona topilmadi.\n\n"
            f"*O'qilgan matn:*\n{ocr_preview}",
            parse_mode="Markdown",
        )
        return

    # Topilgan filiallar ro'yxati
    tid_count    = sum(1 for d in matched if d["tid"])
    no_tid_count = len(matched) - tid_count

    rows_text = ""
    for d in matched:
        icon = "✅" if d["tid"] else "⚠️"
        rows_text += f"{icon} {d['nomi']} (Filial {d['filial_no']})\n"

    # ctx ga saqlash
    ctx.user_data["img_appeal_names"]  = [d["nomi"] for d in matched]
    ctx.user_data["img_appeal_wait_text"] = False

    from telegram import InlineKeyboardMarkup, InlineKeyboardButton
    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("📩 Murojaat yuborish", callback_data="imgappeal:send"),
        InlineKeyboardButton("❌ Bekor", callback_data="imgappeal:cancel"),
    ]])

    await msg.edit_text(
        f"🔍 *Rasmdan topildi: {len(matched)} ta filial*\n"
        f"✅ TID bor: {tid_count} | ⚠️ TID yo'q: {no_tid_count}\n\n"
        f"{rows_text}\n"
        f"📩 Bu filiallarга murojaat yubormoqchimisiz?",
        parse_mode="Markdown",
        reply_markup=kb,
    )


async def img_appeal_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    'Murojaat yuborish' / 'Bekor' inline tugmasi bosilganda.
    """
    query = update.callback_query
    await query.answer()

    action = query.data.split(":")[1]

    if action == "cancel":
        ctx.user_data.pop("img_appeal_names", None)
        ctx.user_data.pop("img_appeal_wait_text", None)
        try:
            await query.edit_message_reply_markup(None)
        except Exception:
            pass
        await query.message.reply_text("❌ Bekor qilindi.")
        return

    # action == "send"
    names = ctx.user_data.get("img_appeal_names", [])
    if not names:
        await query.message.reply_text("❌ Filiallar ro'yxati topilmadi.")
        return

    ctx.user_data["img_appeal_wait_text"] = True
    try:
        await query.edit_message_reply_markup(None)
    except Exception:
        pass
    await query.message.reply_text(
        f"✏️ *{len(names)} ta filial* uchun xabar matnini yozing:\n"
        f"_(Bekor qilish: /imgcancel)_",
        parse_mode="Markdown",
    )


async def img_appeal_text_catcher(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    img_appeal_wait_text=True bo'lganda yozilgan matnni ushlaydi va
    broadcast qiladi. group=-2 da ishlaydi (ConversationHandler dan oldin).
    """
    from telegram.ext import ApplicationHandlerStop

    if not ctx.user_data.get("img_appeal_wait_text"):
        return  # Bu handler uchun emas — o'tkazib yuboramiz

    txt = (update.message.text or "").strip()

    if txt == "/imgcancel":
        ctx.user_data.pop("img_appeal_names", None)
        ctx.user_data.pop("img_appeal_wait_text", None)
        await update.message.reply_text("❌ Murojaat bekor qilindi.")
        raise ApplicationHandlerStop()

    if len(txt) < 2:
        await update.message.reply_text("❌ Xabar juda qisqa. Qayta yozing:")
        raise ApplicationHandlerStop()

    names = ctx.user_data.pop("img_appeal_names", [])
    ctx.user_data.pop("img_appeal_wait_text", None)

    msg = await update.message.reply_text("⏳ Yuborilmoqda...")

    dorixonalar = await run_read(get_all_dorixonalar_for_broadcast, names)
    if not dorixonalar:
        await msg.edit_text("❌ Mos dorixona topilmadi.")
        raise ApplicationHandlerStop()

    # ── Broadcast ──────────────────────────────────────────────────────────
    from telegram import InlineKeyboardMarkup, InlineKeyboardButton
    user = update.effective_user
    sender_name = " ".join(filter(None, [user.first_name, user.last_name])).strip()
    if not sender_name:
        sender_name = f"@{user.username}" if user.username else "Administrator"
    admin_chat_id = update.effective_chat.id

    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("✅ Bajarildi", callback_data=f"appealresp:done:{admin_chat_id}"),
        InlineKeyboardButton("❌ Bekor qilish", callback_data=f"appealresp:cancel:{admin_chat_id}"),
    ]])

    log_rows = ctx.bot_data.setdefault("appeal_log_rows", {})
    results = []
    sent = failed = no_tid = 0
    seen_tids: set = set()

    for d in dorixonalar:
        filial_no = d["filial_no"]
        nomi      = d["nomi"]
        tid       = d["tid"]
        mudir_tel = d["mudir_tel"]

        if not tid:
            no_tid += 1
            sabab = f"TID yo'q (tel: {mudir_tel})" if mudir_tel else "TID yo'q, tel ham yo'q"
            results.append((filial_no, nomi, "⚠️", sabab))
            continue

        if tid in seen_tids:
            results.append((filial_no, nomi, "⚠️", f"TID takrorlanadi ({tid})"))
            continue
        seen_tids.add(tid)

        try:
            await ctx.bot.send_message(
                chat_id=int(tid),
                text=f"📩 Murojaat\n👤 Kimdan: {sender_name}\n\n{txt}",
                reply_markup=kb,
            )
            sent += 1
            results.append((filial_no, nomi, "✅", "Yuborildi"))
            row_idx = await run_write(log_murojaat, tid, txt)
            if row_idx and row_idx > 0:
                log_rows[int(tid)] = row_idx
        except Exception as exc:
            failed += 1
            sabab = _tg_error_reason(exc)
            results.append((filial_no, nomi, "❌", sabab))
            logger.warning(f"[IMG_APPEAL] Yuborilmadi ({nomi}/{tid}): {exc}")

    summary = (
        f"📊 *Xabar yuborish natijasi (rasm orqali)*\n\n"
        f"✅ Yuborildi: *{sent}* ta\n"
        f"❌ Yuborilmadi: *{failed}* ta\n"
        f"⚠️ TID yo'q: *{no_tid}* ta\n"
        f"📋 Jami: *{len(dorixonalar)}* ta"
    )
    await msg.edit_text(summary, parse_mode="Markdown")

    # ── Excel hisobot ──────────────────────────────────────────────────────
    try:
        import openpyxl
        from openpyxl.styles import Font, PatternFill, Alignment
        import io as _io
        from datetime import datetime as _dt

        wb  = openpyxl.Workbook()
        wsx = wb.active
        wsx.title = "Rasm murojaat hisoboti"
        headers = ["Filial №", "Dorixona nomi", "Holat", "Sabab / Izoh", "Xabar matni"]
        wsx.append(headers)
        for ci in range(1, len(headers) + 1):
            c = wsx.cell(row=1, column=ci)
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor="1F4E79")
            c.alignment = Alignment(horizontal="center", vertical="center")

        green  = PatternFill("solid", fgColor="E2EFDA")
        red    = PatternFill("solid", fgColor="FCE4D6")
        yellow = PatternFill("solid", fgColor="FFEB9C")

        for filial_no, nomi, emoji, sabab in results:
            wsx.append([filial_no, nomi, emoji, sabab, txt])
            rn = wsx.max_row
            bg = green if emoji == "✅" else red if emoji == "❌" else yellow
            for ci in range(1, len(headers) + 1):
                c = wsx.cell(row=rn, column=ci)
                c.fill = bg
                c.alignment = Alignment(vertical="center", wrap_text=True)

        wsx.row_dimensions[1].height = 22
        wsx.column_dimensions["A"].width = 10
        wsx.column_dimensions["B"].width = 32
        wsx.column_dimensions["C"].width = 8
        wsx.column_dimensions["D"].width = 45
        wsx.column_dimensions["E"].width = 55
        wsx.freeze_panes = "A2"

        buf = _io.BytesIO()
        wb.save(buf)
        buf.seek(0)

        from telegram import InputFile as _IF
        fname = f"rasm_murojaat_{_dt.now().strftime('%Y%m%d_%H%M')}.xlsx"
        await ctx.bot.send_document(
            chat_id=update.effective_chat.id,
            document=_IF(buf, filename=fname),
            caption=(
                f"📊 *Rasm murojaat hisoboti*\n\n"
                f"✅ Yuborildi: *{sent}* ta\n"
                f"❌ Yuborilmadi: *{failed}* ta\n"
                f"⚠️ TID yo'q: *{no_tid}* ta"
            ),
            parse_mode="Markdown",
        )
    except Exception as exc_xl:
        logger.error(f"[IMG_APPEAL] Excel xato: {exc_xl}")

    raise ApplicationHandlerStop()


def get_photo_filial_handlers() -> list:
    """
    bot.py ga qo'shish uchun handler ro'yxati.

    Foydalanish:
        from salary_handlers import get_photo_filial_handlers
        for h in get_photo_filial_handlers():
            app.add_handler(h)
    """
    import asyncio as _asyncio
    # asyncio import tekshiruvi (global scope da bo'lishi kerak)
    return [
        # 1) Rasm kelganda OCR va filial aniqlash
        MessageHandler(filters.PHOTO, photo_filial_detector),

        # 2) Inline tugma ("Murojaat yuborish" / "Bekor")
        CallbackQueryHandler(img_appeal_callback, pattern="^imgappeal:"),

        # 3) Matn kiritish kutilayotganda ushlab qolish (ConvHandler'dan oldin)
        MessageHandler(
            filters.TEXT & ~filters.COMMAND,
            img_appeal_text_catcher,
        ),
    ]
