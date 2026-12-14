# --- Railway o'zgaruvchilarini tozalash va tekshirish -------------------------
import os
# Nom yoki qiymat oxirida qolib ketgan bo'sh joy / Tab ni olib tashlash
for _k, _v in list(os.environ.items()):
    _ks, _vs = _k.strip(), _v.strip()
    if _ks != _k or _vs != _v:
        os.environ[_ks] = _vs
# Dorixonalar va filiallar jadvali bo'sh bo'lsa -> dorixonalar_yangi
_DEFAULT_SHEET = os.environ.get("SHEETS_ID") or "1CfuogH-yY--y5kiBK0qXsl5AFi_Hmzj_onWcA-Qyvco"
for _k in ("PHARMACY_SHEET_ID", "FILIALLAR_SHEET_ID"):
    if not os.environ.get(_k):
        os.environ[_k] = _DEFAULT_SHEET
# Logga: qaysi o'zgaruvchilar bo'sh (qiymatlar chiqmaydi, faqat nomlar)
_REQUIRED = ["TOKEN", "GOOGLE_CREDENTIALS", "PHARMACY_SHEET_ID", "FILIALLAR_SHEET_ID",
             "ATTENDANCE_SHEET_ID", "OSTATOK_SHEET_ID", "SALARY_SHEET_ID", "FIRMS_SHEET_ID"]
_missing = [k for k in _REQUIRED if not os.environ.get(k)]
print(f"[ENV] Bo'sh o'zgaruvchilar: {_missing or 'yoq, hammasi bor'}", flush=True)
print(f"[ENV] PHARMACY_SHEET_ID uzunligi: {len(os.environ.get('PHARMACY_SHEET_ID', ''))} (44 bo'lishi kerak)", flush=True)

# --- Google kaliti: GOOGLE_CREDENTIALS dan credentials.json yaratish ---------
_creds = os.environ.get("GOOGLE_CREDENTIALS")
if _creds and not os.path.exists("credentials.json"):
    with open("credentials.json", "w", encoding="utf-8") as _f:
        _f.write(_creds)
# -------------------------------------------------------------------------------

import math, io, re
from apscheduler.schedulers.asyncio import AsyncIOScheduler
import pandas as pd
from registration_handlers import reg_enter as register_enter, get_reg_states
from dori_qidiruv import get_dori_states
from salary_handlers import (
    cmd_send_salaries, get_sal_states, SAL_WAIT_ZIP,
    reports_menu_enter, reports_menu_handler, REPORTS_MENU,
    cmd_sync_oylik, appeal_menu_enter,
    appeal_response_button, appeal_comment_catcher,
    ADMIN_IDS, SUPER_ADMIN_ID, ADMIN_FIRM_REPORT_SEARCH,
    FIRM_ADD_NAME, FIRM_ADD_USERNAME,
    FIRM_UPLOAD_MONTH_PICK, FIRM_GET_MONTH_PICK,
    get_oplata_callback_handlers,
    reload_admin_ids, reload_admin_permissions, has_panel, ADMIN_PERMISSIONS,
    admin_list_enter, ADMIN_LIST_STATE, ADMIN_NEW_ID, ADMIN_NEW_NAME,
    get_admin_mgmt_states, get_admin_mgmt_callbacks,
    dorixona_add_start, dorixona_edit_start,
    dorixona_kanal_start,
    DORIXONA_KANAL_STEP,
    _translate_uz_to_ru,
)
from exclusive_handlers import cmd_eksklyuziv, get_eks_states, get_eks_callbacks
from attendance_handlers import (
    att_enter, get_att_states,
    ATT_PHONE, ATT_MENU, ATT_LOCATION,
    ATT_ZAMENA_FILIAL, ATT_ZAMENA_LOCATION,
    cmd_init_month, cmd_calc_hours,
    cmd_sync_pharmacists, cmd_fill_codes, cmd_fix_latlon, cmd_fill_phones,
)
from thefuzz import process as fuzz_process
from telegram import (
    Update, ReplyKeyboardMarkup, ReplyKeyboardRemove, KeyboardButton,
    InlineKeyboardMarkup, InlineKeyboardButton
)
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters, ConversationHandler
)
import os
from dotenv import load_dotenv
load_dotenv()

TOKEN = os.getenv("TOKEN", "")
EXCEL_FILE = "dorixonalar.xlsx"
FILIALLAR_FILE = "filiallar.xlsx"
SHEETS_ID = os.getenv("SHEETS_ID", "1CfuogH-yY--y5kiBK0qXsl5AFi_Hmzj_onWcA-Qyvco")
MY_MAPS_URL = "https://www.google.com/maps/d/viewer?mid=1VxLvn1YnqjWs-PJTnwBR3dFaMVn3JyA"

TELEGRAM_CHAT_LINK = "https://t.me/+gDbA_KTD5fdjOGE6"
TELEGRAM_CHANNEL_LINK = "https://t.me/Vaksina_med_axborot"

OFFICE_LAT = 41.219104
OFFICE_LON = 69.272889

LANG, MENU, SEARCH_MENU, SEARCH_INPUT, LOCATION_WAIT, \
SELECT_RESULT, SELECT_REGION, SELECT_DISTRICT, LIST_PAGE, ADMIN_PANEL = range(10)

FIRM_REPORTS_MENU = 519  # Yangi "Hisobotlar" submenyusi (firma vakillari + admin)

PAGE_SIZE = 10

VILOYATLAR = {
    "Toshkent shahri": [
        "Алмазарский район","Мирабадский район","Мирзо Улугбекский район",
        "Сергелийский район","Учтепинский район","Чиланзарский район",
        "Шайхантахурский район","Юнусабадский район",
        "Яккасарайский район","Янгихаётский район","Яшнободский район"
    ],
    "Toshkent viloyati": ["Зангиота","Кибрай","Куйичирчик","Паркент","Тошкент тумани"],
    "Samarqand viloyati": ["Самарканд"],
    "Surxondaryo viloyati": ["Сурхондарё"],
    "Qashqadaryo viloyati": ["Кашкадаре"],
    "Sirdaryo viloyati": ["Сирдарё"],
    "Farg'ona viloyati": ["Фаргона"],
    "Namangan viloyati": ["Наманган"],
    "Andijon viloyati": ["Андижон"],
    "Qoraqalpog'iston": ["Каракалпакстан"],
}

KIR_TO_LAT = {
    "а":"a","б":"b","в":"v","г":"g","д":"d","е":"e","ё":"yo","ж":"j","з":"z",
    "и":"i","й":"y","к":"k","л":"l","м":"m","н":"n","о":"o","п":"p","р":"r",
    "с":"s","т":"t","у":"u","ф":"f","х":"x","ц":"ts","ч":"ch","ш":"sh",
    "э":"e","ю":"yu","я":"ya","ў":"o","қ":"q","ғ":"g","ҳ":"h",
}
LAT_TO_KIR_MULTI = [("ch","ч"),("sh","ш"),("yo","ё"),("yu","ю"),("ya","я"),("ts","ц")]
LAT_TO_KIR_SINGLE = {
    "a":"а","b":"б","v":"в","g":"г","d":"д","e":"е","f":"ф","j":"ж",
    "z":"з","i":"и","y":"й","k":"к","l":"л","m":"м","n":"н","o":"о",
    "p":"п","r":"р","s":"с","t":"т","u":"у","x":"х","q":"к","h":"х",
}

def to_kirill(text):
    t = text.lower()
    for lat, kir in LAT_TO_KIR_MULTI:
        t = t.replace(lat, kir)
    for lat, kir in LAT_TO_KIR_SINGLE.items():
        t = t.replace(lat, kir)
    return t

def to_latin(text):
    t = text.lower()
    for kir, lat in KIR_TO_LAT.items():
        t = t.replace(kir, lat)
    return t

def search_variants(text):
    return list(set([text, text.lower(), to_kirill(text), to_latin(text)]))

T = {
    "uz": {
        "welcome": "👋 *Vaksin Med Dorixonalari* botiga xush kelibsiz!\n\n🏥 100+ filial, butun O'zbekiston bo'ylab\n\nTilni tanlang:",
        "menu": "📋 *Asosiy menyu*",
        "search_btn": "🔍 Filiallarni qidirish",
        "chat_btn": "💬 Telegram chat",
        "channel_btn": "📢 Kanal",
        "lang_btn": "🌐 Til o'zgartirish",
        "search_menu": "🔍 *Qidirish turi:*",
        "by_number": "🔢 Filial raqami",
        "by_name": "🔤 Nomi bo'yicha",
        "by_region": "🗺 Hudud bo'yicha",
        "nearest": "📍 Eng yaqin filial",
        "office_loc": "🏢 Ofis/sklad lokatsiyasi",
        "excel_btn": "📊 Excel olish",
        "map_btn": "🗺 Barcha filiallar kartada",
        "attendance_btn": "📋 Davomat",
        "register_btn": "📝 Ro'yxatdan o'tish",
        "reports_btn": "📊 Hisobotlar va to'lovlar",
        "appeal_btn": "📩 Murojaat",
        "eksklyuziv_btn": "📦 Eksklyuziv dori",
        "admin_panel_btn": "⚙️ Admin panel",
        "admin_panel_menu": "⚙️ *Admin panel* — bo'limni tanlang:",
        "get_report_btn": "📊 Hisobot olish",
        "upload_report_btn": "📥 Hisobot yuklash",
        "back": "⬅️ Orqaga",
        "enter_number": "🔢 Filial raqamini kiriting:\n_(masalan: 1, 5, 23)_",
        "enter_name": "🔤 Dorixona nomini kiriting:",
        "select_viloyat": "🗺 Viloyatni tanlang:",
        "select_tuman": "📍 Tumanni tanlang:",
        "send_loc": "📍 Joylashuvingizni yuboring:",
        "loc_btn": "📍 Joylashuvimni yuborish",
        "not_found": "❌ Hech narsa topilmadi. Qaytadan urinib ko'ring.",
        "similar": "🔍 Siz quyidagilarni nazarda tutdingizmi?",
        "found_many": "✅ *{n} ta topildi.* Birini tanlang:",
        "excel_cap": "📊 Vaksina Med — barcha filiallar ro'yxati",
        "km": "km uzoqlikda",
        "all_districts": "📋 Barcha filiallar",
        "list_title": "📋 *Filiallar ro'yxati* ({start}-{end} / {total}):",
        "prev": "⬅️ Oldingi",
        "next": "Keyingi ➡️",
        "map_choose": "Xaritani tanlang:",
        "yandex": "🗺 Yandex Maps",
        "google": "🗺 Google Maps",
        "office_title": "🏢 *Ofis/Sklad manzili*",
        "office_address": "📍 Toshkent shahri, Yunusobod tumani",
    },
    "ru": {
        "welcome": "👋 Добро пожаловать в бот *Vaksin Med*!\n\n🏥 100+ филиалов по всему Узбекистану\n\nВыберите язык:",
        "menu": "📋 *Главное меню*",
        "search_btn": "🔍 Найти филиал",
        "chat_btn": "💬 Telegram чат",
        "channel_btn": "📢 Канал",
        "lang_btn": "🌐 Сменить язык",
        "search_menu": "🔍 *Тип поиска:*",
        "by_number": "🔢 По номеру филиала",
        "by_name": "🔤 По названию",
        "by_region": "🗺 По региону",
        "nearest": "📍 Ближайший филиал",
        "office_loc": "🏢 Локация офиса/склада",
        "excel_btn": "📊 Скачать Excel",
        "map_btn": "🗺 Все филиалы на карте",
        "attendance_btn": "📋 Посещаемость",
        "register_btn": "📝 Регистрация",
        "reports_btn": "📊 Отчёты и оплаты",
        "appeal_btn": "📩 Обращение",
        "eksklyuziv_btn": "📦 Эксклюзивный товар",
        "admin_panel_btn": "⚙️ Админ-панель",
        "admin_panel_menu": "⚙️ *Админ-панель* — выберите раздел:",
        "get_report_btn": "📊 Получить отчёт",
        "upload_report_btn": "📥 Загрузить отчёт",
        "back": "⬅️ Назад",
        "enter_number": "🔢 Введите номер филиала:\n_(например: 1, 5, 23)_",
        "enter_name": "🔤 Введите название аптеки:",
        "select_viloyat": "🗺 Выберите регион:",
        "select_tuman": "📍 Выберите район:",
        "send_loc": "📍 Отправьте ваше местоположение:",
        "loc_btn": "📍 Отправить местоположение",
        "not_found": "❌ Ничего не найдено. Попробуйте снова.",
        "similar": "🔍 Возможно вы имели в виду:",
        "found_many": "✅ *Найдено {n}.* Выберите один:",
        "excel_cap": "📊 Vaksina Med — список всех филиалов",
        "km": "км от вас",
        "all_districts": "📋 Все филиалы",
        "list_title": "📋 *Список филиалов* ({start}-{end} / {total}):",
        "prev": "⬅️ Назад",
        "next": "Вперёд ➡️",
        "map_choose": "Выберите карту:",
        "yandex": "🗺 Yandex Maps",
        "google": "🗺 Google Maps",
        "office_title": "🏢 *Адрес офиса/склада*",
        "office_address": "📍 г. Ташкент, Юнусабадский район",
    }
}

def get_lang(ctx): return ctx.user_data.get("lang", "uz")

# Sheet1 varag'ining gid raqami (Google Sheets URL'idagi "#gid=..." qismi)
SHEET1_GID = os.getenv("SHEET1_GID", "1350416660")
_DF_CACHE = {"df": None, "ts": 0.0}
_DF_TTL = 300  # soniya — filiallar ro'yxati 5 daqiqa xotirada saqlanadi


def load_df():
    """
    Filiallar ro'yxatini (Sheet1) yuklaydi.

    MUHIM: avval "export?format=xlsx&sheet=Sheet1" ishlatilgan edi — lekin xlsx
    eksporti "sheet=" parametrini e'tiborsiz qoldiradi va BUTUN jadvalni
    (OSTATOK ning ~500 ming qatori bilan) yuklab olardi → qidiruv juda sekin
    edi. Endi faqat Sheet1 CSV ko'rinishida olinadi (gid orqali) va 5 daqiqa
    keshlanadi.
    """
    import time as _time
    if _DF_CACHE["df"] is not None and _time.time() - _DF_CACHE["ts"] < _DF_TTL:
        return _DF_CACHE["df"].copy()
    try:
        url = f"https://docs.google.com/spreadsheets/d/{SHEETS_ID}/export?format=csv&gid={SHEET1_GID}"
        import requests as req_lib
        resp = req_lib.get(url, timeout=30)
        resp.raise_for_status()
        import io as _io
        df = pd.read_csv(_io.BytesIO(resp.content), dtype=str, keep_default_na=False).fillna("")
        if "Filial №" not in df.columns:
            raise ValueError("Sheet1 da 'Filial №' ustuni topilmadi (SHEET1_GID to'g'rimi?)")
        df["filial_no"] = df["Filial №"].astype(str).str.strip().str.replace(r"\.0$","",regex=True)
        df["_sort"] = pd.to_numeric(df["filial_no"], errors="coerce").fillna(9999)
        df = df.sort_values("_sort").reset_index(drop=True)
        print(f"Google Sheets dan {len(df)} ta filial yuklandi")
        _DF_CACHE["df"], _DF_CACHE["ts"] = df, _time.time()
        return df.copy()
    except Exception as e:
        print(f"Google Sheets xato: {e}, local fayldan o'qilmoqda...")
        try:
            df = pd.read_excel(EXCEL_FILE).fillna("")
            df["filial_no"] = df["Filial №"].astype(str).str.strip().str.replace(r"\.0$","",regex=True)
            df["_sort"] = pd.to_numeric(df["filial_no"], errors="coerce").fillna(9999)
            df = df.sort_values("_sort").reset_index(drop=True)
            print(f"Local fayldan {len(df)} ta filial yuklandi")
            return df
        except Exception as e2:
            print(f"Local fayl xato: {e2}")
            return pd.DataFrame()

def clean_number(text):
    text = str(text).strip()
    m = re.fullmatch(r"0*(\d+)", text)
    if m: return m.group(1)
    m = re.match(r"0*(\d+)\s*[-]", text)
    if m: return m.group(1)
    m = re.search(r"(\d+)", text)
    if m: return m.group(1)
    return text

def escape_md(text):
    """
    Telegram eski "Markdown" (parse_mode="Markdown") rejimida *, _, `, [
    belgilari MAXSUS ma'noga ega (qalin matn, kursiv, kod, link). Agar
    filial nomi/manzili/orientiri kabi Google Sheets'dan kelayotgan
    ERKIN MATN maydonlarida bu belgilar TASODIFAN (masalan, o'zbekcha
    apostrof o'rniga ba'zan qo'llaniladigan backtick — "A`LO GRILL" kabi)
    juft-toq (muvozanatsiz) kelib qolsa, Telegram BUTUN xabarni "Can't
    parse entities" xatosi bilan rad etadi. Bizda bu holatda
    safe_markdown_reply avtomatik formatlashsiz (parse_mode'siz) qayta
    yuborardi — bu ma'lumot yo'qolib ketmasligini ta'minlagan, LEKIN link
    va qalin matnlar endi "[Nodira](https://t.me/...)" kabi XOM matn
    ko'rinishida chiqib qolgan (aynan shu holat filial #58'da ko'rilgan).

    Shu funksiya erkin matn maydonlaridagi bunday belgilarni OLDINDAN
    escape qiladi (\\* \\_ \\` \\[), shunda xabar birinchi urinishdayoq
    TO'G'RI, chiroyli (qalin sarlavha, bosiladigan link) formatda
    yuboriladi — hech qanday zaxira (fallback)ga tushmasdan.
    """
    if text is None:
        return ""
    s = str(text)
    s = s.replace("\\", "\\\\")
    for ch in ["*", "_", "`", "["]:
        s = s.replace(ch, "\\" + ch)
    return s

_UZ_LETTERS = set("ўқғҳЎҚҒҲ")

def _needs_translation(text: str) -> bool:
    """Matnda o'zbek harflari bormi yoki RU ustun UZ bilan bir xilmi."""
    return bool(text and any(c in _UZ_LETTERS for c in text))

def format_card(row, language):
    lg_up = "UZ" if language == "uz" else "RU"
    def _get_field(ru_key, uz_key):
        """RU ustun bo'sh yoki o'zbek matni bo'lsa, tarjima qiladi."""
        uz_val = (row.get(uz_key, "") or "").strip()
        ru_val = (row.get(ru_key, "") or "").strip()
        if language != "ru":
            return uz_val or ru_val
        # Rus tili: RU bo'sh yoki o'zbek harflari bo'lsa tarjima qil
        if not ru_val or _needs_translation(ru_val) or ru_val == uz_val:
            if uz_val:
                try:
                    translated = _translate_uz_to_ru(uz_val)
                    return translated if translated and translated.strip() else uz_val
                except Exception:
                    return uz_val
        return ru_val or uz_val

    nomi    = escape_md(_get_field(f"Nomi ({lg_up})",      "Nomi (UZ)"))
    filial  = str(row.get("filial_no", "")).strip()
    hudud   = escape_md(_get_field(f"Hudud ({lg_up})",     "Hudud (UZ)"))
    tuman   = escape_md(_get_field(f"Tuman ({lg_up})",     "Tuman (UZ)"))
    manzil  = escape_md(_get_field(f"Manzil ({lg_up})",   "Manzil (UZ)"))
    orientir= escape_md(_get_field(f"Orientir ({lg_up})", "Orientir (UZ)"))
    hours   = escape_md(_get_field(f"Ish vaqti ({lg_up})","Ish vaqti (UZ)"))
    phone = row.get("Telefon", "")

    koordinator_ismi = escape_md(row.get("Koordinator ismi", ""))
    koordinator_tel = row.get("Koordinator tel", "")
    mudiri_tel = row.get("Dorixona mudiri tel", "")

    # Til bo'yicha labellar
    if language == "ru":
        lbl_filial  = "Филиал"
        lbl_koord   = "Координатор"
        lbl_mudir   = "Зав. аптека"
    else:
        lbl_filial  = "Filial"
        lbl_koord   = "Koordinator"
        lbl_mudir   = "Dorixona mudiri"

    lines = [f"🏥 *{nomi}*"]
    if filial and filial not in ["nan", ""]:
        lines.append(f"🔢 {lbl_filial}: #{filial}")
    if hudud or tuman:
        lines.append(f"🗺 {hudud}" + (f", {tuman}" if tuman else ""))
    if manzil: lines.append(f"📍 {manzil}")
    if orientir: lines.append(f"🚩 {orientir}")
    if hours: lines.append(f"🕐 {hours}")
    if phone:
        clean_phone = str(phone).replace(" ","").replace("-","").replace("(","").replace(")","")
        lines.append(f"📞 [{escape_md(phone)}](tel:{clean_phone})")
    if koordinator_ismi and str(koordinator_ismi) not in ["", "nan"]:
        if koordinator_tel and str(koordinator_tel) not in ["", "nan"]:
            digits_k = re.sub(r"\D", "", str(koordinator_tel))
            tg_k = f"https://t.me/+{digits_k}"
            lines.append(f"👤 {lbl_koord}: [{koordinator_ismi}]({tg_k})")
        else:
            lines.append(f"👤 {lbl_koord}: {koordinator_ismi}")
    if mudiri_tel and str(mudiri_tel) not in ["", "nan"]:
        digits_m = re.sub(r"\D", "", str(mudiri_tel))
        tg_m = f"https://t.me/+{digits_m}"
        lines.append(f"💊 {lbl_mudir}: [{escape_md(mudiri_tel)}]({tg_m})")
    return "\n".join(str(l) for l in lines)

def phone_to_tg(phone):
    digits = re.sub(r"\D", "", str(phone))
    if not digits:
        return None
    if digits.startswith("998"):
        number = digits
    elif digits.startswith("0"):
        number = "998" + digits[1:]
    else:
        number = "998" + digits
    return f"https://t.me/+{number}"

def get_map_buttons(lat, lon, language, phone=None):
    yandex_url = f"https://maps.yandex.ru/?pt={lon},{lat}&z=17&l=map"
    google_url = f"https://maps.google.com/?q={lat},{lon}"
    buttons = [[
        InlineKeyboardButton(T[language]["yandex"], url=yandex_url),
        InlineKeyboardButton(T[language]["google"], url=google_url),
    ]]
    if phone:
        tg_url = phone_to_tg(phone)
        if tg_url:
            buttons.append([InlineKeyboardButton("💬 Telegram", url=tg_url)])
    return InlineKeyboardMarkup(buttons)

def get_buttons_no_map(language, phone=None):
    if phone:
        tg_url = phone_to_tg(phone)
        if tg_url:
            return InlineKeyboardMarkup([[InlineKeyboardButton("💬 Telegram", url=tg_url)]])
    return None

def haversine(lat1, lon1, lat2, lon2):
    R = 6371
    dlat, dlon = math.radians(lat2-lat1), math.radians(lon2-lon1)
    a = math.sin(dlat/2)**2+math.cos(math.radians(lat1))*math.cos(math.radians(lat2))*math.sin(dlon/2)**2
    return R*2*math.asin(math.sqrt(a))

def main_keyboard(language, is_admin=False, uid=None):
    # MUHIM: is_admin default False — bu funksiya boshqa fayllarda
    # (salary_handlers.py, attendance_handlers.py, registration_handlers.py)
    # ko'p joyda faqat main_keyboard(til) deb chaqiriladi. Default qiymat
    # shu chaqiruvlarning birontasini o'zgartirmasdan ishlashini ta'minlaydi.
    #
    # "📊 Hisobotlar va to'lovlar" tugmasi HAMMA foydalanuvchilarga
    # ko'rinadi (2026-08 yashirish bekor qilindi — postawchiklar uchun ham
    # kerak). Bosilganda:
    #   - Admin       → admin hisobotlar menyusi (REPORTS_MENU)
    #   - Postawchik  → o'z firma hisoboti (_send_firm_direct_report)
    #   - Oddiy user  → "ro'yxatdan o'tmagan" xabari
    rows = [
        [T[language]["search_btn"]],
        [T[language]["reports_btn"]],
        [T[language]["channel_btn"]],
    ]
    if is_admin:
        # Murojaat — ruxsat matritsasiga qarab (uid berilsa tekshiriladi)
        if uid is None or has_panel(uid, "murojaat"):
            rows.append([T[language]["appeal_btn"]])
        rows.append([T[language]["chat_btn"]])     # Telegram chat — faqat admin
        rows.append([T[language]["admin_panel_btn"]])
    rows.append([T[language]["lang_btn"]])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)

def admin_panel_keyboard(language, uid=None, is_super=False):
    """
    Admin uchun "⚙️ Admin panel" submenyusi.
    uid berilsa — faqat ruxsat etilgan panellar ko'rsatiladi (permission matrix).
    Super admin hamma panelni ko'radi + "👥 Adminlar" tugmasi.
    """
    # Ruxsat tekshiruvi
    def _can(panel_key):
        if uid is not None:
            return has_panel(uid, panel_key)
        return is_super or True  # eski is_super parametri bilan chaqirilganda

    rows = []
    row1 = []
    if _can("davomat"):
        row1.append(T[language]["attendance_btn"])
    if _can("royxat"):
        row1.append(T[language]["register_btn"])
    if row1:
        rows.append(row1)

    row2 = []
    # Hisobotlar tugmasi — agar subpanellardan biri ruxsat etilgan bo'lsa
    if _can("hisobot_olish") or _can("hisobot_yuklash") or _can("firma_qoshish"):
        row2.append(T[language]["reports_btn"])
    if _can("eksklyuziv"):
        row2.append(T[language]["eksklyuziv_btn"])
    if row2:
        rows.append(row2)

    # Super admin uchun Adminlar boshqaruvi
    if uid == SUPER_ADMIN_ID or is_super:
        rows.append(["👥 Adminlar" if language == "uz" else "👥 Администраторы"])

    rows.append([T[language]["back"]])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)

def firm_reports_keyboard(language, is_admin=False, uid=None):
    """
    "📊 Hisobotlar va to'lovlar" tugmasi bosilganda ochiladigan submenyu.
    uid berilsa — ruxsat matritsasiga qarab tugmalar ko'rsatiladi.
    - "📊 Hisobot olish"   → hisobot_olish ruxsati (yoki non-admin hamma uchun)
    - "📥 Hisobot yuklash" → hisobot_yuklash ruxsati
    - "➕ Firma qo'shish"  → firma_qoshish ruxsati
    - "⬅️ Orqaga"         → asosiy menyuga qaytish
    """
    rows = []
    # Oddiy foydalanuvchilar (postawchiklar) uchun ham hisobot olish ko'rinadi
    if not is_admin or uid is None or has_panel(uid, "hisobot_olish"):
        rows.append([T[language]["get_report_btn"]])
    if is_admin and (uid is None or has_panel(uid, "hisobot_yuklash")):
        rows.append([T[language]["upload_report_btn"]])
    if is_admin and (uid is None or has_panel(uid, "firma_qoshish")):
        rows.append(["➕ Firma qo'shish" if language == "uz" else "➕ Добавить фирму"])
    rows.append([T[language]["back"]])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)


def search_keyboard(language, is_admin=False, uid=None):
    rows = [
        [T[language]["by_number"], T[language]["by_name"]],
        [T[language]["by_region"], T[language]["nearest"]],
        [T[language]["office_loc"], T[language]["excel_btn"]],
        [T[language]["map_btn"]],
    ]
    # "💊 Dori qidirish" — faqat zav.apteka, koordinator, mudir va adminlarga (TelegramID bo'yicha)
    try:
        from dori_qidiruv import can_see
        if can_see(uid):
            rows.append(["💊 Dori qidirish" if language == "uz" else "💊 Поиск лекарства"])
    except Exception:
        pass
    if is_admin:
        if language == "ru":
            rows.append(["➕ Добавить аптеку", "✏️ Редактировать аптеку"])
            rows.append(["📢 Отправить в канал"])
        else:
            rows.append(["➕ Dorixona qo'shish", "✏️ Dorixona tahrirlash"])
            rows.append(["📢 Kanalga yuborish"])
    rows.append([T[language]["back"]])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)

def back_keyboard(language):
    return ReplyKeyboardMarkup([[T[language]["back"]]], resize_keyboard=True)

async def safe_markdown_reply(msg, text, **kwargs):
    """
    Ba'zi filiallarning nomi/manzili/orientiri/koordinator kabi
    maydonlarida Markdown'ga xos belgilar (*, _, [, ], ( , ) va h.k.)
    muvozanatsiz kelib qolishi mumkin — bunday holda Telegram
    parse_mode="Markdown" bilan matnni butunlay RAD ETADI (BadRequest:
    "Can't parse entities"). Bu xato hech qayerda ushlanmagani sababli,
    foydalanuvchiga oldin yuborilgan LOKATSIYA ko'rinadi-yu, MA'LUMOTLAR
    matni esa umuman yetib bormay qoladi ("faqat lokatsiya chiqyapti"
    degan holat aynan shundan kelib chiqadi).

    Shu funksiya avval Markdown bilan urinadi; xato chiqsa, formatlashsiz
    (parse_mode'siz) oddiy matn sifatida DARHOL qayta yuboradi — shunda
    ma'lumot HAR DOIM yetib boradi, faqat qalin/link formatlash
    ko'rinmasligi mumkin (bu ancha yaxshi, chunki hech narsa yo'qolmaydi).
    """
    try:
        return await msg.reply_text(text, parse_mode="Markdown", **kwargs)
    except Exception as e:
        print(f"[SAFE_MARKDOWN] Markdown xato, oddiy matn bilan qayta yuborilmoqda: {e}")
        try:
            return await msg.reply_text(text, **kwargs)
        except Exception as e2:
            print(f"[SAFE_MARKDOWN] Oddiy matn ham yuborilmadi: {e2}")
            return None

async def send_card(msg, row, language):
    text = format_card(row, language)
    lat = str(row.get("Latitude","")).strip()
    lon = str(row.get("Longitude","")).strip()
    phone = str(row.get("Telefon","")).strip()
    has_coords = lat not in ["","nan"] and lon not in ["","nan"]

    if has_coords:
        loc_msg = await msg.reply_location(latitude=float(lat), longitude=float(lon))
        kb = get_map_buttons(lat, lon, language, phone)
        await safe_markdown_reply(loc_msg, text, reply_markup=kb)
    else:
        kb = get_buttons_no_map(language, phone)
        if kb:
            await safe_markdown_reply(msg, text, reply_markup=kb)
        else:
            await safe_markdown_reply(msg, text)

async def start(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    # MUHIM: bot GURUH/KANAL chatiga qo'shilganda ham /start (yoki
    # ConversationHandler'ning "istalgan xabar /start bosilgandek qayta
    # tiklansin" fallback'i) o'sha yerda ham ishga tushib, guruh ichida
    # til tanlash tugmasi va asosiy menyuni ko'rsatib yuborishi mumkin edi
    # — bu shaxsiy ma'lumot (ro'yxatdan o'tish, maosh) bilan ishlaydigan
    # botda GURUHDA ko'rinishi noto'g'ri. Shu sababli bot faqat SHAXSIY
    # (private) chatda javob beradi.
    #
    # DIQQAT: shu tuzatishdan OLDIN /start bosilgan guruh/kanal-muhokama
    # chatlarida ReplyKeyboardMarkup (pastdagi tugmalar) allaqachon shu
    # chatga "yopishib" qolgan bo'lishi mumkin — Telegram bunday
    # klaviaturani avtomatik olib tashlamaydi, uni FAQAT ReplyKeyboardRemove
    # bilan birga xabar yuborib tozalash mumkin. Shu sababli faqat "hech
    # narsa qilmaslik" YETARLI EMAS — eski, allaqachon ko'rinib turgan
    # tugmalarni ham faol ravishda tozalaymiz.
    if update.effective_chat and update.effective_chat.type != "private":
        if update.message:
            await update.message.reply_text(
                "ℹ️ Ushbu bot faqat shaxsiy (private) xabar orqali ishlaydi.\n"
                "Iltimos, botga shaxsan yozing.",
                reply_markup=ReplyKeyboardRemove(),
            )
        return ConversationHandler.END

    ctx.user_data.clear()
    kb = InlineKeyboardMarkup([[
        InlineKeyboardButton("🇺🇿 O'zbek", callback_data="lang_uz"),
        InlineKeyboardButton("🇷🇺 Русский", callback_data="lang_ru")
    ]])
    await update.message.reply_text(T["uz"]["welcome"], reply_markup=kb, parse_mode="Markdown")
    return LANG

async def set_lang(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    language = q.data.split("_")[1]
    ctx.user_data["lang"] = language
    uid = update.effective_user.id
    is_admin = uid in ADMIN_IDS
    await q.message.reply_text(T[language]["menu"], reply_markup=main_keyboard(language, is_admin, uid=uid), parse_mode="Markdown")
    return MENU

async def menu_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    # Sessiya yo'q bo'lsa — avtomatik tiklash
    if not ctx.user_data.get("lang"):
        ctx.user_data["lang"] = "uz"
    language = get_lang(ctx)
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = update.message.text
    if txt is None:
        await update.message.reply_text(T[language]["menu"], reply_markup=main_keyboard(language, is_admin), parse_mode="Markdown")
        return MENU

    if txt == T[language]["lang_btn"]:
        kb = InlineKeyboardMarkup([[
            InlineKeyboardButton("🇺🇿 O'zbek", callback_data="lang_uz"),
            InlineKeyboardButton("🇷🇺 Русский", callback_data="lang_ru")
        ]])
        await update.message.reply_text(T[language]["welcome"], reply_markup=kb, parse_mode="Markdown")
        return LANG

    elif txt == T[language]["search_btn"]:
        await update.message.reply_text(T[language]["search_menu"],
                                         reply_markup=search_keyboard(language, is_admin, uid=update.effective_user.id), parse_mode="Markdown")
        return SEARCH_MENU

    elif is_admin and txt == T[language]["appeal_btn"]:
        return await appeal_menu_enter(update, ctx)

    elif is_admin and txt == T[language]["admin_panel_btn"]:
        uid = update.effective_user.id
        await update.message.reply_text(T[language]["admin_panel_menu"],
                                         reply_markup=admin_panel_keyboard(language, uid=uid), parse_mode="Markdown")
        return ADMIN_PANEL

    elif txt == T[language]["reports_btn"]:
        # Yangi firma hisobotlari submenyusini ochish
        _uid_menu = update.effective_user.id if is_admin else None
        await update.message.reply_text(
            "📊 *Hisobotlar*\n\nBo'limni tanlang:" if language == "uz"
            else "📊 *Отчёты*\n\nВыберите раздел:",
            parse_mode="Markdown",
            reply_markup=firm_reports_keyboard(language, is_admin, uid=_uid_menu),
        )
        return FIRM_REPORTS_MENU

    elif txt == T[language]["chat_btn"]:
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("💬 Chat", url=TELEGRAM_CHAT_LINK)]])
        await update.message.reply_text("💬 Telegram chatimizga xush kelibsiz!" if language == "uz" else "💬 Добро пожаловать в наш Telegram чат!", reply_markup=kb)
        return MENU

    elif txt == T[language]["channel_btn"]:
        kb = InlineKeyboardMarkup([[InlineKeyboardButton("📢 Kanal" if language == "uz" else "📢 Канал", url=TELEGRAM_CHANNEL_LINK)]])
        await update.message.reply_text("📢 Rasmiy kanalimiz:" if language == "uz" else "📢 Наш официальный канал:", reply_markup=kb)
        return MENU

    return MENU

async def firm_reports_menu_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    "📊 Hisobotlar va to'lovlar" tugmasi ochgan submenyusini boshqaradi.
    - "📊 Hisobot olish"   → postawchik hisoboti (yoki "murojaat qiling" xabari)
    - "📥 Hisobot yuklash" → admin: xlsx fayl yuklash (firm_report_enter)
    - "⬅️ Orqaga"         → asosiy menyuga qaytish
    """
    language = get_lang(ctx)
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = (update.message.text or "").strip()

    if txt == T[language]["back"]:
        await update.message.reply_text(
            T[language]["menu"],
            parse_mode="Markdown",
            reply_markup=main_keyboard(language, is_admin),
        )
        return MENU

    elif txt == T[language]["get_report_btn"]:
        if is_admin:
            # Admin — ixtiyoriy firma nomini kiritib ko'radi
            from telegram import ReplyKeyboardMarkup as _RKM
            back_txt = T[language]["back"]
            await update.message.reply_text(
                "🏢 Firma nomini yoki INN raqamini kiriting:"
                if language == "uz" else
                "🏢 Введите название фирмы или ИНН:",
                reply_markup=_RKM([[back_txt]], resize_keyboard=True),
            )
            return ADMIN_FIRM_REPORT_SEARCH
        # Firma vakili hisobot oladi
        from salary_handlers import get_firma_file_by_telegram_id, _send_firm_direct_report, FIRM_PHONE_WAIT
        from attendance import run_read
        try:
            firm_info = await run_read(get_firma_file_by_telegram_id, update.effective_user.id)
        except Exception as e:
            print(f"[FIRM REPORT] firm_reports_menu_handler xato: {e}")
            firm_info = None
        if firm_info:
            return await _send_firm_direct_report(update, ctx, firm_info, from_menu=True)
        # TelegramID topilmadi — @username bo'yicha tekshirish
        user_uname = update.effective_user.username
        if user_uname:
            from salary_handlers import get_firma_file_by_username, save_firma_telegram_id_by_username
            from attendance import run_read, run_write
            try:
                firm_info_u = await run_read(get_firma_file_by_username, user_uname)
            except Exception:
                firm_info_u = None
            if firm_info_u:
                try:
                    await run_write(save_firma_telegram_id_by_username, user_uname, update.effective_user.id)
                except Exception:
                    pass
                return await _send_firm_direct_report(update, ctx, firm_info_u, from_menu=True)
        # Username ham topilmadi — telefon raqami so'rash
        from telegram import KeyboardButton, ReplyKeyboardMarkup as _RKM
        back_txt_s = T[language]["back"]
        kb = _RKM(
            [[KeyboardButton(
                "📱 Telefon raqamimni yuborish" if language == "uz" else "📱 Отправить мой номер",
                request_contact=True,
            )],
             [back_txt_s]],
            resize_keyboard=True,
        )
        await update.message.reply_text(
            "📱 Hisobot olish uchun telefon raqamingizni yuboring.\n\n"
            "_(Pastdagi tugmani bosing)_"
            if language == "uz" else
            "📱 Для получения отчёта отправьте ваш номер телефона.\n\n"
            "_(Нажмите кнопку ниже)_",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return FIRM_PHONE_WAIT

    elif txt == T[language]["upload_report_btn"]:
        # Hisobot yuklash — parol orqali hamma kirishi mumkin (admin uchun parol so'ralmaydi)
        ctx.user_data["firm_upload_from_new_menu"] = True
        if is_admin:
            # Admin: avval oy tanlash
            from salary_handlers import _recent_months, _month_display
            ctx.user_data["upload_flow"] = "individual"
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
        from salary_handlers import firm_report_enter
        return await firm_report_enter(update, ctx)

    elif is_admin and txt in ("➕ Firma qo'shish", "➕ Добавить фирму"):
        # Admin yangi firma qo'shadi
        back_txt_s = T[language]["back"]
        from telegram import ReplyKeyboardMarkup as _RKM
        await update.message.reply_text(
            "🏢 *Yangi firma qo'shish*\n\n"
            "Firma nomini kiriting:\n"
            "_(To'lovlar varag'idagi nom bilan bir xil bo'lishi kerak)_"
            if language == "uz" else
            "🏢 *Добавление новой фирмы*\n\n"
            "Введите название фирмы:\n"
            "_(Должно совпадать с названием в листе «To'lovlar»)_",
            parse_mode="Markdown",
            reply_markup=_RKM([[back_txt_s]], resize_keyboard=True),
        )
        return FIRM_ADD_NAME

    # Tanilmagan matn
    _uid_frm = update.effective_user.id if is_admin else None
    await update.message.reply_text(
        "📊 Bo'limni tanlang:" if language == "uz" else "📊 Выберите раздел:",
        reply_markup=firm_reports_keyboard(language, is_admin, uid=_uid_frm),
    )
    return FIRM_REPORTS_MENU


async def admin_panel_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """
    "⚙️ Admin panel" tugmasi bosilgandan keyin ochiladigan submenyuni
    boshqaradi. MUHIM: bu yerda ham is_admin tekshiruvi takrorlanadi —
    chunki nazariy jihatdan (masalan eski, admin bo'lmagan foydalanuvchi
    biror sabab bilan shu holatga tushib qolsa) himoyasiz qolmasligi
    uchun. Har bir bo'lim tugmasi avvalgi, allaqachon sinovdan o'tgan
    funksiyalarga (att_enter, register_enter va h.k.) o'zgarishsiz
    yo'naltiriladi — faqat qaysi tugma orqali chaqirilishi o'zgargan.
    """
    language = get_lang(ctx)
    uid = update.effective_user.id
    is_admin = uid in ADMIN_IDS
    txt = update.message.text

    if txt == T[language]["back"]:
        await update.message.reply_text(T[language]["menu"], reply_markup=main_keyboard(language, is_admin, uid=uid), parse_mode="Markdown")
        return MENU

    if not is_admin:
        await update.message.reply_text(T[language]["menu"], reply_markup=main_keyboard(language, is_admin, uid=uid), parse_mode="Markdown")
        return MENU

    if txt == T[language]["attendance_btn"] and has_panel(uid, "davomat"):
        return await att_enter(update, ctx)

    elif txt == T[language]["register_btn"] and has_panel(uid, "royxat"):
        return await register_enter(update, ctx)

    elif txt == T[language]["reports_btn"] and (
            has_panel(uid, "hisobot_olish") or
            has_panel(uid, "hisobot_yuklash") or
            has_panel(uid, "firma_qoshish")):
        return await reports_menu_enter(update, ctx)

    elif txt == T[language]["eksklyuziv_btn"] and has_panel(uid, "eksklyuziv"):
        return await cmd_eksklyuziv(update, ctx)

    elif uid == SUPER_ADMIN_ID and txt in ("👥 Adminlar", "👥 Администраторы"):
        return await admin_list_enter(update, ctx)

    return ADMIN_PANEL

async def search_menu_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = get_lang(ctx)
    is_admin = update.effective_user.id in ADMIN_IDS
    txt = update.message.text

    if txt == T[language]["back"]:
        await update.message.reply_text(T[language]["menu"], reply_markup=main_keyboard(language, is_admin), parse_mode="Markdown")
        return MENU

    elif txt in ("💊 Dori qidirish", "💊 Поиск лекарства"):
        from dori_qidiruv import dori_search_enter
        return (await dori_search_enter(update, ctx)) or SEARCH_MENU

    elif is_admin and txt in ("➕ Dorixona qo'shish", "➕ Добавить аптеку"):
        return await dorixona_add_start(update, ctx)

    elif is_admin and txt in ("✏️ Dorixona tahrirlash", "✏️ Редактировать аптеку"):
        return await dorixona_edit_start(update, ctx)

    elif is_admin and txt in ("📢 Kanalga yuborish", "📢 Отправить в канал"):
        return await dorixona_kanal_start(update, ctx)

    elif txt == T[language]["nearest"]:
        kb = ReplyKeyboardMarkup([
            [KeyboardButton(T[language]["loc_btn"], request_location=True)],
            [T[language]["back"]]
        ], resize_keyboard=True)
        await update.message.reply_text(T[language]["send_loc"], reply_markup=kb)
        return LOCATION_WAIT

    elif txt == T[language]["by_region"]:
        buttons = []
        row_btns = []
        for i, vil in enumerate(VILOYATLAR.keys()):
            row_btns.append(InlineKeyboardButton(vil, callback_data=f"vil_{i}"))
            if len(row_btns) == 2:
                buttons.append(row_btns)
                row_btns = []
        if row_btns: buttons.append(row_btns)
        await update.message.reply_text(T[language]["select_viloyat"],
                                         reply_markup=InlineKeyboardMarkup(buttons))
        return SELECT_REGION

    elif txt in [T[language]["by_number"], T[language]["by_name"]]:
        ctx.user_data["stype"] = "number" if txt == T[language]["by_number"] else "name"
        prompt = T[language]["enter_number"] if ctx.user_data["stype"] == "number" else T[language]["enter_name"]
        await update.message.reply_text(prompt, reply_markup=back_keyboard(language), parse_mode="Markdown")
        return SEARCH_INPUT

    elif txt == T[language]["map_btn"]:
        kb = InlineKeyboardMarkup([[
            InlineKeyboardButton("🗺 Google My Maps", url=MY_MAPS_URL)
        ]])
        await update.message.reply_text(
            "🗺 Barcha filiallarni kartada ko'rish:" if language == "uz" else "🗺 Все филиалы на карте:",
            reply_markup=kb
        )
        return SEARCH_MENU

    elif txt == T[language]["office_loc"]:
        kb = get_map_buttons(str(OFFICE_LAT), str(OFFICE_LON), language)
        await update.message.reply_location(latitude=OFFICE_LAT, longitude=OFFICE_LON)
        await update.message.reply_text(T[language]["office_title"], parse_mode="Markdown", reply_markup=kb)
        return SEARCH_MENU

    elif txt == T[language]["excel_btn"]:
        try:
            import io as _io
            # Faqat Sheet1 (load_df) — butun jadvalni yuklab olmaslik uchun
            df_all = load_df()
            # Faqat kerakli ustunlar
            cols = ["Filial №", "Nomi (RU)", "Manzil (RU)", "Telefon"]
            cols_exist = [c for c in cols if c in df_all.columns]
            df_excel = df_all[cols_exist].copy()
            df_excel["Filial №"] = df_excel["Filial №"].astype(str).str.replace(r"\.0$","",regex=True)
            # Excel faylga yozish
            output = _io.BytesIO()
            with pd.ExcelWriter(output, engine="openpyxl") as writer:
                df_excel.to_excel(writer, index=False, sheet_name="Filiallar")
            output.seek(0)
            await update.message.reply_document(
                output,
                filename="filiallar.xlsx",
                caption=T[language]["excel_cap"]
            )
        except Exception as e:
            print(f"Excel xato: {e}")
            await update.message.reply_text("❌ Xatolik yuz berdi!" if language == "uz" else "❌ Произошла ошибка!")
        return SEARCH_MENU

    return SEARCH_MENU

async def send_list_page(msg, ctx, language):
    records = ctx.user_data.get("list_df", [])
    page = ctx.user_data.get("list_page", 0)
    total = len(records)
    start = page * PAGE_SIZE
    end = min(start + PAGE_SIZE, total)
    chunk = records[start:end]

    col = "Nomi (UZ)" if language == "uz" else "Nomi (RU)"
    text = T[language]["list_title"].format(start=start+1, end=end, total=total) + "\n\n"
    buttons = []
    for i, row in enumerate(chunk):
        nomi = str(row.get(col, ""))[:25]
        filial = str(row.get("filial_no",""))
        label = f"#{filial} — {nomi}" if filial not in ["","nan"] else nomi
        buttons.append([InlineKeyboardButton(label, callback_data=f"list_{start+i}")])

    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton(T[language]["prev"], callback_data="listpage_prev"))
    if end < total:
        nav.append(InlineKeyboardButton(T[language]["next"], callback_data="listpage_next"))
    if nav: buttons.append(nav)
    buttons.append([InlineKeyboardButton(T[language]["back"], callback_data="listpage_back")])

    await msg.reply_text(text, reply_markup=InlineKeyboardMarkup(buttons), parse_mode="Markdown")

async def list_page_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    language = get_lang(ctx)

    if q.data == "listpage_prev":
        ctx.user_data["list_page"] = max(0, ctx.user_data.get("list_page",0) - 1)
        await q.message.delete()
        await send_list_page(q.message, ctx, language)
        return LIST_PAGE
    elif q.data == "listpage_next":
        ctx.user_data["list_page"] = ctx.user_data.get("list_page",0) + 1
        await q.message.delete()
        await send_list_page(q.message, ctx, language)
        return LIST_PAGE
    elif q.data == "listpage_back":
        is_admin = update.effective_user.id in ADMIN_IDS
        await q.message.reply_text(T[language]["menu"], reply_markup=main_keyboard(language, is_admin), parse_mode="Markdown")
        return MENU
    elif q.data.startswith("list_"):
        idx = int(q.data.split("_")[1])
        records = ctx.user_data.get("list_df", [])
        if idx < len(records):
            await send_card(q.message, records[idx], language)
        return LIST_PAGE

    return LIST_PAGE

async def search_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = get_lang(ctx)
    txt = update.message.text.strip()
    if txt == T[language]["back"]:
        await update.message.reply_text(T[language]["search_menu"],
                                         reply_markup=search_keyboard(language, update.effective_user.id in ADMIN_IDS, uid=update.effective_user.id), parse_mode="Markdown")
        return SEARCH_MENU

    df = load_df()
    if df.empty:
        await update.message.reply_text("❌ Ma'lumotlar bazasi topilmadi!")
        return SEARCH_MENU

    # Avtomatik aniqlash: raqam yoki nom
    stype = ctx.user_data.get("stype","name")
    if txt.strip().isdigit():
        stype = "number"

    if stype == "number":
        query_no = clean_number(txt)
        results = df[df["filial_no"] == query_no]
        if results.empty:
            results = df[df["filial_no"].str.contains(query_no, na=False)]
    else:
        variants = search_variants(txt)
        mask = pd.Series([False]*len(df), index=df.index)
        for v in variants:
            mask = mask | df["Nomi (UZ)"].str.contains(v, case=False, na=False)
            mask = mask | df["Nomi (RU)"].str.contains(v, case=False, na=False)
        results = df[mask]
        if results.empty:
            all_names = df["Nomi (UZ)"].tolist() + df["Nomi (RU)"].tolist()
            matches = fuzz_process.extract(txt, all_names, limit=5)
            good = [m[0] for m in matches if m[1] >= 45]
            if good:
                await update.message.reply_text(T[language]["similar"])
                results = df[df["Nomi (UZ)"].isin(good) | df["Nomi (RU)"].isin(good)]

    if results.empty:
        await update.message.reply_text(T[language]["not_found"])
        return SEARCH_INPUT

    if len(results) == 1:
        await send_card(update.message, results.iloc[0].to_dict(), language)
        await update.message.reply_text(
            "🔍 Keyingi qidiruv uchun yozing:" if language == "uz" else "🔍 Введите следующий запрос:",
            reply_markup=back_keyboard(language)
        )
        return SEARCH_INPUT

    ctx.user_data["results"] = results.to_dict("records")
    col = "Nomi (UZ)" if language == "uz" else "Nomi (RU)"
    buttons = []
    for i, (_, row) in enumerate(results.head(10).iterrows()):
        nomi = str(row.get(col,""))[:25]
        filial = str(row.get("filial_no",""))
        label = f"#{filial} — {nomi}" if filial not in ["","nan"] else nomi
        buttons.append([InlineKeyboardButton(label, callback_data=f"sel_{i}")])
    await update.message.reply_text(T[language]["found_many"].format(n=len(results)),
                                     reply_markup=InlineKeyboardMarkup(buttons), parse_mode="Markdown")
    return SELECT_RESULT

async def select_result(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    language = get_lang(ctx)
    idx = int(q.data.split("_")[1])
    results = ctx.user_data.get("results",[])
    if idx < len(results):
        await send_card(q.message, results[idx], language)
    await q.message.reply_text(
        "🔍 Keyingi qidiruv uchun yozing:" if language == "uz" else "🔍 Введите следующий запрос:",
        reply_markup=back_keyboard(language)
    )
    return SEARCH_INPUT

async def location_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    language = get_lang(ctx)
    if update.message.text == T[language]["back"]:
        await update.message.reply_text(T[language]["search_menu"],
                                         reply_markup=search_keyboard(language, update.effective_user.id in ADMIN_IDS, uid=update.effective_user.id), parse_mode="Markdown")
        return SEARCH_MENU
    if not update.message.location: return LOCATION_WAIT

    ulat = update.message.location.latitude
    ulon = update.message.location.longitude
    df = load_df()
    df["_lat"] = pd.to_numeric(df.get("Latitude", pd.Series(dtype=float)), errors="coerce")
    df["_lon"] = pd.to_numeric(df.get("Longitude", pd.Series(dtype=float)), errors="coerce")
    valid = df.dropna(subset=["_lat","_lon"]).copy()

    if valid.empty:
        await update.message.reply_text("❌ Koordinatalar hali kiritilmagan!")
        await update.message.reply_text(T[language]["search_menu"], reply_markup=search_keyboard(language, update.effective_user.id in ADMIN_IDS, uid=update.effective_user.id), parse_mode="Markdown")
        return SEARCH_MENU

    valid["_dist"] = valid.apply(lambda r: haversine(ulat,ulon,r["_lat"],r["_lon"]), axis=1)
    for _, row in valid.nsmallest(3,"_dist").iterrows():
        r = row.to_dict()
        text = format_card(r, language) + f"\n📏 {row['_dist']:.1f} {T[language]['km']}"
        lat, lon = str(row["_lat"]), str(row["_lon"])
        kb = get_map_buttons(lat, lon, language)
        # AVVAL lokatsiya, KEYIN ma'lumotlar (matn) chiqishi kerak — foydalanuvchi
        # so'roviga ko'ra tartib o'zgartirildi (send_card()dagi tartib bilan bir xil).
        loc_msg = await update.message.reply_location(latitude=row["_lat"], longitude=row["_lon"])
        await safe_markdown_reply(loc_msg, text, reply_markup=kb)

    await update.message.reply_text(T[language]["search_menu"], reply_markup=search_keyboard(language, update.effective_user.id in ADMIN_IDS, uid=update.effective_user.id), parse_mode="Markdown")
    return SEARCH_MENU

async def select_region(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    language = get_lang(ctx)
    vil_idx = int(q.data.split("_")[1])
    vil_name = list(VILOYATLAR.keys())[vil_idx]
    ctx.user_data["viloyat"] = vil_name
    tumanlar = VILOYATLAR[vil_name]

    buttons = [[InlineKeyboardButton(T[language]["all_districts"], callback_data="tuman_all")]]
    row_btns = []
    for i, tuman in enumerate(tumanlar):
        row_btns.append(InlineKeyboardButton(tuman, callback_data=f"tuman_{i}"))
        if len(row_btns) == 2:
            buttons.append(row_btns)
            row_btns = []
    if row_btns: buttons.append(row_btns)
    await q.message.reply_text(f"📍 *{vil_name}*\n{T[language]['select_tuman']}",
                                 reply_markup=InlineKeyboardMarkup(buttons), parse_mode="Markdown")
    return SELECT_DISTRICT

async def select_district(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    q = update.callback_query
    await q.answer()
    language = get_lang(ctx)
    vil_name = ctx.user_data.get("viloyat","")
    tumanlar = VILOYATLAR.get(vil_name, [])
    df = load_df()

    if q.data == "tuman_all":
        lower_t = [t.lower() for t in tumanlar]
        results = df[df["Hudud (RU)"].str.lower().isin(lower_t)]
    else:
        tuman_idx = int(q.data.split("_")[1])
        tuman_name = tumanlar[tuman_idx]
        results = df[df["Hudud (RU)"].str.lower() == tuman_name.lower()]

    if results.empty:
        await q.message.reply_text(T[language]["not_found"])
        await q.message.reply_text(T[language]["search_menu"], reply_markup=search_keyboard(language, update.effective_user.id in ADMIN_IDS, uid=update.effective_user.id), parse_mode="Markdown")
        return SEARCH_MENU

    if len(results) <= 3:
        for _, row in results.iterrows():
            await send_card(q.message, row.to_dict(), language)
        await q.message.reply_text(T[language]["search_menu"], reply_markup=search_keyboard(language, update.effective_user.id in ADMIN_IDS, uid=update.effective_user.id), parse_mode="Markdown")
        return SEARCH_MENU

    ctx.user_data["results"] = results.to_dict("records")
    col = "Nomi (UZ)" if language == "uz" else "Nomi (RU)"
    buttons = []
    for i, (_, row) in enumerate(results.head(15).iterrows()):
        nomi = str(row.get(col,""))[:25]
        filial = str(row.get("filial_no",""))
        label = f"#{filial} — {nomi}" if filial not in ["","nan"] else nomi
        buttons.append([InlineKeyboardButton(label, callback_data=f"sel_{i}")])
    await q.message.reply_text(T[language]["found_many"].format(n=len(results)),
                                 reply_markup=InlineKeyboardMarkup(buttons), parse_mode="Markdown")
    return SELECT_RESULT


# Necha daqiqada bir marta avtomatik sinxronlansin (Railway'da
# AUTO_SYNC_MINUTES environment o'zgaruvchisi orqali o'zgartirish mumkin,
# kod qayta yozilmasin uchun).
AUTO_SYNC_MINUTES = int(os.getenv("AUTO_SYNC_MINUTES", "5"))


async def auto_sync_job():
    """
    Har AUTO_SYNC_MINUTES daqiqada (standart: 5) ishga tushadi.

    "Farmatsevtlar" varag'idagi o'zgarishlarni (yangi xodim, filial/lavozim
    almashishi, ishdan bo'shash) ikkala joyga ham ko'chiradi:
    1) joriy oy "Davomat" varag'i — sync_pharmacists() (attendance.py)
    2) "Oylik" va "Aksiya" varaqlari — sync_oylik_sheet() (salary_handlers.py)

    MUHIM: avval bu funksiya yozilgan edi, lekin hech qayerda chaqirilmas
    edi (APScheduler import qilingan, lekin ishga tushirilmagan) — shuning
    uchun avtomatik sinxronizatsiya amalda HECH QACHON ishlamas edi.
    Endi main()dagi _post_init() orqali ishga tushiriladi.
    """
    from datetime import datetime, timezone, timedelta
    UZ_TZ = timezone(timedelta(hours=5))
    now = datetime.now(UZ_TZ)
    print(f"[AUTO SYNC] Boshlandi: {now.strftime('%d.%m.%Y %H:%M:%S')}")

    try:
        from attendance import sync_pharmacists, run_write
        results = await run_write(sync_pharmacists)
        if results.get("error"):
            print(f"[AUTO SYNC] Davomat xato: {results['error']}")
        else:
            added = len(results.get('added', []))
            updated = len(results.get('updated', []))
            removed = len(results.get('removed', []))
            print(f"[AUTO SYNC] Davomat: +{added} yangi, ~{updated} o'zgardi, -{removed} o'chirildi")
    except Exception as e:
        print(f"[AUTO SYNC] Davomat xato: {e}")

    try:
        from salary_handlers import sync_oylik_sheet
        res2 = await run_write(sync_oylik_sheet)
        if res2.get("error"):
            print(f"[AUTO SYNC] Oylik xato: {res2['error']}")
        else:
            oylik_added = len(res2.get('oylik', {}).get('added', []))
            oylik_removed = len(res2.get('oylik', {}).get('removed', []))
            aksiya_added = len(res2.get('aksiya', {}).get('added', []))
            aksiya_removed = len(res2.get('aksiya', {}).get('removed', []))
            print(f"[AUTO SYNC] Oylik: +{oylik_added}/-{oylik_removed} ta, Aksiya: +{aksiya_added}/-{aksiya_removed} ta")
            if res2.get("aksiya_error"):
                print(f"[AUTO SYNC] Aksiya xato: {res2['aksiya_error']}")
    except Exception as e:
        print(f"[AUTO SYNC] Oylik xato: {e}")

    print(f"[AUTO SYNC] Tugadi: {datetime.now(UZ_TZ).strftime('%d.%m.%Y %H:%M:%S')}")


async def _post_init(app: Application):
    """
    Application.initialize() dan keyin, TO'G'RI ishga tushgan asyncio
    event loop ICHIDA chaqiriladi (buni main() ichida to'g'ridan-to'g'ri
    qilib bo'lmaydi — u yerda run_polling() hali loop'ni boshlamagan
    bo'ladi, va AsyncIOScheduler noto'g'ri/mavjud bo'lmagan loop'ga
    ulanib qolishi mumkin edi).
    """
    scheduler = AsyncIOScheduler()
    scheduler.add_job(
        auto_sync_job,
        "interval",
        minutes=AUTO_SYNC_MINUTES,
        id="auto_sync_job",
        misfire_grace_time=60,
        coalesce=True,
        max_instances=1,
    )
    scheduler.start()
    app.bot_data["scheduler"] = scheduler
    print(f"✅ Avto-sinxronizatsiya ishga tushdi (har {AUTO_SYNC_MINUTES} daqiqada)")

    # Admin ruxsatlar matritsasini Sheet dan yuklaymiz
    try:
        from salary_handlers import reload_admin_permissions as _reload_perms
        _reload_perms()
        print(f"✅ Adminlar yuklandi: {ADMIN_IDS}")
        print(f"✅ Ruxsatlar: {ADMIN_PERMISSIONS}")
    except Exception as _e:
        print(f"⚠️ Admin yuklashda xato: {_e}")


def main():
    app = (
        Application.builder()
        .token(TOKEN)
        .concurrent_updates(256)
        .post_init(_post_init)
        .build()
    )
    conv = ConversationHandler(
        # MUHIM: MessageHandler(filters.ALL, start) ham entry_points ga
        # qo'shilgan. Sabab: ConversationHandler holati xotirada (RAM)
        # saqlanadi va persistence ulanmagan — shuning uchun bot qayta
        # deploy qilinganda (Railway process qayta ishga tushganda) barcha
        # foydalanuvchilarning suhbat holati yo'qoladi. Agar shu holatda
        # kimdir eski klaviaturadagi biror tugmani bossa (masalan "✅
        # Keldi"), bu matn faqat "/start" ga mos keladigan entry_point
        # bilan tanilmagani uchun bot HECH NARSA javob bermay qolar edi.
        # Endi har qanday xabar — hatto suhbat holati topilmasa ham —
        # avtomatik "/start" bosilgandek qayta tiklanadi.
        # MUHIM: MessageHandler(filters.ALL & ~filters.COMMAND, start) shu
        # yerda, entry_points ICHIDA turishi SHART. Buning sababi: faqat
        # ConversationHandler'ning O'Z mexanizmi orqali chaqirilgan entry
        # point handler natijasi (qaytargan holat) to'g'ri "eslab qolinadi"
        # (conv._conversations ichiga yoziladi). Avval bu funksiyani
        # ALOHIDA guruh (group=1) orqali to'g'ridan-to'g'ri chaqirib
        # ko'rgan edik — bu holat EKRANDA ko'rinsa ham, ConversationHandler
        # buni "bilmay qolar edi", va keyingi bosilgan tugma (masalan til
        # tanlash) hech kim tomonidan qabul qilinmay, botning "qotib
        # qolishi"ga sabab bo'lgan edi.
        # MUHIM: bu yerda faqat CommandHandler("start") qoladi. Suhbat
        # holatini avtomatik tiklash ("qaysidir tugma bosilsa /start
        # bosilgandek ishlasin") funksiyasini IKKI XIL usulda sinab
        # ko'rdik (avval alohida guruh orqali, keyin to'g'ridan-to'g'ri
        # entry_points orqali) — ikkalasi ham botni "faqat tilni
        # tanlang" degan cheksiz tsiklga tushirib qo'ydi. Shuning uchun
        # bu funksiyadan BUTUNLAY voz kechildi — botning barqaror
        # ishlashi bu "qulaylik"dan ancha muhimroq. Endi, agar bot
        # qayta ishga tushsa (redeploy), foydalanuvchi shunchaki "/start"
        # bosishi kerak bo'ladi — bu kichik va kamdan-kam uchraydigan
        # noqulaylik.
        entry_points=[
            CommandHandler("start", start),
        ],
        states={
            LANG: [CallbackQueryHandler(set_lang, pattern="^lang_")],
            MENU: [MessageHandler(filters.TEXT & ~filters.COMMAND, menu_handler)],
            ADMIN_PANEL: [MessageHandler(filters.TEXT & ~filters.COMMAND, admin_panel_handler)],
            **get_admin_mgmt_states(),
            FIRM_REPORTS_MENU: [MessageHandler(filters.TEXT & ~filters.COMMAND, firm_reports_menu_handler)],
            REPORTS_MENU: [MessageHandler(filters.TEXT & ~filters.COMMAND, reports_menu_handler)],
            SEARCH_MENU: [MessageHandler(filters.TEXT & ~filters.COMMAND, search_menu_handler)],
            SEARCH_INPUT: [MessageHandler(filters.TEXT & ~filters.COMMAND, search_handler)],
            **get_dori_states(),
            SELECT_RESULT: [CallbackQueryHandler(select_result, pattern="^sel_")],
            SELECT_REGION: [CallbackQueryHandler(select_region, pattern="^vil_")],
            SELECT_DISTRICT: [
                CallbackQueryHandler(select_district, pattern="^tuman_"),
                CallbackQueryHandler(select_result, pattern="^sel_"),
            ],
            LIST_PAGE: [
                CallbackQueryHandler(list_page_handler, pattern="^list"),
            ],
            LOCATION_WAIT: [
                MessageHandler(filters.LOCATION, location_handler),
                MessageHandler(filters.TEXT & ~filters.COMMAND, location_handler),
            ],
            **get_att_states(),
            **get_reg_states(),
            **get_sal_states(),
            **get_eks_states(),
        },
        fallbacks=[
            CommandHandler("start", start),
            # MUHIM: filters.ALL o'rniga filters.ALL & ~filters.COMMAND —
            # aks holda /sync_oylik, /calc_hours kabi ConversationHandler
            # tashqarisida ro'yxatdan o'tgan admin buyruqlari, agar
            # foydalanuvchi biror suhbat holatida bo'lsa (masalan
            # REPORTS_MENU), shu yerda "ushlanib qolib", bot tilni
            # tanlashga qaytadan qaytib ketardi — buyruqning o'ziga
            # umuman yetib bormasdi.
            MessageHandler(filters.ALL & ~filters.COMMAND, start),
        ],
        allow_reentry=True,
    )
    app.add_handler(conv)

    # ── Murojaatga "Bajarildi/Bekor qilish" javobi (XAVFSIZ, alohida) ──
    # Bu ikkalasi ham ConversationHandler'dan MUSTAQIL ishlaydi — hech
    # qanday foydalanuvchi suhbat holatiga (ctx.user_data/conv state)
    # tegmaydi, faqat ctx.bot_data (vaqtinchalik, umumiy xotira) orqali
    # ishlaydi. Shu sababli asosiy botning ishlashiga hech qanday xavf
    # yo'q (avvalgi holatlardan farqli o'laroq).
    #
    # 1) Inline tugma bosilishi — pattern orqali aniq mos keladi, boshqa
    #    hech narsaga aralashmaydi, shuning uchun conv bilan bir xil
    #    guruhda (0), undan KEYIN qo'shiladi.
    app.add_handler(CallbackQueryHandler(appeal_response_button, pattern="^appealresp:"))

    # ── Admin boshqaruvi callback'lari (admin o'chirish) ──
    for _h in get_admin_mgmt_callbacks():
        app.add_handler(_h)

    # ── Оплата ёзиш — поставчик танлаш callback'лари (ConversationHandler'дан ташқарида) ──
    for _h in get_oplata_callback_handlers():
        app.add_handler(_h)

    # ── Эксклюзив перекидка тасдиқ callback'лари ──
    for _h in get_eks_callbacks():
        app.add_handler(_h)

    # 2) Izohni "ushlab olish" — bu esa CONV DAN OLDIN (group=-1) ishga
    #    tushishi kerak, chunki oddiy matn xabari. Agar bu foydalanuvchi
    #    uchun "kutilayotgan murojaat javobi" bo'lmasa, hech narsa
    #    qilmasdan xabarni ConversationHandler'ga o'tkazib yuboradi
    #    (ApplicationHandlerStop chaqirilmaydi). Faqat haqiqatan ham
    #    kutilayotgan bo'lsa — javobni ushlab, ConversationHandler'ga
    #    yetib bormasligi uchun ApplicationHandlerStop chaqiradi (bu —
    #    "ikki marta javob" xatosining oldini oladi, avvalgi tajribamiz
    #    asosida).
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, appeal_comment_catcher), group=-1)

    # ── Rasm orqali filial aniqlash + murojaat (OCR) ──────────────────────────
    # group=-2: img_appeal_text_catcher ConversationHandler'dan OLDIN ishlashi kerak
    from salary_handlers import get_photo_filial_handlers
    _photo_handlers = get_photo_filial_handlers()
    app.add_handler(_photo_handlers[0], group=1)   # PHOTO handler
    app.add_handler(_photo_handlers[1], group=0)   # imgappeal: callback
    app.add_handler(_photo_handlers[2], group=-2)  # text catcher (oldin ishla)


    print("✅ Vaksin Med bot ishga tushdi!")
    from telegram.ext import CommandHandler as CmdHandler
    app.add_handler(CmdHandler("init_month", cmd_init_month))
    app.add_handler(CmdHandler("calc_hours", cmd_calc_hours))
    app.add_handler(CmdHandler("sync_pharmacists", cmd_sync_pharmacists))
    app.add_handler(CmdHandler("fill_codes", cmd_fill_codes))
    app.add_handler(CmdHandler("fix_latlon", cmd_fix_latlon))
    app.add_handler(CmdHandler("fill_phones", cmd_fill_phones))
    app.add_handler(CmdHandler("send_salaries", cmd_send_salaries))
    app.add_handler(CmdHandler("eksklyuziv", cmd_eksklyuziv))
    app.add_handler(CmdHandler("sync_oylik", cmd_sync_oylik))

    # Vaqtinchalik: chat ID ni qaytaruvchi buyruq (PAYMENT_GROUP_ID topish uchun)
    async def cmd_chatid(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
        chat = update.effective_chat
        await ctx.bot.send_message(
            chat_id=update.effective_chat.id,
            text=f"Chat ID: `{chat.id}`\nTuri: {chat.type}\nNomi: {chat.title or chat.username or '—'}",
            parse_mode="Markdown",
        )
    app.add_handler(CmdHandler("chatid", cmd_chatid))

    # MUHIM: /add_filial_headers, /add_filial_headers_salary,
    # /reorder_lavozim_salary, /sync_all_filials_salary — bu 4 eski,
    # bir martalik buyruqning asl kodi loyihada topilmadi (register_handlers.py
    # boshqa fayl bilan adashib nusxalangan edi), shuning uchun ular BOTGA
    # QAYTA ULANMADI. Botning asosiy ishlashiga (registratsiya, davomat,
    # maosh, hisobotlar, murojaatlar, sinxronizatsiya) bu ta'sir qilmaydi.
    # MUHIM: allowed_updates ANIQ beriladi. Aks holda Telegram oxirgi marta
    # (masalan boshqa dastur setWebhook bilan) qo'yilgan ro'yxatni ishlatadi —
    # 2026-12 da Partner sayti ["message"] qo'ygani uchun tugma bosilishlari
    # (callback_query, til tanlash) botga umuman kelmay qolgan edi.
    app.run_polling(allowed_updates=Update.ALL_TYPES)

if __name__ == "__main__":
    main()
