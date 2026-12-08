"""
dori_qidiruv.py — "💊 Dori qidirish" bo'limi.

Zav.apteka, koordinator va adminlar dori nomini yozadi — bot Dori.pro
spravochnigidan (External API: /v1/references/goods) topib ko'rsatadi:
  • nomi va ishlab chiqaruvchisi
  • turi (белый / базовый / эксклюзив / серый / чёрный)
  • qaysi snabjenetsga qarashli

Railway Variables:
  DORI_API_TOKEN   — Dori.pro tokeni (ixtiyoriy; bo'lsa turi/snabjenets yangilanib turadi)
  DORI_X_SERVICE   — ixtiyoriy (standart: javohir)
  DORI_X_TIN       — ixtiyoriy (standart: 303550628)
Qidiruv bot papkasidagi spravochnik.csv dan darhol ishlaydi; Dori.pro dan yangi
ma'lumot fonda (har 6 soatda) yuklanib, keshni almashtiradi. Token bo'lmasa — faqat fayl.
"""

import os
import re
import time
import html
import logging

import requests
from telegram import Update, ReplyKeyboardMarkup, InlineKeyboardMarkup, InlineKeyboardButton
from telegram.ext import ContextTypes, MessageHandler, CallbackQueryHandler, filters

logger = logging.getLogger(__name__)

DORI_SEARCH = 660
BTN_UZ = "💊 Dori qidirish"
BTN_RU = "💊 Поиск лекарства"

API_URL = os.getenv("DORI_API_URL", "https://ext.dori.pro/v1").rstrip("/")
CACHE_TTL = 6 * 3600
ACCESS_TTL = 10 * 60
MAX_RESULTS = 15
MAX_BUTTONS = 20

PREVALENCE = {0: "не задано", 1: "базовый", 2: "белый", 4: "эксклюзивный", 6: "серый", 8: "чёрный"}
PREV_ICON = {1: "🔵", 2: "⚪️", 4: "⭐️", 6: "🔘", 8: "⚫️"}
# Dori.pro "responsible" ID → snabjenets (spravochnik bilan solishtirib aniqlangan)
RESPONSIBLE = {
    3: "Шохрух Худойназаров", 30: "Номурод Аззамов", 31: "Жавохир Мамарасулов",
    32: "Камол Пардаев", 94: "Диёрбек Турапов", 113: "Римма Каримова",
    185: "Абдулазиз Икромов", 260: "Азат Дощанов",
}

_cache = {"ts": 0.0, "goods": [], "producers": {}}
_access = {"ts": 0.0, "ids": set()}


# ─── Dori.pro dan yuklash ────────────────────────────────────────────────────

def _headers():
    token = os.getenv("DORI_API_TOKEN", "").strip()
    if not token:
        raise RuntimeError("DORI_API_TOKEN Railway Variables da yo'q")
    return {
        "Authorization": f"Bearer {token}",
        "X-Service": os.getenv("DORI_X_SERVICE", "javohir").strip(),
        "X-TIN": os.getenv("DORI_X_TIN", "303550628").strip(),
    }


def _get_all(path: str) -> list:
    out, cursor = [], None
    h = _headers()
    for _ in range(500):
        params = {"limit": 1000}
        if cursor:
            params["cursor"] = cursor
        r = requests.get(f"{API_URL}{path}", headers=h, params=params, timeout=60)
        r.raise_for_status()
        j = r.json()
        items = j.get("data") or []
        out.extend(items)
        cursor = (j.get("pagination") or {}).get("next_cursor")
        if not cursor or not items:
            break
    return out


def _norm(s: str) -> str:
    s = str(s or "").upper().replace("Ё", "Е")
    s = re.sub(r"[^0-9A-ZА-ЯЎҚҒҲ]+", " ", s)
    return re.sub(r"\s+", " ", s).strip()


SPRAV_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "spravochnik.csv")
_refresh_goods = {"on": False}


def _load_local() -> list:
    """Bot papkasidagi spravochnik.csv (id;name;producer;prev;snab) — bir zumda yuklanadi."""
    import csv
    goods = []
    try:
        with open(SPRAV_FILE, encoding="utf-8") as f:
            for r in csv.DictReader(f, delimiter=";"):
                try:
                    prev = int(r.get("prev") or 0)
                except ValueError:
                    prev = 0
                goods.append({"id": int(r["id"]), "name": r["name"], "n": _norm(r["name"]),
                              "producer": r.get("producer", ""), "prev": prev,
                              "resp": None, "snab": (r.get("snab") or "").strip()})
        logger.info(f"[DORI] Fayldan yuklandi: {len(goods)} ta dori")
    except Exception as e:
        logger.error(f"[DORI] spravochnik.csv o'qishda xato: {e}")
    return goods


def _load_from_api() -> list:
    producers = {p["id"]: p.get("name", "") for p in _get_all("/references/producers")}
    goods = []
    for g in _get_all("/references/goods"):
        if g.get("is_deleted") or g.get("is_draft"):
            continue
        goods.append({"id": g["id"], "name": g.get("name", ""), "n": _norm(g.get("name", "")),
                      "producer": producers.get(g.get("producer"), ""),
                      "prev": g.get("prevalence"), "resp": g.get("responsible"),
                      "snab": RESPONSIBLE.get(g.get("responsible"), "")})
    return goods


def _refresh_from_api_bg():
    """Dori.pro dan yangi ma'lumotni FONDA yuklaydi — qidiruv kutib qolmaydi."""
    import threading
    if _refresh_goods["on"] or not os.getenv("DORI_API_TOKEN", "").strip():
        return
    _refresh_goods["on"] = True

    def _run():
        try:
            goods = _load_from_api()
            if goods:
                _cache.update(ts=time.time(), goods=goods)
                logger.info(f"[DORI] Dori.pro dan yangilandi: {len(goods)} ta dori")
        except Exception as e:
            logger.warning(f"[DORI] Dori.pro dan yangilab bo'lmadi (fayldagisi ishlatiladi): {e}")
            _cache["ts"] = time.time() - CACHE_TTL + 1800   # 30 daqiqadan keyin qayta urinadi
        finally:
            _refresh_goods["on"] = False
    threading.Thread(target=_run, daemon=True).start()


def load_goods(force: bool = False) -> list:
    """Hech qachon kutib qolmaydi: avval fayldagi spravochnik, Dori.pro dan yangisi fonda yuklanadi."""
    if not _cache["goods"]:
        _cache["goods"] = _load_local()
    if force or time.time() - _cache["ts"] > CACHE_TTL:
        _refresh_from_api_bg()
    return _cache["goods"]


def search_goods(query: str) -> list:
    q = _norm(query)
    if not q:
        return []
    toks = q.split()
    goods = load_goods()
    hits = [g for g in goods if all(t in g["n"] for t in toks)]
    if not hits:
        # Qo'shimcha: so'z oxiri farq qilsa ham topilsin (МАГНИЙ ↔ МАГНИЯ)
        short = [t[:max(4, len(t) - 2)] if len(t) > 4 else t for t in toks]
        hits = [g for g in goods if all(t in g["n"] for t in short)]
    hits.sort(key=lambda g: (not g["n"].startswith(toks[0]), len(g["n"]), g["n"]))
    return hits


def similar_goods(query: str, limit: int = 12) -> list:
    """Hech narsa topilmasa — yozilishi o'xshash dorilar (masalan: «амлеса» → АМЛЕССА)."""
    import difflib
    toks = _norm(query).split()
    if not toks:
        return []
    goods = load_goods()
    bases = {}
    for g in goods:
        for w in g["n"].split()[:2]:
            if len(w) >= 3 and not w.isdigit():
                bases.setdefault(w, []).append(g)
    close = difflib.get_close_matches(toks[0], list(bases.keys()), n=6, cutoff=0.72)
    seen, out = set(), []
    for w in close:
        for g in sorted(bases[w], key=lambda x: (len(x["n"]), x["n"])):
            if g["id"] not in seen:
                seen.add(g["id"]); out.append(g)
    return out[:limit]


def goods_by_id(gid: int):
    for g in load_goods():
        if g["id"] == gid:
            return g
    return None


# ─── Kimlar ko'ra oladi ──────────────────────────────────────────────────────

def _load_access_ids() -> set:
    """Zav.apteka, koordinator (Sheet1) va dorixona mudirlari (Farmatsevtlar) TelegramID lari."""
    from salary_handlers import _get_client, PHARMACY_SHEET_ID
    ids = set()
    sh = _get_client().open_by_key(PHARMACY_SHEET_ID)
    try:
        for row in sh.worksheet("Sheet1").get_all_records():
            for col in ("Zav.apteka Telegram ID", "Koordinator Telegram ID"):
                v = re.sub(r"\.0$", "", str(row.get(col, "")).strip())
                if v.isdigit() and v != "0":
                    ids.add(int(v))
    except Exception as e:
        logger.warning(f"[DORI] Sheet1 o'qishda xato: {e}")
    try:
        for row in sh.worksheet("Farmatsevtlar").get_all_records():
            lav = str(row.get("Lavozim", "")).lower()
            if "mudir" in lav or "директор" in lav or "зав" in lav:
                v = re.sub(r"\.0$", "", str(row.get("TelegramID", "")).strip())
                if v.isdigit() and v != "0":
                    ids.add(int(v))
    except Exception as e:
        logger.warning(f"[DORI] Farmatsevtlar o'qishda xato: {e}")
    return ids


_refreshing = {"on": False}


def _refresh_access_bg():
    """Ruxsat ro'yxatini fon oqimida yangilaydi (tugma chizishni sekinlashtirmaslik uchun)."""
    import threading
    if _refreshing["on"]:
        return
    _refreshing["on"] = True

    def _run():
        try:
            _access.update(ids=_load_access_ids(), ts=time.time())
            logger.info(f"[DORI] Ruxsat ro'yxati: {len(_access['ids'])} ta ID")
        except Exception as e:
            logger.error(f"[DORI] Ruxsat ro'yxati xato: {e}")
        finally:
            _refreshing["on"] = False
    threading.Thread(target=_run, daemon=True).start()


def can_see(uid) -> bool:
    """Tugma ko'rinsinmi — faqat keshdan (bloklamaydi). Eskirgan bo'lsa fonda yangilanadi."""
    if uid is None:
        return False
    from salary_handlers import ADMIN_IDS
    if uid in ADMIN_IDS:
        return True
    if time.time() - _access["ts"] > ACCESS_TTL:
        _refresh_access_bg()
    return uid in _access["ids"]


def has_access(uid: int) -> bool:
    from salary_handlers import ADMIN_IDS
    if uid in ADMIN_IDS:
        return True
    if time.time() - _access["ts"] > ACCESS_TTL:
        try:
            _access.update(ids=_load_access_ids(), ts=time.time())
        except Exception as e:
            logger.error(f"[DORI] Ruxsat ro'yxati xato: {e}")
    return uid in _access["ids"]


# ─── Telegram handlerlar ─────────────────────────────────────────────────────

def _back(language):
    return "⬅️ Orqaga" if language == "uz" else "⬅️ Назад"


def _btn_label(g: dict) -> str:
    """Tugma matni: dori nomi + zavod (masalan: «ОМЕГА-3 FULL ТАБ 1000МГ · SOLGAR»)."""
    prod = (g.get("producer") or "").split(",")[0].strip()
    name = g["name"]
    if prod:
        room = 60 - len(prod) - 3
        if len(name) > room:
            name = name[:max(room - 1, 20)] + "…"
        return f"{name} · {prod}"[:64]
    return name[:64]


def _fmt(g: dict, language: str = "uz") -> str:
    prev = PREVALENCE.get(g["prev"], "не задано")
    icon = PREV_ICON.get(g["prev"], "▫️")
    resp = g.get("snab") or RESPONSIBLE.get(g.get("resp"), "") or "—"
    lines = [f"💊 <b>{html.escape(g['name'])}</b>"]
    if g["producer"]:
        lines.append(f"🏭 {html.escape(g['producer'])}")
    if language == "uz":
        lines.append(f"{icon} Status: <b>{prev}</b>")
        lines.append(f"👤 Ta'minotchi: <b>{html.escape(resp)}</b>")
    else:
        lines.append(f"{icon} Статус: <b>{prev}</b>")
        lines.append(f"👤 Снабженец: <b>{html.escape(resp)}</b>")
    return "\n".join(lines)


async def dori_search_enter(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Qidiruv menyusida "💊 Dori qidirish" bosilganda."""
    from attendance import run_read
    language = ctx.user_data.get("lang", "uz")
    uid = update.effective_user.id
    if not await run_read(has_access, uid):
        await update.message.reply_text(
            "⛔️ Bu bo'lim faqat zav.apteka, koordinator va adminlar uchun."
            if language == "uz" else
            "⛔️ Этот раздел только для зав. аптек, координаторов и админов."
        )
        return None
    await update.message.reply_text(
        "💊 Dori nomini yozing (masalan: <i>омега</i> yoki <i>магний б6</i>):"
        if language == "uz" else
        "💊 Введите название лекарства (например: <i>омега</i> или <i>магний б6</i>):",
        parse_mode="HTML",
        reply_markup=ReplyKeyboardMarkup([[_back(language)]], resize_keyboard=True),
    )
    return DORI_SEARCH


async def dori_search_handler(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    from attendance import run_read
    from bot import T, SEARCH_MENU, search_keyboard
    from salary_handlers import ADMIN_IDS
    language = ctx.user_data.get("lang", "uz")
    txt = (update.message.text or "").strip()
    is_admin = update.effective_user.id in ADMIN_IDS

    if txt in (_back(language), "⬅️ Orqaga", "⬅️ Назад", T[language]["back"]):
        await update.message.reply_text(T[language]["search_menu"], parse_mode="Markdown",
                                        reply_markup=search_keyboard(language, is_admin, uid=update.effective_user.id))
        return SEARCH_MENU

    if len(_norm(txt)) < 3:
        await update.message.reply_text("✏️ Kamida 3 ta harf yozing." if language == "uz"
                                        else "✏️ Введите минимум 3 буквы.")
        return DORI_SEARCH

    wait = await update.message.reply_text("🔎 Qidirilmoqda..." if language == "uz" else "🔎 Ищу...")
    try:
        hits = await run_read(search_goods, txt)
    except Exception as e:
        logger.error(f"[DORI] Qidiruv xato: {e}")
        await wait.edit_text("❌ Dori.pro spravochnigiga ulanib bo'lmadi. Keyinroq urinib ko'ring."
                             if language == "uz" else
                             "❌ Не удалось подключиться к справочнику Dori.pro. Попробуйте позже.")
        return DORI_SEARCH

    similar = False
    if not hits:
        hits = await run_read(similar_goods, txt)
        similar = True
    if not hits:
        await wait.edit_text("🤷 Topilmadi. Boshqacha yozib ko'ring." if language == "uz"
                             else "🤷 Не найдено. Попробуйте написать иначе.")
        return DORI_SEARCH

    # Bitta topilsa — darhol ma'lumot
    if len(hits) == 1 and not similar:
        await wait.edit_text(_fmt(hits[0], language), parse_mode="HTML")
        return DORI_SEARCH

    # Bir nechta — tugmalar: qaysi birini ko'rsatay?
    shown = hits[:MAX_BUTTONS]
    ctx.user_data["dq_last"] = [g["id"] for g in shown]
    kb = [[InlineKeyboardButton(_btn_label(g), callback_data=f"dq:{g['id']}")] for g in shown]
    if len(shown) > 1:
        kb.append([InlineKeyboardButton("📋 Hammasini ko'rsatish" if language == "uz" else "📋 Показать все",
                                        callback_data="dq:all")])
    if similar:
        head = ("🤔 Aynan shunday dori topilmadi. Shunga o'xshashlari:" if language == "uz"
                else "🤔 Точно такого нет. Похожие:")
    else:
        head = (f"🔎 Topildi: {len(hits)} ta. Qaysi birini ko'rsatay?" if language == "uz"
                else f"🔎 Найдено: {len(hits)}. Какой показать?")
        if len(hits) > MAX_BUTTONS:
            head += (f"\n(birinchi {MAX_BUTTONS} tasi; aniqroq yozsangiz, ro'yxat qisqaradi)" if language == "uz"
                     else f"\n(первые {MAX_BUTTONS}; уточните запрос)")
    await wait.edit_text(head, reply_markup=InlineKeyboardMarkup(kb))
    return DORI_SEARCH


async def dori_pick_callback(update: Update, ctx: ContextTypes.DEFAULT_TYPE):
    """Ro'yxatdan dori tanlanganda (dq:<id>) yoki «Hammasini ko'rsatish» (dq:all)."""
    from attendance import run_read
    q = update.callback_query
    await q.answer()
    language = ctx.user_data.get("lang", "uz")
    key = q.data.split(":", 1)[1]
    if key == "all":
        ids = ctx.user_data.get("dq_last") or []
        goods = [g for g in [await run_read(goods_by_id, i) for i in ids] if g]
        if not goods:
            await q.message.reply_text("⚠️ Ro'yxat eskirgan, qayta qidiring." if language == "uz"
                                       else "⚠️ Список устарел, повторите поиск.")
            return DORI_SEARCH
        text = "\n\n".join(_fmt(g, language) for g in goods)
        for i in range(0, len(text), 3900):
            await q.message.reply_text(text[i:i + 3900], parse_mode="HTML")
        return DORI_SEARCH
    g = await run_read(goods_by_id, int(key))
    if not g:
        await q.message.reply_text("⚠️ Topilmadi, qayta qidiring." if language == "uz"
                                   else "⚠️ Не найдено, повторите поиск.")
        return DORI_SEARCH
    await q.message.reply_text(_fmt(g, language), parse_mode="HTML")
    return DORI_SEARCH


def get_dori_states() -> dict:
    _refresh_access_bg()   # bot ishga tushganda ruxsat ro'yxatini oldindan yuklab qo'yamiz
    load_goods()           # fayldagi spravochnik darhol, Dori.pro dan yangisi fonda
    return {DORI_SEARCH: [
        MessageHandler(filters.TEXT & ~filters.COMMAND, dori_search_handler),
        CallbackQueryHandler(dori_pick_callback, pattern=r"^dq:"),
    ]}
