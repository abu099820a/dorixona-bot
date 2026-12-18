"""
attendance.py — Google Sheets uchun umumiy yordamchilar.

Davomat (Keldi/Ketdi) funksiyasi olib tashlandi: bot endi davomat jadvaliga
yozmaydi. Bu faylda faqat boshqa modullar ishlatadigan yordamchilar qoldi:
UZ_TZ (Toshkent vaqti), run_read va run_write.
"""

import asyncio
from datetime import timezone, timedelta

UZ_TZ = timezone(timedelta(hours=5))

# gspread SINXRON (bloklovchi) kutubxona. Agar uni to'g'ridan-to'g'ri async
# handler ichida chaqirsak, butun bot (barcha foydalanuvchilar uchun)
# Google Sheets javob qaytarguncha to'xtab qoladi. Shu sababli har bir
# chaqiruv asyncio.to_thread() orqali alohida oqimga yuboriladi.
#
# O'QISH amallari — bemalol PARALLEL bajarilaveradi.
# YOZISH amallari — WRITE_LOCK orqali NAVBAT bilan bajariladi, aks holda ikki
# kishi bir vaqtda yozsa, ma'lumot noto'g'ri qatorga tushib ketishi mumkin.
WRITE_LOCK = asyncio.Lock()


async def run_read(func, *args, **kwargs):
    """O'qish amalini alohida oqimda (parallel) bajaradi."""
    return await asyncio.to_thread(func, *args, **kwargs)


async def run_write(func, *args, **kwargs):
    """Yozish amalini WRITE_LOCK orqali navbat bilan, alohida oqimda bajaradi."""
    async with WRITE_LOCK:
        return await asyncio.to_thread(func, *args, **kwargs)
