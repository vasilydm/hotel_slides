#!/usr/bin/env python3
"""
otherinfo_scrapper.py
=====================
Копия photo_scrapper.py, но вместо фото собирает текстовую информацию об отеле.

Читает Summer Priority Hotel List.xlsx из текущей папки,
для каждой строки (col A = hotelID, col L = countryID) загружает info-листы
(RU в приоритете, иначе EN). Если у отеля несколько листов (страниц), данные
собираются со всех листов и склеиваются в массивы через запятую (с дедупликацией).

Колонки результата:
    AA (27) Name                  — Header.HotelName
    AB (28) Location              — населённый пункт, регион, страна (RU если есть, иначе EN)
    AC (29) Stars                 — цифра
    AD (30) Meal plan             — MealConcepts[0].MealConcept
    AE (31) Beach                 — Beach.BeachProperty, Beach.MaterialOfTheBeach
    AF (32) Restaurants           — уникальные названия à la carte ресторанов (без main) и баров
    AG (33) Number of Restaurants — количество à la carte ресторанов и баров вместе (цифра)
    AH (34) Special features      — всё из Facilities, кроме сертификатов и флагов
    AI (35) Flag                  — если есть флаг (напр. Blue Flag) — пишем, иначе пусто
    AJ (36) / AK (37)             — служебные: URL и причина ошибки

Зависимости:
    pip install openpyxl playwright
    playwright install chromium
"""

import re
import json
import asyncio
import openpyxl
from pathlib import Path
from playwright.async_api import async_playwright

BASE        = "https://content.odeontours.com"
XLSX_NAME   = "Summer Priority Hotel List.xlsx"
COL_HOTEL   = 1    # A
COL_COUNTRY = 12   # L

# Колонки результата
COL_NAME        = 27  # AA
COL_LOCATION    = 28  # AB
COL_STARS       = 29  # AC
COL_MEAL        = 30  # AD
COL_BEACH       = 31  # AE
COL_RESTAURANTS = 32  # AF
COL_NUM_REST    = 33  # AG
COL_FEATURES    = 34  # AH
COL_FLAG        = 35  # AI
COL_ERR_URL     = 36  # AJ
COL_ERR_REASON  = 37  # AK

# Перезаписывать уже заполненные строки?
#   True  — обрабатывать все строки заново, перезаписывая существующие данные
#   False — пропускать строки, где колонка Name уже заполнена (не "ERROR")
OVERWRITE = True

CONCURRENCY = 8
SAVE_EVERY  = 20   # промежуточное сохранение каждые N строк
RETRY_COUNT = 20
RETRY_DELAY = 1.0  # секунд между попытками

STAR_WORDS = {
    "one": 1, "two": 2, "three": 3, "four": 4, "five": 5,
    "один": 1, "два": 2, "три": 3, "четыре": 4, "пять": 5,
}

# Facilities-фичи, которые НЕ являются "special features": типы питания и
# базовая инфраструктура (пляж/бассейн). Сравнение по нормализованному имени.
FEATURE_STOPLIST = {
    # типы питания / категории еды (не конкретные заведения)
    "еда и напитки", "завтрак", "поздний завтрак", "обед", "закуски",
    "послеобеденный чай", "ужин", "поздний ужин", "ala carte", "a la carte",
    "à la carte", "ала карт", "бары", "ресторан", "рестораны",
    # базовая инфраструктура / услуги (не "фишки")
    "пляж", "бассейн",
    "услуги для детей", "сейф в номере", "прачечная", "wi-fi", "услуги врача",
}


def find_xlsx() -> Path:
    p = Path(XLSX_NAME)
    if p.exists():
        return p
    raise FileNotFoundError(f"Файл не найден в текущей папке: {XLSX_NAME}")


def find_paths_by_lang(list_json: list, lang: str) -> list:
    """Возвращает все InfoSheetURL с нужным языком (напр. 'RU', 'EN')."""
    paths = []
    suffix = f"_{lang}.json"
    for entry in list_json:
        for u in entry.get("URLs", []):
            url = u.get("InfoSheetURL") or ""
            if url.endswith(suffix):
                paths.append(url)
    return paths


# ----------------------------------------------------------------------------
# Хелперы извлечения значений
# ----------------------------------------------------------------------------
def dig(node, *path):
    """Безопасный спуск по вложенным dict. Возвращает узел или None."""
    cur = node
    for k in path:
        if not isinstance(cur, dict):
            return None
        cur = cur.get(k)
        if cur is None:
            return None
    return cur


def clean(v) -> str:
    """Нормализует строку: trim + схлопывание пробелов."""
    if v is None:
        return ""
    s = re.sub(r"\s+", " ", str(v)).strip()
    return s


def dedup(seq) -> list:
    """Уникализация с сохранением порядка по нормализованному ключу."""
    seen, out = set(), []
    for x in seq:
        s = clean(x)
        if not s:
            continue
        key = s.casefold()
        if key not in seen:
            seen.add(key)
            out.append(s)
    return out


def parse_stars(info) -> str:
    """Возвращает количество звёзд цифрой ('5') или ''."""
    candidates = [
        clean(dig(info, "GeneralInfo", "OfficialRegistration", "Value")),
        clean(dig(info, "GeneralInfo", "HotelCategory", "Value")),
    ]
    for c in candidates:
        if not c:
            continue
        m = re.search(r"[1-5]", c)
        if m:
            return m.group(0)
        for word, num in STAR_WORDS.items():
            if word in c.casefold():
                return str(num)
    return ""


_LOCATION_JUNK = {"unknown", "none", "null", "нет", "0", "-", "n/a"}


def valid_location_part(v: str) -> bool:
    return bool(v) and v.casefold() not in _LOCATION_JUNK


def build_location(info) -> str:
    """Населённый пункт, регион, страна — только реальные значения."""
    town    = clean(dig(info, "Distance", "Town", "Value"))
    city    = clean(dig(info, "GeneralInfo", "City", "Value")) \
              or clean(dig(info, "Distance", "City", "Value"))
    country = clean(dig(info, "Header", "CountryName", "Value"))
    parts = dedup(p for p in [town, city, country] if valid_location_part(p))
    return ", ".join(parts)


def build_beach(info) -> str:
    prop = clean(dig(info, "Beach", "BeachProperty", "Value"))
    mat  = clean(dig(info, "Beach", "MaterialOfTheBeach", "Value"))
    return ", ".join([p for p in (prop, mat) if p])


def is_main_restaurant(name: str) -> bool:
    low = name.casefold()
    return "main" in low or "главн" in low


def collect_restaurants(info) -> list:
    """Только à la carte рестораны (без main/главный) + бары.

    Источник ресторанов — секция AlacarteRestaurants (по определению à la carte).
    Если её нет — рестораны не считаются, остаются только бары.
    Секция Restaurants (разбивка по приёмам пищи: главный буфет, снеки) не берётся.
    """
    names = []
    for it in info.get("AlacarteRestaurants") or []:
        nm = clean(dig(it, "Restaurant", "Value"))
        if nm and not is_main_restaurant(nm):
            names.append(nm)
    for it in info.get("Bars") or []:
        nm = clean(dig(it, "Bar", "Value"))
        if nm and not is_main_restaurant(nm):
            names.append(nm)
    return names


def is_cert_or_flag(name: str) -> bool:
    low = name.casefold()
    return ("сертификат" in low or "flag" in low or "флаг" in low
            or low.startswith("исо") or low.startswith("iso")
            or "haccp" in low or "хассп" in low)


def collect_features(info) -> list:
    """Special features — всё из Facilities, кроме сертификатов и флагов."""
    feats = []
    for f in info.get("Facilities") or []:
        nm = clean(f.get("Name") if isinstance(f, dict) else f)
        if not nm or is_cert_or_flag(nm):
            continue
        if nm.casefold() in FEATURE_STOPLIST:
            continue
        feats.append(nm)
    return feats


def collect_flag(info) -> str:
    """Возвращает упоминание флага (напр. 'Голубой флаг (Blue Flag)') или ''."""
    found = []
    certs = clean(dig(info, "GeneralInfo", "HotelCertificates", "Value"))
    for seg in certs.split(","):
        seg = seg.strip()
        if "флаг" in seg.casefold() or "flag" in seg.casefold():
            found.append(seg)
    for f in info.get("Facilities") or []:
        nm = clean(f.get("Name") if isinstance(f, dict) else f)
        if "флаг" in nm.casefold() or "flag" in nm.casefold():
            found.append(nm)
    return ", ".join(dedup(found))


def extract_fields(info) -> dict:
    """Извлекает все поля из одного info-листа."""
    return {
        "name":        clean(dig(info, "Header", "HotelName")),
        "location":    build_location(info),
        "stars":       parse_stars(info),
        "meal":        clean(_meal0(info)),
        "beach":       build_beach(info),
        "restaurants": collect_restaurants(info),
        "features":    collect_features(info),
        "flag":        collect_flag(info),
    }


def _meal0(info) -> str:
    mc = info.get("MealConcepts")
    if isinstance(mc, list) and mc:
        return dig(mc[0], "MealConcept", "Value")
    return ""


def merge_fields(per_sheet: list) -> dict:
    """Сливает данные со всех листов отеля в массивы через запятую."""
    scalar_keys = ["name", "location", "stars", "meal", "beach", "flag"]
    merged = {}
    for k in scalar_keys:
        merged[k] = ", ".join(dedup(f[k] for f in per_sheet))
    # списки
    all_rest = dedup(r for f in per_sheet for r in f["restaurants"])
    all_feat = dedup(x for f in per_sheet for x in f["features"])
    merged["restaurants"] = ", ".join(all_rest)
    merged["num_rest"]    = len(all_rest)
    merged["features"]    = ", ".join(all_feat)
    return merged


# ----------------------------------------------------------------------------
# Сеть
# ----------------------------------------------------------------------------
def to_int_str(val) -> str:
    return str(int(float(str(val).strip())))


async def get_with_retry(req, url: str) -> tuple:
    """GET с повтором до RETRY_COUNT раз. Возвращает (data, None) или (None, reason)."""
    last_reason = ""
    for attempt in range(1, RETRY_COUNT + 1):
        try:
            resp = await req.get(url)
            data = await resp.json()
            return data, None
        except Exception as e:
            last_reason = f"{type(e).__name__}: {e}"
            if attempt < RETRY_COUNT:
                print(f"    ↻ [{attempt}/{RETRY_COUNT}] {url[:80]} — {last_reason}")
                await asyncio.sleep(RETRY_DELAY)
            else:
                print(f"    ✗ все {RETRY_COUNT} попыток исчерпаны: {url[:80]} — {last_reason}")
    return None, last_reason


async def fetch_row(req, row_idx: int, hotel_id, country_id, sem: asyncio.Semaphore):
    """Возвращает (row_idx, merged_dict | None, error_url, error_reason).
    ERROR только при сетевой ошибке, а не при отсутствии RU/данных."""
    async with sem:
        try:
            hid = to_int_str(hotel_id)
            cid = to_int_str(country_id)
        except ValueError:
            print(f"  [{row_idx}] ✗ неверный hotelID={hotel_id} или countryID={country_id}")
            return row_idx, None, None, None

        # 1. list.json
        list_url = f"{BASE}/info/{cid}/{hid}/list.json"
        list_data, reason = await get_with_retry(req, list_url)
        if list_data is None:
            print(f"  [{row_idx}] ✗ list.json  hotel={hid}")
            return row_idx, None, list_url, f"list.json недоступен — {reason}"

        # 2. Языковые пути: RU в приоритете, иначе EN
        paths = find_paths_by_lang(list_data, "RU")
        lang_used = "RU"
        if not paths:
            paths = find_paths_by_lang(list_data, "EN")
            lang_used = "EN"
        if not paths:
            print(f"  [{row_idx}] ⚠  ни RU ни EN не найдены  hotel={hid}")
            return row_idx, None, None, None

        # 3. Загружаем каждый лист, извлекаем поля
        per_sheet = []
        last_error_url = None
        error_details = []
        for path in paths:
            url = BASE + path
            data, err_reason = await get_with_retry(req, url)
            if data is None:
                last_error_url = url
                error_details.append(f"{url} → {err_reason}")
                continue
            per_sheet.append(extract_fields(data))

        if per_sheet:
            merged = merge_fields(per_sheet)
            print(f"  [{row_idx}] ✓ {merged['name'][:40]} "
                  f"({lang_used}, {len(per_sheet)}/{len(paths)} листов)  hotel={hid}")
            return row_idx, merged, None, None

        # Все листы упали с ошибкой
        if last_error_url:
            full_reason = (f"Все {lang_used}-листы недоступны ({len(paths)} шт.): "
                           + "; ".join(error_details))
            print(f"  [{row_idx}] ✗ все листы недоступны  hotel={hid}")
            return row_idx, None, last_error_url, full_reason

        print(f"  [{row_idx}] ⚠  данные не найдены  hotel={hid}")
        return row_idx, None, None, None


def write_row(ws, row_idx: int, m: dict):
    ws.cell(row=row_idx, column=COL_NAME).value        = m["name"]
    ws.cell(row=row_idx, column=COL_LOCATION).value    = m["location"]
    ws.cell(row=row_idx, column=COL_STARS).value       = m["stars"]
    ws.cell(row=row_idx, column=COL_MEAL).value        = m["meal"]
    ws.cell(row=row_idx, column=COL_BEACH).value       = m["beach"]
    ws.cell(row=row_idx, column=COL_RESTAURANTS).value = m["restaurants"]
    ws.cell(row=row_idx, column=COL_NUM_REST).value    = m["num_rest"]
    ws.cell(row=row_idx, column=COL_FEATURES).value    = m["features"]
    ws.cell(row=row_idx, column=COL_FLAG).value        = m["flag"]
    ws.cell(row=row_idx, column=COL_ERR_URL).value     = None
    ws.cell(row=row_idx, column=COL_ERR_REASON).value  = None


async def main():
    xlsx_path = find_xlsx()
    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb.active

    rows_to_process = []
    skipped = 0
    for row in ws.iter_rows(min_row=2):
        hotel_id   = row[COL_HOTEL   - 1].value
        country_id = row[COL_COUNTRY - 1].value
        if not hotel_id or not country_id:
            continue
        if not OVERWRITE:
            cell_name = row[COL_NAME - 1].value
            if cell_name and str(cell_name).strip() != "ERROR":
                skipped += 1
                continue  # уже заполнено — пропускаем
        rows_to_process.append((row[0].row, hotel_id, country_id))

    total = len(rows_to_process)
    print(f"Строк для обработки: {total}  (пропущено заполненных: {skipped})")

    sem = asyncio.Semaphore(CONCURRENCY)
    done = 0
    saved = 0

    async with async_playwright() as pw:
        browser = await pw.chromium.launch(headless=True)
        ctx = await browser.new_context()

        tasks = [
            asyncio.create_task(fetch_row(ctx.request, ri, hid, cid, sem))
            for ri, hid, cid in rows_to_process
        ]

        for coro in asyncio.as_completed(tasks):
            row_idx, merged, error_url, error_reason = await coro
            if merged:
                write_row(ws, row_idx, merged)
            elif error_url:
                ws.cell(row=row_idx, column=COL_NAME).value       = "ERROR"
                ws.cell(row=row_idx, column=COL_ERR_URL).value    = error_url
                ws.cell(row=row_idx, column=COL_ERR_REASON).value = error_reason
            done += 1
            if done - saved >= SAVE_EVERY:
                wb.save(xlsx_path)
                saved = done
                print(f"  → Промежуточное сохранение ({done}/{total})")

        await browser.close()

    wb.save(xlsx_path)
    filled = sum(
        1 for row in ws.iter_rows(min_row=2)
        if row[COL_NAME - 1].value and row[COL_NAME - 1].value != "ERROR"
    )
    errors = sum(
        1 for row in ws.iter_rows(min_row=2)
        if row[COL_NAME - 1].value == "ERROR"
    )
    print(f"\n✓ Готово. Заполнено: {filled}, ошибок: {errors}.")
    print(f"  Файл: {xlsx_path.resolve()}")


if __name__ == "__main__":
    asyncio.run(main())
