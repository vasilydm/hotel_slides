#!/usr/bin/env python3
"""
photo_scrapper.py
=================
Читает Summer Priority Hotel List.xlsx из текущей папки,
для каждой строки (col A = hotelID, col L = countryID)
собирает первые 10 URL фото с content.odeontours.com
и записывает их в колонку N.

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
COL_PHOTOS  = 14   # N
PHOTO_LIMIT = 10
CONCURRENCY = 8
SAVE_EVERY  = 20   # промежуточное сохранение каждые N строк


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


def extract_photos(info_json, country_id: str, hotel_id: str) -> list:
    raw = json.dumps(info_json, ensure_ascii=False)
    seen, names = set(), []
    for m in re.finditer(r'"(\d+\.(?:jpg|jpeg|png|webp))"', raw, re.IGNORECASE):
        n = m.group(1)
        if n not in seen:
            seen.add(n)
            names.append(n)
        if len(names) >= PHOTO_LIMIT:
            break
    return [f"{BASE}/media/image/{country_id}/{hotel_id}/{n}" for n in names]


RETRY_COUNT = 20
RETRY_DELAY = 1.0  # секунд между попытками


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


async def fetch_info_photos(req, path: str, cid: str, hid: str) -> tuple:
    """Возвращает (photos, error_url, error_reason)."""
    url = BASE + path
    data, reason = await get_with_retry(req, url)
    if data is None:
        return [], url, reason
    return extract_photos(data, cid, hid), None, None


async def fetch_row(req, row_idx: int, hotel_id, country_id, sem: asyncio.Semaphore):
    """Возвращает (row_idx, photos, error_url, error_reason).
    ERROR пишется только при сетевой ошибке, а не при отсутствии RU/фото."""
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

        # 2. Выбираем языковые пути: RU в приоритете, иначе EN
        paths = find_paths_by_lang(list_data, "RU")
        lang_used = "RU"
        if not paths:
            paths = find_paths_by_lang(list_data, "EN")
            lang_used = "EN"
        if not paths:
            print(f"  [{row_idx}] ⚠  ни RU ни EN не найдены  hotel={hid}")
            return row_idx, [], None, None

        # 3. Загружаем каждый найденный лист, собираем фото
        all_photos = []
        last_error_url = None
        error_details = []
        for path in paths:
            photos, err_url, err_reason = await fetch_info_photos(req, path, cid, hid)
            all_photos.extend(photos)
            if err_url:
                last_error_url = err_url
                error_details.append(f"{err_url} → {err_reason}")

        # Если хотя бы одна ссылка дала фото — не считаем ошибкой
        if all_photos:
            print(f"  [{row_idx}] ✓ {len(all_photos)} фото ({lang_used}, {len(paths)} листов)  hotel={hid}")
            return row_idx, all_photos, None, None

        # Все ссылки упали с ошибкой
        if last_error_url:
            full_reason = f"Все {lang_used}-листы недоступны ({len(paths)} шт.): " + "; ".join(error_details)
            print(f"  [{row_idx}] ✗ все листы недоступны  hotel={hid}")
            return row_idx, None, last_error_url, full_reason

        # Ссылки открылись, но фото не нашлось
        print(f"  [{row_idx}] ⚠  фото не найдены  hotel={hid}")
        return row_idx, [], None, None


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
        cell_n = row[COL_PHOTOS - 1].value
        if cell_n and str(cell_n).strip() != "ERROR":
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
            row_idx, photos, error_url, error_reason = await coro
            if photos:
                ws.cell(row=row_idx, column=COL_PHOTOS).value = json.dumps(photos, ensure_ascii=False)
                ws.cell(row=row_idx, column=COL_PHOTOS + 1).value = None  # O
                ws.cell(row=row_idx, column=COL_PHOTOS + 2).value = None  # P
            elif error_url:
                ws.cell(row=row_idx, column=COL_PHOTOS).value = "ERROR"
                ws.cell(row=row_idx, column=COL_PHOTOS + 1).value = error_url
                ws.cell(row=row_idx, column=COL_PHOTOS + 2).value = error_reason
            done += 1
            if done - saved >= SAVE_EVERY:
                wb.save(xlsx_path)
                saved = done
                print(f"  → Промежуточное сохранение ({done}/{total})")

        await browser.close()

    wb.save(xlsx_path)
    filled = sum(
        1 for row in ws.iter_rows(min_row=2)
        if row[COL_PHOTOS - 1].value and row[COL_PHOTOS - 1].value != "ERROR"
    )
    errors = sum(
        1 for row in ws.iter_rows(min_row=2)
        if row[COL_PHOTOS - 1].value == "ERROR"
    )
    print(f"\n✓ Готово. Фото записаны: {filled}, ошибок: {errors}.")
    print(f"  Файл: {xlsx_path.resolve()}")


if __name__ == "__main__":
    asyncio.run(main())
