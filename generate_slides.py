#!/usr/bin/env python3
"""
Hotel Slide Generator
=====================
Читает Hotels.xlsx, создаёт hotel_slides.html и hotel_slides.pdf

Установка зависимостей:
    pip install openpyxl requests
    pip install playwright && playwright install chromium
    -- или вместо playwright --
    pip install weasyprint

Использование:
    python generate_slides.py
"""

import os
import sys
import base64
import requests
import openpyxl
from pathlib import Path
from concurrent.futures import ThreadPoolExecutor, as_completed

# ─── Пути ─────────────────────────────────────────────────────────────────────
EXCEL_PATH = r"C:\Users\ilove\coral_project\hotelfiles\Hotels.xlsx"
LOGO_PATH  = r"C:\Users\ilove\coral_project\hotelfiles\logo.svg"
OUTPUT_DIR = r"C:\Users\ilove\coral_project\hotelfiles\output"
# ──────────────────────────────────────────────────────────────────────────────

# Столбцы в Excel (нумерация с 0):
# A(0) = Photo URL, B(1) = Hotel name, C(2) = Location,
# D(3) = Stars, E(4) = Meal plan, F(5) = Beach,
# G(6) = Restaurants, H(7) = Special features, I(8) = Flag URL


# ─── Палитра флагов ───────────────────────────────────────────────────────────
# Формат: color_key → (text_color, star_color, border_rgba)
#   text_color  — очень бледный оттенок цвета
#   star_color  — чуть ярче / насыщеннее
#   border_rgba — полупрозрачная рамка
FLAG_COLORS = {
    "blue":        ("#7ab8d8", "#a0d0f0", "rgba(42,125,181,0.45)"),
    "red":         ("#e89090", "#ffaaaa", "rgba(210,70,70,0.45)"),
    "green":       ("#78c878", "#98e098", "rgba(55,145,55,0.45)"),
    "yellow":      ("#d4c070", "#eedd80", "rgba(195,170,35,0.45)"),
    "orange":      ("#e09060", "#f0a870", "rgba(210,115,35,0.45)"),
    "purple":      ("#b888d8", "#cc99ee", "rgba(125,65,170,0.45)"),
    "pink":        ("#e898b8", "#f8aac8", "rgba(210,95,150,0.45)"),
    "white":       ("#cccccc", "#eeeeee", "rgba(200,200,200,0.45)"),
    "black":       ("#888888", "#aaaaaa", "rgba(90,90,90,0.45)"),
    "brown":       ("#b88a5a", "#cc9a6a", "rgba(140,88,45,0.45)"),
    "cyan":        ("#60c8d8", "#80e0ee", "rgba(25,155,175,0.45)"),
    "magenta":     ("#d870c0", "#ee88d8", "rgba(175,45,155,0.45)"),
    "lime":        ("#90d840", "#a8f050", "rgba(100,190,25,0.45)"),
    "teal":        ("#60b0a0", "#78ccc0", "rgba(25,135,125,0.45)"),
    "navy":        ("#5070c0", "#6888d8", "rgba(15,38,118,0.45)"),
    "maroon":      ("#a85060", "#c06878", "rgba(128,15,38,0.45)"),
    "olive":       ("#a0a050", "#c0c060", "rgba(118,118,15,0.45)"),
    "silver":      ("#b8b8b8", "#d8d8d8", "rgba(155,155,155,0.45)"),
    "gold":        ("#d4a830", "#f0c040", "rgba(178,138,0,0.45)"),
    "indigo":      ("#7868c8", "#9888e0", "rgba(55,48,158,0.45)"),
    "violet":      ("#a870d8", "#c088ee", "rgba(108,48,168,0.45)"),
    "coral":       ("#e88878", "#f8a090", "rgba(208,88,75,0.45)"),
    "turquoise":   ("#60d0c0", "#78eee0", "rgba(25,165,155,0.45)"),
    "crimson":     ("#d05878", "#e87090", "rgba(168,18,48,0.45)"),
    "amber":       ("#d0a830", "#eecc40", "rgba(188,142,0,0.45)"),
    "emerald":     ("#50c880", "#68e098", "rgba(18,148,65,0.45)"),
    "sapphire":    ("#5888d8", "#78a8f0", "rgba(18,58,168,0.45)"),
    "ruby":        ("#d05870", "#e87090", "rgba(158,18,48,0.45)"),
    "platinum":    ("#c0c0c0", "#e0e0e0", "rgba(178,178,178,0.45)"),
    "gray":        ("#909090", "#b8b8b8", "rgba(108,108,108,0.45)"),
    "grey":        ("#909090", "#b8b8b8", "rgba(108,108,108,0.45)"),
    "rose":        ("#d07898", "#e890b0", "rgba(188,58,108,0.45)"),
    "azure":       ("#60a8e8", "#80c0ff", "rgba(28,98,188,0.45)"),
    "lavender":    ("#b8a0d8", "#ccc0ee", "rgba(158,128,198,0.45)"),
    "chartreuse":  ("#a0d820", "#c0f030", "rgba(128,198,8,0.45)"),
    # fallback для неизвестных цветов
    "_default":    ("#a0a0a0", "#c8c8c8", "rgba(140,140,140,0.45)"),
}
# ──────────────────────────────────────────────────────────────────────────────

# ─── CSS ──────────────────────────────────────────────────────────────────────
CSS = """
@import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@300;400;600;700;800;900&display=swap');

*  { margin: 0; padding: 0; box-sizing: border-box; }

body {
    background: #0a0f1e;
    font-family: 'Montserrat', Arial, sans-serif;
    display: flex;
    flex-direction: column;
    align-items: center;
    padding: 40px 20px;
    gap: 40px;
}

/* Обёртка для page-break в PDF */
.slide-wrap { page-break-after: always; }

/* ─── Слайд ─────────────────────────────────────────────────────────────── */
.slide {
    width: 960px;
    height: 540px;
    border-radius: 16px;
    overflow: hidden;
    position: relative;
    box-shadow: 0 40px 100px rgba(0,0,0,0.6);
    background: #0e1830;
    flex-shrink: 0;
}

/* ─── Фото ─────────────────────────────────────────────────────────────── */
.photo {
    position: absolute;
    top: 0; left: 0; right: 0;
    height: 66%;
    background-size: cover;
    background-position: center 50%;
    background-color: #1a1a2e;
}

.photo-fade {
    position: absolute;
    bottom: 0; left: 0; right: 0;
    height: 65%;
    background: linear-gradient(0deg, #0e1830 0%, transparent 100%);
}

/* ─── Нижняя полоса с данными ────────────────────────────────────────── */
.bar {
    position: absolute;
    bottom: 0; left: 0; right: 0;
    height: 36%;
    background: #0e1830;
    display: flex;
    align-items: stretch;
}

.b-left {
    flex: 0 0 320px;
    padding: 16px 24px 16px 36px;
    display: flex;
    flex-direction: column;
    justify-content: center;
    border-right: 1px solid rgba(255,255,255,0.07);
}

.hotel-name {
    font-size: 17px;
    font-weight: 800;
    color: #fff;
    line-height: 1.25;
    margin-bottom: 5px;
    display: -webkit-box;
    -webkit-line-clamp: 2;
    -webkit-box-orient: vertical;
    overflow: hidden;
}

.hotel-sub {
    font-size: 10px;
    color: rgba(255,255,255,0.38);
    margin-bottom: 8px;
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}

.stars { color: #F0AB00; font-size: 12px; letter-spacing: 3px; }

.b-mid {
    flex: 1;
    padding: 14px 28px;
    display: flex;
    flex-direction: column;
    justify-content: center;
    gap: 9px;
    overflow: hidden;
}

.row  { display: flex; align-items: flex-start; gap: 8px; }

.d-lbl {
    font-size: 8px;
    font-weight: 600;
    letter-spacing: 0.15em;
    text-transform: uppercase;
    color: rgba(255,255,255,0.28);
    min-width: 88px;
    flex-shrink: 0;
    padding-top: 1px;
}

.d-val {
    font-size: 11px;
    font-weight: 600;
    color: rgba(255,255,255,0.8);
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}

.tags { display: flex; gap: 5px; flex-wrap: wrap; }

.tag {
    font-size: 7px;
    font-weight: 700;
    letter-spacing: 0.08em;
    text-transform: uppercase;
    padding: 3px 8px;
    border-radius: 3px;
    white-space: nowrap;
}

.t-red  { background: #DD4814; color: #fff; }
.t-out  { border: 1px solid rgba(255,255,255,0.15); color: rgba(255,255,255,0.55); }
.t-gold { border: 1px solid rgba(240,171,0,0.4); color: #F0AB00; }

/* ─── Логотип (верхний левый) ─────────────────────────────────────────── */
.photo-logo {
    position: absolute;
    top: 18px; left: 36px;
    z-index: 3;
}

.photo-logo img { height: 32px; max-width: 140px; object-fit: contain; }

/* ─── Пилюля с локацией (верхний правый) ─────────────────────────────── */
.loc-pill {
    position: absolute;
    top: 18px; right: 36px;
    z-index: 3;
    display: flex;
    align-items: center;
    gap: 6px;
    background: rgba(5,12,35,0.65);
    backdrop-filter: blur(8px);
    border: 1px solid rgba(255,255,255,0.12);
    border-radius: 20px;
    padding: 5px 14px;
    max-width: 280px;
}

.loc-dot {
    width: 6px; height: 6px;
    border-radius: 50%;
    background: #DD4814;
    flex-shrink: 0;
}

.loc-txt {
    font-size: 10px;
    font-weight: 600;
    color: rgba(255,255,255,0.9);
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
}

.loc-flag { width: 20px; height: 15px; border-radius: 2px; object-fit: cover; flex-shrink: 0; }

/* ─── Flag бейджи (любой цвет) ───────────────────────────────────────── */
.flag-badge {
    position: absolute;
    right: 36px;
    z-index: 3;
    display: flex;
    align-items: center;
    background: rgba(5,12,35,0.65);
    backdrop-filter: blur(8px);
    border: 1px solid transparent;  /* цвет задаётся inline */
    border-radius: 20px;
    padding: 5px 12px;
}

.flag-badge-txt { font-size: 9px; font-weight: 700; letter-spacing: 0.05em; }

/* ─── Левый вертикальный акцент ──────────────────────────────────────── */
.v-accent {
    position: absolute;
    left: 0; top: 0; bottom: 0;
    width: 4px;
    z-index: 5;
    background: linear-gradient(180deg,
        #f0c878 0%,
        #F5C842 20%,
        #F0AB00 36%,
        #F07820 50%,
        #DD4814 64%,
        #7ab8d8 80%,
        #2a7db5 100%
    );
}

/* ─── Нижняя цветная полоска ─────────────────────────────────────────── */
.h-stripe {
    position: absolute;
    bottom: 0; left: 0; right: 0;
    height: 3px;
    z-index: 6;
    display: flex;
}

/* ─── PDF / печать ───────────────────────────────────────────────────── */
@media print {
    body { background: #0a0f1e; padding: 0; gap: 0; }
    .slide-wrap { page-break-after: always; }
    .slide { box-shadow: none; border-radius: 0; }
}

@page { size: 960px 540px; margin: 0; }
"""

# ─── Шаблон слайда ────────────────────────────────────────────────────────────
SLIDE_TMPL = """\
<div class="slide-wrap">
<div class="slide">
  <div class="v-accent"></div>

  <div class="photo" style="background-image:url('__PHOTO__');">
    <div class="photo-fade"></div>
  </div>

  <div class="photo-logo">
    <img src="__LOGO__" alt="Logo">
  </div>

  <div class="loc-pill">
    <div class="loc-dot"></div>
    <div class="loc-txt">__LOCATION__</div>
    __FLAG_IMG__
  </div>

  __BLUEFLAG__

  <div class="bar">
    <div class="b-left">
      <div class="hotel-name">__HOTEL_NAME__</div>
      <div class="hotel-sub">__LOCATION_SUB__</div>
      <div class="stars">__STARS__</div>
    </div>
    <div class="b-mid">
      __ROWS__
    </div>
  </div>

  <div class="h-stripe">
    <div style="flex:3;background:#2a7db5"></div>
    <div style="flex:1;background:#7ab8d8"></div>
    <div style="flex:1;background:#DD4814"></div>
    <div style="flex:1;background:#F07820"></div>
    <div style="flex:1;background:#F0AB00"></div>
    <div style="flex:1;background:#F5C842"></div>
  </div>
</div>
</div>"""


# ─── Вспомогательные функции ──────────────────────────────────────────────────

def esc(s):
    """Минимальное экранирование HTML."""
    return str(s).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def load_local_as_b64(path: str) -> str:
    """Загружает локальный файл как base64 data-URI."""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Файл не найден: {path}")
    data = p.read_bytes()
    b64 = base64.b64encode(data).decode()
    ext = p.suffix.lower()
    mime = {".svg": "image/svg+xml", ".png": "image/png",
            ".jpg": "image/jpeg", ".jpeg": "image/jpeg"}.get(ext, "application/octet-stream")
    return f"data:{mime};base64,{b64}"


def download_b64(url: str, timeout: int = 15):
    """Скачивает URL и возвращает base64 data-URI, или None при ошибке."""
    url = str(url).strip()
    if not url or url.lower() in ("none", ""):
        return None
    try:
        resp = requests.get(url, timeout=timeout,
                            headers={"User-Agent": "Mozilla/5.0 HotelSlideGen/1.0"})
        resp.raise_for_status()
        ct = resp.headers.get("content-type", "image/jpeg").split(";")[0].strip()
        b64 = base64.b64encode(resp.content).decode()
        return f"data:{ct};base64,{b64}"
    except Exception as exc:
        short = url[:70] + "..." if len(url) > 70 else url
        print(f"  ⚠  {short}\n     {exc}")
        return None


def stars_html(rating) -> str:
    try:
        n = max(0, min(5, int(float(str(rating)))))
    except Exception:
        n = 0
    return "★" * n + "☆" * (5 - n)


def parse_tags(text: str):
    """Возвращает список (label, style). Первый → red, Blue Flag → gold, остальные → out."""
    raw = str(text).strip()
    if not raw or raw.lower() == "none":
        return []
    sep = "·" if "·" in raw else ("," if "," in raw else None)
    parts = [p.strip() for p in raw.split(sep)] if sep else [raw]
    parts = [p for p in parts if p]
    result = []
    first_red_done = False
    for p in parts:
        if "blue flag" in p.lower():
            result.append((p, "gold"))
        elif not first_red_done:
            result.append((p, "red"))
            first_red_done = True
        else:
            result.append((p, "out"))
    return result


def render_rows(h: dict) -> str:
    rows = []
    for key, label in [("meal_plan", "Питание"), ("beach", "Пляж"), ("restaurants", "Рестораны")]:
        val = str(h.get(key, "")).strip()
        if val and val.lower() != "none":
            rows.append(
                f'<div class="row">'
                f'<div class="d-lbl">{label}</div>'
                f'<div class="d-val">{esc(val)}</div>'
                f'</div>'
            )
    tags = parse_tags(h.get("special_features", ""))
    if tags:
        tags_html = "".join(
            f'<div class="tag t-{style}">{esc(label)}</div>'
            for label, style in tags
        )
        rows.append(
            f'<div class="row">'
            f'<div class="d-lbl">Особенности</div>'
            f'<div class="tags">{tags_html}</div>'
            f'</div>'
        )
    return "\n      ".join(rows)


def render_flag_badges(features_str: str) -> str:
    """
    Ищет все вхождения вида 'X flag' (любой порядок — 'blue flag' или 'flag blue')
    и генерирует стопку бейджей с нужным цветом.
    loc-pill занимает top≈18px (высота ≈28px), бейджи стартуют с top=50px, шаг 34px.
    """
    import re
    # Ищем 'COLOR flag' или 'flag COLOR'
    raw = str(features_str)
    found = re.findall(
        r'\b(\w+)\s+flag\b|\bflag\s+(\w+)\b',
        raw, re.IGNORECASE
    )
    # Каждый match — кортеж (color_before, color_after); берём непустой
    colors = [a or b for a, b in found]
    # Убираем дубли, сохраняя порядок
    seen, unique = set(), []
    for c in colors:
        key = c.lower()
        if key not in seen:
            seen.add(key)
            unique.append(c)

    badges = []
    for i, color_word in enumerate(unique):
        key = color_word.lower()
        text_c, star_c, border_c = FLAG_COLORS.get(key, FLAG_COLORS["_default"])
        top = 50 + i * 34
        badges.append(
            f'<div class="flag-badge" style="top:{top}px;border-color:{border_c};">'
            f'<span class="flag-badge-txt">'
            f'<span style="color:{star_c};">★</span>'
            f'<span style="color:{text_c};"> {esc(color_word.title())} Flag</span>'
            f'</span>'
            f'</div>'
        )
    return "\n  ".join(badges)


def render_slide(h: dict, logo_uri: str) -> str:
    photo    = h.get("_photo_b64") or ""
    flag_b64 = h.get("_flag_b64")
    location = h.get("location", "")
    features = h.get("special_features", "")

    flag_img = (
        f'<img class="loc-flag" src="{flag_b64}" alt="">'
        if flag_b64 else ""
    )

    slide = SLIDE_TMPL
    slide = slide.replace("__PHOTO__",        photo)
    slide = slide.replace("__LOGO__",         logo_uri)
    slide = slide.replace("__LOCATION__",     esc(location))
    slide = slide.replace("__FLAG_IMG__",     flag_img)
    slide = slide.replace("__BLUEFLAG__",     render_flag_badges(h.get("flag_url", "")))
    slide = slide.replace("__HOTEL_NAME__",   esc(h.get("hotel_name", "")))
    slide = slide.replace("__LOCATION_SUB__", esc(location))
    slide = slide.replace("__STARS__",        stars_html(h.get("star_rating", 0)))
    slide = slide.replace("__ROWS__",         render_rows(h))
    return slide


# ─── Чтение Excel ─────────────────────────────────────────────────────────────

def read_excel(path: str) -> list:
    print(f"Читаю Excel: {path}")
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    hotels = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not any(v for v in row if v is not None):
            continue
        def cell(idx):
            v = row[idx] if idx < len(row) else None
            return str(v).strip() if v is not None else ""
        hotels.append({
            "photo_url":       cell(0),
            "hotel_name":      cell(1),
            "location":        cell(2),
            "star_rating":     row[3] if len(row) > 3 and row[3] is not None else 0,
            "meal_plan":       cell(4),
            "beach":           cell(5),
            "restaurants":     cell(6),
            "special_features": cell(7),
            "flag_url":        cell(8),
        })
    print(f"Найдено отелей: {len(hotels)}")
    return hotels


# ─── Параллельная загрузка изображений ───────────────────────────────────────

def download_all_images(hotels: list, workers: int = 8):
    tasks = []
    for i, h in enumerate(hotels):
        if h["photo_url"]:
            tasks.append((i, "_photo_b64", h["photo_url"]))
        if h["flag_url"]:
            tasks.append((i, "_flag_b64",  h["flag_url"]))

    if not tasks:
        return

    print(f"\nСкачиваю {len(tasks)} изображений ({workers} потоков)...")
    with ThreadPoolExecutor(max_workers=workers) as ex:
        futs = {
            ex.submit(download_b64, url): (idx, field)
            for idx, field, url in tasks
        }
        done = 0
        for fut in as_completed(futs):
            idx, field = futs[fut]
            hotels[idx][field] = fut.result()
            done += 1
            if done % 5 == 0 or done == len(tasks):
                print(f"  {done}/{len(tasks)}", end="\r")
    print(f"  Готово: {len(tasks)} файлов          ")


# ─── Сборка HTML ──────────────────────────────────────────────────────────────

def build_html(hotels: list, logo_uri: str) -> str:
    slides = [render_slide(h, logo_uri) for h in hotels]
    return (
        "<!DOCTYPE html>\n"
        '<html lang="ru">\n'
        "<head>\n"
        '<meta charset="utf-8">\n'
        "<title>Hotel Slides</title>\n"
        f"<style>\n{CSS}\n</style>\n"
        "</head>\n"
        "<body>\n"
        + "\n".join(slides)
        + "\n</body>\n</html>\n"
    )


# ─── PDF через Playwright ─────────────────────────────────────────────────────

def pdf_playwright(html_file: str, pdf_file: str):
    from playwright.sync_api import sync_playwright
    uri = Path(html_file).resolve().as_uri()
    with sync_playwright() as p:
        browser = p.chromium.launch()
        page = browser.new_page(viewport={"width": 1100, "height": 660})
        page.goto(uri, wait_until="networkidle")
        page.wait_for_timeout(2500)          # ждём загрузку шрифтов
        page.pdf(
            path=pdf_file,
            width="960px",
            height="540px",
            print_background=True,
            margin={"top": "0", "right": "0", "bottom": "0", "left": "0"},
        )
        browser.close()


# ─── PDF через WeasyPrint ─────────────────────────────────────────────────────

def pdf_weasyprint(html_file: str, pdf_file: str):
    from weasyprint import HTML
    HTML(filename=html_file).write_pdf(pdf_file)


# ─── Точка входа ──────────────────────────────────────────────────────────────

def main():
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)

    # 1. Логотип
    print(f"Загружаю логотип: {LOGO_PATH}")
    logo_uri = load_local_as_b64(LOGO_PATH)

    # 2. Данные из Excel
    hotels = read_excel(EXCEL_PATH)
    if not hotels:
        sys.exit("Excel пустой или все строки пустые.")

    # 3. Скачать фото и флаги
    download_all_images(hotels)

    # 4. Собрать HTML
    print("\nГенерирую HTML...")
    html = build_html(hotels, logo_uri)
    html_path = str(Path(OUTPUT_DIR) / "hotel_slides.html")
    Path(html_path).write_text(html, encoding="utf-8")
    print(f"HTML сохранён: {html_path}")

    # 5. Сгенерировать PDF
    pdf_path = str(Path(OUTPUT_DIR) / "hotel_slides.pdf")
    pdf_ok = False

    for fn, name in [(pdf_playwright, "Playwright"), (pdf_weasyprint, "WeasyPrint")]:
        try:
            print(f"\nСоздаю PDF через {name}...")
            fn(html_path, pdf_path)
            print(f"PDF сохранён: {pdf_path}")
            pdf_ok = True
            break
        except ImportError:
            print(f"  {name} не установлен, пропускаю.")
        except Exception as exc:
            print(f"  {name} упал: {exc}")

    if not pdf_ok:
        print("\n⚠  Не удалось сгенерировать PDF.")
        print("   Установите одно из:")
        print("     pip install playwright && playwright install chromium")
        print("     pip install weasyprint")
        print("   Или откройте HTML в браузере и сохраните как PDF (Ctrl+P → PDF).")

    print(f"\n✓ Готово. Файлы в: {OUTPUT_DIR}")


if __name__ == "__main__":
    main()