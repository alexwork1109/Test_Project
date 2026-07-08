#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Парсер меню Додо Пиццы -> база данных в xlsx.

Что делает:
  1. Открывает меню города (по умолчанию Благовещенск) в РЕАЛЬНОМ браузере
     (Playwright + Chromium). Реальный браузер проходит анти-бот-защиту Додо
     и выполняет JavaScript, без которого меню не отрисовывается.
  2. Прокручивает страницу, чтобы подгрузились все категории (пиццы, закуски,
     напитки, десерты, комбо, соусы и т.д.).
  3. Собирает ссылки на все товары и заходит на страницу каждого товара.
  4. С каждого товара снимает: название, описание, цены по размерам/тесту,
     состав, ингредиенты которые можно добавить (+цена), вес и КБЖУ
     (ккал / белки / жиры / углеводы).
  5. Складывает ВСЕ сырые данные в папку dodo_raw/ (HTML + встроенный JSON +
     ответы API) — это «источник правды» на случай, если разметку надо будет
     донастроить.
  6. Собирает итоговый xlsx с несколькими листами.

Запуск:
    python scrape_dodo.py                         # город blagoveschensk
    python scrape_dodo.py --city moscow           # другой город
    python scrape_dodo.py --headful               # видеть браузер (отладка)
    python scrape_dodo.py --limit 10              # только первые 10 товаров (тест)
    python scrape_dodo.py --build-only            # не ходить в сеть, собрать xlsx из dodo_raw/

Сначала установи зависимости (см. README.md):
    pip install -r requirements.txt
    playwright install chromium
"""

import argparse
import json
import re
import sys
import time
from datetime import datetime
from pathlib import Path
from urllib.parse import urljoin, urlparse

BASE = "https://dodopizza.ru"
DEFAULT_CITY = "blagoveschensk"

RAW_DIR = Path("dodo_raw")
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/125.0.0.0 Safari/537.36")


# --------------------------------------------------------------------------- #
#  Утилиты извлечения чисел/текста                                            #
# --------------------------------------------------------------------------- #

def slugify(text: str) -> str:
    text = re.sub(r"[^\w\-]+", "-", text.strip().lower())
    return re.sub(r"-+", "-", text).strip("-") or "item"


def _num(s):
    """'275 ккал' / '9,6 г' -> float."""
    if s is None:
        return None
    m = re.search(r"(\d+[.,]?\d*)", str(s).replace(" ", " "))
    if not m:
        return None
    try:
        return float(m.group(1).replace(",", "."))
    except ValueError:
        return None


def parse_nutrition(text: str) -> dict:
    """
    Из свободного текста страницы товара вытаскивает КБЖУ.
    Ищем русские подписи Додо: 'Энерг. ценность', 'Белки', 'Жиры', 'Углеводы',
    а также вес и на что рассчитано (на 100 г / порцию).
    """
    t = text.replace(" ", " ")
    out = {}

    # ккал: '275 ккал' или 'Энерг. ценность 275'
    m = re.search(r"(\d+[.,]?\d*)\s*ккал", t, re.I) or \
        re.search(r"энерг\w*\D{0,15}(\d+[.,]?\d*)", t, re.I)
    if m:
        out["calories"] = _num(m.group(1))

    for key, label in (("protein", "белк"), ("fat", "жир"), ("carbs", "углевод")):
        # 'Белки 9.6 г' или 'Белки, г 9.6'
        m = re.search(label + r"\w*\D{0,12}(\d+[.,]?\d*)", t, re.I)
        if m:
            out[key] = _num(m.group(1))

    m = re.search(r"(\d+[.,]?\d*)\s*(?:г|гр)\b", t)
    if m:
        out["weight_g"] = _num(m.group(1))

    if re.search(r"на\s*100\s*г", t, re.I):
        out["nutrition_basis"] = "на 100 г"
    elif re.search(r"порци", t, re.I):
        out["nutrition_basis"] = "на порцию"

    return out


# --------------------------------------------------------------------------- #
#  Глубокий поиск товаров внутри произвольного JSON (fallback / обогащение)   #
# --------------------------------------------------------------------------- #

NAME_KEYS = {"name", "title", "productname", "наименование", "displayname"}
PRICE_KEYS = {"price", "pricevalue", "cost", "minprice", "startingprice"}
CAL_KEYS = {"calories", "energy", "energyvalue", "kcal", "ккал", "энергетическаяценность"}
PROT_KEYS = {"protein", "proteins", "белки"}
FAT_KEYS = {"fat", "fats", "жиры"}
CARB_KEYS = {"carbohydrates", "carbs", "углеводы"}
DESC_KEYS = {"description", "descriptiontext", "ingredients", "composition", "состав", "описание"}


def _get(d: dict, keys: set):
    for k, v in d.items():
        if k.lower().replace("_", "").replace(" ", "") in keys:
            return v
    return None


def deep_find_products(node, found: list, path=""):
    """Рекурсивно ищем словари, похожие на карточку товара (есть имя и цена)."""
    if isinstance(node, dict):
        name = _get(node, NAME_KEYS)
        price = _get(node, PRICE_KEYS)
        if isinstance(name, str) and name.strip() and price is not None and _num(price) is not None:
            found.append({
                "name": name.strip(),
                "price": _num(price),
                "description": (_get(node, DESC_KEYS) if isinstance(_get(node, DESC_KEYS), str) else None),
                "calories": _num(_get(node, CAL_KEYS)),
                "protein": _num(_get(node, PROT_KEYS)),
                "fat": _num(_get(node, FAT_KEYS)),
                "carbs": _num(_get(node, CARB_KEYS)),
                "_path": path,
            })
        for k, v in node.items():
            deep_find_products(v, found, f"{path}.{k}")
    elif isinstance(node, list):
        for i, v in enumerate(node):
            deep_find_products(v, found, f"{path}[{i}]")


def extract_json_blobs(html: str) -> list:
    """Достаём __NEXT_DATA__ и любые крупные JSON-объекты из inline-скриптов."""
    blobs = []
    m = re.search(r'<script id="__NEXT_DATA__"[^>]*>(.*?)</script>', html, re.S)
    if m:
        try:
            blobs.append(json.loads(m.group(1)))
        except json.JSONDecodeError:
            pass
    # RSC / прочие крупные встроенные объекты
    for m in re.finditer(r'(\{"[^\n]{200,}?\})</script>', html):
        try:
            blobs.append(json.loads(m.group(1)))
        except json.JSONDecodeError:
            continue
    return blobs


# --------------------------------------------------------------------------- #
#  Разбор одной страницы товара                                               #
# --------------------------------------------------------------------------- #

def parse_addable(text: str) -> list:
    """
    Ингредиенты, которые можно добавить: строки вида 'Моцарелла +59 ₽'.
    Возвращаем [{'name':..., 'price':...}].
    """
    out = []
    for m in re.finditer(r"([А-ЯЁA-Z][А-Яа-яёЁA-Za-z \-]{2,40}?)\s*\+?\s*(\d+)\s*(?:₽|руб|р\.)", text):
        name = m.group(1).strip(" -")
        price = _num(m.group(2))
        if name and price:
            out.append({"name": name, "price": price})
    # уникализируем по имени
    seen, uniq = set(), []
    for a in out:
        if a["name"].lower() not in seen:
            seen.add(a["name"].lower())
            uniq.append(a)
    return uniq


def parse_composition(text: str) -> str:
    """Блок 'Состав' на странице товара."""
    m = re.search(r"Состав[:\s]+(.+?)(?:Пищевая|Энерг|Можно добавить|Добавить|$)", text, re.I | re.S)
    if m:
        return re.sub(r"\s+", " ", m.group(1)).strip(" .;,")[:1000]
    return ""


def parse_prices(text: str) -> list:
    """Все цены на странице (для вариантов размер/тесто)."""
    prices = []
    for m in re.finditer(r"(\d[\d\s ]{1,6})\s*(?:₽|руб|р\.)", text):
        v = _num(m.group(1).replace(" ", "").replace(" ", ""))
        if v:
            prices.append(v)
    return prices


def parse_product_page(page, url: str, category: str) -> dict:
    """Снимаем данные с уже открытой страницы товара."""
    try:
        text = page.inner_text("body")
    except Exception:
        text = ""

    try:
        name = page.inner_text("h1").strip().split("\n")[0]
    except Exception:
        name = ""

    html = page.content()

    rec = {
        "category": category,
        "name": name,
        "description": "",
        "composition": parse_composition(text),
        "addable": parse_addable(text),
        "prices": sorted(set(parse_prices(text))),
        "product_url": url,
    }
    rec.update(parse_nutrition(text))

    # Обогащаем встроенным JSON (точнее, чем текстовые регэкспы)
    for blob in extract_json_blobs(html):
        found = []
        deep_find_products(blob, found)
        for f in found:
            if name and f["name"].strip().lower() == name.strip().lower():
                for k in ("description", "calories", "protein", "fat", "carbs"):
                    if not rec.get(k) and f.get(k):
                        rec[k] = f[k]
    return rec


# --------------------------------------------------------------------------- #
#  Сбор ссылок на товары с меню города                                        #
# --------------------------------------------------------------------------- #

def collect_product_links(page, city: str) -> list:
    hrefs = page.eval_on_selector_all(
        "a[href]", "els => els.map(e => e.getAttribute('href'))"
    )
    links = set()
    pat = re.compile(rf"/{re.escape(city)}/(?:product|p)/", re.I)
    for h in hrefs or []:
        if not h:
            continue
        if pat.search(h) or re.search(r"/(product|p)/[\w\-]+", h):
            links.add(urljoin(BASE, h.split("?")[0]))
    return sorted(links)


def autoscroll(page, rounds=25, pause=0.6):
    """Прокрутка вниз, чтобы подгрузились ленивые секции меню."""
    last = 0
    for _ in range(rounds):
        page.mouse.wheel(0, 4000)
        time.sleep(pause)
        h = page.evaluate("document.body.scrollHeight")
        if h == last:
            break
        last = h


def try_confirm_city(page):
    """Иногда всплывает окно подтверждения города — пытаемся закрыть/подтвердить."""
    for sel in ('button:has-text("Да")', 'button:has-text("Верно")',
                'button:has-text("Подтвердить")', 'button:has-text("Выбрать")'):
        try:
            el = page.query_selector(sel)
            if el and el.is_visible():
                el.click()
                time.sleep(0.5)
                return
        except Exception:
            continue


# --------------------------------------------------------------------------- #
#  Основной проход по сети                                                    #
# --------------------------------------------------------------------------- #

def scrape(city: str, headful: bool, limit: int) -> list:
    from playwright.sync_api import sync_playwright

    RAW_DIR.mkdir(exist_ok=True)
    api_dumps = RAW_DIR / "api"
    api_dumps.mkdir(exist_ok=True)

    records = []
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not headful)
        ctx = browser.new_context(user_agent=UA, locale="ru-RU",
                                   viewport={"width": 1366, "height": 900})
        page = ctx.new_page()

        # Перехватываем и сохраняем все JSON-ответы API (там КБЖУ/ингредиенты)
        counter = {"n": 0}

        def on_response(resp):
            ct = (resp.headers.get("content-type") or "")
            if "application/json" in ct:
                try:
                    data = resp.json()
                except Exception:
                    return
                counter["n"] += 1
                fn = api_dumps / f"{counter['n']:04d}_{slugify(urlparse(resp.url).path)[:60]}.json"
                try:
                    fn.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
                except Exception:
                    pass

        page.on("response", on_response)

        menu_url = f"{BASE}/{city}"
        print(f"[1/3] Открываю меню: {menu_url}")
        page.goto(menu_url, wait_until="domcontentloaded", timeout=60000)
        time.sleep(3)
        try_confirm_city(page)
        autoscroll(page)

        (RAW_DIR / "menu.html").write_text(page.content(), encoding="utf-8")

        links = collect_product_links(page, city)
        print(f"[2/3] Найдено ссылок на товары: {len(links)}")
        if limit:
            links = links[:limit]

        # Определяем категорию по секциям меню (по тексту заголовков рядом со ссылкой)
        # Здесь просто помечаем 'меню', категорию уточняем из данных товара/JSON.
        for i, url in enumerate(links, 1):
            print(f"    ({i}/{len(links)}) {url}")
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=45000)
                time.sleep(1.5)
                rec = parse_product_page(page, url, category="")
                records.append(rec)
                # сохраняем html товара
                (RAW_DIR / f"product_{i:03d}_{slugify(rec.get('name') or 'item')}.html"
                 ).write_text(page.content(), encoding="utf-8")
            except Exception as e:
                print(f"       ! пропуск: {e}")
            time.sleep(0.4)  # вежливая пауза

        browser.close()

    # сохраняем разобранные записи
    (RAW_DIR / "parsed.json").write_text(
        json.dumps(records, ensure_ascii=False, indent=2), encoding="utf-8")
    return records


# --------------------------------------------------------------------------- #
#  Сборка из уже сохранённого сырья (без сети)                                #
# --------------------------------------------------------------------------- #

def build_from_raw() -> list:
    parsed = RAW_DIR / "parsed.json"
    if parsed.exists():
        return json.loads(parsed.read_text(encoding="utf-8"))

    # если parsed.json нет — пробуем восстановить из api-дампов глубоким поиском
    records = []
    for f in sorted((RAW_DIR / "api").glob("*.json")) if (RAW_DIR / "api").exists() else []:
        try:
            blob = json.loads(f.read_text(encoding="utf-8"))
        except Exception:
            continue
        found = []
        deep_find_products(blob, found)
        for x in found:
            records.append({
                "category": "",
                "name": x["name"],
                "description": x.get("description") or "",
                "composition": "",
                "addable": [],
                "prices": [x["price"]] if x.get("price") else [],
                "calories": x.get("calories"),
                "protein": x.get("protein"),
                "fat": x.get("fat"),
                "carbs": x.get("carbs"),
                "product_url": "",
            })
    # дедуп по имени
    seen, uniq = set(), []
    for r in records:
        if r["name"].lower() not in seen:
            seen.add(r["name"].lower())
            uniq.append(r)
    return uniq


# --------------------------------------------------------------------------- #
#  Запись xlsx                                                                #
# --------------------------------------------------------------------------- #

def write_xlsx(records: list, city: str, out_path: Path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    wb = Workbook()

    # --- Лист 1: Меню ---
    ws = wb.active
    ws.title = "Меню"
    headers = ["Категория", "Название", "Описание", "Состав",
               "Цены, ₽", "Мин. цена, ₽", "Вес, г",
               "Ккал", "Белки, г", "Жиры, г", "Углеводы, г",
               "Расчёт КБЖУ", "Можно добавить (ингредиент: цена)", "Ссылка"]
    ws.append(headers)

    def fmt_addable(lst):
        return "; ".join(f"{a['name']}: {int(a['price'])}₽" for a in (lst or []))

    for r in records:
        prices = r.get("prices") or []
        ws.append([
            r.get("category", ""),
            r.get("name", ""),
            r.get("description", ""),
            r.get("composition", ""),
            ", ".join(str(int(p)) for p in prices),
            (min(prices) if prices else None),
            r.get("weight_g"),
            r.get("calories"),
            r.get("protein"),
            r.get("fat"),
            r.get("carbs"),
            r.get("nutrition_basis", ""),
            fmt_addable(r.get("addable")),
            r.get("product_url", ""),
        ])

    # --- Лист 2: Добавки (уникальные ингредиенты) ---
    ws2 = wb.create_sheet("Добавки")
    ws2.append(["Ингредиент", "Цена, ₽", "Встречается в товарах"])
    agg = {}
    for r in records:
        for a in r.get("addable") or []:
            key = a["name"].lower()
            agg.setdefault(key, {"name": a["name"], "price": a["price"], "count": 0})
            agg[key]["count"] += 1
    for a in sorted(agg.values(), key=lambda x: x["name"].lower()):
        ws2.append([a["name"], int(a["price"]), a["count"]])

    # --- Лист 3: Инфо ---
    ws3 = wb.create_sheet("Инфо")
    ws3.append(["Город", city])
    ws3.append(["Источник", f"{BASE}/{city}"])
    ws3.append(["Дата парсинга", datetime.now().strftime("%Y-%m-%d %H:%M")])
    ws3.append(["Всего товаров", len(records)])
    ws3.append(["Сырые данные", str(RAW_DIR.resolve())])
    ws3.append(["", ""])
    ws3.append(["Если поля пустые — отправь папку dodo_raw/ разработчику,", ""])
    ws3.append(["чтобы донастроить парсер под текущую разметку сайта.", ""])

    # оформление
    header_fill = PatternFill("solid", fgColor="C00000")
    for sheet in (ws, ws2, ws3):
        for cell in sheet[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = header_fill
            cell.alignment = Alignment(vertical="center")
        sheet.freeze_panes = "A2"
        # авто-ширина (грубо)
        for col in range(1, sheet.max_column + 1):
            letter = get_column_letter(col)
            width = max((len(str(sheet.cell(r, col).value or "")) for r in range(1, min(sheet.max_row, 200) + 1)), default=10)
            sheet.column_dimensions[letter].width = min(max(width + 2, 12), 60)

    wb.save(out_path)


# --------------------------------------------------------------------------- #

def main():
    ap = argparse.ArgumentParser(description="Парсер меню Додо Пиццы -> xlsx")
    ap.add_argument("--city", default=DEFAULT_CITY, help="слаг города (blagoveschensk, moscow, ...)")
    ap.add_argument("--headful", action="store_true", help="показать окно браузера")
    ap.add_argument("--limit", type=int, default=0, help="ограничить число товаров (для теста)")
    ap.add_argument("--build-only", action="store_true", help="собрать xlsx из dodo_raw/ без похода в сеть")
    ap.add_argument("--out", default=None, help="имя выходного xlsx")
    args = ap.parse_args()

    out = Path(args.out or f"dodo_menu_{args.city}.xlsx")

    if args.build_only:
        records = build_from_raw()
        if not records:
            print("В dodo_raw/ нет данных. Сначала запусти без --build-only.", file=sys.stderr)
            sys.exit(1)
    else:
        try:
            records = scrape(args.city, args.headful, args.limit)
        except ImportError:
            print("Playwright не установлен. Выполни:\n"
                  "  pip install -r requirements.txt\n"
                  "  playwright install chromium", file=sys.stderr)
            sys.exit(1)

    write_xlsx(records, args.city, out)
    print(f"\n[3/3] Готово: {out.resolve()}  (товаров: {len(records)})")
    print(f"Сырые данные сохранены в: {RAW_DIR.resolve()}")


if __name__ == "__main__":
    main()
