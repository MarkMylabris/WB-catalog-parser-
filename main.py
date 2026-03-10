"""
Wildberries Parser — «пальто из натуральной шерсти»
Данные берутся из поискового API (всё кроме описания/характеристик)
+ описание и характеристики парсятся с HTML страницы товара через JS.

Зависимости: pip install selenium openpyxl
Нужен: Google Chrome / Chromium

Создаёт:
  wb_catalog_full.xlsx      — полный каталог
  wb_catalog_filtered.xlsx  — рейтинг ≥ 4.5, цена ≤ 10000, страна = Россия
"""

import json, time, random
from urllib.parse import quote
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── настройки ─────────────────────────────────────────────────────────────────
QUERY        = "пальто из натуральной шерсти"
MAX_PRODUCTS = 100
DELAY_ITEM   = (4.0, 7.0)   # пауза между товарами
DELAY_PAGE   = (10.0, 15.0) # пауза между страницами поиска

COLUMNS = [
    "Ссылка на товар", "Артикул", "Название", "Цена (руб.)",
    "Описание", "Ссылки на изображения", "Характеристики",
    "Название селлера", "Ссылка на селлера",
    "Размеры", "Остатки", "Рейтинг", "Количество отзывов",
]
COL_WIDTHS = {
    "Ссылка на товар": 35, "Артикул": 12, "Название": 35,
    "Цена (руб.)": 12, "Описание": 45, "Ссылки на изображения": 60,
    "Характеристики": 50, "Название селлера": 25, "Ссылка на селлера": 35,
    "Размеры": 20, "Остатки": 10, "Рейтинг": 10, "Количество отзывов": 15,
}

#driver
def make_driver():
    opts = Options()
    opts.add_argument("--headless=new")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-blink-features=AutomationControlled")
    opts.add_argument("--window-size=1920,1080")
    opts.add_argument("--lang=ru-RU")
    opts.add_argument("--user-agent=Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")
    opts.add_experimental_option("excludeSwitches", ["enable-automation"])
    opts.add_experimental_option("useAutomationExtension", False)
    driver = webdriver.Chrome(options=opts)
    driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument",
        {"source": "Object.defineProperty(navigator, 'webdriver', {get: () => undefined})"})
    return driver

JS_FETCH = """
return await (async () => {
    try {
        const r = await fetch(arguments[0], {headers: {"Accept": "application/json"}});
        return {status: r.status, body: await r.text()};
    } catch(e) { return {status: 0, body: String(e)}; }
})();
"""

# JS для извлечения описания и характеристик со страницы карточки
JS_CARD_DATA = """
return (() => {
    const chars = [];
    const seen = new Set();

    document.querySelectorAll('table[class*="table--"]').forEach(table => {
        const lines = table.innerText.trim().split('\\n').map(s => s.trim()).filter(Boolean);
        let i = 0;
        while (i < lines.length) {
            const k = lines[i];
            const v = lines[i + 1];
            // Пропускаем заголовки секций (нет пары или следующая строка — тоже заголовок)
            if (!v || v === 'Основная информация' || v === 'Дополнительная информация') {
                i++; continue;
            }
            if (k === 'Основная информация' || k === 'Дополнительная информация') {
                i++; continue;
            }
            const key = k + ': ' + v;
            if (!seen.has(k)) { seen.add(k); chars.push(key); }
            i += 2;
        }
    });

    // Описание — ищем блок после заголовка "Описание"
    let desc = '';
    const body = document.body.innerText;
    const idx = body.indexOf('\\nОписание\\n');
    if (idx >= 0) {
        const after = body.substring(idx + 10, idx + 3000);
        const end = after.search(/\\n(Бренд|Отзывы|Похожие|Вопросы|Оценки)/);
        desc = (end > 0 ? after.substring(0, end) : after).trim();
    }

    return {description: desc, characteristics: chars.join('\\n')};
})();
"""

def js_fetch(driver, url, retries=3):
    for attempt in range(retries):
        try:
            r = driver.execute_script(JS_FETCH, url)
            if r["status"] == 200 and r["body"]:
                return json.loads(r["body"])
            if r["status"] == 429:
                wait = 20 + random.uniform(5, 15) * (attempt + 1)
                print(f"    429 — пауза {wait:.0f} сек...")
                time.sleep(wait)
                continue
        except Exception as e:
            print(f"    fetch error: {e}")
            time.sleep(5)
    return None

#вспомогательные
def basket_host(nm):
    v = nm // 100000
    for thr, h in [(143,"01"),(287,"02"),(431,"03"),(719,"04"),(1007,"05"),(1061,"06"),
                   (1115,"07"),(1169,"08"),(1313,"09"),(1601,"10"),(1655,"11"),(1919,"12"),
                   (2045,"13"),(2189,"14"),(2405,"15"),(2621,"16"),(2837,"17")]:
        if v <= thr: return h
    return "18"

def image_urls(nm, count):
    h = basket_host(nm)
    v, p = nm // 100000, nm // 1000
    base = f"https://basket-{h}.wbbasket.ru/vol{v}/part{p}/{nm}/images/big"
    return ", ".join(f"{base}/{i}.webp" for i in range(1, count + 1))

def extract_sizes(product):
    return ", ".join(
        (sz.get("name") or sz.get("origName") or "").strip()
        for sz in product.get("sizes", [])
        if (sz.get("name") or sz.get("origName") or "").strip()
    ) or "—"

def extract_price(product):
    # Цена из sizes[0].price.product (в копейках * 100)
    for sz in product.get("sizes", []):
        p = sz.get("price", {}).get("product", 0)
        if p:
            return round(p / 100)
    return 0

def get_card_details(driver, nm):
    url = f"https://www.wildberries.ru/catalog/{nm}/detail.aspx"
    try:
        driver.get(url)
        # Ждём таблицу
        for _ in range(10):
            time.sleep(1)
            if driver.execute_script("return !!document.querySelector('table[class*=\"table--\"]');"):
                break

        # Кликаем кнопку «Характеристики и описание» для раскрытия полного списка
        clicked = driver.execute_script("""
            const btn = Array.from(document.querySelectorAll('button')).find(
                b => b.innerText.trim().includes('Характеристики') || b.innerText.trim().includes('описание')
            );
            if (btn) { btn.click(); return true; }
            return false;
        """)
        if clicked:
            time.sleep(3)  # ждём раскрытия

        result = driver.execute_script(JS_CARD_DATA)
        chars = (result or {}).get("characteristics", "") or ""
        desc  = (result or {}).get("description", "") or ""

        if not chars or chars == "—":
            chars = driver.execute_script("""
                const t = document.querySelector('table[class*="table--"]');
                if (!t) return '';
                const lines = t.innerText.trim().split('\\n').map(s => s.trim()).filter(Boolean);
                const rows = [];
                for (let i = 0; i + 1 < lines.length; i += 2) rows.push(lines[i] + ': ' + lines[i+1]);
                return rows.join('\\n');
            """) or "—"

        return {"description": desc, "characteristics": chars or "—"}
    except Exception as e:
        print(f"    card page error: {e}")
        return {"description": "", "characteristics": "—"}

#сбор данных
def collect(query, max_items):
    rows = []
    print(f"Поиск: «{query}»")
    print("Запуск браузера...")
    driver = make_driver()

    try:
        # Warmup
        print("  Warmup...")
        driver.get("https://www.wildberries.ru/")
        time.sleep(6)
        driver.get(f"https://www.wildberries.ru/catalog/0/search.aspx?search={quote(query)}")
        time.sleep(8)

        page = 1
        while len(rows) < max_items:
            print(f"\n  Страница {page}...")
            time.sleep(random.uniform(5, 8))

            data = js_fetch(driver, (
                f"https://search.wb.ru/exactmatch/ru/common/v5/search"
                f"?appType=1&curr=rub&dest=-1257786&page={page}"
                f"&query={quote(query)}&resultset=catalog&sort=popular"
                f"&spp=30&suppressSpellcheck=false"
            ))
            if not data:
                print("  Нет данных, завершаем.")
                break

            products = data.get("products") or data.get("data", {}).get("products", [])
            if not products:
                print(f"  Нет товаров на стр.{page}, завершаем.")
                break

            print(f"  Страница {page}: {len(products)} товаров")

            for p in products:
                if len(rows) >= max_items:
                    break

                nm       = p["id"]
                brand    = p.get("brand", "")
                name     = p.get("name", "—")
                title    = f"{brand} {name}".strip() if brand else name
                price    = extract_price(p)
                rating   = p.get("reviewRating") or p.get("rating") or 0.0
                feedback = p.get("feedbacks") or 0
                supplier = (p.get("supplier") or "—").strip()
                sid      = p.get("supplierId", "")
                seller_link = f"https://www.wildberries.ru/seller/{sid}" if sid else "—"
                sizes    = extract_sizes(p)
                stock    = p.get("totalQuantity", 0)
                pics     = p.get("pics", 4)
                imgs     = image_urls(nm, min(pics, 6))

                print(f"    [{len(rows)+1:>3}] nm={nm}  {title[:50]}")

                # Открываем страницу товара для описания и характеристик
                details = get_card_details(driver, nm)
                description = details.get("description", "")
                chars       = details.get("characteristics", "—") or "—"

                rows.append({
                    "Ссылка на товар":       f"https://www.wildberries.ru/catalog/{nm}/detail.aspx",
                    "Артикул":               nm,
                    "Название":              title,
                    "Цена (руб.)":           price,
                    "Описание":              description,
                    "Ссылки на изображения": imgs,
                    "Характеристики":        chars,
                    "Название селлера":      supplier,
                    "Ссылка на селлера":     seller_link,
                    "Размеры":               sizes,
                    "Остатки":               stock,
                    "Рейтинг":               rating,
                    "Количество отзывов":    feedback,
                })

                time.sleep(random.uniform(*DELAY_ITEM))

                # Возвращаемся на страницу поиска чтобы не потерять контекст
                driver.get(f"https://www.wildberries.ru/catalog/0/search.aspx?search={quote(query)}")
                time.sleep(random.uniform(3, 5))

            page += 1
            time.sleep(random.uniform(*DELAY_PAGE))

    finally:
        driver.quit()

    print(f"\nВсего собрано: {len(rows)} товаров")
    return rows

#XLSX
THIN   = Side(style="thin", color="CCCCCC")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_COLS = {"Описание", "Характеристики", "Ссылки на изображения"}

def write_xlsx(rows, path, title, color):
    wb = Workbook()
    ws = wb.active
    ws.title = title
    ws.freeze_panes = "A2"
    fill = PatternFill("solid", start_color=color)
    hf = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    bf = Font(name="Arial", size=9)

    for ci, col in enumerate(COLUMNS, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.font = hf; c.fill = fill; c.border = BORDER
        c.alignment = Alignment(horizontal="center", vertical="top", wrap_text=True)
        ws.column_dimensions[get_column_letter(ci)].width = COL_WIDTHS.get(col, 18)
    ws.row_dimensions[1].height = 32

    for ri, row in enumerate(rows, 2):
        for ci, col in enumerate(COLUMNS, 1):
            c = ws.cell(row=ri, column=ci, value=row.get(col, ""))
            c.font = bf; c.border = BORDER
            h = "left" if col in WRAP_COLS else "center"
            c.alignment = Alignment(horizontal=h, vertical="top", wrap_text=True)
        ws.row_dimensions[ri].height = 65

    ws.auto_filter.ref = ws.dimensions
    wb.save(path)
    print(f"  Сохранено: {path}  ({len(rows)} строк)")

def filter_rows(rows):
    out = []
    for r in rows:
        try:    rating = float(r["Рейтинг"])
        except: rating = 0.0
        try:    price = float(r["Цена (руб.)"])
        except: price = 0.0
        if rating < 4.5 or price > 10000: continue
        if "россия" not in (r.get("Характеристики") or "").lower(): continue
        out.append(r)
    return out

def main():
    rows = collect(QUERY, MAX_PRODUCTS)
    if not rows:
        print("Данные не получены.")
        return
    write_xlsx(rows, "wb_catalog_full.xlsx", "Полный каталог", "1F4E79")
    filtered = filter_rows(rows)
    print(f"По фильтру (рейтинг ≥ 4.5, цена ≤ 10 000 ₽, Россия): {len(filtered)} товаров")
    write_xlsx(filtered, "wb_catalog_filtered.xlsx", "Выборка", "375623")
    print("Готово!")

if __name__ == "__main__":
    main()