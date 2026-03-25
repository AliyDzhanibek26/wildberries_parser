#!/usr/bin/env python3
"""
Wildberries parser — "пальто из натуральной шерсти"
Выходные файлы: wb_catalog.xlsx (все товары), wb_catalog_filtered.xlsx
"""

import time
import logging
from dataclasses import dataclass, field
from typing import Optional

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
logger = logging.getLogger(__name__)

SEARCH_QUERY = "пальто из натуральной шерсти"
DEST = "-1257786"   # dest Москвы, используется как дефолт во всех запросах к WB
REQUEST_DELAY = 0.5
BATCH_SIZE = 100
MAX_RETRIES = 5

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/122.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "ru-RU,ru;q=0.9,en-US;q=0.8,en;q=0.7",
    # Accept-Encoding намеренно не указан: requests по умолчанию шлёт gzip/deflate,
    # которые умеет декодировать сам. Явное добавление br/zstd вынуждает сервер
    # отвечать brotli/zstd, а requests без доп. библиотек их не распакует.
    "Origin": "https://www.wildberries.ru",
    "Referer": "https://www.wildberries.ru/",
    "sec-ch-ua": '"Chromium";v="122", "Not(A:Brand";v="24", "Google Chrome";v="122"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "cross-site",
}

OUTPUT_FULL = "wb_catalog.xlsx"
OUTPUT_FILTERED = "wb_catalog_filtered.xlsx"


@dataclass
class Product:
    article: int = 0
    name: str = ""
    url: str = ""
    price: float = 0.0
    rating: float = 0.0
    feedbacks: int = 0
    seller_name: str = ""
    seller_id: int = 0
    seller_url: str = ""
    sizes: str = ""
    stock: int = 0
    description: str = ""
    images: str = ""
    characteristics: dict = field(default_factory=dict)
    country: str = ""


# Диапазоны vol → номер CDN-корзины. Добавляются по мере роста инфраструктуры WB.
_BASKET_RANGES: list[tuple[int, str]] = [
    (143,  "01"), (287,  "02"), (431,  "03"), (719,  "04"), (1007, "05"),
    (1061, "06"), (1115, "07"), (1169, "08"), (1313, "09"), (1601, "10"),
    (1655, "11"), (1919, "12"), (2045, "13"), (2189, "14"), (2405, "15"),
    (2621, "16"), (2837, "17"), (3053, "18"), (3269, "19"), (3485, "20"),
    (3701, "21"), (3917, "22"), (4133, "23"), (4349, "24"), (4565, "25"),
    (4781, "26"), (4997, "27"), (5213, "28"), (5429, "29"), (5645, "30"),
    (5861, "31"), (6077, "32"),
]


def _basket_host(article: int) -> str:
    vol = article // 100_000
    for threshold, host in _BASKET_RANGES:
        if vol <= threshold:
            return host
    return "33"


def _cdn_base(article: int) -> str:
    vol = article // 100_000
    part = article // 1_000
    return f"https://basket-{_basket_host(article)}.wbbasket.ru/vol{vol}/part{part}/{article}"


def _image_urls(article: int, count: int) -> list[str]:
    base = f"{_cdn_base(article)}/images/big"
    return [f"{base}/{i}.webp" for i in range(1, count + 1)]


def _warm_up_session(session: requests.Session) -> None:
    try:
        session.get(
            "https://www.wildberries.ru/",
            headers={
                **HEADERS,
                "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
                "sec-fetch-dest": "document",
                "sec-fetch-mode": "navigate",
                "sec-fetch-site": "none",
            },
            timeout=15,
        )
        logger.info("Сессия инициализирована.")
        time.sleep(1.0)
    except Exception as exc:
        logger.warning("Warm-up: %s", exc)


def _get(
    session: requests.Session,
    url: str,
    skip_404: bool = False,
    **kwargs,
) -> Optional[requests.Response]:
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            resp = session.get(url, headers=HEADERS, timeout=15, **kwargs)
            if resp.status_code == 404 and skip_404:
                return None
            if resp.status_code == 429:
                wait = 2 ** attempt
                logger.warning("429 — ждём %d с (попытка %d/%d)", wait, attempt, MAX_RETRIES)
                time.sleep(wait)
                continue
            resp.raise_for_status()
            return resp
        except requests.HTTPError as exc:
            if getattr(exc.response, "status_code", 0) == 404 and skip_404:
                return None
            if attempt < MAX_RETRIES:
                wait = 2 ** attempt
                logger.warning("HTTP %s — retry через %d с", exc, wait)
                time.sleep(wait)
            else:
                logger.error("GET %s — %s", url, exc)
                return None
        except requests.RequestException as exc:
            logger.warning("GET %s — %s", url, exc)
            return None
    return None


def _parse_json(resp: requests.Response) -> Optional[dict | list]:
    try:
        return resp.json()
    except Exception:
        pass
    try:
        import json
        return json.loads(resp.content.decode("utf-8"))
    except Exception:
        return None


def fetch_search_page(query: str, page: int, session: requests.Session) -> list[dict]:
    url = "https://search.wb.ru/exactmatch/ru/common/v4/search"
    params = {
        "appType": "1",
        "curr": "rub",
        "dest": DEST,
        "query": query,
        "resultset": "catalog",
        "sort": "popular",
        "spp": "30",
        "suppressSpellcheck": "false",
        "page": str(page),
    }
    resp = _get(session, url, params=params)
    if resp is None:
        return []
    data = _parse_json(resp)
    if not data:
        return []
    return data.get("products") or data.get("data", {}).get("products", [])


def fetch_card_details(articles: list[int], session: requests.Session) -> dict[int, dict]:
    nm_param = ";".join(map(str, articles))
    resp = _get(
        session,
        "https://card.wb.ru/cards/v4/detail",
        params={"appType": "1", "curr": "rub", "dest": DEST, "nm": nm_param},
    )
    if resp is None:
        return {}
    data = _parse_json(resp)
    if not data:
        return {}
    products = data.get("products") or data.get("data", {}).get("products", [])
    return {p["id"]: p for p in products}


def fetch_card_json(article: int, session: requests.Session) -> dict:
    vol = article // 100_000
    part = article // 1_000
    base_basket = int(_basket_host(article))

    # Границы корзин иногда сдвигаются, поэтому пробуем ±2 при 404
    for delta in (0, -1, 1, -2, 2):
        b = base_basket + delta
        if b < 1:
            continue
        url = f"https://basket-{b:02d}.wbbasket.ru/vol{vol}/part{part}/{article}/info/ru/card.json"
        resp = _get(session, url, skip_404=True)
        if resp is not None:
            data = _parse_json(resp)
            if isinstance(data, dict) and data:
                return data

    return {}


def _parse_characteristics(card: dict) -> dict[str, str]:
    result: dict[str, str] = {}
    for group in card.get("grouped_options", []):
        group_name = group.get("group_name") or group.get("name", "Прочее")
        for opt in group.get("options", []):
            result[f"{group_name} / {opt.get('name', '')}"] = str(opt.get("value", ""))
    if not result:
        for opt in card.get("options", []):
            result[opt.get("name", "")] = str(opt.get("value", ""))
    return result


def _extract_country(characteristics: dict[str, str]) -> str:
    for key, val in characteristics.items():
        if "страна" in key.lower():
            return val
    return ""


def _parse_sizes_and_stock(detail: dict) -> tuple[str, int]:
    sizes, total_stock = [], 0
    for size in detail.get("sizes", []):
        name = (size.get("name") or size.get("origName") or "").strip()
        if name:
            sizes.append(name)
        for s in size.get("stocks", []):
            total_stock += s.get("qty", 0)
    return ", ".join(sizes), total_stock


def _parse_price(detail: dict) -> float:
    for size in detail.get("sizes", []):
        p = size.get("price", {}).get("product", 0)
        if p:
            return round(p / 100, 2)  # копейки → рубли
    return 0.0


def collect_search_results(session: requests.Session) -> list[Product]:
    products: list[Product] = []
    page = 1
    while True:
        logger.info("Страница поиска %d …", page)
        raw_list = fetch_search_page(SEARCH_QUERY, page, session)
        if not raw_list:
            logger.info("Страница %d пустая, стоп.", page)
            break

        for raw in raw_list:
            article = raw.get("id", 0)
            if not article:
                continue
            p = Product(
                article=article,
                name=raw.get("name", ""),
                url=f"https://www.wildberries.ru/catalog/{article}/detail.aspx",
                rating=raw.get("reviewRating", 0.0),
                feedbacks=raw.get("feedbacks", 0),
                seller_name=raw.get("supplier", ""),
                seller_id=raw.get("supplierId", 0),
                seller_url=(
                    f"https://www.wildberries.ru/seller/{raw['supplierId']}"
                    if raw.get("supplierId") else ""
                ),
            )
            products.append(p)

        logger.info("Стр. %d: %d шт. (всего %d)", page, len(raw_list), len(products))
        if len(raw_list) < 100:
            break
        page += 1
        time.sleep(REQUEST_DELAY)

    return products


def enrich_with_card_details(products: list[Product], session: requests.Session) -> None:
    for i in range(0, len(products), BATCH_SIZE):
        batch = products[i : i + BATCH_SIZE]
        logger.info("Card details: %d–%d …", i + 1, i + len(batch))
        detail_map = fetch_card_details([p.article for p in batch], session)
        for p in batch:
            d = detail_map.get(p.article)
            if not d:
                continue
            p.price = _parse_price(d)
            p.sizes, p.stock = _parse_sizes_and_stock(d)
            pics = d.get("pics") or 0
            if pics:
                p.images = ", ".join(_image_urls(p.article, pics))
        time.sleep(REQUEST_DELAY)


def enrich_with_card_json(products: list[Product], session: requests.Session) -> None:
    total = len(products)
    for idx, p in enumerate(products, 1):
        logger.info("[%d/%d] %d …", idx, total, p.article)
        card = fetch_card_json(p.article, session)
        if card:
            p.description = card.get("description", "")
            p.characteristics = _parse_characteristics(card)
            p.country = _extract_country(p.characteristics)
        time.sleep(REQUEST_DELAY)


_BASE_COLUMNS: list[tuple[str, str]] = [
    ("Ссылка на товар",    "url"),
    ("Артикул",            "article"),
    ("Название",           "name"),
    ("Цена (руб)",         "price"),
    ("Описание",           "description"),
    ("Ссылки на изображения", "images"),
    ("Название селлера",   "seller_name"),
    ("Ссылка на селлера",  "seller_url"),
    ("Размеры",            "sizes"),
    ("Остаток (шт)",       "stock"),
    ("Рейтинг",            "rating"),
    ("Кол-во отзывов",     "feedbacks"),
]
_COL_WIDTHS: list[int] = [45, 13, 45, 12, 70, 90, 28, 45, 32, 12, 10, 14]


def write_xlsx(products: list[Product], filepath: str, char_keys: list[str]) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Товары"

    hfill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    hfont = Font(color="FFFFFF", bold=True, size=10)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    top = Alignment(vertical="top", wrap_text=True)

    for col_idx, header in enumerate([c[0] for c in _BASE_COLUMNS] + char_keys, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill, cell.font, cell.alignment = hfill, hfont, center
    ws.row_dimensions[1].height = 30

    for row_idx, p in enumerate(products, 2):
        for col_idx, (_, attr) in enumerate(_BASE_COLUMNS, 1):
            ws.cell(row=row_idx, column=col_idx, value=getattr(p, attr)).alignment = top
        for ci, key in enumerate(char_keys, len(_BASE_COLUMNS) + 1):
            ws.cell(row=row_idx, column=ci, value=p.characteristics.get(key, ""))

    for i, w in enumerate(_COL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for i in range(len(_BASE_COLUMNS) + 1, len(_BASE_COLUMNS) + len(char_keys) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 25

    ws.freeze_panes = "A2"
    wb.save(filepath)
    logger.info("Сохранено %d товаров → %s", len(products), filepath)


def _collect_char_keys(products: list[Product]) -> list[str]:
    seen: set[str] = set()
    keys: list[str] = []
    for p in products:
        for k in p.characteristics:
            if k not in seen:
                keys.append(k)
                seen.add(k)
    return keys


def main() -> None:
    session = requests.Session()
    logger.info("Запрос: «%s»", SEARCH_QUERY)
    _warm_up_session(session)

    products = collect_search_results(session)
    if not products:
        logger.error("Товары не найдены.")
        return
    logger.info("Всего товаров: %d", len(products))

    enrich_with_card_details(products, session)
    enrich_with_card_json(products, session)

    char_keys = _collect_char_keys(products)
    write_xlsx(products, OUTPUT_FULL, char_keys)

    filtered = [
        p for p in products
        if p.rating >= 4.5 and 0 < p.price <= 10_000 and "россия" in p.country.lower()
    ]
    logger.info("Отфильтровано (≥4.5 / ≤10000 / Россия): %d товаров", len(filtered))
    write_xlsx(filtered, OUTPUT_FILTERED, _collect_char_keys(filtered))


if __name__ == "__main__":
    main()
