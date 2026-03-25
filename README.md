# Wildberries Parser — «пальто из натуральной шерсти»

Парсер собирает каталог товаров по поисковому запросу с сайта wildberries.ru
и сохраняет результаты в два XLSX-файла.

## Что собирается

| Поле | Источник |
|---|---|
| Ссылка на товар | search API |
| Артикул | search API |
| Название | search API |
| Цена (с учётом скидки) | search API |
| Описание | CDN basket (`description.json`) |
| Ссылки на изображения | CDN basket (сформированы по шаблону) |
| Все характеристики | CDN basket (`card.json` → `grouped_options`) |
| Название селлера | search API |
| Ссылка на селлера | сформирована по `supplierId` |
| Размеры | cards API (`sizes[].name`) |
| Остатки (шт) | cards API (`sizes[].stocks[].qty`) |
| Рейтинг | search API |
| Кол-во отзывов | search API |

## Выходные файлы

- **`wb_catalog.xlsx`** — полный каталог  
- **`wb_catalog_filtered.xlsx`** — отфильтрованная выборка:  
  рейтинг ≥ 4.5, цена ≤ 10 000 руб., страна производства = Россия

## Установка и запуск

```bash
python -m venv .venv
source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python parser.py
```

Требуется Python 3.10+.

## Принцип работы

1. **Поиск** — постраничный обход `search.wb.ru` (до 100 товаров/страница).  
2. **Card details** — батч-запросы к `card.wb.ru` (по 100 артикулов) для получения размеров и остатков.  
3. **CDN** — поштучные запросы к `basket-XX.wbbasket.ru` для описания и характеристик.  
   URL корзины вычисляется детерминированно по артикулу (диапазоны `vol`).

Между запросами выдерживается задержка 0.4 с, чтобы не перегружать серверы.
