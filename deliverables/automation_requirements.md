# Требования на автоматизацию загрузки Mock Commerce API

**Источник:** Mock Commerce API v1 | **Целевая витрина:** orders, payments → сверка с sales_1c  
**Объём:** 1 страница

## Эндпоинты и сущности

| Эндпоинт | Сущность | Ключевые поля |
|----------|----------|---------------|
| `GET /v1/orders` | Заказ + строки | `order_id`, `channel_code`, `status`, `created_at`, `updated_at`, `delivered_at`, `items[].line_id`, `sku`, `quantity`, `unit_price`, `discount_amount`, `vat_rate` |
| `GET /v1/payments` | Платёжная операция | `operation_id`, `order_id`, `channel_code`, `operation_type`, `amount`, `commission`, `occurred_at`, `updated_at` |

## Параметры загрузки

- **Первичная:** `updated_from` = min(история), `updated_to` = текущая дата UTC; orders — постранично (`page_size`≤100), payments — cursor (`limit`≤200).
- **Ежедневная:** rolling window 30 дней (`updated_from` = today−30) для orders; payments — `occurred_from` = today−30 с overlap +7 дней для late postings.
- **Reconciliation window:** операции до 10-го числа следующего месяца для закрытия (срез 10.08 — включить августовские оплаты июльской реализации).

## Пагинация, лимиты, retry

- Rate limit: 60 req/min; при HTTP 429 — пауза `Retry-After`.
- HTTP 401 — refresh token, 1 retry; HTTP 500–504 — до 3 retries (1s/2s/4s); HTTP 400 — stop, лог ошибки.
- Контроль полноты orders: `SUM(pages) = meta.total_items`.

## Бизнес-ключи и дедупликация

- **Строка заказа:** `channel_code + order_id + line_id` → upsert, keep max(`updated_at`).
- **Платёж:** `operation_id` → upsert; проверка бизнес-дублей (order_id + type + amount + date).
- **Нормализация:** brand/channel/sku по справочнику dictionary; reject или quarantine при несоответствии.

## Статусы и история

- API гарантирует изменения за 30 дней → SCD Type 2 или daily snapshot статусов.
- `CANCELLED`/`RETURNED` после `DELIVERED` — пересчёт признанной выручки, алерт.
- `delivered_at` nullable — контроль completeness.

## Сверка и качество

| Контроль | Правило |
|----------|---------|
| API orders ↔ internal orders | revenue ex VAT delta ≤ 0.5% по month×brand |
| API payments ↔ payments | orphan rate = 0 для linked orders |
| API ↔ 1C | bridge: manual entries + timing flagged |
| DELIVERED без SALE | alert list daily |
| Missing docs | join documents_register |

## Критерии приёмки витрины

1. 100% строк API загружены (count = meta.total_items / empty next_cursor).
2. 0 duplicate business keys после dedup.
3. Revenue month×brand: |fact − 1C| ≤ 0.5% после bridge.
4. Все DELIVERED-without-SALE в exception report.
5. Load log: period, params, pages, rows, start/end, status — хранится 90 дней.
