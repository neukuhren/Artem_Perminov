# План выполнения тестового задания

**Источник данных:** [Google Sheets — candidate_data](https://docs.google.com/spreadsheets/d/1Z6HogyXKwc2GHGnVa5BYEsLbkXn5fycWPkT5HfQzK1Y/edit?usp=drivesdk)  
**Локальная копия:** `/agent/data/candidate_data.xlsx`  
**Отчётный период:** июнь–июль 2026 | **Срез:** 10.08.2026 | **Закрытие:** июль 2026

---

## 1. Обзор данных

| Лист | Строк | Ключевые поля | НДС |
|------|------:|---------------|-----|
| `orders` | 325 | order_line_id, order_id, brand, sku, qty, list_price, discount_pct, status | с НДС (расчёт) |
| `sales_1c` | 174 | realization_date, order_line_id, revenue_ex_vat, cogs | без НДС |
| `payments` | 150 | operation_id, order_id, type, amount, commission | с НДС |
| `plan` | 40 | month, brand, channel, revenue_plan, orders_plan | без НДС |
| `expenses` | 70 | month, brand, expense_type, amount | без НДС |
| `documents_register` | 24 | period, legal_entity, doc_type, expected/received | — |
| `dictionary` | 22 | справочники BR/LE/CH/SKU | — |

**Гранулярность:** 5 брендов (BR-01…BR-05), 3 юрлица, 4 канала.  
**Намеренные ошибки** встроены в данные (дубли, некорректные коды, расхождения между системами).

---

## 2. Предварительные находки (аудит)

### 2.1 Реестр проблем качества данных

| # | Источник | Тип | Строк | Влияние | Действие |
|---|----------|-----|------:|---------|----------|
| 1 | orders | Дубли `order_line_id` | 5 пар (10 строк) | Завышение выручки orders на **4 117,50** при join | Дедупликация: keep first; исключить из расчётов |
| 2 | orders | Некорректные `brand_code` | 6 | Строки не попадают в разрез по бренду | Нормализация: BR01→BR-01, br-02→BR-02 и т.д. |
| 3 | orders | Пропуски `sku_code` | 4 | Невозможна детализация SKU | Flag + запрос к источнику |
| 4 | orders | qty ≤ 0 | 2 | Искажение сумм | Исключить / исправить |
| 5 | sales_1c | 3 строки без orders (`MANUAL-L1…L3`) | 3 | +**4 050,00** в 1С, нет в orders | Показать в мосте корректировок |
| 6 | sales_1c | realization_date до 02.08.2026 | ~часть июльских | Граница периода | Включать по `realization_date`, не по payment_date |
| 7 | payments | 14 операций без связи с sales | 14 | −30 873 gross; refunds без реализации | Проблема качества; не включать в P&L без привязки |
| 8 | payments | Дубль SALE ORD-00028 (PAY-00012 + PAY-00137) | 2 | Завышение payments | Дедуп по operation_id (уже уникален) — проверить бизнес-дубль |
| 9 | orders | 9 DELIVERED без SALE в payments | 9 заказов | Неполная оплата | Список для SQL-запроса №2 |
| 10 | payments | 11 оплат: реализация июль, дата оплаты август | 11 | Timing diff **32 482,92** ex VAT | Отделить в мосте, не смешивать с ошибками |

### 2.2 Отсутствующие документы (3)

| Период | Юрлицо | Тип документа |
|--------|--------|---------------|
| 2026-06 | LE-02 | ACTS |
| 2026-07 | LE-01 | INVOICE_REGISTER |
| 2026-07 | LE-03 | MARKETPLACE_REPORT |

**Блокирующие для июля:** INVOICE_REGISTER (LE-01), MARKETPLACE_REPORT (LE-03).

---

## 3. Сверка и закрытие июля 2026

### 3.1 Правила признания

```mermaid
flowchart TD
  subgraph sources [Источники]
    O[orders: line calc ex VAT]
    S[sales_1c: revenue_ex_vat]
    P[payments: amount/1.2 по типу]
  end
  subgraph rules [Правила]
    R1[Период = realization_date]
    R2[Исключить CANCELLED/RETURNED из orders]
    R3[REFUND со знаком минус]
    R4[Августовские платежи — только timing]
  end
  O --> R1
  S --> R1
  P --> R1
  R1 --> compare[Сверка по брендам]
```

| Показатель | Июль 2026 (ex VAT) |
|------------|-------------------:|
| **sales_1c (факт)** | **218 964,62** |
| orders (delivered, deduped, matched to sales) | ~214 914 |
| payments (by realization month, linked) | ~228 133 |
| Δ orders vs 1C | ~−4 050 (−1,8%) — в основном MANUAL-строки |
| Δ payments vs 1C | ~+5 050 (+2,3%) — timing + orphan SALE |

### 3.2 Мост корректировок к 1С (лист Excel)

```
Orders revenue (adjusted, deduped)          XXX
+ Manual 1C entries (MANUAL-L1…L3)         +4 050
+/- Прочие расхождения по строкам            XXX
= sales_1c fact                           218 964,62
```

### 3.3 Итог закрытия (предварительный)

**Статус:** закрыт с оговорками.

**Блокирующие:**
- 2 отсутствующих документа за июль (LE-01, LE-03)
- 9 delivered-заказов без SALE
- 14 orphan payments (в т.ч. refunds без привязки к реализации)

**Неблокирующие (timing):**
- 11 платежей июльской реализации с датой оплаты в августе (до 07.08 — в срезе)

---

## 4. Управленческий отчёт (Excel)

### 4.1 Структура файла `management_report.xlsx`

| Лист | Назначение |
|------|------------|
| **Dashboard** | Сводка + фильтры (месяц, бренд) |
| **P&L** | Полный P&L по месяц × бренд |
| **Reconciliation** | Сверка 3 источников |
| **Bridge_1C** | Мост корректировок |
| **Data_Quality** | Реестр проблем |
| **Missing_Docs** | Контроль документов |
| **Aux_Channel** | Разрез по каналам |
| **Aux_SKU** | Разрез по SKU |
| **Staging_*** | Очищенные копии (исходники не трогаем) |
| **Raw_*** | Read-only копии исходных листов |

### 4.2 P&L — июль 2026 (ориентир)

| Статья | Сумма |
|--------|------:|
| Выручка без НДС | 218 964,62 |
| Себестоимость | 115 502,06 |
| Валовая прибыль | 103 462,56 (47,3%) |
| Комиссия (без НДС, по месяцу реализации) | 30 241,33 |
| OpEx | 180 300,00 |
| **Op profit до налога** | **−107 078,77** |

OpEx: LOGISTICS 81 300 | MARKETING 52 500 | PAYROLL 34 400 | OTHER 12 100

### 4.3 План/факт июль по брендам

| Бренд | План | Факт | Δ | % |
|-------|-----:|-----:|--:|--:|
| BR-01 | 59 900 | ~26 468 | −33 432 | 44% |
| BR-02 | 58 800 | ~57 942 | −858 | 99% |
| BR-03 | 62 200 | ~38 649 | −23 551 | 62% |
| BR-04 | 50 600 | ~44 256 | −6 344 | 87% |
| BR-05 | 62 800 | ~55 768 | −7 032 | 89% |

*Точные цифры — после очистки в финальном Excel.*

### 4.4 Технология

Python (`openpyxl` + `pandas`) для генерации staging-данных и формул; сводные таблицы / формулы SUMIFS для воспроизводимости.

---

## 5. SQL (PostgreSQL)

Файл: `queries.sql`. Схема — `/agent/data/schema.sql` (создать по структуре листов).

### Query 1 — KPI по месяцам и брендам
Выручка, unique orders, units, avg check из `sales_1c` JOIN `orders` (status = DELIVERED), GROUP BY month, brand.

### Query 2 — Delivered без SALE
```sql
SELECT o.order_id, o.order_line_id, ...
FROM orders o
LEFT JOIN payments p ON p.order_id = o.order_id AND p.operation_type = 'SALE'
WHERE o.order_status = 'DELIVERED' AND p.operation_id IS NULL;
```

### Query 3 — План/факт
FULL OUTER JOIN `plan` (aggregated to month×brand) с fact из `sales_1c`.

**Допущения:** VAT=20%; период = `realization_date`; plan агрегируется по brand (channel rollup).

---

## 6. Автоматизация API

Файл: `automation_requirements.md` (≤1 стр.) на базе `mock_api_spec.md`.

Ключевые пункты:
- **Эндпоинты:** GET /v1/orders, GET /v1/payments
- **Initial load:** полная история; **daily:** rolling 30-day window (`updated_from`)
- **Ключи:** `channel_code + order_id + line_id` (строки); `operation_id` (платежи)
- **Retry:** 401→refresh; 429→Retry-After; 500–504→3 retries
- **Reconciliation:** API ↔ orders ↔ 1C ↔ payments; tolerance ±0.5%
- **Acceptance:** row count = meta.total_items; 0 orphan payments; revenue delta documented

---

## 7. Резюме (executive_summary.md)

Содержание (≤1 стр.):
1. Июль закрыт с оговорками (2 missing docs, 9 unpaid delivered)
2. Факт выручки 218 965 vs план 293 300 (−25%)
3. BR-01 сильно недовыполнил план (44%); BR-02 — почти в плане
4. Op profit отрицательный из-за высоких LOGISTICS + MARKETING
5. Рекомендации: нормализация brand_code, дедуп, SLA на документы, автосверка

---

## 8. Порядок реализации

```mermaid
flowchart TD
  A[Скачать данные ✓] --> B[schema.sql + staging]
  B --> C[Аудит → Data_Quality]
  C --> D[Сверка → Reconciliation + Bridge]
  D --> E[P&L Excel + Dashboard]
  E --> F[SQL queries]
  F --> G[Automation doc + Summary]
  G --> H[Commit + push]
```

### Deliverables

```
/agent/deliverables/
├── management_report.xlsx
├── queries.sql
├── automation_requirements.md
├── executive_summary.md
└── data_quality_registry.md
```

### Git

- Ветка: `cursor/management-reporting-2cd9`
- Коммиты по этапам

---

## 9. Бонус (опционально)

- Python `scripts/reconcile.py` — автоматизация очистки и сверки
- Top-10 SKU per brand (window function)
- Поиск дублей платежей (ORD-00028: 2 одинаковых SALE)

---

## 10. Риски и допущения

1. **sales_1c — master** для выручки и P&L (по ТЗ: realization_date)
2. **Дубли orders** — критично не join'ить sales без dedup
3. **MANUAL-строки** — корректировки 1С, не ошибка orders
4. **Августовские realization_date** (до 02.08) — включать в июль по правилам ТЗ
5. **schema.sql** отсутствует в исходниках — создаём по фактической структуре листов
