# Artem_Perminov — управленческая отчётность (тестовое задание)

> Репозиторий: [github.com/neukuhren/Artem_Perminov](https://github.com/neukuhren/Artem_Perminov)

Синтетический набор данных, мини-закрытие **июля 2026**, сверка выручки, P&L и требования на автоматизацию API.

## Deliverables

| Файл | Описание |
|------|----------|
| [deliverables/management_report.xlsx](deliverables/management_report.xlsx) | Excel-отчёт (Dashboard, P&L, сверка, мост к 1С) |
| [deliverables/queries.sql](deliverables/queries.sql) | 3 SQL-запроса (PostgreSQL) |
| [deliverables/automation_requirements.md](deliverables/automation_requirements.md) | Требования на автоматизацию API |
| [deliverables/executive_summary.md](deliverables/executive_summary.md) | Резюме закрытия |
| [deliverables/data_quality_registry.md](deliverables/data_quality_registry.md) | Реестр проблем качества данных |

## Данные

Исходные данные: [Google Sheets](https://docs.google.com/spreadsheets/d/1Z6HogyXKwc2GHGnVa5BYEsLbkXn5fycWPkT5HfQzK1Y)  
Локальная копия: [data/candidate_data.xlsx](data/candidate_data.xlsx)  
Схема БД: [data/schema.sql](data/schema.sql)

## Пересборка отчёта

```bash
pip install -r requirements.txt
python3 deliverables/scripts/reconcile.py
```

## Итог закрытия июля 2026

- **Статус:** закрыт с оговорками
- **Выручка ex VAT:** 218 965 ₽ (план 294 300 ₽, 74%)
- **Op profit:** −107 079 ₽
