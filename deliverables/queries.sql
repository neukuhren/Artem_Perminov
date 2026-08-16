-- =============================================================================
-- PostgreSQL queries for management reporting test task
-- Schema: /agent/data/schema.sql
-- =============================================================================
-- Допущения:
-- 1. Выручка и KPI считаются по sales_1c.revenue_ex_vat (без НДС).
-- 2. Период = DATE_TRUNC('month', realization_date).
-- 3. «Признанные заказы» — DISTINCT order_id из sales_1c, связанные с orders
--    WHERE order_status = 'DELIVERED' (или строка есть в sales_1c).
-- 4. План агрегируется до month × brand (сумма по channel_code).
-- 5. VAT = 20%; payments.amount — с НДС (для query 2 не используется).
-- =============================================================================

-- Query 1: Выручка, уникальные заказы, единицы и средний чек
--           по месяцам и брендам
-- ---------------------------------------------------------------------------
WITH recognized AS (
    SELECT
        s.realization_date,
        s.brand_code,
        s.order_id,
        s.quantity,
        s.revenue_ex_vat,
        o.order_status
    FROM sales_1c s
    LEFT JOIN orders o ON o.order_line_id = s.order_line_id
    WHERE o.order_status = 'DELIVERED'
       OR o.order_line_id IS NULL  -- manual 1C rows without orders
)
SELECT
    DATE_TRUNC('month', realization_date)::DATE AS month,
    brand_code,
    ROUND(SUM(revenue_ex_vat)::NUMERIC, 2)      AS revenue_ex_vat,
    COUNT(DISTINCT order_id)                    AS unique_orders,
    SUM(quantity)                               AS units,
    ROUND(
        SUM(revenue_ex_vat) / NULLIF(COUNT(DISTINCT order_id), 0),
        2
    )                                           AS avg_check
FROM recognized
GROUP BY 1, 2
ORDER BY 1, 2;


-- Query 2: Валидные доставленные заказы без операции SALE в payments
-- ---------------------------------------------------------------------------
SELECT DISTINCT
    o.order_id,
    o.order_line_id,
    o.order_date,
    o.brand_code,
    o.channel_code,
    o.order_status,
    o.quantity,
    o.list_price
FROM orders o
LEFT JOIN payments p
    ON p.order_id = o.order_id
   AND p.operation_type = 'SALE'
WHERE o.order_status = 'DELIVERED'
  AND p.operation_id IS NULL
ORDER BY o.order_id, o.order_line_id;


-- Query 3: План/факт по месяцам и брендам
-- ---------------------------------------------------------------------------
WITH plan_agg AS (
    SELECT
        DATE_TRUNC('month', month)::DATE AS month,
        brand_code,
        SUM(revenue_plan_ex_vat) AS plan_revenue_ex_vat,
        SUM(orders_plan)         AS plan_orders
    FROM plan
    GROUP BY 1, 2
),
fact_agg AS (
    SELECT
        DATE_TRUNC('month', realization_date)::DATE AS month,
        brand_code,
        ROUND(SUM(revenue_ex_vat)::NUMERIC, 2) AS fact_revenue_ex_vat,
        COUNT(DISTINCT order_id)               AS fact_orders
    FROM sales_1c
    GROUP BY 1, 2
)
SELECT
    COALESCE(p.month, f.month)                          AS month,
    COALESCE(p.brand_code, f.brand_code)                AS brand_code,
    COALESCE(p.plan_revenue_ex_vat, 0)                  AS plan_revenue_ex_vat,
    COALESCE(f.fact_revenue_ex_vat, 0)                  AS fact_revenue_ex_vat,
    COALESCE(f.fact_revenue_ex_vat, 0)
        - COALESCE(p.plan_revenue_ex_vat, 0)            AS revenue_delta,
    ROUND(
        COALESCE(f.fact_revenue_ex_vat, 0)
        / NULLIF(p.plan_revenue_ex_vat, 0) * 100,
        2
    )                                                   AS plan_completion_pct,
    COALESCE(p.plan_orders, 0)                          AS plan_orders,
    COALESCE(f.fact_orders, 0)                          AS fact_orders
FROM plan_agg p
FULL OUTER JOIN fact_agg f
    ON p.month = f.month
   AND p.brand_code = f.brand_code
ORDER BY 1, 2;
