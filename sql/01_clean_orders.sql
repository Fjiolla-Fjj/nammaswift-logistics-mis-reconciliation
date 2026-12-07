-- ============================================================================
-- NammaSwift Karnataka MIS | 01 Data quality audit and cleaning
-- Dialect: DuckDB (run with scripts/run_sql.py). Input tables are loaded by the
-- runner from data/: raw_orders (all text), finance_invoices, city_targets,
-- city_assumptions, kpi_parameters.
-- ============================================================================

-- name: dq_duplicate_rows
SELECT (SELECT COUNT(*) FROM raw_orders) - (SELECT COUNT(*) FROM (SELECT DISTINCT * FROM raw_orders)) AS duplicate_rows;

CREATE OR REPLACE TABLE orders_dedup AS
SELECT DISTINCT * FROM raw_orders;

-- One cleaned row per order id. City: trim, collapse spaces, proper case, map legacy names.
CREATE OR REPLACE TABLE clean_orders AS
WITH s AS (
    SELECT
        *,
        regexp_replace(trim(city), '\s+', ' ', 'g') AS city_trim
    FROM orders_dedup
), c AS (
    SELECT
        order_id,
        CAST(order_date AS DATE)                                   AS order_date,
        TRY_CAST(NULLIF(delivery_date, '') AS DATE)                AS delivery_date,
        city                                                       AS city_raw,
        upper(substr(city_trim, 1, 1)) || lower(substr(city_trim, 2)) AS city_proper,
        status,
        amount                                                     AS amount_raw,
        CAST(trim(replace(replace(amount, 'INR', ''), ',', '')) AS DOUBLE) AS amount_inr
    FROM s
)
SELECT
    order_id,
    order_date,
    strftime(order_date, '%Y-%m')                                  AS month,
    delivery_date,
    city_raw,
    city_proper,
    CASE city_proper
        WHEN 'Bangalore' THEN 'Bengaluru' WHEN 'Mysore' THEN 'Mysuru' WHEN 'Hubli' THEN 'Hubballi'
        WHEN 'Mangalore' THEN 'Mangaluru' WHEN 'Belgaum' THEN 'Belagavi' ELSE city_proper
    END                                                            AS city,
    status,
    amount_raw,
    amount_inr,
    CASE WHEN status = 'Delivered' AND delivery_date >= order_date
         THEN date_diff('day', order_date, delivery_date) END      AS tat_days,
    CASE WHEN status = 'Delivered' AND amount_inr > 0 THEN 1 ELSE 0 END AS revenue_flag
FROM c;

-- name: dq_issue_counts
SELECT
    COUNT(*)                                                                           AS unique_orders,
    COUNT(*) - COUNT(DISTINCT order_id)                                                AS conflicting_order_ids,
    SUM(CASE WHEN city_raw <> city_proper AND city_proper = city THEN 1 ELSE 0 END)    AS city_spacing_or_case,
    SUM(CASE WHEN city_proper <> city THEN 1 ELSE 0 END)                               AS city_legacy_name,
    SUM(CASE WHEN amount_raw LIKE '%INR%' THEN 1 ELSE 0 END)                           AS amount_with_inr_text,
    SUM(CASE WHEN status = 'Delivered' AND delivery_date IS NULL THEN 1 ELSE 0 END)    AS delivered_missing_delivery_date,
    SUM(CASE WHEN status = 'Delivered' AND delivery_date < order_date THEN 1 ELSE 0 END) AS delivery_before_order_date,
    SUM(CASE WHEN amount_inr = 0 THEN 1 ELSE 0 END)                                    AS zero_amount,
    SUM(CASE WHEN amount_inr < 0 THEN 1 ELSE 0 END)                                    AS negative_amount
FROM clean_orders;
