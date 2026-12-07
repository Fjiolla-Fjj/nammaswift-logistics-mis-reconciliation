-- ============================================================================
-- NammaSwift Karnataka Monthly MIS (November 2026)
-- PostgreSQL Data Audit, Two-Way Reconciliation & KPI Scorecard
-- ============================================================================

-- 1. Audit Duplicates in Raw Operations Orders
SELECT
    order_id,
    COUNT(*) AS row_cnt
FROM raw_orders
GROUP BY order_id
HAVING COUNT(*) > 1;

-- 2. Two-Way Reconciliation: Ops Delivered vs. Finance Invoices
-- Surfaces exact INR 9,000 variance (ORD-109 unbilled + ORD-105 mismatch)
WITH ops_clean AS (
    SELECT DISTINCT ON (order_id)
        order_id,
        INITCAP(TRIM(city)) AS city,
        status,
        CAST(REPLACE(amount, 'INR ', '') AS NUMERIC) AS ops_amt
    FROM raw_orders
    ORDER BY order_id
),
ops_delivered AS (
    SELECT order_id, city, ops_amt
    FROM ops_clean
    WHERE status = 'Delivered'
)
SELECT
    COALESCE(o.order_id, f.order_id) AS order_id,
    COALESCE(o.ops_amt, 0) AS ops_amt,
    COALESCE(f.invoice_amount, 0) AS fin_amt,
    COALESCE(o.ops_amt, 0) - COALESCE(f.invoice_amount, 0) AS variance,
    CASE
        WHEN f.order_id IS NULL THEN 'Unbilled in Finance'
        WHEN o.order_id IS NULL THEN 'Missing in Ops'
        WHEN o.ops_amt <> f.invoice_amount THEN 'Amount Mismatch'
        ELSE 'Matched'
    END AS recon_status
FROM ops_delivered o
FULL OUTER JOIN finance_invoices f
    ON o.order_id = f.order_id
WHERE f.order_id IS NULL
   OR o.order_id IS NULL
   OR o.ops_amt <> f.invoice_amount;

-- 3. City Performance Scorecard with Delivery SLA % & Revenue Dense Rank
WITH dedup_orders AS (
    SELECT
        order_id,
        INITCAP(TRIM(city)) AS city,
        order_date::DATE AS order_date,
        delivery_date::DATE AS delivery_date,
        status,
        CAST(REPLACE(amount, 'INR ', '') AS NUMERIC) AS amt,
        ROW_NUMBER() OVER (PARTITION BY order_id ORDER BY order_date) AS rn
    FROM raw_orders
)
SELECT
    d.city,
    COUNT(*) AS delivered_orders,
    SUM(d.amt) AS actual_rev,
    t.target_rev,
    SUM(d.amt) - t.target_rev AS rev_variance,
    ROUND(100.0 * COUNT(CASE WHEN (d.delivery_date - d.order_date) <= 2 THEN 1 END) / COUNT(*), 1) AS sla_pct,
    DENSE_RANK() OVER (ORDER BY SUM(d.amt) DESC) AS rev_rank
FROM dedup_orders d
LEFT JOIN city_targets t
    ON d.city = t.city
WHERE d.rn = 1
  AND d.status = 'Delivered'
GROUP BY d.city, t.target_rev
ORDER BY rev_rank;
