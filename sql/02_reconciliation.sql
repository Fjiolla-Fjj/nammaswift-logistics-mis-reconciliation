-- ============================================================================
-- NammaSwift Karnataka MIS | 02 Operations vs Finance reconciliation
-- Dialect: DuckDB. Needs clean_orders from 01_clean_orders.sql.
-- ============================================================================

CREATE OR REPLACE TABLE recon AS
WITH ops AS (
    SELECT order_id, city, month, amount_inr AS ops_inr
    FROM clean_orders
    WHERE revenue_flag = 1
), fin AS (
    SELECT order_id,
           SUM(invoice_amount)                      AS fin_inr,
           COUNT(*)                                 AS invoice_count,
           strftime(MIN(invoice_date), '%Y-%m')     AS inv_month
    FROM finance_invoices
    GROUP BY order_id
)
SELECT
    COALESCE(o.order_id, f.order_id)               AS order_id,
    COALESCE(o.city, 'Not in Ops')                 AS city,
    COALESCE(o.month, f.inv_month)                 AS month,
    COALESCE(o.ops_inr, 0)                         AS ops_inr,
    COALESCE(f.fin_inr, 0)                         AS fin_inr,
    COALESCE(f.invoice_count, 0)                   AS invoice_count,
    COALESCE(o.ops_inr, 0) - COALESCE(f.fin_inr, 0) AS variance_inr,
    CASE
        WHEN f.order_id IS NULL      THEN 'Unbilled in Finance'
        WHEN o.order_id IS NULL      THEN 'Invoice not in Ops'
        WHEN f.invoice_count > 1     THEN 'Duplicate invoice'
        WHEN o.ops_inr <> f.fin_inr  THEN 'Amount mismatch'
        ELSE 'Matched'
    END                                            AS status
FROM ops o
FULL OUTER JOIN fin f ON o.order_id = f.order_id;

-- name: control_total
-- 3-number control total: ops, finance, unexplained (must be 0).
WITH t AS (
    SELECT
        (SELECT SUM(ops_inr) FROM recon)                          AS ops_delivered_inr,
        (SELECT SUM(invoice_amount) FROM finance_invoices)        AS finance_invoiced_inr,
        (SELECT SUM(variance_inr) FROM recon WHERE status <> 'Matched') AS explained_inr
)
SELECT ops_delivered_inr,
       finance_invoiced_inr,
       ops_delivered_inr - finance_invoiced_inr                    AS gross_variance_inr,
       explained_inr,
       ops_delivered_inr - finance_invoiced_inr - explained_inr    AS unexplained_inr
FROM t;

-- name: recon_bridge
SELECT status, COUNT(*) AS orders, SUM(variance_inr) AS variance_inr
FROM recon
GROUP BY status
ORDER BY CASE status WHEN 'Unbilled in Finance' THEN 1 WHEN 'Amount mismatch' THEN 2
                     WHEN 'Invoice not in Ops' THEN 3 WHEN 'Duplicate invoice' THEN 4 ELSE 5 END;

-- name: top_exceptions
-- Ten largest exceptions by absolute value: the list Finance should clear first.
SELECT order_id, city, month, status, ops_inr, fin_inr, invoice_count, variance_inr
FROM recon
WHERE status <> 'Matched'
ORDER BY ABS(variance_inr) DESC, order_id
LIMIT 10;
