-- ============================================================================
-- NammaSwift Karnataka MIS | 03 KPI scorecard and business questions
-- Dialect: DuckDB. Needs clean_orders from 01_clean_orders.sql.
-- ============================================================================

CREATE OR REPLACE TABLE city_month AS
WITH p AS (
    SELECT MAX(CASE WHEN parameter = 'sla_days' THEN value END) AS sla_days FROM kpi_parameters
), a AS (
    SELECT o.city, o.month,
           SUM(o.amount_inr)                                         AS actual_inr,
           COUNT(*)                                                  AS delivered,
           SUM(CASE WHEN o.tat_days <= p.sla_days THEN 1 ELSE 0 END) AS on_time
    FROM clean_orders o CROSS JOIN p
    WHERE o.revenue_flag = 1
    GROUP BY o.city, o.month
)
SELECT t.city, t.month, t.target_rev AS target_inr,
       a.actual_inr, a.delivered, a.on_time,
       a.actual_inr * c.cogs_pct                                  AS cogs_inr,
       c.fixed_opex_per_month                                     AS fixed_opex_inr,
       a.actual_inr * (1 - c.cogs_pct) - c.fixed_opex_per_month   AS operating_profit_inr
FROM city_targets t
JOIN a ON a.city = t.city AND a.month = t.month
JOIN city_assumptions c ON c.city = t.city;

-- name: city_scorecard
-- Sep to Nov by city, ranked by revenue.
SELECT city,
       SUM(target_inr)                                        AS target_inr,
       SUM(actual_inr)                                        AS actual_inr,
       ROUND(100.0 * SUM(actual_inr) / SUM(target_inr), 1)    AS attainment_pct,
       SUM(delivered)                                         AS delivered,
       ROUND(100.0 * SUM(on_time) / SUM(delivered), 1)        AS sla_pct,
       ROUND(SUM(operating_profit_inr), 1)                    AS operating_profit_inr,
       ROUND(100.0 * SUM(operating_profit_inr) / SUM(actual_inr), 1) AS op_margin_pct,
       DENSE_RANK() OVER (ORDER BY SUM(actual_inr) DESC)      AS revenue_rank
FROM city_month
GROUP BY city
ORDER BY revenue_rank;

-- name: monthly_trend
-- Karnataka total by month, with month-on-month revenue change.
SELECT month,
       SUM(target_inr)                                        AS target_inr,
       SUM(actual_inr)                                        AS actual_inr,
       ROUND(100.0 * SUM(actual_inr) / SUM(target_inr), 1)    AS attainment_pct,
       ROUND(100.0 * SUM(on_time) / SUM(delivered), 1)        AS sla_pct,
       SUM(actual_inr) - LAG(SUM(actual_inr)) OVER (ORDER BY month) AS mom_change_inr
FROM city_month
GROUP BY month
ORDER BY month;

-- name: worst_sla_city_month
-- City-months below the SLA target, worst first.
SELECT m.city, m.month, m.delivered, m.on_time,
       ROUND(100.0 * m.on_time / m.delivered, 1) AS sla_pct
FROM city_month m
WHERE 1.0 * m.on_time / m.delivered < (SELECT value FROM kpi_parameters WHERE parameter = 'sla_target')
ORDER BY sla_pct, m.city;
