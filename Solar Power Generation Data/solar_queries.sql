-- Solar Plant Performance Analysis: SQL queries (SQLite)
-- Tables (loaded from your output folder by run_sql.py):
--   inverter_daily    = inverter_daily_kpis.csv   (one row per inverter per day)
--   inverter_summary  = inverter_summary.csv      (one row per inverter)
--   plant_daily       = plant_daily_kpis.csv      (one row per day)
-- Run all:   python run_sql.py        Run one:   python run_sql.py 5

-- Q1: Plant totals - how much energy, how much lost, what is it worth?
SELECT COUNT(*)                                  AS days_analysed,
       ROUND(SUM(energy_kwh), 0)                 AS total_energy_kwh,
       ROUND(SUM(loss_kwh), 0)                   AS energy_lost_kwh,
       ROUND(100.0 * SUM(loss_kwh) / SUM(energy_kwh), 2) AS loss_pct_of_energy,
       ROUND(SUM(revenue_loss_inr), 0)           AS revenue_loss_inr,
       ROUND(100 * AVG(availability), 2)         AS avg_availability_pct
FROM plant_daily;

-- Q2: Which inverters lose the most energy, and what share of the total loss is it?
-- Uses: SUM() OVER (), RANK()
SELECT RANK() OVER (ORDER BY total_loss_kwh DESC)               AS loss_rank,
       SOURCE_KEY,
       ROUND(total_loss_kwh, 0)                                  AS loss_kwh,
       ROUND(100.0 * total_loss_kwh / SUM(total_loss_kwh) OVER (), 1) AS share_of_plant_loss_pct,
       ROUND(revenue_loss_inr, 0)                                AS revenue_loss_inr
FROM inverter_summary
ORDER BY loss_rank
LIMIT 10;

-- Q3: Which inverters have a lower PR than the plant average? (gap in percentage points)
-- Uses: CTE, AVG() OVER (), CASE WHEN
WITH inv AS (
    SELECT SOURCE_KEY, AVG(performance_ratio) AS inv_pr
    FROM inverter_daily
    GROUP BY SOURCE_KEY
)
SELECT SOURCE_KEY,
       ROUND(inv_pr, 3)                                      AS avg_pr,
       ROUND(AVG(inv_pr) OVER (), 3)                         AS plant_avg_pr,
       ROUND(100 * (inv_pr - AVG(inv_pr) OVER ()), 1)        AS gap_points,
       CASE WHEN inv_pr < AVG(inv_pr) OVER () - 0.03 THEN 'Below peers'
            ELSE 'In line' END                               AS status
FROM inv
ORDER BY gap_points
LIMIT 10;

-- Q4: Outage days per inverter (a day under 90% availability counts as an outage day)
-- Uses: conditional aggregation, HAVING
SELECT SOURCE_KEY,
       SUM(CASE WHEN availability < 0.90 THEN 1 ELSE 0 END)  AS outage_days,
       ROUND(100 * MIN(availability), 1)                     AS worst_day_availability_pct,
       ROUND(100 * AVG(availability), 2)                     AS avg_availability_pct
FROM inverter_daily
GROUP BY SOURCE_KEY
HAVING outage_days > 0
ORDER BY outage_days DESC;

-- Q5: Shared-cause check - days when 2 or more inverters had an outage at the same time
-- Uses: GROUP BY date, HAVING, group_concat
SELECT date,
       COUNT(*)                                  AS inverters_with_outage,
       ROUND(100 * MIN(availability), 1)         AS worst_availability_pct,
       group_concat(SUBSTR(SOURCE_KEY, 1, 6), ', ') AS inverters
FROM inverter_daily
WHERE availability < 0.90
GROUP BY date
HAVING COUNT(*) >= 2
ORDER BY inverters_with_outage DESC, date;

-- Q6: Do outages cluster on certain weekdays? (0 = Sunday ... 6 = Saturday)
-- Uses: strftime, GROUP BY
SELECT strftime('%w', date)                      AS weekday_no,
       CASE strftime('%w', date)
            WHEN '0' THEN 'Sunday'    WHEN '1' THEN 'Monday'   WHEN '2' THEN 'Tuesday'
            WHEN '3' THEN 'Wednesday' WHEN '4' THEN 'Thursday' WHEN '5' THEN 'Friday'
            ELSE 'Saturday' END                  AS weekday,
       COUNT(*)                                  AS outage_inverter_days
FROM inverter_daily
WHERE availability < 0.90
GROUP BY weekday_no
ORDER BY outage_inverter_days DESC;

-- Q7: Plant PR day by day, with the change from the previous day
-- Uses: LAG()
SELECT date,
       ROUND(performance_ratio, 3)                                  AS plant_pr,
       ROUND(performance_ratio - LAG(performance_ratio) OVER (ORDER BY date), 3) AS change_vs_prev_day
FROM plant_daily
ORDER BY date;

-- Q8: Weekly PR of the two worst inverters vs all other inverters
-- Uses: CTE (flagged list), strftime week, conditional AVG
WITH flagged AS (
    SELECT SOURCE_KEY FROM inverter_summary ORDER BY total_loss_kwh DESC LIMIT 2
)
SELECT strftime('%W', d.date)                                         AS week_no,
       MIN(d.date)                                                    AS week_start,
       ROUND(AVG(CASE WHEN f.SOURCE_KEY IS NOT NULL THEN d.performance_ratio END), 3) AS flagged_avg_pr,
       ROUND(AVG(CASE WHEN f.SOURCE_KEY IS NULL     THEN d.performance_ratio END), 3) AS other_avg_pr,
       ROUND(AVG(CASE WHEN f.SOURCE_KEY IS NOT NULL THEN d.performance_ratio END)
           - AVG(CASE WHEN f.SOURCE_KEY IS NULL     THEN d.performance_ratio END), 3) AS gap
FROM inverter_daily d
LEFT JOIN flagged f ON f.SOURCE_KEY = d.SOURCE_KEY
GROUP BY week_no
ORDER BY week_no;

-- Q9: Running total of revenue lost over the period
-- Uses: SUM() OVER (ORDER BY ...)
SELECT date,
       ROUND(revenue_loss_inr, 0)                                   AS revenue_loss_that_day,
       ROUND(SUM(revenue_loss_inr) OVER (ORDER BY date), 0)         AS cumulative_revenue_loss_inr
FROM plant_daily
ORDER BY date;
