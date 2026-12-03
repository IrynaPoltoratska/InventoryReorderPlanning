-- Статистика попиту: навчальний період (січень–вересень) і тестовий (жовтень–грудень).
WITH RECURSIVE cal(date) AS (
  SELECT '2025-01-01' UNION ALL SELECT date(date,'+1 day') FROM cal WHERE date < '2025-12-31'
), full AS (
  SELECT s.sku, c.date,
         CASE WHEN c.date < '2025-10-01' THEN 'train' ELSE 'test' END AS period,
         COALESCE(d.units, 0) AS units
  FROM sku s CROSS JOIN cal c
  LEFT JOIN demand_day d ON d.sku = s.sku AND d.date = c.date
  WHERE s.status = 'Active'
)
SELECT sku, period, COUNT(*) AS days, SUM(units) AS units, ROUND(AVG(units), 4) AS mean_daily
FROM full GROUP BY sku, period ORDER BY sku, period DESC;
