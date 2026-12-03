-- Повний календар 2025: день без запису = нульовий попит.
WITH RECURSIVE cal(date) AS (
  SELECT '2025-01-01' UNION ALL SELECT date(date,'+1 day') FROM cal WHERE date < '2025-12-31'
)
SELECT s.sku, cal.date, COALESCE(d.units, 0) AS units
FROM sku s CROSS JOIN cal
LEFT JOIN demand_day d ON d.sku = s.sku AND d.date = cal.date
WHERE s.status = 'Active'
ORDER BY s.sku, cal.date;
