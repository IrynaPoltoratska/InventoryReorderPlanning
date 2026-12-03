-- ABC-класифікація за річною вартістю споживання.
WITH v AS (
  SELECT s.sku, SUM(d.units) * s.unit_cost_usd AS annual_value
  FROM sku s JOIN demand_day d ON d.sku = s.sku
  WHERE s.status = 'Active' GROUP BY s.sku
), c AS (
  SELECT sku, annual_value,
         SUM(annual_value) OVER (ORDER BY annual_value DESC) / SUM(annual_value) OVER () AS cum_share
  FROM v
)
SELECT sku, annual_value, cum_share,
       CASE WHEN cum_share <= 0.80 THEN 'A' WHEN cum_share <= 0.95 THEN 'B' ELSE 'C' END AS abc
FROM c ORDER BY annual_value DESC;
