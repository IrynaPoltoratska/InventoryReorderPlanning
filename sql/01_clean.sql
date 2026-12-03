-- Очищення даних. Дубль SKU: залишаємо перший рядок майстер-довідника.
CREATE VIEW sku AS
SELECT * FROM sku_raw WHERE rowid IN (SELECT MIN(rowid) FROM sku_raw GROUP BY sku);

-- Ящики (CS) переводимо в штуки. Повернення (від'ємна кількість) не є попитом.
CREATE VIEW demand_day AS
SELECT d.sku, d.date,
       SUM(CASE d.uom WHEN 'CS' THEN d.quantity * s.case_pack ELSE d.quantity END) AS units
FROM demand_raw d JOIN sku s ON s.sku = d.sku
WHERE d.quantity > 0
GROUP BY d.sku, d.date;
