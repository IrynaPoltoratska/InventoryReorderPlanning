SELECT 'duplicate_sku_rows' AS check_name, COUNT(*) - COUNT(DISTINCT sku) AS rows FROM sku_raw
UNION ALL SELECT 'case_unit_rows', COUNT(*) FROM demand_raw WHERE uom = 'CS'
UNION ALL SELECT 'return_rows', COUNT(*) FROM demand_raw WHERE quantity < 0
UNION ALL SELECT 'sku_days_with_2_rows', COUNT(*) FROM (SELECT 1 FROM demand_raw GROUP BY sku, date HAVING COUNT(*) > 1)
UNION ALL SELECT 'discontinued_sku', COUNT(*) FROM sku_raw WHERE status <> 'Active'
UNION ALL SELECT 'open_po_for_discontinued', COUNT(*) FROM po_raw p JOIN sku s USING (sku) WHERE s.status <> 'Active'
UNION ALL SELECT 'sku_days_without_record', 365 * (SELECT COUNT(*) FROM sku) - (SELECT COUNT(*) FROM (SELECT DISTINCT sku, date FROM demand_raw));
