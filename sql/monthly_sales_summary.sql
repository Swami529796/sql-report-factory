-- Monthly sales summary: the twelve months up to the end of the reporting month.
-- Parameters: :trend_start, :trend_end, :region ('All' for every region)
SELECT
    substr(i.invoice_date, 1, 7)                                        AS month,
    COUNT(DISTINCT i.invoice_id)                                        AS invoices,
    COUNT(DISTINCT i.customer_id)                                       AS active_customers,
    ROUND(SUM(l.quantity * l.unit_price), 2)                            AS gross_sales,
    ROUND(SUM(l.quantity * l.unit_price * l.discount_pct), 2)           AS discounts,
    ROUND(SUM(l.quantity * l.unit_price * (1 - l.discount_pct)), 2)     AS net_sales,
    ROUND(SUM(l.quantity * l.unit_price * (1 - l.discount_pct))
          / COUNT(DISTINCT i.invoice_id), 2)                            AS avg_invoice_value
FROM invoices i
JOIN invoice_lines l ON l.invoice_id = i.invoice_id
JOIN customers c     ON c.customer_id = i.customer_id
WHERE i.invoice_date BETWEEN :trend_start AND :trend_end
  AND (:region = 'All' OR c.region = :region)
GROUP BY substr(i.invoice_date, 1, 7)
ORDER BY month;
