-- Product mix for the reporting month: sales, cost and gross margin by category.
-- Parameters: :period_start, :period_end, :region
SELECT p.category,
       COUNT(DISTINCT p.product_id)                                               AS products_sold,
       SUM(l.quantity)                                                            AS units,
       ROUND(SUM(l.quantity * l.unit_price * (1 - l.discount_pct)), 2)            AS net_sales,
       ROUND(SUM(l.quantity * p.unit_cost), 2)                                    AS cost,
       ROUND(SUM(l.quantity * (l.unit_price * (1 - l.discount_pct) - p.unit_cost)), 2) AS gross_margin,
       ROUND(SUM(l.quantity * (l.unit_price * (1 - l.discount_pct) - p.unit_cost))
             / SUM(l.quantity * l.unit_price * (1 - l.discount_pct)), 4)          AS margin_pct,
       ROUND(SUM(l.quantity * l.unit_price * (1 - l.discount_pct))
             / SUM(SUM(l.quantity * l.unit_price * (1 - l.discount_pct))) OVER (), 4) AS share_pct
FROM invoices i
JOIN invoice_lines l ON l.invoice_id = i.invoice_id
JOIN products p      ON p.product_id = l.product_id
JOIN customers c     ON c.customer_id = i.customer_id
WHERE i.invoice_date BETWEEN :period_start AND :period_end
  AND (:region = 'All' OR c.region = :region)
GROUP BY p.category
ORDER BY net_sales DESC;
