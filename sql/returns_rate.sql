-- Returns rate by category for the reporting month.
-- returned_value = goods that came back, valued at the price on the original invoice line.
-- It should equal the credit notes issued for them (the pack checks this).
-- Parameters: :period_start, :period_end, :region
WITH categories AS (
    SELECT DISTINCT category FROM products
),
sales AS (
    SELECT p.category,
           SUM(l.quantity * l.unit_price * (1 - l.discount_pct)) AS net_sales
    FROM invoices i
    JOIN invoice_lines l ON l.invoice_id = i.invoice_id
    JOIN products p      ON p.product_id = l.product_id
    JOIN customers c     ON c.customer_id = i.customer_id
    WHERE i.invoice_date BETWEEN :period_start AND :period_end
      AND (:region = 'All' OR c.region = :region)
    GROUP BY p.category
),
returned AS (
    SELECT p.category,
           COUNT(*)                                                AS return_count,
           SUM(r.quantity)                                         AS units_returned,
           SUM(r.quantity * l.unit_price * (1 - l.discount_pct))   AS returned_value
    FROM returns r
    JOIN invoice_lines l ON l.line_id = r.line_id
    JOIN products p      ON p.product_id = l.product_id
    JOIN invoices i      ON i.invoice_id = l.invoice_id
    JOIN customers c     ON c.customer_id = i.customer_id
    WHERE r.return_date BETWEEN :period_start AND :period_end
      AND (:region = 'All' OR c.region = :region)
    GROUP BY p.category
)
SELECT k.category,
       ROUND(COALESCE(s.net_sales, 0), 2)                          AS net_sales,
       COALESCE(r.return_count, 0)                                 AS return_count,
       COALESCE(r.units_returned, 0)                               AS units_returned,
       ROUND(COALESCE(r.returned_value, 0), 2)                     AS returned_value,
       ROUND(COALESCE(r.returned_value, 0) / s.net_sales, 4)       AS returns_rate_pct
FROM categories k
LEFT JOIN sales s    ON s.category = k.category
LEFT JOIN returned r ON r.category = k.category
ORDER BY returns_rate_pct DESC;
