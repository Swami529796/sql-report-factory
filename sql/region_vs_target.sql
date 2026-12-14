-- Region vs target for the reporting month.
-- Net sales less credit notes issued in the month, compared with the region's target.
-- Parameters: :period_start, :period_end, :region
WITH regions AS (
    SELECT DISTINCT region
    FROM customers
    WHERE (:region = 'All' OR region = :region)
),
sales AS (
    SELECT c.region,
           SUM(l.quantity * l.unit_price * (1 - l.discount_pct)) AS net_sales
    FROM invoices i
    JOIN invoice_lines l ON l.invoice_id = i.invoice_id
    JOIN customers c     ON c.customer_id = i.customer_id
    WHERE i.invoice_date BETWEEN :period_start AND :period_end
    GROUP BY c.region
),
credits AS (
    SELECT c.region,
           SUM(r.credit_value) AS credit_notes
    FROM returns r
    JOIN invoice_lines l ON l.line_id = r.line_id
    JOIN invoices i      ON i.invoice_id = l.invoice_id
    JOIN customers c     ON c.customer_id = i.customer_id
    WHERE r.return_date BETWEEN :period_start AND :period_end
    GROUP BY c.region
),
goals AS (
    SELECT region, SUM(target_value) AS target
    FROM targets
    WHERE month_start BETWEEN :period_start AND :period_end
    GROUP BY region
),
joined AS (
    SELECT g.region,
           t.target,
           COALESCE(s.net_sales, 0)     AS net_sales,
           COALESCE(cr.credit_notes, 0) AS credit_notes
    FROM regions g
    LEFT JOIN goals t    ON t.region = g.region
    LEFT JOIN sales s    ON s.region = g.region
    LEFT JOIN credits cr ON cr.region = g.region
)
SELECT region,
       ROUND(target, 2)                                AS target,
       ROUND(net_sales, 2)                             AS net_sales,
       ROUND(credit_notes, 2)                          AS credit_notes,
       ROUND(net_sales - credit_notes, 2)              AS net_after_returns,
       ROUND(net_sales - credit_notes - target, 2)     AS variance,
       ROUND((net_sales - credit_notes) / target, 4)   AS achievement_pct
FROM joined
ORDER BY region;
