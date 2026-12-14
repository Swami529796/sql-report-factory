-- Top customers by net sales in the reporting month, with their share and running share.
-- Parameters: :period_start, :period_end, :region, :top_n
WITH by_customer AS (
    SELECT c.customer_name,
           c.city,
           c.region,
           COUNT(DISTINCT i.invoice_id)                              AS invoices,
           SUM(l.quantity * l.unit_price * (1 - l.discount_pct))     AS net_sales
    FROM invoices i
    JOIN invoice_lines l ON l.invoice_id = i.invoice_id
    JOIN customers c     ON c.customer_id = i.customer_id
    WHERE i.invoice_date BETWEEN :period_start AND :period_end
      AND (:region = 'All' OR c.region = :region)
    GROUP BY c.customer_id, c.customer_name, c.city, c.region
)
SELECT RANK() OVER (ORDER BY net_sales DESC)                         AS position,
       customer_name,
       city,
       region,
       invoices,
       ROUND(net_sales, 2)                                           AS net_sales,
       ROUND(net_sales / SUM(net_sales) OVER (), 4)                  AS share_pct,
       ROUND(SUM(net_sales) OVER (ORDER BY net_sales DESC
             ROWS UNBOUNDED PRECEDING) / SUM(net_sales) OVER (), 4)  AS running_share_pct
FROM by_customer
ORDER BY net_sales DESC
LIMIT :top_n;
