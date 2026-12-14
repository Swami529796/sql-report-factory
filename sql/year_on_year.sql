-- Year on year by region: the reporting month against the same month last year,
-- and financial year to date (April onwards) against the same span last year.
-- Parameters: :period_start, :period_end, :last_year_start, :last_year_end,
--             :fytd_start, :fytd_end, :last_fytd_start, :last_fytd_end, :region
WITH lines AS (
    SELECT c.region,
           i.invoice_date,
           l.quantity * l.unit_price * (1 - l.discount_pct) AS net
    FROM invoices i
    JOIN invoice_lines l ON l.invoice_id = i.invoice_id
    JOIN customers c     ON c.customer_id = i.customer_id
    WHERE i.invoice_date BETWEEN :last_fytd_start AND :fytd_end
      AND (:region = 'All' OR c.region = :region)
),
totals AS (
    SELECT region,
           SUM(CASE WHEN invoice_date BETWEEN :period_start AND :period_end THEN net ELSE 0 END)       AS month_this_year,
           SUM(CASE WHEN invoice_date BETWEEN :last_year_start AND :last_year_end THEN net ELSE 0 END) AS month_last_year,
           SUM(CASE WHEN invoice_date BETWEEN :fytd_start AND :fytd_end THEN net ELSE 0 END)           AS fytd_this_year,
           SUM(CASE WHEN invoice_date BETWEEN :last_fytd_start AND :last_fytd_end THEN net ELSE 0 END) AS fytd_last_year
    FROM lines
    GROUP BY region
)
SELECT region,
       ROUND(month_this_year, 2)                                    AS month_this_year,
       ROUND(month_last_year, 2)                                    AS month_last_year,
       ROUND(month_this_year / NULLIF(month_last_year, 0) - 1, 4)   AS month_change_pct,
       ROUND(fytd_this_year, 2)                                     AS fytd_this_year,
       ROUND(fytd_last_year, 2)                                     AS fytd_last_year,
       ROUND(fytd_this_year / NULLIF(fytd_last_year, 0) - 1, 4)     AS fytd_change_pct
FROM totals
ORDER BY region;
