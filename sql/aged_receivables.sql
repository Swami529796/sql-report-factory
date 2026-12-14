-- Aged receivables at the end of the reporting month, by region.
-- An invoice is open if it was raised on or before :period_end and not paid by then.
-- Age = days past the due date. Amounts are before GST and before credit notes.
-- Parameters: :period_end, :region
WITH open_items AS (
    SELECT c.region,
           i.invoice_id,
           julianday(:period_end) - julianday(i.due_date)              AS days_overdue,
           SUM(l.quantity * l.unit_price * (1 - l.discount_pct))       AS amount
    FROM invoices i
    JOIN invoice_lines l ON l.invoice_id = i.invoice_id
    JOIN customers c     ON c.customer_id = i.customer_id
    WHERE i.invoice_date <= :period_end
      AND (i.paid_date IS NULL OR i.paid_date > :period_end)
      AND (:region = 'All' OR c.region = :region)
    GROUP BY c.region, i.invoice_id, i.due_date
)
SELECT region,
       COUNT(*)                                                                       AS open_invoices,
       ROUND(SUM(CASE WHEN days_overdue <= 0 THEN amount ELSE 0 END), 2)              AS not_due,
       ROUND(SUM(CASE WHEN days_overdue BETWEEN 1 AND 30 THEN amount ELSE 0 END), 2)  AS days_1_30,
       ROUND(SUM(CASE WHEN days_overdue BETWEEN 31 AND 60 THEN amount ELSE 0 END), 2) AS days_31_60,
       ROUND(SUM(CASE WHEN days_overdue BETWEEN 61 AND 90 THEN amount ELSE 0 END), 2) AS days_61_90,
       ROUND(SUM(CASE WHEN days_overdue > 90 THEN amount ELSE 0 END), 2)              AS over_90_days,
       ROUND(SUM(amount), 2)                                                          AS total_outstanding,
       ROUND(SUM(CASE WHEN days_overdue > 60 THEN amount ELSE 0 END) / SUM(amount), 4) AS over_60_pct
FROM open_items
GROUP BY region
ORDER BY region;
