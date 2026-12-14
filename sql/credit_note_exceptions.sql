-- Credit note exceptions: credit notes in the reporting month whose value differs from
-- the goods returned (quantity x price on the original invoice line) by more than Rs 1.
-- An empty result is the healthy outcome.
-- Parameters: :period_start, :period_end, :region
SELECT r.credit_note_no,
       r.return_date,
       c.customer_name,
       c.region,
       pr.product_name,
       r.quantity                                                          AS units_returned,
       ROUND(r.quantity * l.unit_price * (1 - l.discount_pct), 2)          AS goods_value,
       r.credit_value,
       ROUND(r.credit_value - r.quantity * l.unit_price * (1 - l.discount_pct), 2) AS difference
FROM returns r
JOIN invoice_lines l ON l.line_id = r.line_id
JOIN products pr     ON pr.product_id = l.product_id
JOIN invoices i      ON i.invoice_id = l.invoice_id
JOIN customers c     ON c.customer_id = i.customer_id
WHERE r.return_date BETWEEN :period_start AND :period_end
  AND (:region = 'All' OR c.region = :region)
  AND ABS(r.credit_value - r.quantity * l.unit_price * (1 - l.discount_pct)) > 1
ORDER BY ABS(r.credit_value - r.quantity * l.unit_price * (1 - l.discount_pct)) DESC;
