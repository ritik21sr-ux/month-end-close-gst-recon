-- Month-end close controls (DuckDB / PostgreSQL syntax)
-- Tables loaded by python/build.py: gl, bank, purchases, gstr2b, payments

-- name: c1_trial_balance_ties
-- Every voucher must balance, and the whole ledger must net to zero
SELECT 'Unbalanced vouchers' AS control, COUNT(*) AS exceptions
FROM (SELECT voucher FROM gl GROUP BY voucher HAVING ROUND(SUM(debit) - SUM(credit), 2) <> 0) v
UNION ALL
SELECT 'Ledger net (Rs)', ROUND(SUM(debit) - SUM(credit), 2) FROM gl;

-- name: c2_duplicate_vendor_payments
SELECT vendor, bill, amount, COUNT(*) AS times_paid, MIN(date) AS first_paid, MAX(date) AS last_paid
FROM payments
GROUP BY vendor, bill, amount
HAVING COUNT(*) > 1;

-- name: c3_bank_items_not_in_books
SELECT b.value_date, b.reference, b.description, b.credit, b.debit
FROM bank b
LEFT JOIN (SELECT DISTINCT voucher FROM gl WHERE account = '1010') g ON g.voucher = b.reference
WHERE g.voucher IS NULL
ORDER BY b.value_date;

-- name: c4_book_items_not_in_bank
SELECT g.date, g.voucher, g.type, g.party, g.debit, g.credit
FROM gl g
LEFT JOIN bank b ON b.reference = g.voucher
WHERE g.account = '1010' AND g.type NOT IN ('Opening', 'Adjustment') AND b.reference IS NULL
ORDER BY g.date;

-- name: c5_gstr2b_match
SELECT COALESCE(p.vendor, t.vendor) AS vendor,
       COALESCE(p.bill, t.bill)     AS bill,
       ROUND(p.igst + p.cgst + p.sgst, 2) AS itc_books,
       ROUND(t.igst + t.cgst + t.sgst, 2) AS itc_2b,
       CASE WHEN t.bill IS NULL THEN 'Not in 2B'
            WHEN p.bill IS NULL THEN 'Not in books'
            WHEN ABS((p.igst + p.cgst + p.sgst) - (t.igst + t.cgst + t.sgst)) >= 1 THEN 'Value mismatch'
            ELSE 'Matched' END       AS status
FROM purchases p
FULL OUTER JOIN gstr2b t ON t.gstin = p.gstin AND t.bill = p.bill
WHERE t.bill IS NULL OR p.bill IS NULL OR ABS((p.igst + p.cgst + p.sgst) - (t.igst + t.cgst + t.sgst)) >= 1;

-- name: c6_vendor_spend_ranking
SELECT vendor, COUNT(*) AS bills, ROUND(SUM(taxable), 0) AS taxable_value,
       ROUND(100.0 * SUM(taxable) / SUM(SUM(taxable)) OVER (), 1) AS share_pct
FROM purchases
GROUP BY vendor
ORDER BY taxable_value DESC;
