# Month-End Close and GST Reconciliation: October 2026

**What this shows:** a complete month-end close for a fictional B2B foodservice distributor in Kolkata that supplies restaurants. It covers the work an accountant or R2R analyst does in the first five working days of the month, with errors planted in the books so the close has something real to find.

**Result:** the trial balance ties to zero and the bank reconciles to the rupee. Six bank reconciling items, five GSTR-2B exceptions (Rs 23,672 of ITC put on hold) and one duplicate vendor payment of Rs 1,25,800 were found and fixed through eight adjusting journals.

Built with **Excel (SUMIFS trial balance, live reconciliations, conditional formatting), SQL (six control queries), Python (pandas) and a QuickBooks Online journal-import file**.

| Close task | Result |
| --- | --- |
| General ledger | 1,204 journal lines, every voucher balanced |
| Trial balance | Ties to zero (SUMIFS on the GL) |
| Bank reconciliation | 6 items: 2 cheques not presented, 1 deposit in transit, bank charges, interest, 1 unidentified UPI credit. Difference Rs 0 |
| GSTR-2B vs purchase register | 3 bills not in 2B (ITC on hold), 1 value mismatch, 1 bill in 2B not booked |
| Duplicate payments | Odisha Spice Traders bill OB-006 paid twice, Rs 1,25,800, moved to recoverable advance |
| AR ageing | 7.0% of receivables over 60 days. Four customers flagged; Rasoi Corner and Fish Fry Factory have balances over 90 days |
| October P&L | Revenue Rs 62.98 lakh, gross margin 21.8%, profit before tax Rs 3.55 lakh |

## Adjusting journals posted

| No. | Entry |
| --- | --- |
| ADJ-01 | Bank charges Rs 1,180 (incl. 18% GST, ITC claimed) |
| ADJ-02 | Interest on sweep deposit Rs 850 |
| ADJ-03 | Unidentified UPI credit Rs 23,600 parked as unallocated receipt |
| ADJ-04 | Electricity accrual Rs 58,000 (bill not yet received) |
| ADJ-05 | TDS at 10% under section 194-I on October rent |
| ADJ-06 | Duplicate vendor payment reclassified as recoverable advance |
| ADJ-07 | Closing stock as per physical count |
| ADJ-08 | ITC on bills missing from GSTR-2B moved to hold |

The same entries are in `quickbooks/adjusting_journals_quickbooks_import.csv`, laid out for QuickBooks Online's journal entry import (Journal No, Journal Date, Account Name, Debits, Credits, Description, Name). `quickbooks/chart_of_accounts.csv` holds the 23 accounts used.

## What is inside

| Folder | What it does |
| --- | --- |
| `excel/Month_End_Close_Oct2026.xlsx` | Close Checklist, Trial Balance, P&L, Bank Rec, GSTR-2B Recon, AR Ageing, Duplicate Payments, Adjusting Journals, raw data |
| `sql/controls.sql` | Unbalanced vouchers, duplicate payments, bank items missing from books (and the reverse), GSTR-2B match with a full outer join, vendor spend ranking |
| `python/build.py` | Generates the synthetic books (fixed seed), runs every reconciliation and builds all outputs |
| `data/` | GL, bank statement, sales and purchase registers, GSTR-2B, vendor payments |
| `outputs/` | Reconciliation results, ageing, trial balance, SQL control results |
| `quickbooks/` | Journal-import CSV and chart of accounts |
| `INTERVIEW_NOTES.md` | How to explain the close in an interview |

## Reproduce

```bash
pip install pandas openpyxl duckdb
python python/build.py
```

## Notes

- Every name, GSTIN, invoice and amount is synthetic. The company and its customers and vendors are fictional.
- GST slabs of 5% and 18% are used, matching the rates in force from 22 Sep 2025. TDS on rent under section 194-I is at 10%. Check current notifications before applying any rate in real books.
- The QuickBooks file follows QuickBooks Online's journal import layout. It has not been imported into a live QuickBooks company.

Built by [Ritik Srivastava](https://github.com/ritik21sr-ux) as a portfolio project.
