"""Month-end close for a FICTIONAL B2B foodservice distributor (Kolkata), October 2026.

Generates synthetic books with planted errors, then performs the close:
bank reconciliation, GSTR-2B vs purchase register (ITC), AR / AP ageing, duplicate-payment check,
adjusting journals, trial balance and P&L. Writes CSVs, an Excel close workbook (live formulas)
and a QuickBooks Online journal-import CSV.

Run from the repository root:  python python/build.py
"""
from datetime import date, timedelta
from pathlib import Path
import random
import re

import duckdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = Path(__file__).resolve().parents[1]
DATA, OUT, SQL_OUT, XL, QB = (ROOT / p for p in ("data", "outputs", "outputs/sql", "excel", "quickbooks"))
for d in (DATA, OUT, SQL_OUT, XL, QB):
    d.mkdir(parents=True, exist_ok=True)
rng = random.Random(2026)
MONTH_START, MONTH_END = date(2026, 10, 1), date(2026, 10, 31)
COMPANY = "Saffron Lane Foodservice Pvt Ltd (fictional)"

COA = {
    "1010": "Bank - Current Account", "1100": "Trade Receivables", "1200": "Inventory",
    "1300": "Input CGST", "1301": "Input SGST", "1302": "Input IGST", "1400": "Prepaid Expenses",
    "2000": "Trade Payables", "2100": "Output CGST", "2101": "Output SGST", "2200": "TDS Payable",
    "2300": "Accrued Expenses", "3000": "Equity and Reserves", "4000": "Sales - Foodservice",
    "5000": "Purchases", "5100": "Change in Inventory", "6000": "Salaries", "6100": "Rent",
    "6200": "Electricity", "6300": "Freight and Delivery", "6400": "Professional Fees",
    "6500": "Bank Charges", "7000": "Interest Income",
}
CUSTOMERS = ["Bowl Theory Cafe", "Kathi Junction", "Park Lane Bistro", "Hooghly Grill House", "Salt Lake Diner",
             "Momo Street Co", "Biryani Bari", "The Tiffin Room", "Rasoi Corner", "Chai and Chaat Hub",
             "Green Leaf Kitchen", "Burger Lab Kolkata", "Fish Fry Factory", "New Town Eats", "Spice Story"]
VENDORS = {  # name: (GSTIN state code, GST rate)
    "Bengal Agro Supplies": ("19", 0.05), "Eastern Dairy Co": ("19", 0.05), "Ganga Oils and Fats": ("19", 0.05),
    "Kolkata Packaging Works": ("19", 0.18), "FreshFarm Vegetables": ("19", 0.05), "Odisha Spice Traders": ("21", 0.05),
    "CoolChain Logistics": ("19", 0.18), "Metro Cleaning Supplies": ("19", 0.18),
}
GSTIN = {v: f"{s}AAB{chr(65 + i)}{1000 + i * 37}F1Z{i}" for i, (v, (s, _)) in enumerate(VENDORS.items())}

lines = []  # general ledger journal lines


def post(dt, voucher, vtype, entries, party="", narration=""):
    tot_dr = round(sum(e[1] for e in entries), 2); tot_cr = round(sum(e[2] for e in entries), 2)
    assert abs(tot_dr - tot_cr) < 0.01, (voucher, tot_dr, tot_cr)
    for acct, dr, cr in entries:
        lines.append(dict(date=dt, voucher=voucher, type=vtype, account=acct, account_name=COA[acct],
                          party=party, debit=round(dr, 2), credit=round(cr, 2), narration=narration))


# ---------------------------------------------------------------- opening balances + open items
open_ar = []
for i, c in enumerate(CUSTOMERS):
    for k in range(rng.choice([1, 1, 2])):
        days_before = rng.choice([8, 15, 25, 40, 55, 70, 95]) if c not in ("Fish Fry Factory", "Rasoi Corner") else rng.choice([75, 100])
        open_ar.append(dict(invoice=f"SI-09{len(open_ar) + 1:03d}", customer=c, date=MONTH_START - timedelta(days=days_before),
                            amount=round(rng.uniform(40000, 160000), -2)))
open_ap = [dict(bill=f"OB-{i + 1:03d}", vendor=v, date=MONTH_START - timedelta(days=rng.choice([10, 20, 35, 50])),
                amount=round(rng.uniform(60000, 200000), -2)) for i, v in enumerate(VENDORS)]
ar0, ap0 = sum(x["amount"] for x in open_ar), sum(x["amount"] for x in open_ap)
bank0, inv0 = 2_500_000.0, 1_200_000.0
post(MONTH_START, "OB-0001", "Opening", [("1010", bank0, 0), ("1100", ar0, 0), ("1200", inv0, 0),
                                         ("2000", 0, ap0), ("3000", 0, bank0 + ar0 + inv0 - ap0)], narration="Opening balances 1 Oct 2026")

# ---------------------------------------------------------------- sales invoices (intra-state, 5% / 18%)
sales = []
for n in range(180):
    dt = MONTH_START + timedelta(days=rng.randrange(31))
    c = rng.choice(CUSTOMERS); rate = 0.05 if rng.random() < 0.8 else 0.18
    taxable = round(rng.uniform(8000, 60000), -1); gst = round(taxable * rate, 2)
    inv = f"SI-10{n + 1:03d}"
    sales.append(dict(invoice=inv, customer=c, date=dt, taxable=taxable, gst_rate=rate, cgst=gst / 2, sgst=gst / 2, total=taxable + gst))
    post(dt, inv, "Sales", [("1100", taxable + gst, 0), ("4000", 0, taxable), ("2100", 0, gst / 2), ("2101", 0, gst / 2)], c, "Sales invoice")

# ---------------------------------------------------------------- purchase invoices
purchases = []
for n in range(70):
    dt = MONTH_START + timedelta(days=rng.randrange(31))
    v = rng.choice(list(VENDORS)); state, rate = VENDORS[v]
    taxable = round(rng.uniform(20000, 120000), -1); gst = round(taxable * rate, 2)
    bill = f"{v.split()[0][:3].upper()}/{2627}/{rng.randint(100, 999)}{n}"
    rec = dict(bill=bill, vendor=v, gstin=GSTIN[v], date=dt, taxable=taxable, gst_rate=rate,
               igst=gst if state != "19" else 0.0, cgst=gst / 2 if state == "19" else 0.0, sgst=gst / 2 if state == "19" else 0.0, total=taxable + gst)
    purchases.append(rec)
    tax_lines = [("1302", rec["igst"], 0)] if rec["igst"] else [("1300", rec["cgst"], 0), ("1301", rec["sgst"], 0)]
    post(dt, f"PB-{n + 1:03d}", "Purchase", [("5000", taxable, 0)] + tax_lines + [("2000", 0, taxable + gst)], v, bill)

# ---------------------------------------------------------------- receipts from customers
receipts = []
all_ar = sorted(open_ar + [dict(invoice=s["invoice"], customer=s["customer"], date=s["date"], amount=s["total"]) for s in sales], key=lambda x: x["date"])
for inv in all_ar:
    age_at_close = (MONTH_END - inv["date"]).days
    if inv["customer"] in ("Fish Fry Factory", "Rasoi Corner") or age_at_close < rng.choice([12, 18, 25]):
        continue  # still open at month end (planted slow payers + recent invoices)
    if rng.random() < 0.85:
        dt = max(inv["date"] + timedelta(days=rng.choice([10, 15, 21, 30])), MONTH_START + timedelta(days=rng.randrange(5)))
        dt = min(dt, MONTH_END)
        receipts.append(dict(ref=f"RCPT-{len(receipts) + 1:04d}", customer=inv["customer"], invoice=inv["invoice"], date=dt, amount=inv["amount"]))
for r in receipts:
    post(r["date"], r["ref"], "Receipt", [("1010", r["amount"], 0), ("1100", 0, r["amount"])], r["customer"], f"Against {r['invoice']}")

# ---------------------------------------------------------------- payments to vendors, expenses
payments = []
for b in open_ap + [dict(bill=p["bill"], vendor=p["vendor"], date=p["date"], amount=p["total"]) for p in purchases]:
    if (MONTH_END - b["date"]).days > 20 and rng.random() < 0.8:
        dt = min(b["date"] + timedelta(days=rng.choice([15, 21, 30])), MONTH_END)
        dt = max(dt, MONTH_START + timedelta(days=2))
        mode = "CHQ" if rng.random() < 0.25 else "NEFT"
        payments.append(dict(ref=f"PAY-{len(payments) + 1:04d}", vendor=b["vendor"], bill=b["bill"], date=dt, amount=b["amount"], mode=mode,
                             cheque_no=f"{rng.randint(100000, 999999)}" if mode == "CHQ" else ""))
dup = dict(payments[5]); dup.update(ref=f"PAY-{len(payments) + 1:04d}", date=payments[5]["date"] + timedelta(days=3), mode="NEFT", cheque_no="")
payments.append(dup)  # PLANTED: same bill paid twice
for p in payments:
    post(p["date"], p["ref"], "Payment", [("2000", p["amount"], 0), ("1010", 0, p["amount"])], p["vendor"], f"{p['mode']} against {p['bill']}")

expenses = [("2026-10-01", "Rent", "6100", 180000, "Landlord - Ruby Estates (fictional)"), ("2026-10-31", "Salaries", "6000", 640000, "Payroll October"),
            ("2026-10-12", "Freight", "6300", 92000, "Local delivery fleet"), ("2026-10-20", "Professional fees", "6400", 45000, "Statutory audit fee - part")]
for i, (dt, label, acct, amt, party) in enumerate(expenses):
    post(date.fromisoformat(dt), f"EXP-{i + 1:03d}", "Expense", [(acct, amt, 0), ("1010", 0, amt)], party, label)

# ---------------------------------------------------------------- bank statement (with planted differences)
book_bank = [l for l in lines if l["account"] == "1010" and l["type"] != "Opening"]
stmt = []
uncleared_cheques = [p["ref"] for p in payments if p["mode"] == "CHQ" and p["date"] >= MONTH_END - timedelta(days=6)][:2]
if len(uncleared_cheques) < 2:
    for p in [p for p in payments if p["mode"] == "CHQ"][-2:]:
        uncleared_cheques.append(p["ref"])
    uncleared_cheques = uncleared_cheques[:2]
in_transit = [r["ref"] for r in receipts if r["date"] == MONTH_END][:1] or [receipts[-1]["ref"]]
for l in book_bank:
    if l["voucher"] in uncleared_cheques or l["voucher"] in in_transit:
        continue
    lag = 0 if l["debit"] else rng.choice([0, 0, 1])
    stmt.append(dict(value_date=min(l["date"] + timedelta(days=lag), MONTH_END), reference=l["voucher"], description=f"{l['party']} {l['narration']}"[:60],
                     credit=l["debit"], debit=l["credit"]))
stmt += [dict(value_date=date(2026, 10, 31), reference="BANKCHG-OCT", description="Account maintenance + NEFT charges incl GST", credit=0.0, debit=1180.0),
         dict(value_date=date(2026, 10, 30), reference="INT-OCT", description="Interest on sweep deposit", credit=850.0, debit=0.0),
         dict(value_date=date(2026, 10, 27), reference="UPI-UNKNOWN-7781", description="UPI credit - remitter not identified", credit=23600.0, debit=0.0)]
bank = pd.DataFrame(stmt).sort_values(["value_date", "reference"]).reset_index(drop=True)

# ---------------------------------------------------------------- GSTR-2B (vendor-filed data, with planted differences)
pr = pd.DataFrame(purchases)
g2b = pr[["gstin", "vendor", "bill", "date", "taxable", "igst", "cgst", "sgst"]].copy()
missing_in_2b = list(pr.sample(3, random_state=1)["bill"])                       # vendor has not filed
g2b = g2b[~g2b.bill.isin(missing_in_2b)].copy()
mism = g2b.sample(1, random_state=2).index                                       # value mismatch
factor = (g2b.loc[mism, "taxable"] + 5000) / g2b.loc[mism, "taxable"]
g2b.loc[mism, "taxable"] += 5000
for t in ("igst", "cgst", "sgst"):
    g2b.loc[mism, t] = (g2b.loc[mism, t] * factor).round(2)
extra = dict(gstin=GSTIN["CoolChain Logistics"], vendor="CoolChain Logistics", bill="CCL/2627/9001", date=date(2026, 10, 18),
             taxable=38000.0, igst=0.0, cgst=3420.0, sgst=3420.0)                 # bill in 2B, not booked
g2b = pd.concat([g2b, pd.DataFrame([extra])], ignore_index=True)

# ---------------------------------------------------------------- RECONCILIATIONS
gl = pd.DataFrame(lines)
# Bank
book_b = gl[(gl.account == "1010") & (gl.type != "Opening")]
book_refs, stmt_refs = set(book_b.voucher), set(bank.reference)
bank_rec_items = []
for _, l in book_b[~book_b.voucher.isin(stmt_refs)].iterrows():
    kind = "Cheque issued, not presented" if l.credit else "Deposit in transit"
    bank_rec_items.append(dict(item=kind, reference=l.voucher, date=l.date, amount=l.credit if l.credit else -l.debit))
for _, s in bank[~bank.reference.isin(book_refs)].iterrows():
    kind = {"BANKCHG-OCT": "Bank charges not booked", "INT-OCT": "Interest not booked"}.get(s.reference, "Credit in bank, not in books")
    bank_rec_items.append(dict(item=kind, reference=s.reference, date=s.value_date, amount=s.credit - s.debit))
bank_rec = pd.DataFrame(bank_rec_items)
book_bal = bank0 + book_b.debit.sum() - book_b.credit.sum()
stmt_bal = bank0 + bank.credit.sum() - bank.debit.sum()
# stmt_bal = book_bal + uncleared cheques - deposits in transit + bank-only items
recon_check = round(book_bal + bank_rec.amount.sum() - stmt_bal, 2)

# GSTR-2B
key_cols = ["gstin", "bill"]
m = pr.merge(g2b, on=key_cols, how="outer", suffixes=("_books", "_2b"), indicator=True)
def status(r):
    if r["_merge"] == "left_only": return "In books, not in 2B - ITC on hold, follow up vendor"
    if r["_merge"] == "right_only": return "In 2B, not in books - get invoice, book it"
    tax_b = r.igst_books + r.cgst_books + r.sgst_books; tax_2 = r.igst_2b + r.cgst_2b + r.sgst_2b
    return "Matched" if abs(tax_b - tax_2) < 1 else "Value mismatch - ask vendor to amend"
m["status"] = m.apply(status, axis=1)
m["itc_books"] = m[["igst_books", "cgst_books", "sgst_books"]].sum(axis=1)
m["itc_2b"] = m[["igst_2b", "cgst_2b", "sgst_2b"]].sum(axis=1)
gst_recon = m[["gstin", "bill", "vendor_books", "vendor_2b", "taxable_books", "taxable_2b", "itc_books", "itc_2b", "status"]]

# AR ageing at 31 Oct
inv_all = pd.DataFrame(all_ar)
paid = pd.DataFrame(receipts).groupby("invoice")["amount"].sum() if receipts else pd.Series(dtype=float)
inv_all["received"] = inv_all.invoice.map(paid).fillna(0)
inv_all["open"] = (inv_all.amount - inv_all.received).round(2)
inv_all["days"] = inv_all.date.map(lambda d: (MONTH_END - d).days)
inv_all["bucket"] = pd.cut(inv_all.days, [-1, 30, 60, 90, 10_000], labels=["0-30", "31-60", "61-90", "90+"]).astype(str)
ar_open = inv_all[inv_all.open > 0.5]
ar_ageing = ar_open.pivot_table(index="customer", columns="bucket", values="open", aggfunc="sum", fill_value=0)
for b in ["0-30", "31-60", "61-90", "90+"]:
    if b not in ar_ageing: ar_ageing[b] = 0.0
ar_ageing = ar_ageing[["0-30", "31-60", "61-90", "90+"]]
ar_ageing["total"] = ar_ageing.sum(axis=1)
ar_ageing = ar_ageing.sort_values("total", ascending=False)

# Duplicate payments
pay = pd.DataFrame(payments)
dups = pay[pay.duplicated(["vendor", "bill", "amount"], keep=False)].sort_values("date")

# ---------------------------------------------------------------- adjusting journals (the close)
closing_stock = 1_310_000.0
adj = [
    ("ADJ-01", "Bank charges per statement (incl 18% GST)", [("6500", 1000.0, 0), ("1300", 90.0, 0), ("1301", 90.0, 0), ("1010", 0, 1180.0)], "Bank"),
    ("ADJ-02", "Interest on sweep deposit", [("1010", 850.0, 0), ("7000", 0, 850.0)], "Bank"),
    ("ADJ-03", "Unidentified UPI credit parked in suspense (Trade Receivables, unallocated)", [("1010", 23600.0, 0), ("1100", 0, 23600.0)], "Unallocated"),
    ("ADJ-04", "Electricity October - bill not yet received (accrual)", [("6200", 58000.0, 0), ("2300", 0, 58000.0)], "CESC (estimate)"),
    ("ADJ-05", "TDS u/s 393(1) [Table: Sl. No. 2(ii).D(b)] @10% on October land/building rent", [("1400", 18000.0, 0), ("2200", 0, 18000.0)], "Ruby Estates (fictional)"),
    ("ADJ-06", "Duplicate vendor payment reclassified as recoverable advance", [("1400", float(dups.amount.iloc[0]), 0), ("2000", 0, float(dups.amount.iloc[0]))], dups.vendor.iloc[0]),
    ("ADJ-07", "Closing stock as per physical count", [("1200", closing_stock - inv0, 0), ("5100", 0, closing_stock - inv0)], ""),
    ("ADJ-08", "ITC on bills missing in GSTR-2B moved to hold (Prepaid / recoverable)", [], ""),
]
held = gst_recon[gst_recon.status.str.startswith("In books, not in 2B")]
held_itc = pr[pr.bill.isin(held.bill)]
adj[7] = ("ADJ-08", "ITC on bills missing in GSTR-2B moved to hold", [("1400", float(held_itc[["igst", "cgst", "sgst"]].sum().sum()), 0),
          ("1302", 0, float(held_itc.igst.sum())), ("1300", 0, float(held_itc.cgst.sum())), ("1301", 0, float(held_itc.sgst.sum()))], "GST")
adj[7] = (adj[7][0], adj[7][1], [e for e in adj[7][2] if e[1] or e[2]], adj[7][3])
for v_no, narr, entries, party in adj:
    post(MONTH_END, v_no, "Adjustment", entries, party, narr)
gl = pd.DataFrame(lines)

tb = gl.groupby(["account", "account_name"], as_index=False)[["debit", "credit"]].sum()
tb["balance"] = (tb.debit - tb.credit).round(2)
assert abs(tb.balance.sum()) < 0.01, "Trial balance does not tie"
inc = {"4000": -1, "7000": -1, "5000": 1, "5100": 1, "6000": 1, "6100": 1, "6200": 1, "6300": 1, "6400": 1, "6500": 1}
pl = tb[tb.account.isin(inc)].copy(); pl["amount"] = -pl.balance
net_profit = pl.amount.sum()

# ---------------------------------------------------------------- write CSVs
gl.to_csv(DATA / "general_ledger.csv", index=False)
bank.to_csv(DATA / "bank_statement.csv", index=False)
pr.to_csv(DATA / "purchase_register.csv", index=False)
g2b.to_csv(DATA / "gstr2b.csv", index=False)
pd.DataFrame(sales).to_csv(DATA / "sales_register.csv", index=False)
pay.to_csv(DATA / "vendor_payments.csv", index=False)
bank_rec.to_csv(OUT / "bank_reconciliation_items.csv", index=False)
gst_recon.to_csv(OUT / "gstr2b_reconciliation.csv", index=False)
ar_ageing.round(2).to_csv(OUT / "ar_ageing.csv")
dups.to_csv(OUT / "duplicate_payments.csv", index=False)
tb.to_csv(OUT / "trial_balance.csv", index=False)

# QuickBooks Online journal import layout (one row per line, journal no groups lines)
qb = [dict(JournalNo=v, JournalDate=MONTH_END.strftime("%d/%m/%Y"), AccountName=COA[a], Debits=dr or "", Credits=cr or "", Description=narr, Name=party)
      for v, narr, entries, party in adj for a, dr, cr in entries]
pd.DataFrame(qb).to_csv(QB / "adjusting_journals_quickbooks_import.csv", index=False)
pd.DataFrame([dict(AccountNumber=k, AccountName=v) for k, v in COA.items()]).to_csv(QB / "chart_of_accounts.csv", index=False)

# ---------------------------------------------------------------- SQL controls
con = duckdb.connect()
for name, df in {"gl": gl, "bank": bank, "purchases": pr, "gstr2b": g2b, "payments": pay}.items():
    con.register(f"{name}_df", df); con.execute(f"CREATE TABLE {name} AS SELECT * FROM {name}_df")
for block in re.split(r"(?m)^-- name: ", (ROOT / "sql/controls.sql").read_text(encoding="utf-8"))[1:]:
    name, body = block.split("\n", 1)
    query = "\n".join(l for l in body.splitlines() if not l.strip().startswith("--")).strip().rstrip(";")
    con.execute(query).df().to_csv(SQL_OUT / f"{name.strip()}.csv", index=False)

# ---------------------------------------------------------------- Excel close workbook
NAVY = "1F4E79"; hf = Font(bold=True, color="FFFFFF"); hfill = PatternFill("solid", fgColor=NAVY)
thin = Side(style="thin", color="BFBFBF"); box = Border(top=thin, bottom=thin, left=thin, right=thin)
INR = '#,##0.00;[Red]-#,##0.00'
red = PatternFill("solid", fgColor="F8CBAD"); green = PatternFill("solid", fgColor="C6EFCE")


def table(ws, df, start_row=1, money=()):
    for j, c in enumerate(df.columns, 1):
        cell = ws.cell(row=start_row, column=j, value=str(c)); cell.font, cell.fill, cell.border = hf, hfill, box
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(j)].width = max(12, min(45, len(str(c)) + 6))
    for i, row in enumerate(df.itertuples(index=False), start_row + 1):
        for j, val in enumerate(row, 1):
            cell = ws.cell(row=i, column=j, value=val); cell.border = box
            if df.columns[j - 1] in money:
                cell.number_format = INR
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + len(df)


wb = Workbook()
rd = wb.active; rd.title = "README"
for i, t in enumerate([f"October 2026 month-end close - {COMPANY}",
                       "All data is synthetic, generated by python/build.py with a fixed seed. Errors were planted on purpose so the close has something to find.",
                       "Sheets: Close Checklist -> Trial Balance (SUMIFS on GL) -> P&L -> Bank Rec -> GSTR-2B Recon -> AR Ageing -> Duplicate Payments -> Adjusting Journals -> raw data.",
                       "GST rates used: 5% and 18% (post Sep 2025 slabs). TDS rent example: Section 393(1) [Table: Sl. No. 2(ii).D(b)] of the Income-tax Act, 2025, 10% for a specified-person payer on resident land/building rent when monthly rent exceeds ₹50,000. Verify payer/payee status and current law before real use.",
                       "Built by Ritik Srivastava as a portfolio project."], 1):
    rd.cell(row=i, column=1, value=t).font = Font(bold=(i == 1), size=13 if i == 1 else 11)
rd.column_dimensions["A"].width = 150

# GL sheet (data) first so formulas can reference it
gls = wb.create_sheet("GL")
gl_x = gl.copy(); gl_x["date"] = gl_x["date"].astype(str)
last = table(gls, gl_x, money=("debit", "credit"))

tbs = wb.create_sheet("Trial Balance")
tbs.append(["Account", "Account name", "Debit (SUMIFS)", "Credit (SUMIFS)", "Balance Dr / (Cr)"])
for c in tbs[1]:
    c.font, c.fill, c.border = hf, hfill, box
for i, (k, v) in enumerate(COA.items(), 2):
    tbs.append([k, v, f'=SUMIFS(GL!$G$2:$G${last},GL!$D$2:$D${last},A{i})', f'=SUMIFS(GL!$H$2:$H${last},GL!$D$2:$D${last},A{i})', f"=C{i}-D{i}"])
    for c in tbs[i]:
        c.border = box
    for col in "CDE":
        tbs[f"{col}{i}"].number_format = INR
tr = len(COA) + 2
tbs[f"B{tr}"] = "Total (must be zero)"; tbs[f"E{tr}"] = f"=ROUND(SUM(E2:E{tr - 1}),2)"
tbs[f"B{tr}"].font = tbs[f"E{tr}"].font = Font(bold=True)
tbs.conditional_formatting.add(f"E{tr}", CellIsRule(operator="equal", formula=["0"], fill=green))
tbs.conditional_formatting.add(f"E{tr}", CellIsRule(operator="notEqual", formula=["0"], fill=red))
for col, w in zip("ABCDE", (10, 30, 18, 18, 20)):
    tbs.column_dimensions[col].width = w

pls = wb.create_sheet("P&L")
pls.append(["Line", "Accounts", "Amount (Rs)"])
for c in pls[1]:
    c.font, c.fill = hf, hfill
rowmap = {k: i for i, k in enumerate(COA, 2)}
pl_lines = [("Revenue", ["4000"], -1), ("Cost of goods sold (purchases + change in inventory)", ["5000", "5100"], 1),
            ("Gross profit", None, None), ("Operating expenses", ["6000", "6100", "6200", "6300", "6400", "6500"], 1),
            ("Other income", ["7000"], -1), ("Net profit before tax", None, None)]
for i, (lab, accts, sign) in enumerate(pl_lines, 2):
    if accts:
        f = "=" + ("-" if sign == -1 else "") + "(" + "+".join(f"'Trial Balance'!E{rowmap[a]}" for a in accts) + ")"
        pls.append([lab, ", ".join(accts), f])
    elif lab == "Gross profit":
        pls.append([lab, "", "=C2-C3"])
    else:
        pls.append([lab, "", "=C4-C5+C6"])
    pls[f"C{i}"].number_format = INR
pls["A4"].font = pls["A7"].font = Font(bold=True)
pls["A9"] = "Gross margin %"; pls["C9"] = "=C4/C2"; pls["C9"].number_format = "0.0%"
for col, w in zip("ABC", (52, 34, 20)):
    pls.column_dimensions[col].width = w

br = wb.create_sheet("Bank Rec")
br["A1"] = "Bank reconciliation as at 31 Oct 2026"; br["A1"].font = Font(bold=True, size=13)
br["A3"] = "Balance as per books (before adjustments)"; br["B3"] = round(book_bal, 2)
br_items = bank_rec.copy(); br_items["date"] = br_items["date"].astype(str)
end = table(br, br_items, start_row=5, money=("amount",))
br[f"A{end + 2}"] = "Add / (less): reconciling items"; br[f"B{end + 2}"] = f"=SUM(D6:D{end})"
br[f"A{end + 3}"] = "Adjusted balance (should equal bank)"; br[f"B{end + 3}"] = f"=B3+B{end + 2}"
br[f"A{end + 4}"] = "Balance as per bank statement"; br[f"B{end + 4}"] = round(stmt_bal, 2)
br[f"A{end + 5}"] = "Difference (must be zero)"; br[f"B{end + 5}"] = f"=ROUND(B{end + 3}-B{end + 4},2)"
for r in (3, end + 2, end + 3, end + 4, end + 5):
    br[f"B{r}"].number_format = INR
br[f"A{end + 5}"].font = br[f"B{end + 5}"].font = Font(bold=True)
br.column_dimensions["A"].width = 42; br.column_dimensions["B"].width = 20

gs = wb.create_sheet("GSTR-2B Recon")
gst_x = gst_recon.astype(object).fillna("")
end = table(gs, gst_x, money=("taxable_books", "taxable_2b", "itc_books", "itc_2b"))
gs.column_dimensions["I"].width = 52
gs.conditional_formatting.add(f"I2:I{end}", CellIsRule(operator="notEqual", formula=['"Matched"'], fill=red))
gs[f"A{end + 2}"] = "ITC as per books"; gs[f"G{end + 2}"] = f"=SUM(G2:G{end})"
gs[f"A{end + 3}"] = "ITC as per GSTR-2B"; gs[f"G{end + 3}"] = f"=SUM(H2:H{end})"
gs[f"A{end + 4}"] = "Exceptions"; gs[f"G{end + 4}"] = f'=COUNTIF(I2:I{end},"<>Matched")'
for r in (end + 2, end + 3):
    gs[f"G{r}"].number_format = INR

ag = wb.create_sheet("AR Ageing")
ar_x = ar_ageing.reset_index()
end = table(ag, ar_x, money=("0-30", "31-60", "61-90", "90+", "total"))
ag[f"A{end + 1}"] = "Total"
for j, col in enumerate("BCDEF", 2):
    ag[f"{col}{end + 1}"] = f"=SUM({col}2:{col}{end})"; ag[f"{col}{end + 1}"].number_format = INR
ag[f"A{end + 2}"] = "% over 60 days"; ag[f"F{end + 2}"] = f"=(D{end + 1}+E{end + 1})/F{end + 1}"; ag[f"F{end + 2}"].number_format = "0.0%"
ag.column_dimensions["A"].width = 26

dp = wb.create_sheet("Duplicate Payments")
d_x = dups.copy(); d_x["date"] = d_x["date"].astype(str)
table(dp, d_x, money=("amount",))

aj = wb.create_sheet("Adjusting Journals")
table(aj, pd.DataFrame(qb), money=("Debits", "Credits"))
aj.column_dimensions["F"].width = 60

ck = wb.create_sheet("Close Checklist", 1)
ck.append(["#", "Close task", "Result", "Status"])
for c in ck[1]:
    c.font, c.fill = hf, hfill
checks = [
    ("Trial balance ties to zero", "='Trial Balance'!E" + str(tr), f"=IF('Trial Balance'!E{tr}=0,\"Done\",\"Open\")"),
    ("Bank reconciled to statement", f"='Bank Rec'!B{len(bank_rec) + 10}", f"=IF('Bank Rec'!B{len(bank_rec) + 10}=0,\"Done\",\"Open\")"),
    ("GSTR-2B exceptions identified", f"='GSTR-2B Recon'!G{len(gst_recon) + 5}", '="Done - follow up vendors"'),
    ("Duplicate payments found", f"=COUNTA('Duplicate Payments'!A2:A50)", '="Done - recovery raised (ADJ-06)"'),
    ("Customers > 60 days flagged", f"='AR Ageing'!F{len(ar_ageing) + 3}", '="Done - send reminders"'),
    ("Accruals and TDS booked", "=8", '="Done (ADJ-01 to ADJ-08)"'),
]
for i, (task, res, st) in enumerate(checks, 2):
    ck.append([i - 1, task, res, st])
ck["C6"].number_format = "0.0%"
for col, w in zip("ABCD", (5, 36, 18, 34)):
    ck.column_dimensions[col].width = w
for name, df in (("Bank Statement", bank), ("Purchase Register", pr), ("GSTR-2B", g2b)):
    ws = wb.create_sheet(name); x = df.copy()
    for c in x.columns:
        if "date" in c: x[c] = x[c].astype(str)
    table(ws, x)
wb.save(XL / "Month_End_Close_Oct2026.xlsx")

print(f"GL lines {len(gl)}, TB ties: {abs(tb.balance.sum()) < 0.01}, bank recon diff: {recon_check}")
print(f"Bank rec items: {len(bank_rec)}; GSTR-2B exceptions: {(gst_recon.status != 'Matched').sum()}; duplicates: {len(dups)}")
print(f"Revenue {-tb.loc[tb.account=='4000','balance'].iloc[0]:,.0f}; net profit {net_profit:,.0f}; AR >60 days share {(ar_ageing[['61-90','90+']].sum().sum()/ar_ageing.total.sum()):.1%}")
