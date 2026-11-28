# Interview notes (Ritik ke liye)

## 60 second pitch (English mein bolna)

"I built a complete October month-end close for a fictional foodservice distributor, with about twelve hundred ledger lines and errors planted on purpose. I reconciled the bank to the rupee, matched the purchase register against GSTR-2B and put about twenty-four thousand rupees of ITC on hold, found a duplicate vendor payment of one lakh twenty-five thousand, and booked eight adjusting entries: accruals, TDS on rent, bank charges and closing stock. The trial balance is built with SUMIFS on the ledger and ties to zero. I also wrote SQL controls and a QuickBooks import file for the journals."

## Interviewer kya poochega, tum kya bologe

| Sawaal | Jawab (simple) |
| --- | --- |
| Bank reconciliation mein kya-kya items aate hain? | Cheque issue hua par bank mein clear nahi hua, deposit jo books mein hai par bank mein next day aaya, bank charges aur interest jo sirf statement mein hain, aur unidentified credits |
| GSTR-2B kya hai? | Vendors ne jo invoices file kiye, unka auto-generated statement. ITC sirf usi pe milta hai jo 2B mein hai |
| 2B mein invoice nahi hai to kya karoge? | ITC hold pe rakho, vendor ko follow-up karo ki GSTR-1 mein file kare. File hone ke baad claim karo |
| Duplicate payment kaise pakda? | Vendor + bill number + amount pe group kiya, jo do baar aaya wahi duplicate hai. Vendor se recover karna hai, isliye advance mein daala |
| Accrual kyun? | Bijli October mein use hui, lekin bill November mein aayega. Expense usi mahine mein dikhna chahiye (matching principle) |
| TDS 194-I kya hai? | Rent pe TDS, 10% (land / building). Payment ya credit, jo pehle ho, tab kaatna hai |
| Trial balance kaise banaya? | Har account ka SUMIFS debit aur credit GL se, balance = debit minus credit, total zero hona chahiye |
| Unidentified UPI ka kya kiya? | Unallocated receipt mein daala. Customer pata chalne pe uske invoice se knock-off karenge |

## Khud practice karo (3 baar)

1. `Bank Rec` sheet dekho. Har item ke liye bolo ki wo kyun aaya.
2. `GSTR-2B Recon` sheet mein laal rows padho. Har ek ka action bolo.
3. Ek khaali Excel mein 10 GL lines likh ke khud SUMIFS se trial balance banao.
