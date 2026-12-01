---
blogger_url: https://tidytabs.blogspot.com/2026/11/how-to-see-what-clients-still-owed-you.html
title: How to See What Clients Still Owed You at Each Month End in Excel and Google Sheets
labels: excel-formulas, invoicing, freelancers
tested_in: LibreOffice Calc 24.2.7.2 (Linux): template recalculated and compared with an independent Python model, 244 workbooks and 1,730,204 cell comparisons, 0 mismatches, plus the edge cases listed in the post. Not tested in Excel or Google Sheets. The double-counted 3:00 PM payment, the $4,225.50 month end, the text invoice number that matched nothing and the aging-rule totals were seen in LibreOffice Calc only.
search_description: Build invoiced, collected and still-owed totals for each month end with EOMONTH and SUMIFS, so a January payment never lowers December.
image_prompts: Two piles of printed client invoices on a freelance graphic designer's drafting table, one pile marked with a red ink stamp and one held by a red binder clip, a December wall calendar page pinned above with the last day circled in marker, a few paint swatch cards nearby, soft window light, realistic photo, no screens, no readable text, no logos
image_alt: Paid and unpaid client invoice piles on a designer's drafting table below a December calendar
threads: Owed on 12/31 = everything invoiced through 12/31 minus everything paid through 12/31.\nEnd the SUMIFS window at "<"&A5+1, so a payment at 3:00 PM on the 31st still lands in December.\nIn the sample, $3,225.50 was still owed, including a $1,500.00 invoice that got paid on 01/08/2027.
---
A month's open balance is everything you invoiced through the month end minus everything you were paid through it: `=ROUND(SUMIFS(Invoices!D:D,Invoices!C:C,"<"&A5+1)-SUMIFS(Payments!C:C,Payments!B:B,"<"&A5+1),2)`, with the month ends from `=EOMONTH($B$1,ROW()-5)`. In the made-up designer's sheet, $3,225.50 was still owed on 12/31/2026, including a $1,500.00 invoice that was not paid until 01/08/2027.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (244 workbooks, 1,730,204 cell comparisons, 0 mismatches), plus the edge cases below. The double-counted 3:00 PM payment, the $4,225.50 month end, the text invoice number that matched nothing and the aging-rule totals were seen in LibreOffice Calc only. Excel and Google Sheets were not opened for this post.

![Six month ends with invoiced, collected and still-open amounts, $3,225.50 open on 12/31/2026](images/2026-11-30-team-01-invoiced-vs-collected-by-month-and-unpaid-balance-at-each-month-end-eomonth-sumifs-excel-google-sheets/invoiced-collected-open-at-month-end-template.png) *Months tab of a made-up freelance designer's invoices and payments from 09/01/2026: per month end the amount invoiced, the amount collected, the balance still open and its change, with $3,225.50 open on 12/31/2026 although $1,500.00 of it was paid on 01/08/2027. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

The template keeps invoices and payments on separate tabs, so a part payment is just another payment row. The steps are the same in Excel and Google Sheets.

1. On the **Invoices** tab, type one invoice per row from row 5: invoice number in **A**, client in **B**, invoice date in **C**, amount in **D** (up to row 1004).
2. On the **Payments** tab, type one payment per row from row 5: invoice number in **A**, date paid in **B**, amount in **C** (up to row 2004). Two part payments on one invoice are two rows. A time of day in the date is fine.
3. Type the invoice numbers the same way on both tabs: all numbers, or all text.
4. On the **Months** tab, type any date in your first month into **B1** (the sample uses 09/01/2026).
5. Column **A** (rows 5 to 16) lists 12 month ends with `=EOMONTH($B$1,ROW()-5)`. See the EOMONTH help from [Microsoft](https://support.microsoft.com/en-us/office/eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628) or [Google](https://support.google.com/docs/answer/3093044).
6. Column **B** (Invoiced) adds the invoices dated inside each month: `=SUMIFS(Invoices!D:D,Invoices!C:C,">="&EOMONTH(A5,-1)+1,Invoices!C:C,"<"&A5+1)`. The window starts on the day after the last month end and stops before 12:00 AM on the day after this one, so every moment of the last day is in, and nothing is counted twice. See the SUMIFS help from [Microsoft](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google](https://support.google.com/docs/answer/3238496).
7. Column **C** (Collected) is the same window on **Payments!C** and **Payments!B**.
8. Column **D** (Open at month end) is the formula from the top of this post. A payment dated after the month end is not in it, so a later payment never lowers an earlier month end. For December 2026 the cell is **D8**.
9. Column **E** shows how much the open balance changed from the month before.
10. For a list of who owed what, type the as-of date into **Invoices B1** (the sample uses 12/31/2026; it is typed, not TODAY). Column **E** adds each invoice's payments dated through that day, `=SUMIFS(Payments!C:C,Payments!A:A,A5,Payments!B:B,"<"&$B$1+1)`, column **F** is what is left, and column **G** says Paid, Part paid, Unpaid or Not yet invoiced.
11. Read **CHECK** in **Months H16**, **Invoices J16** and **Payments H11**. All three should say OK.

The cells in the template use fixed ranges ($D$5:$D$1004 and $C$5:$C$2004) inside an IF guard; the whole-column forms above are short versions for reading.

This is a working view of who still owes you money, not a receivables figure for taxes or books: cash vs accrual, bad debts and write-offs are not covered.

## Example

The data is made up: a freelance designer's 8 invoices (09/08/2026 to 01/05/2027, $9,495.50) and 8 payments ($5,970.00), with Months B1 at 09/01/2026.

| Month end | Invoiced | Collected | Open at month end | Change in open |
|---|---|---|---|---|
| 09/30/2026 | $2,050.00 | $0.00 | $2,050.00 | $2,050.00 |
| 10/31/2026 | $2,100.00 | $1,600.00 | $2,550.00 | $500.00 |
| 11/30/2026 | $975.50 | $600.00 | $2,925.50 | $375.50 |
| 12/31/2026 | $2,570.00 | $2,270.00 | $3,225.50 | $300.00 |
| 01/31/2027 | $1,800.00 | $1,500.00 | $3,525.50 | $300.00 |

February to August 2027 show $0.00 invoiced and collected, with $3,525.50 still open. The 12 months add up to $9,495.50 invoiced and $5,970.00 collected, the same as the two lists, so Months CHECK says OK.

With Invoices B1 at 12/31/2026, the invoices still open are:

| Invoice | Client | Amount | Paid by 12/31/2026 | Open | Status |
|---|---|---|---|---|---|
| 1004 | Main St. Gifts | $1,500.00 | $0.00 | $1,500.00 | Unpaid |
| 1005 | Harbor Dental | $975.50 | $0.00 | $975.50 | Unpaid |
| 1006 | Birch Studio | $2,250.00 | $1,000.00 | $1,250.00 | Part paid |

Invoice 1004 was paid in full on 01/08/2027, after the as-of date, so it is still open on 12/31. Birch Studio's $1,000.00 came in at 3:00 PM on 12/31/2026 and counts for December. Invoice 1008 (Northgate Brewing, dated 01/05/2027) shows Not yet invoiced.

## Troubleshooting

### Collected by month adds up to more than the payments list
The month window starts with `">"&EOMONTH(A5,-1)`. A payment at 3:00 PM on 12/31/2026 is bigger than the number for 12/31/2026, so in LibreOffice Calc it was counted in December and again in January: January showed $2,500.00 instead of $1,500.00, and the 12 months summed to $6,970.00 against $5,970.00 of payments. Start the window with `">="&EOMONTH(A5,-1)+1`.

### December's open balance is $1,000.00 too high
The window ends with `"<="&A5`, which stops at 12:00 AM on 12/31 and drops the 3:00 PM payment. In LibreOffice Calc the open balance at 12/31/2026 came out $4,225.50 instead of $3,225.50, and CHECK said Check. End it with `"<"&A5+1`.

### A paid invoice still shows open, and the payment says "Check: not on the invoice list"
The invoice number is a number on one tab and text on the other. In LibreOffice Calc, with invoice 1007 typed as a number and its payment typed as the text "1007", the number criterion did not match the text cell: invoice 1007 stayed Unpaid with $320.00 open, Invoices **J11** showed $320.00 and all three CHECKs said Check, while the month table still showed $3,225.50. Retype the payment's invoice number as a number. To keep a column as text on purpose, set it before typing, as in [keeping leading zeros](https://tidytabs.blogspot.com/2026/09/how-to-keep-leading-zeros-in-excel-zip.html).

### The invoice list total does not match the month table
With the sample, the Open column adds up to $3,725.50 (**J9**) while the month table says $3,225.50. The difference is a $500.00 deposit paid 12/20/2026 on invoice 1008, which is dated 01/05/2027: the month table subtracts it at 12/31, the invoice list does not list 1008 yet. **J10** shows that $500.00 and **J12** (Difference) should be $0.00. If J12 is not $0.00, look at the Payments Flag column.

### An aging report says much less was owed
An aging report that treats any invoice with a payment row as paid, `=IF(COUNTIF(Payments!A:A,A5)>0,0,D5)`, gave $975.50 open at 12/31/2026 on the sample in LibreOffice Calc, against $3,725.50 by payment date. It hid 1004's $1,500.00 (paid 01/08/2027) and the $1,250.00 still open on 1006. Count only payments dated through the as-of date, as in column E. For a by-age view of today's open invoices, see the [receivables aging report](https://tidytabs.blogspot.com/2026/10/how-to-build-accounts-receivable-aging.html).

## Template

[Download the .xlsx](templates/tidy-tabs-invoiced-vs-collected.xlsx)

**Months** holds the first month in **B1**, 12 month ends (rows 5 to 16) and the totals and checks in **G4:H16**. **Invoices** takes 1,000 invoices (rows 5 to 1004) with Paid by the as-of date, Open and Status, plus a summary in **I4:J16**. **Payments** takes 2,000 payments (rows 5 to 2004) with a Flag (such as Paid before invoice date or Refund or credit) and the month each one is counted in. **How to use** explains each formula. Months, Invoices and Payments print Landscape on US Letter.

Clear the yellow cells on Invoices and Payments and type your own. To split one payment across several invoices, see [applying a payment to the oldest invoices first](https://tidytabs.blogspot.com/2026/11/how-to-apply-client-payment-to-oldest.html); to see how long clients take, see [average days to get paid](https://tidytabs.blogspot.com/2026/10/how-to-calculate-average-days-to-get.html).

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
