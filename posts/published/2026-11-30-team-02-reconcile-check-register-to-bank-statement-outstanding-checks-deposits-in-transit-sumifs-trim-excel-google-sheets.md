---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-reconcile-your-check-register.html
title: How to Reconcile Your Check Register With the Bank Statement in Excel and Google Sheets
labels: excel-formulas, small-business, small-business-bookkeeping
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless): template recalculated and compared with an independent Python model, 242 workbooks and 1,011,560 cell comparisons, 0 mismatches, plus the edge cases listed in the post. Not tested in Excel or Google Sheets, and no real bank statement or bank export was used. The "<>C" and COUNTIF results for "c" and "C " were seen in LibreOffice Calc only.
search_description: Mark cleared items with C, add up outstanding checks and deposits in transit with SUMIFS, and get a Difference of $0.00 against the bank statement.
image_prompts: A torn-open bank statement envelope and a small paper check register booklet open to a column of pencil check marks, lying on the wooden sales counter of a small candle shop with a few jar candles and a pencil beside them, soft daylight, realistic photo, all paper text blurred and unreadable, no screens, no logos
image_alt: Bank statement envelope and check register booklet with pencil check marks on a shop counter
threads: Statement says $2,886.10. Register says $3,221.10. Happy holidays.\nType C next to what cleared. Statement + $480.00 deposit in transit - $145.00 check 1043 = $3,221.10, Difference $0.00.\nOne catch: a mark typed "C " with a space. A bare "<>C" counted it as outstanding, $220.00 and off by -$75.00.
---
Type C next to every register item that appears on the statement, then check that the statement ending balance plus deposits in transit minus outstanding payments equals your register balance on the statement date. The template does it in two cells: Reconcile **B14** `=ROUND(B11+B12-B13,2)` is the adjusted bank balance and **B16** `=ROUND(B14-B9,2)` is the Difference, which should be $0.00. In the made-up candle shop's December, $2,886.10 on the statement plus a $480.00 market deposit still in transit minus check 1043 for $145.00 comes to $3,221.10, the register balance on 12/31/2026.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (242 workbooks, 1,011,560 cell comparisons, 0 mismatches), plus the edge cases below. No real bank statement or bank export was used. Excel and Google Sheets were not opened for this post.

![Reconcile tab with register balance and adjusted bank balance both $3,221.10, difference $0.00](images/2026-11-30-team-02-reconcile-check-register-to-bank-statement-outstanding-checks-deposits-in-transit-sumifs-trim-excel-google-sheets/check-register-bank-reconciliation-template.png) *Reconcile tab of a made-up candle shop's December register: statement ending balance $2,886.10 plus a $480.00 deposit in transit minus outstanding check 1043 for $145.00 matches the $3,221.10 register balance, so the Difference is $0.00. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

The steps are the same in Excel and Google Sheets. This is arithmetic only, not accounting advice: the sheet compares two lists of numbers and does not decide how to book a bank error or fee.

1. On the **Reconcile** tab, type the balance from your last reconciliation in **B1**, the statement end date in **B2** and the statement ending balance in **B3**. **B4** shows OK when all three are valid.
2. On the **Register** tab, from row 5, type each entry: Date in **A**, description and check number in **B**, and the amount in **C** (Payment) or **D** (Deposit), never both on one row.
3. With the statement open, type **C** in column **E** next to every item the bank shows. Leave the mark blank for anything not on the statement.
4. Read column **G** (Cleared?). The template's key, shortened, is `=IF(UPPER(TRIM(E5))="C","Cleared",IF(TRIM(E5)="","Not cleared","Check mark"))`, with row checks in front for a missing date, a missing amount, a text amount or a negative amount. TRIM and UPPER make "c" and "C " count as cleared. See the TRIM help from [Microsoft](https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9) or [Google](https://support.google.com/docs/answer/3094140).
5. Column **H** sorts each row into Cleared, Outstanding payment, Deposit in transit, or After the statement (left out).
6. On **Reconcile**, **B9** is the register balance on the end date: the opening balance plus deposits minus payments dated before `$B$2+1`.
7. **B13** adds the outstanding payments: `=SUMIFS(Register!$C$5:$C$1004,Register!$G$5:$G$1004,"Not cleared",Register!$A$5:$A$1004,"<"&$B$2+1)`, wrapped in IF and ROUND in the template. **B12** is the same formula on column **D** for deposits in transit. See the SUMIFS help from [Microsoft](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google](https://support.google.com/docs/answer/3238496).
8. Read **B16** (Difference) and **B17** (Result). **B18** gives the cleared balance a second way, and **B19** should also be $0.00.
9. Check the open-item list in **E5:I36** and **CHECK** in **B38**. CHECK is OK only when the Difference is $0.00 and no Register row shows Check.

The `"<"&$B$2+1` cut matters when a date carries a time. In a LibreOffice scratch copy with a $20.00 row at 12/31/2026 3:00 PM added, `"<="&$B$2` left that row out and gave payments to date of $1,865.50 instead of $1,885.50.

For the running Balance column in **F**, see [How to Add a Running Balance Column in Excel and Google Sheets](https://tidytabs.blogspot.com/2026/10/how-to-add-running-balance-column-in.html).

## Example

The register is made up: a candle shop's December 2026, opening balance $2,500.00, statement end 12/31/2026, statement ending balance $2,886.10.

| Row | Date | Description | Payment | Deposit | Cleared | Reconcile as |
|---|---|---|---|---|---|---|
| 5 | 12/01/2026 | Etsy payout | | $412.80 | C | Cleared |
| 6 | 12/03/2026 | Check 1041, Prairie Wax Supply | $386.40 | | C | Cleared |
| 7 | 12/05/2026 | Deposit, Saturday market cash | | $640.00 | c | Cleared |
| 8 | 12/08/2026 | Check 1042, Glass jars and lids | $512.75 | | C | Cleared |
| 9 | 12/10/2026 | Debit card, shipping labels | $96.35 | | C | Cleared |
| 10 | 12/15/2026 | Etsy payout | | $735.20 | C | Cleared |
| 11 | 12/18/2026 | Check 1043, Holiday market booth fee | $145.00 | | | Outstanding payment |
| 12 | 12/20/2026 | Check 1044, Gift boxes and tissue | $75.00 | | "C " | Cleared |
| 13 | 12/22/2026 | Shopify payout | | $318.60 | C | Cleared |
| 14 | 12/28/2026 | Check 1045, Studio rent share | $650.00 | | C | Cleared |
| 15 | 12/30/2026 | Deposit, holiday market cash | | $480.00 | | Deposit in transit |
| 16 | 01/02/2027 | Check 1046, Cotton wicks | $88.20 | | | After the statement (left out) |

The Reconcile tab result:

| Line | Cell | Amount |
|---|---|---|
| Register balance on 12/31/2026 | B9 | $3,221.10 |
| Statement ending balance | B11 | $2,886.10 |
| Plus deposits in transit | B12 | $480.00 |
| Minus outstanding payments | B13 | $145.00 |
| Adjusted bank balance | B14 | $3,221.10 |
| Difference | B16 | $0.00 |

Deposits to 12/31 come to $2,586.60 and payments to $1,865.50, so the register balance is $2,500.00 + $2,586.60 - $1,865.50 = $3,221.10. B17 reads "OK: balanced", 9 rows are cleared (including the "c" and the "C "), and check 1046 stays out of both sides because it is dated after the statement.

## Troubleshooting

### The Difference is -$75.00 and every check looks marked
Look at the marks themselves. In a LibreOffice scratch copy of the sample, `=ROUND(SUMIFS(Register!$C$5:$C$1004,Register!$E$5:$E$1004,"<>C",Register!$A$5:$A$1004,"<"&$B$2+1),2)` on the raw mark column gave $220.00 instead of $145.00: check 1044, marked "C " with a trailing space, counted as outstanding, and the Difference came to -$75.00. The lowercase "c" was treated as C there. The template's TRIM and UPPER key in column G gives $145.00 and $0.00. These are LibreOffice results only.

### A mark shows "Check mark: type C or leave blank"
The mark is something other than C, such as x, CC, the number 1 or a check mark character. In LibreOffice, TRIM did not remove a Tab or a non-breaking space after the C, so those also show Check. The row leaves both sides; in the sample, a bad mark on check 1043 made the Difference $145.00. Retype the mark as C.

### B17 says "Balanced, but 1 Register row(s) show Check"
The Difference is $0.00, but some rows were left out of both sides. Typical causes: an amount typed as text such as "145.00", a text date, or a check dated 01/02/2027 but marked C (column H shows "Check: marked C, dated after the statement"). Fix the rows that show Check in column G or H.

### The Difference equals a bank fee or interest
A $12.00 service fee on the statement but not in the register gave a Difference of -$12.00, "Off by $12.00", and B22 pointed at the register side. Add the fee as a register row dated 12/31/2026, mark it C, and the Difference goes to $0.00. B23 and B24 count rows with exactly the Difference or half of it, and B25 says whether it divides by 9; for that case see [How to Find Transposed Digits When Totals Don't Match](https://tidytabs.blogspot.com/2026/11/how-to-find-transposed-digits-when.html).

### The open-item list stops at 30
**E6:I35** lists the first 30 open items. **B36** shows how many more there are, in orange, and the totals in H36:I36 then differ from B12 and B13. The Difference and CHECK still use every row.

## Template

[Download the .xlsx](templates/tidy-tabs-bank-statement-reconciliation.xlsx)

**Register** takes 1,000 entries (rows 5 to 1004) with Date, Description, Payment, Deposit and a Cleared column with a C dropdown, plus formula columns for Balance, Cleared?, Reconcile as and Open item #. **Reconcile** holds the settings in **B1:B3**, the reconciliation in **A5:C19**, hints for a Difference that is not $0.00 in **A21:C25**, counts and CHECK in **A27:B38**, and the open-item list in **E5:I36**. **How to use** explains each step in 12 numbered lines. All three tabs print on US Letter: Register and Reconcile in Landscape, How to use in Portrait.

Yellow cells are inputs and gray cells are formulas. Open items turn orange, rows dated after the statement are gray, and Check cells turn red. For next month, type the new end date and statement balance in B2 and B3 and mark the new cleared items.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
