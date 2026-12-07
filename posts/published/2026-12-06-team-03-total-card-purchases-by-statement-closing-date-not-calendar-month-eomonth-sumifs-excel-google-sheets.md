---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-total-card-purchases-by.html
title: How to Total Card Purchases by Statement Closing Date in Excel and Google Sheets
labels: excel-formulas, small-business, formulas
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies without INT, with closing day 30 and the shorter DATE(YEAR(A5),MONTH(A5)+1,30) formula, with bad closing days, text dates and amounts and a refund, and every day from 01/01/2026 to 12/31/2028 for closing days 1, 15, 25, 28, 29, 30 and 31 against an independent model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Total card purchases by statement closing date in Excel and Google Sheets, not calendar month, with a fix for closing days past the 28th.
image_prompts: A home office desk with two folded credit card statements, a plain payment card lying face down on a small pile of shop receipts, and a desk calendar with one late-month date circled, soft daylight, all printed text and numbers blurred and unreadable, no logos
image_alt: Folded card statements and a face-down payment card on a pile of receipts
threads: Your monthly card totals never match the statement?\nA card that closes on the 25th runs from the 26th to the 25th, not the 1st to the 31st.\nIn the sample, the 12/25 statement is $237.44 while the calendar month says $336.44. Total by closing date instead.
---
With your closing day in B1, give each purchase its statement closing date with `=IF(INT(A5)<=DATE(YEAR(A5),MONTH(A5),MIN($B$1,DAY(EOMONTH(A5,0)))),DATE(YEAR(A5),MONTH(A5),MIN($B$1,DAY(EOMONTH(A5,0)))),DATE(YEAR(EOMONTH(A5,1)),MONTH(EOMONTH(A5,1)),MIN($B$1,DAY(EOMONTH(A5,1)))))` and total each statement with SUMIFS on that column. With a closing day of 25, the sample's 12/25/2026 statement totals $237.44, not the $336.44 a calendar-month total gives.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only IF, INT, DATE, YEAR, MONTH, DAY, MIN, EOMONTH, SUMIFS, COUNTIFS and COUNTIF.

![Statement rows with cycle start, closing date, purchase count, total and calendar-month comparison](images/2026-12-06-team-03-total-card-purchases-by-statement-closing-date-not-calendar-month-eomonth-sumifs-excel-google-sheets/card-statement-cycle-totals-template.png) *Statements tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Purchases** tab, type your closing day in **B1**, a whole number from 1 to 31. The sample uses 25. Your card statement shows this day, and the issuer's statement is what counts; the sheet only groups your own list.
2. Check **B2**. It says OK for a whole day from 1 to 31, and "Check: a whole day, 1 to 31" for anything else.
3. Paste your card export into **A5:C504**: posted date, description, amount. A date with a time is fine. Use the same date column every month, posted or transaction date, whichever your export has.
4. Column **D** (Statement closing date) holds the formula above, wrapped so it stays blank until B2 says OK and A holds a real date. In words: a purchase gets the closing date in its own month, or the next month's closing date if it comes after that day. A purchase on the closing day stays on that statement.
5. `MIN($B$1,DAY(EOMONTH(A5,0)))` keeps a closing day of 29, 30 or 31 inside short months. EOMONTH returns the last day of the month, so a closing day of 30 becomes 02/28/2027 in February. See [Microsoft's EOMONTH help](https://support.microsoft.com/en-us/office/eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628).
6. `INT(A5)` drops the time from a date like 12/25/2026 8:15 PM, so that charge stays on the 12/25/2026 statement.
7. On the **Statements** tab, type any date in the month of your first statement in **B1** (the sample uses 11/01/2026). **B2** copies the closing day from Purchases.
8. Rows **5** to **16** list 12 statements. **C** is the closing date, and **B** (Cycle start) is the previous closing date plus 1 day.
9. Column **E** totals each statement: `=IF(C6="","",SUMIFS(Purchases!$C$5:$C$504,Purchases!$D$5:$D$504,C6))`. Column **D** counts its purchases with COUNTIFS on the same range. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) and [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
10. Column **F** adds the calendar month of the closing date instead, for comparison only.
11. Read the summary in **I5:I9**. I9 says OK when every dated purchase lands on one of the 12 statements.

## Example

The sample data is fictional: a photographer's card export with 10 purchases and a closing day of 25.

| Posted date | Description | Amount | Statement closing date |
|---|---|---|---|
| 11/24/2026 | Backdrop paper | $64.00 | 11/25/2026 |
| 11/25/2026 | Lens rental | $95.00 | 11/25/2026 |
| 11/26/2026 | Cloud storage | $9.99 | 12/25/2026 |
| 12/03/2026 | Print lab | $142.50 | 12/25/2026 |
| 12/18/2026 | Gas | $48.20 | 12/25/2026 |
| 12/25/2026 8:15 PM | Props | $36.75 | 12/25/2026 |
| 12/26/2026 | Software | $29.99 | 01/25/2027 |
| 12/30/2026 | Memory cards | $79.00 | 01/25/2027 |
| 01/05/2027 | Parking | $12.00 | 01/25/2027 |
| 01/26/2027 | Client coffee | $18.40 | 02/25/2027 |

On the Statements tab, the first three statements compare like this:

| Cycle start | Closing date | Purchases | Statement total | Calendar month |
|---|---|---|---|---|
| 10/26/2026 | 11/25/2026 | 2 | $159.00 | $168.99 |
| 11/26/2026 | 12/25/2026 | 4 | $237.44 | $336.44 |
| 12/26/2026 | 01/25/2027 | 3 | $120.99 | $30.40 |

The 02/25/2027 statement holds one purchase, $18.40. The 12 statements add up to $535.83 in I5, the same as all dated purchases in I6, so I9 shows OK.

The December numbers differ because the 12/25/2026 statement includes the 11/26 cloud storage charge and leaves out the 12/26 software and 12/30 memory cards.

## Troubleshooting

### My monthly totals never match the statement
You are adding by calendar month. A statement that closes on the 25th runs from the 26th of one month to the 25th of the next, so total by column D, the closing date, not by the month of the purchase. If the statement total still differs, compare line by line, as in [reconciling a check register with the bank statement](https://tidytabs.blogspot.com/2026/12/how-to-reconcile-your-check-register.html).

### A purchase on the closing day lands on the next statement
The date carries a time. In a LibreOffice copy without INT, the 12/25/2026 8:15 PM charge moved to 01/25/2027, and the 12/25 total dropped to $200.69. Keep `INT(A5)` in the comparison so only the date counts.

### A closing day of 30 gives a date in March
The shorter formula `DATE(YEAR(A5),MONTH(A5)+1,30)` rolls past the end of February. In LibreOffice it gave 03/02/2027 for a 01/31/2027 purchase. The template's MIN and EOMONTH version gives 02/28/2027, and 02/29/2028 in a leap year.

### Column D is blank and E says Check closing day (B1)
B1 is not a whole number from 1 to 31. Blank, 0, 32, "25th" and 25.5 all fail. Type the plain day number, such as 25.

### I9 says Check: change B1 or add rows
Some dated purchases fall outside the 12 statements, and I7 counts them. Set Statements B1 to the month of your earliest statement, or start a second copy for the following year. Rows marked Check date or Check amount in Purchases E are not counted either; I8 shows how many.

## Template

[Download the .xlsx](templates/tidy-tabs-card-statement-cycle.xlsx)

**Purchases** holds the closing day in **B1** with its check in **B2**, and purchase rows **5** to **504** with the Statement closing date in **D** and a Check column in **E**. **Statements** holds the first month in **B1**, 12 statements in rows **5** to **16** with cycle start, closing date, purchase count, statement total and the calendar-month comparison, and the summary in **I5:I9**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas. A refund can go in as a negative amount.

Delete the sample rows in Purchases A5:C14, then paste your own export.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
