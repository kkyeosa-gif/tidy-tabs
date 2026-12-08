---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-add-right-year-to-month-and-day.html
title: How to Add the Right Year to Month and Day Dates in Excel and Google Sheets
labels: excel-formulas, small-business, dates, data-cleanup
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with the plain DATE(YEAR(end),month,day) formula, "12/28 COFFEE", "13/02", "12-28", a text amount, a blank date, a date cell with a time, an end date of 12/31/2026 or typed as text, and all 366 month/day pairs against 72 end dates; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Add the right year to month and day dates in Excel and Google Sheets, so December lines on a January statement stay in December. Free fixer template.
image_prompts: A small business desk with a printed card statement folded open, a yellow highlighter lying across a few lines near the top, and a flip desk calendar caught mid-turn between two months, a short stack of receipts clipped together beside it, soft winter daylight from a window, all printed text and numbers blurred and unreadable, no logos
image_alt: Folded card statement with a highlighter next to a flip desk calendar mid-turn
threads: December charges filed under next December. Lovely.\nA statement ending 01/25/2027 lists 12/28 with no year, and the end date's year alone puts it in December 2027.\nStep back one year when the date would fall after the end date, and December 2026 gets its $195.65 back.
---
Put the statement end date in B1, split each MM/DD into a month (column D) and a day (column E), and build the date in column F around `=DATE(YEAR($B$1)-(DATE(YEAR($B$1),D5,E5)>$B$1),D5,E5)`. It uses the end date's year and steps back one year when that would land after the end date. In the sample, a statement ending 01/25/2027 puts 12/26 to 12/31 in 2026, so December 2026 totals $195.65 and January 2027 totals $184.64.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only DATE, YEAR, MONTH, DAY, LEFT, MID, FIND, TRIM, VALUE, IFERROR, SUMIFS, COUNTIFS and EOMONTH.

![Statement lines with month and day dates, the added year and monthly totals](images/2026-12-07-team-03-add-the-right-year-to-month-day-dates-without-a-year-december-january-statement-lines-date-left-mid-find-excel-google-sheets/add-year-to-month-day-dates-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Lines** tab, type the statement or period end date in **B1**, such as 01/25/2027. Use the last day the statement covers, not today's date.
2. Paste the lines in **A5:C404**: **A** the date as the statement shows it (12/28, 1/3, 01/08), **B** description, **C** amount.
3. Column **D** (Month) takes the part before the slash: `=IF(TRIM(A5)="","",IF(ISNUMBER(A5),MONTH(A5),IFERROR(VALUE(LEFT(TRIM(A5),FIND("/",TRIM(A5))-1)),"")))`. TRIM removes stray spaces, so " 1/3" still works.
4. Column **E** (Day) takes up to two digits after the slash with `MID(TRIM(A5),FIND("/",TRIM(A5))+1,2)` in the same wrapper. That is why "12/28 COFFEE" still gives 28. See [Microsoft's FIND help](https://support.microsoft.com/en-us/office/find-findb-functions-c7912941-af2a-4bdf-a553-d0d89b0a0628).
5. If a cell in A is already a full date, with any year, `ISNUMBER(A5)` is TRUE and D and E use `MONTH(A5)` and `DAY(A5)`. Only the month and day are kept; the year is decided again.
6. Column **F** (Date with year) builds the date. The core is `DATE(YEAR($B$1)-(DATE(YEAR($B$1),D5,E5)>$B$1),D5,E5)`. The comparison in the middle is TRUE (1) when the date in the end date's year would fall after the end date, so 1 year is subtracted. See [Microsoft's DATE help](https://support.microsoft.com/en-us/office/date-function-e36c0c8c-4104-49da-ab83-82328b832349).
7. The full F5 cell also stays blank for a month or day that does not exist:
   `=IF(OR(NOT(ISNUMBER(D5)),NOT(ISNUMBER(E5)),NOT(ISNUMBER($B$1))),"",IF(OR(D5<1,D5>12,E5<1,E5>31,D5<>INT(D5),E5<>INT(E5)),"",IF(DAY(DATE(YEAR($B$1)-(DATE(YEAR($B$1),D5,E5)>$B$1),D5,E5))<>E5,"",DATE(YEAR($B$1)-(DATE(YEAR($B$1),D5,E5)>$B$1),D5,E5))))`
8. Read column **G** (Check). It flags the end date, a missing date, a month/day that is not real, and an amount that is not a number.
9. On the **Months** tab, rows **5** to **17** list the 13 months ending with the month of B1. **B** counts lines and **C** adds amounts with `SUMIFS` on the Date with year column between the first and the last day of each month.
10. Read **F9**. It says OK when every amount landed in a month, or "Check: $x not in a month".

## Example

The sample data is fictional: 10 lines from a statement that ends 01/25/2027.

| Date as shown | Description | Amount | Date with year | Check |
|---|---|---|---|---|
| 12/26 | Coffee shop | $42.10 | 12/26/2026 | |
| 12/28 | Office supplies | $18.75 | 12/28/2026 | |
| 12/31 | Software renewal | $64.00 | 12/31/2026 | |
| " 1/3" | Parking | $23.40 | 01/03/2027 | |
| 01/08 | Printer ink | $120.00 | 01/08/2027 | |
| 01/15 | Cloud storage | $9.99 | 01/15/2027 | |
| 01/25 | Postage | $31.25 | 01/25/2027 | |
| 12/30/2027 (date cell) | Train ticket | $55.80 | 12/30/2026 | |
| 02/29 | Typo line | $10.00 | (blank) | Check: not a real month/day |
| 12/27 | Domain renewal | $15.00 | 12/27/2026 | |

On **Months**, December 2026 shows 5 lines and $195.65, January 2027 shows 4 lines and $184.64, and every other month $0.00. **F5** is $380.29, **F6** (all amounts) is $390.29, and **F9** says "Check: $10.00 not in a month". That $10.00 is the 02/29 line, left in on purpose.

The train ticket cell already held 12/30/2027. Its month and day were kept, and the year became 2026, because 12/30/2027 is after the end date.

## Troubleshooting

### December lines show up in next December
The date uses the end date's year with no step back. In a LibreOffice copy with `=DATE(YEAR($B$1),D5,E5)`, December 2026 showed $0.00 and the December lines landed in December 2027 ($195.65), after the statement ends. Use the step-back formula. Typing the current year into DATE has the same problem: the answer depends on when you paste.

### 02/29 shows a blank date and "Check: not a real month/day"
There is no 02/29 in 2026 or 2027, so the template leaves F blank and flags the line. In LibreOffice, a plain `DATE(2027,2,29)` gave 03/01/2027 with no warning. Check the statement for the real date and retype it in A.

### A date like 13/02 or 12-28 shows Check
The month is above 12, or the date uses a dash instead of a slash. FIND looks for "/" only. In LibreOffice copies, both showed "Check: not a real month/day". Retype the date as MM/DD.

### Check amount, or Check: no date
The amount was pasted as text, such as "$12.00", or a line has an amount but no date. In a copy, "1/3" with the text amount "$12.00" still got its date, and G said "Check amount". Retype the amount as a number, or add the date from the statement.

### Every line says Check end date (B1)
B1 holds text instead of a date. In a copy with B1 as text, the Months tab stayed blank and F9 said "Check: $390.29 not in a month". Retype B1 as a date.

The statement decides which year a line belongs to. This sheet only does the date arithmetic and works for a period of up to 12 months.

## Template

[Download the .xlsx](templates/tidy-tabs-add-year-to-month-day-dates.xlsx)

**Lines** has the end date in **B1**, yellow input columns A:C for rows **5** to **404**, and Month, Day, Date with year and Check in **D:G**. **Months** has 13 months in **A5:C17** with line counts and totals, and a summary in **E4:F9**: total in these months, all amounts, the amount not in a month, lines showing Check, and OK. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the sample rows on Lines, type your end date in B1, then paste your own lines.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
