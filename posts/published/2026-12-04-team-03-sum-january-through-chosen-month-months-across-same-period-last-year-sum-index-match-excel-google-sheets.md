---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-sum-january-through-chosen-month.html
title: How to Sum January Through a Chosen Month in Excel and Google Sheets
labels: excel-formulas, sales-reports, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 280 workbooks and 34,720 cell comparisons, 0 mismatches, 0 error values, plus the sample, the SUMIF "<=" trap copy and the edge cases described in the post. Not opened in Excel or Google Sheets. The SUMIF "<="&"Sep" totals, the "Sept" Check month result and the MATCH wildcard results were seen in LibreOffice Calc only.
search_description: Sum January through any month you pick in Excel and Google Sheets with SUM and INDEX MATCH, and compare it to the same months last year.
image_prompts: A gift and candle shop's back counter with a stack of monthly paper sales reports fanned out, a small row of jarred candles and a desk calculator with a paper tape curling off it, realistic photo, no screens, no readable text, no logos
image_alt: Fanned monthly sales reports beside jarred candles and a calculator with curling paper tape
threads: $33,710 vs $31,300, January through September, up 7.7%.\nPick the month in B1 and the end of the range moves with it:\n=SUM($B5:INDEX($B5:$M5,MATCH(TRIM($B$1),$B$4:$M$4,0)))\nSUMIF with "<="&"Sep" compares month names alphabetically, so it adds the whole year.
---
Pick the month in **B1** and sum from January through it with `=SUM($B5:INDEX($B5:$M5,MATCH(TRIM($B$1),$B$4:$M$4,0)))`, so the end of the range moves when you change the month. Copy the formula to last year's row to compare the same months, for example $33,710.00 through Sep against $31,300.00, up 7.7%.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (280 workbooks, 34,720 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post. The formulas use SUM, INDEX, MATCH, TRIM and IFERROR, which are documented for both apps: [INDEX from Microsoft](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd), [INDEX from Google](https://support.google.com/docs/answer/3098242).

![Monthly sales for two years with January to September shaded and totals compared](images/2026-12-04-team-03-sum-january-through-chosen-month-months-across-same-period-last-year-sum-index-match-excel-google-sheets/sum-january-through-chosen-month-template.png) *Months tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

1. Put the months across row 4 as text: **Jan** in **B4** through **Dec** in **M4**. Keep the 12 month columns together and in order.
2. Type one line per row from row 5 down: a name in **A**, amounts in **B:M**. In the template, mark each line **This year** or **Last year** in column **Q**.
3. Type the last month you want in **B1**. The template has a Jan to Dec dropdown there; a typed "sep" or " Sep " works too, because TRIM drops the spaces and MATCH ignored case in LibreOffice.
4. In **N5**, type `=IFERROR(SUM($B5:INDEX($B5:$M5,MATCH(TRIM($B$1),$B$4:$M$4,0))),"Check month")`. MATCH finds the month's position (Sep is 9), INDEX returns that cell (J5), and `$B5:J5` becomes the range SUM adds. See the [MATCH help from Microsoft](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a) and [Google](https://support.google.com/docs/answer/3093378).
5. Fill **N5** down. Every row, last year's included, now stops at the same month.
6. Compare: this year minus last year for the dollar change, and `=(N5-N6)/N6` for the percent. Leave the percent blank when last year is 0; the template does that for you.
7. Read **CHECK** in **R3**. It says OK when the month was found, no line shows Check, the line sums match the total rows, and at least one line is marked each year.

`=SUM(OFFSET(B5,0,0,1,MATCH(...)))` gave the same answers in LibreOffice, but OFFSET is volatile, per [Microsoft's OFFSET help](https://support.microsoft.com/en-us/office/offset-function-c8de19ae-dd79-4b9b-a14e-b4d906d11b66), so the template uses INDEX.

Your year starts mid-year? This sheet assumes January to December; see [fiscal year and quarter from a date](https://tidytabs.blogspot.com/2026/11/how-to-get-fiscal-year-and-quarter-from.html). Keeping a dated sales log instead of a months-across grid? Use [year-to-date sales with SUMIFS](https://tidytabs.blogspot.com/2026/10/how-to-calculate-year-to-date-sales-in.html), or build the grid with [this year vs last year by month](https://tidytabs.blogspot.com/2026/10/how-to-compare-this-years-sales-to-last.html).

## Example

The numbers are fictional: a small gift and candle shop, with December 2026 not entered yet.

| Line | Jan | Feb | Mar | Apr | May | Jun | Jul | Aug | Sep | Oct | Nov | Dec |
|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 2026 sales | $3,200.00 | $2,850.00 | $3,410.00 | $3,900.00 | $4,120.00 | $4,480.00 | $4,010.00 | $3,760.00 | $3,980.00 | $4,620.00 | $6,850.00 | |
| 2025 sales | $2,900.00 | $2,700.00 | $3,100.00 | $3,550.00 | $3,800.00 | $4,050.00 | $3,900.00 | $3,600.00 | $3,700.00 | $4,300.00 | $6,200.00 | $8,900.00 |

Changing only **B1** gives:

| Through | 2026 | 2025 same months | Change | Change % |
|---|---|---|---|---|
| Jan | $3,200.00 | $2,900.00 | $300.00 | 10.3% |
| Mar | $9,460.00 | $8,700.00 | $760.00 | 8.7% |
| Jun | $21,960.00 | $20,100.00 | $1,860.00 | 9.3% |
| Sep | $33,710.00 | $31,300.00 | $2,410.00 | 7.7% |
| Nov | $45,180.00 | $41,800.00 | $3,380.00 | 8.1% |
| Dec | $45,180.00 | $50,700.00 | -$5,520.00 | -10.9% |

The Dec line is down only because December 2026 is still blank. The 2026 row says "Not entered yet: 1 blank" so you can see why.

Two shortcuts give wrong answers. In a LibreOffice copy of the sample:

| Formula, through Sep | 2026 | 2025 | Change % |
|---|---|---|---|
| `=SUMIF(B4:M4,"<="&"Sep",B5:M5)` | $45,180.00 | $50,700.00 | -10.9% |
| This year to date vs all of last year | $33,710.00 | $50,700.00 | -33.5% |
| Template | $33,710.00 | $31,300.00 | 7.7% |

SUMIF compares month names as text, alphabetically, and every month name sorts at or before "Sep", so it added the whole year. With "Mar" it added Apr, Aug, Dec, Feb, Jan, Jul, Jun and Mar ($25,610.00 for 2026). A typed `=SUM(B5:J5)` is right only while Sep is the month you want; it stayed at $33,710.00 with Mar, Nov or Dec picked.

## Troubleshooting

### N shows Check month
**B1** holds something that is not one of the 12 headers, such as "Sept", "September", the number 9, or nothing. Pick from the dropdown or type the three-letter month.

### B1 says S* or J?n and the total still looks fine
Microsoft's [MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a) says match type 0 accepts wildcards in text. In LibreOffice, "S*" found Sep. The template's **B2** requires an exact month, so CHECK says Check; leave * ? and ~ out of B1.

### A line says Check: text in a month cell
A number was pasted as text, such as "3,410", or a cell holds a space. SUM skips text, so 2026 through Sep dropped to $30,300.00 in LibreOffice. Retype the amount as a number or clear the cell.

### Your month headers are real dates
Then `=SUMIF(B4:M4,"<="&DATE(2026,9,1),B5:M5)` works and gave $33,710.00 in LibreOffice. The template keeps text headers, so with date headers its header check and CHECK show Check.

### A refund line lowers the total
That is expected. Type refunds as negative amounts on a line marked This year: with -$45.00, -$120.00, -$60.00 and -$30.00 through Sep, this year became $33,455.00, up 6.9%. The refund line shows "Not entered yet: 5 blank" for its empty months, a warning only.

## Template

[Download the .xlsx](templates/tidy-tabs-sum-through-chosen-month.xlsx)

**Months** holds the Through month pick in **B1**, months included in **B2**, 20 lines in rows 5 to 24 with Jan through chosen month (**N**), Full year (**O**), Months filled in range (**P**), Compare as (**Q**) and Row check (**R**). Rows 25 and 26 total This year and Last year. The comparison block in **A28:C40** shows this year to date, last year same months, change in dollars and percent, last year's full year for reference only, and the checks. Included month headers turn gold. **How to use** explains each step. Both tabs print on US Letter.

Clear A5:M24 and Q5:Q24, then enter your own lines.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
