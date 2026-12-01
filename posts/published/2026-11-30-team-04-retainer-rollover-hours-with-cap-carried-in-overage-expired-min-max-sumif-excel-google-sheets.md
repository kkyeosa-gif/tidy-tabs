---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-carry-over-unused-retainer-hours.html
title: How to Carry Over Unused Retainer Hours in Excel and Google Sheets
labels: excel-formulas, freelancers, time-tracking, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 246 workbooks and 808,848 cell comparisons, 0 mismatches, plus the edge cases and wrong-formula copies described in the post. Not opened in Excel or Google Sheets. The 12/31/2026 4:30 PM entry, the 1:15 time-as-hours result and the "yes" in lower case were seen in LibreOffice Calc only.
search_description: Carry unused retainer hours into next month with a cap: carry out is MIN(cap, unused), December resets to 0, the rest expire. Free month table.
image_prompts: A bookkeeper's desk with an open hardbound ledger notebook ruled into monthly columns of handwritten hour tallies, a torn-off December desk calendar page lying on a manila client folder, and a mechanical pencil, soft window light, realistic photo, all handwriting and printing blurred and unreadable, no screens, no logos
image_alt: Notebook of monthly hour tallies beside a torn December calendar page on a client folder
threads: 9.25 hours expire on 12/31 on a made-up 10-hour retainer.\nCarry out is MIN(cap, unused), and one IF sets December to 0 when the year-end reset is on.\nSeptember left 8.00 hours unused: 5.00 carried into October, 3.00 expired.
---
Each month's carried-in hours are the smaller of your cap and last month's unused hours: for the first month row, carry out is `=IF(AND($B$3="Yes",MONTH(A10)=12),0,MIN($B$2,G10))`, where unused is `=MAX(0,ROUND(D10-E10,2))`, and anything over the cap expires. With 10 hours a month and a 5-hour cap on a made-up bookkeeper's retainer, September's 8.00 unused hours carry 5.00 into October and 3.00 expire.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (246 workbooks, 808,848 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post.

![Monthly table of included, carried-in, used, unused and expired hours from July to December 2026](images/2026-11-30-team-04-retainer-rollover-hours-with-cap-carried-in-overage-expired-min-max-sumif-excel-google-sheets/retainer-rollover-hours-template.png) *Months tab of a made-up bookkeeper's 10-hour monthly retainer with a 5-hour rollover cap and a year-end reset: 3.00 hours expire in September, August bills a 0.50-hour overage ($42.50), and 9.25 hours expire in December. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

The sheet models one rule: unused hours carry into the next month up to a cap, and carried hours are pooled with the new month's hours (neither is used first). The terms are your own agreement; the sheet does the arithmetic and does not interpret contracts. The steps are the same in Excel and Google Sheets.

1. On the **Months** tab, type your terms in the yellow cells: **B1** included hours per month, **B2** the most hours that roll over (0 means no rollover), **B3** reset at year end (Yes or No), **B4** opening carry (blank is 0), **B5** overage rate in $/hour (blank shows hours only), **B6** the first month and **B7** how many months to show (1 to 24).
2. On the **Log** tab, type one row per work session from row 5: date in **A** (a time is fine), hours in **B** and the task in **C**, in any order. Type hours as decimals with up to 2 places: 1.25, not 1:15.
3. Column **D** on the Log turns each date into a month key, the 1st of its month: `=DATE(YEAR(A5),MONTH(A5),1)` at its core. Column **E** shows OK or a Check reason.
4. Back on **Months**, column **A** lists one month per row from row 10. Column **E** (Used) adds up the hours for that month key: `=SUMIF(Log!$D$5:$D$1004,A10,Log!$B$5:$B$1004)`, wrapped in ROUND to 2 places. See the SUMIF help from [Microsoft](https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b) or [Google](https://support.google.com/docs/answer/3093583).
5. Column **C** (Carried in) takes **B4** in the first month and the row above's carry out after that (`=H10` in row 11). Column **D** (Available) is included plus carried in.
6. Column **F** (Overage) is `=MAX(0,ROUND(E10-D10,2))` and column **G** (Unused) is `=MAX(0,ROUND(D10-E10,2))`. Only one of the two can be above 0, so an overage month carries nothing.
7. Column **H** (Carry out) is `=IF(AND($B$3="Yes",MONTH(A10)=12),0,MIN($B$2,G10))`. MIN keeps the carry at or under the cap, and the IF sets December to 0 when the reset is on. See the MIN help from [Microsoft](https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152) or [Google](https://support.google.com/docs/answer/3094017).
8. Column **I** (Expired) is `=ROUND(G10-H10,2)`: unused hours that did not carry. Column **J** is overage times **B5**, and column **K** says what happened that month.
9. Read the totals in **N13:N19** and the hours balance in **N20**: included + opening carry - (used - overage) - expired - final carry. It should be 0.00.
10. Read **CHECK** in **N25**. It says OK when the settings are valid, the balance is 0.00, no Log row shows Check, no OK row falls outside the months shown and nothing is typed below row 1004.

The CHECK proves every hour is accounted for as used, expired or carried. It does not prove the carry rule matches your agreement: in LibreOffice copies with the cap or the December IF removed, the balance stayed 0.00 and CHECK still said OK. Compare the Carry out column with your terms yourself.

Not modeled: rolled hours that expire after one month, using rolled hours first, a contract year that does not end in December, and a cap on the total balance.

Related: [prepaid retainer hours remaining for each client](https://tidytabs.blogspot.com/2026/10/how-to-track-prepaid-retainer-hours.html), [unbilled hours by client](https://tidytabs.blogspot.com/2026/11/how-to-total-unbilled-hours-by-client.html) and [a running total that restarts each month](https://tidytabs.blogspot.com/2026/11/how-to-make-running-total-that-restarts.html).

## Example

The client and hours are made up: a bookkeeping retainer with 10 included hours a month, a 5-hour cap, the year-end reset on, no opening carry and overage at $85.00/hour, shown from 07/2026 for 6 months. The Log has 10 sessions, including a year-end call on 12/31/2026 at 4:30 PM typed after the 12/09/2026 row.

| Month | Available | Used | Overage | Unused | Carry out | Expired | Overage to bill |
|---|---|---|---|---|---|---|---|
| Jul 2026 | 10.00 | 6.50 | 0.00 | 3.50 | 3.50 | 0.00 | $0.00 |
| Aug 2026 | 13.50 | 14.00 | 0.50 | 0.00 | 0.00 | 0.00 | $42.50 |
| Sep 2026 | 10.00 | 2.00 | 0.00 | 8.00 | 5.00 | 3.00 | $0.00 |
| Oct 2026 | 15.00 | 12.25 | 0.00 | 2.75 | 2.75 | 0.00 | $0.00 |
| Nov 2026 | 12.75 | 9.50 | 0.00 | 3.25 | 3.25 | 0.00 | $0.00 |
| Dec 2026 | 13.25 | 4.00 | 0.00 | 9.25 | 0.00 | 9.25 | $0.00 |

August used 14.00 of 13.50 available, so 0.50 hours are overage ($42.50 at $85.00/hour) and nothing carries into September. September left 8.00 unused: the cap carries 5.00 and 3.00 expire. December had 13.25 available and 4.00 used (2.50 on 12/09 plus 1.50 on 12/31 at 4:30 PM), so with the reset on, all 9.25 unused hours expire.

Totals: 60.00 included, 48.25 used, 0.50 overage, 12.25 expired (3.00 + 9.25), 0.00 carried past December, hours balance 0.00 and CHECK OK.

With **B3** set to No and **B7** at 7, December's 9.25 unused hours carry 5.00 into January 2027, 4.25 expire and January has 15.00 available. With the reset on, January starts at 10.00.

## Troubleshooting

### December's used hours come up short
If you total each month on a date window that ends on the month-end date, such as `"<="&EOMONTH(A15,0)`, an entry with a time on the last day falls outside it. In a LibreOffice copy of the sample, that gave December 2.50 used instead of 4.00 and 10.75 expired instead of 9.25, while CHECK still said OK. The month key from DATE(YEAR, MONTH, 1) puts the 4:30 PM entry in December.

### September carried 8.00 hours, not 5.00
The carry out formula lost its cap (`=G10` in place of `MIN($B$2,G10)`). In LibreOffice, the sample then showed October with 18.00 available instead of 15.00 and December with 12.25 expired instead of 9.25. The hours balance stays 0.00 with either rule, so check the formula against your terms.

### A Log row says "Check: over 2 decimals"
Hours typed as a time, such as 1:15, are a time of day, not 1.25 hours. In LibreOffice Calc, an earlier version of the template counted 1:15 as 0.05 hours; the template now flags it and leaves it out. Type 1.25. A time that happens to be a 2-decimal number (3:36 is 0.15 of a day) is not caught, and eighth-hours such as 0.125 also show this Check.

### A Log row says "Check: hours are text"
The hours were typed or pasted as text, such as "2.5". The row is not counted, **N21** counts it and CHECK says Check until you retype the number.

### CHECK says Check and every Log row is OK
Some OK rows fall outside the months shown: Log column **F** says "No: outside the months shown" and **N23** shows their hours. Move **B6** earlier or raise **B7**. **N24** above 0 means rows were typed below row 1004, which the sheet does not read.

## Template

[Download the .xlsx](templates/tidy-tabs-retainer-rollover-hours.xlsx)

**Months** holds the settings in **B1:B7**, up to 24 months in rows 10 to 33 and the totals and CHECK in **M8:N25**. **Log** takes 1,000 sessions (rows 5 to 1004) with the month key, status and an in-range column, plus a summary in **H4:I10**. **How to use** explains each formula. It prints on US Letter: Months and Log in Landscape, How to use in Portrait.

Clear Log A5:C1004, type your own terms in B1:B7 and start logging.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
