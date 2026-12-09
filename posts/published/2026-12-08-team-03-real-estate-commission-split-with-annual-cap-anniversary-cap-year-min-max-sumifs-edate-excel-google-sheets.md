---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-real-estate-commission.html
title: How to Track a Real Estate Commission Split With an Annual Cap in Excel and Google Sheets
labels: excel-formulas, small-business, sales
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with a closing on the anniversary and the day before, a deal landing exactly on the cap, two closings on one day, a 01/01 cap year, a 20% split with no fee, rows out of order, a commission typed as 3, a closing before the cap year start, a sale price typed as text, an earlier start year, the start date typed as text, 200 full rows and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Track a real estate commission split with an annual cap in Excel and Google Sheets. Anniversary cap years, left to cap and agent net. Free template.
image_prompts: A real estate agent's car passenger seat with a folded for sale yard sign, a ring of house keys with colored tags, and a closing folder with a commission check stub peeking out, late afternoon light through the windshield, no people, all writing blurred and unreadable, no logos
image_alt: Folded yard sign, tagged house keys and a closing folder on a car seat
threads: $1,963.75, not $2,685.00.\nThat is what the deal crossing a $16,000.00 cap should pay at a 30% split.\nMIN of the full split and MAX(0, cap minus paid so far) stops the share at the cap. The next three deals pay $0.00.
---
Give each closing its cap year with `=EDATE($B$3,12*INT(DATEDIF($B$3,A7,"m")/12))`, add up the brokerage shares already paid in that cap year with SUMIFS, and charge `=MIN(ROUND(E7*$B$1,2),MAX(0,$B$2-G7))` so the share stops at the cap (F7, G7 and H7). In the sample, a 30% split with a $16,000.00 cap that starts each 03/01 charges the deal that crosses the cap $1,963.75 instead of $2,685.00, and the next three deals $0.00.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only EDATE, DATEDIF, INT, SUMIFS, MIN, MAX, ROUND and basic IF checks.

![Deals tab with ten sample closings where the brokerage share stops at the $16,000 cap](images/2026-12-08-team-03-real-estate-commission-split-with-annual-cap-anniversary-cap-year-min-max-sumifs-edate-excel-google-sheets/commission-split-annual-cap-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Deals** tab, type your terms in the yellow cells: **B1** the split to the brokerage (30%), **B2** the annual cap ($16,000.00), **B3** the date your cap year starts and **B4** a flat fee per deal that is still charged after the cap (0 if none). Your brokerage agreement decides all four; the sheet only does arithmetic.
2. For **B3**, type any past anniversary on or before your first closing, such as 03/01/2026. Use a day from 1 to 28 (see Troubleshooting for why).
3. Type one row per closing from row 7, in date order: **A** Closing date, **B** Property, **C** Sale price, **D** Commission %. Type the commission as 2.5%, not 2.5.
4. Column **E** (Gross commission) is `=ROUND(C7*D7,2)`.
5. Column **F** (Cap year starts) finds the anniversary that starts this closing's cap year. DATEDIF counts whole months since B3, INT(.../12) turns that into whole years, and EDATE moves B3 forward that many years. A closing on the anniversary day starts the new cap year. See [Microsoft's EDATE help](https://support.microsoft.com/en-us/office/edate-function-3c920eb2-6e66-44e7-a1f5-753ae47ee4f5) and [Google's DATEDIF help](https://support.google.com/docs/answer/6055612).
6. Column **G** (Paid toward cap before) is `=IF(OR(E7="",F7=""),"",SUMIFS($H$6:H6,$F$6:F6,F7))`. It adds the shares on the rows above with the same cap year start. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
7. Column **H** (Brokerage share) takes the full split or whatever is left of the cap, whichever is smaller. MAX(0,...) keeps it from going negative.
8. Columns **I:K** show the fee, the agent net (gross minus share minus fee) and the amount left to cap after this deal.
9. Read column **L** (Check) for rows that need a fix, then open the **Summary** tab for one row per cap year. **K8** shows OK when every share lands in a cap year and no row shows Check.

## Example

The sample data is fictional: one agent, 10 closings from 03/20/2026 to 04/23/2027, gross commission $114,709.50, a 30% split, a $16,000.00 cap from each 03/01 and a $195.00 fee per deal.

| Closing | Gross | 30% would be | Paid before | Brokerage share | Left to cap |
|---|---|---|---|---|---|
| 03/20/2026 | $9,725.00 | $2,917.50 | $0.00 | $2,917.50 | $13,082.50 |
| 04/28/2026 | $12,812.50 | $3,843.75 | $2,917.50 | $3,843.75 | $9,238.75 |
| 06/12/2026 | $8,250.00 | $2,475.00 | $6,761.25 | $2,475.00 | $6,763.75 |
| 07/31/2026 | $16,000.00 | $4,800.00 | $9,236.25 | $4,800.00 | $1,963.75 |
| 09/18/2026 | $8,950.00 | $2,685.00 | $14,036.25 | $1,963.75 | $0.00 |
| 11/06/2026 | $18,000.00 | $5,400.00 | $16,000.00 | $0.00 | $0.00 |
| 12/11/2026 | $8,997.00 | $2,699.10 | $16,000.00 | $0.00 | $0.00 |
| 02/19/2027 | $10,375.00 | $3,112.50 | $16,000.00 | $0.00 | $0.00 |
| 03/05/2027 | $11,700.00 | $3,510.00 | $0.00 | $3,510.00 | $12,490.00 |
| 04/23/2027 | $9,900.00 | $2,970.00 | $3,510.00 | $2,970.00 | $9,520.00 |

The 09/18/2026 deal pays only the $1,963.75 left. The 03/05/2027 closing starts the 03/01/2027 cap year, so the count restarts at $0.00.

On Summary, cap year 03/01/2026 to 02/28/2027 has 8 deals, $93,109.50 gross and $16,000.00 paid. Cap year 2 has $6,480.00 paid and $9,520.00 left. Totals: $22,480.00 to the brokerage, $1,950.00 in fees, $90,279.50 agent net.

## Troubleshooting

### The cap starts over on January 1
The cap year was taken from YEAR of the closing date. In a LibreOffice copy built that way, the cap restarted on 01/01/2027 and charged the 02/19/2027 closing $3,112.50, for a total of $25,592.50 instead of $22,480.00. For an anniversary cap year, keep the EDATE formula in column F. If your agreement counts by calendar year, type 01/01 of a past year in B3.

### The brokerage total is far too high
The split was charged on every deal with `ROUND(E7*$B$1,2)` and no cap. In the sample that comes to $34,412.85, which is $11,932.85 more than the $22,480.00 the capped split charges. Use the MIN and MAX formula in column H. The same "stop at a limit" idea shows up in [carrying over unused retainer hours](https://tidytabs.blogspot.com/2026/12/how-to-carry-over-unused-retainer-hours.html).

### A deal took the whole rest of the cap
The commission was typed as 3 instead of 3%, so the gross is 100 times too large. In a LibreOffice copy with that mistake, the row took $9,238.75, the whole rest of the cap, and column L showed "Check commission % (type 2.5%, not 2.5)". Retype it with the percent sign.

### Check says out of date order, or the closing is before B3
Paid toward cap before adds only the rows above, so the rows must be sorted by closing date; two closings on the same day count in row order, upper row first. Sort by column A. A closing before B3 gets no cap year: move B3 back a year. If F is blank on every row, B3 is text; retype it as a date.

### The cap year ends a day early after a February 29 start
With B3 on 02/29/2024, a LibreOffice copy put a 02/28/2025 closing in the old cap year and started the next one on 02/28/2025, because EDATE moves to the end of a shorter month. That is why the B3 note says to use day 1 to 28. If your anniversary is on the 29th to 31st, check with your brokerage which date to use.

## Template

[Download the .xlsx](templates/tidy-tabs-commission-cap-tracker.xlsx)

**Deals** has your terms in **B1:B4** and yellow input columns **A:D** for rows **7** to **206**, with gross, cap year start, paid before, brokerage share, fee, agent net, left to cap and Check in **E:L**. **Summary** lists up to 10 cap years in rows **5** to **14** with deals, gross, paid to the brokerage, left to cap, fees and agent net, totals in row **15** and the checks in **J5:K8**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the yellow sample rows on Deals, type your own terms in B1:B4, then add your closings. For a commission that changes by sales band instead of a cap, see [tiered sales commission](https://tidytabs.blogspot.com/2026/10/how-to-calculate-tiered-sales.html).

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
