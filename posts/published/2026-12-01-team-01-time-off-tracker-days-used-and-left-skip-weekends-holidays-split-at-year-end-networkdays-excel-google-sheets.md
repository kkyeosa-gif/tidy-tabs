---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-staff-time-off-that.html
title: How to Track Staff Time Off That Crosses the New Year in Excel and Google Sheets
labels: excel-formulas, small-business, dates, scheduling
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 229 workbooks and 984,013 cell comparisons, 0 mismatches, plus the edge cases and wrong-formula copies described in the post. Not opened in Excel or Google Sheets. The negative count from the unguarded year cut and the text holiday that NETWORKDAYS skipped were seen in LibreOffice Calc only.
search_description: Count staff days off used and left per year: clamp each request to the year with MAX and MIN, then NETWORKDAYS skips weekends and holidays. Free tracker.
image_prompts: A bakery back room wall with a paper wall calendar turned to late December, a few days crossed through in marker and a sticky note bridging into the next January page, a staff time-off request slip clipped to a clipboard hanging beside it, flour sacks and a rolling rack of cooling bread trays in soft focus behind, realistic photo, no screens, no readable text, no logos
image_alt: Bakery wall calendar with late December days crossed out beside a clipped request slip
threads: 12/28 to 01/04 is one vacation and two years of time off.\nCut the dates to the year with MAX and MIN before NETWORKDAYS: 4 workdays land in 2026, 1 in 2027 with 01/01 on the holiday list.\nA request entirely in another year counts 0, thanks to one IF guard.
---
Count each request's workdays inside one year by cutting its dates to that year before NETWORKDAYS: on the Requests tab, `=IF(MAX(B5,DATE(Summary!$B$1,1,1))>MIN(C5,DATE(Summary!$B$1,12,31)),0,NETWORKDAYS(MAX(B5,DATE(Summary!$B$1,1,1)),MIN(C5,DATE(Summary!$B$1,12,31)),Holidays!$A$5:$A$104))`, where Summary **B1** holds the year. For example, a request from 12/28/2026 to 01/04/2027 counts 4 workdays in 2026 and 1 in 2027 when 01/01/2027 is on your holiday list.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (229 workbooks, 984,013 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post.

![Requests tab where a 12/28 to 01/04 vacation counts 4 days in 2026, 1 later](images/2026-12-01-team-01-time-off-tracker-days-used-and-left-skip-weekends-holidays-split-at-year-end-networkdays-excel-google-sheets/time-off-tracker-split-at-year-end-template.png) *Requests tab of a made-up bakery's 2026 time off: each request shows its workdays inside 2026, across all years and in other years, so Ana R.'s 12/28/2026 to 01/04/2027 vacation counts 4.0 days in 2026 and 1.0 in 2027, and Ben T.'s January 2027 week counts 0.0. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

The sheet counts days only. Pay, accrual, payouts, carryover and state leave rules are set by your own policy and your state, and the sheet does not model them.

1. On the **Summary** tab, type the year to count in **B1** (2026 in the sample).
2. Type each person once in **A5:A34** with their days off for that year in **B5:B34**. Halves such as 7.5 are fine.
3. On the **Holidays** tab, type your closed days in **A5:A104**, next year's included, so a request that runs into January skips them. Column **C** flags weekends and text dates.
4. On the **Requests** tab, type one row per request from row 5: employee in **A** (dropdown from the Summary list), first day off in **B**, last day off in **C**, type in **D** (Vacation, Sick or Personal) and Y in **E** for a half day on a one-day request.
5. Column **F** (header `="Days in "&Summary!$B$1`) counts the request's workdays inside the year. The full F5 also stays blank unless column **I** says OK and multiplies by 0.5 when **E** is Y. MAX and MIN cut the dates to 01/01 and 12/31 of the year, and NETWORKDAYS counts Monday to Friday minus the Holidays list. See the NETWORKDAYS help from [Microsoft](https://support.microsoft.com/en-us/office/networkdays-function-48e717bf-a7a3-495f-969e-5005e3eb18e7) or [Google](https://support.google.com/docs/answer/3092979).
6. The `IF(MAX(...)>MIN(...),0,...)` guard returns 0 when a request sits entirely in another year, where the cut start lands after the cut end.
7. Column **G** counts the whole request across all years and **H** is `=G5-F5`, the days that belong to other years. Column **I** shows OK or a Check reason; Check rows are not counted.
8. Back on **Summary**, **C5** (Used) is `=IF(A5="","",SUMIFS(Requests!$F$5:$F$1004,Requests!$A$5:$A$1004,A5))` and **D5** (Left) is the allowance minus Used. **E:G** split Used into Vacation, Sick and Personal. See the SUMIFS help from [Microsoft](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google](https://support.google.com/docs/answer/3238496).
9. Read **Status** in column **H**: OK, "All used", "Over by 1 day(s)" or a Check reason.
10. Read **CHECK** in Summary **K20**. It says OK when the year is valid, Summary and Requests totals match (**K11** is 0), no row shows Check and nothing is typed below the last row.
11. To see next year's share, change **B1** to 2027.

CHECK proves the tabs agree, not that column F is right: in LibreOffice copies with either wrong formula below, CHECK still said OK, because both sides of its total read column F.

Weekends are Saturday and Sunday. For another work week, look at NETWORKDAYS.INTL (not used here).

Related: [add business days to a date](https://tidytabs.blogspot.com/2026/10/how-to-add-business-days-to-date-in.html), [the last business day of each month](https://tidytabs.blogspot.com/2026/11/how-to-find-last-business-day-of-each.html) and [split a date range across months](https://tidytabs.blogspot.com/2026/11/how-to-split-date-range-across-months.html), which uses the same MIN and MAX cut.

## Example

The staff and dates are made up: a bakery with five people, Year 2026, closed on its own list of holidays that includes 11/26/2026, 12/25/2026 and 01/01/2027. Six of its 13 request rows:

| Employee | Start | End | Half day | Days in 2026 | Whole request | Other years |
|---|---|---|---|---|---|---|
| Ana R. | 11/23/2026 | 11/27/2026 | | 4.0 | 4.0 | 0.0 |
| Ana R. | 12/28/2026 | 01/04/2027 | | 4.0 | 5.0 | 1.0 |
| Ben T. | 12/24/2026 | 12/24/2026 | Y | 0.5 | 0.5 | 0.0 |
| Ben T. | 01/11/2027 | 01/15/2027 | | 0.0 | 5.0 | 5.0 |
| Dev P. | 07/02/2026 | 07/07/2026 | | 3.0 | 3.0 | 0.0 |
| Eva M. | 12/31/2026 | 12/31/2026 | | 1.0 | 1.0 | 0.0 |

Ana's Thanksgiving week skips 11/26. Her New Year week counts 12/28 to 12/31 in 2026, and with 01/01/2027 closed only 01/04/2027 falls in 2027. Dev's July request skips 07/03 (closed) and the weekend.

On Summary, Ana used 8.0 of 15.0 with 7.0 left, Ben used 4.5 of 10.0 and Eva used 16.0 of 15.0, so her Status says "Over by 1 day(s)". The team used 42.0 of 62.0 days and CHECK says OK. With **B1** set to 2027, Ana shows 1.0 and Ben 5.0.

## Troubleshooting

### A New Year week counts every day in December's year
Column F uses a plain `NETWORKDAYS(B5,C5,...)` with no year cut. In a LibreOffice copy of the sample, that gave Ana 9.0 instead of 8.0, Ben 9.5 instead of 4.5 (his January week counted in 2026) and the team 48.0 instead of 42.0. Changing the year changed nothing, and CHECK still said OK.

### Someone's Used total drops or goes negative
The year cut is there but the IF guard is missing. In LibreOffice, Ben's 01/11/2027 to 01/15/2027 row then showed -7 with Year 2026, and his Used fell to -2.5. CHECK still said OK, so compare your F5 with the template's.

### A closed day is still counted
The holiday was typed or pasted as text, such as "01/01/2027". Holidays column **C** shows "Check: date is text" and CHECK says Check. In LibreOffice, NETWORKDAYS skipped the text date without an error, so the day counted as a workday. Retype it as a date.

### A request shows Check and is not counted
Column **I** names the reason: two rows for the same person overlap (a copied row counts), Y on a multi-day request, End before Start, or a date with a time of day. Fix the row and it counts.

### Status says "Over by 1 day(s)" but CHECK says OK
Going over is shown in **H** and counted in **K15**, but it is not a sheet error. What happens next is your policy.

## Template

[Download the .xlsx](templates/tidy-tabs-time-off-tracker.xlsx)

**Summary** holds the year, up to 30 people (rows 5 to 34) and the totals and CHECK in **J4:K20**. **Requests** takes 1,000 rows (5 to 1004) and **Holidays** 100 (5 to 104). **How to use** explains each formula. It prints on US Letter: How to use in Portrait, the other tabs in Landscape. Replace the sample data with your own.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
