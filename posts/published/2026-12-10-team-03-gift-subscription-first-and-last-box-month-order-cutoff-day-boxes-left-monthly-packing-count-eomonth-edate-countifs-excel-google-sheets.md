---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-find-first-and-last-box-month.html
title: How to Find the First and Last Box Month for Gift Subscriptions in Excel and Google Sheets
labels: excel-formulas, small-business, dates
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with orders on the cutoff day and the day after, orders on the 31st, cutoff days 1 and 31, a chosen start month before the order month and one typed mid-month, a 1-month gift, as-of months of 11/2026, 01/2027 and 01/2028, an order date and a start month typed as text, a blank recipient, months typed as "6", 2.5 and 0, 500 filled rows, the trap (EDATE without the -1) and 200 random sets checked against a Python model; 62,273 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Find the first and last box month for prepaid gift subscriptions in Excel and Google Sheets, with an order cutoff day and a monthly packing count.
image_prompts: A small packing table with a row of kraft gift subscription boxes tied with twine, a stack of folded tissue paper and a sheet of shipping labels beside a tape dispenser, warm workshop light, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Row of kraft gift boxes tied with twine beside tissue paper and labels
threads: Last box of a prepaid gift: =EDATE(first box, months-1).\nA 3-month gift that starts in January ends in March, not April.\nDrop the -1 and the sample schedules 60 boxes for 51 paid.
---
Find the first box month with `=EOMONTH(A5,IF(DAY(A5)<=$B$1,-1,0))+1`, where B1 is your order cutoff day, and the last box month with `=EDATE(E5,C5-1)`. In the sample, a 3-month gift ordered on 12/16/2026 starts in January 2027 and ends in March 2027, and you pack 7 boxes in January.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The key functions are EOMONTH, EDATE and COUNTIFS.

![Subscriptions tab with nine fictional gift orders, first and last box months and a summary](images/2026-12-10-team-03-gift-subscription-first-and-last-box-month-order-cutoff-day-boxes-left-monthly-packing-count-eomonth-edate-countifs-excel-google-sheets/gift-subscription-box-schedule-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Subscriptions** tab, type your order cutoff day in **B1** (15 means orders on or before the 15th get that month's box) and the month you are packing in **B2** (any day in the month works, such as 12/01/2026).
2. From row **5**, type one row per gift: **A** Order date, **B** Recipient, **C** Months prepaid (3, 6, 12 or any whole number), and **D** Chosen start month only if the buyer picked one.
3. Column **E** (First box) uses `EOMONTH(A5,-1)+1` for orders on or before the cutoff day (the 1st of the order month) and `EOMONTH(A5,0)+1` for later orders (the 1st of next month). If D has a date, `DATE(YEAR(D5),MONTH(D5),1)` uses that month instead, so 02/14/2027 becomes 02/01/2027. See [Microsoft's EOMONTH help](https://support.microsoft.com/en-us/office/eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628).
4. Column **F** (Last box) is `EDATE(E5,C5-1)`. A 3-month gift that starts in January gets January, February and March, so the last box is 2 months after the first, not 3. See [Google's EDATE help](https://support.google.com/docs/answer/3092974).
5. Column **G** counts boxes sent through the as-of month with `=MAX(0,MIN(C5,(YEAR($B$2)-YEAR(E5))*12+MONTH($B$2)-MONTH(E5)+1))`, and **H** is boxes left, C minus G.
6. Column **I** shows Not started, Active, Last box this month or Ended. Column **J** shows "2 of 3" style labels for the boxes going out in the as-of month, so filtering J gives you this month's packing list.
7. Read column **K** for rows marked Check, then the summary in **M4:N13**: **N9** is boxes to pack in the as-of month, **N11** is last boxes (your renewal reminders) and **N13** shows OK when the counts add up.
8. On the **Packing** tab, type the first month to show in **B1**. Row **5** counts boxes for each of 13 months with `=COUNTIFS(Subscriptions!$E$5:$E$504,"<="&B$4,Subscriptions!$F$5:$F$504,">="&B$4)`: a gift is in that month's count when its first box is on or before the month and its last box is on or after it. Rows **6** and **7** count first boxes and last boxes. See [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842).

The cutoff day and the subscription terms are your shop's own; the sheet only does the month arithmetic.

## Example

The sample data is fictional: 9 gift orders, cutoff day 15, as-of month December 2026.

| Recipient | Order date | Months | First box | Last box | Boxes left after Dec |
|---|---|---|---|---|---|
| Ava Brooks | 10/05/2026 | 3 | Oct 2026 | Dec 2026 | 0 |
| Ben Ortiz | 11/28/2026 | 3 | Dec 2026 | Feb 2027 | 2 |
| Emma Shaw | 12/15/2026 | 3 | Dec 2026 | Feb 2027 | 2 |
| Finn Walsh | 12/16/2026 | 3 | Jan 2027 | Mar 2027 | 3 |
| Grace Lin | 12/20/2026 | 6 | Jan 2027 | Jun 2027 | 6 |
| Isla Moreno | 12/23/2026 | 3 | Feb 2027 | Apr 2027 | 3 |

Emma ordered on the cutoff day and starts in December; Finn ordered a day later and starts in January. Isla chose 02/14/2027, which becomes February. Ava's status is "Last box this month" with "3 of 3" in J. Chloe, Diego and Henry (6, 12 and 12 months) are not shown.

The summary shows 51 boxes prepaid, 7 sent, 44 left, 5 to pack in December, 1 renewal reminder and OK.

On Packing, boxes to pack from December 2026 through December 2027 are 5, 7, 8, 6, 5, 4, 3, 2, 2, 2, 2, 2, 1, which is 49 in the 13 months.

## Troubleshooting

### Every gift gets one extra box
The last box uses `=EDATE(E5,C5)` without the -1. In a LibreOffice copy built that way, the 13 months came to 57 boxes instead of 49, January showed 8 instead of 7, and 60 boxes were scheduled for 51 paid. Use `EDATE(E5,C5-1)`.

### An order on the 31st starts a month late
That is the cutoff rule working. With cutoff 15, an order on 12/31/2026 starts in January 2027 and ends in March 2027. If you take late orders for the current month, raise B1: with cutoff 31, the same order starts in December 2026 and ends in February 2027.

### A row says "Check: start month is before the order month"
The chosen start month in D is earlier than the month of the order date. In a LibreOffice copy, 11/01/2026 on a 12/20/2026 order showed this Check and N13 showed Check. A start in the order month itself only shows a Note.

### A gift has no first or last box
The order date or months were typed as text, or months is 0 or a fraction such as 2.5. Those rows show a Check and are left out of every count, so retype the date as a date and the months as a whole number. A blank recipient also shows a Check, but that row is still scheduled and counted.

## Template

[Download the .xlsx](templates/tidy-tabs-gift-subscription-box-schedule.xlsx)

**Subscriptions** has the cutoff day and as-of month in **B1:B2**, yellow input columns **A:D** for rows **5** to **504**, First box, Last box, Boxes sent, Boxes left, Status, This month's box and Check in **E:K**, and the summary in **M4:N13**. **Packing** has the first month to show in **B1**, 13 months across **B4:N4**, boxes to pack, first boxes and last boxes in rows **5** to **7**, and totals in column **O**. **How to use** explains each formula. Yellow cells are for typing; gray cells hold formulas.

Delete the yellow sample rows, then add your gift orders. Subscriptions prints about 10 US Letter pages because the formula rows run to 504, so set a print area first. If you want a churn rate from your active subscribers, see [how to calculate monthly churn rate](https://tidytabs.blogspot.com/2026/11/how-to-calculate-monthly-churn-rate-for.html).

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
