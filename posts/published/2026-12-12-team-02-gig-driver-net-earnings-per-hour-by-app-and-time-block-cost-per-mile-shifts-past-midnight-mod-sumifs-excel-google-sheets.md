---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-gig-driver-earnings-per.html
title: How to Track Gig Driver Earnings Per Hour by App in Excel and Google Sheets
labels: excel-formulas, small-business, expenses
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with 12 fictional shifts, edge-case copies (start = end, a 15.50 hour shift, miles and dates typed as text, a start time typed as text, an app not on the list, a lower case app name, a missing end time, a blank cost per mile, blocks with no 0 block, no shifts), 2 trap copies (average of shift rates, end - start without MOD) and 200 random workbooks checked against a Python model; 739,640 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Track gig driver earnings per hour by app in Excel and Google Sheets: net after your cost per mile, shifts past midnight and best hours. Free template.
image_prompts: The front seat of a parked car at night, a phone in a dashboard mount with a blurred map on the screen, an insulated food delivery bag on the passenger seat, a small paper notebook and pen in the cup holder, city lights through the windshield, no people, all writing and screen text blurred and unreadable, no logos or brand names
image_alt: Phone in a car dashboard mount beside an insulated delivery bag at night
threads: Which app actually pays you more per hour?\nAveraging each shift's rate ranked App B first at $18.05, because a 1-hour $24.30 lunch shift counted as much as a 4-hour one.\nTotal net / total hours put App A ahead at $17.62 to App B's $16.92.
---
Work out net per hour for each app as total net / total hours, where net = app pay + tips - miles x your cost per mile and hours = `=ROUND(MOD(D5-C5,1)*24,2)` so shifts past midnight count, then total them with `SUMIFS` by app and by time block. Do not average each shift's hourly rate: in the sample that ranks App B first at $18.05, while the real totals put App A ahead at $17.62 an hour to App B's $16.92.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, edge-case copies, trap copies and 200 random workbooks were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Summary tab showing net per hour for three sample apps and five time blocks](images/2026-12-12-team-02-gig-driver-net-earnings-per-hour-by-app-and-time-block-cost-per-mile-shifts-past-midnight-mod-sumifs-excel-google-sheets/gig-driver-earnings-per-hour-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

1. On **Settings**, type your own cost per mile (gas plus upkeep from your records) in **B3**. It is not the IRS standard mileage rate; the sheet makes no tax or deduction judgment.
2. In **A7:B12**, type each time block's start hour (0-23, smallest first) and name: 0 Late night, 6 Morning, 11 Lunch, 14 Afternoon, 17 Dinner, 21 Late night. In **A15:A20**, type up to 6 app names.
3. On **Shifts**, type one row per shift per app from row **5**: date, app (dropdown), start time, end time, app pay, tips and miles in **A:G**. Type times as 9:30 PM or 21:30.
4. **H5** (Hours) is `=IF(OR(NOT(ISNUMBER(C5)),NOT(ISNUMBER(D5))),"",ROUND(MOD(D5-C5,1)*24,2))`. `MOD(...,1)` wraps a shift that ends after midnight, so 9:30 PM to 1:15 AM gives 3.75 hours. See [Microsoft's MOD help](https://support.microsoft.com/en-us/office/mod-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3).
5. Column **I** finds the time block from the start hour with `INDEX(Settings!$B$7:$B$12,MATCH(HOUR(C5),Settings!$A$7:$A$12,1))`. Match type 1 puts a 9:30 PM start in the block that starts at 21. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
6. Columns **J** to **M** show gross, mileage cost (`ROUND(N(G5)*N(Settings!$B$3),2)`), net and that shift's net per hour.
7. Read the **Summary** tab. **F5** adds net for an app with `=IF(A5="","",SUMIFS(Shifts!$L$5:$L$504,Shifts!$B$5:$B$504,A5))`, and **G5** divides it by that app's hours with `=IF(OR(A5="",N(C5)=0),"",ROUND(F5/C5,2))`. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
8. **C22** names the best app, **C23** the best time block and **C24** the lowest. **C26** says OK when no row on Shifts shows a Check.

A shift counts in the block where it starts; split it into two rows if that matters.

## Example

The sample data is fictional: 12 shifts from 12/01/2026 to 12/07/2026 on App A, App B and App C at $0.30 a mile. Nothing here describes any real platform's pay.

| Date | App | Shift | Net | Hours | Block | Net per hour |
|---|---|---|---|---|---|---|
| 12/01/2026 | App A | 11:00 AM-1:30 PM | $42.90 | 2.50 | Lunch | $17.16 |
| 12/01/2026 | App B | 5:00 PM-8:30 PM | $71.20 | 3.50 | Dinner | $20.34 |
| 12/02/2026 | App A | 5:30 PM-9:00 PM | $64.60 | 3.50 | Dinner | $18.46 |
| 12/03/2026 | App C | 10:00 AM-2:00 PM | $62.40 | 4.00 | Morning | $15.60 |
| 12/03/2026 | App B | 9:30 PM-1:15 AM | $44.00 | 3.75 | Late night | $11.73 |
| 12/04/2026 | App A | 11:30 AM-2:00 PM | $36.90 | 2.50 | Lunch | $14.76 |
| 12/04/2026 | App B | 5:00 PM-9:00 PM | $83.70 | 4.00 | Dinner | $20.93 |
| 12/05/2026 | App A | 4:30 PM-5:15 PM | $11.40 | 0.75 | Afternoon | $15.20 |
| 12/05/2026 | App B | 10:00 PM-2:00 AM | $51.80 | 4.00 | Late night | $12.95 |
| 12/06/2026 | App C | 9:00 AM-1:00 PM | $61.00 | 4.00 | Morning | $15.25 |
| 12/06/2026 | App A | 5:00 PM-8:00 PM | $60.10 | 3.00 | Dinner | $20.03 |
| 12/07/2026 | App B | 11:00 AM-12:00 PM | $24.30 | 1.00 | Lunch | $24.30 |

All shifts: 36.50 hours, 354 miles, gross $720.50, mileage cost $106.20 and net $614.30, which is $16.83 an hour.

| App | Shifts | Hours | Net | Net per hour |
|---|---|---|---|---|
| App A | 5 | 12.25 | $215.90 | $17.62 |
| App B | 5 | 16.25 | $275.00 | $16.92 |
| App C | 2 | 8.00 | $123.40 | $15.43 |

By block, Dinner pays $19.97 an hour (14.00 hours), Lunch $17.35, Morning $15.43, Afternoon $15.20 and Late night $12.36 (7.75 hours). **C22** shows App A.

The trap: a scratch copy that averaged column **M** with `AVERAGEIF` ranked App B first at $18.05 and App A at $17.12, because App B's 1-hour $24.30 lunch shift counted as much as a 4-hour shift. All shifts came to $17.23 instead of $16.83.

## Troubleshooting

### The ranking of apps flips when you check it by hand
You averaged the per-shift rates, so short shifts weigh as much as long ones. Divide total net by total hours, as Summary column **G** does.

### Hours are negative for late shifts
The hours formula is end - start without `MOD`. In a scratch copy, `(D-C)*24` gave -20.25 hours for 9:30 PM to 1:15 AM and pushed App B to -31.75 hours. Keep `MOD` in **H5**. More in [how to calculate hours worked past midnight](https://tidytabs.blogspot.com/2026/10/how-to-calculate-hours-worked-past.html).

### A row says "Check: times typed as text (use 9:30 PM or 21:30)"
The start or end time is text, often from a paste. The row is left out of every total; retype it.

### Net per hour equals gross per hour
**Settings!B3** is blank, so mileage cost is $0.00. In an edge copy the sample showed $19.74 an hour instead of $16.83, and **C26** said "Check: type your cost per mile on Settings".

## Template

[Download the .xlsx](templates/tidy-tabs-gig-driver-earnings-per-hour.xlsx)

**Settings** holds your cost per mile, six time blocks and up to six apps. **Shifts** has 500 rows (**5** to **504**): yellow inputs in **A:G**, gray formulas in **H:M** and a Check in **N** for text times, start = end, over 14 hours, an unknown app and other typing slips.

**Summary** shows hours, net, net per hour and miles per hour by app (**A4:H11**) and by time block (**A13:H19**).

**How to use** lists the steps. For two apps at once, type one row per app with the hours split. Late tips go in the same row. To compare whole events instead of shifts, see [how to compare farmers markets and craft fairs by profit per hour](https://tidytabs.blogspot.com/2026/10/how-to-compare-farmers-markets-and.html).

Type over the yellow sample rows. Tabs print on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
