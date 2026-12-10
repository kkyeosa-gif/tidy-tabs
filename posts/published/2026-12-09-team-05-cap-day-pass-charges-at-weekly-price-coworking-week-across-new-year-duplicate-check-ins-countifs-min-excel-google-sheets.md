---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-cap-day-pass-charges-at-weekly.html
title: How to Cap Day-Pass Charges at a Weekly Price in Excel and Google Sheets
labels: excel-formulas, small-business, invoicing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with a first-week date that is not a Monday, two scans on one Sunday with clock times, a member name with a trailing space, a check-in outside the bill weeks, a date typed as text, a blank member, a member listed twice, 3, 4 and 7 days in one week, the two traps (counting scans, splitting the 12/28/2026 week at New Year) and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Cap day-pass charges at a weekly price in Excel and Google Sheets: Monday weeks across New Year, duplicate scans counted once. Free template.
image_prompts: A coworking space front desk with a small sign-in tablet stand, a tray of visitor key cards on lanyards, and a desk calendar turned to the last week of December beside a pine sprig, morning light, no people, all screen and calendar writing blurred and unreadable, no logos
image_alt: Front desk tray of key cards beside a December desk calendar
threads: A $90.00 weekly cap, and the New Year week still billed $100.00.\nSplitting the 12/28 week at year end gave each half its own cap.\nKey each week by its Monday with WEEKDAY(date,2), then MIN(days x day price, cap). Count duplicate scans once with COUNTIFS.
---
Give each check-in its Monday with `=IF(C5="","",C5-WEEKDAY(C5,2)+1)`, mark only the first scan of a member's day with `=IF(OR(C5="",B5=""),"",IF(COUNTIFS($B$5:B5,B5,$C$5:C5,C5)=1,1,0))`, then bill each week as MIN of days times the day price and the weekly cap (Check-ins D5, E5 and Bill C5). In the sample, a $25.00 day pass with a $90.00 weekly cap bills four members $370.00 over the Christmas and New Year weeks.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only IF, OR, NOT, ISNUMBER, INT, WEEKDAY, COUNTIFS, COUNTIF, MIN, SUM, SUMPRODUCT and LEFT.

![Bill tab with four sample members, three weekly columns and day-pass totals capped at $90](images/2026-12-09-team-05-cap-day-pass-charges-at-weekly-price-coworking-week-across-new-year-duplicate-check-ins-countifs-min-excel-google-sheets/day-pass-weekly-cap-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Check-ins** tab, type your prices in the yellow cells: **B1** the day pass price ($25.00) and **B2** the weekly cap ($90.00). Use your own price list.
2. From row **5**, type one row per check-in or door scan: **A** the date (a date with a clock time works too) and **B** the member name.
3. Column **C** (Day) is `=IF(NOT(ISNUMBER(A5)),"",INT(A5))`. INT drops the clock time, so 9:30 AM and 5:00 PM on the same date become the same day.
4. Column **D** (Week starts) is `=IF(C5="","",C5-WEEKDAY(C5,2)+1)`. WEEKDAY with type 2 counts Monday as 1 and Sunday as 7, so subtracting it and adding 1 lands on the Monday. A Sunday belongs to the week that started the Monday before. See [Microsoft's WEEKDAY help](https://support.microsoft.com/en-us/office/weekday-function-60e44483-2ed1-439f-8bd0-e404c190949a).
5. Column **E** (First check-in that day) counts how many rows so far, from row 5 down to this one, have the same member and the same day. Only the first one gets 1. A second scan gets 0, and column **F** shows "Same day again (not billed)".
6. On the **Bill** tab, type any date in the first week to bill in **B1**. **C4** snaps it to that week's Monday, and **D4:H4** add 7 days each, so you get 6 week columns.
7. Type each member once in column **A** from row **5**, spelled exactly as on Check-ins.
8. Each week cell, such as **C5**, is `=IF($A5="","",MIN(COUNTIFS('Check-ins'!$B$5:$B$1004,$A5,'Check-ins'!$D$5:$D$1004,C$4,'Check-ins'!$E$5:$E$1004,1)*'Check-ins'!$B$1,'Check-ins'!$B$2))`. COUNTIFS counts first check-ins for that member in that week, and MIN stops the charge at the cap. See [Google's COUNTIFS help](https://support.google.com/docs/answer/3256550).
9. Column **I** totals each member, and **J** flags a member listed twice. Read **M5** for the total billed and **M10** for OK.

The sheet bills a week whole, by the Monday it starts. Which invoice a week that crosses the month end goes on is your call.

## Example

The sample data is fictional: 17 check-ins for 4 members from 12/21/2026 to 01/08/2027, a $25.00 day pass and a $90.00 weekly cap. Ben scanned in twice on 12/22/2026. The three later week columns (01/11, 01/18 and 01/25/2027) are all $0.00 and left out here.

| Member | Week of 12/21/2026 | Week of 12/28/2026 | Week of 01/04/2027 | Days | Total |
|---|---|---|---|---|---|
| Ana | $0.00 | $90.00 | $0.00 | 4 | $90.00 |
| Ben | $75.00 | $0.00 | $0.00 | 3 | $75.00 |
| Cara | $0.00 | $90.00 | $0.00 | 4 | $90.00 |
| Dev | $25.00 | $0.00 | $90.00 | 5 | $115.00 |

Ana came in 12/28, 12/29, 12/30 and 01/01, so 4 days at $25.00 would be $100.00 and the cap brings it to $90.00. Cara's 4 days run from 12/29/2026 through Sunday 01/03/2027, all in the 12/28 week. Dev pays $25.00, then $90.00 for 4 January days.

M5 shows $370.00, M6 and M7 both show 16 days, and M10 shows OK.

## Troubleshooting

### A member is billed for a day twice
The bill counted scans instead of days. In a LibreOffice copy with the first check-in criterion removed, Ben's two scans on 12/22/2026 counted as 4 days, so he was billed $90.00 instead of $75.00, and the total came to $385.00 instead of $370.00. Keep the `'Check-ins'!$E$5:$E$1004,1` part of the COUNTIFS.

### The New Year week goes over the cap
The week of 12/28/2026 was cut at the year end into a December bill and a January bill, each with its own MIN. In a LibreOffice copy built that way, Ana and Cara were each billed $100.00 instead of $90.00, $390.00 in all instead of $370.00. Key each week by its Monday in column D, not by month. The same MIN idea caps a single day in [hourly rental rate with a daily maximum](https://tidytabs.blogspot.com/2026/11/how-to-charge-hourly-rental-rate-with.html).

### M10 says the days do not match
A name on Check-ins differs from the Bill tab, often by a trailing space. In a LibreOffice copy with "Ana " typed once, that row showed "Check: member not on Bill tab", was not billed, and M6 showed 17 against 19 in M7. Retype the name so it matches, or add the member to Bill column A.

### A check-in shows "Note: outside the bill weeks"
Its Monday falls before C4 or after H4, so none of the 6 week columns counts it. In a LibreOffice copy, a 03/01/2027 check-in got this note and M8 counted 1. Change **B1** on Bill to cover that week, or bill it on a later copy. If you need week numbers rather than Monday dates, see [how to get the week number from a date](https://tidytabs.blogspot.com/2026/11/how-to-get-week-number-from-date-us-and.html).

### A row says "Check: date must be a date"
The date was typed or pasted as text, such as "01/12/2027". INT and WEEKDAY need a real date, so retype it as a date.

## Template

[Download the .xlsx](templates/tidy-tabs-day-pass-weekly-cap.xlsx)

**Check-ins** has the day price and weekly cap in **B1:B2** and yellow input columns **A:B** for rows **5** to **1004**, with Day, Week starts, First check-in that day and Check in **C:F**. **Bill** has the first week in **B1**, 6 Monday week columns in **C4:H4**, up to 50 members in rows **5** to **54** with days, weekly charges, totals and a Check column, and the summary in **L5:M10**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the yellow sample rows, type your prices, list your members on Bill, then add your check-ins.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
