---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-spread-project-hours-across.html
title: How to Spread Project Hours Across Workdays and Spot Overbooked Weeks in Excel and Google Sheets
labels: excel-formulas, freelancers, scheduling
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus 18 edge-case copies (start on a Saturday, due on a day off or a Sunday, one-day and one-week jobs, due before start, a job entirely inside days off, a day off listed twice, on a weekend or typed as text, dates and hours typed as text, a blank name, jobs outside the 12 weeks, a Thursday first week, a blank first week, a week booked to exactly its hours), 3 trap copies (calendar days, NETWORKDAYS without days off, no MAX(0,...)) and 200 random sets checked against a Python model; 101,200 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Spread each project's hours over its workdays, skip holidays and vacation, and flag overbooked weeks in Excel and Google Sheets. Free template.
image_prompts: A freelancer's home office wall calendar for December with colored sticky notes crowding a few weeks, a desk below holding a paper weekly planner and a highlighter, winter daylight, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Wall calendar crowded with sticky notes above an open paper weekly planner
threads: Every week looked fine. Then Christmas week came in 7.22 hours over.\nSpreading hours over calendar days hid it and put 14.26 h of work in a vacation week.\nDivide by NETWORKDAYS with your days off list and the 12/21 week shows 25.22 h booked against 18 available.
---
Divide each project's hours by `NETWORKDAYS(Start,Due,DaysOff)`, then multiply that daily share by `NETWORKDAYS(MAX(Start,WeekStart),MIN(Due,WeekStart+4),DaysOff)` for each week and compare the total with the hours you have. In the sample, the week of 12/21/2026 needs 25.22 hours against 18 available, so it is over by 7.22 hours.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Planner tab with seven fictional projects spread over twelve weeks and one week over](images/2026-12-10-team-02-spread-project-hours-over-workdays-weekly-workload-vs-capacity-overbooked-weeks-holidays-vacation-networkdays-min-max-excel-google-sheets/weekly-workload-planner-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Days off** tab, type each holiday and vacation day in the yellow column **A** from row **5**, one date per row. Column **B** (What) is optional. The list **A5:A44** is the named range **DaysOff**.
2. On the **Planner** tab, type the project hours you can work per workday in **B1** (6 in the sample).
3. Type any date in the first week you want to see in **B2**. **G4** snaps it to that week's Monday with `=IF(ISNUMBER($B$2),$B$2-WEEKDAY($B$2,2)+1,"")`, and **H4:R4** add 7 days each, so you get 12 weeks.
4. From row **5**, type one project per row: **A** Project / client, **B** Start, **C** Due, **D** Hours estimated.
5. Column **E** (Workdays) counts Monday to Friday from start to due with `NETWORKDAYS(B5,C5,DaysOff)`, skipping every date on the Days off tab. Start and due both count. See [Microsoft's NETWORKDAYS help](https://support.microsoft.com/en-us/office/networkdays-function-48e717bf-a7a3-495f-969e-5005e3eb18e7) or [Google's NETWORKDAYS help](https://support.google.com/docs/answer/3092979).
6. Column **F** (Hours per workday) is hours divided by workdays.
7. Each week cell, such as **G5**, is `=IF(OR(NOT(ISNUMBER($F5)),NOT(ISNUMBER(G$4))),"",ROUND($F5*MAX(0,NETWORKDAYS(MAX($B5,G$4),MIN($C5,G$4+4),DaysOff)),2))`. MAX and MIN clip the project to that Monday to Friday, and the outer `MAX(0,...)` keeps weeks outside the project at 0. See [Microsoft's MIN help](https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152).
8. Read rows **31** to **34** under each week: **Booked** adds the projects, **Available** is that week's workdays times **B1**, **Hours left** is the difference, and **Status** shows "Over by x.xx h", "OK" or "Off".
9. Read column **T** for rows marked Check, then the summary: **E39** weeks overbooked, **E40** hours over and **E42** OK.

The sheet does planning arithmetic only. The hour estimates and the hours you can work in a day are your own call.

## Example

The sample data is fictional: a freelancer at 6 hours a workday with seven projects and days off on 12/24, 12/25, 12/28 to 12/31/2026, 01/01/2027 and 01/18/2027 (Martin Luther King Jr. Day).

| Week of | Workdays | Booked | Available | Hours left | Status |
|---|---|---|---|---|---|
| 12/07/2026 | 5 | 27.20 | 30 | 2.80 | OK |
| 12/14/2026 | 5 | 29.54 | 30 | 0.46 | OK |
| 12/21/2026 | 3 | 25.22 | 18 | -7.22 | Over by 7.22 h |
| 12/28/2026 | 0 | 0.00 | 0 | 0.00 | Off |
| 01/04/2027 | 5 | 23.66 | 30 | 6.34 | OK |
| 01/11/2027 | 5 | 20.41 | 30 | 9.59 | OK |
| 01/18/2027 | 4 | 16.32 | 24 | 7.68 | OK |

The 12/21 week has 3 workdays, so it holds 18 hours. Four projects land there: 4.80 h of the annual report layout, 6.92 h of grant edits, 7.50 h of the January newsletter and 6.00 h of the logo refresh, 25.22 h in all.

The weeks from 01/25 to 02/22/2027 are all OK and left out here.

Totals: 197.00 h in the project list, 197.03 h booked across the 12 weeks, 312 h available. **E39** shows 1 week overbooked and **E40** shows 7.22 h over.

## Troubleshooting

### Every week looks fine, but you are behind by Christmas
The hours were spread over calendar days with no days off. In a LibreOffice copy built that way, the 12/21 week showed 22.19 h against 30 and 14.26 h of work landed in the vacation week of 12/28, so no week was over. Use NETWORKDAYS with the DaysOff list. A copy that used NETWORKDAYS but left out DaysOff did the same thing: 24.07 h against 30 and 13.27 h in the 12/28 week. To turn daily capacity into finish dates instead, see [how to estimate when each order will be finished](https://tidytabs.blogspot.com/2026/11/how-to-estimate-when-each-order-will-be.html).

### The Booked row shows negative hours and Status says OK
The `MAX(0,...)` around the overlap count is missing. For a week outside the project, the overlap end comes before its start, so NETWORKDAYS returns a negative count. In a LibreOffice copy without it, the bakery job showed -8.00 h in the 12/14 week and the 12 weeks totaled -2,235.54 h. The same MAX and MIN overlap splits a booking by month in [how to split a date range across months](https://tidytabs.blogspot.com/2026/11/how-to-split-date-range-across-months.html).

### A row says "Check: no workdays from start to due (weekend or days off)"
Every day from start to due is a weekend or a day off, such as a job from 12/28 to 12/31/2026. Move the due date or take a date off the list.

### A project's weeks add to 36.03 h instead of 36
Each week cell is rounded to 0.01 h. The Q1 social posts job has 39 workdays at 0.92 h a day, so its weeks add to 36.03, and column **T** shows "Note: weeks add to 36.03 h (0.01 rounding)". The note is information only.

### A day off is not skipped
The date was typed as text, such as "02/15/2027". Days off column **D** shows "Check: day off must be a date". In LibreOffice, NETWORKDAYS ignored the text and the 02/15 week stayed at 30 h; behavior in Excel and Google Sheets was not checked. Retype it as a date.

## Template

[Download the .xlsx](templates/tidy-tabs-weekly-workload-planner.xlsx)

**Planner** has the hours per workday and first week in **B1:B2**, yellow input columns **A:D** for 25 projects in rows **5** to **29**, Workdays and Hours per workday in **E:F**, 12 week columns in **G:R**, a total in **S** and Check in **T**. Rows **31** to **34** hold Booked, Available, Hours left and Status, and the summary is in **A36:E42**. **Days off** takes up to 40 dates in **A5:A44** with a weekday and Check column. Yellow cells are for typing; gray cells hold formulas.

Weekends are Saturday and Sunday. NETWORKDAYS.INTL (for a four-day week) is mentioned on How to use but not used or tested.

Delete the yellow sample rows, then type your own.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
