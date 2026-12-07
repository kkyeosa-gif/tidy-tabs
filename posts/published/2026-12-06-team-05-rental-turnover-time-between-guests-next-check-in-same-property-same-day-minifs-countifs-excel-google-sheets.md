---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-find-turnover-time-between.html
title: How to Find the Turnover Time Between Guests for Each Rental Property in Excel and Google Sheets
labels: excel-formulas, small-business, formulas
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with the next-row subtraction, MINIFS without the COUNTIFS guard, a check-out with a time, a check-out on the check-in date, a property name with a trailing space, an overlapping stay, a shuffled list and 300 random bookings compared with a Python model; every expected value matched. Not opened in Excel or Google Sheets.
search_description: Find the nights between guests at each rental property in Excel and Google Sheets with MINIFS, and flag same-day turnovers. Free template.
image_prompts: A short-term rental bedroom between guests, with a freshly stripped mattress holding a stack of clean folded white sheets and towels, a cleaning caddy of spray bottles on the floor, and a canvas bag of used linens by the doorway, bright midday light, no readable text
image_alt: Cleaning caddy and stack of fresh folded sheets on a stripped rental bed
threads: Next row minus this row works fine until you rent out more than one place.\nIn a date-sorted list it gave negative gaps on 9 of 11 rows.\nMINIFS finds the next check-in at the same property, and a 0 is a same-day turnover: 2 in the sample's 12 December bookings.
---
Find the next check-in at the same property with `=IF(COUNTIFS($A$5:$A$304,A5,$C$5:$C$304,">="&INT(D5))=0,"",MINIFS($C$5:$C$304,$A$5:$A$304,A5,$C$5:$C$304,">="&INT(D5)))`, where A is the property, C the check-in and D the check-out, then subtract with `=INT(E5)-INT(D5)` to get the nights between guests. A 0 is a same-day turnover: the sample's 12 December bookings across three properties have 2 of them.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. Per Microsoft's help page, MINIFS needs Excel 2019 or Microsoft 365; Google lists it in its Sheets function help.

![Bookings list for three rentals with next check-in, nights between guests and same-day flags](images/2026-12-06-team-05-rental-turnover-time-between-guests-next-check-in-same-property-same-day-minifs-countifs-excel-google-sheets/rental-turnover-cleaning-schedule-template.png) *Bookings tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Bookings** tab, type your property names in **J5:J14**, one per cell.
2. Type one booking per row in **A5:D304**: property (a dropdown from column J), guest or booking ID, check-in date and check-out date. The rows can be in any order and mix properties.
3. Column **E** (Next check-in) finds the earliest check-in at the same property on or after this check-out day: `=IF(OR(A5="",NOT(ISNUMBER(C5)),NOT(ISNUMBER(D5))),"",IF(INT(D5)<=INT(C5),"",IF(COUNTIFS($A$5:$A$304,A5,$C$5:$C$304,">="&INT(D5))=0,"",MINIFS($C$5:$C$304,$A$5:$A$304,A5,$C$5:$C$304,">="&INT(D5)))))`. See [Microsoft's MINIFS help](https://support.microsoft.com/en-us/office/minifs-function-6ca1ddaa-079b-4e74-80cc-72eef32e6599), [Google's MINIFS help](https://support.google.com/docs/answer/7014063) and [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842).
4. The COUNTIFS part is the guard. When a property has no later check-in, MINIFS has nothing to return, so the formula leaves E blank instead.
5. Column **F** (Nights between) subtracts: `IF(E5="","No next booking",INT(E5)-INT(D5))`, inside the same blank and date checks as E.
6. Column **G** (Turnover) says **Same-day** for 0 and **1 night** for 1. Same-day cells turn orange.
7. Column **H** (Check) flags Check dates, Check-out must be after check-in, Property not on the list (J), or Overlaps another stay at the same property.
8. Read the counts per property in **K5:L14** (bookings and same-day turnovers) and the totals in **K17:K19**: same-day turnovers, bookings with no next booking, and rows showing Check.
9. On the **Cleaning days** tab, type the first day to plan in **B1**. Each of the next 31 rows counts check-outs (cleanings), same-day turnovers and check-ins on that date.

INT drops any time typed with a date, so a check-out at 11:00 AM still matches a check-in later that day. For a booking list that may hold double bookings, see [How to Find Overlapping Dates and Double Bookings](https://tidytabs.blogspot.com/2026/10/how-to-find-overlapping-dates-and.html); for one upcoming date per item, see [How to Find the Next Date on a Schedule](https://tidytabs.blogspot.com/2026/11/how-to-find-next-date-on-schedule-in.html).

## Example

The sample data is fictional: 12 December bookings at three properties, sorted by check-in.

| Property | Booking | Check-in | Check-out | Next check-in | Nights between | Turnover |
|---|---|---|---|---|---|---|
| Downtown Loft | BK-2041 | 12/01/2026 | 12/04/2026 | 12/04/2026 | 0 | Same-day |
| Lake Cabin | BK-2042 | 12/02/2026 | 12/06/2026 | 12/11/2026 | 5 | |
| Garden Suite | BK-2043 | 12/03/2026 | 12/05/2026 | 12/08/2026 | 3 | |
| Downtown Loft | BK-2044 | 12/04/2026 | 12/07/2026 | 12/10/2026 | 3 | |
| Garden Suite | BK-2045 | 12/08/2026 | 12/12/2026 | 12/18/2026 | 6 | |
| Downtown Loft | BK-2046 | 12/10/2026 | 12/14/2026 | 12/18/2026 | 4 | |
| Lake Cabin | BK-2047 | 12/11/2026 | 12/14/2026 | 12/14/2026 | 0 | Same-day |
| Lake Cabin | BK-2048 | 12/14/2026 | 12/20/2026 | 12/23/2026 | 3 | |
| Garden Suite | BK-2049 | 12/18/2026 | 12/23/2026 | 12/26/2026 | 3 | |
| Downtown Loft | BK-2050 | 12/18/2026 | 12/27/2026 | | No next booking | |
| Lake Cabin | BK-2051 | 12/23/2026 | 12/28/2026 | | No next booking | |
| Garden Suite | BK-2052 | 12/26/2026 | 01/02/2027 | | No next booking | |

K17 shows 2 same-day turnovers, K18 shows 3 bookings with no next booking, and K19 shows 0 rows with a Check. On **Cleaning days**, 12/14/2026 has 2 check-outs, and 1 of them is a same-day turnover at Lake Cabin.

## Troubleshooting

### Most gaps are negative
The formula subtracts each check-out from the next row's check-in. In a list sorted by date, the next row is often another property. In a LibreOffice copy of the sample, that gave a negative gap on 9 of 11 rows, and Downtown Loft's 12/07/2026 check-out showed 1 night instead of 3. Look up the next check-in at the same property with MINIFS instead.

### The last booking at a property shows a date in 1899 or 1900
MINIFS found no later check-in at that property. In LibreOffice it returned 0, which a date-formatted cell shows as a date in 1899 or 1900, depending on the app. The COUNTIFS guard in E leaves the cell blank, and F says No next booking.

### A same-day turnover is missed when the check-out has a time
A check-out typed as 01/03/2027 11:00 AM is later than a check-in typed as 01/03/2027. In a LibreOffice copy, `">="&D5` without INT missed that check-in. With `">="&INT(D5)` the template found 01/03/2027 and showed 0, Same-day.

### Check-out must be after check-in
The check-out date is the same as, or earlier than, the check-in. Before this guard was added, a row with check-out equal to check-in matched its own check-in and showed Same-day. Now E, F and G stay blank and H flags the row. Fix the dates.

### Property not on the list (J)
The name in A does not match a name in J5:J14 exactly. In a LibreOffice copy, "Downtown Loft " with a trailing space was flagged. Pick the name from the dropdown, or add the property to column J.

## Template

[Download the .xlsx](templates/tidy-tabs-rental-turnover-schedule.xlsx)

**Bookings** holds 300 booking rows (**5** to **304**) with Next check-in, Nights between, Turnover and Check in **E:H**, up to 10 properties in **J5:J14** with bookings and same-day counts in **K:L**, and the summary in **K17:K19**. **Cleaning days** lists 31 days from **B1** with check-outs, same-day turnovers and check-ins; days with 2 or more check-outs are shaded and same-day turnovers are red. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

The sheet only schedules. It says nothing about local rental rules, permits or taxes. Delete the sample rows in A5:D16, then type your own bookings.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
