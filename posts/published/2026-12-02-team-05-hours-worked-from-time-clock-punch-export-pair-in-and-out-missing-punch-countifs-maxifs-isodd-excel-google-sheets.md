---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-calculate-hours-from-time-clock.html
title: How to Calculate Hours From Time Clock Punches in Excel and Google Sheets
labels: excel-formulas, time-tracking, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 256 workbooks and 4,698,112 cell comparisons, 0 mismatches, 0 error values, plus the sample, the whole-log alternating trap copy, the reversed-order trap copy and the edge cases described in the post. Not opened in Excel or Google Sheets. The 19.25-hour fake shift, the huge hours from the expanding-range count and the overnight-shift result were seen in LibreOffice Calc only.
search_description: Turn a one-column time clock export into hours: COUNTIFS numbers punches per person per day, ISODD sets In/Out, MAXIFS finds the last punch. Free template.
image_prompts: A small bakery back room with a wall-mounted punch time clock next to a metal rack of paper time cards in slots, one card sticking out halfway, flour-dusted aprons hanging on hooks and a stack of sheet pans on a rolling cart nearby, early morning light, realistic photo, no screens, no readable text, no logos
image_alt: Wall-mounted punch time clock beside a rack of paper time cards in a bakery
threads: Ben forgot to clock out on 12/01, and alternating In/Out down his whole log flipped every punch after it.\nHis week came out 31.25 hours instead of 20.00.\nNumber punches per person per day with COUNTIFS, label them with ISODD, and an odd count just says Missing punch.
---
Number each punch within its person and day with `=COUNTIFS($C$5:$C$2004,C5,$D$5:$D$2004,D5,$E$5:$E$2004,"<="&E5)`, where C5 is the trimmed name, D5 is the day `=INT(B5)` and E5 is the punch in whole seconds `=ROUND(B5*86400,0)`. Then call odd punches In and even ones Out with ISODD, and on each Out subtract the previous punch found with MAXIFS; any day with an odd number of punches for a person shows "Missing punch", so one forgotten clock-out stays on that day instead of throwing off the rest of the week.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (256 workbooks, 4,698,112 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post. MAXIFS needs Excel 2019 or Microsoft 365, per [Microsoft's MAXIFS help](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883).

![Punch rows numbered per employee and day with In, Out, hours and missing punch flags](images/2026-12-02-team-05-hours-worked-from-time-clock-punch-export-pair-in-and-out-missing-punch-countifs-maxifs-isodd-excel-google-sheets/time-clock-punches-hours-template.png) *Punches tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The sheet counts hours only. Pay, breaks, rounding and overtime rules are set by your policy and by federal and state law, so keep the original export as your record. The steps are the same in Excel and Google Sheets.

1. On the **Punches** tab, paste the export into **A5:B2004**: employee in **A**, punch date and time in **B**. One row per punch, in any order, people mixed.
2. Column **C** cleans the name with `=TRIM(A5)`, so "Ana " and "ana" count as the same person.
3. Column **D** is the day, `=INT(B5)`, which drops the time. It stays blank when the Row check is not OK.
4. Column **E** turns the punch into whole seconds with `=ROUND(B5*86400,0)`, so comparisons are exact. In LibreOffice, the raw date-time version rounded 1.135 hours down to 1.13.
5. Column **F** numbers each punch with the COUNTIFS above: same name, same day, at or before this punch. Sort order does not matter. See [Google's COUNTIFS help](https://support.google.com/docs/answer/3256550).
6. Column **G** labels the punch with `=IF(ISODD(F5),"In","Out")`. See [Microsoft's ISODD help](https://support.microsoft.com/en-us/office/isodd-function-1208a56d-4f10-4f44-a5fc-648cafd6c07a).
7. Column **H** finds the time since this person's previous punch that day: `=(E5-MAXIFS($E$5:$E$2004,$C$5:$C$2004,C5,$D$5:$D$2004,D5,$E$5:$E$2004,"<"&E5))/3600`. On an In row, that number is the break length.
8. Column **I** keeps only worked time: `=IF(G5="Out",ROUND(H5,2),"")`.
9. Column **J** shows "Missing punch" when `ISODD(COUNTIFS($C$5:$C$2004,C5,$D$5:$D$2004,D5))` is true, and "Check: under 5 min after last punch" for a punch right after another.
10. Column **K** checks each row (no name, no punch time, punch is text, no date, same punch twice). Rows not OK are left out.
11. On the **Weekly** tab, type the first day of the week in **B1** and the employee names in **A5:A34**. Each day cell adds that person's hours with SUMIFS on the Punches name and day.
12. Read **CHECK** in Punches **K1** (it repeats Weekly **O17**). It says OK when no row needs a look and every Punches hour appears on Weekly.

## Example

The punches are fictional: two employees at a small bakery cafe, Monday 11/30/2026 to Wednesday 12/02/2026, 17 rows mixed in time order. Ben forgot to clock out on 12/01.

| Employee | Day | Punches | Hours worked |
|---|---|---|---|
| Ana | 11/30/2026 | 8:00 AM, 12:00 PM, 12:30 PM, 4:30 PM | 4.00 + 4.00 = 8.00 |
| Ana | 12/01/2026 | 8:02 AM, 4:15 PM | 8.22 |
| Ana | 12/02/2026 | 7:58 AM, 12:01 PM, 12:31 PM, 4:29 PM | 4.05 + 3.97 = 8.02 |
| Ben | 11/30/2026 | 8:30 AM, 4:30 PM | 8.00 |
| Ben | 12/01/2026 | 9:00 AM, 1:00 PM, 1:45 PM | 4.00, Missing punch |
| Ben | 12/02/2026 | 9:00 AM, 5:00 PM | 8.00 |

Weekly shows Ana 24.24 hours (OK) and Ben 20.00 hours with 1 day with a missing punch. Ana's 12:30 PM In row shows her 0.50 lunch, not counted. CHECK says Check on purpose. Add a row "Ben | 12/01/2026 5:30 PM" and that punch becomes #4 Out with 3.75 hours, Ben's 12/01 is 7.75, his week 23.75, and CHECK turns OK.

The common shortcut alternates In and Out down the whole list per person. In a LibreOffice copy of the template:

| Method | Ben's 12/02 9:00 AM | Ben's week | All hours |
|---|---|---|---|
| Alternate the whole log, `COUNTIF($C$5:C5,C5)` | Out, 19.25 hours (paired with 12/01 1:45 PM) | 31.25 | 55.49 |
| Template, per person per day | In | 20.00 | 44.24 |

One missing punch flipped every later punch for Ben.

## Troubleshooting

### Hours show millions on some rows
The punch number counts only rows above (`COUNTIFS($C$5:C5,C5,$D$5:D5,D5)`), which assumes a sorted export. In LibreOffice, the sample in reverse order gave Ana 3,337,729.00 hours. Count with `"<="&E5` over the whole column instead.

### A whole day says Missing punch
That person has an odd number of punches that day. Type the missing punch as a new row at the bottom.

### A punch is ignored and the day is short
Row check says "Check: punch is text". In LibreOffice, Ana's 4:30 PM stored as the text "11/30/2026 4:30 PM" left her 11/30 at 4.00 instead of 8.00. Retype it as a real date and time.

### An Out shows 0.00 or 0.03 hours
Someone punched twice in a row, so Day check says "Check: under 5 min after last punch". An exact repeat shows "Check: same punch twice" and is not counted. Delete the extra row.

### An overnight shift shows 16.00 hours or Missing punch
The sheet pairs punches within one calendar day only and does not handle shifts that cross midnight. In LibreOffice, In at 12/04 10:00 PM and Out at 12/05 6:00 AM flagged both days as Missing punch, and on 12/05 the 6:00 AM punch became an In paired with that night's 10:00 PM punch as 16.00 hours. Split the shift by hand: an Out at 11:59:59 PM and an In at 12:00 AM the next day.

## Template

[Download the .xlsx](templates/tidy-tabs-time-clock-punch-hours.xlsx)

**Punches** takes 2,000 punch rows with every column above. **Weekly** holds 30 employees with seven day columns, Week total, Days with a missing punch and a Check, plus totals and CHECK in **N4:O17**. **How to use** explains each formula. Prints on US Letter.

Clear Punches A5:B2004 and Weekly A5:A34, type your week start in Weekly B1, then paste your own export.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
