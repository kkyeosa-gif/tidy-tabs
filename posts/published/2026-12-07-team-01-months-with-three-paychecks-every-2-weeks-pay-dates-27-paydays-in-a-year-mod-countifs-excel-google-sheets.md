---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-find-months-with-three-paychecks.html
title: How to Find the Months With Three Paychecks in Excel and Google Sheets
labels: excel-formulas, dates, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with a known payday after New Year, the ROUNDUP formula, a 26-row list, weekly paydays, the year 2028, a payday with a time, a text payday, a blank payday, 10 days between and a text year, and 90 schedules for 2026 to 2030 compared with Python date stepping; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Find the months with three paychecks in Excel and Google Sheets from any known payday. Counts paydays per month and catches 27-payday years. Free template.
image_prompts: A kitchen-corner home office with a paper wall calendar where three Fridays in one month are circled in pen, a short stack of printed pay stubs held by a binder clip on the counter below, and an opened bank envelope beside them, warm morning light, all printed text and numbers blurred and unreadable, no logos
image_alt: Wall calendar with three circled Fridays above clipped pay stubs and an envelope
threads: 26 times 14 is 364. A year has 365 days.\nThat leftover day is why every-2-weeks pay sometimes fits a 27th payday.\nIn the sample, a 12/18/2026 payday gives 27 paydays in 2027, with three in January, July and December. MOD finds the first one from any payday on your stub.
---
Type any payday you know in B1 and the year in B2, and find the first payday of that year with `=DATE($B$2,1,1)+MOD(INT($B$1)-DATE($B$2,1,1),$B$3)`, where B3 is 14 for every 2 weeks. Add 14 for each next date, and count each month's paydays with `=COUNTIFS(Paydays!$B$6:$B$58,">="&A5,Paydays!$B$6:$B$58,"<="&EOMONTH(A5,0))`. In the sample, a 12/18/2026 payday gives 27 paydays in 2027, with three in January, July and December.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only DATE, MOD, INT, COUNTIFS, COUNTIF, EOMONTH, INDEX, COUNT, MIN, MAX, SUM and IF.

![Payday schedule template with sample 2027 paydays counted per month and three-payday months flagged](images/2026-12-07-team-01-months-with-three-paychecks-every-2-weeks-pay-dates-27-paydays-in-a-year-mod-countifs-excel-google-sheets/three-paycheck-months-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

"Paid every 2 weeks" sounds like 26 paydays and 2 a month. A year has 365 days, though, and 26 times 14 is only 364. Some years fit a 27th payday, and every year has at least two months with three.

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Paydays** tab, type a real payday from a pay stub in **B1**. Any year works, before or after the year you want.
2. Type the year to list in **B2**, such as 2027.
3. Type the days between paydays in **B3**: 14 for every 2 weeks, 7 for weekly.
4. Read **E2**. It says OK, or tells you what to fix: B1 must be a date, B2 must be a year, B3 must be 14 or 7. **E3** shows the weekday of B1, so you can confirm it matches your pay stub.
5. **E1** finds the first payday in the year: `=IF($E$2<>"OK","",DATE($B$2,1,1)+MOD(INT($B$1)-DATE($B$2,1,1),$B$3))`. MOD returns the days from January 1 to the next payday on your schedule, whether B1 is before or after New Year. INT drops a time of day if B1 has one. See [Microsoft's MOD help](https://support.microsoft.com/en-us/office/mod-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3).
6. Rows **6** to **58** list the paydays. **B6** is `=IF($E$1="","",IF($E$1+(A6-1)*$B$3>DATE($B$2,12,31),"",$E$1+(A6-1)*$B$3))`. Each row adds 14 (or 7) days to the first payday and goes blank after December 31. Column C shows the weekday.
7. On the **Months** tab, **A5:A16** hold the first day of each month. **B5** counts the paydays from that day through the month's last day: `=IF(A5="","",COUNTIFS(Paydays!$B$6:$B$58,">="&A5,Paydays!$B$6:$B$58,"<="&EOMONTH(A5,0)))`. See [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842) and [EOMONTH help](https://support.microsoft.com/en-us/office/eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628).
8. Columns **C:G** list that month's 1st to 5th payday with `INDEX(Paydays!$B$6:$B$58,COUNTIF(Paydays!$B$6:$B$58,"<"&A5)+1)`, then +2 and so on. Column **H** says "3 paydays" for an extra-payday month, or "5 paydays" when B3 is 7.
9. Read the summary in **J4:K10**: paydays in the year (K5), first and last payday (K6, K7), months with an extra payday (K8), and **K10**, which says OK when the month counts add up to the paydays in the list.

The sheet only lists dates. Your employer sets the pay schedule and decides what happens when a payday falls on a holiday.

## Example

The sample data is fictional: a known payday of 12/18/2026, a Friday, every 14 days, year 2027.

| Month | Paydays | Dates |
|---|---|---|
| January | 3 | 01/01, 01/15, 01/29 |
| February to June | 2 each | |
| July | 3 | 07/02, 07/16, 07/30 |
| August to November | 2 each | |
| December | 3 | 12/03, 12/17, 12/31 |

The summary shows 27 paydays in 2027, first 01/01/2027, last 12/31/2027, 3 months with an extra payday and OK in K10. Every date is a Friday.

The same sheet with a known payday of 01/08/2027 gives a different year: first payday 01/08/2027, 26 paydays, and three in April and October. With 7 in B3 and the 12/18/2026 payday, 2027 has 53 paydays, with five in January, April, July, October and December.

## Troubleshooting

### The first payday is in the wrong year
The formula rounds the number of pay periods up instead of using MOD. In a LibreOffice copy, `=B1+14*ROUNDUP((DATE(2027,1,1)-B1)/14,0)` with B1 set to 01/08/2027 returned 12/25/2026, a 2026 date. MOD returned 01/08/2027. The rounded version only worked when B1 was before New Year: with 12/18/2026, both gave 01/01/2027.

### The list stops at 12/17/2027
The list has only 26 rows, built on the "26 a year" habit. In a LibreOffice copy with 26 rows, December showed 2 paydays instead of 3 and 12/31/2027 was missing. The template's list runs 53 rows (rows 6 to 58), enough for a weekly year, and K10 shows Check if the month counts and the list disagree.

### Everything is blank and K10 says "Check the settings on Paydays"
B1 is not a real date, B2 is not a number, or B3 is not 14 or 7. In LibreOffice copies with B1 typed as text "12/18/2026", B1 blank, B3 set to 10, or B2 typed as text "2027 " with a trailing space, E2 showed a Check message and the list and months stayed blank, with no error values. Retype the cell E2 names.

### The weekday in E3 does not match your pay stub
B1 holds the wrong date. Copy the pay date printed on the stub, not the end of the pay period. A time of day in B1 is fine: a LibreOffice copy with 12/18/2026 5:30 PM gave the same list as 12/18/2026.

## Template

[Download the .xlsx](templates/tidy-tabs-three-paycheck-months.xlsx)

**Paydays** has yellow inputs in **B1:B3** (known payday, year, days between), the first payday, settings check and weekday in **E1:E3**, and the payday list in rows **6** to **58**. **Months** has one row per month in rows **5** to **16** with the count, the 1st to 5th dates and the extra-payday flag, plus the summary in **J4:K10**. **How to use** explains each formula. Yellow cells are for typing; gray cells hold formulas.

Change B1 to a payday of your own, then change B2 to see another year.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
