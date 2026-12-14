---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-split-court-rental-hours-into.html
title: How to Split Court Rental Hours Into Prime Time and Non-Prime Rates in Excel and Google Sheets
labels: excel-formulas, small-business, invoicing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
image_prompts: An indoor tennis and pickleball facility in the evening, an empty court under bright overhead lights, a front desk counter with a paper booking calendar, a wall clock, and a basket of balls beside a rack of paddles, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Empty indoor court under evening lights beside a front desk with a booking calendar
search_description: Split court rental hours into prime time and non-prime rates in Excel and Google Sheets, with weekday and weekend windows and a monthly invoice.
threads: Bill court time by the hour it falls in, not by the start time.\nPrime hours = MAX(0, MIN(end, prime end) - MAX(start, prime start)) * 24.\nA Tuesday 4:00 PM to 7:00 PM booking is 2 prime hours and 1 non-prime, so $128.00, not the $96.00 a single start-time rate billed.
---
Find each booking's prime hours with `MAX(0, MIN(end, prime end) - MAX(start, prime start)) * 24`, picking the weekday or weekend window with `WEEKDAY(date,2)>5`; non-prime hours = total hours - prime hours, and the charge = prime hours x prime rate + non-prime hours x non-prime rate. In the template that is **I5** on Bookings, `=IF(F5="","",ROUND(MAX(0,MIN(D5,H5)-MAX(C5,G5))*24,2))`. With weekday prime time from 5:00 PM at $48.00 an hour and non-prime at $32.00, a Tuesday booking from 4:00 PM to 7:00 PM is 2 prime hours and 1 non-prime hour, $128.00 in the sample.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template with its sample data, edge cases and 200 random sets were recalculated there headless and checked against a Python model. Excel and Google Sheets were not tested for this post.

![Bookings tab splitting each court booking into prime and non-prime hours with charges](images/2026-12-13-team-04-court-rental-split-booking-hours-into-prime-time-and-non-prime-weekday-and-weekend-windows-monthly-customer-invoice-min-max-sumifs-excel-google-sheets/court-rental-prime-time-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Settings** tab, fill the yellow cells: weekday prime window in **B3:B4** (5:00 PM to 10:00 PM in the sample), weekend window in **B5:B6** (8:00 AM to 2:00 PM), prime rate in **B7** ($48.00) and non-prime rate in **B8** ($32.00).
2. In **A11:A20**, type up to 10 holidays that use the weekend window (blank in the sample).
3. On the **Bookings** tab, type one row per booking from row **5**: **A** Customer, **B** Date, **C** Start, **D** End and **E** Court. Type times as 4:00 PM or 16:00.
4. Column **F** is the length in hours, `ROUND((D5-C5)*24,2)`. Times are fractions of a day, so `*24` turns them into hours.
5. Column **G** picks the window start: `=IF(F5="","",IF(OR(WEEKDAY(B5,2)>5,COUNTIF(Settings!$A$11:$A$20,B5)>0),Settings!$B$5,Settings!$B$3))`. With return type 2, `>5` means Saturday or Sunday. Column **H** picks the window end the same way. See [Microsoft's WEEKDAY help](https://support.microsoft.com/en-us/office/weekday-function-60e44483-2ed1-439f-8bd0-e404c190949a) or [Google's WEEKDAY help](https://support.google.com/docs/answer/3092985).
6. Column **I** is the prime hours: the earlier end minus the later start. A booking outside the window gives a negative number, which `MAX(0, ...)` turns into 0.
7. Column **J** is non-prime hours, `F5-I5`, and **K** is the charge, `ROUND(I5*Settings!$B$7+J5*Settings!$B$8,2)`.
8. Column **L** shows "Check" for a blank customer, a date or time typed as text, an end at or before the start, or overlapping bookings on one court. The overlap test uses SUMPRODUCT rather than COUNTIFS, because a COUNTIFS time criterion is built as text and can miss or invent an overlap at the exact boundary.
9. On the **Invoice** tab, type any day of the month in **B1**. **B2** and **B3** work out the 1st and `EOMONTH(B1,0)`.
10. List customers in **A6:A25**. **C6** totals hours: `=IF(A6="","",SUMIFS(Bookings!$F$5:$F$504,Bookings!$A$5:$A$504,A6,Bookings!$B$5:$B$504,">="&$B$2,Bookings!$B$5:$B$504,"<="&$B$3))`. **D:F** use the same SUMIFS on columns I, J and K. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
11. Read **B31**. OK means no booking row shows Check and every booking that month belongs to a listed customer.

Rates and windows are your club's own. The sheet says nothing about sales tax on court fees, waivers or membership contracts.

## Example

The club, customers and rates in the sample are fictional. Prime is $48.00 and non-prime $32.00:

| Date | Customer | Time | Hours | Prime | Non-prime | Charge |
|---|---|---|---|---|---|---|
| Tue 12/01/2026 | Tuesday Ladder Group | 4:00 PM to 7:00 PM | 3.00 | 2.00 | 1.00 | $128.00 |
| Fri 12/04/2026 | Coach Dana Lessons | 3:00 PM to 5:00 PM | 2.00 | 0.00 | 2.00 | $64.00 |
| Sat 12/05/2026 | Ramos Family | 7:00 AM to 9:00 AM | 2.00 | 1.00 | 1.00 | $80.00 |
| Sun 12/06/2026 | Westside Seniors | 1:00 PM to 4:00 PM | 3.00 | 1.00 | 2.00 | $112.00 |
| Sat 12/12/2026 | Ramos Family | 10:00 AM to 12:00 PM | 2.00 | 2.00 | 0.00 | $96.00 |

That is 5 of the 12 sample bookings. The Friday booking ends exactly at 5:00 PM, so it gets 0 prime hours. The Saturday 7:00 AM booking is split at 8:00 AM, when the weekend window opens.

The Invoice tab for all 12 bookings:

| Customer | Bookings | Hours | Prime | Non-prime | Charge |
|---|---|---|---|---|---|
| Coach Dana Lessons | 4 | 7.50 | 2.50 | 5.00 | $280.00 |
| Tuesday Ladder Group | 2 | 6.00 | 4.00 | 2.00 | $256.00 |
| Westside Seniors | 3 | 8.50 | 2.00 | 6.50 | $304.00 |
| Ramos Family | 3 | 7.00 | 5.00 | 2.00 | $304.00 |
| Total | 12 | 29.00 | 13.50 | 15.50 | $1,144.00 |

The trap: in a scratch copy, the charge used one rate picked from the start time, `=ROUND(F5*IF(AND(C5>=G5,C5<H5),Settings!$B$7,Settings!$B$8),2)`. The December total dropped to $1,112.00. Each Tuesday 4:00 PM to 7:00 PM booking billed $96.00 instead of $128.00, so the Tuesday Ladder Group paid $192.00 instead of $256.00. The Sunday 1:00 PM to 4:00 PM booking went the other way: $144.00 instead of $112.00.

## Troubleshooting

### A late booking shows no hours and says "Check: end at or before start"
The booking runs past midnight, such as 10:00 PM to 1:00 AM, which the sheet does not support. Split it into two rows: 10:00 PM to 11:59 PM, and 12:00 AM to 1:00 AM the next day.

### A holiday is billed at weekday rates
The date is missing from **Settings!A11:A20** or typed as text. In an edge copy with 12/24/2026 listed, a 9:00 AM to 12:00 PM booking that day came out 3 prime hours, $144.00.

### Two rows say "Check: overlaps another booking on this court"
Two bookings share a court and date, and their times cross. Fix the court or the times.

### Invoice B31 says "bookings this month for a customer not listed"
A customer is missing from **A6:A25** or spelled differently. Row **28** shows what is left out. Add the customer or fix the spelling.

### A booking in early January is missing from December's invoice
SUMIFS only counts dates from **B2** to **B3**. Change **B1** to a January date to bill it.

## Template

[Download the .xlsx](templates/tidy-tabs-prime-time-court-rental.xlsx)

**Settings** holds both windows and rates in **B3:B8**, 10 holiday slots and a Settings check in **B22**.

**Bookings** has 500 rows (**5** to **504**): yellow inputs in **A:E**, gray formulas in **F:K** and Check in **L**.

**Invoice** has the month in **B1**, 20 customer rows (**6** to **25**), totals in rows **26** to **28** and the overall Check in **B31**.

Type over the yellow sample cells. Bookings prints in Landscape, the other tabs in Portrait, all on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
