---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-list-every-class-date-in-session.html
title: How to List Every Class Date in a Session and Skip Closed Days in Excel and Google Sheets
labels: excel-formulas, dates, scheduling, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 272 workbooks and 182,240 cell comparisons, 0 mismatches, 0 error values, plus the sample, the +7, no -1 and no closed list trap copies and the edge cases described in the post. Not opened in Excel or Google Sheets. The closed dates landing in the +7 list, the lost first class without the -1, the #VALUE! masks and the text closed date that is not skipped were seen in LibreOffice Calc only.
search_description: List every class date in a session with WORKDAY.INTL in Excel and Google Sheets, skipping your closed dates. Free class session template.
image_prompts: A small dance studio front desk with a paper wall calendar showing January, two dates covered by bright sticky notes, a pair of pink ballet slippers and a clipboard of class sign-up sheets resting on the counter, realistic photo, no screens, no readable text, no logos
image_alt: Dance studio desk calendar with two January dates covered by sticky notes beside ballet slippers
threads: Skip closed days in a class schedule with WORKDAY.INTL instead of adding 7.\n=WORKDAY.INTL($B$1-1,A2,"1011111",Closed!$A$2:$A$50)\n"1011111" means Tuesday only, and the -1 keeps the first class in the list.\n8 Tuesdays from 01/05/2027 with two closed dates end on 03/09/2027.
---
List each class date with `=WORKDAY.INTL($B$1-1,A2,"1011111",Closed!$A$2:$A$50)`, where B1 holds the first class, A2 counts 1, 2, 3 down the column, and "1011111" means the class meets on Tuesday only. Starting from the day before the first class keeps that class in the list, and every date on your closed list is stepped over, so an 8-class Tuesday session from 01/05/2027 with 01/26 and 02/16 closed ends on 03/09/2027.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (272 workbooks, 182,240 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post. Both list WORKDAY.INTL in their help: [Microsoft's WORKDAY.INTL help](https://support.microsoft.com/en-us/office/workday-intl-function-a378391c-9ba7-4678-8a39-39611a9bf81d) and [Google's WORKDAY.INTL help](https://support.google.com/docs/answer/3294972).

![Six dance classes with first dates, weekdays and generated session dates through March](images/2026-12-04-team-01-class-session-dates-every-tuesday-skip-closed-dates-workday-intl-excel-google-sheets/class-session-dates-skip-closed-dates-template.png) *Sessions tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The closed dates are your own. The template has no holiday list, and which days you close is your call. The formulas use the same functions in Excel and Google Sheets, per the help pages linked here.

1. On the **Closed dates** tab, type each day you are closed in **A5:A104**, one per row, with a note in **B** if you like.
2. On the **Meets on** tab, check the weekday masks. Each is 7 characters, Monday first: 0 is a class day, 1 is no class. "1011111" is Tuesday only and "1010111" is Tuesday and Thursday. That is WORKDAY.INTL's weekend string, where 1 marks a day off, per both help pages above.
3. Add your own day sets in Meets on rows 15 to 24. Column **B** is formatted as Text so the leading 0 in a mask like "0101111" stays.
4. On the **Sessions** tab, fill one column per session, **B** to **G**: Class name in row 3, First class date in row 4, Meets on in row 5 (a dropdown from the Meets on tab) and Number of classes, 1 to 30, in row 6.
5. Column **A** numbers the classes with `=ROWS($A$10:A10)`, 1 to 30 in rows 10 to 39. See [Microsoft's ROWS help](https://support.microsoft.com/en-us/office/rows-function-b592593e-3fc2-47f2-bec1-bda493811597).
6. Rows 10 to 39 hold the dates: `=IF(OR($A10>N(B$6),B$8<>"OK"),"",WORKDAY.INTL(B$4-1,$A10,B$7,'Closed dates'!$C$5:$C$104))`. Row 7 is the mask looked up from Meets on, and row 8 must say OK. The list stops after the number of classes.
7. The closed list points at Closed dates **C** (Date used), which turns each closed date into a whole date and leaves out text. Column **E** says why.
8. Read the Session summary in rows 41 to 48: first and last class, classes listed, class days counted by NETWORKDAYS.INTL from first to last (should equal the classes), closed dates skipped, closed dates in the list (should be 0), and whether the first date typed is the first class. See [Google's NETWORKDAYS.INTL help](https://support.google.com/docs/answer/3295902).
9. Read **CHECK** in Sessions **G1**. It says OK when no session shows Check, classes asked, dates listed and the NETWORKDAYS.INTL count all match, no closed date is in a list, the Closed dates and Meets on rows are clean, and nothing is typed below the input rows. **G2** counts sessions showing Check.

Building it in your own sheet instead? Put the number of classes in B2 and use `=IF(A2>$B$2,"",WORKDAY.INTL($B$1-1,A2,"1011111",Closed!$A$2:$A$50))`. Check it with `=NETWORKDAYS.INTL(first,last,"1011111",Closed!$A$2:$A$50)`, which should equal the number of classes. See [Microsoft's NETWORKDAYS.INTL help](https://support.microsoft.com/en-us/office/networkdays-intl-function-a9b26239-4f20-46a1-9ab8-4e925bfd5e28).

Related: [count market Saturdays in a month](https://tidytabs.blogspot.com/2026/10/how-to-count-market-saturdays-in-month.html), which uses the same mask in NETWORKDAYS.INTL, and [plan backward from an event date](https://tidytabs.blogspot.com/2026/11/how-to-plan-backward-from-event-date.html).

## Example

The studio and its sessions are fictional: a small dance studio's January 2027 sessions. It is closed Wed 01/20/2027 (staff training), Tue 01/26/2027 (floor refinishing), Sat 02/13/2027 (private event rental) and Tue 02/16/2027 (recital rehearsal).

| Class | First date typed | Meets on | Classes | Last class | Closed dates skipped |
|---|---|---|---|---|---|
| Ballet basics | 01/05/2027 | Tue | 8 | 03/09/2027 | 2 |
| Tap and jazz | 01/05/2027 | Tue + Thu | 8 | 02/02/2027 | 1 |
| Adult hip hop | 01/04/2027 | Mon + Wed | 10 | 02/08/2027 | 1 |
| Teen contemporary | 01/06/2027 | Wed | 10 | 03/17/2027 | 1 |
| Saturday tots | 01/09/2027 | Sat | 6 | 02/20/2027 | 1 |
| Stretch and tone | 01/04/2027 | Thu | 8 | 02/25/2027 | 0 |

Tap and jazz skips Tue 01/26/2027 and picks up Thu 01/28/2027. Stretch and tone was typed on a Monday on purpose: row 48 says "Not a class day: moved to Thu 01/07/2027". Totals: 50 classes asked, 50 listed, 50 counted by NETWORKDAYS.INTL, no closed date in any list, CHECK OK.

The usual shortcuts gave other lists for Ballet basics in a LibreOffice copy:

| Formula | Dates listed | Last class |
|---|---|---|
| `=$B$4+7*(A10-1)` | 01/05/2027 to 02/23/2027, including closed 01/26/2027 and 02/16/2027 | 02/23/2027 |
| `=WORKDAY.INTL($B$4,A10,"1011111",closed)` (no -1) | Starts 01/12/2027, so the 01/05/2027 class is lost | 03/16/2027 |
| WORKDAY.INTL with no closed list | Same as +7, both closed Tuesdays included | 02/23/2027 |
| Template | 01/05/2027 to 03/09/2027, both closed Tuesdays skipped | 03/09/2027 |

## Troubleshooting

### A closed date still shows up in a class list
It was typed as text, such as "2/16/2027". Closed dates E shows "Check: date typed as text" and CHECK says Check; in LibreOffice, Ballet basics then met 02/16 and ended 03/02/2027. Retype it as a date.

### The first class is missing and the session ends a week late
The formula starts at the first class date instead of the day before. Use `B$4-1`; without it, LibreOffice started on 01/12 and ended on 03/16/2027.

### The list starts on a different day than you typed
The first date is a closed day or not a class day, and row 48 says where it moved. Typed on closed Tue 01/26/2027, the list starts 02/02/2027 and 8 classes end 03/30/2027.

### WORKDAY.INTL shows #VALUE!
In LibreOffice, a mask typed without quotes (1011111) or the mask "1111111" with no class day gave #VALUE!. The Meets on tab turns a number into 7 digits and flags "1111111". A mask typed as 111111 loses its leading 0 and is read as "0111111", Monday, so check it meant Monday.

### A session shows no dates
Row 8 names the problem: number of classes 0, blank, 2.5, typed as text or over 30, or a Meets on name the tab does not list, such as "Tues". In LibreOffice, case and extra spaces were ignored, so " tue " matched.

## Template

[Download the .xlsx](templates/tidy-tabs-class-session-dates.xlsx)

**Sessions** holds six sessions of up to 30 classes each, the session summary, the totals and CHECK. **Closed dates** holds 100 closed dates with Date used, Counts once and Check. **Meets on** holds 20 day sets with the mask used, classes a week, day names and Check. **How to use** explains each formula. Prints on US Letter: Sessions landscape with the header row repeated, the other tabs portrait.

Clear Sessions B3:G6 and Closed dates A5:B104, then enter your own sessions and closed dates.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
