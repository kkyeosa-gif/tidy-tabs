---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-bill-lessons-from-attendance.html
title: How to Bill Lessons From an Attendance Grid (Counting No-Shows) in Excel and Google Sheets
labels: countif, scheduling, customer-tracking
tested_in: Steps from Microsoft/Google help pages; not hands-on tested.
image_prompts: A music teacher's lesson sign-in sheet clipped to a clipboard next to a metronome and a stack of index cards with student names, no visible text.
image_alt: Clipboard attendance sheet, metronome, and student index cards on a studio desk
search_description: Build an attendance grid for a lesson business that counts attended and no-show lessons with COUNTIF, then bills each student automatically.
threads: If you teach lessons and bill monthly, stop counting attendance by hand.\nMark each lesson A, N, or X in a grid, then let COUNTIF add up what's billable per student and multiply by their rate.\nNo-shows still bill, excused absences don't.
---
Set up one row per student and one column per lesson date, mark each cell with a code like A (attended), N (no-show, billed), or X (excused, not billed), then use `=COUNTIF(range,"A")+COUNTIF(range,"N")` to total billable lessons and multiply by the student's rate.

> Works in: Microsoft Excel (365, 2021, 2019) and Google Sheets. Steps follow Microsoft's and Google's own help pages for COUNTIF and data validation; not hands-on tested by Tidy Tabs.

![Spreadsheet example with columns Student, Rate, 10/06, 10/08](images/2026-12-01-zauto-01-how-to-bill-lessons-from-an-attendance-g/how-to-bill-lessons-from-an-attendance-grid-counti-example.png) *The example from this post laid out in a spreadsheet. Rendered with LibreOffice Calc.*

## Steps

1. Create a sheet with one row per student. Put the student name in column A and their rate per lesson in column B.
2. Starting in column C, add one column per lesson date for the month (for example, every Tuesday and Thursday).
3. In each lesson cell, type a short code: `A` for attended, `N` for no-show (still billed), or `X` for excused (not billed). Leave the cell blank if no lesson was scheduled that day.
4. Add a "Billable Lessons" column after the last date column. Use a formula that counts both `A` and `N`:
   `=COUNTIF(C2:J2,"A")+COUNTIF(C2:J2,"N")`
5. Add an "Amount Due" column that multiplies billable lessons by the student's rate:
   `=K2*B2`
6. To stop typos in the codes, restrict each lesson cell to a dropdown list of A, N, and X.

### In Excel
Select the lesson cell range, then go to **Data > Data Validation**, choose **List**, and type `A,N,X` as the source.

### In Google Sheets
Select the lesson cell range, then go to **Data > Data validation**, choose **Dropdown**, and enter A, N, and X as the options.

## Example

Fictional sample data for a tutoring studio, October lessons on Tuesdays and Thursdays:

| Student    | Rate   | 10/06 | 10/08 | 10/13 | 10/15 | Billable Lessons | Amount Due |
|------------|--------|-------|-------|-------|-------|-------------------|------------|
| Maya R.    | $35.00 | A     | A     | N     | A     | 4                 | $140.00    |
| Devon K.   | $40.00 | A     | X     | A     | A     | 3                 | $120.00    |
| Priya S.   | $35.00 | N     | A     | A     | X     | 3                 | $105.00    |

Devon's excused Tuesday doesn't count toward billable lessons. Priya's no-show on 10/06 still bills.

## Troubleshooting

### COUNTIF returns 0 even though cells have codes
A trailing space or lowercase letter typed by hand can throw off the match. `COUNTIF` ignores case, but a stray space counts as a different value. Use a dropdown list (see Step 6) so codes are typed consistently.

### A student's row is missing a lesson that happened
If a column exists for a date but the cell was left blank, your "Billable Lessons" count will silently skip it. Blank means "no lesson that day," so always enter a code the same day you teach, even for a no-show.

### The grid gets too wide after a few months
Attendance grids work best for one month at a time. Copy the sheet for each new month rather than adding columns indefinitely, and keep a separate summary tab that pulls each month's total.

### No-shows shouldn't be billed for some students
Policies vary by student or contract. If a student's no-shows are free, use `X` instead of `N` for their no-show cells, or add a third formula variant for students on a different policy.

### Amount Due doesn't match what you invoiced
Check that the rate in column B matches the student's current rate. A rate change mid-month needs a manual adjustment or a second rate column for the new price.

## Copy-paste setup

Row 1 headers:

```
Student | Rate | 10/06 | 10/08 | 10/13 | 10/15 | Billable Lessons | Amount Due
```

Billable Lessons formula (row 2, adjust range to match your date columns):

```
=COUNTIF(C2:J2,"A")+COUNTIF(C2:J2,"N")
```

Amount Due formula (row 2):

```
=K2*B2
```

Data validation list for lesson cells: `A,N,X`

For more on the COUNTIF function and setting up dropdown lists, see Microsoft's [COUNTIF function](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34) page and Google's [Add a dropdown list in Google Sheets](https://support.google.com/docs/answer/186103) help page.
