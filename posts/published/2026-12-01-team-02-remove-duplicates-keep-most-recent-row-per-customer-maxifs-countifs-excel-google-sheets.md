---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-remove-duplicates-but-keep-most.html
title: How to Remove Duplicates but Keep the Most Recent Row in Excel and Google Sheets
labels: excel-formulas, data-cleanup, customer-tracking, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 222 workbooks and 889,998 cell comparisons, 0 mismatches, 0 error values, plus the edge cases and wrong-formula copies described in the post. Not opened in Excel or Google Sheets. The text-date, trailing-space, capital-letter and non-breaking-space results were seen in LibreOffice Calc only.
search_description: Keep only the newest row per customer: a LOWER(TRIM()) email key, MAXIFS for the latest date and a Keep column with a same-day tie break. Free template.
image_prompts: A small shop's packing counter with two stacks of printed customer order slips, the older stack dull and creased and the newer one crisp, a rubber stamp and ink pad beside them, a roll of shipping labels with one label peeled half off, realistic photo, no screens, no readable text, no logos
image_alt: Old and new stacks of customer order slips beside a rubber stamp and shipping labels
threads: Keep the newest row per customer, not the first one Remove Duplicates finds.\nMAXIFS gets each email's latest date, and only the row that matches it says Keep.\nMaria's 10/15/2026 Gloucester address beats her 03/02/2026 Salem one.
---
Add a Result column that marks a row Keep only when its date is the newest for that customer: the key in H5 is `=IF(TRIM(A5)="","",LOWER(TRIM(A5)))`, the newest date in I5 is `=IF(H5="","",MAXIFS($G$5:$G$1004,$H$5:$H$1004,H5))`, and J5 says Keep when G5 equals I5 and no row above has the same key and date. Filter J to Keep and copy those rows to a new tab, so each customer appears once with their latest address.

> Works in: Excel 2019, Microsoft 365 and Google Sheets per the vendors' help pages. Tested in LibreOffice Calc 24.2.7.2 (Linux) only, against an independent Python model (222 workbooks, 889,998 cell comparisons, 0 mismatches). Excel and Google Sheets were not opened.

![Customer rows marked Keep, Older or Same-day repeat next to their newest dates](images/2026-12-01-team-02-remove-duplicates-keep-most-recent-row-per-customer-maxifs-countifs-excel-google-sheets/keep-most-recent-row-per-customer-template.png) *Customers tab of 11 made-up export rows for 6 customers: Maria Gomez's 10/15/2026 Gloucester row is marked Keep over her 03/02/2026 Salem row, a repeated Jon Park row is a Same-day repeat, and a date typed as text shows Check, so 5 rows are kept and the CHECK cell asks for that fix. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

The built-in Remove Duplicates keeps the first copy and drops the rest (see [how to remove duplicate rows from a customer email list](https://tidytabs.blogspot.com/2026/09/how-to-remove-duplicate-rows-from.html)). On a merged list, that is often the oldest address. These steps are the same in Excel and Google Sheets.

1. On the **Customers** tab, paste every export into **A5:G1004** in any order: Email in **A**, then Name, Street, City, State, ZIP (text, so 01970 keeps its zero) and the Updated date in **G**.
2. Column **H** builds the customer key: `=IF(TRIM(A5)="","",LOWER(TRIM(A5)))`. TRIM drops extra spaces and LOWER drops capitals, so "MARIA@brightbakery.com " and maria@brightbakery.com become one key. See the TRIM help from [Microsoft](https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9) or [Google](https://support.google.com/docs/answer/3094140).
3. Column **I** finds the newest date for that key: `=IF(H5="","",MAXIFS($G$5:$G$1004,$H$5:$H$1004,H5))`. MAXIFS needs Excel 2019 or Microsoft 365, per [Microsoft's MAXIFS page](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883) ([Google's MAXIFS page](https://support.google.com/docs/answer/7013817)).
4. Column **J** gives the result: `=IF(H5="",IF(COUNTA(B5:G5)=0,"","Check: no email"),IF(ISTEXT(G5),"Check: text date",IF(G5="","Check: no date",IF(G5=I5,IF(COUNTIFS($H$5:H5,H5,$G$5:G5,G5)=1,"Keep","Same-day repeat"),"Older"))))`.
5. Keep is the newest row for that customer and Older means a newer row exists. Same-day repeat means a row above has the same key and newest date (and time), so only the upper one is kept; the COUNTIFS on the growing range `$H$5:H5` does that. See the COUNTIFS help from [Microsoft](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842) or [Google](https://support.google.com/docs/answer/3256550).
6. Fix every Check row. "Check: text date" means a date stored as text, which MAXIFS skips; retype it. "Check: no date" and "Check: no email" mean a cell is empty.
7. Column **K** puts a 1 on the first row of each key; **N5** adds them up as the customer count. **N6** counts Keep rows and **N11** is customers minus Keep rows.
8. Read **CHECK** in **N13**. It says OK when N11 is 0, no row shows Check (**N9**) and nothing is typed below row 1004 (**N12**).
9. Filter the Result column to Keep. In Excel, select any cell in the list and choose **Data > Filter**, then use the arrow on the Result header ([Microsoft help](https://support.microsoft.com/en-us/office/filter-data-in-a-range-or-table-01832226-31b5-4568-8806-38c37dcc180e)). In Google Sheets, select the range from row 4 down and choose **Data > Create a filter** ([Google help](https://support.google.com/docs/answer/3540681?hl=en)).
10. Copy the visible rows to a new tab and paste them as values only, before you delete anything on Customers: the Result column recalculates when rows are removed.

Rows match only on the cleaned email. A work and a personal email stay two customers; names and addresses are not compared.

Related: [highlight duplicate values](https://tidytabs.blogspot.com/2026/10/how-to-highlight-duplicate-values-in.html) and [the last order date for each customer with MAXIFS](https://tidytabs.blogspot.com/2026/10/how-to-find-last-order-date-for-each.html).

## Example

The customers are made up: 11 rows for 6 customers, merged from several exports.

| Row | Email (as typed) | Updated | Result |
|---|---|---|---|
| 5 | maria@brightbakery.com | 03/02/2026 | Older |
| 6 | jon@harborframes.com | 05/05/2026 | Keep |
| 7 | kim@birchstudio.com | 01/10/2026 | Older |
| 8 | lee@maplecandle.com | 11/03/2026 (text) | Check: text date |
| 9 | MARIA@brightbakery.com (trailing space) | 10/15/2026 | Keep |
| 10 | jon@harborframes.com | 05/05/2026 | Same-day repeat |
| 11 | kim@birchstudio.com | 08/20/2026 | Keep |
| 12 | rosa@tidewaterknits.com | 06/12/2026 | Keep |
| 13 | Kim@BirchStudio.com | 04/02/2026 | Older |
| 14 | ben@northfieldsoap.com | 09/09/2026 | Keep |
| 15 | ben@northfieldsoap.com | 02/14/2026 | Older |

Maria's 10/15/2026 row wins with the Gloucester, MA 01930 address despite the capital and trailing space. Kim's three rows keep only 08/20/2026. Jon's two rows share 05/05/2026, so the upper one is Keep.

As shipped, the summary shows 6 customers, 5 Keep, 4 Older, 1 Same-day repeat, 1 row showing Check (lee@'s text date) and CHECK Check. After lee@'s date is retyped as a real 11/03/2026, it shows 6 Keep and CHECK OK.

## Troubleshooting

### The kept list is one customer short
MAXIFS skips a date stored as text. In a LibreOffice copy of the sample without the ISTEXT check, lee@'s only row showed Older, so lee@ dropped out of the kept list with no error. The template shows "Check: text date" instead; retype the date.

### An older address shows Keep and CHECK still says Check
With an older real date and a newer text date, the real-date row shows Keep until the text is fixed. Without the ISTEXT check, a LibreOffice copy with 01/02/2026 real and 11/03/2026 as text kept the 01/02 row and CHECK said OK, silently wrong. The template counts the text row in **N9**, so CHECK says Check.

### More Keep rows than customers
A shortcut like `=IF(COUNTIFS($A$5:$A$1004,A5,$G$5:$G$1004,">"&G5)=0,"Keep","Older")` on the raw email has no tie break and no key cleanup. In LibreOffice it gave 8 Keep rows for the 6 sample customers: both Maria rows, both Jon rows and lee@'s text-date row. Use the template's H and J.

### The same customer is counted twice
With the key as plain `=A5`, a LibreOffice copy of the sample counted 7 customers, because the trailing space made Maria's rows two keys. If the key formula is intact and a customer still shows twice, look for a non-breaking space copied from a web page: TRIM does not remove it, and in LibreOffice it made a second key, so both rows showed Keep. Retype the end of the email.

### Two rows on the same day, but the wrong one is kept
On a tie the upper row is Keep, and a later time on the same day wins. Move the row you want above the other, or add a time to its date.

## Template

[Download the .xlsx](templates/tidy-tabs-keep-latest-duplicate.xlsx)

**Customers** takes 1,000 rows (yellow A5:G1004), the formulas in H:K and the summary and CHECK in **M4:N13**. Keep shades green, Same-day repeat orange and Check red. **How to use** explains each formula. It prints on US Letter: Customers in Landscape, How to use in Portrait. Clear A5:G1004 and paste your own exports.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
