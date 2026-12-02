---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-equipment-checkouts-and.html
title: How to Track Equipment Checkouts and Overdue Returns in Excel and Google Sheets
labels: excel-formulas, inventory, dates, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 225 workbooks and 812,925 cell comparisons, 0 mismatches, 0 error values, plus the sample, the wrong-formula copies and the edge cases described in the post. Not opened in Excel or Google Sheets. The single-space Returned cell, the trailing-space Item ID, the case-insensitive ID match and the wildcard IDs were seen in LibreOffice Calc only.
search_description: Log each checkout as one row, then show who has each item, its due date and days overdue with COUNTIF, INDEX/MATCH and MAX(0,...). Free template.
image_prompts: A small photo studio's gear shelf with labeled camera bodies, a folded tripod and a light stand, one empty foam slot in an open hard case where a lens should be, a paper sign-out clipboard hanging on a hook beside the shelf, realistic photo, no screens, no readable text, no logos
image_alt: Studio gear shelf with an empty foam slot in a camera case and a clipboard
threads: A checkout log only needs one blank cell to know what's out: Returned.\nColumn H keeps the item ID on open rows only, so COUNTIF says Out and INDEX/MATCH pulls who has it.\nDays overdue is =MAX(0,$B$1-F5) against the as-of date.
---
Log each checkout as one row and leave Returned blank until the item comes back, then mark an item Out with `=IF(TRIM(A5)="","",IF(COUNTIF(Log!$H$5:$H$1004,TRIM(A5))>0,"Out","In"))`, where Log column H holds `=IF(TRIM(E5)="",TRIM(A5),"")` so only open rows count. Pull who has it and the due date with INDEX and MATCH on that same column, and days overdue is `=MAX(0,$B$1-F5)` against the as-of date in **B1**.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (225 workbooks, 812,925 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post.

![Items tab showing which gear is out, who has it, and days overdue](images/2026-12-01-team-05-equipment-checkout-log-who-has-each-item-and-days-overdue-countif-index-match-excel-google-sheets/equipment-checkout-status-overdue-template.png) *Items tab of a made-up photo studio's gear as of 12/01/2026: 6 of 10 items are Out, the video tripod with Dana R. is 6 days overdue and the main camera body with Eli M. 4 days, and the light kit logged out twice shows Check. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

Deposits, damage, late fees and who pays for lost gear are your own policy; the sheet only tracks dates and names. The steps are the same in Excel and Google Sheets.

1. On the **Items** tab, type each item once in **A5:B204**: a short ID such as CAM-01 and a description. Leave `*`, `?` and `~` out of IDs.
2. Type the as-of date in **B1**, such as 12/01/2026. Type `=TODAY()` instead if you want it to move with the calendar.
3. On the **Log** tab, type one row per checkout from row 5: Item ID in **A** (the dropdown lists your Items IDs), Borrowed by in **B**, Out date in **C**, Due back in **D**, and the Returned date in **E** when the item comes back.
4. Log column **H** is the open key: `=IF(TRIM(E5)="",TRIM(A5),"")`. It holds the item ID only while Returned is blank, and TRIM treats a Returned cell holding only a space as blank. See the TRIM help from [Microsoft](https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9) or [Google](https://support.google.com/docs/answer/3094140).
5. Items column **C** (Status) counts the item's open rows with COUNTIF, as above. Column **H** (Open rows) shows that count: 2 or more means the item is logged out twice. See the COUNTIF help from [Microsoft](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34) or [Google](https://support.google.com/docs/answer/3093480).
6. Column **D** (Who has it) is `=IF(C5<>"Out","",INDEX(Log!$B$5:$B$1004,MATCH(TRIM(A5),Log!$H$5:$H$1004,0))&"")`. MATCH with 0 finds the first open row from the top. See the [INDEX](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd) and [MATCH](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a) help, or Google's [INDEX](https://support.google.com/docs/answer/3098242) and [MATCH](https://support.google.com/docs/answer/3093378).
7. Columns **E** (Out since) and **F** (Due back) use the same INDEX/MATCH on Log columns C and D, guarded so a blank date stays blank.
8. Column **G** (Days overdue) is `=IF(AND(C5="Out",ISNUMBER(F5),ISNUMBER($B$1)),MAX(0,$B$1-F5),"")`. An item due on the as-of date shows 0.
9. Column **I** counts every checkout of the item. Column **J** flags an extra space in the ID, an ID listed twice, or an item out twice.
10. Read the summary in **L4:M17** and **CHECK** in **M17**. It says OK when **B1** is a date without a time, no row shows Check, every open Log row belongs to a listed item and nothing is typed below the last row read.

Related: [maintenance due by months or miles](https://tidytabs.blogspot.com/2026/11/how-to-track-maintenance-due-by-months.html), [workshop registrations and seats left](https://tidytabs.blogspot.com/2026/11/how-to-track-workshop-registrations-and.html), [overlapping bookings](https://tidytabs.blogspot.com/2026/10/how-to-find-overlapping-dates-and.html) and [cleaning up stray spaces with TRIM](https://tidytabs.blogspot.com/2026/10/how-to-clean-up-customer-list-with-trim.html).

## Example

The studio, crew and gear are made up: a small photo and video studio lending 10 items to its crew, with 12 Log rows from 11/02/2026 to 11/30/2026, as of 12/01/2026.

| Item ID | Status | Who has it | Out since | Due back | Days overdue | Check |
|---|---|---|---|---|---|---|
| CAM-01 | Out | Eli M. | 11/20/2026 | 11/27/2026 | 4 | |
| TRI-01 | In | | | | | |
| TRI-02 | Out | Dana R. | 11/18/2026 | 11/25/2026 | 6 | |
| MIC-01 | Out | Ivy C. | 11/24/2026 | 12/01/2026 | 0 | |
| MIC-02 | Out | Gus T. | 11/28/2026 | 12/05/2026 | 0 | |
| LGT-02 | Out | Finn K. | 11/25/2026 | 12/02/2026 | 0 | Check: out twice |

CAM-01's earlier checkout came back 11/08, so Eli M.'s open row counts: 4 days past 11/27/2026. TRI-02's Returned cell holds a single space; it still shows Out, 6 days overdue, and its Log row says "Note: Returned holds only spaces". MIC-02 was logged as "MIC-02 " with a trailing space and still shows Out with Gus T.

LGT-02 has two open rows, so Who has it shows the upper one (Finn K.) and both Log rows say "Check: out twice". GMB-01, a gimbal, is open on the Log, and its row says "Check: not on item list".

Summary: 10 items, 6 Out, 4 In, 2 overdue, most days overdue 6, and CHECK says Check on purpose. After fixing those rows and listing GMB-01, a copy showed 11 items, 1 overdue (CAM-01) and CHECK OK.

## Troubleshooting

### A tripod you know is out shows In
Its Returned cell probably holds a space. In LibreOffice, `=IF(COUNTIFS(Log!$A$5:$A$1004,A9,Log!$E$5:$E$1004,"")>0,"Out","In")` said In for TRI-02, and `ISBLANK` on that cell was FALSE with `LEN` 1. The TRIM open key in Log column H counts it as still out.

### An item logged with an extra space shows In
The same naive COUNTIFS said In for MIC-02 because the Log row reads "MIC-02 ". Matching on `TRIM(A5)` against the trimmed open key fixes it; the Log row then shows "Note: extra space in ID" and is still counted.

### Days overdue shows a negative number
Without MAX(0,...), an item not yet due goes below zero. In LibreOffice, the sample showed -4 for MIC-02, -6 for LGT-01 and -1 for LGT-02. Keep `MAX(0,$B$1-F5)`.

### Who has it shows 0, or Due back shows 12/30/1899
A blank borrower or a blank due date comes back from INDEX as 0. In a LibreOffice copy, the borrower showed 0 without `&""`, and a blank due date without the `IF(INDEX(...)="","",...)` guard printed as 12/30/1899.

### CHECK says Check after an ID with * or ?
COUNTIF can read `*` and `?` as wildcards. In LibreOffice, Log IDs "CAM*" and "LGT-0?" passed the not-on-list check and showed "Check: out twice", and the open rows (10) no longer matched the rows tied to an item (7). Rename those IDs without the symbols.

## Template

[Download the .xlsx](templates/tidy-tabs-equipment-checkout-log.xlsx)

**Items** holds the as-of date in **B1**, up to 200 items in rows 5 to 204 and the summary with CHECK in **L4:M17**. **Log** takes 1,000 checkouts (rows 5 to 1004). **How to use** explains each formula. It prints on US Letter: Items and Log in Landscape, How to use in Portrait.

Clear Items A5:B204 and Log A5:F1004, type your own gear and today's date in **B1**, and start logging.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
