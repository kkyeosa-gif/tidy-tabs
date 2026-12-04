---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-compare-two-versions-of-list-and.html
title: How to Compare Two Versions of a List and See What Changed in Excel and Google Sheets
labels: excel-formulas, data-cleanup, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 227 workbooks and 1,482,083 cell comparisons, 0 mismatches, 0 error values, plus the sample, the row-by-row, EXACT without TRIM and presence-only trap copies and the edge cases described in the post. Not opened in Excel or Google Sheets. The row-by-row compare flagging 5 of 6 rows, the case-insensitive `=` compare, the 2110 vs "02110" ZIP change and the non-breaking space that TRIM keeps were seen in LibreOffice Calc only.
search_description: Compare two versions of a list by ID in Excel and Google Sheets: name the changed fields and find new and removed rows. Free template.
image_prompts: A small office table with two printed customer lists laid side by side, a yellow highlighter resting across a few marked lines, a stapler and a paper clip holding a third page, realistic photo, no screens, no readable text, no logos
image_alt: Two printed customer lists side by side with highlighted lines and a yellow highlighter
threads: One inserted row and suddenly every row below it looks changed.\nLine the two lists up by ID, not row number, then compare field by field with INDEX, MATCH and TRIM.\n=COUNTIF(Old!$A$5:$A$504,TRIM(A5))=0 flags the new IDs.\nRun the same COUNTIF the other way for removed ones.
---
Line up each row with the old list by its ID, not its row number: `=IF(TRIM(INDEX(Old!B$5:B$504,MATCH(TRIM($A5),Old!$A$5:$A$504,0))&"")<>TRIM(B5&""),B$4&", ","")` names a field when its value changed. Mark new IDs with `=COUNTIF(Old!$A$5:$A$504,TRIM(A5))=0` and removed IDs with the same COUNTIF the other way, so one inserted row no longer makes every row below it look changed.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (227 workbooks, 1,482,083 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post. Every function it uses is listed in both apps' help, for example [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd) and [Google's MATCH help](https://support.google.com/docs/answer/3093378).

![New customer export rows marked Same, New or Changed with old email, phone and ZIP](images/2026-12-04-team-02-compare-two-versions-of-a-list-changed-new-removed-rows-by-id-index-match-countif-excel-google-sheets/compare-list-versions-changed-new-rows-template.png) *New tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The formulas are the same in Excel and Google Sheets. The template trims each ID once into a key column and runs MATCH once per row.

1. Paste the older export into the **Old** tab, rows 5 to 504: ID in **A**, then Name, Email, Phone, ZIP and Credit limit in **B:F**.
2. Paste the newer export into the **New** tab in the same columns. Row order does not matter.
3. Keep the field names in **B4:F4** identical on both tabs. You can rename them, but rename both.
4. Old **I** and New **O** hold the trimmed ID: `=TRIM(A5)&""`. See [Microsoft's TRIM help](https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9).
5. New **P** finds the matching old row: `=IF(O5="","",IFERROR(MATCH(O5,Old!$I$5:$I$504,0),""))`.
6. New **H:L** show the old value only when that field changed. H5 is `=IF(N($P5)=0,"",IF(TRIM(INDEX(Old!B$5:B$504,$P5)&"")=TRIM(B5&""),"",IF(TRIM(INDEX(Old!B$5:B$504,$P5)&"")="","(blank)",INDEX(Old!B$5:B$504,$P5))))`. The `&""` turns numbers into text, so in LibreOffice 18 and "18" compared equal.
7. New **G** (Status) says New, Same or "Changed:" plus the field names: `=IF(O5="","",IF(COUNTIF(Old!$I$5:$I$504,O5)=0,"New",IF(H5&I5&J5&K5&L5="","Same","Changed: "&MID(IF(H5="","",", "&B$4)&IF(I5="","",", "&C$4)&IF(J5="","",", "&D$4)&IF(K5="","",", "&E$4)&IF(L5="","",", "&F$4),3,200))))`. MID from character 3 drops the leading ", ". See [Google's COUNTIF help](https://support.google.com/docs/answer/3093480).
8. Old **G** marks IDs that are gone: `=IF(I5="","",IF(COUNTIF(New!$O$5:$O$504,I5)=0,"Removed","On new list"))`.
9. New **M** lists fields where only upper or lower case changed, using EXACT. These rows stay Same. [Microsoft's EXACT help](https://support.microsoft.com/en-us/office/exact-function-d3087698-fc15-4a15-9631-12575cf29926) says EXACT is case-sensitive.
10. Read the **Changes** tab for counts, and **CHECK** in Changes **B21** (also in New **N1**). It says OK when the ID counts add up, no row shows Check, the field names match and nothing is typed below row 504.

## Example

The sample is fictional: a candle maker's wholesale accounts, exported 06/30/2026 and again 12/01/2026.

Old tab:

| ID | Name | Email | Phone | ZIP | Credit limit | Status |
|---|---|---|---|---|---|---|
| C-101 | Ann Lee | ann@example.com | 617-555-0101 | 02108 | $500.00 | On new list |
| C-102 | Ben Ortiz | ben@example.com | 201-555-0102 | 07030 | $1,000.00 | On new list |
| C-103 | Cara Patel | cara@example.org | 312-555-0103 | 60601 | $750.00 | On new list |
| C-104 | Dev Shah | Dev@example.net | 415-555-0104 | 94103 | $1,500.00 | On new list |
| C-105 | Eve Kim | eve@example.com | 617-555-0105 | 02110 | $250.00 | On new list |
| C-106 | Finn Moss | finn@example.org | 503-555-0106 | 97201 | $400.00 | Removed |

New tab:

| ID | Name | Email | Phone | ZIP | Status | Old value shown | Case-only |
|---|---|---|---|---|---|---|---|
| C-101 | Ann Lee | ann@example.com | 617-555-0101 | 02108 | Same | | |
| C-107 | Gia Russo | gia@example.net | 718-555-0107 | 11201 | New | | |
| C-102 | Ben Ortiz | ben.ortiz@example.com | 201-555-0199 | 07030 | Changed: Email, Phone | ben@example.com, 201-555-0102 | |
| C-103 | Cara Patel (trailing space) | cara@example.org | 312-555-0103 | 60601 | Same | | |
| C-104 | Dev Shah | dev@example.net | 415-555-0104 | 94103 | Same | | Email |
| C-105 | Eve Kim | eve@example.com | 617-555-0105 | 2110 (number) | Changed: ZIP | 02110 | |

Credit limit is left out of this table to fit; it did not change on any matched row (C-107's is $600.00). The Changes tab shows New 1, Changed 2, Same 3, Removed 1, one case-only change, and CHECK OK. New **N2** reads "2 changed, 1 new, 1 removed".

Shortcuts get it wrong. In a LibreOffice copy of the sample:

| Method | Result |
|---|---|
| Row 5 vs row 5: `=IF(OR(Old!A5<>A5,Old!B5<>B5,...),"Changed","Same")` | 5 of 6 rows Changed (every row from the inserted C-107 down) |
| Lined up by ID, compared with EXACT, no TRIM | 4 Changed (adds Cara's trailing space and Dev's case change) |
| Presence only, `COUNTIF(Old!$A$5:$A$504,A5)>0` | 5 on both, 1 new, nothing about the 2 changed rows |
| Template | 2 changed, 1 new, 1 removed |

The presence-only method is the one from [compare two lists and find what is missing](https://tidytabs.blogspot.com/2026/10/how-to-compare-two-lists-and-find.html). It answers who is on each list, not what changed.

## Troubleshooting

### A ZIP shows Changed: ZIP but looks the same
One export dropped the leading zero, so 02110 became the number 2110. In LibreOffice, "02110" vs 2110 compared as different, which is right: the data did change. Format the ZIP column as text before pasting, as in [keep leading zeros in ZIP codes](https://tidytabs.blogspot.com/2026/09/how-to-keep-leading-zeros-in-excel-zip.html).

### A row shows Changed: Name but the names match
A non-breaking space from a web page or PDF is hiding in the cell, and TRIM does not remove it. On an ID it makes that row New and its old row Removed. Clean it with [remove non-breaking spaces](https://tidytabs.blogspot.com/2026/10/how-to-remove-non-breaking-spaces-in.html).

### Row check says "Check: ID listed twice"
The same ID appears twice on one tab, and only the first Old row is compared. Fix or merge the duplicate; [remove duplicates but keep the most recent](https://tidytabs.blogspot.com/2026/12/how-to-remove-duplicates-but-keep-most.html) shows one way.

### CHECK says Check and no row is flagged
Look at Changes **B19** and **B20**. B19 counts field names that differ between the tabs (Phone on Old, Mobile on New); B20 counts entries typed below row 504, which the formulas do not read.

### An ID with * or ? never matches
COUNTIF reads * ? and ~ as wildcards; in LibreOffice, `"C-1*"` counted all 6 sample IDs. Leave those characters out of IDs. A numeric ID like "0103" also will not match 103, so keep IDs in one form on both exports.

## Template

[Download the .xlsx](templates/tidy-tabs-compare-list-versions.xlsx)

**Old** and **New** each take 500 rows with five fields. New also shows the old value of each changed field, colors changed cells orange and new rows green, and lists case-only changes. **Changes** has the counts per status and per field and CHECK. **How to use** explains each formula. All tabs print on US Letter.

Clear Old A5:F504 and New A5:F504, then paste your own exports.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
