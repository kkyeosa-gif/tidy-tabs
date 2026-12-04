# Handoff 02: tidy-tabs-compare-list-versions.xlsx (topic 2)

Slug: 2026-12-04-team-02-compare-two-versions-of-a-list-changed-new-removed-rows-by-id-index-match-countif-excel-google-sheets
Download: `templates/tidy-tabs-compare-list-versions.xlsx` (built by `compare_list_versions()`, SCR/builders/02_compare_list_versions.py; SCR = /tmp/claude-0/-home-user-tidy-tabs/15a94e44-aa24-594b-81b0-58d7a43ad3fe/scratchpad). Test record: tasks/briefs.md "2026-12-04 템플릿 제작/검증 — Topic 2".

All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a candle maker's wholesale accounts; example.com / example.net / example.org addresses and 555-01xx phone numbers).

## Tabs (in order): Old, New, Changes, How to use

### Old
- A1:A2 italic notes. Header row 4. Rows **5 to 504** (500 rows).
- Yellow inputs: A ID | B Name | C Email | D Phone | E ZIP | F Credit limit ($ format). Header names B4:F4 are editable (keep the same names and order as New).
- Formulas (gray): G Status (Removed / On new list) | H Row check (OK / Check: no ID / Check: ID listed twice) | I ID (trimmed).
- Removed rows are red across A:G.

### New
- A1:A2 italic notes. **M1 "CHECK" / N1 `=Changes!B21`**; M2 "Summary" / N2 "2 changed, 1 new, 1 removed".
- Header row 4: A ID | B Name | C Email | D Phone | E ZIP | F Credit limit | G Status | H Old Name | I Old Email | J Old Phone | K Old ZIP | L Old Credit limit | M Case-only change (EXACT) | N Row check | O ID (trimmed) | P Old row #. Rows 5 to 504.
- H:L show the old value only when that field changed ("(blank)" if the old cell was empty). Headers H4:L4 are `="Old "&B$4` etc.
- Colors: changed cells in B:F orange; New rows green (A:G); Status Changed orange; M orange when filled; Check red.

### Changes (counts, column B; notes in C)
B5 IDs on the Old tab | B6 IDs on the New tab | B7 New (ID only on New) | B8 Changed | B9 Same | B10 Removed (ID only on Old) | B11 Same, but upper/lower case changed | B12:B16 "<field> changed" (one per field; labels follow New B4:F4) | B17 Old IDs + New - Removed - New IDs (should be 0) | B18 Rows showing Check (Old and New) | B19 Field names that differ (Old B4:F4 vs New B4:F4) | B20 Typed below row 504 (not read) | **B21 CHECK**.

## Exact formula text (row 5)
- Old I5 / New O5 (ID key): `=TRIM(A5)&""`
- New P5 (Old row #): `=IF(O5="","",IFERROR(MATCH(O5,Old!$I$5:$I$504,0),""))`
- New H5 (Old Name if changed; I5:L5 the same on C:F): `=IF(N($P5)=0,"",IF(TRIM(INDEX(Old!B$5:B$504,$P5)&"")=TRIM(B5&""),"",IF(TRIM(INDEX(Old!B$5:B$504,$P5)&"")="","(blank)",INDEX(Old!B$5:B$504,$P5))))`
- New G5 (Status): `=IF(O5="","",IF(COUNTIF(Old!$I$5:$I$504,O5)=0,"New",IF(H5&I5&J5&K5&L5="","Same","Changed: "&MID(IF(H5="","",", "&B$4)&IF(I5="","",", "&C$4)&IF(J5="","",", "&D$4)&IF(K5="","",", "&E$4)&IF(L5="","",", "&F$4),3,200))))`
- New M5 (case-only): `=IF(N($P5)=0,"",MID(IF(AND(H5="",NOT(EXACT(TRIM(INDEX(Old!B$5:B$504,$P5)&""),TRIM(B5&"")))),", "&B$4,"")&IF(AND(I5="",NOT(EXACT(TRIM(INDEX(Old!C$5:C$504,$P5)&""),TRIM(C5&"")))),", "&C$4,"")&IF(AND(J5="",NOT(EXACT(TRIM(INDEX(Old!D$5:D$504,$P5)&""),TRIM(D5&"")))),", "&D$4,"")&IF(AND(K5="",NOT(EXACT(TRIM(INDEX(Old!E$5:E$504,$P5)&""),TRIM(E5&"")))),", "&E$4,"")&IF(AND(L5="",NOT(EXACT(TRIM(INDEX(Old!F$5:F$504,$P5)&""),TRIM(F5&"")))),", "&F$4,""),3,200))`
- New N5 (Row check): `=IF(O5="",IF(TRIM(B5&C5&D5&E5&F5)="","","Check: no ID"),IF(COUNTIF($O$5:$O$504,O5)>1,"Check: ID listed twice","OK"))` (Old H5 the same on I)
- Old G5 (Status): `=IF(I5="","",IF(COUNTIF(New!$O$5:$O$504,I5)=0,"Removed","On new list"))`
- Changes B5 `=COUNTIF(Old!$I$5:$I$504,"?*")`; B6 `=COUNTIF(New!$O$5:$O$504,"?*")`; B7 `=COUNTIF(New!$G$5:$G$504,"New")`; B8 `=COUNTIF(New!$G$5:$G$504,"Changed*")`; B9 `"Same"`; B10 `=COUNTIF(Old!$G$5:$G$504,"Removed")`; B11 `=COUNTIF(New!$M$5:$M$504,"?*")`
- Changes B12 `=SUMPRODUCT(--(New!$H$5:$H$504<>""))` (B13:B16 on I:L); A12 `=New!B4&" changed"`
- Changes B17 `=B5+B7-B10-B6`; B18 `=COUNTIF(Old!$H$5:$H$504,"Check*")+COUNTIF(New!$N$5:$N$504,"Check*")`; B19 `=SUMPRODUCT(--(TRIM(Old!$B$4:$F$4&"")<>TRIM(New!$B$4:$F$4&"")))`; B20 `=COUNTA(Old!A505:F3000)+COUNTA(New!A505:F3000)`
- Changes B21 (CHECK): `=IF(AND(B17=0,B18=0,B19=0,B20=0),"OK","Check")`

Short forms for the post (reading only; the template uses the key columns and fixed ranges above):
- Is the ID new? `=IF(COUNTIF(Old!$A$5:$A$504,TRIM(A5))=0,"New","")`; removed (on Old): `=IF(COUNTIF(New!$A$5:$A$504,TRIM(A5))=0,"Removed","")`
- Old value of one field by ID: `=INDEX(Old!C$5:C$504,MATCH(TRIM($A5),Old!$A$5:$A$504,0))`
- Did Email change? `=IF(TRIM(INDEX(Old!C$5:C$504,MATCH(TRIM($A5),Old!$A$5:$A$504,0))&"")<>TRIM(C5&""),"Email changed","")`
- The topic's one-cell Status (run as a trap column on the sample, same text as G on all 6 rows): `=IF(TRIM(A5)="","",IF(COUNTIF(Old!$A$5:$A$504,TRIM(A5))=0,"New",IF(changes="","Same","Changed: "&LEFT(changes,LEN(changes)-2))))` where changes = one `IF(TRIM(INDEX(Old!B$5:B$504,MATCH(TRIM($A5),Old!$A$5:$A$504,0))&"")<>TRIM(B5&""),B$4&", ","")` per field joined with &. Note: this form trims the New ID only, so an Old ID with a stray space would not match; the template trims both sides through the key columns.
- Case check: `=EXACT(old,new)`.

## Sample rows (fictional)
Old (export 06/30/2026):
| ID | Name | Email | Phone | ZIP | Credit limit | Status |
|---|---|---|---|---|---|---|
| C-101 | Ann Lee | ann@example.com | 617-555-0101 | 02108 | $500.00 | On new list |
| C-102 | Ben Ortiz | ben@example.com | 201-555-0102 | 07030 | $1,000.00 | On new list |
| C-103 | Cara Patel | cara@example.org | 312-555-0103 | 60601 | $750.00 | On new list |
| C-104 | Dev Shah | Dev@example.net | 415-555-0104 | 94103 | $1,500.00 | On new list |
| C-105 | Eve Kim | eve@example.com | 617-555-0105 | 02110 | $250.00 | On new list |
| C-106 | Finn Moss | finn@example.org | 503-555-0106 | 97201 | $400.00 | **Removed** |

New (export 12/01/2026):
| ID | Name | Email | Phone | ZIP | Credit limit | Status | Old value shown | Case-only |
|---|---|---|---|---|---|---|---|---|
| C-101 | Ann Lee | ann@example.com | 617-555-0101 | 02108 | $500.00 | Same | | |
| C-107 | Gia Russo | gia@example.net | 718-555-0107 | 11201 | $600.00 | **New** | | |
| C-102 | Ben Ortiz | ben.ortiz@example.com | 201-555-0199 | 07030 | $1,000.00 | **Changed: Email, Phone** | Old Email ben@example.com, Old Phone 201-555-0102 | |
| C-103 | "Cara Patel " (trailing space) | cara@example.org | 312-555-0103 | 60601 | $750.00 | Same | | |
| C-104 | Dev Shah | dev@example.net | 415-555-0104 | 94103 | $1,500.00 | Same | | Email |
| C-105 | Eve Kim | eve@example.com | 617-555-0105 | 2110 (number) | $250.00 | **Changed: ZIP** | Old ZIP 02110 | |

Old row # (P): 1, blank, 2, 3, 4, 5. Row check: OK on all 12 rows.

## Numbers the post may quote (LibreOffice recalculation of the shipped file)
- IDs on Old 6, IDs on New 6.
- **New 1 (C-107), Changed 2 (C-102 Email and Phone; C-105 ZIP), Same 3, Removed 1 (C-106).**
- Same but upper/lower case changed: 1 (C-104 Email, shown in M; not counted as Changed).
- Per field: Name 0, Email 1, Phone 1, ZIP 1, Credit limit 0.
- B17 0; rows showing Check 0; field names that differ 0; typed below row 504 0; **CHECK OK**.
- N2 text: "2 changed, 1 new, 1 removed".

## Traps (LibreOffice results, scratch copy of the sample; extra columns not in the template)
- Row by row `=IF(OR(Old!A5<>A5,Old!B5<>B5,Old!C5<>C5,Old!D5<>D5,Old!E5<>E5,Old!F5<>F5),"Changed","Same")` on rows 5 to 10: **5 of 6 rows "Changed"** (only C-101 Same; every row from the inserted C-107 down). The real answer: 2 changed, 1 new, 1 removed. A positional per-field list (`IF(Old!B5<>B5,B$4&", ","")...`) names all five fields on each of those 5 rows.
- Lined up by ID but compared with EXACT and no TRIM: **4 changed** (adds C-103's trailing space and C-104's case-only change).
- Presence only (`COUNTIF(Old!$A$5:$A$504,A5)>0`, the method in the compare-two-lists post): 5 rows "On both", 1 New, and nothing about the 2 changed rows.
- Plain `=` ignores case: `=Old!C8=New!C9` (Dev@example.net vs dev@example.net) = TRUE; `=EXACT(Old!C8,New!C9)` = FALSE.
- `=Old!B7=New!B8` ("Cara Patel" vs "Cara Patel ") = FALSE without TRIM.
- `=Old!E9=New!E10` ("02110" vs the number 2110) = FALSE; `="18"=18` = FALSE; `=TRIM("18"&"")=TRIM(18&"")` = TRUE.
- Wildcard: `=COUNTIF(Old!A5:A10,"C-1*")` = 6 (so * ? ~ in IDs are read as wildcards; template note says leave them out).
- Do not say CHECK catches a wrong formula elsewhere; it checks that IDs add up, no ID problems, field names match and nothing is below row 504.

## Edge results worth a Troubleshooting line (LibreOffice)
- Rows inserted, deleted, reversed or sorted by name: same 1 new / 2 changed / 3 same / 1 removed.
- Spaces before or after values or IDs, and double spaces inside ("Ann  Lee"): Same (TRIM). ID " c-102 " matches C-102 (case and spaces ignored).
- A non-breaking space (from a web page or PDF) is not removed by TRIM: "Ann Lee" + non-breaking space shows Changed: Name; an ID with one shows as New and its old row as Removed. Link the non-breaking-space post.
- ZIP lost its leading zero (2110 vs "02110"): Changed: ZIP. All six ZIPs as numbers: 3 changed (02108, 07030, 02110), 3 same. Link the keep-leading-zeros post.
- Number vs text: "18" vs 18, 18.5 vs "18.5", 18 vs 18.0 are Same; "18.50" vs 18.5, "018" vs 18, "$18.00" vs 18, 18 vs 18.25 are Changed.
- Dates: same date Same; a different date Changed; a real date vs the same date typed as text ("01/05/2027") Changed.
- Blank becoming filled shows "(blank)" as the old value; filled becoming blank or spaces shows the old value; an old 0 becoming blank: Changed, old value 0.
- Numeric IDs: 1001 (number) vs "1001" (text) match; "0103" vs 103 do not (New + Removed).
- Duplicate ID on a tab: both rows "Check: ID listed twice", only the first Old row is compared, CHECK Check (sample + one duplicate on each tab: B18 4).
- Data with a blank ID: "Check: no ID", CHECK Check.
- Field names renamed on both tabs: Status uses the New names (e.g. "Changed: E-mail, Tel"). Old "Phone" vs New "Mobile": B19 1, CHECK Check. "name " vs "Name" counts as the same name.
- Entries typed below row 504: counted in B20, CHECK Check.
- 500 vs 500 rows (50 field edits, 20 removed, 20 new, shuffled): New 20, Changed 47, Same 433, Removed 20, CHECK OK.
- Empty template: all 0, CHECK OK. Old only: 6 Removed. New only: 6 New.

## How to use tab
12 numbered lines: the two paste areas; field names on both tabs; the ID key and Old row # (P5 formula); the old-value formula (H5) and why TRIM(...&""); Status (G5) and MID(...,3,200); Old Status (G5); case-only column M (EXACT) and when it matters; why not row 5 vs row 5 (5 of 6 vs 2); Row check; CHECK; leading zeros and dates; leave * ? ~ out of IDs and the non-breaking-space note. Then "Sample data is fictional (example.com addresses, 555 phone numbers)...", "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets.", "Google Sheets: File > Import > Upload this .xlsx."

## Print
US Letter: Old portrait (9 pages, rows to 504, header row 4 repeated), New landscape (10 pages, A:P fit one page wide, header row 4 repeated), Changes portrait 1 page, How to use portrait 1 page; no error text in the PDF.

## Help links (functions used)
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- INDEX: https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd and https://support.google.com/docs/answer/3098242
- MATCH: https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a and https://support.google.com/docs/answer/3093378
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- EXACT: https://support.microsoft.com/en-us/office/exact-function-d3087698-fc15-4a15-9631-12575cf29926 and https://support.google.com/docs/answer/3094073
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- IFERROR: https://support.microsoft.com/en-us/office/iferror-function-c526fd07-caeb-47b8-8bb6-63f3e417f611 and https://support.google.com/docs/answer/3093304
- MID: https://support.microsoft.com/en-us/office/mid-midb-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028 and https://support.google.com/docs/answer/3094129
- LEFT (topic's one-cell form only): https://support.microsoft.com/en-us/office/left-leftb-functions-9203d2d2-7960-479b-84c6-1ea52b99640c and https://support.google.com/docs/answer/3094079
- LEN (topic's one-cell form only): https://support.microsoft.com/en-us/office/len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb and https://support.google.com/docs/answer/3094081
- AND: https://support.microsoft.com/en-us/office/and-function-5f19b2e8-e1df-4408-897a-ce285a19e9d9 and https://support.google.com/docs/answer/3093301
- COUNTA: https://support.microsoft.com/en-us/office/counta-function-7dc98875-d5c1-46f1-9a82-53f3219e2509 and https://support.google.com/docs/answer/3093991
- SUMPRODUCT: https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e and https://support.google.com/docs/answer/3094294
- N (not in the topic list; checked by the builder 12/04/2026: Microsoft HEAD 200, redirects to support.microsoft.com/en-us/excel/functions/n-function; Google GET title "N - Google Docs Editors Help"): https://support.microsoft.com/en-us/office/n-function-a624cad1-3635-4208-b54a-29733d1278c9 and https://support.google.com/docs/answer/3093357
- NOT (same check, redirects to .../excel/functions/not-function; title "NOT - Google Docs Editors Help"): https://support.microsoft.com/en-us/office/not-function-9cfc6011-a054-40c7-a140-cd4ba2d87d77 and https://support.google.com/docs/answer/3093305

Related Tidy Tabs posts: [keep leading zeros in ZIP codes](https://tidytabs.blogspot.com/2026/09/how-to-keep-leading-zeros-in-excel-zip.html), [compare two lists and find what is missing](https://tidytabs.blogspot.com/2026/10/how-to-compare-two-lists-and-find.html), [compare two price lists](https://tidytabs.blogspot.com/2026/11/how-to-compare-two-price-lists-and-see.html), [remove duplicates but keep the most recent](https://tidytabs.blogspot.com/2026/12/how-to-remove-duplicates-but-keep-most.html), [remove non-breaking spaces](https://tidytabs.blogspot.com/2026/10/how-to-remove-non-breaking-spaces-in.html).

## Hero (scripts/make-heroes.py)
`render(short_sheet_copy(src, "New", 10, "clv"), "New", hide_cols="OP", name="clv")`: header row 4 and the 6 sample rows; Status Same / New / Changed: Email, Phone / Same / Same / Changed: ZIP, orange changed cells, old values in I, J, K, "Email" in M, N1 CHECK OK and N2 "2 changed, 1 new, 1 removed". Alternative: Changes rows 1 to 21.

## Test totals
227 recalculated workbooks, 1,482,083 cell comparisons, 0 mismatches, 0 error values (26 edge-case workbooks, 200 random sets seed 1 to 200, the shipped file itself). Mutation check: 3 wrong templates x 26 edge workbooks, 4,110 / 129 / 68 mismatches. Harness: SCR/t2/harness.py, SCR/t2/cases.py, SCR/t2/mut.py, SCR/t2/trap.py; PDF SCR/t2/pdf/tidy-tabs-compare-list-versions.pdf.
