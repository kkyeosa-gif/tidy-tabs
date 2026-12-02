# Handoff 2026-12-02: templates built and tested (LibreOffice Calc 24.2.7.2 only)

Topics: tasks/team-topics-2026-12-02.md. Hooks: tasks/hooks-2026-12-02.md. Test record: tasks/briefs.md "2026-12-02 템플릿 제작/검증". Nothing was opened in Excel or Google Sheets.


## Topic 1
# Handoff 01: tidy-tabs-party-rsvp-headcount.xlsx (topic 1)

All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a print shop's client holiday open house; invented surnames). Function: `party_rsvp_headcount` (SCR/builders/01_party_rsvp_headcount.py).

## Tabs (in order): Guest list, Summary, How to use

### Guest list
- A1:A3 italic notes. J1 "Headcount" / **K1 `=Summary!B14`**; J2 "CHECK" / **K2 `=Summary!B24`**.
- Header row 4: A Name on invitation | B RSVP | C Adults | D Kids | E Chicken | F Salmon | G Vegetarian | H Kids meal | I Status | J Coming | K Check | L Notes (allergies, plus-ones). Rows **5 to 204** (200 invitations). Yellow inputs A:H and L; gray formulas I:K.
- B has a Yes/No dropdown (warning only: typed "Y", "yes " are allowed and cleaned). C:H warn on anything other than a whole number 0 or more.
- Status colors: Yes green, No reply orange, Check red; K Check rows red.

### Summary
- B1 Event "Client holiday open house", B2 Event date 12/11/2026, B3 RSVP by 12/04/2026 (yellow, typed, used in no formula).
- Header A5:C5 "Replies, people and meals / Value / How it is counted".
- B6 Invitations listed; B7 Yes; B8 No; B9 No reply; B10 Reply is not Yes or No (Check); B11 Still to chase (No reply + Check); B12 Adults coming; B13 Kids coming; **B14 Headcount (sum of Coming)**; B15 Adults + kids minus headcount (should be 0); B16:B19 Chicken / Salmon / Vegetarian / Kids meal (Yes rows) (labels follow the Guest list E4:H4 headers); B20 Meals total; B21 Meals minus headcount (should be 0); B22 Guest rows showing Check; B23 Typed below row 204 (not read); **B24 CHECK**.

## Exact formula text (row 5)
- Status I5: `=IF(TRIM(A5)="","",IF(TRIM(B5)="","No reply",IF(OR(LOWER(TRIM(B5))="yes",LOWER(TRIM(B5))="y"),"Yes",IF(OR(LOWER(TRIM(B5))="no",LOWER(TRIM(B5))="n"),"No","Check"))))`
- Coming J5: `=IF(I5="Yes",SUM(C5:D5),IF(I5="","",0))`
- Check K5: `=IF(TRIM(A5)="",IF(COUNTA(B5:H5,L5)=0,"","Check: no name"),IF(I5="Check","Check: reply is not Yes or No",IF(I5<>"Yes","",IF(COUNTA(C5:H5)>COUNT(C5:H5),"Check: number typed as text",IF(MIN(C5:H5)<0,"Check: number below 0",IF(SUM(C5:H5)<>SUMPRODUCT(INT(C5:H5)),"Check: not a whole number",IF(SUM(C5:D5)=0,"Check: no count",IF(SUM(E5:H5)<>SUM(C5:D5),"Check meals: "&SUM(E5:H5)&" for "&SUM(C5:D5)&" people","OK"))))))))`
- Summary B6: `=COUNTIF('Guest list'!$I$5:$I$204,"?*")`; B7 `=COUNTIF('Guest list'!$I$5:$I$204,"Yes")`; B8 `"No"`; B9 `"No reply"`; B10 `"Check"` (same COUNTIF); B11 `=B9+B10`
- Summary B12: `=SUMIFS('Guest list'!$C$5:$C$204,'Guest list'!$I$5:$I$204,"Yes")`; B13 same on `$D$5:$D$204`
- Summary B14: `=SUM('Guest list'!$J$5:$J$204)`; B15 `=B12+B13-B14`
- Summary B16: `=SUMIFS('Guest list'!$E$5:$E$204,'Guest list'!$I$5:$I$204,"Yes")` (B17 F, B18 G, B19 H); A16 `='Guest list'!E4&" (Yes rows)"`
- Summary B20 `=SUM(B16:B19)`; B21 `=B20-B14`; B22 `=COUNTIF('Guest list'!$K$5:$K$204,"Check*")`; B23 `=COUNTA('Guest list'!A205:L3000)`
- Summary B24: `=IF(AND(B15=0,B21=0,B22=0,B23=0),"OK","Check")`

Short forms for the post (reading only; the template uses fixed ranges to row 204):
- Clean reply: `=IF(TRIM(B5)="","No reply",IF(OR(LOWER(TRIM(B5))="yes",LOWER(TRIM(B5))="y"),"Yes",IF(OR(LOWER(TRIM(B5))="no",LOWER(TRIM(B5))="n"),"No","Check")))`
- People coming: `=SUMIFS(C:C,I:I,"Yes")+SUMIFS(D:D,I:I,"Yes")`
- One meal: `=SUMIFS(E:E,I:I,"Yes")`

## Sample rows (fictional)
| Name | RSVP typed | Adults | Kids | Chicken | Salmon | Veg | Kids meal | Status | Coming | Check | Note |
|---|---|---|---|---|---|---|---|---|---|---|---|
| Lopez household | Yes | 2 | 1 | 1 | 1 | 0 | 1 | Yes | 3 | OK | |
| Patel | "yes " (trailing space) | 2 | 0 | 0 | 1 | 1 | 0 | Yes | 2 | OK | One guest has a nut allergy |
| Chen | No | 2 | 0 | | | | | No | 0 | | Sends regards |
| Walsh | (blank) | 1 | 0 | | | | | No reply | 0 | | Emailed invite 11/20 |
| Ortiz | Y | 1 | 0 | 1 | 0 | 0 | 0 | Yes | 1 | OK | |
| Reyes | Yes | 3 | 2 | 2 | 0 | 0 | 2 | Yes | 5 | Check meals: 4 for 5 people | |
| Kim | Maybe | 2 | 0 | | | | | Check | 0 | Check: reply is not Yes or No | Will know by 12/04 |

## Numbers the post may quote (LibreOffice recalculation of the shipped file)
- Invitations 7; Yes 4; No 1; No reply 1; Check 1; still to chase 2.
- Adults coming 8; kids coming 3; **headcount 11**.
- Chicken 4, Salmon 2, Vegetarian 1, Kids meal 3; meals total 10; meals minus headcount -1.
- Guest rows showing Check 2; **CHECK = Check** (on purpose: Kim's Maybe and Reyes's 4 meals for 5 people).
- After fixing (Reyes salmon 1, Kim No), scratch copy: No 2, Check 0, still to chase 1, headcount 11, salmon 3, meals total 11, meals minus headcount 0, **CHECK OK**.

## Traps (LibreOffice results, scratch copy of the sample)
- `=COUNTIF(B5:B204,"Yes")` = **2** (counts invitations, and misses "yes " and "Y").
- `=SUMIFS(C5:C204,B5:B204,"Yes")+SUMIFS(D5:D204,B5:B204,"Yes")` = **8** people vs **11** after cleaning.
- `=SUM(C5:D204)`-style total of every row = **16** (counts No, No reply and Maybe parties).
- `=COUNTIF(B6,"Yes")` on Patel's "yes " = 0.
- Meal totals on the typed reply (`SUMIFS(E,B,"Yes")` etc.): chicken 3, salmon 1, vegetarian 0, kids meal 3 vs 4, 2, 1, 3.
- Do not say CHECK catches a wrong formula elsewhere; it checks meals vs people, Check rows and rows below 204.

## Edge results worth a Troubleshooting line (LibreOffice)
- "Yes" with a non-breaking space (pasted from email/form) shows Check, not Yes (TRIM does not remove it).
- A Yes row with no adults or kids: "Check: no count"; meals left blank: "Check meals: 0 for 2 people".
- A count typed as text "2": "Check: number typed as text", and the 2 is not counted until retyped.
- Meals on a No / No reply / Maybe row are ignored in every total.
- Renaming E4:H4 renames the Summary meal labels.

## How to use tab
12 numbered lines: inputs, the Status formula, Coming, the Summary SUMIFS, why not COUNTIF "Yes" (2 invitations / 8 people vs 4 and 11), the Check list, CHECK (sample shows Check on purpose), still to chase, renaming meals, the non-breaking space, the dropdown and number warnings, and a line that venue, alcohol and other rules are up to the venue and caterer; then "Sample data is fictional", "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets.", "Google Sheets: File > Import > Upload this .xlsx."

## Print
US Letter: Guest list landscape (6 pages, rows to 204, header row 4 repeated), Summary portrait 1 page, How to use portrait 1 page; fit to one page wide; no error text in the PDF.

## Help links (functions used)
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- LOWER: https://support.microsoft.com/en-us/office/lower-function-3f21df02-a80c-44b2-afaf-81358f9fdeb4 and https://support.google.com/docs/answer/3094083
- OR: https://support.microsoft.com/en-us/office/or-function-7d17ad14-8700-4281-b308-00b131e22af0 and https://support.google.com/docs/answer/3093306
- AND: https://support.microsoft.com/en-us/office/and-function-5f19b2e8-e1df-4408-897a-ce285a19e9d9 and https://support.google.com/docs/answer/3093301
- SUM: https://support.microsoft.com/en-us/office/sum-function-043e1c7d-7726-4e80-8f32-07b23e057f89 and https://support.google.com/docs/answer/3093669
- SUMIFS: https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b and https://support.google.com/docs/answer/3238496
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- COUNTA: https://support.microsoft.com/en-us/office/counta-function-7dc98875-d5c1-46f1-9a82-53f3219e2509 and https://support.google.com/docs/answer/3093991
- SUMPRODUCT: https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e and https://support.google.com/docs/answer/3094294
- INT: https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef and https://support.google.com/docs/answer/3093490
- COUNT (not in the topic list; checked by the builder 12/02/2026: Microsoft HEAD 200, Google GET title "COUNT - Google Docs Editors Help"): https://support.microsoft.com/en-us/office/count-function-a59cd7fc-b623-4d93-87a4-d23bf411294c and https://support.google.com/docs/answer/3093620
- MIN (same check, title "MIN - Google Docs Editors Help"): https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152 and https://support.google.com/docs/answer/3094017

## Hero (scripts/make-heroes.py)
`render(short_sheet_copy(src, "Guest list", 11, "rsvp"), "Guest list", hide_cols="L", name="rsvp")`: header row 4 and the 7 sample rows, columns A:K; shows the cleaned Status ("yes " and "Y" as Yes), Coming, the "Check meals: 4 for 5 people" row and Headcount 11 / CHECK in J1:K2. Alternative: Summary rows 1 to 24, no hidden columns.

Paths: builder SCR/builders/01_party_rsvp_headcount.py; harness SCR/t1/harness.py, SCR/t1/cases.py, SCR/t1/extra.py, SCR/t1/mut_trap.py; PDF SCR/t1/pdf/tidy-tabs-party-rsvp-headcount.pdf (SCR = /tmp/claude-0/-home-user-tidy-tabs/87c585c8-687b-5ba8-86fc-0a31f36e47d2/scratchpad).


## Topic 2
All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a gift shop's holiday orders, December 2026). Function: `repeat_rows_by_quantity` (SCR/builders/02_repeat_rows_by_quantity.py). File: templates/tidy-tabs-repeat-rows-by-quantity.xlsx.

### Tabs (in order): Orders, Labels, How to use

#### Orders
- A1, A2 italic notes. G1 "CHECK", **H1 `=Labels!I13`** (shows Check in the sample on purpose); G2 "Labels", H2 `=Labels!I5` (8).
- Header row 4: A Order # | B Item | C Qty | D Recipient or note | E Row check | F Labels | G Start | H Label numbers. Rows **5 to 204** (yellow A:D; Qty has a whole-number >= 0 data validation set to warning only).
- Row check values: (blank row) | Check: no item | Check: qty is text | Check: blank qty | Check: qty below 0 | Check: whole number | No labels (qty 0) (orange) | OK. Check rows red.

#### Labels
- A1, A2 italic notes (A2: copy A4:F and paste as values only for a mail merge).
- Header row 4: A Label # | B Orders row | C Order # | D Item | E Recipient or note | F Label. Rows **5 to 1004** (formulas only). Label cells that start "1 " (first label of each line) are light blue.
- Totals and checks H4:I4 header; I5 Labels needed; I6 Label rows on this tab (1,000); I7 Labels that do not fit; I8 Labels made; I9 Order rows with labels; I10 Order rows with qty 0; I11 Order rows showing Check; I12 Typed below Orders row 204; **I13 CHECK**.

### Exact formula text (row 5)
- Orders E5: `=IF(AND(TRIM(A5)="",TRIM(B5)="",C5="",TRIM(D5)=""),"",IF(TRIM(B5)="","Check: no item",IF(ISTEXT(C5),"Check: qty is text",IF(C5="","Check: blank qty",IF(C5<0,"Check: qty below 0",IF(C5<>INT(C5),"Check: whole number",IF(C5=0,"No labels (qty 0)","OK")))))))`
- Orders F5 (Labels): `=IF(E5="","",IF(E5="OK",C5,0))`
- Orders G5 (Start): `=SUM($F$4:F4)+1` (G6 `=SUM($F$4:F5)+1`; F4 is the header text, which SUM skips)
- Orders H5 (Label numbers): `=IF(E5<>"OK","",IF(F5=1,G5&"",G5&" to "&(G5+F5-1)))`
- Labels A5 (Label #): `=IF(ROWS($A$5:A5)>$I$5,"",ROWS($A$5:A5))`
- Labels B5 (Orders row): `=IF(A5="","",COUNTIF(Orders!$G$5:$G$204,"<="&A5))`
- Labels C5 (Order #): `=IF(B5="","",IF(INDEX(Orders!$A$5:$A$204,B5)="","",INDEX(Orders!$A$5:$A$204,B5)))`; D5 the same on `Orders!$B$5:$B$204`; E5 on `Orders!$D$5:$D$204`
- Labels F5 (Label): `=IF(B5="","",A5-INDEX(Orders!$G$5:$G$204,B5)+1&" of "&INDEX(Orders!$C$5:$C$204,B5))`
- Labels I5 `=SUM(Orders!$F$5:$F$204)`; I6 `=ROWS(A5:A1004)`; I7 `=MAX(0,I5-I6)`; I8 `=COUNTIF(B5:B1004,">0")`; I9 `=COUNTIF(Orders!$F$5:$F$204,">0")`; I10 `=COUNTIF(Orders!$E$5:$E$204,"No labels*")`; I11 `=COUNTIF(Orders!$E$5:$E$204,"Check*")`; I12 `=COUNTA(Orders!A205:D3000)`
- Labels I13 (CHECK): `=IF(AND(I7=0,I8=I5,I11=0,I12=0),"OK","Check")`

Short forms for the post (reading only; the template uses the fixed ranges above):
- Start: `=SUM($F$4:F4)+1`
- Which order row a label belongs to: `=COUNTIF(Orders!$G$5:$G$204,"<="&A5)`
- Item for that label: `=INDEX(Orders!$B$5:$B$204,B5)`
- "2 of 3": `=A5-INDEX(Orders!$G$5:$G$204,B5)+1&" of "&INDEX(Orders!$C$5:$C$204,B5)`
Note for the writer: the topic plan had Start `=SUM($C$4:C4)+1` straight from Qty. The template sums the cleaned Labels column F instead (trap 3 below shows why). If the post wants a one-column version, say a text, decimal or negative Qty must be fixed first.

### Sample rows (fictional)
| Order # | Item | Qty | Recipient or note | Row check | Labels | Start | Label numbers |
| 1001 | Candle gift box | 3 | Dana Brooks | OK | 3 | 1 | 1 to 3 |
| 1002 | Mug | 0 | Out of stock: refunded | No labels (qty 0) | 0 | 4 | |
| 1003 | Soap bar | 2 | Luis Romero | OK | 2 | 4 | 4 to 5 |
| 1004 | Ornament | "2" (text) | Priya Shah | Check: qty is text | 0 | 6 | |
| 1005 | Card | 1 | Priya Shah | OK | 1 | 6 | 6 |
| 1006 | Tea tin | (blank) | Ken Walters | Check: blank qty | 0 | 7 | |
| 1007 | Tote | 2 | Maggie Lin | OK | 2 | 7 | 7 to 8 |

### Numbers the post may quote (LibreOffice recalculation of the shipped file)
Labels tab (Label # | Orders row | Order # | Item | Recipient | Label):
- 1 | 1 | 1001 | Candle gift box | Dana Brooks | 1 of 3
- 2 | 1 | 1001 | Candle gift box | Dana Brooks | 2 of 3
- 3 | 1 | 1001 | Candle gift box | Dana Brooks | 3 of 3
- 4 | 3 | 1003 | Soap bar | Luis Romero | 1 of 2
- 5 | 3 | 1003 | Soap bar | Luis Romero | 2 of 2
- 6 | 5 | 1005 | Card | Priya Shah | 1 of 1
- 7 | 7 | 1007 | Tote | Maggie Lin | 1 of 2
- 8 | 7 | 1007 | Tote | Maggie Lin | 2 of 2
Totals: labels needed 8, label rows 1,000, do not fit 0, labels made 8, order rows with labels 4, qty 0 rows 1, Check rows 2, typed below 0, **CHECK = Check** (on purpose). After typing the number 2 for Ornament and Tea tin: **12 labels**, CHECK OK; Ornament 6-7, Card 8, Tea tin 9-10, Tote 11-12 (Candle 1-3, Soap 4-5 unchanged).

### Trap numbers (scratch copies, LibreOffice only)
1. Running end total + MATCH: End `=SUM($C$5:C5)` = 3, 3, 5, 5, 6, 6, 8; `=INDEX(Orders!$B$5:$B$204,MATCH(A5,Orders!$J$5:$J$204,1))` gives labels 1-12: #N/A, #N/A, Mug, Mug, Ornament, Tea tin, Tea tin, 0, 0, 0, 0, 0. Every item is wrong: the 0-quantity Mug gets two labels. Adding +1 to the MATCH: #N/A, #N/A, Soap bar, Soap bar, Card, Tote, Tote, #REF! (from label 8).
2. A Qty typed as text: `=SUM(C5:C204)` = 8 while the sheet reads 10 (3+0+2+"2"+1+2); the Ornament silently gets no labels in a plain version; the template's Row check shows Check: qty is text and CHECK shows Check.
3. Start straight from Qty with 2, 2.5, -1, 3: Start 1, 3, 5.5, 4.5; labels "1 of 2", "2 of 2", "1 of 2.5", "2 of 2.5", "0.5 of -1", and the valid Qty 3 line got **no labels**, while labels needed (5) = labels made (5). The template gives the Qty 2 and Qty 3 lines 5 labels and flags the other two.

### Help links (functions used; from tasks/team-topics-2026-12-02.md, HEAD/GET 200 on 12/01/2026 per the researcher)
- SUM: https://support.microsoft.com/en-us/office/sum-function-043e1c7d-7726-4e80-8f32-07b23e057f89 and https://support.google.com/docs/answer/3093669
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- INDEX: https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd and https://support.google.com/docs/answer/3098242
- ROWS: https://support.microsoft.com/en-us/office/rows-function-b592593e-3fc2-47f2-bec1-bda493811597 and https://support.google.com/docs/answer/3093382
- ISTEXT: https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665 and https://support.google.com/docs/answer/3093297
- INT: https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef and https://support.google.com/docs/answer/3093490
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- AND: https://support.microsoft.com/en-us/office/and-function-5f19b2e8-e1df-4408-897a-ce285a19e9d9 and https://support.google.com/docs/answer/3093301
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- MAX: https://support.microsoft.com/en-us/office/max-function-e0012414-9ac8-4b34-9a47-73e662c08098 and https://support.google.com/docs/answer/3094013
- COUNTA: https://support.microsoft.com/en-us/office/counta-function-7dc98875-d5c1-46f1-9a82-53f3219e2509 and https://support.google.com/docs/answer/3093991
- MATCH (trap only, not in the template): https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a and https://support.google.com/docs/answer/3093378

### Wording notes for the post
- Works in: plain functions only (no VBA, Power Query, SEQUENCE or other dynamic arrays). Checked in LibreOffice Calc 24.2 only.
- Labels follow the Orders list order; sort Orders first for another order.
- For a mail merge, copy the Labels tab and Paste special > Values only (How to use line 9). Not tested with any mail merge tool.
- Up to 200 order lines and 1,000 labels; I7 shows how many do not fit.

### (d) make-heroes.py suggestion
Best single view: **Labels!A1:I13** (labels 1 to 8 with "1 of 3" numbering and the Totals and checks block; no columns hidden; hide rows 14 and below with compact_copy("Labels", 13, ...), and replace A1/A2 with short labels such as "Labels: one row per item, filled from the Orders tab (fictional sample)" and "Orders row = COUNTIF(Start, \"<=\"&label #)"). Second panel / step image: **Orders!A1:H11** (the 7 order lines with Row check, Labels, Start, Label numbers; shows the red "Check: qty is text" and "Check: blank qty" and the orange qty 0 row), compact_copy("Orders", 11, ...), no columns hidden (or hide F if space is tight). Caption source: "PDF export from LibreOffice Calc 24.2". Hero not rendered by me; trial PDF page images in scratch: SCR/t02/pdf/p0.png (Orders), p4.png (Labels), p20.png (How to use).


## Topic 3
All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional: 12 replies to a pottery studio's fall wheel-throwing class feedback form (November 2026). Function: `survey_rating_scores` (SCR/builders/03_survey_rating_scores.py). File: templates/tidy-tabs-survey-rating-scores.xlsx.

### Tabs (in order): Summary, Responses, Scale, How to use

**Summary**
- A1, A2 italic notes. H1 "CHECK", **I1 `=B25`**.
- Header row 4: A Question | B Answered | C Average score | D Top-2-box | E Bottom-2-box | F Skipped (N/A) | G Blank | H Not on scale | I Top-2 bar | J:P one column per Scale label (header `=IF(Scale!$A$5="","(label 1)",Scale!$A$5)` and so on to A11).
- Rows **5 to 14** = Responses columns B to K (Q1 to Q10).
- Totals and checks A16:B16 header; B17 Responses (rows with anything typed); B18 Answers on the scale, all questions; B19 Skipped (N/A), all questions; B20 Not on scale, all questions (fix these); B21 Label counts minus answered (must be 0); B22 Scale labels OK (need 4 to 7); B23 Scale rows showing Check; B24 Answers typed below row 504 (not read); **B25 CHECK**.

**Responses**
- A1, A2 italic notes. Header row 4: A Timestamp or name | B:K question text (yellow input area; Q5 to Q10 headers empty) | L Answers in row | M Not on scale | N Row check. Rows **5 to 504** (yellow A:K).

**Scale**
- A1, A2 italic notes. Header row 4: A Answer label | B Score | C Score used | D Label check | E Group. Rows **5 to 11** (yellow A:B; sample uses 5 to 9). A13 "Skip answer (N/A)", **B13 = N/A** (yellow), D13 check.

### Exact formula text (row 5)
- Summary A5: `=IF(AND(Responses!B$4="",COUNTA(Responses!B$5:B$504)=0),"",IF(Responses!B$4="","(no question text)",Responses!B$4))`
- **Summary B5 (Answered):** `=IF(A5="","",SUMPRODUCT(COUNTIF(Responses!B$5:B$504,Scale!$A$5:$A$11)*(Scale!$D$5:$D$11="OK")))`
- **Summary C5 (Average score):** `=IF(N(B5)=0,"",ROUND(SUMPRODUCT(COUNTIF(Responses!B$5:B$504,Scale!$A$5:$A$11)*Scale!$C$5:$C$11)/B5,2))`
- **Summary D5 (Top-2-box):** `=IF(N(B5)=0,"",SUMPRODUCT(COUNTIF(Responses!B$5:B$504,Scale!$A$5:$A$11)*(Scale!$E$5:$E$11="Top 2"))/B5)`
- Summary E5 (Bottom-2-box): `=IF(N(B5)=0,"",SUMPRODUCT(COUNTIF(Responses!B$5:B$504,Scale!$A$5:$A$11)*(Scale!$E$5:$E$11="Bottom 2"))/B5)`
- Summary F5: `=IF(A5="","",IF(Scale!$D$13="OK",COUNTIF(Responses!B$5:B$504,Scale!$B$13),0))`
- Summary G5: `=IF(A5="","",$B$17-COUNTA(Responses!B$5:B$504))`
- Summary H5: `=IF(A5="","",COUNTA(Responses!B$5:B$504)-B5-F5)`
- Summary I5: `=IF(D5="","",REPT("█",ROUND(D5*20,0)))`
- Summary J5: `=IF(OR(A5="",Scale!$D$5<>"OK"),"",COUNTIF(Responses!B$5:B$504,Scale!$A$5))` (K5 to P5 use Scale A6 to A11 and D6 to D11)
- Summary B17 `=COUNT(Responses!$L$5:$L$504)`; B21 `=SUM(J5:P14)-SUM(B5:B14)`; B24 `=COUNTA(Responses!A505:K5000)`; **B25 `=IF(AND(B20=0,B21=0,B22>=4,B23=0,B24=0),"OK","Check")`**
- Scale C5: `=IF(D5="OK",B5,0)`
- Scale D5: `=IF(AND(A5="",B5=""),"",IF(A5="","Check: score without a label",IF(NOT(ISNUMBER(B5)),"Check: score blank or text",IF(LEN(A5)<>LEN(TRIM(A5)),"Check: extra space in label",IF(COUNTIF($A$5:$A$11,A5)>1,"Check: label listed twice",IF(COUNTIF($B$5:$B$11,B5)>1,"Check: score listed twice","OK"))))))`
- Scale E5: `=IF(OR(D5<>"OK",COUNTIF($D$5:$D$11,"OK")<4),"",IF(B5>=LARGE($B$5:$B$11,2),"Top 2",IF(B5<=SMALL($B$5:$B$11,2),"Bottom 2","")))`
- Scale D13: `=IF(B13="","",IF(COUNTIF($A$5:$A$11,B13)>0,"Check: also a scale label","OK"))`
- Responses L5: `=IF(COUNTA(A5:K5)=0,"",COUNTA(B5:K5))`
- Responses M5: `=IF(L5="","",L5-SUMPRODUCT(COUNTIF(B5:K5,Scale!$A$5:$A$11)*(Scale!$D$5:$D$11="OK"))-IF(Scale!$D$13="OK",COUNTIF(B5:K5,Scale!$B$13),0))`
- Responses N5: `=IF(L5="","",IF(M5>0,"Check: answer not on the scale",IF(L5=0,"Note: no answers","")))`
- Short form for the post's answer-first line (gave the same values on the 5-label sample in a scratch copy): answered `=SUMPRODUCT(COUNTIF(B5:B504,Scale!A5:A9))`, average `=ROUND(SUMPRODUCT(COUNTIF(B5:B504,Scale!A5:A9)*Scale!B5:B9)/answered,2)`, top-2-box `=(COUNTIF(B5:B504,"Strongly agree")+COUNTIF(B5:B504,"Agree"))/answered`.

### Final sample values (LibreOffice Calc 24.2.7.2)
| Question | Answered | Average | Top-2-box | Bottom-2-box | N/A | Blank | Not on scale | SD / D / N / A / SA |
|---|---|---|---|---|---|---|---|---|
| Q1 The class was worth the price | 9 | 3.44 | 55.6% | 33.3% | 1 | 1 | 1 | 1 / 2 / 1 / 2 / 3 |
| Q2 The instructor explained each step clearly | 11 | 4.45 | 90.9% | 0.0% | 0 | 1 | 0 | 0 / 0 / 1 / 4 / 6 |
| Q3 The studio had the tools I needed | 11 | 3.27 | 45.5% | 27.3% | 1 | 0 | 0 | 1 / 2 / 3 / 3 / 2 |
| Q4 I would sign up for another class | 11 | 4.27 | 81.8% | 0.0% | 0 | 1 | 0 | 0 / 0 / 2 / 4 / 5 |

- Totals: responses 12, answers on the scale 42, skipped 2, not on scale 1, label counts minus answered 0, Scale labels OK 5, Scale checks 0, typed below 0, **CHECK = Check (on purpose)**: Responses B11 (11/20/2026 9:14 AM) is "Agree " with a trailing space; N11 shows "Check: answer not on the scale".
- After fixing B11 to "Agree": Q1 answered 10, average 3.50, top-2-box 60.0%, bottom-2-box 30.0%; answers on the scale 43, not on scale 0, CHECK OK. Typing "agree" in lower case gave the same (LibreOffice).
- Top-2 bar lengths: Q1 11 blocks, Q2 18, Q3 9, Q4 16.
- Scale Group: Strongly disagree and Disagree = Bottom 2, Neutral blank, Agree and Strongly agree = Top 2.

### Trap numbers (scratch copy, LibreOffice only)
- `COUNTIF(B5:B504,"*agree*")` on Q1 = 9 of COUNTA 11 -> **81.8%** vs **55.6%** (it counts Disagree x2, Strongly disagree x1 and the "Agree "). Q3: 8 / 12 = 66.7% vs 45.5%.
- `AVERAGE(B5:B504)` on the text answers = **#DIV/0!**.
- Right counts over COUNTA instead of answered: Q1 top-2 45.5%, average 2.82 (vs 55.6% and 3.44).
- `COUNTIF(B5:B504,"Agree")` on Q1 = 2: the trailing-space "Agree " is not counted (it shows as Not on scale 1).

### Fictional-sample note
"Sample data is fictional: 12 replies to a pottery studio's fall class feedback form, November 2026." (How to use, same wording.) No real business, person or survey.

### Help links (from tasks/team-topics-2026-12-02.md, checked 200 by the researcher on 12/01/2026)
- SUMPRODUCT: https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e and https://support.google.com/docs/answer/3094294
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- COUNTA: https://support.microsoft.com/en-us/office/counta-function-7dc98875-d5c1-46f1-9a82-53f3219e2509 and https://support.google.com/docs/answer/3093991
- ROUND: https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c and https://support.google.com/docs/answer/3093440
- AVERAGE (for the trap): https://support.microsoft.com/en-us/office/average-function-047bac88-d466-426c-a32b-8f33eb960cf6 and https://support.google.com/docs/answer/3093615
- IF / AND / OR / TRIM / SUM: as listed in the topic file.
- Also used in the template but not in the topic file's link list (taken from earlier published posts, not re-checked by this builder): LARGE https://support.microsoft.com/en-us/office/large-function-3af0af19-1190-42bb-bb8b-01672ec00a64 ; SMALL https://support.microsoft.com/en-us/office/small-function-17da8222-7c82-42b2-961b-14c45384df07 and https://support.google.com/docs/answer/3094050 ; REPT https://support.microsoft.com/en-us/office/rept-function-04c4d778-e712-43b4-9c15-d656582bb061. The post does not need to link these.
- Nothing in this template needs Excel 2019 or 365 (no MAXIFS/MINIFS or newer function). Do not claim COUNTIF case handling or the wildcard behavior in Excel or Sheets beyond what the help pages say; our results are LibreOffice only.

### Hero suggestion (scripts/make-heroes.py)
`short_sheet_copy(src, "Summary", 8, "survey")` then `render(..., "Summary", hide_cols="OP", name="survey")`: header row 4 plus Q1 to Q4 (rows 5 to 8) with Answered, Average, Top-2-box, Bottom-2-box, N/A, Blank, Not on scale (Q1's 1 in red), the green Top-2 bars and the label counts for Strongly disagree to Strongly agree (O and P are the empty "(label 6)" / "(label 7)" columns). Rows 1 to 2 include the CHECK cell (Check, red) which is the honest state of the sample. Alternative: Responses, last row 16, `hide_cols="FGHIJK"` (the 12 replies with "Agree " flagged in N11).


## Topic 4
# Handoff 04: tidy-tabs-lot-pick-by-expiration.xlsx (topic 4)

Slug: 2026-12-02-team-04-which-lot-to-use-first-by-expiration-date-fefo-skip-empty-and-expired-minifs-index-match-excel-google-sheets
Download: `templates/tidy-tabs-lot-pick-by-expiration.xlsx` (built by `lot_pick_by_expiration()`, SCR/builders/04_lot_pick_by_expiration.py).
tested_in: LibreOffice Calc 24.2.7.2 (headless recalculation; 434 workbooks, 743,442 cell comparisons, 0 mismatches). Not opened in Excel or Google Sheets.
All values below were recalculated in LibreOffice Calc 24.2.7.2 only. The sample is fictional (a small honey and pantry maker); say so once.

## Tabs (in order): Lots, Pick, How to use
### Lots (portrait)
- B1 As-of date (yellow): 12/02/2026, typed. C1 note: =TODAY() also works but then the answers change every day.
- Row 4 headers; rows 5 to 304: A Item | B Lot | C Expires | D Qty on hand (yellow) | E Usable key (item|date) | F Days left | G Status (gray formulas).
### Pick (landscape)
- B1 shows the as-of date (`=Lots!$B$1`). Row 4 headers; rows 5 to 104: A Item (dropdown of Lots items) | B Need (yellow) | C Use by (earliest usable) | D Lot to pull first | E Qty in that lot | F Short after this lot | G Usable lots | H Usable qty, all lots | I Short after all usable lots | J Status.
- Totals and checks L4:M17, CHECK in **M17**.
### How to use (portrait, 12 numbered lines + "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets." + Sheets import line).

## Exact formula text (row 5)
- Pick C5 (stored in the file as `_xlfn.MINIFS`; show it as MINIFS in the post):
  `=IF(TRIM(A5)="","",IF(ISNUMBER(Lots!$B$1),MINIFS(Lots!$C$5:$C$304,Lots!$A$5:$A$304,TRIM(A5),Lots!$D$5:$D$304,">0",Lots!$C$5:$C$304,">="&Lots!$B$1),0))`
  - core for the post: `=MINIFS(Lots!$C$5:$C$304,Lots!$A$5:$A$304,A5,Lots!$D$5:$D$304,">0",Lots!$C$5:$C$304,">="&Lots!$B$1)`
  - cell format `mm/dd/yyyy;;` (a 0 result shows blank, not 12/30/1899)
- Lots E5: `=IF(AND(ISNUMBER(C5),ISNUMBER(D5),ISNUMBER($B$1)),IF(AND(D5>0,C5>=$B$1),A5&"|"&C5,""),"")` (short: `=IF(AND(D5>0,C5>=$B$1),A5&"|"&C5,"")`). The key holds the date as a serial number, e.g. `Honey 12 oz|46428` for 02/10/2027.
- Pick D5: `=IF(TRIM(A5)="","",IF(C5=0,"No usable lot",INDEX(Lots!$B$5:$B$304,MATCH(TRIM(A5)&"|"&C5,Lots!$E$5:$E$304,0))&""))` (short: `=IF(C5=0,"No usable lot",INDEX(Lots!$B$5:$B$304,MATCH(A5&"|"&C5,Lots!$E$5:$E$304,0)))`)
- Pick E5: `=IF(N(C5)=0,"",INDEX(Lots!$D$5:$D$304,MATCH(TRIM(A5)&"|"&C5,Lots!$E$5:$E$304,0)))`
- Pick F5: `=IF(OR(TRIM(A5)="",NOT(ISNUMBER(B5))),"",MAX(0,B5-N(E5)))` (short: `=MAX(0,B5-E5)`)
- Pick G5: `=IF(TRIM(A5)="","",IF(ISNUMBER(Lots!$B$1),COUNTIFS(Lots!$A$5:$A$304,TRIM(A5),Lots!$D$5:$D$304,">0",Lots!$C$5:$C$304,">="&Lots!$B$1),0))`
- Pick H5: same with `SUMIFS(Lots!$D$5:$D$304,Lots!$A$5:$A$304,TRIM(A5),Lots!$D$5:$D$304,">0",Lots!$C$5:$C$304,">="&Lots!$B$1)`
- Pick I5: `=IF(OR(TRIM(A5)="",NOT(ISNUMBER(B5))),"",MAX(0,B5-H5))`
- Pick J5: `=IF(TRIM(A5)="",IF(TRIM(B5)="","","Check: no item"),IF(NOT(ISNUMBER(Lots!$B$1)),"Check: as-of date (Lots B1)",IF(COUNTIF(Lots!$A$5:$A$304,TRIM(A5))=0,"Check: not on the Lots tab",IF(NOT(ISNUMBER(B5)),"Check: need missing or text",IF(B5<=0,"Check: need 0 or below",IF(C5=0,"No usable lot",IF(F5=0,"OK",IF(G5>1,"Also pull the next lot","Short: no other usable lot"))))))))`
- Lots F5: `=IF(AND(ISNUMBER(C5),ISNUMBER($B$1)),C5-$B$1,"")`
- Lots G5: `=IF(AND(TRIM(A5)="",TRIM(B5)="",C5="",D5=""),"",IF(NOT(ISNUMBER($B$1)),"Check: as-of date in B1",IF(TRIM(A5)="","Check: no item",IF(LEN(A5)<>LEN(TRIM(A5)),"Check: extra space in item",IF(TRIM(B5)="","Check: no lot number",IF(NOT(ISNUMBER(C5)),"Check: expires missing or text",IF(NOT(ISNUMBER(D5)),"Check: qty missing or text",IF(D5<0,"Check: qty below 0",IF(COUNTIFS($A$5:$A$304,A5,$B$5:$B$304,B5)>1,"Check: lot listed twice",IF(C5<$B$1,"Expired",IF(D5=0,"Empty","OK")))))))))))`
- Pick M5 `=IF(AND(ISNUMBER(Lots!B1),Lots!B1>=1),IF(INT(Lots!B1)=Lots!B1,"OK","Check: has a time"),"Check")`; M6 `=SUMPRODUCT((TRIM(A5:A104)<>"")*1)`; M7 `=COUNT(E5:E104)`; M8 `=COUNTIF(D5:D104,"No usable lot")`; M9 `=COUNTIF(J5:J104,"Also pull*")`; M10 `=COUNTIF(I5:I104,">0")`; M11 `=COUNTIF(J5:J104,"Check*")`; M12 to M14 COUNTIF of Lots G for "OK", "Expired", "Empty"; M15 `=COUNTIF(Lots!$G$5:$G$304,"Check*")`; M16 `=COUNTA(A105:B2000)+COUNTA(Lots!A305:D3000)`; **M17 CHECK** `=IF(AND(M5="OK",M11=0,M15=0,M16=0),"OK","Check")`.

## Sample rows (fictional, as of 12/02/2026)
| Item | Lot | Expires | Qty | Days left | Status |
|---|---|---|---|---|---|
| Honey 12 oz | L-0412 | 03/15/2027 | 24 | 103 | OK |
| Honey 12 oz | L-0388 | 11/30/2026 | 6 | -2 | Expired |
| Honey 12 oz | L-0399 | 01/20/2027 | 0 | 49 | Empty |
| Honey 12 oz | L-0405 | 02/10/2027 | 10 | 70 | OK |
| Granola 1 lb | G-219 | 12/20/2026 | 0 | 18 | Empty |
| Granola 1 lb | G-221 | 12/20/2026 | 15 | 18 | OK |
| Granola 1 lb | G-230 | 12/20/2026 | 8 | 18 | OK |
| Strawberry jam 8 oz | J-77 | 11/25/2026 | 4 | -7 | Expired |
| Apple butter 8 oz | A-15 | 12/02/2026 | 5 | 0 | OK |
| Apple butter 8 oz | A-18 | 01/05/2027 | 12 | 34 | OK |

## Numbers the post may quote (LibreOffice recalculation of the shipped file)
| Item | Need | Use by | Lot | Qty in lot | Short after this lot | Usable lots | Usable qty | Short after all | Status |
|---|---|---|---|---|---|---|---|---|---|
| Honey 12 oz | 12 | 02/10/2027 | L-0405 | 10 | 2 | 2 | 34 | 0 | Also pull the next lot |
| Granola 1 lb | 6 | 12/20/2026 | G-221 | 15 | 0 | 2 | 23 | 0 | OK |
| Strawberry jam 8 oz | 3 | (blank) | No usable lot | | 3 | 0 | 0 | 3 | No usable lot |
| Apple butter 8 oz | 4 | 12/02/2026 | A-15 | 5 | 0 | 2 | 17 | 0 | OK |
| Salsa verde 16 oz | 2 | (blank) | No usable lot | | 2 | 0 | 0 | 2 | Check: not on the Lots tab |

Summary M5:M17: OK, 5, 3, 2, 1, 2, 1, 6, 2, 2, 0, 0, **CHECK = Check** (on purpose: Salsa verde is not on the Lots tab; delete that row and CHECK is OK). Usable keys: `Honey 12 oz|46461`, `Honey 12 oz|46428`, `Granola 1 lb|46376` (twice), `Apple butter 8 oz|46358`, `Apple butter 8 oz|46392`.
Workflow line (extra edge workbook e33, 0 mismatches): L-0405 qty set to 0 after pulling it: Lots G8 shows Empty and Honey (need 2) moves to L-0412, 03/15/2027, 24 in lot, 1 usable lot, OK.

## Traps (LibreOffice Calc 24.2.7.2, scratch copy of the sample, Pick O:V, not in the template)
- Plain `=MINIFS(Lots!$C$5:$C$304,Lots!$A$5:$A$304,A5)`: Honey **11/30/2026 = L-0388, expired** (template: L-0405 02/10/2027); Granola 12/20/2026 = **G-219, 0 on hand**; Jam 11/25/2026 = J-77, expired; Salsa (no lots) **0, displayed 12/30/1899** in a plain mm/dd/yyyy cell, and the lot lookup **#N/A**.
- MINIFS with `">0"` only (no date criterion): still Honey L-0388 (expired).
- Correct MINIFS date but the lot looked up on an item|date key without the stock filter: Granola **G-219** (empty lot listed first with the same date). The filter has to be in the key, not just in MINIFS.
- `">"&Lots!$B$1` instead of `">="`: Apple butter A-15 (expires on the as-of date) is skipped for A-18 01/05/2027. Post: "change >= to > if your rule says a lot is done on its date".
- `MINIFS` written to .xlsx without the `_xlfn.` prefix (openpyxl): **#NAME?** on all 5 rows in Calc. (Only relevant as a builder note; readers typing MINIFS in an app do not see this.)
- As-of typed as text "12/02/2026" before the fix: #N/A in Lot, Qty, Short and Status on 3 rows (Calc read the criterion as a date, the key did not). The template now shows "Check: as-of date (Lots B1)" instead.

## Edge results worth a Troubleshooting line (LibreOffice)
- Expiry typed as text "02/10/2027": MINIFS skips the lot (Honey -> L-0412), Lots Status "Check: expires missing or text".
- "Honey 12 oz " with a trailing space on the Lots tab: that lot is never picked; Status "Check: extra space in item". Extra spaces or different case in Pick A ("  honey 12 OZ ") are fine (TRIM, case ignored in Calc).
- Two usable lots with the same earliest date: the one listed higher wins (G-221 over G-230; reversed order gives G-230).
- Need larger than the lot: "Also pull the next lot" with Short after this lot; need larger than all usable stock: Short after all usable lots (Honey need 50: 40 and 16).
- As-of date with a time (3:00 PM): a lot expiring that day at midnight counts as Expired; M5 shows "Check: has a time".
- Item not on the Lots tab: "Check: not on the Lots tab" (Salsa).
- Qty as text "10" or negative: skipped and flagged.

## How to use tab (summary)
1 Lots A5:D304; 2 as-of B1 (>= means a lot expiring that day is usable; =TODAY() option); 3 Pick A5:B104, dropdown, case ignored; 4 C5 MINIFS formula and the mm/dd/yyyy;; format; 5 Usable key E5; 6 D5 INDEX/MATCH, ties go to the first listed; 7 E/F/G/H/I; 8 Pick statuses and "lower Qty on hand after you pull, at 0 it shows Empty and Pick moves on"; 9 Lots statuses, text dates skipped; 10 CHECK M17 (sample Check on purpose: Salsa); 11 no * ? ~ in item names, MINIFS needs Excel 2019 or Microsoft 365; 12 no food-safety or donation judgment: follow your label and your state or local food rules.

## Print
US Letter. Lots portrait, Pick landscape, both fit to 1 page wide with row 4 repeated; How to use portrait. PDF 9 pages (Lots 5, Pick 3, How to use 1), no error values or ###.

## Help links (functions used; from tasks/team-topics-2026-12-02.md)
- MINIFS: https://support.microsoft.com/en-us/office/minifs-function-6ca1ddaa-079b-4e74-80cc-72eef32e6599 and https://support.google.com/docs/answer/7014063
- INDEX: https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd and https://support.google.com/docs/answer/3098242
- MATCH: https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a and https://support.google.com/docs/answer/3093378
- COUNTIFS: https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842 and https://support.google.com/docs/answer/3256550
- SUMIFS: https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b and https://support.google.com/docs/answer/3238496
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- MAX: https://support.microsoft.com/en-us/office/max-function-e0012414-9ac8-4b34-9a47-73e662c08098 and https://support.google.com/docs/answer/3094013
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- AND: https://support.microsoft.com/en-us/office/and-function-5f19b2e8-e1df-4408-897a-ce285a19e9d9 and https://support.google.com/docs/answer/3093301
- OR: https://support.microsoft.com/en-us/office/or-function-7d17ad14-8700-4281-b308-00b131e22af0 and https://support.google.com/docs/answer/3093306
- ISNUMBER (Microsoft IS functions page, same as ISTEXT): https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665 (no Google ISNUMBER link in the topic file; Google's ISTEXT page 3093297 is a different function, do not use it for ISNUMBER)
- COUNTA / SUMPRODUCT / INT links are in the topic file if the post mentions the summary cells. N, NOT, LEN, COUNT have no link in the topic file (not needed in the post body).

## Hero (scripts/make-heroes.py)
Sheet "Pick", rows 1 to 9 (header row 4, the 5 sample rows; hide rows 2 and 3 or relabel A2), hide columns G, H (Usable lots, Usable qty) and K:M (gap + summary) so A Item through J Status reads left to right: Need, Use by, Lot to pull first, Qty in that lot, Short after this lot, Short after all usable lots, Status. Suggested call in the 12-01 style:
`render(compact_copy(src, "Pick", 9, "lpe", labels={"A2": "Use by = earliest expiration with stock that is not expired (fictional sample, as of 12/02/2026)"}), "Pick", hide_cols="GHKLM", name="lpe")`
Alternative second image (Lots, rows 4 to 14, all columns) shows Expired / Empty / OK next to the usable key. Suggested file name: which-lot-to-use-first-by-expiration-template.png.

## Not for the post
Anything about Excel or Google Sheets behavior (text as-of date, case in criteria, wildcards); food safety, sell-by, donation, recalls or inventory costing (FIFO cost stays dropped); more than 300 lots or 100 pick rows; numeric item names; GUI typing or dropdown use.


## Topic 5
# Handoff 05: tidy-tabs-time-clock-punch-hours.xlsx (topic 5)

All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a bakery cafe's two employees, Ana and Ben, Mon 11/30 to Wed 12/02/2026); say so once. Function: `time_clock_punch_hours` (SCR/builders/05_time_clock_punch_hours.py).

## Tabs (in order): Punches, Weekly, How to use

### Punches
- A1, A2 italic notes. J1 "CHECK", **K1 = Weekly!O17**; J2 "Rows to check", K2 = Weekly!O8+Weekly!O9+Weekly!O10.
- Header row 4: A Employee | B Punch (date and time) | C Name (trimmed) | D Day | E Seconds key | F Punch # in day | G In / Out | H Hours since last punch | I Hours worked | J Day check | K Row check. Rows **5 to 2004** (yellow A:B). B format mm/dd/yyyy h:mm AM/PM.
- Day check values: Missing punch; Check: under 5 min after last punch; blank.
- Row check values: OK; Check: no name; Check: no punch time; Check: punch is text; Check: no date on punch; Check: same punch twice.

### Weekly
- A1 "Week starts", **B1 = 11/30/2026** (yellow; typed, no TODAY), C1 note; A2 italic note.
- Header row 4: A Employee | B:H the 7 dates (Mon 11/30 ... Sun 12/06, formulas) | I Week total | J Days with a missing punch | K Punches this week | L Check. Rows **5 to 34** (yellow A).
- N4:O4 "Totals and checks / Value"; O5 Week starts (B1); O6 Punch rows typed; O7 Punch rows OK; O8 Rows showing Check (not counted); O9 Rows on a day with a missing punch; O10 Punches under 5 min after the last one; O11 OK punches in the week; O12 Of those, employees listed here; O13 Hours in the week, Punches tab; O14 Hours in the week, this table; O15 Employee rows showing Check; O16 Typed below row 2004 or 34 (not read); **O17 CHECK**.

## Exact formula text (row 5)
- Punches C5: `=TRIM(A5)`
- Punches D5: `=IF(K5<>"OK","",INT(B5))`
- Punches E5: `=IF(ISNUMBER(B5),ROUND(B5*86400,0),"")`
- Punches F5: `=IF(D5="","",COUNTIFS($C$5:$C$2004,C5,$D$5:$D$2004,D5,$E$5:$E$2004,"<="&E5))`
- Punches G5: `=IF(F5="","",IF(ISODD(F5),"In","Out"))`
- Punches H5: `=IF(OR(F5="",F5=1),"",(E5-_xlfn.MAXIFS($E$5:$E$2004,$C$5:$C$2004,C5,$D$5:$D$2004,D5,$E$5:$E$2004,"<"&E5))/3600)` (shown in the app as MAXIFS)
- Punches I5: `=IF(G5="Out",ROUND(H5,2),"")`
- Punches J5: `=IF(D5="","",IF(ISODD(COUNTIFS($C$5:$C$2004,C5,$D$5:$D$2004,D5)),"Missing punch",IF(AND(F5>1,H5<5/60),"Check: under 5 min after last punch","")))`
- Punches K5: `=IF(AND(C5="",B5=""),"",IF(C5="","Check: no name",IF(B5="","Check: no punch time",IF(NOT(ISNUMBER(B5)),"Check: punch is text",IF(B5<1,"Check: no date on punch",IF(COUNTIFS($C$5:C5,C5,$E$5:E5,E5)>1,"Check: same punch twice","OK"))))))`
- Weekly B4: `=IF($O$5="OK",$B$1+0,"Day 1")` (C4 `+1` ... H4 `+6`, format ddd mm/dd)
- Weekly B5: `=IF(OR(TRIM($A5)="",$O$5<>"OK"),"",ROUND(SUMIFS(Punches!$I$5:$I$2004,Punches!$C$5:$C$2004,TRIM($A5),Punches!$D$5:$D$2004,B$4),2))`
- Weekly I5: `=IF(B5="","",ROUND(SUM(B5:H5),2))`
- Weekly J5: `=IF(B5="","",SUMPRODUCT(MOD(COUNTIFS(Punches!$C$5:$C$2004,TRIM($A5),Punches!$D$5:$D$2004,$B$4:$H$4),2)))`
- Weekly K5: `=IF(B5="","",COUNTIFS(Punches!$C$5:$C$2004,TRIM($A5),Punches!$D$5:$D$2004,">="&$B$1,Punches!$D$5:$D$2004,"<"&$B$1+7))`
- Weekly L5: `=IF(TRIM(A5)="","",IF(SUMPRODUCT(--(TRIM($A$5:$A$34)=TRIM(A5)))>1,"Check: listed twice",IF($O$5<>"OK","Check: week start (B1)",IF(J5>0,"Missing punch","OK"))))`
- Weekly O5: `=IF(AND(ISNUMBER(B1),B1>=1),IF(INT(B1)=B1,"OK","Check: has a time"),"Check")`
- Weekly O9: `=COUNTIF(Punches!$J$5:$J$2004,"Missing punch")`; O11: `=IF(O5<>"OK","",COUNTIFS(Punches!$D$5:$D$2004,">="&B1,Punches!$D$5:$D$2004,"<"&B1+7))`; O12: `=IF(O5<>"OK","",SUM(K5:K34))`; O13: `=IF(O5<>"OK","",ROUND(SUMIFS(Punches!$I$5:$I$2004,Punches!$D$5:$D$2004,">="&B1,Punches!$D$5:$D$2004,"<"&B1+7),2))`; O14: `=IF(O5<>"OK","",ROUND(SUM(I5:I34),2))`; O16: `=COUNTA(Punches!A2005:B5000)+COUNTA(A35:A300)`
- Weekly O17: `=IF(O5<>"OK","Check",IF(AND(O8=0,O9=0,O10=0,O11=O12,ROUND(O13-O14,2)=0,O15=0,O16=0),"OK","Check"))`

Short forms for the post (reading only; the template uses $5:$2004 ranges and the seconds key in E):
- Day: `=INT(B5)`
- Punch # in day: `=COUNTIFS(C:C,C5,D:D,D5,E:E,"<="&E5)` (person, same day, at or before this punch)
- In or Out: `=IF(ISODD(F5),"In","Out")`
- Hours on an Out row: `=ROUND((E5-MAXIFS(E:E,C:C,C5,D:D,D5,E:E,"<"&E5))/3600,2)`
- Missing punch: `=IF(ISODD(COUNTIFS(C:C,C5,D:D,D5)),"Missing punch","")`
- Hours per person per day: `=SUMIFS(Punches!I:I,Punches!C:C,$A5,Punches!D:D,B$4)`
The topic file's `"<="&B5` on the date-time itself also numbered the punches right in LibreOffice; the template uses whole seconds (E) because the raw date-time version flagged an exactly-5-minute gap as under 5 minutes and rounded 1.135 hours to 1.13 (see record). Say "whole seconds so the comparison is exact", not anything about Excel.

## Sample rows (fictional, Punches A:B, in this order)
| Ana | 11/30/2026 8:00 AM |
| Ben | 11/30/2026 8:30 AM |
| Ana | 11/30/2026 12:00 PM |
| Ana | 11/30/2026 12:30 PM |
| Ben | 11/30/2026 4:30 PM |
| Ana | 11/30/2026 4:30 PM |
| Ana | 12/01/2026 8:02 AM |
| Ben | 12/01/2026 9:00 AM |
| Ben | 12/01/2026 1:00 PM |
| Ben | 12/01/2026 1:45 PM |
| Ana | 12/01/2026 4:15 PM |
| Ana | 12/02/2026 7:58 AM |
| Ben | 12/02/2026 9:00 AM |
| Ana | 12/02/2026 12:01 PM |
| Ana | 12/02/2026 12:31 PM |
| Ana | 12/02/2026 4:29 PM |
| Ben | 12/02/2026 5:00 PM |
Weekly A5 Ana, A6 Ben; B1 11/30/2026.

## Numbers the post may quote (LibreOffice recalculation of the shipped file)
Punches F / G / H / I / J per row:
- Ana 11/30: 8:00 AM 1 In; 12:00 PM 2 Out 4.00 / 4.00; 12:30 PM 3 In 0.50 (break); 4:30 PM 4 Out 4.00 / 4.00
- Ben 11/30: 8:30 AM 1 In; 4:30 PM 2 Out 8.00 / 8.00
- Ana 12/01: 8:02 AM 1 In; 4:15 PM 2 Out 8.22 (8.2167 unrounded)
- Ben 12/01: 9:00 AM 1 In; 1:00 PM 2 Out 4.00 / 4.00; 1:45 PM 3 In 0.75; all three "Missing punch"
- Ana 12/02: 7:58 AM 1 In; 12:01 PM 2 Out 4.05; 12:31 PM 3 In 0.50; 4:29 PM 4 Out 3.97 (3.9667)
- Ben 12/02: 9:00 AM 1 In; 5:00 PM 2 Out 8.00
- Row check: all 17 OK. K1 **Check**, K2 3.
Weekly (headers Mon 11/30 ... Sun 12/06):
- Ana | 8.00 | 8.22 | 8.02 | 0.00 x4 | **24.24** | 0 | 10 | OK
- Ben | 8.00 | 4.00 | 8.00 | 0.00 x4 | **20.00** | 1 | 7 | Missing punch
- O5 OK; O6 17; O7 17; O8 0; O9 3; O10 0; O11 17; O12 17; O13 44.24; O14 44.24; O15 0; O16 0; **O17 Check** (on purpose: Ben's missing out punch).
- Fix: add a row "Ben | 12/01/2026 5:30 PM" -> that row #4 Out 3.75; Ben 12/01 7.75, week 23.75; O13 = O14 = 47.99; CHECK **OK**.

## Traps (LibreOffice results, scratch copies of the template)
1. Whole-log alternating In/Out per person (`COUNTIF($C$5:C5,C5)` odd/even, previous punch of the person on any day): Ben's 12/02/2026 9:00 AM becomes an Out paired with 12/01 1:45 PM = **19.25 hours**, his 5:00 PM becomes an In; Ben's week **31.25** instead of **20.00**; Ana unchanged 24.24; all hours 55.49 instead of 44.24.
2. Punch # by expanding range (`COUNTIFS($C$5:C5,C5,$D$5:D5,D5)`) on the same punches in reverse order: an Out with no earlier punch, MAXIFS returns 0, Ana's week 3,337,729.00 hours and Ben's 2,225,157.50. The template on the reversed or shuffled rows: 24.24 and 20.00.
3. One punch pasted as text ("11/30/2026 4:30 PM" for Ana): "Check: punch is text", Ana's 11/30 shows Missing punch and 4.00 instead of 8.00; CHECK Check.
4. Overnight shift 12/04 10:00 PM In, 12/05 6:00 AM Out: both days Missing punch, and on 12/05 the 6:00 AM punch is #1 In and a 10:00 PM punch that night is #2 Out (16.00 hours). Post: split such shifts by hand (How to use line 9) or link the overnight-shift post (10-30).
5. Exact repeat punch: second row "Check: same punch twice", left out, totals unchanged. A repeat seconds later (9:00:00 then 9:00:01): Out 0.00 with "Check: under 5 min after last punch". Exactly 5:00 apart is not flagged; 4:59 is.

## How to use tab (text in the file, 14 numbered lines)
Title "Tidy Tabs: Time Clock Punch Export to Hours Worked, With Missing Punches Flagged". 1 paste A5:B2004, any order, fictional bakery cafe 11/30 to 12/02/2026. 2 TRIM name, case-insensitive. 3 Day and Seconds key formulas. 4 Punch # and In/Out formulas, order does not matter. 5 Hours since last punch and Hours worked formulas; break length on In rows. 6 Missing punch rule and fix (type the missing punch in a new row). 7 under 5 min check. 8 Row check reasons. 9 overnight shift: split by hand. 10 Weekly B1, list, day formula. 11 CHECK conditions; sample shows Check on purpose. 12 why not alternate the whole list (31.25 vs 20.00). 13 hours only; pay, overtime, rounding and breaks are your policy and your state's law; keep the original export. 14 MAXIFS needs Excel 2019 or Microsoft 365; leave * ? ~ out of names. Then "Sample data is fictional...", "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets.", "Google Sheets: File > Import > Upload this .xlsx."

## Help links for the functions used (from tasks/team-topics-2026-12-02.md, status 200 on 12/01/2026 PT per the researcher)
- COUNTIFS: https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842 and https://support.google.com/docs/answer/3256550
- MAXIFS: https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883 and https://support.google.com/docs/answer/7013817
- ISODD: https://support.microsoft.com/en-us/office/isodd-function-1208a56d-4f10-4f44-a5fc-648cafd6c07a and https://support.google.com/docs/answer/3093491
- INT: https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef and https://support.google.com/docs/answer/3093490
- SUMIFS: https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b and https://support.google.com/docs/answer/3238496
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- ROUND: https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c and https://support.google.com/docs/answer/3093440
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- SUMPRODUCT: https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e and https://support.google.com/docs/answer/3094294
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- ISNUMBER (IS functions page): https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665 (Google ISNUMBER link not in the topic file; not checked)
- Also used, no link in the topic file: MOD, NOT, SUM (SUM: https://support.microsoft.com/en-us/office/sum-function-043e1c7d-7726-4e80-8f32-07b23e057f89 and https://support.google.com/docs/answer/3093669), AND, OR, COUNTA (links in the topic file).

## Print
US Letter: Punches and Weekly landscape, fit to 1 page wide, row 4 repeated; How to use portrait. PDF export 58 pages (Punches prints all 2,000 formula rows, Weekly 1 page), no error text or ###.

## Hero (scripts/make-heroes.py)
`render(compact_copy(src, "Punches", 21, "punches", hide_rows=[3]), "Punches", hide_cols="CE", name="punches")`: header row 4 and the 17 sample rows; visible A Employee, B Punch, D Day, F Punch # in day, G In / Out (green In), H Hours since last punch, I Hours worked, J Day check with Ben's three red "Missing punch" rows, K Row check (all OK); K1 CHECK shows Check. (Hiding K too would also hide the K1 CHECK value.) Alternative: Weekly, `short_sheet_copy(src, "Weekly", 6, "weekly")` with `hide_cols="NO"` (two rows: Ana 24.24 OK, Ben 20.00 with 1 missing-punch day). Caption: "PDF export from LibreOffice Calc 24.2".
