---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-work-out-page-order-for-folded.html
title: How to Work Out the Page Order for a Folded Booklet in Excel and Google Sheets
labels: excel-formulas, small-business, printing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases including every page count from 1 to 200, and 200 random sets checked against a Python fold simulation); not tested in Excel or Google Sheets
search_description: Find the page order for a folded booklet in Excel and Google Sheets: which pages print on each sheet's front and back, with blanks before the back cover.
image_prompts: A worktable in a home office, a short stack of duplex-printed letter sheets beside a few sheets folded in half and nested into a booklet, a long-reach stapler with its arm open over the fold and a bone folder next to it, no people, all writing and pictures on the pages blurred and unreadable, no logos or brand names
image_alt: Folded printed sheets nested into a booklet beside a long-reach stapler and bone folder
threads: Print booklet pages 1 | 2, 3 | 4 and the fold hands the reader 2, 3, 6, 7.\nRound up to a multiple of 4 first, =ROUNDUP(B1/4,0)*4, and put the blanks just before the back cover.\nA 22-page program: 24 pages on 6 sheets, sheet 1 front 22 | 1.
---
Round your page count up to a multiple of 4 with `=ROUNDUP(B1/4,0)*4`. On sheet s of an M-page booklet, the front prints booklet pages M - 2(s - 1) and 2s - 1, and the back prints 2s and M - 2s + 1. Put any blank pages just before the back cover. A 22-page program becomes 24 pages on 6 sheets of US Letter, and sheet 1 prints 22 | 1 on the front and 2 | blank on the back.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, every page count from 1 to 200 and 200 random sets, and every value matched a Python fold simulation. Excel and Google Sheets were not tested for this post.

![Booklet tab for 22 pages on six sheets, front and back prints with blanks](images/2026-12-15-team-05-saddle-stitch-booklet-page-order-which-pages-print-on-each-sheet-front-and-back-blank-pages-before-back-cover-signatures-roundup-match-excel-google-sheets/booklet-page-order-template.png) *The Booklet tab of the template (position columns hidden) with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets. Each sheet of US Letter folded in half holds 4 booklet pages of 5.5 x 8.5 in, 2 on the front and 2 on the back.

1. On the **Booklet** tab, type the pages in your document in **B1** (22 in the sample).
2. Pick where blank pages go in **B2**: **Before back cover** or **At the end**. Before back cover keeps your last page on the outside.
3. Type sheets per signature in **B3**. Leave it at 0 to fold every sheet together as one booklet.
4. **B5** rounds up to a multiple of 4: `=IF(OR(N(B1)<1,N(B1)<>INT(N(B1))),"",ROUNDUP(B1/4,0)*4)`. **B6** is the blank pages added, **B7** the sheets of paper, **B8** the sheets per signature used and **B9** the number of signatures. See [Microsoft's ROUNDUP help](https://support.microsoft.com/en-us/office/roundup-function-f8bc9b23-e795-47db-8703-db171d0c42a7) or [Google's ROUNDUP help](https://support.google.com/docs/answer/3093443).
5. **B10** should say OK. It flags a page count that is blank, text, not a whole number or over 200, and a **B2** that is not on the list.
6. The table starts in row **13**, one row per sheet, up to 50 sheets. Columns **F:I** are booklet positions. Front left is `=IF(A13="","",D13+E13-2*(C13-1))`, front right `D13+2*C13-1`, back left `D13+2*C13` and back right `D13+E13-2*C13+1`, where **D** is the pages before this signature and **E** the pages in it.
7. Columns **J:M** turn positions into your document's pages: `=IF(F13="","",IF(OR($B$2="At the end",$B$6=0,$B$1<3),IF(F13<=$B$1,F13,"blank"),IF(F13<$B$1,F13,IF(F13=$B$5,$B$1,"blank"))))`. The last position gets your last page and the positions just before it become "blank".
8. Read **N** (Front prints) and **O** (Back prints) as left page | right page. **B11** lists the whole order in one line.
9. To proof a page, type its number in **E1**. **E2** shows the sheet and **E3** the side, using `MATCH` inside `IFERROR` across **J:M**. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
10. Print one test sheet first. Whether duplex printing should flip on the short edge or the long edge depends on your printer and its driver, so check your printer's manual.

For a thick booklet, type a number in **B3**. Each signature is folded on its own and the signatures are stacked. In a scratch copy, 40 pages with **B3** at 4 gave **B8** 4, **B9** 3 (signatures of 4, 4 and 2 sheets), and signature 2 started at sheet 5 with 32 | 17 on the front and 18 | 31 on the back.

The sheet does not adjust for creep, where inner pages stick out past the outer ones after folding.

## Example

The program is fictional: a 22-page winter craft fair program on US Letter, folded to 5.5 x 8.5 in, with blanks before the back cover and one fold. **B5** shows 24, **B6** 2, **B7** 6, **B9** 1 and **B10** OK.

| Sheet | Front prints | Back prints |
|---|---|---|
| 1 | 22 \| 1 | 2 \| blank |
| 2 | blank \| 3 | 4 \| 21 |
| 3 | 20 \| 5 | 6 \| 19 |
| 4 | 18 \| 7 | 8 \| 17 |
| 5 | 16 \| 9 | 10 \| 15 |
| 6 | 14 \| 11 | 12 \| 13 |

The two blanks sit on the inside of the outer sheets: the back of sheet 1 and the front of sheet 2. Page 22, the back cover, stays on the outside next to page 1.

**B11** reads 22,1,2,blank,blank,3,4,21,20,5,6,19,18,7,8,17,16,9,10,15,14,11,12,13. With 7 in **E1**, **E2** shows 4 and **E3** "Front, right". Page 13 is sheet 6, "Back, right", the center spread.

## Troubleshooting

### The folded booklet reads 2, 3, 6, 7 and so on
The pages were paired in reading order, 1 | 2 on the first front and 3 | 4 on its back. In a scratch copy, that layout gave fronts 1 | 2, 5 | 6, 9 | 10 and up. Once folded, a Python fold simulation had the reader meet pages 2, 3, 6, 7, 10, 11 and on, ending with 4, 1. Use the position formulas in **F:I**.

### The sheet count comes out as 5.5
The page count was divided by 4 without rounding. `=B1/4` gives 5.5 for 22 pages, and `=ROUNDUP(B1/4,0)` gives 6. You cannot print half a sheet, so the 2 missing pages become blanks.

### The back cover printed inside the booklet
The blanks were added at the end. With **B2** set to At the end, sheet 1 prints blank | 1 and 2 | blank, and sheet 2's front prints 22 | 3. Set **B2** to Before back cover.

### The table is empty and B10 starts with "Check"
**B1** holds text, a decimal such as 22.5, 0 or more than 200 pages, or **B2** is blank or something other than the two choices. The table and **E2:E3** stay blank until **B10** says OK.

### E2 says "Not in booklet"
The page in **E1** is not in your document, such as page 30 in a 22-page program. Type a page from 1 to the number in **B1**.

## Template

[Download the .xlsx](templates/tidy-tabs-booklet-page-order.xlsx)

**Booklet** has yellow inputs in **B1:B3** and **E1**, gray results in **B5:B11** and **E2:E3**, and the sheet table in rows **13** to **62**. Positions are in **F:I**, document pages in **J:M** (blanks shaded red) and the printable Front prints and Back prints in **N:O**. The sheet you look up in **E1** is shaded green.

**How to use** lists the steps, how the order works, signatures, the duplex note and the Check rules.

Type over the yellow cells with your own numbers. **Booklet** prints **A1:O62** in Portrait on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
