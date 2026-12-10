---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-figure-quilt-fabric-yardage-from.html
title: How to Figure Quilt Fabric Yardage From Your Cut Pieces in Excel and Google Sheets
labels: excel-formulas, small-business, etsy-sellers
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with the area-method shortcut, a 44 in label width, a piece exactly as wide as the usable width and one wider, 0 pieces, one fabric on five rows, 4 in pieces, a size typed as text, 10% extra, an exact 5/8 yd and an exact 1 3/8 yd case, and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Figure quilt fabric yardage from your cut pieces in Excel and Google Sheets: strips across the width, rounded up to 1/8 yard per fabric. Free template.
image_prompts: A sewing room cutting mat with folded red, cream and green cotton fabric, a long clear quilting ruler, a rotary cutter, and a neat stack of cut squares, warm window light, no people, all writing and ruler markings blurred, no logos
image_alt: Folded red, cream and green fabric beside a rotary cutter and ruler
threads: Why does the fabric calculator say less than the pattern?\nTotal area ignores the unusable leftover at the end of every strip.\nCount whole pieces per strip with INT, round strips up, then round up to the next 1/8 yd: 2 3/8 yd of cream, not 2 1/8.
---
Count whole pieces per strip with `=INT($B$1/B5)` from your usable width in B1, round strips up with `=ROUNDUP(D5/E5,0)`, multiply strips by the strip width for inches of fabric, add each fabric's inches with SUMIF and buy `=ROUNDUP(ROUND(L5*(1+$B$2)*8,6),0)/8` yards (E5, F5, G5, K5 and M5). In the sample, with 40 in usable width, the red, cream and green fabrics need 1 3/4, 2 3/8 and 5/8 yd, 4 3/4 yd in all.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only INT, ROUNDUP, ROUND, SUMIF, SUM, COUNTIF and basic IF checks.

![Quilt cutting list with red, cream and green fabrics and a buy list in eighth yards](images/2026-12-09-team-03-quilt-fabric-yardage-from-pieces-strips-across-width-of-fabric-round-up-to-eighth-yard-int-roundup-sumif-excel-google-sheets/quilt-fabric-yardage-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. Measure your fabric from selvage to selvage, leave out the selvages, and type that usable width in **B1** on the **Cutting** tab (40 in the sample).
2. In **B2**, type any extra you want for mistakes or shrinkage, such as 10%. Type 0 for none. The amount is your call; the sheet only adds it.
3. Type one row per cut from row 5: **A** Fabric, **B** Piece width across the fabric, **C** Piece height, which is also the strip width you cut, and **D** Pieces needed. Type sizes with seam allowance included, such as 4.5 for a 4 in finished square.
4. Column **E** (Pieces per strip) is `=INT($B$1/B5)` inside an IF check. INT drops the leftover, so a 4.5 in square gives 8 pieces from a 40 in strip, not 8.89. See [Microsoft's INT help](https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef).
5. Column **F** (Strips) is `=ROUNDUP(D5/E5,0)`, so 80 squares at 8 per strip is 10 strips. See [Microsoft's ROUNDUP help](https://support.microsoft.com/en-us/office/roundup-function-f8bc9b23-e795-47db-8703-db171d0c42a7).
6. Column **G** (Inches of fabric) is strips times the strip width in C.
7. In the buy list, type each fabric name once in **J5:J24**, spelled exactly as in column A. **K5** adds that fabric's inches with `=SUMIF($A$5:$A$54,J5,$G$5:$G$54)`. See [Google's SUMIF help](https://support.google.com/docs/answer/3093583).
8. **L5** turns inches into yards (`=K5/36`), and **M5** adds the extra and rounds up to the next 1/8 yard. The inner ROUND(...,6) keeps a tiny decimal leftover from pushing an exact 1 3/8 up to 1 1/2. Column **N** shows the same amount as a decimal.
9. Read column **H** (Check) for rows that need a fix, then check **K29**. It shows OK when no row shows Check and every inch in the cutting list is in the buy list. **M25** is the total to buy.

## Example

The sample data is fictional: a holiday quilt with red and cream squares, a red border, cream sashing and green corner blocks, cut from fabric with 40 in usable width and no extra.

| Fabric | Piece (in) | Pieces | Per strip | Strips | Inches |
|---|---|---|---|---|---|
| Red print | 4.5 x 4.5 | 80 | 8 | 10 | 45 |
| Red print | 40 x 2.5 | 7 | 1 | 7 | 17.5 |
| Cream | 4.5 x 4.5 | 80 | 8 | 10 | 45 |
| Cream | 8.5 x 2.5 | 60 | 4 | 15 | 37.5 |
| Green | 6.5 x 6.5 | 13 | 6 | 3 | 19.5 |

The buy list then reads:

| Fabric | Inches | Yards | Buy |
|---|---|---|---|
| Red print | 62.5 | 1.736 | 1 3/4 yd |
| Cream | 82.5 | 2.292 | 2 3/8 yd |
| Green | 19.5 | 0.542 | 5/8 yd |
| Total | 164.5 | | 4 3/4 yd |

The 13 green blocks fit 6 to a strip, so the third strip holds only one block. That leftover is real fabric you still have to buy, which is why the strip count rounds up.

## Troubleshooting

### My calculator said less fabric than the pattern
It probably divided the total area of the pieces by the area of the fabric. In a LibreOffice copy built that way, the same quilt came out at 1 5/8, 2 1/8 and 1/2 yd, 4 1/4 yd in all, so the cream was 1/4 yd short. Every strip leaves a piece at the end that is too narrow to use, and the area method counts it as if it were usable. Keep the strip formulas in E:G.

### The cut came up a strip short
B1 holds the width on the bolt label instead of the width you can cut. With 44 in typed in B1, a LibreOffice copy said 2 yd of cream instead of 2 3/8 yd and 4 1/4 yd in all. Measure your own fabric between the selvages and type that number. The same idea of paying only for the part you can use is in [true cost per usable unit after waste](https://tidytabs.blogspot.com/2026/11/how-to-find-true-cost-per-usable-unit.html).

### Check says piece wider than usable width
The piece in column B is wider than B1, so not even one fits across a strip and E stays blank. Cut it along the length instead: swap B and C on that row so the long side runs down the strip, or split the piece and add a seam.

### A fabric shows 0 or is missing from the total
The name in column A does not match the buy list exactly, for example "Cream " with a trailing space or "Red" instead of "Red print". The row shows "Check: fabric not in the buy list (J)" and K29 shows "Check the rows marked Check". Retype the name so both match.

## Template

[Download the .xlsx](templates/tidy-tabs-quilt-fabric-yardage.xlsx)

**Cutting** has the usable width in **B1** and extra in **B2**, yellow input columns **A:D** for rows **5** to **54**, and pieces per strip, strips, inches and Check in **E:H**. The buy list has yellow fabric names in **J5:J24**, inches, yards, buy in 1/8 yard fractions and the decimal in **K:N**, totals in row **25** and the checks in **K27:K29**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

The sheet does fabric arithmetic only. Directional prints and fussy cutting need more fabric than it shows, and it cuts each piece in the direction you type. For a similar fit-the-grid count on paper, see [how many pieces fit on a US Letter sheet](https://tidytabs.blogspot.com/2026/11/how-to-calculate-how-many-pieces-fit-on.html).

Delete the yellow sample rows, type your usable width in B1, then add your cuts and fabric names.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
