---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-repeat-rows-by-quantity-for-one.html
title: How to Repeat Rows by Quantity for One Label per Item in Excel and Google Sheets
labels: excel-formulas, orders, mailing-labels, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 226 workbooks and 1,539,286 cell comparisons, 0 mismatches, 0 error values, plus the sample, the end-total MATCH trap copy and the edge cases described in the post. Not opened in Excel or Google Sheets. The #N/A from the end-total MATCH, the skipped text quantity and the shifted labels from a decimal or negative quantity were seen in LibreOffice Calc only.
search_description: Repeat each order row by its quantity with a Start number, COUNTIF and INDEX, so every item gets its own "1 of 3" label. Free template.
image_prompts: A craft shop packing table with a half-peeled sheet of printed white gift labels, three kraft boxed candle gift sets in a row with one label already stuck on, a small pile of paper-wrapped handmade soap bars and a roll of twine, soft window daylight, realistic photo, no screens, no readable text, no logos
image_alt: Half-peeled sheet of gift labels next to boxed candle sets and wrapped soap bars
threads: Give every order line a Start number: =SUM($F$4:F4)+1.\nCOUNTIF on those Starts tells each label which order it belongs to, so 3 candle gift boxes print "1 of 3" to "3 of 3".\nThe usual running total + MATCH gave the qty 0 Mug two labels. Here it gets none.
---
Give each order line a Start number with `=SUM($F$4:F4)+1` in Orders **G5**, where column **F** holds the quantity only when the row checks out OK, then on the Labels tab point label number n at its order row with `=COUNTIF(Orders!$G$5:$G$204,"<="&A5)` and pull the item with `=INDEX(Orders!$B$5:$B$204,B5)`. An order for 3 candle gift boxes then fills three label rows numbered "1 of 3" to "3 of 3", and an order with quantity 0 gets none.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (226 workbooks, 1,539,286 cell comparisons, 0 mismatches), plus the edge cases below. It uses plain functions only, no VBA, Power Query or dynamic arrays. Excel and Google Sheets were not opened for this post.

![Labels tab listing eight item labels numbered 1 of 3 with totals and checks](images/2026-12-02-team-02-repeat-each-row-by-quantity-one-label-per-item-running-total-countif-index-excel-google-sheets/repeat-rows-by-quantity-labels-template.png) *Labels tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Orders** tab, type one row per order line in rows 5 to 204: Order # in **A**, Item in **B**, Qty in **C** and a recipient or note in **D**.
2. Column **E** (Row check) flags a missing item, a Qty typed as text, a blank Qty, a Qty below 0 or one with decimals. A Qty of 0 shows "No labels (qty 0)" and any other good row shows OK.
3. Column **F** (Labels) is `=IF(E5="","",IF(E5="OK",C5,0))`. Only OK rows count, so a bad Qty cannot push the rows below it out of line.
4. Column **G** (Start) is `=SUM($F$4:F4)+1`: the labels of every row above, plus 1, which is the number of this row's first label. SUM skips the header text in F4. Column **H** shows the label numbers each row gets, such as "1 to 3".
5. On the **Labels** tab, column **A** counts 1, 2, 3 down with `=IF(ROWS($A$5:A5)>$I$5,"",ROWS($A$5:A5))` and stops at the labels needed in **I5**.
6. Column **B** (Orders row) is `=IF(A5="","",COUNTIF(Orders!$G$5:$G$204,"<="&A5))`. Counting the Start numbers that are not above the label number gives the position of the order row that label belongs to. A Qty 0 row shares its Start with the next row, so it never gets a label. See the COUNTIF help from [Microsoft](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34) or [Google](https://support.google.com/docs/answer/3093480).
7. Columns **C:E** pull the Order #, Item and Recipient with INDEX on that position, such as `=INDEX(Orders!$B$5:$B$204,B5)`, wrapped so a blank cell stays blank. See the [INDEX help from Microsoft](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd).
8. Column **F** builds the "2 of 3" text: `=A5-INDEX(Orders!$G$5:$G$204,B5)+1&" of "&INDEX(Orders!$C$5:$C$204,B5)`, guarded the same way.
9. Read **CHECK** in Labels **I13**, also shown on Orders **H1**. It says OK when every label fits on the tab, labels made equal labels needed, no Orders row shows Check and nothing is typed below Orders row 204.
10. To print or mail merge, copy Labels **A4:F** down to the last label and paste it as values only into a new sheet. The merge itself was not tested for this post.

## Example

The orders are fictional: a gift shop's holiday orders in December 2026.

| Order # | Item | Qty | Row check | Start | Label numbers |
|---|---|---|---|---|---|
| 1001 | Candle gift box | 3 | OK | 1 | 1 to 3 |
| 1002 | Mug | 0 | No labels (qty 0) | 4 | |
| 1003 | Soap bar | 2 | OK | 4 | 4 to 5 |
| 1004 | Ornament | "2" (text) | Check: qty is text | 6 | |
| 1005 | Card | 1 | OK | 6 | 6 |
| 1006 | Tea tin | (blank) | Check: blank qty | 7 | |
| 1007 | Tote | 2 | OK | 7 | 7 to 8 |

The Labels tab shows 8 labels: Candle gift box 1 to 3 of 3, Soap bar 1 and 2 of 2, Card 1 of 1, Tote 1 and 2 of 2. The Mug is skipped, and CHECK says Check on purpose because of the Ornament and the Tea tin. Typing the number 2 for both gives 12 labels and CHECK OK.

The common forum helper is a running end total, `=SUM($C$5:C5)`, with `=INDEX(Orders!$B$5:$B$204,MATCH(A5,Orders!$J$5:$J$204,1))`. In a LibreOffice copy of the sample it went wrong on every label:

| Label # | End total + MATCH | Template |
|---|---|---|
| 1, 2 | #N/A, #N/A | Candle gift box |
| 3, 4 | Mug, Mug | Candle gift box, Soap bar |
| 5 | Ornament | Soap bar |
| 6, 7 | Tea tin, Tea tin | Card, Tote |
| 8 | 0 | Tote |

The Mug with quantity 0 got two labels. Adding +1 to the MATCH gave #N/A, #N/A, then Soap bar twice, Card, Tote twice and #REF! from label 8.

## Troubleshooting

### An order prints no labels
Check its Row check cell. In LibreOffice, a Qty typed as text "2" was skipped by SUM, so `=SUM(C5:C204)` showed 8 while the sheet reads 10. Retype the quantity as a number and the row turns OK.

### A valid order lost its labels
This happens when Start sums Qty directly and a row above holds a decimal or negative number. In a LibreOffice copy with Qty 2, 2.5, -1 and 3, the Qty 3 line got no labels, and labels needed (5) still matched labels made (5). The template's Start sums column F instead, so those two rows are flagged and the Qty 3 line keeps its 3 labels.

### CHECK says Check but the labels look right
Look at Labels **I7** and **I10:I12**. More than 1,000 labels, an Orders row showing Check, or an entry typed below row 204 each trip it.

### Labels come out in the wrong order
Labels follow the Orders list from top to bottom. Sort the Orders rows by recipient, item or order number first.

## Template

[Download the .xlsx](templates/tidy-tabs-repeat-rows-by-quantity.xlsx)

**Orders** takes 200 order lines in rows 5 to 204, with Row check, Labels, Start and Label numbers filled in, plus CHECK in **H1** and labels needed in **H2**. **Labels** holds up to 1,000 label rows in rows 5 to 1004 with nothing to type, and the totals and checks in **H4:I13**. **How to use** explains each formula. Both tabs print on US Letter portrait.

Delete the yellow Orders rows and type your own list.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
