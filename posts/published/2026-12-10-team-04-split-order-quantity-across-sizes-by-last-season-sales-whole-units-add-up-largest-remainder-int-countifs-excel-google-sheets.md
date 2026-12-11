---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-split-order-across-sizes-by-last.html
title: How to Split an Order Across Sizes by Last Season's Sales in Excel and Google Sheets
labels: excel-formulas, small-business, inventory
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with ROUND alone per size, no tie-breaker, INT without the ROUND guard, a style with no sales, an order of 0, sizes listed in a different order, 48.5 and "48" as text, a size listed twice, a trailing space, a return below 0, a size typed as text, 300 size lines, and 200 random sets checked against a Python model; 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Split an order across sizes by last season's sales in Excel and Google Sheets so whole units add up to the order. Largest remainder, free template.
image_prompts: A boutique back room with a rolling garment rack of sweaters hung from small to large with size divider rings, a clipboard order sheet and an open carton of folded shirts on the floor, bright store lighting, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Garment rack with size divider rings above an open carton of folded shirts
threads: 48 fleece pullovers to order, and rounding each size gets you 49.\nKeep the whole part with INT, then give the 4 leftover units to the sizes with the largest remainders.\nSix sample styles: 264 units to order, 264 split out, 265 with ROUND alone.
---
Multiply the order by each size's share of last season's sales, keep the whole part with `=INT(ROUND(D6,9))`, then give the leftover units one each to the sizes with the largest remainders: `=E6+IF(H6<=G6,1,0)`. This always adds up to the order, such as 48 units for a fleece pullover, where ROUND on each size gives 49.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched a separate Python model. Excel and Google Sheets were not opened for this post. The formulas use only IF, OR, AND, NOT, ISNA, ISNUMBER, INDEX, MATCH, SUMIF, SUMIFS, COUNTIF, COUNTIFS, INT, ROUND, SUM, SUMPRODUCT, LEFT and N.

![Order split tab with six sample styles, exact shares, remainder ranks and whole-unit orders](images/2026-12-10-team-04-split-order-quantity-across-sizes-by-last-season-sales-whole-units-add-up-largest-remainder-int-countifs-excel-google-sheets/size-run-order-split-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Order split** tab, type each style in **M6:M25** and how many units you plan to order of it in **N6:N25**. How much to order is your decision; the sheet only splits a total you choose.
2. In **A6:B305**, type one row per style and size, in the order you want ties settled. Smallest size first is the usual choice.
3. On the **Sales** tab, type last season's sales from row **5**: **A** Date, **B** Style, **C** Size, **D** Units sold. A return can go in as a negative number.
4. Column **C** adds those sales per style and size with SUMIFS. Column **D** (Exact share) is units to order x this size's sales / the style's sales, with SUMIF adding the style's sales. See [Google's SUMIF help](https://support.google.com/docs/answer/3093583).
5. Column **E** (Whole part) is `=IF(D6="","",INT(ROUND(D6,9)))`. ROUND(...,9) is a guard against a share stored a hair under a whole number, such as 14.9999999999. See [Microsoft's INT help](https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef).
6. Column **F** (Remainder) is `=IF(D6="","",ROUND(D6-E6,9))`, and column **G** is the style's leftover units: units to order minus the sum of its whole parts.
7. Column **H** (Remainder rank) is `=IF(D6="","",COUNTIFS($A$6:$A$305,A6,$F$6:$F$305,">"&F6)+COUNTIFS($A$6:A6,A6,$F$6:F6,F6))`. The first COUNTIFS counts larger remainders in the style; the second counts equal ones down to this row, so a tie goes to the size listed first. See [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842).
8. Column **I** (Order) adds 1 to the whole part when the rank is within the leftover count. Column **J** shows ROUND alone for comparison only.
9. Read column **S** (one row per style) and the summary in **M27:N34**. **N34** shows OK when every style adds up and every sales line landed on a size line.

## Example

The sample data is fictional: a small shop's spring order for six styles, with 46 sales lines dated 03/31/2026 and 04/30/2026.

Fleece pullover, 48 to order, 53 sold last season:

| Size | Sold | Exact share | Whole part | Rank | Order | ROUND alone |
|---|---|---|---|---|---|---|
| XS | 5 | 4.528 | 4 | 5 | 4 | 5 |
| S | 11 | 9.962 | 9 | 1 | 10 | 10 |
| M | 15 | 13.585 | 13 | 4 | 14 | 14 |
| L | 13 | 11.774 | 11 | 2 | 12 | 12 |
| XL | 6 | 5.434 | 5 | 6 | 5 | 5 |
| XXL | 3 | 2.717 | 2 | 3 | 3 | 3 |
| Total | 53 | | 44 | | 48 | 49 |

The whole parts add to 44, so the 4 leftover units go to the four largest remainders: S, L, XXL and M. XS ranks 5th and stays at 4, while ROUND pushes it to 5.

The other styles in the sample:

| Style | To order | Order (column I) | ROUND alone |
|---|---|---|---|
| Flannel shirt (S, M, L sold 10 each) | 50 | 17, 17, 16 = 50 | 51 |
| Wrap dress (sizes 4 to 12) | 36 | 4, 8, 11, 9, 4 = 36 | 3, 8, 11, 9, 4 = 35 |
| Rain jacket (XS sold 0) | 30 | 0, 7, 11, 8, 4 = 30 | 30 |
| Cotton tee | 60 | 8, 16, 24, 12 = 60 | 60 |
| Knit beanie (One size) | 40 | 40 | 40 |

For all six styles, **N28** (units to order) and **N29** (units in the Order column) are both 264, ROUND alone in **N30** would order 265, and **N34** shows OK.

## Troubleshooting

### The sizes add up to one more (or one less) than the order
Each size was rounded on its own: 49 fleece pullovers for 48, 51 flannel shirts for 50, 35 wrap dresses for 36. Use column I, not column J.

### Tied sizes all get the extra unit
The rank was built with only the first COUNTIFS (larger remainders + 1), so tied sizes share a rank. In a LibreOffice copy built that way, the flannel shirt came out 17, 17, 17 = 51 and the wrap dress 4, 8, 11, 10, 4 = 37, and column S showed "Check: sizes do not add up". Keep the second COUNTIFS. Because ties follow list order, listing the flannel shirt as L, M, S gives L 17, M 17, S 16.

### A size gets 0, or sales seem to be missing
A size that sold 0 gets 0 (note "0 sold last season, gets 0"); a minimum per size is your call, typed after the split. If **N34** says "Check: some sales are not on a size line", compare **N31** with **N32**. In a LibreOffice copy, size 8 typed as text on Sales but as a number on Order split got 0, and only N34 caught it. Type sizes the same way on both tabs, with no trailing spaces.

### A style shows "Check: no sales history, split by hand"
The style has no sales on the Sales tab, so there is no share to split by, and its formula cells stay blank. Units to order typed as text ("48") also blanks them; 48.5 shows "Check: units to order must be a whole number".

### Do I need the ROUND(...,9) guard?
In LibreOffice, a copy using INT without the guard (55 units, sizes sold 3, 4 and 4) gave 15, 20, 20 = 55 with no unit dropped. The guard costs nothing, so the template keeps it.

## Template

[Download the .xlsx](templates/tidy-tabs-size-run-order-split.xlsx)

**Order split** has yellow inputs in **A6:B305** (style and size lines) and **M6:N25** (up to 20 styles and units to order), formulas in **C:K** and **O:S**, and the summary in **M27:N34**. **Sales** has yellow columns **A:D** for up to 1,000 sales lines and a Check column **E**. **How to use** walks through each column.

Printing covers the first 100 size lines and 200 sales lines on US Letter. Case packs and prepacks (units in fixed multiples) are not handled.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
