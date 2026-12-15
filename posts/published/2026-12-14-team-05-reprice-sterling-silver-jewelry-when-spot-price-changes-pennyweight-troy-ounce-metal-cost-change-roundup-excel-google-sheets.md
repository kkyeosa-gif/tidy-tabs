---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-reprice-silver-jewelry-when-spot.html
title: How to Reprice Silver Jewelry When the Spot Price Changes in Excel and Google Sheets
labels: excel-formulas, small-business, pricing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Reprice silver jewelry when the spot price changes in Excel and Google Sheets: pennyweight to troy ounces, sterling metal cost and only the change.
image_prompts: A small jeweler's workbench with a wooden bench pin, a digital pocket scale holding a hammered sterling silver cuff, a few silver rings and hoop earrings on a gray cloth pad, and a small stack of string price tags, no people, all writing and the scale display blurred and unreadable, no logos or brand names
image_alt: Jeweler's bench with a silver cuff on a small scale beside rings and price tags
threads: Silver went from $24.00 to $31.50 and 4 of 10 pieces needed a new price.\nAdd the metal cost change x your multiplier to the old price, rounded up to the next $5.00, only when the change is at least $3.00.\nRaising everything 31.25% turned the $28.00 stacking ring into $40.00.
---
Convert each piece's weight to troy ounces (1 dwt = 0.05 ozt, 1 kitchen-scale oz = 437.5 / 480 ozt), price sterling at spot x 92.5% x (1 + supplier premium) x (1 + waste) per troy ounce, and add only the metal cost change times your multiplier to the old price, rounded up to the next $5.00, when that change is at least $3.00. In the sample shop, silver going from $24.00 to $31.50 means 4 of 10 pieces get a new price and the list goes from $888.00 to $958.00.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Pieces tab with ten silver items, metal cost change and four marked to reprice](images/2026-12-14-team-05-reprice-sterling-silver-jewelry-when-spot-price-changes-pennyweight-troy-ounce-metal-cost-change-roundup-excel-google-sheets/silver-jewelry-repricing-template.png) *The Pieces tab of the template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Settings** tab, type the spot price per troy ounce your prices were set at in **B1** and today's spot price in **B2**. This sheet uses the spot price you type; it says nothing about where silver prices are going and gives no investment advice.
2. Type the silver content of sterling (92.5%) in **B3**, your supplier premium over melt value in **B4**, a waste and scrap allowance in **B5** and your multiplier on metal cost in **B6**.
3. Type the smallest metal change worth a new price in **B7** ($3.00 per piece in the sample) and the round-up step in **B8** ($5.00).
4. **B10** and **B11** give the cost per troy ounce of sterling at the old and today's spot price: `=IF(N(B2)<=0,"",B2*B3*(1+B4)*(1+B5))`. If your supplier invoice gives a price per troy ounce of sterling, type it straight into **B10** and **B11** instead.
5. On the **Pieces** tab, from row **5**, type **A** SKU, **B** Item, **C** Weight, **D** Unit (dwt, ozt or oz) and **E** Current price.
6. Column **F** converts the weight with the factor from the unit table in **Settings A15:B17**: `=IF(N(C5)<=0,"",IFERROR(C5*INDEX(Settings!$B$15:$B$17,MATCH(D5,Settings!$A$15:$A$17,0)),""))`. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
7. **G** and **H** are the metal cost at the old and today's price, `ROUND(F5*Settings!$B$11,2)` for **H**. **I** is the change: `=IF(OR(G5="",H5=""),"",ROUND(H5-G5,2))`.
8. **J** says Reprice when the change is at least **B7**, Could lower when it fell by at least **B7**, and Keep otherwise.
9. **K** is the new price: `=IF(J5="","",IF(J5<>"Reprice",E5,IF(N(Settings!$B$8)<=0,ROUND(E5+I5*Settings!$B$6,2),ROUNDUP(ROUND((E5+I5*Settings!$B$6)/Settings!$B$8,6),0)*Settings!$B$8)))`. Only Reprice rows change, and the sheet never lowers a price. See [Microsoft's ROUNDUP help](https://support.microsoft.com/en-us/office/roundup-function-f8bc9b23-e795-47db-8703-db171d0c42a7) or [Google's ROUNDUP help](https://support.google.com/docs/answer/3093443).
10. In row **2**, **J2** counts pieces to reprice and **K2** totals the new list. **M** flags rows to fix.

The threshold is exact: in an edge copy, a $2.99 change kept its price and a $3.00 change went from $106.00 to $110.00.

For a piece with stones, gold parts or a bought chain, weigh the silver only.

## Example

The shop, pieces, weights, prices, premium and both spot prices are fictional. Spot moved from $24.00 to $31.50 (31.25%), so sterling went from $31.75 to $41.67 per troy ounce.

| SKU | Item | Weight | Price | Metal old | Metal now | Change | Action | New price |
|---|---|---|---|---|---|---|---|---|
| SR-01 | Hammered stacking ring | 1.6 dwt | $28.00 | $2.54 | $3.33 | $0.79 | Keep | $28.00 |
| SR-03 | Signet ring | 6.5 dwt | $115.00 | $10.32 | $13.54 | $3.22 | Reprice | $125.00 |
| CF-01 | Hammered cuff | 1.1 ozt | $165.00 | $34.92 | $45.83 | $10.91 | Reprice | $190.00 |
| CF-02 | Skinny cuff | 0.45 ozt | $85.00 | $14.29 | $18.75 | $4.46 | Reprice | $95.00 |
| ER-02 | Stud earrings (pair) | 0.9 dwt | $32.00 | $1.43 | $1.87 | $0.44 | Keep | $32.00 |
| BR-01 | Chunky link bracelet | 1.25 oz | $240.00 | $36.17 | $47.47 | $11.30 | Reprice | $265.00 |

The signet ring's unrounded price is $115.00 + $3.22 x 2 = $121.44, which rounds up to $125.00. The bracelet, weighed on a kitchen scale, is 1.1393 troy ounces, and $262.60 rounds up to $265.00.

Across all 10 pieces, metal cost rose from $120.94 to $158.71 (+$37.77). **J2** shows "4 to reprice" and the list total goes from $888.00 to $958.00. The metal share of the new prices runs from 5.8% (ER-02) to 24.1% (CF-01).

## Troubleshooting

### Every price went up and the small pieces look overpriced
Every price was raised by the spot change in **B12**. In a scratch copy, a 31.25% raise rounded up to $5.00 made the list $1,190.00 instead of $958.00, and the $28.00 stacking ring became $40.00 though its metal went up $0.79.

### The bracelet's metal cost looks too high
Kitchen-scale ounces were typed as ozt. A kitchen ounce is 437.5 grains and a troy ounce is 480, so BR-01's metal came out $52.08 instead of $47.47. It still rounded to $265.00 here, but the cost is wrong. Pick oz in column **D**.

### Metal cost is far below what your supplier charges
The cost was figured as spot x weight alone. That put CF-01's silver at $34.65 instead of $45.83, about 24.4% low, because it skips the 92.5%, the premium and the waste.

### A row says "Check: unit not on list (dwt, ozt or oz)"
Column **D** holds something like "oz t", "g", "grams" or "dwt " with a trailing space. Grams are not supported. In LibreOffice, "Oz" and "OZT" in capitals worked like oz and ozt.

### Silver fell but no price went down
By design. With today's spot at $22.00, only BR-01 showed "Could lower" (-$3.02), and **K2** stayed $888.00.

## Template

[Download the .xlsx](templates/tidy-tabs-silver-jewelry-repricing.xlsx)

**Settings** has yellow inputs in **B1:B8**, gray cost per troy ounce in **B10:B11**, the spot change in **B12** and a Check in **B13** (red or green). The unit table in **A15:C17** defines dwt, ozt and oz in grains.

**Pieces** has 200 rows (**5** to **204**): yellow inputs in **A:E** and gray formulas in **F:M**. Row **2** holds the totals and counts. Reprice rows are shaded light orange.

**How to use** lists the steps, the sample results and the common mistakes.

Type over the yellow sample rows with your own pieces. Pieces prints in Landscape and the other tabs in Portrait, all on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
