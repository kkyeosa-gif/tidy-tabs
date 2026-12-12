---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-count-open-liquor-bottles-by.html
title: How to Count Open Liquor Bottles by Weight in Excel and Google Sheets
labels: excel-formulas, small-business, inventory
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template, a trap copy (open weight divided by full weight), an edge-case copy with 12 count rows and 8 bottles (open weight equal to empty, above full and below empty, blank open weights, more at the end than start plus received, empty weight equal to full, unknown item, a count typed as text, a blank item, a size typed as text, a lower-case item name, a missing cost) and 200 random workbooks checked against a Python model; 37,276 cell checks, 0 mismatches. Not opened in Excel or Google Sheets.
search_description: Count open liquor bottles by weight in Excel and Google Sheets: fl oz left from full and empty weights, then usage vs drinks rung up. Free template.
image_prompts: A small neighborhood bar after closing with a digital kitchen scale on the back-bar counter weighing an open liquor bottle fitted with a steel pour spout, a clipboard count sheet beside it and rows of plain unlabeled bottles softly blurred on the shelves behind, warm low light, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Digital kitchen scale on a bar counter weighing an open bottle with a pour spout
threads: Most of what that open tequila bottle weighs is glass.\nOpen weight / full weight read it 51.7% full. It was at 13.8%.\nUse (weight - empty) / (full - empty) with weights from your own scale, then compare used with drinks rung up x the pour.
---
Count each open bottle as `(weight - empty weight) / (full weight - empty weight)` times the bottle size in fl oz, using full and empty weights you weigh yourself, then compare liquor used (**Count!J5**: start on hand + bottles received x size - end on hand) with drinks rung up x the pour (**Count!K5**). A bottle that weighs exactly its empty weight counts as 0 fl oz, and one at its full weight counts as a full bottle.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Count tab with four sample bottles, fluid ounces used versus drinks rung up and variance](images/2026-12-11-team-02-bar-liquor-inventory-by-weight-open-bottle-ounces-left-usage-vs-pos-pours-variance-excel-google-sheets/bar-liquor-inventory-by-weight-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Bottles** tab, type one item per row from row **5**: **A** Item, **B** Bottle size (fl oz) from the label, **C** Full weight (oz), **D** Empty weight (oz), **E** Cost per bottle and **F** Pour (fl oz).
2. Get **C** and **D** from your own scale: weigh one sealed full bottle and one empty bottle of each item, with the same cap or pour spout you count with. Column **G** flags problems.
3. On the **Count** tab, type the start date in **B1** (12/04/2026 in the sample), the end date in **B2** (12/11/2026) and the variance that should turn a row red in **B3** (5%).
4. From row **5**, pick the item in **A**, then type **B** Start: full bottles, **C** Start: open bottle weight (oz), **D** Received (full bottles), **E** End: full bottles, **F** End: open bottle weight (oz) and **G** Drinks rung up from your register report. A blank open weight means no open bottle.
5. **P:R** look up size, full and empty weight with INDEX and MATCH. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
6. **H5** Start on hand is `=IF(NOT(ISNUMBER(P5)),"",IF(N(Q5)<=N(R5),"",N(B5)*P5+ROUND(MAX(0,MIN(1,(N(C5)-R5)/(Q5-R5)))*P5,2)))`. `MAX(0,MIN(1,...))` keeps the open share between empty and full. See [Microsoft's MIN help](https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152). **I5** End on hand does the same with **E5** and **F5**.
7. **J5** Used is `=IF(H5="","",ROUND(H5+N(D5)*P5-I5,2))`. **K5** Expected is drinks rung up times the pour, rounded with [ROUND](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c) to 2 decimals.
8. **L5** Variance (fl oz) is used minus expected, **M5** is that percent of expected, and **N5** is `ROUND(L5/P5*cost,2)` in dollars. A plus number means more liquor left the bottles than the drinks rung up account for. **L:M** turn red above **B3** either way.
9. Read Check notes in **O**, then the summary in **T4:U14**.

A variance only says used and rung up differ; whether it is an overpour, a spill, a comp or a missed ring is for you to check. The sheet is not an inventory valuation for taxes or a record for any liquor law.

## Example

The sample data is fictional, including every weight and cost. The well vodka is 59.2 fl oz (full 84.0 oz, empty 25.3 oz, $22.00); the three 750 mL bottles are 25.4 fl oz. The pour is 1.5 fl oz, 1.0 for the coffee liqueur. The count runs 12/04/2026 to 12/11/2026.

| Item | Start (fl oz) | Received | End (fl oz) | Used | Expected | Variance | % | $ |
|---|---|---|---|---|---|---|---|---|
| Well vodka 1.75 L | 213.81 | 6 | 258.68 | 310.33 | 285.00 | +25.33 | 8.9% | $9.41 |
| Bourbon 750 mL | 63.55 | 2 | 32.54 | 81.81 | 81.00 | +0.81 | 1.0% | $0.99 |
| Silver tequila 750 mL | 46.79 | 3 | 54.30 | 68.69 | 67.50 | +1.19 | 1.8% | $1.31 |
| Coffee liqueur 750 mL | 58.99 | 0 | 43.61 | 15.38 | 15.00 | +0.38 | 2.5% | $0.29 |

Only the vodka is above 5%, so it turns red and **O5** says "Note: variance above the flag in B3". The summary shows 383.14 fl oz at the start (**U5**), 389.13 at the end (**U6**), 476.21 used (**U7**), 448.50 expected (**U8**) and a variance of 27.71 fl oz (**U9**), 6.2%, $12.00 (**U11**).

The tequila's open bottle weighed 22.8 oz at the end: (22.8 - 19.4) / (44.1 - 19.4) = 13.8% of the bottle, or 3.50 fl oz.

**The trap:** dividing the open weight by the full weight counts the glass as liquor. In a LibreOffice copy built that way, the tequila read 22.8 / 44.1 = 51.7% full (13.13 fl oz), and end on hand rose to 420.16 fl oz: 31.03 fl oz that is not on the shelf. The tequila variance flipped from +1.19 to -6.68 fl oz (-9.9%), the vodka shrank to +21.01, and the total fell to +16.65 fl oz, $1.53 instead of $12.00.

## Troubleshooting

### Counts look high and an item looks rung up but never poured
The open weight was divided by the full weight, so the glass counts as liquor. Use `(weight - empty) / (full - empty)`.

### "Check: open weight above full (cap or spout on?)"
The open bottle weighs more than its full weight, often a spout on a bottle whose full weight was taken with a cap. In the edge copy, 45.0 oz against a 42.9 oz full weight counted as one full bottle (MIN caps it at 1) with this Check.

### "Check: open weight below the empty weight"
The open weight is less than the empty bottle, so MAX holds it at 0 fl oz. Reweigh the bottle or check the empty weight on Bottles.

### Used is negative and the row says "Check: more at the end than start + received"
In the edge copy, 3 full bottles at the end against 1 at the start gave -67.60 fl oz used. Add the missing delivery in **D** or fix the bottle count.

### A row says "Check: fix this item on the Bottles tab"
That item's Bottles row has a problem, such as an empty weight equal to the full weight or a size typed as text. Its column **G** says what is wrong.

## Template

[Download the .xlsx](templates/tidy-tabs-bar-liquor-inventory-by-weight.xlsx)

**Bottles** holds 200 items in rows **5** to **204**: yellow inputs **A:F**, Check in **G**. **Count** has the dates and flag in **B1:B3**, yellow inputs **A:G**, the math in **H:N**, Check in **O**, lookups in **P:R** and the summary in **T4:U14**. **How to use** explains each column, including two open bottles of one item (a second row with 0 full bottles). Every tab prints on US Letter. Type over the yellow sample rows to start.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
