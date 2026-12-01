---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-look-up-sku-across-multiple.html
title: How to Look Up a SKU Across Multiple Supplier Tabs in Excel and Google Sheets
labels: excel-formulas, small-business, lookup
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless) only. The template was recalculated there and every formula cell was compared with an independent Python model, 228 workbooks (27 edge cases, the template file and 200 random sets) and 397,116 cell comparisons, 0 mismatches, 0 error values. The number vs text, trailing space, upper and lower case, misspelled tab, apostrophe and MIN of IFERROR results were seen in LibreOffice Calc only, on scratch copies. A renamed tab and a 4-tab layout were built by script, not by hand in the app. Not tested in Excel or Google Sheets.
search_description: Find which supplier tab has each SKU, pull its price with INDIRECT, flag SKUs on 2+ tabs and see why a SKU you can see comes back Not found.
image_prompts: A wooden shelf in a small maker's workshop holding rows of empty glass jars and stacked metal candle tins, with three stapled supplier price sheets fanned out along the shelf edge and a yellow highlighter resting on top, soft side light, realistic photo, all printed text blurred and unreadable, no screens, no logos
image_alt: Workshop shelf of jars and tins with three supplier price sheets fanned along its edge
threads: Same SKU on two supplier tabs, which price does your lookup grab?\nA nested IFERROR(VLOOKUP) stops at the first tab: TIN-4 comes back $0.85 and the $0.79 on Supplier C never shows.\nCount the SKU on every tab first with COUNTIF and INDIRECT, and the second tab gets flagged.
---
Count the SKU on each supplier tab with `=COUNTIF(INDIRECT("'"&B$3&"'!$A$2:$A$500"),$A5)`, where B3 holds the tab name, then take the first tab with a hit with INDEX and MATCH and pull the price from that tab with INDIRECT. In the made-up candle maker's reorder list, TIN-4 is on 2 tabs, Supplier A at $0.85 and Supplier C at $0.79, so the sheet flags "On 2+ tabs" instead of quietly using the first price.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (228 workbooks, 397,116 cell comparisons, 0 mismatches). The number vs text, spaces and case results below are LibreOffice results. Excel and Google Sheets were not opened for this post.

![Eight reorder codes with tabs found, first match, lowest list price and status](images/2026-11-30-team-03-look-up-sku-across-multiple-supplier-tabs-which-tab-iferror-vlookup-indirect-excel-google-sheets/sku-lookup-across-supplier-tabs-template.png) *Lookup tab of a made-up candle maker's January reorder list checked against three fictional supplier tabs: TIN-4 is on 2 tabs ($0.85 on Supplier A, lowest $0.79 on Supplier C), and 1001 and FO-LAV show Not found as typed. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

The steps are the same in Excel and Google Sheets. The template keeps every supplier's list on its own tab, exactly as it came, and one **Tabs** list holds the tab names the formulas read.

1. Paste each supplier's list into its own tab: SKU in **A**, item in **B**, price in **C**, rows 2 to 500.
2. On the **Tabs** tab, type the tab names in **A2:A4** in the order you want them searched.
3. On the **Lookup** tab, type or paste the SKUs you need in **A5:A104**. Row 3 shows the tab names from the Tabs list.
4. In **B5:D5**, each tab gets a 1 or a 0: `=IF(COUNTIF(INDIRECT("'"&B$3&"'!$A$2:$A$500"),$A5)>0,1,0)`. INDIRECT turns the text in B3 into the range 'Supplier A'!$A$2:$A$500. The single quotes let a tab name with spaces work. See the INDIRECT help from [Microsoft](https://support.microsoft.com/en-us/office/indirect-function-474b3a3a-8a26-4f44-b491-92b6306fa261) or [Google](https://support.google.com/docs/answer/3093377).
5. **E5** adds the hits: `=SUM(B5:D5)`.
6. **F5** names the first tab with a hit, in Tabs list order: `=IF(E5=0,"Not found",INDEX($B$3:$D$3,MATCH(1,B5:D5,0)))`.
7. **G5** and **H5** pull the item and price from that tab. The price formula is `=INDEX(INDIRECT("'"&F5&"'!$C$2:$C$500"),MATCH($A5,INDIRECT("'"&F5&"'!$A$2:$A$500"),0))`, and the item uses column B instead of C.
8. **I5** shows "On 2+ tabs" when more than one supplier lists the SKU. **J5:L5** show the price on each tab, **M5** the lowest list price with `=IF(COUNT(J5:L5)=0,"",MIN(J5:L5))`, and **N5** the tab it came from (a tie goes to the first tab in the list).
9. Read **Status** in column **R** and the summary in **T4:U14**. **CHECK** in **U14** is OK when no row shows Check or "Not found as typed", the Tabs tab is OK and nothing is typed below row 104.

The template cells add IF guards for blank rows and missing tabs.

### The IFERROR chain, for comparison

Column **O** holds the version without INDIRECT:

`=IFERROR(VLOOKUP(A5,'Supplier A'!$A$2:$C$500,3,FALSE),IFERROR(VLOOKUP(A5,'Supplier B'!$A$2:$C$500,3,FALSE),IFERROR(VLOOKUP(A5,'Supplier C'!$A$2:$C$500,3,FALSE),"Not found")))`

It names the tabs inside the formula, so it needs no Tabs list. It also stops at the first tab that has the SKU: for TIN-4 it returns $0.85, and nothing in the chain shows the $0.79 on Supplier C. See the [IFERROR help from Microsoft](https://support.microsoft.com/en-us/office/iferror-function-c526fd07-caeb-47b8-8bb6-63f3e417f611). For a lookup inside one list, see [How to Look Up a Price With VLOOKUP](https://tidytabs.blogspot.com/2026/10/how-to-look-up-price-with-vlookup-in.html).

### Why one price column per tab

A shortcut for the lowest price is MIN of the three IFERROR(VLOOKUP) results with "" for a miss. In LibreOffice Calc, that returned #VALUE! for TIN-4, because MIN got text arguments. The template avoids it with a price column per tab (J:L) and MIN over those cells, which gave $0.79.

## Example

The suppliers, items and prices are fictional: a candle maker restocking for January from three supplier lists. Results from the LibreOffice recalculation of the template:

| SKU | Found on | Tabs found | First tab | Price (first tab) | Lowest / tab | IFERROR chain | Status |
|---|---|---|---|---|---|---|---|
| WX-100 | A | 1 | Supplier A | $32.50 | $32.50 Supplier A | $32.50 | OK |
| JAR-8 | B | 1 | Supplier B | $1.45 | $1.45 Supplier B | $1.45 | OK |
| WICK-6 | C | 1 | Supplier C | $9.75 | $9.75 Supplier C | $9.75 | OK |
| TIN-4 | A, C | 2 | Supplier A | $0.85 | $0.79 Supplier C | $0.85 | OK, On 2+ tabs |
| 1001 (number) | none | 0 | Not found | | | Not found | Not found as typed |
| LID-70 | none | 0 | Not found | | | Not found | Not found |
| jar-8 | B | 1 | Supplier B | $1.45 | $1.45 Supplier B | $1.45 | OK |
| FO-LAV | none | 0 | Not found | | | Not found | Not found as typed |

The summary counts 8 SKUs: 5 OK, 3 Not found, 2 of those a number vs text or extra spaces mismatch, and 1 SKU on 2+ tabs. CHECK shows Check because of 1001 and FO-LAV. LID-70 alone would not trip it; no supplier lists it, so it is just Not found.

The lowest list price is the number on the lists. It is not advice to switch suppliers.

## Troubleshooting

### A SKU you can see on a tab comes back Not found
One side is probably a number and the other text. In LibreOffice Calc, 1001 typed as a number on the Lookup list did not find "1001" stored as text on Supplier B ($0.62, Kraft gift box) with COUNTIF, MATCH or VLOOKUP. Format the SKU column as Plain text on every tab and on the Lookup list before you paste, as in [How to Keep Leading Zeros in Excel ZIP Codes](https://tidytabs.blogspot.com/2026/09/how-to-keep-leading-zeros-in-excel-zip.html). The Status column shows "Not found as typed: number vs text or extra spaces" for this case.

### FO-LAV is Not found, but the tab lists it
Supplier C has "FO-LAV " with a trailing space ($18.90). In LibreOffice Calc, COUNTIF for FO-LAV gave 0 on that tab. Remove the extra spaces from the pasted list; the Tabs tab counts text SKUs with extra spaces in column **F**.

### Every row shows "Check: tab name"
A tab was renamed or the name on the Tabs list is misspelled. INDIRECT reads the name as text, so it does not follow a rename: in LibreOffice Calc, a misspelled "Suplier B" inside INDIRECT returned #REF!, which the template turns into Check. Retype the tab name on the Tabs list exactly as it appears on the tab. Column O names the tabs directly, so it can keep working when the rest of the row shows Check.

### A tab name with an apostrophe shows Check
Type the apostrophe twice on the Tabs list: O''Neil Supply. In LibreOffice Calc, INDIRECT with a single apostrophe returned #REF!, and the doubled one worked. Tabs column **B** says "Check: type the apostrophe twice". The Lookup columns then show the name as typed, with both apostrophes.

### jar-8 found JAR-8
In LibreOffice Calc, COUNTIF, MATCH and VLOOKUP ignored upper and lower case, so jar-8 returned Supplier B at $1.45. If two SKUs differ only by case, rename one of them before you rely on the lookup.

## Template

[Download the .xlsx](templates/tidy-tabs-lookup-across-supplier-tabs.xlsx)

The file has six tabs. **Lookup** takes 100 SKUs (A5:A104) with every column above, plus the summary and CHECK in **T4:U14**. **Supplier A**, **Supplier B** and **Supplier C** take 499 rows each (2 to 500). **Tabs** holds the tab names in search order, a status per name, SKU counts per tab and its own CHECK in **B18**. **How to use** explains each formula and lists the steps for adding a fourth supplier tab (insert a column on Lookup for the found and price blocks, add the name to the Tabs list, and add one more IFERROR level to the chain). Those steps were not done by hand in an app. Every tab prints on US Letter; the How to use tab is portrait and the rest landscape.

INDIRECT recalculates whenever anything in the file changes, so a long Lookup list with full supplier tabs can get slow.

For two lists side by side, see [How to Compare Two Price Lists and See What Changed](https://tidytabs.blogspot.com/2026/11/how-to-compare-two-price-lists-and-see.html). For the same cell on many tabs, see [How to Add the Same Cell Across Monthly Sheets](https://tidytabs.blogspot.com/2026/10/how-to-add-same-cell-across-monthly.html).

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
