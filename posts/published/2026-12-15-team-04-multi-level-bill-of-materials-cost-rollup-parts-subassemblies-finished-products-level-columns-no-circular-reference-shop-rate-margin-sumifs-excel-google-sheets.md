---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-roll-up-product-cost-from.html
title: How to Roll Up Product Cost From Subassemblies in Excel and Google Sheets
labels: excel-formulas, small-business, pricing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Roll up product cost from parts and subassemblies in Excel and Google Sheets with one cost column per level, so no formula reads its own column.
image_prompts: A small furniture workshop, four finished white oak table legs and two aprons laid on a workbench beside a rough stack of oak boards, a solid tabletop held in bar clamps in the background, a box of wood screws and a glue bottle on the bench, no people, all writing and labels blurred and unreadable, no logos or brand names
image_alt: Oak table legs and aprons on a workbench beside lumber and a clamped tabletop
threads: Give each bill of materials level its own cost column, so no formula reads its own column.\nLabor plus SUMIFS of the lines priced one level down: the sample farmhouse table costs $971.52, a 59.5% margin at $2,400.00.\nWhite oak from $9.50 to $11.25 a board foot takes it to $1,061.12.
---
Give each level its own cost column: a bought part's cost is its purchase price, and a made item's cost is its labor plus `SUMIFS` of its bill of materials lines priced from the column one level down, so no formula reads its own column. In the sample furniture shop, the farmhouse table costs $971.52, a 59.5% margin at $2,400.00, and white oak at $11.25 a board foot instead of $9.50 raises it to $1,061.12 (55.8%).

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Items tab costing lumber, legs, aprons and tops up to a $971.52 farmhouse table](images/2026-12-15-team-04-multi-level-bill-of-materials-cost-rollup-parts-subassemblies-finished-products-level-columns-no-circular-reference-shop-rate-margin-sumifs-excel-google-sheets/bom-cost-rollup-template.png) *The Items tab of the template (helper and Check columns hidden) with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Items** tab, type your shop rate per hour in **B1** ($40.00 in the sample). It is your own number for labor and overhead; the sheet says nothing about wages, payroll taxes or overhead rules, and it is not an inventory valuation for books or taxes.
2. From row **5**, type **A** Item code, **B** Description, **C** Level, **D** Unit, **E** Purchase cost (bought parts), **F** Labor minutes (made items) and **G** Price (items you sell). Level 0 is bought, 1 is made only from bought parts, and 2 and 3 are made from lower levels.
3. On the **BOM** tab, from row **5**, type **A** Parent, **B** Component and **C** Qty per parent. List only direct parts: the table lists the tabletop and the base, not the tabletop's lumber.
4. Items **H** is labor cost: `=IF(A5="","",N(F5)/60*N($B$1))`.
5. Items **I** to **L** are the level columns. **I** holds the purchase cost of level 0 parts. **J** adds labor and the BOM lines for level 1 items and carries lower levels forward: `=IF(A5="","",IF(C5<1,I5,IF(C5=1,H5+SUMIFS(BOM!$F$5:$F$504,BOM!$A$5:$A$504,A5),"")))`. **K** and **L** do the same for levels 2 and 3. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
6. BOM **F** prices each line from Items **I**: `=IF(OR(A5="",E5=""),"",N(C5)*N(INDEX(Items!$I$5:$I$204,MATCH(B5,Items!$A$5:$A$204,0))))`. **G** reads Items **J** and **H** reads Items **K**. See [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd), [Google's INDEX help](https://support.google.com/docs/answer/3098242) and [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
7. Items **M** is the unit cost (`=IF(A5="","",L5)`) and **N** the margin: `=IF(OR(N(G5)<=0,N(M5)=0),"",(G5-M5)/G5)`. **O** and **P** count the BOM lines an item is used in and made from with [COUNTIF](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34).
8. Read the Checks: Items **Q** and BOM **J** flag rows, **B2** counts them and **C2** says OK.

Each level column reads only the line costs from the level below, and each line cost reads only the column before it: **J** reads BOM **F**, which reads Items **I**; **K** reads **G**, which reads **J**. No formula reads its own column, so the rollup never depends on how an app handles a [circular reference](https://support.microsoft.com/en-us/office/remove-or-allow-a-circular-reference-in-excel-8540bd0f-6e97-4483-bcf7-1b49cd50d123).

Columns **I:L** are grouped and hidden; click the **+** above the column letters to show them.

## Example

The shop, items, lumber prices and the 2027 quote are fictional.

| Item | Level | Made from | Labor | Unit cost | Margin |
|---|---|---|---|---|---|
| Table leg | 1 | 3.5 bd ft oak, 1 disc | $23.33 | $57.48 | |
| Long apron | 1 | 3 bd ft oak | $13.33 | $41.83 | |
| Short apron | 1 | 1.6 bd ft oak | $10.00 | $25.20 | |
| Tabletop 72 x 38 in | 1 | 28 bd ft oak, glue, discs | $160.00 | $431.70 | |
| Table base | 2 | 4 legs, 2 + 2 aprons, screws, glue | $60.00 | $426.62 | |
| Farmhouse table 72 in | 3 | top, base, fasteners, feet, oil | $80.00 | $971.52 | 59.5% at $2,400.00 |
| Farmhouse bench 60 in | 2 | top, 4 legs, screws, feet, oil | $40.00 | $304.69 | 53.1% at $650.00 |

The base is $60.00 of labor plus four legs ($229.93), four aprons ($134.07), screws and glue. The table is $80.00 of labor plus the tabletop, the base and $33.20 of fasteners, feet and oil.

Change white oak in **E5** from $9.50 to $11.25: the table leg becomes $63.61, the base $467.22, the table $1,061.12 (55.8%) and the bench $330.94 (49.1%). The table holds 51.2 board feet across its subassemblies, so it rises $89.60.

## Troubleshooting

### The table costs $1,243.22 instead of $971.52
The tabletop's lumber, glue and discs were listed again under the table. The tabletop line already includes them, so they count twice, and no Check fires. List only direct parts.

### The table costs $799.07
The base lists one table leg instead of 4, so the base drops to $254.17. **C** on BOM is the quantity that goes into one parent.

### The table costs $611.52 and looks very profitable
Labor was typed only on the finished products, with 0 minutes on every subassembly. Give each subassembly its own minutes in **F**.

### Costs dropped and C2 says "Check: type a shop rate per hour"
**B1** is blank or 0, so labor counts as $0.00 and the table shows $531.52, materials only. Type your rate in **B1**.

### Your own one-column rollup shows Err:522
A single unit cost column that both prices the BOM lines and adds them up reads its own column. In a scratch copy built that way, LibreOffice 24.2.7.2 returned the template's values with no error; Err:522 appeared only after a BOM line listed the table leg inside itself. Microsoft's [circular reference help](https://support.microsoft.com/en-us/office/remove-or-allow-a-circular-reference-in-excel-8540bd0f-6e97-4483-bcf7-1b49cd50d123) says a circular reference happens when a formula refers to itself, directly or indirectly, and that Excel shows a warning the first time it finds one. In the template, the same self line shows "Check: item used in itself" and no error.

## Template

[Download the .xlsx](templates/tidy-tabs-bom-cost-rollup.xlsx)

**Items** has the shop rate in **B1**, the Check count in **B2**, an overall Check in **C2** (red, or green on OK) and 200 item rows (**5** to **204**): yellow inputs in **A:G**, gray formulas in **H:Q**.

**BOM** has 500 rows (**5** to **504**): yellow inputs in **A:C** (codes picked from Items) and gray levels, line costs and Checks in **D:J**.

For a fifth level, add one more cost column on Items and one more line cost column on BOM, the same way.

**How to use** lists the steps and common mistakes. Items and BOM print in Landscape, How to use in Portrait, all on US Letter. Type over the yellow sample rows.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
