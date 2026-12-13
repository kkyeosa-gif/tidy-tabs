---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-compare-booth-rent-and.html
title: How to Compare Booth Rent and Commission Pay in Excel and Google Sheets
labels: excel-formulas, small-business, sales
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with 13 sample weeks, edge-case copies (a percent typed as 45, costs above 100%, a week off left blank, retail with no services, sales typed as text, a text date, no weeks logged, a blank term, monthly rent converted, 52 weeks off), trap copies (rent / (1 - commission %), no rent in weeks off, 52 working weeks) and 200 random workbooks checked against a Python model; 58,032 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Compare booth rent and commission pay in Excel and Google Sheets: take-home per week on your own sales, the break-even and a year estimate. Free template.
image_prompts: A rented booth station in a small American hair salon, a pair of shears and a comb on the counter in front of a styling chair, rows of unlabeled color and shampoo bottles on a shelf, a mirror reflecting the empty room, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Salon booth station with shears, a styling chair and color supply bottles
threads: $500.00 a week is not where booth rent starts paying off.\nThat number is rent / (1 - 45%), and it leaves out supplies and card fees.\nWith $275.00 rent, 8% supplies and 2.5% card fees, break-even is $617.98 a week in services with no retail.
---
Run both plans on the same week of sales. Commission take in **D5** is `=ROUND(B5*Terms!$B$3+N(C5)*Terms!$B$4,2)` (services x commission % + retail x retail commission %), and booth rent take in **E5** is services + retail x your margin - weekly rent - supplies - card fees on all sales. With 45% commission, $275.00 rent, 8% supplies and 2.5% card fees, booth rent only pays off above $617.98 a week in services with no retail, not the $500.00 you get from rent / (1 - 45%).

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, edge-case copies, trap copies and 200 random workbooks were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Weeks tab comparing commission take and booth rent take over 13 sample weeks](images/2026-12-12-team-01-booth-rent-vs-commission-stylist-weekly-take-break-even-supplies-card-fees-retail-margin-weeks-off-excel-google-sheets/booth-rent-vs-commission-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Terms** tab, type the commission offer in the yellow cells: **B3** Commission on services and **B4** Commission on retail (0% if none). Type percents with the % sign: 45%, not 45.
2. Type the booth side: **B5** Weekly booth rent, **B6** Supplies as a % of services, **B7** Card fees as a % of all sales and **B8** your retail margin on your own products. If rent is monthly, type monthly rent x 12 / 52 in **B5**.
3. Type your weeks off per year in **B9**. Rent is still due those weeks. Check that **B11** says OK.
4. On the **Weeks** tab, type one row per week from row **5**: **A** Week of, **B** Service sales, **C** Retail sales. For a week off, leave the sales blank; the row is skipped, not counted as $0.
5. Column **D** is commission take. Column **E** is booth rent take, with the full formula `=IF(NOT(ISNUMBER(B5)),"",ROUND(B5+N(C5)*Terms!$B$8-Terms!$B$5-B5*Terms!$B$6-(B5+N(C5))*Terms!$B$7,2))`. Both round to cents each week. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c).
6. Column **F** is booth minus commission, and **G** names the better plan. A tie counts as Commission. **H** flags text sales, text dates and retail with no service sales.
7. Read the summary in **J4:K22**. **K10** is how far booth rent is ahead, and **K13** and **K14** count the weeks each plan wins with `=COUNTIF(G5:G56,"Booth rent")` and the Commission version. See [Microsoft's COUNTIF help](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34).
8. **K15** and **K16** estimate a year: average week x (52 - weeks off). The booth version also subtracts rent for the weeks off: `=IF(K5=0,"",ROUND(AVERAGE(E5:E56)*(52-Terms!$B$9)-Terms!$B$5*Terms!$B$9,2))`.
9. **K19** is the break-even weekly service sales with no retail, rent / (1 - supplies % - card fee % - commission %). **K20** adds your own retail share from **K18**. Either shows "Never" when costs and commission use up every dollar.
10. Check **K22**. OK means the terms and every row passed.

This compares cash take-home before taxes from your own numbers. Booth renters usually handle their own taxes and business costs; the sheet makes no tax, worker-classification or lease judgment, so ask a tax pro about those.

## Example

The sample data is fictional: 45% commission on services, 10% on retail, $275.00 a week rent, 8% supplies, 2.5% card fees, a 50% retail margin and 2 weeks off, with 13 weeks from 01/05/2026 to 03/30/2026.

| Week of | Service sales | Retail sales | Booth - commission | Better |
|---|---|---|---|---|
| 01/05/2026 | $480.00 | $35.00 | -$48.27 | Commission |
| 01/12/2026 | $560.00 | $50.00 | -$7.05 | Commission |
| 01/19/2026 | $610.00 | $45.00 | $13.33 | Booth rent |
| 01/26/2026 | $540.00 | $40.00 | -$19.70 | Commission |
| 02/02/2026 | $690.00 | $60.00 | $54.55 | Booth rent |
| 02/09/2026 | $720.00 | $70.00 | $71.65 | Booth rent |
| 02/16/2026 | $650.00 | $55.00 | $34.88 | Booth rent |
| 02/23/2026 | $760.00 | $85.00 | $95.08 | Booth rent |
| 03/02/2026 | $700.00 | $65.00 | $60.88 | Booth rent |
| 03/09/2026 | $820.00 | $90.00 | $123.65 | Booth rent |
| 03/16/2026 | $880.00 | $95.00 | $152.23 | Booth rent |
| 03/23/2026 | $640.00 | $50.00 | $28.55 | Booth rent |
| 03/30/2026 | $790.00 | $75.00 | $104.68 | Booth rent |

The first week shows the math: commission take is $219.50 and booth rent take is $171.23. Over all 13 weeks, $8,840.00 in services and $815.00 in retail come to $4,059.50 on commission and $4,723.96 renting a booth. Booth rent is ahead by $664.46 and wins 10 of 13 weeks.

The year estimate is $15,613.46 on commission and $17,619.08 renting, so booth rent is ahead by $2,005.62. Retail is 9.2% of services, so the break-even drops from $617.98 a week with no retail to $573.43 with this retail share.

The trap: a scratch copy that used `=ROUND(Terms!B5/(1-Terms!B3),2)` gave $500.00, which says any week over $500.00 favors booth rent. It leaves out supplies and card fees. The $540.00 and $560.00 weeks above lose $19.70 and $7.05 on booth rent, and a $550.00 week with no retail pays $247.50 on commission but $217.25 renting.

## Troubleshooting

### Booth rent loses in weeks above $500.00
The break-even was worked out as rent / (1 - commission %), as in the trap above. Read **K19** or **K20** instead; they keep supplies, card fees and retail in the math.

### The year estimate for booth rent looks too high
Rent in weeks off was left out. In a scratch copy without it, the sample year showed $18,169.08, $550.00 too high. Counting all 52 weeks as working weeks gave $18,895.84. Type your real weeks off in **Terms!B9**.

### B11 says "Check: type percents as 45% (0.45), not 45"
A percent was typed as a whole number. In an edge copy with 45 in **B3**, both break-evens showed "Never" and **K22** showed the same Check. Retype it as 45%.

### A row says "Note: week off (skipped, not $0)"
That row has a date but no service sales, so it is left out of the averages. Type the sales if you worked that week.

### A row says "Check: sales must be numbers"
A sale was typed as text, such as "650" stored as text instead of a number. The row is skipped until you retype it as a number.

## Template

[Download the .xlsx](templates/tidy-tabs-booth-rent-vs-commission.xlsx)

**Terms** holds the two offers in yellow **B3:B9**, a note for each in column **C** and the Terms check in **B11**.

**Weeks** has 52 week rows in **5** to **56** (yellow inputs in **A:C**, formulas in **D:H**) and the summary in **J4:K22**: weeks logged, sales, totals, the difference, average weeks, weeks each plan wins, the year estimate, your retail share, both break-evens and the overall Check. Losing weeks show red in **F**, and booth rent wins show green in **G**.

**How to use** lists the steps, the sample results and the common mistakes. If your salon charges a product fee on commission, lower **B3** by that percent.

Type over the yellow sample cells. Terms and How to use print on one US Letter page each; Weeks prints on two landscape pages.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
