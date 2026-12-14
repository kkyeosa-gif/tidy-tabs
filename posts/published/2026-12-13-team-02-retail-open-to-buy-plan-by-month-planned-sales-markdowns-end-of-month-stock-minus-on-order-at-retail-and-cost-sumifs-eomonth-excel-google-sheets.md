---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-build-open-to-buy-plan-for-small.html
title: How to Build an Open-to-Buy Plan for a Small Shop in Excel and Google Sheets
labels: excel-formulas, small-business, inventory
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
image_prompts: The back stockroom of a small clothing boutique, a rolling rack of new sweaters still in plastic sleeves, open cardboard cartons of folded shirts on the floor, a clipboard with a paper purchase order on a shelf, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Boutique stockroom with a rolling rack of new sweaters and open shipping cartons
search_description: Build an open-to-buy plan for a small shop in Excel and Google Sheets: monthly purchases at retail and cost, minus what is already on order. Free template.
threads: $23,200.00 to buy in January, if you forget what's already on order.\nThat would buy the $9,100.00 on order twice.\nOpen to buy = sales + markdowns + EOM stock - BOM stock - on order, all at retail. That leaves $14,100.00, or $6,345.00 at cost with a 55% markup.
---
Open to buy for a month = planned sales + planned markdowns + planned end-of-month stock - beginning-of-month stock - what is already on order for delivery that month, all at retail, and open to buy x (1 - your markup %) is what you can spend at cost. In the sample shop, January 2027 has $14,100.00 left to buy at retail, or $6,345.00 at cost.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template with its fictional sample data, edge-case copies and 200 random sets were recalculated there headless, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Plan tab with six months of planned sales, stock, on order and open-to-buy amounts](images/2026-12-13-team-02-retail-open-to-buy-plan-by-month-planned-sales-markdowns-end-of-month-stock-minus-on-order-at-retail-and-cost-sumifs-eomonth-excel-google-sheets/open-to-buy-plan-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The formulas are the same in Excel and Google Sheets.

1. On the **Plan** tab, fill the yellow cells **B1:B3**: the first month (any day works, the plan uses the 1st), your actual stock on hand that day at retail, and your initial markup, typed as 55%, not 55.
2. Column **A** lists the months from **A6**. Rows **6** to **11** are the six plan months; row **12** only sets the end-of-month stock for row 11.
3. In rows **6** to **11**, type planned sales in **B** and planned markdowns in **C**. In rows **7** to **12**, type the beginning-of-month (BOM) stock-to-sales ratio in **D**, such as 3.2 for stock worth 3.2 times that month's sales.
4. Column **E** is BOM stock. **E6** is your actual count from **B2**. From **E7** down it is sales x ratio: `=IF(OR(NOT(ISNUMBER(B7)),NOT(ISNUMBER(D7))),"",ROUND(B7*D7,2))`.
5. Column **F** is planned end-of-month (EOM) stock, which is next month's BOM: **F6** is `=IF(E7="","",E7)`.
6. Column **G** is planned purchases at retail: `=IF(OR(E6="",F6="",NOT(ISNUMBER(B6))),"",ROUND(B6+N(C6)+F6-E6,2))`. That is sales + markdowns + EOM - BOM.
7. On the **Orders** tab, type one row per purchase order from row **5**. Set Received? to Yes once the goods are in, because they are then in your stock count.
8. Back on Plan, **H6** pulls what is on order for that month by delivery date: `=IF(A6="","",SUMIFS(Orders!$F$5:$F$204,Orders!$D$5:$D$204,">="&A6,Orders!$D$5:$D$204,"<="&EOMONTH(A6,0),Orders!$G$5:$G$204,"<>Yes"))`. EOMONTH gives the last day of the month, so a PO due on the 31st still counts. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b), [Microsoft's EOMONTH help](https://support.microsoft.com/en-us/office/eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628) and [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
9. **I6** is open to buy at retail, `=IF(G6="","",ROUND(G6-H6,2))`, and **J6** turns it into cost at the end: `=IF(OR(I6="",NOT(ISNUMBER($B$3))),"",ROUND(I6*(1-$B$3),2))`.
10. **K6** shows "Over by $..." when a month is already overbought. Read row **13** for season totals, **B15** for months over plan, **B16** for on-order outside the six months and **B18** for the overall Check. OK means every row on both tabs passed.

This is a buying plan in retail dollars. It is not an inventory valuation for taxes or your books.

## Example

The sample is a fictional gift shop: $61,500.00 of stock at retail on 01/01/2027, a 55% markup and 10 POs placed between 11/10/2026 and 12/12/2026, none received yet. The ratios and sales are made up, not typical figures.

| Month | Sales | Markdowns | BOM | EOM | Purchases | On order | OTB retail | OTB cost |
|---|---|---|---|---|---|---|---|---|
| Jan 2027 | $18,000.00 | $2,700.00 | $61,500.00 | $64,000.00 | $23,200.00 | $9,100.00 | $14,100.00 | $6,345.00 |
| Feb 2027 | $20,000.00 | $1,000.00 | $64,000.00 | $72,800.00 | $29,800.00 | $16,000.00 | $13,800.00 | $6,210.00 |
| Mar 2027 | $26,000.00 | $800.00 | $72,800.00 | $78,000.00 | $32,000.00 | $20,000.00 | $12,000.00 | $5,400.00 |
| Apr 2027 | $30,000.00 | $900.00 | $78,000.00 | $85,000.00 | $37,900.00 | $20,000.00 | $17,900.00 | $8,055.00 |
| May 2027 | $34,000.00 | $1,000.00 | $85,000.00 | $72,800.00 | $22,800.00 | $25,000.00 | -$2,200.00 | -$990.00 |
| Jun 2027 | $28,000.00 | $2,500.00 | $72,800.00 | $67,200.00 | $24,900.00 | $0.00 | $24,900.00 | $11,205.00 |

The season adds up to $170,600.00 of planned purchases, $90,100.00 on order, and $80,500.00 open to buy at retail ($36,225.00 at cost). May is the 1 month over plan, and **K10** reads "Over by $2,200.00". January's on order is PO-301 ($5,500.00, due 01/12/2027) plus PO-302 ($3,600.00, due 01/26/2027).

The trap: a scratch copy that left out on order said January had $23,200.00 to buy, so the $9,100.00 already ordered would be bought twice. A second copy subtracted the POs at cost ($4,095.00) from the retail plan and left $19,105.00, which is $5,005.00 too much. A third spent the $14,100.00 retail figure as cost dollars, which buys $31,333.33 at retail, $17,233.33 more than planned.

## Troubleshooting

### A PO shows "Check: delivery outside the plan months"
The delivery date falls outside the six months, often a typo in the year (02/09/2028 instead of 02/09/2027). That PO counts in no month, and **B16** totals such POs.

### On order dropped after goods arrived
That is by design. When Received? is Yes, the PO leaves on order because the goods are now in your stock. In an edge copy, PO-301 marked Yes cut January's on order to $3,600.00 and raised OTB to $19,600.00. Type your new count over that month's BOM in column **E** to re-plan from actual stock.

### A month says "Check: ratio below 1 (type 3.2, not 32%)"
The stock-to-sales ratio was typed as a percent. A ratio of 0.26 in April made March's purchases -$38,200.00 and March "Over by $58,200.00". Type the ratio as a plain number.

### B18 says "Check: type markup as 55% (0.55), not 55"
The markup was typed as 55, so the cost column is meaningless (-$761,400.00 for January in the edge copy). Retype it as 55%.

## Template

[Download the .xlsx](templates/tidy-tabs-open-to-buy-plan.xlsx)

**Plan** has the inputs in **B1:B3**, the months in rows **6** to **12** (yellow sales, markdowns and ratios, gray formulas), Note in **K**, Check in **L**, season totals in row **13** and the summary in **B15:B18**.

**Orders** has 200 PO rows in **5** to **204**: yellow PO #, Vendor, Order date, Delivery date, Cost, Retail value and Received? (dropdown), then gray Markup and Check. Check flags a delivery that is not a date or falls outside the plan months, a blank retail value, Received? other than Yes or blank, and a markup more than 5 points under **B3**. It does not flag a PO marked received with a delivery date still in the future.

**How to use** lists the steps and common mistakes. The plan uses one markup for the whole shop; make a copy per category if your markups differ. Both tabs print in Landscape on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
