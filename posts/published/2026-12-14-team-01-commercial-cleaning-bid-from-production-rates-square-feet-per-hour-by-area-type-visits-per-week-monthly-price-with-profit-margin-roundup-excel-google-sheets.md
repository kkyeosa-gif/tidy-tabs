---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-price-commercial-cleaning-bid.html
title: How to Price a Commercial Cleaning Bid From Production Rates in Excel and Google Sheets
labels: excel-formulas, small-business, pricing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Price a commercial cleaning bid in Excel and Google Sheets from production rates by area type, visits per week and your profit margin. Free bid calculator.
image_prompts: An empty small office suite at night after closing, a janitorial cart with spray bottles, folded microfiber cloths and a mop bucket parked beside carpeted cubicles, a measuring wheel leaning against the cart and a clipboard with a paper floor plan on top, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Janitorial cart with a mop bucket and measuring wheel in an empty office at night
threads: Restrooms were 3.9% of the floor and 21.3% of the hours in the sample cleaning bid.\nOne blended 2,800 sq ft an hour for every area priced it $305.00 under.\nGive each area its own rate: sq ft / sq ft per hour x times per week, then x 52 / 12 for the month.
---
Give every area its own production rate: hours per week = sq ft / that area's sq ft per hour x times cleaned per week, hours per month = weekly hours x 52 / 12, and the monthly price = cost / (1 - profit margin), rounded up with `MAX(minimum, ROUNDUP(price / 5, 0) * 5)`. In the sample 9,310 sq ft office, restrooms are 3.9% of the floor but 21.3% of the hours, and the bid comes to $2,640.00 a month at a 20% margin.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Bid tab with eight office areas, weekly cleaning hours and a $2,640 monthly price](images/2026-12-14-team-01-commercial-cleaning-bid-from-production-rates-square-feet-per-hour-by-area-type-visits-per-week-monthly-price-with-profit-margin-roundup-excel-google-sheets/cleaning-bid-calculator-template.png) *The Bid tab of the template (empty area rows hidden) with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On **Rates**, type one row per area type from row **5**: **A** Area type, **B** Sq ft per hour (what one cleaner finishes in an hour). The sample rates are made up, so time your own crew.
2. On **Bid**, fill **B1:B7**: customer, visits per week, labor cost per hour, supplies % of labor, profit margin, minimum monthly price and the round-up step. Type 8% and 20%, not 8 and 20.
3. Labor cost per hour is one number you type. The sheet does not say what it should include and gives no advice on wages, payroll taxes, insurance or contract terms.
4. From row **10**, type one row per area: **A** Area, **B** Area type (dropdown), **C** Sq ft, and **D** Times per week only when it is not every visit.
5. Column **E** looks up that area type's rate: `=IF(B10="","",IFERROR(N(INDEX(Rates!$B$5:$B$24,MATCH(B10,Rates!$A$5:$A$24,0))),""))`. See [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd).
6. Column **G** uses **B2** when **D** is blank. Column **H** is hours per week: `=IF(OR(N(E10)<=0,G10=""),"",MAX(0,N(C10))/E10*MAX(0,N(G10)))`. **H41** adds them up.
7. **B43** turns weekly hours into monthly hours with `=H41*52/12`. A month averages about 4.33 weeks, not 4.
8. **B44** is labor (`=ROUND(B43*N(B3),2)`), **B45** supplies (`=ROUND(B44*N(B4),2)`) and **B46** cost (`=B44+B45`).
9. **B47** is the price before rounding, cost / (1 - margin). It stays blank if the margin is not 0% to under 100%.
10. **B48** is the monthly price: `=IF(B47="","",MAX(N(B6),IF(N(B7)>0,ROUNDUP(B47/B7,0)*B7,ROUND(B47,2))))`. See [Microsoft's ROUNDUP help](https://support.microsoft.com/en-us/office/roundup-function-f8bc9b23-e795-47db-8703-db171d0c42a7) or [Google's ROUNDUP help](https://support.google.com/docs/answer/3093443).
11. Read **B56**. It says OK only when every input and area row is in order.

Margin is profit divided by price, and markup is profit divided by cost. If those two get mixed up, see our [markup vs margin post](https://tidytabs.blogspot.com/2026/10/how-to-calculate-markup-and-profit.html).

## Example

The customer, areas, rates, costs and prices are fictional: an office cleaned 5 nights a week at $24.00 an hour, supplies 8%, a 20% margin, a $600.00 minimum and a $5.00 round-up step.

| Area | Area type | Sq ft | Sq ft per hour | Times per week | Hours per week | Share of hours |
|---|---|---|---|---|---|---|
| Front lobby | Lobby and hallway | 900 | 3,500 | 5 | 1.29 | 6.8% |
| Private offices (8) | Office (carpet) | 2,400 | 2,800 | 5 | 4.29 | 22.8% |
| Open work area | Office (carpet) | 3,200 | 2,800 | 5 | 5.71 | 30.4% |
| Hallways | Lobby and hallway | 1,100 | 3,500 | 5 | 1.57 | 8.4% |
| Conference room | Conference room | 600 | 3,000 | 2 | 0.40 | 2.1% |
| Break room | Break room | 350 | 1,200 | 5 | 1.46 | 7.8% |
| Restrooms (2) | Restroom | 360 | 450 | 5 | 4.00 | 21.3% |
| File and storage room | Storage room | 400 | 5,000 | 1 | 0.08 | 0.4% |

The 9,310 sq ft take 18.80 hours a week, or 81.45 a month: labor $1,954.73, supplies $156.38, cost $2,111.11. Cost / 0.8 is $2,638.89, rounded up to $2,640.00 a month, $121.85 a visit and $528.89 profit (20.0%).

Restrooms are 3.9% of the floor but 21.3% of the hours, because they clean at 450 sq ft an hour.

Three shortcuts, same rounding and minimum:

| Shortcut | Monthly price | Under the right price by |
|---|---|---|
| One blended 2,800 sq ft an hour, every area every visit | $2,335.00 | $305.00 |
| 4 weeks a month, not 52 / 12 | $2,440.00 | $200.00 |
| 20% markup on cost, not a 20% margin | $2,535.00 | $105.00 |

The markup price leaves a real margin of 16.7%, not 20%.

## Troubleshooting

### An area row says "Check: area type not on Rates (spelling or a space)"
The area type does not match a Rates row, often because of a trailing space. In an edge copy, "Restroom " with a space dropped the restrooms out of the hours, and the price fell to $2,080.00. Pick the type from the dropdown; case does not matter.

### The price is blank and B56 says "Check: margin must be under 100% (type 20%, not 20)"
The margin was typed as 20, so the sheet read it as 2,000%. **B47:B53** stay blank instead of showing #DIV/0!. Retype it as 20%.

### A row says "Check: more times than visits"
**D** is higher than **B2**, such as a conference room at 6 a week on 5 visits. The row is still priced at 6 ($2,755.00 in the sample), so fix **D** or **B2**.

### The price equals the minimum
In an edge copy, 1,000 sq ft of carpeted offices cost $200.57 a month, $250.71 before rounding, so **B48** showed the $600.00 minimum.

## Template

[Download the .xlsx](templates/tidy-tabs-cleaning-bid-calculator.xlsx)

**Rates** has 20 area type rows with gray minutes per 1,000 sq ft, areas on Bid and a Check.

**Bid** has the inputs, 30 area rows (**10** to **39**) and the price block in **B43:B56**, from hours per month to price per sq ft, profit, margin and an overall Check. A note in row **58** says to hide rows 43-47 before printing to show only the price; that was not tried.

**How to use** lists the steps, sample results and common mistakes. For more than 30 areas it says to insert rows above row 39; only an entry in row 39 was checked.

Type over the yellow sample cells. Bid prints on one Landscape page, the other tabs in Portrait, all US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
