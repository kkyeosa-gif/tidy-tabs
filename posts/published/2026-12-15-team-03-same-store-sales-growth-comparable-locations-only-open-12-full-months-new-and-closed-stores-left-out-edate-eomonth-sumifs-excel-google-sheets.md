---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-calculate-same-store-sales.html
title: How to Calculate Same-Store Sales Growth in Excel and Google Sheets
labels: excel-formulas, small-business, sales
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Calculate same-store sales growth in Excel and Google Sheets: count only locations open 12 full months, so new and closed stores do not bend the total.
image_prompts: The counter of a small neighborhood bagel shop just before opening, wire baskets of fresh bagels on wooden shelves behind a glass case, a curl of paper register tape beside a ring of keys with four colored tags for different locations, no people, all writing, labels and screens blurred and unreadable, no logos or brand names
image_alt: Bagel shop counter with baskets of bagels, register tape and a ring of keys
threads: Sales up 29.16%, or did you just open more stores?\nCount a store's month only once it has been open 12 full months, and flag last year's base months the same way.\nIn the sample bagel shop, comparable stores are up 5.44%.
---
Count a location's sales only in months when it opened at least 12 full months earlier, `E5<=EDATE(D5,-Summary!$B$3)`, and is still open at the month's end, `F5>EOMONTH(D5,0)` or blank. Flag last year's base months the same way from next year's side, add the flagged sales with `SUMIFS`, and take growth from the totals. In the sample bagel shop, total sales are up 29.16% for January to November 2026, but comparable stores are up 5.44%.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Summary tab where all stores grew 29.16% but comparable stores grew 5.44%](images/2026-12-15-team-03-same-store-sales-growth-comparable-locations-only-open-12-full-months-new-and-closed-stores-left-out-edate-eomonth-sumifs-excel-google-sheets/same-store-sales-growth-template.png) *The Summary tab of the template (Base stores and Check columns hidden) with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Stores** tab, from row **5**, type **A** Store, **B** Opened and **C** Closed (leave it blank while the store is open). Dates are MM/DD/YYYY. Keep one row per store.
2. On the **Sales** tab, from row **5**, type **A** Store (pick it from the dropdown), **B** any date in the month and **C** that month's sales. Keep last year's months too: they are the base.
3. Column **D** turns the date into the first of the month: `=IF(NOT(ISNUMBER(B5)),"",DATE(YEAR(B5),MONTH(B5),1))`. **E** and **F** look up the store's opened and closed dates with `INDEX` and `MATCH`.
4. Column **G** flags a comp month: `=IF(OR(D5="",N(E5)=0),"",IF(AND(E5<=EDATE(D5,-Summary!$B$3),OR(F5="",F5>EOMONTH(D5,0))),1,0))`. See [Microsoft's EDATE help](https://support.microsoft.com/en-us/office/edate-function-3c920eb2-6e66-44e7-a1f5-753ae47ee4f5) or [Google's EDATE help](https://support.google.com/docs/answer/3092974).
5. Column **H** flags the same row as a base month, testing it from next year's side: `=IF(OR(D5="",N(E5)=0),"",IF(AND(E5<=EDATE(D5,12-Summary!$B$3),OR(F5="",F5>EOMONTH(D5,12))),1,0))`. A store that closes partway through a month drops that month and the same month last year. See [Microsoft's EOMONTH help](https://support.microsoft.com/en-us/office/eomonth-function-7314ffa1-2bc9-4005-9d66-f49db127d628) or [Google's EOMONTH help](https://support.google.com/docs/answer/3093044).
6. On the **Summary** tab, type the report year in **B1** (2026), the last month to include in **B2** (11 = January to November) and the months a store must be open before it counts in **B3** (12).
7. Rows **6** to **17** add the flagged sales per month. **G6** is comp sales this year, `=IF(B6="","",SUMIFS(Sales!$C$5:$C$1004,Sales!$D$5:$D$1004,A6,Sales!$G$5:$G$1004,1))`, and **H6** uses `EDATE(A6,-12)` with the **H** flag for last year. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
8. **F** and **J** count comp stores and base stores with [COUNTIFS](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842). **K** says OK when they match.
9. Read row **19**: **I19** is comp growth, `=IF(N(H19)=0,"",G19/H19-1)`, and **E19** is growth for all stores. **J3** should say OK.

The 12-month rule is a setting you choose, not an accounting standard. Many businesses use 12 full months, and some use 13 or more. In the sample, **B3** = 13 gives +4.80% and 18 gives +1.30%. The sheet asks for 12 or more, because under 12 the same month last year falls before the store opened. This is a management comparison, not a reporting standard, and it makes no accounting or investor-reporting claim.

## Example

The bagel shop, its five locations and every sales figure are fictional. Downtown opened 03/01/2019 and Riverside 08/15/2021. The Mall kiosk closed 06/30/2025, Eastgate opened 05/15/2025 and Northside opened 03/10/2026.

| Month | All stores 2026 | All stores 2025 | Total growth | Comp stores | Comp 2026 | Comp 2025 | Comp growth |
|---|---|---|---|---|---|---|---|
| Jan 2026 | $84,090.00 | $69,700.00 | 20.65% | 2 | $60,640.00 | $59,860.00 | 1.30% |
| Apr 2026 | $124,150.00 | $85,000.00 | 46.06% | 2 | $73,950.00 | $73,000.00 | 1.30% |
| May 2026 | $130,350.00 | $101,980.00 | 27.82% | 2 | $77,640.00 | $76,650.00 | 1.29% |
| Jun 2026 | $134,090.00 | $115,670.00 | 15.92% | 3 | $110,760.00 | $102,710.00 | 7.84% |
| Nov 2026 | $121,670.00 | $93,200.00 | 30.55% | 3 | $100,500.00 | $93,200.00 | 7.83% |
| Jan to Nov | $1,305,010.00 | $1,010,360.00 | 29.16% | | $979,120.00 | $928,630.00 | 5.44% |

Eastgate opened 05/15/2025, so it joins the comp set in June 2026 and the comp store count goes from 2 to 3. The Mall kiosk and Northside never count.

The per-store block in rows **23** to **42** shows where the growth came from:

| Store | Comp months | Comp 2026 | Comp base 2025 | Comp growth |
|---|---|---|---|---|
| Downtown | 11 | $469,370.00 | $455,700.00 | +3.00% |
| Riverside | 11 | $333,000.00 | $336,350.00 | -1.00% |
| Eastgate | 6 | $176,750.00 | $136,580.00 | +29.41% |
| Northside | 0 | $0.00 | $0.00 | |

Northside's $192,330.00 is in the total but not in comp sales.

## Troubleshooting

### Comp growth does not match the average of the monthly rates
Averaging the 11 monthly comp rates in **I6:I16** gives 4.87%, but the totals give 5.44%. A small month weighs as much as a big one in an average, and Eastgate is only in the second half of the year. Use **I19**.

### Growth jumps once you count every store opened before this year
Counting every open store that opened before 01/01/2026 gives +18.20%. Eastgate's January to April 2026 sales are then compared with nothing, because it was not open in January to April 2025. The two flags in **G** and **H** prevent this.

### K says "Check: a comparable store is missing a month"
A comp store has a month on one side and not the other. In a test copy with Downtown's March 2026 row deleted, March comp growth showed -57.95% and the year +1.01%. Type the missing month.

### A row says "Check: store not on Stores"
The store name on **Sales** does not match **Stores**, often because of a trailing space such as "Downtown ". That row is left out of comp sales. Pick the name from the dropdown.

## Template

[Download the .xlsx](templates/tidy-tabs-same-store-sales-growth.xlsx)

**Summary** has yellow inputs in **B1:B3**, Check counts and an overall Check in **J1:J3**, the month table in rows **6** to **17**, year-to-date totals in row **19** and the per-store block in rows **23** to **42**. It prints on one US Letter page in Portrait.

**Sales** has 1,000 rows (**5** to **1004**) with yellow inputs in **A:C** and gray formulas in **D:I**. **Stores** holds up to 20 locations in rows **5** to **24**. **How to use** lists the steps, the sample results and the common mistakes.

Type over the yellow sample data with your own. A store that closed for a remodel and reopened keeps one row and one date range.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
