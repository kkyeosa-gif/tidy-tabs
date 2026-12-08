---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-see-which-months-your-quarterly.html
title: How to See Which Months Your Quarterly and Yearly Bills Are Due in Excel and Google Sheets
labels: excel-formulas, small-business, expenses
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with the year set to 2027, 2026 and 2028, plus scratch copies with the month-only MOD formula, a text amount, a missing first due date, Every 0 and 2.5, due dates on the 31st, a bill first due in 2028, a text year and 40 random bill sets checked against a Python model; every value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: See which months your quarterly, yearly and every-2-years bills are due in Excel and Google Sheets with a 12-month grid. Free bill calendar template.
image_prompts: A home office wall with a year-at-a-glance paper planner pinned to a cork board, a few colored sticky dots placed on scattered months, and a tabbed accordion file folder stuffed with bills on the desk below with a small pile of envelopes, soft daylight, all printed text blurred and unreadable, no logos
image_alt: Year planner with colored dots on a cork board above an accordion bill folder
threads: Your bills average $1,995.25 a month, so why does September hurt?\nCar insurance every 6 months and the yearly warehouse club land together: $2,530.00.\nCount months across years, not just month numbers, or a bill due every 2 years shows up every year.
---
For each bill and month, count the months since the first due date across years with `=(YEAR(E$4)-YEAR($C5))*12+MONTH(E$4)-MONTH($C5)`, and show the amount when that number is 0 or more and divides evenly by the interval: `=IF(AND(m>=0,MOD(m,$D5)=0),$B5,0)`, where m is that count. In the sample, the bills average $1,995.25 a month, but September comes to $2,530.00 and December to $1,775.00.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post.

![Twelve sample household bills placed in a January to December 2027 due grid](images/2026-12-07-team-02-bill-due-calendar-which-months-quarterly-yearly-every-2-years-bills-are-due-12-month-grid-mod-excel-google-sheets/bill-due-calendar-12-month-grid-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Bills** tab, type the year in **B1**, such as 2027. **E4:P4** become January to December of that year with `=DATE($B$1,n,1)` inside a guard.
2. Type one bill per row starting in row 5: **A** Bill, **B** Amount, **C** First due date, **D** Every (months between due dates: 1, 2, 3, 6, 12 or 24).
3. For First due date, type any date the bill was or will be due, even years back. Only its month and year matter, so 03/15/2026 and 03/31/2026 give the same grid.
4. The grid cell counts months across years: `(YEAR(E$4)-YEAR($C5))*12+MONTH(E$4)-MONTH($C5)`. For a bill first due 03/15/2026 and the month September 2027, that is 12 + 9 - 3 = 18.
5. The bill is due in that month when the count is 0 or more and `MOD(count,$D5)=0`. Eighteen divides evenly by 6, so a 6-month bill shows its amount in September. See [Microsoft's MOD help](https://support.microsoft.com/en-us/office/mod-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3) and [Microsoft's YEAR help](https://support.microsoft.com/en-us/office/year-function-c64f017a-1354-490d-981f-578e8ec8d3b9).
6. The full cell in **E5** wraps that test in guards: it shows 0 (displayed blank) when an input is not a number or Every is not a whole number of months.
7. Column **Q** adds the row for the year. Column **R** (Check) flags bad inputs, or shows "Not due in 2027" for a bill with no due month this year.
8. Row **66** adds each month. **B69** is the year total and **B70** the average month. **B71:B74** give the biggest and smallest month and their names with `INDEX(E4:P4,MATCH(B71,E66:P66,0))`. **B76** says OK when the grid total equals the row totals.

To lay out the next year, change **B1**. Nothing else needs retyping.

## Example

The sample data is fictional: 12 household bills for 2027.

| Bill | Amount | First due | Every | Due in 2027 |
|---|---|---|---|---|
| Rent | $1,650.00 | 01/01/2026 | 1 | Every month |
| Phone | $85.00 | 06/12/2025 | 1 | Every month |
| Car insurance | $690.00 | 03/15/2026 | 6 | Mar, Sep |
| Water and sewer | $96.00 | 02/10/2026 | 3 | Feb, May, Aug, Nov |
| Pest control | $120.00 | 01/05/2026 | 3 | Jan, Apr, Jul, Oct |
| Warehouse club | $65.00 | 09/01/2026 | 12 | Sep |
| Streaming yearly plan | $139.00 | 02/20/2026 | 12 | Feb |
| Dog license | $25.00 | 06/01/2026 | 12 | Jun |
| Domain names | $40.00 | 11/12/2026 | 12 | Nov |
| Car registration | $180.00 | 04/30/2026 | 24 | Not due in 2027 |
| Gym | $40.00 | 03/01/2027 | 1 | Mar to Dec |
| Chimney sweep | $210.00 | 10/20/2025 | 24 | Oct |

The month totals in row 66:

| Jan | Feb | Mar | Apr | May | Jun |
|---|---|---|---|---|---|
| $1,855.00 | $1,970.00 | $2,465.00 | $1,895.00 | $1,871.00 | $1,800.00 |

| Jul | Aug | Sep | Oct | Nov | Dec |
|---|---|---|---|---|---|
| $1,895.00 | $1,871.00 | $2,530.00 | $2,105.00 | $1,911.00 | $1,775.00 |

The year comes to $23,943.00, an average of $1,995.25. September is the biggest month because car insurance and the warehouse club land together, and March follows at $2,465.00. December is the smallest at $1,775.00. The average alone would not show any of that.

## Troubleshooting

### A bill every 2 years shows up every year
The formula compares month numbers only, such as `=IF(MOD(MONTH(E$4)-MONTH($C5),$D5)=0,$B5,0)`. In a LibreOffice copy with that formula, the $180.00 car registration (next due 04/2028) appeared in April 2027, and the gym (starts 03/01/2027) appeared in January and February. The year came to $24,203.00, $260.00 too high. Count months across years as in step 4.

### A row stays blank and Check says Check amount
The amount was typed as text, such as " 40" with a space. In a copy, that row showed 0 in every month with "Check amount" in R. Retype it as a plain number. A blank first due date or an Every of 0 or 2.5 also gives 0 and a Check message.

### Check says Not due in 2027
The bill has no due month in the year in B1, like the car registration (next due 04/2028) or a yearly bill first due 06/01/2028. Change B1 to see the year it lands in.

### A bill due on the 31st lands in the wrong months
It does not; only the month counts. In a copy, a bill every 2 months from 12/31/2026 showed in Feb, Apr, Jun, Aug, Oct and Dec, and a bill every 3 months from 01/31/2026 showed in Jan, Apr, Jul and Oct. The exact due day and any grace period are up to each biller.

### The month headers and the whole grid are blank
B1 is not a number, such as "2027x". In a copy, row 4 and the grid went blank, the totals showed 0 and B76 showed "Check the year (B1)". Type the year as a plain number.

This sheet only shows due months and totals. It says nothing about what to pay, save or set aside.

## Template

[Download the .xlsx](templates/tidy-tabs-bill-due-calendar.xlsx)

**Bills** has the year in **B1** and input columns **A:D** for rows **5** to **64**, with a list of 1, 2, 3, 6, 12 and 24 in Every. **E:P** hold the 12-month grid, **Q** the year total per bill, **R** the Check column, row **66** the month totals and **A68:B76** the summary. **How to use** explains each part. Yellow cells are for typing; the rest hold formulas.

Delete the sample rows on Bills, then type your own bills.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
