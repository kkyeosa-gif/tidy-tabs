---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-forecast-projects-final-cost.html
title: How to Forecast a Project's Final Cost From Percent Complete in Excel and Google Sheets
labels: excel-formulas, small-business, freelancers
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Forecast a project's final cost from percent complete in Excel and Google Sheets: earned value by cost line, final cost two ways, over or under budget.
image_prompts: A small video production studio, a camera on a tripod next to a folded light stand, hard-shell equipment cases with rental tags on the floor, a printed paper budget sheet and a calculator on an edit desk, no people, all writing and screens blurred and unreadable, no logos or brand names
image_alt: Video studio with a camera on a tripod, rental gear cases and a paper budget
threads: Your spending view says 57.4% spent, $11,750.00 left. Sounds under budget.\nForecast each line from percent complete instead, with spent / percent complete if the pace holds.\nThe sample $27,600.00 video project is headed for $32,650.00, $5,050.00 over.
---
For each cost line, earned = budget x percent complete, then forecast the final cost two ways: spent + budget - earned if the rest goes to plan, or spent / percent complete if the current pace continues, keeping 100% lines at what was spent and 0% lines at the plan forecast. In the sample, a $27,600.00 video project that is 48.8% done with $15,850.00 spent is headed for $29,980.00 to $32,650.00.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Lines tab with budget, spent, percent complete and two final cost forecasts per line](images/2026-12-13-team-05-project-budget-forecast-final-cost-from-percent-complete-earned-value-estimate-at-completion-by-cost-line-over-under-budget-excel-google-sheets/project-cost-forecast-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Lines** tab, type the project name in **B1** and the as-of date in **B2**.
2. From row **5**, type one row per cost line: **A** Cost line, **B** Budget, **C** Spent so far and **D** Percent complete. Type the percent as 50%, not 50.
3. Percent complete is your judgment of the work done, not the share of money spent. If the edit is a fifth finished, type 20% even if half the editing money is gone.
4. Column **E** is earned, the budget value of the work done: `=IF(NOT(ISNUMBER(B5)),"",ROUND(B5*MAX(0,MIN(1,N(D5))),2))`. MAX and MIN hold the percent between 0% and 100%, so a typo cannot inflate it. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c) or [Google's ROUND help](https://support.google.com/docs/answer/3093440).
5. Column **F** is the forecast if the rest goes to plan: `=IF(E5="","",IF(N(D5)>=1,N(C5),ROUND(N(C5)+B5-E5,2)))`. It adds the budget for the unfinished work to what you spent.
6. Column **G** is the forecast if the trend continues: `=IF(E5="","",IF(N(D5)>=1,N(C5),IF(N(D5)<=0,F5,ROUND(N(C5)/D5,2))))`. The rest of the line costs what the finished part did. A 100% line forecasts what was spent, and a 0% line has no trend yet, so it takes the plan forecast from **F**.
7. Column **H** is over or under budget on the trend: `=IF(G5="","",ROUND(G5-B5,2))`. A positive number means over budget, a negative number under.
8. Read column **I**. It flags a percent over 100%, money spent on a 0% line, a line with no budget and a blank percent.
9. On the **Summary** tab, **B15** adds the plan forecasts (`=SUM(Lines!$F$5:$F$54)`) and **B17** adds the trend forecasts. **B16** and **B18** show each one against the budget.
10. **B20** names the line with the largest overrun: `=IF(COUNT(Lines!$H$5:$H$54)=0,"",IF(MAX(Lines!$H$5:$H$54)<=0,"None",INDEX(Lines!$A$5:$A$54,MATCH(MAX(Lines!$H$5:$H$54),Lines!$H$5:$H$54,0))))`. See [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd).

This is a forecast from your own numbers. It gives no contract, change-order or client-billing advice.

## Example

The project, client and amounts are fictional: a brand video with eight cost lines, as of 12/11/2026.

| Cost line | Budget | Spent | % done | Earned | Plan | Trend | Over (+) / under (-) |
|---|---|---|---|---|---|---|---|
| Pre-production | $2,400.00 | $2,650.00 | 100% | $2,400.00 | $2,650.00 | $2,650.00 | $250.00 |
| Crew days | $9,600.00 | $6,000.00 | 50% | $4,800.00 | $10,800.00 | $12,000.00 | $2,400.00 |
| Gear rental | $3,200.00 | $2,100.00 | 60% | $1,920.00 | $3,380.00 | $3,500.00 | $300.00 |
| Location fees | $1,800.00 | $1,800.00 | 100% | $1,800.00 | $1,800.00 | $1,800.00 | $0.00 |
| Editing | $6,000.00 | $1,500.00 | 20% | $1,200.00 | $6,300.00 | $7,500.00 | $1,500.00 |
| Color and sound | $2,500.00 | $0.00 | 0% | $0.00 | $2,500.00 | $2,500.00 | $0.00 |
| Music and stock footage | $900.00 | $450.00 | 50% | $450.00 | $900.00 | $900.00 | $0.00 |
| Travel | $1,200.00 | $1,350.00 | 75% | $900.00 | $1,650.00 | $1,800.00 | $600.00 |

The Summary shows a budget of $27,600.00, $15,850.00 spent (57.4%) and $13,470.00 earned, so 48.8% of the work is done. That is $0.85 of planned work per dollar spent. The plan forecast is $29,980.00 ($2,380.00 over) and the trend forecast is $32,650.00 ($5,050.00 over). The largest overrun is Crew days, $12,000.00 on a $9,600.00 budget.

Travel shows "Note: already over budget" because $1,350.00 is spent on a $1,200.00 line that is only 75% done.

The wrong way: the spending view alone says "57.4% spent, $11,750.00 left," which reads as under budget. Dividing total spent by the plain average of the eight percents (56.875%) gives $27,868.13, about on budget, and hides a $5,050.00 overrun. The average weighs a $900.00 line the same as a $9,600.00 line. And spent / percent on the 0% Color and sound line returns #DIV/0!.

## Troubleshooting

### Earned shows the full budget and both forecasts equal spent
The percent was typed as 50 instead of 50%, so the sheet read it as 5,000%. Column **E** caps it at 100%, and column **I** shows "Check: percent over 100% (type 50%, not 50)". Retype it with the percent sign.

### A line says "Check: money spent but 0% done"
A deposit was paid on a line with no work done yet. In an edge copy, a $750.00 deposit on Color and sound made both forecasts $3,250.00, spent plus the full budget. Raise the percent once work on that line starts.

### A line says "Check: no budget on this line (budget 0)"
A line was added mid-project with no budget. It still forecasts (a $0.00-budget drone line with $600.00 spent at 50% forecasts $1,200.00 on the trend), but its over/under equals the whole forecast. Give it a budget if the client approved one.

### A line says "Check: percent complete blank (counted as 0%)"
The percent cell is empty, so the line is treated as not started and forecasts spent + budget. Type 0% if that is true, or the real percent.

## Template

[Download the .xlsx](templates/tidy-tabs-project-cost-forecast.xlsx)

**Lines** has the project and as-of date in **B1:B2** and 50 cost lines in rows **5** to **54**: yellow inputs in **A:D**, gray formulas for Earned, both forecasts and Over/under in **E:H**, and Check in **I**. Percent complete has a 0% to 100% warning.

**Summary** is all gray: budget, spent, % of budget spent, budget left, earned, % of the work done, planned work per dollar spent, both forecasts with over/under, the line with the largest overrun and its amount, the count of lines showing Check, and an overall Check in **B23**.

**How to use** lists the steps, the sample results, common mistakes and a note on earned value terms (EV, EAC).

Type over the yellow sample rows with your own cost lines. Lines prints in Landscape and the other tabs in Portrait, all on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
