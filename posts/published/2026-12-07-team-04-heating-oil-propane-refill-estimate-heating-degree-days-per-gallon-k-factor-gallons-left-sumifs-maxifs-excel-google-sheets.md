---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-estimate-when-your-heating-oil.html
title: How to Estimate When Your Heating Oil Tank Needs a Refill in Excel and Google Sheets
labels: excel-formulas, formulas, expenses
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with a missing temperature day, high below low, a partial delivery after the last full fill, text gallons, a bad Yes/No entry, only one fill to full, no fills, the three traps below and 30 random logs; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Estimate when your heating oil tank needs a refill in Excel and Google Sheets with heating degree days per gallon from your own fills. Free template.
image_prompts: A basement utility room with a heating oil tank on metal legs and a round float gauge on its top, a clipboard with a handwritten delivery log hanging from a nail on the wall beside it, and a dial thermometer mounted outside a small frosted window, cool winter light, gauge markings and all writing blurred and unreadable, no logos
image_alt: Basement heating oil tank with a float gauge beside a clipboard delivery log
threads: Track degree days, not calendar days, to guess when the oil tank needs a refill.\nDivide the degree days between two fills to full by the gallons delivered: 5.20 in the sample.\nThen 233.0 degree days since the 11/30 fill is about 44.8 gallons used. Your gauge still wins.
---
Turn each day's high and low into heating degree days with `=MAX(0,$B$1-(B5+C5)/2)`, where Daily **B1** holds the base temperature, 65. Divide the degree days between two fills to full by the gallons delivered in that window to get degree days per gallon, then estimate gallons used since the last fill as degree days since / that ratio. In the sample, the ratio is about 5.20, so 233.0 degree days since the 11/30/2026 fill means about 44.8 gallons used.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, IF, IFERROR and ISNUMBER.

![Heating oil refill estimate sheet with fictional daily temperatures, deliveries and gallons left](images/2026-12-07-team-04-heating-oil-propane-refill-estimate-heating-degree-days-per-gallon-k-factor-gallons-left-sumifs-maxifs-excel-google-sheets/heating-oil-refill-estimate-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

A heating degree day measures how far a day's average temperature, (high + low) / 2, falls below a base. The [EIA's degree days explainer](https://www.eia.gov/energyexplained/units-and-calculators/degree-days.php) says the base used in the United States is 65 F. A day averaging 40 F has 25 degree days; a warm day has 0, never a negative. Some heating oil dealers call degree days per gallon a K-factor.

This is an estimate, not a reading. The real tank gauge and your supplier's reading always win.

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Daily** tab, keep 65 in **B1** or type your own base. Type one row per day from row 5: **A** Date, **B** High F, **C** Low F. Skip no day.
2. Column **D** holds `=IF(OR(NOT(ISNUMBER(A5)),NOT(ISNUMBER(B5)),NOT(ISNUMBER(C5))),"",MAX(0,$B$1-(B5+C5)/2))`. Column **E** flags missing or bad entries.
3. On the **Fills** tab, type each delivery from row 5: **A** Delivery date, **B** Gallons delivered, **C** Filled to full (Yes or No). A partial delivery is No.
4. Column **D** finds the previous fill to full: `MAXIFS($A$5:$A$54,$C$5:$C$54,"Yes",$A$5:$A$54,"<"&A5)`, inside a guard that leaves the first full fill blank. Per [Microsoft's MAXIFS help](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883), MAXIFS needs Office 2019 or a Microsoft 365 subscription.
5. Column **E** adds degree days after the previous full fill, up to and including this one: `=IF(D5="","",SUMIFS(Daily!$D$5:$D$404,Daily!$A$5:$A$404,">"&D5,Daily!$A$5:$A$404,"<="&A5))`. Column **F** adds every delivery in the same window, partial ones included. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
6. Column **G** divides, `E5/F5`, to get degree days per gallon. Columns **H** and **I** flag missing temperature days and other problems.
7. On the **Estimate** tab, type the gallons in the tank after a fill to full in **B1**, your reorder level in **B2**, and how many recent days to average in **B3**.
8. Read the results: **B6** averages the ratios from Fills, **B9** is degree days since the last fill to full, **B11** is gallons used (`=B9/B6`), and **B12** is gallons left (`=B1+B10-B11`, where B10 adds partial deliveries since).
9. **B13** averages degree days per day over the last B3 days, **B14** turns that into gallons per day, **B15** gives days to the reorder level, and **B16** the date. **B17** should be 0.

Hot water from the same tank is already inside the ratio. Propane works the same way in gallons.

## Example

The sample data is fictional: daily highs and lows from 10/01/2026 to 12/06/2026 and four deliveries.

| Delivery date | Gallons | Filled to full | Previous fill to full | Degree days since | Gallons since | Degree days per gallon |
|---|---|---|---|---|---|---|
| 09/30/2026 | 150.0 | Yes | | | | |
| 11/02/2026 | 63.4 | Yes | 09/30/2026 | 329.5 | 63.4 | 5.20 |
| 11/16/2026 | 50.0 | No | | | | |
| 11/30/2026 | 85.8 | Yes | 11/02/2026 | 706.0 | 135.8 | 5.20 |

The 11/30 row counts the 50-gallon partial delivery plus the 85.8 gallons that topped the tank off.

On **Estimate**, with 240 gallons after the last fill, a 70-gallon reorder level and 14 recent days:

| Estimate | Value |
|---|---|
| Degree days per gallon | 5.20 |
| Degree days since 11/30/2026 | 233.0 |
| Gallons used since | 44.8 |
| Gallons left | 195.2 |
| Recent degree days per day | 33.29 |
| Recent gallons per day | 6.40 |
| Days to 70 gallons | 19.5 |
| Estimated date to reorder | 12/25/2026 |

That date assumes the next days are as cold as the last 14.

## Troubleshooting

### The tank seems to empty faster than the sheet expected
You measured from a partial delivery. In a LibreOffice copy, counting from the 11/16 partial delivery with only its 85.8 gallons gave 401.0 / 85.8 = 4.67 instead of 5.20, so the tank looks like it empties about 10% faster. Measure only between two fills to full, and add every delivery in between.

### Degree days per gallon comes out a little high
Delivery days were counted in both windows. Using `">="` on both ends for 11/02 to 11/30 gave 724.0 / 135.8 = 5.33 instead of 706.0 / 135.8 = 5.20. Keep `">"` for the previous fill and `"<="` for this one.

### A month of degree days looks too low
You used one monthly average high and low instead of daily rows. In a copy, October from the monthly averages gave 278.0 degree days against 296.5 summed by day.

### Check says 1 day without temperatures
A day's high or low is missing. In a copy with the 11/05 temperatures deleted, the 11/30 window dropped to 692.5 degree days and the ratio to 5.10. Fill in the day; a missing day counts as no degree days and makes the estimate low.

### Estimate shows blank cells
You have fewer than two fills to full. In a copy with only the 09/30 fill marked Yes, B6 and B11 to B16 stayed blank with no error.

This sheet only does arithmetic on your temperatures and deliveries. It gives no safety, ordering, pricing or supplier advice: your gauge and your supplier decide.

## Template

[Download the .xlsx](templates/tidy-tabs-heating-degree-days-refill.xlsx)

**Daily** has the base in **B1** and yellow **A:C** for rows **5** to **404**. **Fills** has yellow **A:C** for rows **5** to **54**, with results in **D:I**. **Estimate** has your inputs in **B1:B3** and results in **B6:B17**. **How to use** explains each step. Yellow cells are for typing; gray cells hold formulas.

Delete the sample rows on Daily and Fills, then type your own log.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
