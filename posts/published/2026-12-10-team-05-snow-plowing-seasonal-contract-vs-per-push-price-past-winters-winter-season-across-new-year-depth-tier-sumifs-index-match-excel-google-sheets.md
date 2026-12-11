---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-compare-seasonal-snow-plowing.html
title: How to Compare a Seasonal Snow Plowing Contract With Per-Push Pricing in Excel and Google Sheets
labels: excel-formulas, small-business, pricing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with storms at every depth boundary (1.9, 2.0, 5.9, 6.0, 9.9, 10.0, 13.9, 14.0 and 24.0 in), 06/30 and 07/01 dates, two rows on one date, a blank depth, a date typed as text, a negative snowfall, a storm outside the compared winters, unlimited and zero included pushes, a depth table out of order, an empty log, the three traps (calendar year, counting dustings, one flat price) and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Compare a seasonal snow plowing contract with per-push pricing over past winters in Excel and Google Sheets, with depth tiers. Free template.
image_prompts: A snowy suburban driveway at dawn with a pickup truck fitted with a plow blade pushing fresh snow, a wooden snow depth stake by the curb and a clipboard of storm notes on the porch rail, no faces visible, all writing blurred and unreadable, no logos or brand names
image_alt: Pickup truck with a plow blade clearing a snowy driveway beside a depth stake
threads: Seasonal snow plowing contract or pay per push?\nLabel each storm with its July to June winter, price it from a depth table with INDEX/MATCH, total with SUMIFS.\nSample: $2,775.00 per push vs $2,960.00 seasonal over 4 winters. Group by calendar year instead and you pay 5 seasonal fees.
---
Label each storm with its winter using `=IF(MONTH(A5)>=7,YEAR(A5),YEAR(A5)-1)&"-"&RIGHT(IF(MONTH(A5)>=7,YEAR(A5)+1,YEAR(A5)),2)`, price it from your depth table with `INDEX(Compare!$E$2:$E$8,MATCH(B5,Compare!$D$2:$D$8,1))`, and total each winter with SUMIFS next to the seasonal price. In the sample, per-push pricing came to $2,775.00 and the seasonal contract to $2,960.00 over 4 winters.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only IF, OR, AND, NOT, ISNUMBER, ISNA, MONTH, YEAR, RIGHT, LEFT, INDEX, MATCH, COUNTIF, COUNTIFS, SUMIFS, SUMPRODUCT, SUM, MAX and COUNT.

![Compare tab with four sample winters, push counts, per-push and seasonal totals side by side](images/2026-12-10-team-05-snow-plowing-seasonal-contract-vs-per-push-price-past-winters-winter-season-across-new-year-depth-tier-sumifs-index-match-excel-google-sheets/snow-plowing-seasonal-vs-per-push-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Compare** tab, type your terms in the yellow cells: **B1** the trigger depth (2.0 in), **B2** the seasonal price ($650.00), **B3** the pushes the seasonal price includes (12, or blank for unlimited) and **B4** the price per extra push ($45.00). These are your own prices or your plower's; the sheet only adds up the storms you log.
2. Type **B5**, the year your first winter starts (2022), and **B6**, how many winters to compare (4, up to 12). Column **A** from row **11** fills in the winter labels, such as 2022-23.
3. Fill the depth table in **D2:E8**: from how many inches, and the price per push. The sample uses 0 $0.00, 2 $45.00, 6 $65.00, 10 $90.00 and 14 $120.00. The first row must be 0 and depths must go up; column **F** says Check if not.
4. On the **Storms** tab, type one row per storm from row **5**: **A** the date and **B** the snowfall in inches. Any row order works.
5. Column **C** (Winter) uses the formula above. A winter runs July 1 to June 30, so a December storm and the January storm after it share one label.
6. Column **D** (Push?) is 1 when the snowfall is at or above B1. Column **E** looks up the price with MATCH type 1, which finds the last depth at or below the snowfall. An ISNA guard prices a storm below the first row at $0.00. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
7. Back on **Compare**, each winter row counts pushes with `=COUNTIFS(Storms!$C$5:$C$504,$A11,Storms!$D$5:$D$504,1)` ([Google's COUNTIFS help](https://support.google.com/docs/answer/3256550)) and totals per-push charges with `=SUMIFS(Storms!$E$5:$E$504,Storms!$C$5:$C$504,$A11)` ([Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b)).
8. The seasonal total is `=$B$2+IF($B$3="",0,MAX(0,C11-$B$3)*$B$4)`: the contract price plus any pushes over the included number. Column **F** names the cheaper option and **G** shows per push minus seasonal.
9. Read the summary in **I10:J24**: totals in **J13:J15**, the average price per push in **J20**, the break-even push count in **J21** and OK or Check in **J24**.

## Example

The sample data is fictional, every snowfall amount included: 57 storms from 11/15/2022 to 04/06/2026, with an October and an April storm, storms of exactly 2.0, 6.0 and 10.0 in, and 7 dustings under the 2.0 in trigger.

| Winter | Storms | Pushes | Per push | Seasonal | Cheaper | Difference |
|---|---|---|---|---|---|---|
| 2022-23 | 16 | 15 | $875.00 | $785.00 | Seasonal | +$90.00 |
| 2023-24 | 9 | 7 | $355.00 | $650.00 | Per push | -$295.00 |
| 2024-25 | 13 | 11 | $580.00 | $650.00 | Per push | -$70.00 |
| 2025-26 | 19 | 17 | $965.00 | $875.00 | Seasonal | +$90.00 |

Over 50 pushes, per push totals $2,775.00 against $2,960.00 seasonal, so per push is $185.00 cheaper in J15. Each option won 2 winters. The average push cost $55.50, so the $650.00 seasonal price pays for about 11.7 pushes (J21). J24 shows OK.

## Troubleshooting

### Every year charges an extra seasonal fee
The storms were grouped by calendar year with YEAR(date). In a LibreOffice copy built that way, the 4 winters split into 5 groups (2022 to 2026), per push stayed $2,775.00, but seasonal charged 5 fees for $3,340.00, and the verdicts became Per push, Seasonal, Per push, Seasonal, Per push. Keep the July-to-June label in column C.

### Seasonal looks worse than it is
Dustings under the trigger were counted as pushes. In a LibreOffice copy with B1 set to 0, the sample showed 57 pushes and seasonal rose to $3,140.00, while per push stayed $2,775.00 because dustings price at the $0.00 row. Set **B1** to the depth your contract plows at; a 1.9 in storm then shows "Under the trigger (no push)".

### Per push wins every winter
One flat price was used for every storm. In a LibreOffice copy at $45.00 per push, per push came to $2,250.00 and won all 4 winters. Fill the depth table so a 6.0 in storm prices at $65.00 and a 14.0 in storm at $120.00. For more on tier lookups, see [how to look up wholesale price tiers by quantity](https://tidytabs.blogspot.com/2026/10/how-to-look-up-wholesale-price-tiers-by.html).

### Two storms on one date both count
The sheet counts both rows and marks them "Two rows on this date (both counted)". In a LibreOffice copy with a second 5.0 in row on 01/03/2026, 2025-26 went to 18 pushes, $1,010.00 against $920.00. Delete one row if it was the same storm typed twice.

### J24 says Check
A row has a problem in column F: a blank snowfall ("Check: no snowfall typed"), a date typed as text, or a snowfall below 0. Fix the marked rows. A storm outside the compared winters only gets a Note and is counted in J22.

## Template

[Download the .xlsx](templates/tidy-tabs-snow-plowing-seasonal-vs-per-push.xlsx)

**Storms** has yellow Date and Snowfall columns for rows **5** to **504**, with Winter, Push?, Per-push charge and Check in **C:F**. **Compare** has the contract terms in **B1:B6**, the 7-row depth table in **D2:E8**, up to 12 winter rows from row **11** and the summary in **I10:J24**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas. It prints on US Letter.

Delete the sample storms, type your own terms and depth prices, then log your past winters. The sheet does not predict snowfall and is not contract advice.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
