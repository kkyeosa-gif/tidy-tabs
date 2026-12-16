---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-calculate-self-storage-occupancy.html
title: How to Calculate Self-Storage Occupancy by Units, Square Feet and Rent in Excel and Google Sheets
labels: excel-formulas, small-business, sales-reports
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, 16 edge cases and 300 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Calculate self-storage occupancy in Excel and Google Sheets by units, square feet and rent at street rates, and see how much rent vacant units cost you.
image_prompts: A row of self-storage units along an outdoor drive aisle at a small facility, a few roll-up doors open showing stacked moving boxes and a covered sofa, other doors closed with padlocks on their latches, one vacant unit with its door up and swept empty, no people, all writing, unit numbers and signs blurred and unreadable, no logos or brand names
image_alt: Open storage units with moving boxes beside an empty unit and padlocked roll-up doors
threads: 80.9% of rentable units rented, but only 70.3% of street-rate rent billed.\nThe $1,590.00 gap: $1,330.00 from vacant units, $260.00 from rents below street rate.\nEconomic occupancy = billed rent / (rentable units x street rate). Take it from the totals, not an average of sizes.
---
Count rented and vacant units by size with `COUNTIFS`, then take three ratios from the facility totals: unit occupancy = rented units / rentable units, area occupancy = rented sq ft / rentable sq ft, and economic occupancy = billed rent / (rentable units x street rate). In the sample 48-unit facility, 80.9% of rentable units are rented but the rent billed is only 70.3% of street-rate potential, a gap of $1,590.00 a month: $1,330.00 from vacant units and $260.00 from rents below street rate.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, 16 edge cases and 300 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Report tab by unit size with 80.9% of units rented and 70.3% economic occupancy](images/2026-12-15-team-01-self-storage-occupancy-report-unit-area-and-economic-occupancy-by-unit-size-vacancy-loss-and-rent-below-street-rate-countifs-sumifs-excel-google-sheets/self-storage-occupancy-report-template.png) *The Report tab of the template (empty size rows and helper columns hidden) with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Report** tab, type one size per row in **A5:A14**, its width and length in feet in **B** and **C**, and the monthly street rate (what you ask a new tenant today) in **E**. **D** gives the square feet.
2. On the **Units** tab, from row **5**, type **A** Unit #, **B** Size (dropdown from the Report list), **C** Status (Rented, Vacant or Unavailable) and **D** Monthly rent, on rented units only. Unavailable means out of service, such as a roof leak.
3. **E** and **F** look up each unit's square feet and street rate: `=IF(B5="","",IFERROR(N(INDEX(Report!$D$5:$D$14,MATCH(B5,Report!$A$5:$A$14,0))),""))`. **G** is rent minus street rate, shaded light orange below 0. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
4. On **Report**, **G5**, **H5** and **I5** count Rented, Vacant and Unavailable units per size: `=IF(A5="","",COUNTIFS(Units!$B$5:$B$504,A5,Units!$C$5:$C$504,"Rented"))`. See [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842) or [Google's COUNTIFS help](https://support.google.com/docs/answer/3256550).
5. **N5** adds the billed rent of rented units: `=IF(A5="","",SUMIFS(Units!$D$5:$D$504,Units!$B$5:$B$504,A5,Units!$C$5:$C$504,"Rented"))`. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
6. **F5** is rentable units, `G5+H5`, so Unavailable units are left out. **O5** is the potential at street rate, `F5*E5`.
7. Row **16** adds the columns, and the facility rates come from those totals: **J16** `=G16/F16`, **M16** `=L16/K16`, **P16** `=N16/O16`. **B18:B20** repeat them.
8. **B21** is the rent missing, `O16-N16`. It splits into vacancy loss in **B22** (vacant units x street rate) and the below-street gap in **B23** (`G5*E5-N5` per size). A rent above street rate shrinks the gap.
9. **B24** and **B25** count unit and size rows marked Check, and **B26** says OK when both are 0. The facility rates stay blank until every size row says OK.

Economic occupancy has more than one definition in use. Billed rent / rentable units at street rate is this sheet's definition, not an industry standard.

Billed rent is not cash collected, so late payments are not in the sheet. The sheet shows the gap to street rate and does not say whether or when to change a tenant's rent.

## Example

The facility, units, street rates and rents are fictional. It has 48 units in 6 sizes; B108 (10x10) is Unavailable, so 47 are rentable: 38 rented, 9 vacant.

| Size | Street rate | Rented / rentable | Unit occ. | Billed rent | Potential | Economic occ. | Vacancy loss | Below-street gap |
|---|---|---|---|---|---|---|---|---|
| 5x5 | $45.00 | 7 / 8 | 87.5% | $295.00 | $360.00 | 81.9% | $45.00 | $20.00 |
| 5x10 | $65.00 | 9 / 10 | 90.0% | $545.00 | $650.00 | 83.8% | $65.00 | $40.00 |
| 10x10 | $110.00 | 10 / 11 | 90.9% | $1,030.00 | $1,210.00 | 85.1% | $110.00 | $70.00 |
| 10x15 | $140.00 | 6 / 8 | 75.0% | $790.00 | $1,120.00 | 70.5% | $280.00 | $50.00 |
| 10x20 | $175.00 | 4 / 6 | 66.7% | $660.00 | $1,050.00 | 62.9% | $350.00 | $40.00 |
| 10x30 | $240.00 | 2 / 4 | 50.0% | $440.00 | $960.00 | 45.8% | $480.00 | $40.00 |
| Totals | | 38 / 47 | 80.9% | $3,760.00 | $5,350.00 | 70.3% | $1,330.00 | $260.00 |

Within one size, unit and area occupancy match. Across the facility, 3,925 of 5,400 sq ft are rented, so area occupancy is 72.7%: the empty units are mostly big ones.

Quoting 80.9% alone hides that the 10x30s are half empty and the facility bills 70.3% of street-rate potential.

Of the 38 rented units, 18 pay below street rate and 20 pay street rate. The biggest gap is D101, a 10x30 at $200.00 against $240.00.

## Troubleshooting

### Your occupancy says 76.7%, not 80.9%
The six size rates were averaged. In a scratch copy, `=AVERAGE(J5:J14)` gave 76.7% and `=AVERAGE(P5:P14)` gave 71.7% instead of 70.3%, since a 4-unit size weighs as much as an 11-unit one. Take the rates from the totals in row **16**.

### Occupancy fell to 79.2% after one unit went out of service
The unit was typed as Vacant. In a copy of the template with B108 as Vacant, unit occupancy read 79.2% (38 of 48), area 71.4% and economic 68.9%. Mark it Unavailable in column **C**.

### The facility rates are blank
A size row in column **U** says Check. With the 10x30 street rate blank in an edge copy, economic occupancy would have read 85.6% ($3,760.00 / $4,390.00), so the sheet blanks the rates instead. Fix the size row.

### A unit is missing from the counts
Column **I** on Units says Check. "10 x 10" with spaces is not a size on Report, and "Rented " with a trailing space is not a status, so the unit is counted nowhere (one such row turned 80.9% into 80.4%). A rent typed as text, such as "40", shows "Check: rented unit has no rent" and is left out of billed rent. In LibreOffice, "10X10" and "rented" counted normally.

## Template

[Download the .xlsx](templates/tidy-tabs-self-storage-occupancy-report.xlsx)

**Report** has yellow inputs for 10 sizes in **A:C** and **E**, an as-of date in **B2** (printed only), gray formulas in **D:U**, totals in row **16** and the facility block in **B18:B26**. It prints on one US Letter page in Landscape.

**Units** has 500 rows (**5** to **504**): yellow inputs in **A:D**, gray formulas in **E:I**, printed Portrait.

**How to use** lists the steps, sample results and common mistakes.

Type over the yellow sample rows with your own units. For more than 500 units or 10 sizes, insert rows inside the ranges (above row 504 on Units, above row 14 on Report) so every formula still includes them.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
