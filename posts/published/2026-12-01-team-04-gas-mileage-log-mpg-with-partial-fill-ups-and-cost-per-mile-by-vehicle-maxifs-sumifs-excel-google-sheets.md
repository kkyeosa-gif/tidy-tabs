---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-calculate-mpg-with-partial-fill.html
title: How to Calculate MPG With Partial Fill-Ups in Excel and Google Sheets
labels: excel-formulas, small-business, expenses
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 242 workbooks and 2,492,116 cell comparisons, 0 mismatches, 0 error values (the 200 random sets ran on the build before two How to use text edits; no formula changed), plus the edge cases and wrong-formula copies described in the post. Not opened in Excel or Google Sheets.
search_description: True MPG with partial fill-ups: SUMIFS adds every gallon since the last full tank, MAXIFS finds it by date, plus cost per mile. Free template.
image_prompts: A delivery van's driver seat area with a small spiral fuel log notebook open on the passenger seat, a few crumpled gas pump receipts clipped to it with a binder clip, the dashboard odometer softly blurred in the background, a bucket of wrapped flower bouquets just visible in the cargo area behind, realistic photo, natural daylight, no readable text, no logos
image_alt: Fuel log notebook with clipped gas pump receipts on a delivery van passenger seat
threads: One half-tank fill wrecks the MPG math.\nCalculate only on full fills and count every gallon since the last full tank, partials included.\nThe van: 410 miles / (8.000 + 12.500 gallons) = 20.00 MPG.
---
Calculate MPG only on full fill-ups: divide the miles since the previous full tank by every gallon bought since then, partial fills included. In the template, MPG in O5 is `=IF(ISNUMBER(K5),ROUND(M5/N5,2),"")`, where K5 is the date of the previous full fill (from MAXIFS), M5 is the miles since that fill and N5 is the gallons since it (from SUMIFS). For example, a van that drove 410 miles between two full tanks, with an 8.000-gallon partial fill and a 12.500-gallon full fill in between, got 410 / 20.500 = 20.00 MPG.

> Works in: Excel 2019, Microsoft 365 and Google Sheets per the vendors' help pages. Tested in LibreOffice Calc 24.2.7.2 (Linux) only, against an independent Python model (242 workbooks, 2,492,116 cell comparisons, 0 mismatches). Excel and Google Sheets were not opened.

![Twelve fill-ups for a van and a car with MPG on full-tank rows only](images/2026-12-01-team-04-gas-mileage-log-mpg-with-partial-fill-ups-and-cost-per-mile-by-vehicle-maxifs-sumifs-excel-google-sheets/mpg-partial-fill-ups-fuel-log-template.png) *Fill-ups tab with 12 made-up November 2026 fill-ups: the Van's 11/10/2026 full tank shows 410 miles / 20.500 gallons = 20.00 MPG with the 11/06 partial counted, partial rows show Adds to the next full fill, and the Car's 11/20 odometer typo 2,265 shows Check while 11/27 still gets 30.59 MPG. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

This log is for fuel economy and fuel cost only. It is not a log for the IRS standard mileage rate or a deduction record; for trip miles, see [how to build a simple mileage log](https://tidytabs.blogspot.com/2026/09/how-to-build-simple-mileage-log.html). The steps are the same in Excel and Google Sheets.

1. On the **Vehicles** tab, type each vehicle once in **A5:A24** (Van, Car, Truck 2) with a description in **B**. The Vehicle dropdown on Fill-ups reads this list.
2. On the **Fill-ups** tab, type one row per fill-up in **A5:G1004**: Date in **A**, Vehicle in **B**, Odometer in **C**, Gallons in **D**, Total cost in **E**, **Y** or **N** in **F** (Full tank?) and an optional Note in **G**. Type **Y** only when you filled until the pump clicked off. Rows can be in any order.
3. Start each vehicle with a full tank. That row shows First full fill and has no MPG.
4. Column **K** finds the previous full fill by date. For a full row with OK checks, it is `MAXIFS($A$5:$A$1004,$B$5:$B$1004,B5,$F$5:$F$1004,"Y",$H$5:$H$1004,"OK",$I$5:$I$1004,"OK",$A$5:$A$1004,"<"&A5)`: the latest earlier date for the same vehicle with a full tank, a clean row and a clean odometer. A partial row shows Adds to the next full fill. MAXIFS needs Excel 2019 or Microsoft 365, per [Microsoft's MAXIFS page](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883) ([Google's MAXIFS page](https://support.google.com/docs/answer/7013817)).
5. Column **L** pulls that fill's odometer with `=IF(ISNUMBER(K5),SUMIFS($C$5:$C$1004,$B$5:$B$1004,B5,$A$5:$A$1004,K5,$H$5:$H$1004,"OK"),"")`, and **M** is the miles: `=IF(ISNUMBER(K5),ROUND(C5-L5,1),"")`.
6. Column **N** adds every gallon after the previous full fill up to and including this row: `=IF(ISNUMBER(K5),ROUND(SUMIFS($D$5:$D$1004,$B$5:$B$1004,B5,$H$5:$H$1004,"OK",$A$5:$A$1004,">"&K5,$A$5:$A$1004,"<="&A5),3),"")`. This is where partial fills count. See the SUMIFS help from [Microsoft](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google](https://support.google.com/docs/answer/3238496).
7. Column **O** is MPG, **P** is the fuel cost since the previous full fill (the same SUMIFS on column **E**) and **Q** is cost per mile: `=IF(ISNUMBER(K5),ROUND(P5/M5,3),"")`.
8. Fix any row where **H** (Row check) or **I** (Odometer check) says Check.
9. Read **CHECK** on Fill-ups **P1** (it mirrors Vehicles **S20**). It says OK when no row shows Check, no odometer check is open, no vehicle is listed twice and nothing is typed below row 1004.
10. On **Vehicles**, read each vehicle's miles, gallons, MPG and cost per mile over its full-to-full intervals, plus latest, lowest and highest MPG. Lowest uses MINIFS, which also needs Excel 2019 or Microsoft 365.

Related: [the electricity cost of each batch](https://tidytabs.blogspot.com/2026/11/how-to-calculate-electricity-cost-of.html) works the same way for a kiln or oven.

## Example

The data is made up: a flower shop's delivery van and errand car in November 2026.

| Date | Vehicle | Odometer | Gallons | Full? | MPG |
|---|---|---|---|---|---|
| 11/02/2026 | Van | 41,200 | 18.000 | Y | (first full fill) |
| 11/06/2026 | Van | 41,452 | 8.000 | N | |
| 11/10/2026 | Van | 41,610 | 12.500 | Y | 20.00 |
| 11/15/2026 | Van | 41,890 | 17.500 | Y | 16.00 |
| 11/24/2026 | Van | 42,330 | 13.100 | Y | 19.69 |
| 11/12/2026 | Car | 22,410 | 9.800 | Y | 31.63 |
| 11/20/2026 | Car | 2,265 | 8.100 | Y | (odometer Check) |
| 11/27/2026 | Car | 22,930 | 8.900 | Y | 30.59 |

The Van's 11/24 row covers two partials (5.000 and 4.250 gallons) plus its own 13.100: 440 miles / 22.350 gallons = 19.69. The Car's 11/20 reading should be 22,665, so that row shows "Check: not above an earlier reading" and its gallons roll into 11/27: 520 miles / 17.000 gallons = 30.59.

On Vehicles, the Van shows 1,130 miles, 60.350 gallons, 18.72 MPG and $0.185 per mile. The Car shows 30.97 MPG and $0.110 per mile. CHECK says Check on purpose because of the typo. Type 22,665 and CHECK turns OK, the Car's 11/20 row shows 31.48 and 11/27 shows 29.78.

## Troubleshooting

### MPG jumps high, then low
Dividing each row's miles by that row's gallons ignores partial fills. In a LibreOffice copy of the sample, that shortcut gave the Van 31.50 MPG on the 11/06 partial and 12.64 on the 11/10 full tank, where the template shows 20.00. Use the template's columns K to O.

### An older row shows MPG in the thousands
Finding the previous full fill by odometer lets one low typo break another row. In a LibreOffice copy, the 2,265 typo became the previous fill of the Car's 11/03 row, which showed 1,983.50 MPG. The template finds the previous fill by date.

### The row after a typo shows MPG in the thousands
Date alone is not enough. Without the odometer-check criterion in **K**, a LibreOffice copy used the typo row as the previous fill and the Car's 11/27 row showed 2,321.91 MPG. Keep the `$I$5:$I$1004,"OK"` part of the MAXIFS.

### One MPG is far too high, but its row says OK
A reading typed too high is not flagged on its own row. In LibreOffice, 32,665 typed for 22,665 showed 1,266.05 MPG, and the Check landed on the Car's next fill-up. Fix the high reading and the Check clears.

### The last partial fill is missing from the totals
Gallons after a vehicle's last full fill wait for the next one. Vehicles **S17** shows gallons not in an interval yet (34.000 in the sample, including each vehicle's first fill).

## Template

[Download the .xlsx](templates/tidy-tabs-mpg-fuel-log.xlsx)

**Fill-ups** takes 1,000 rows (yellow A5:G1004) with Y/N and vehicle dropdowns, the checks and MPG columns in H:Q and CHECK in **P1**. **Vehicles** holds up to 20 vehicles with per-vehicle totals and the Totals and checks block in **R4:S20**. **How to use** explains each formula. It prints on US Letter. Delete the yellow sample rows and change the vehicle list to start your own log.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
