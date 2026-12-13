---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-estimate-maple-syrup-from-sap.html
title: How to Estimate Maple Syrup From Sap With the Rule of 86 in Excel and Google Sheets
labels: excel-formulas, small-business, inventory
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with its sample season, edge-case copies (sugar typed as 0.02, a boil with no reading, actual syrup typed, sap blank or typed as text, sugar above 6, taps 0 or blank, 50 quarts wanted, jar sizes out of order, syrup to pack typed over, a text jar size), a trap copy (flat 40:1, the late boil at 40:1, a plain average of the readings) and 200 random workbooks checked against a Python model; 110,416 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Estimate maple syrup from sap with the rule of 86 in Excel and Google Sheets: syrup per boil from sugar %, season ratio and jars to fill. Free template.
image_prompts: Inside a small wooden sugarhouse, a steaming stainless evaporator pan over a wood fire, galvanized metal sap buckets with lids on the floor, a row of filled glass syrup jars on a shelf by the window, late winter snow outside, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Steaming sugarhouse evaporator pan beside metal sap buckets and glass jars of syrup
threads: Late sap is thin, and a flat 40:1 rule doesn't know that.\nAt 1.4% sugar the last boil makes 0.651 gallon, not the 1.000 that 40:1 says.\nUse sap x sugar % / 86 for each boil: 400 gallons of sap came to 9.023 gallons of syrup, not 10.000.
---
Estimate each boil's syrup with `=IF(N(C5)>0,ROUND(N(B5)*C5/86,3),"")` in **F5**, which is sap gallons x sugar % / 86, so the sap needed per gallon of syrup is 86 / sugar % and changes with every reading. Then add the boils for the season. In the sample, 400 gallons of sap from six boils at 2.4% down to 1.4% sugar make 9.023 gallons of syrup, not the 10.000 gallons a flat 40:1 rule promises.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, edge-case copies, a trap copy and 200 random workbooks were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Boils tab with six sample boils, sugar readings, expected syrup and season totals](images/2026-12-12-team-05-maple-sap-to-syrup-rule-of-86-gallons-per-boil-sugar-percent-jar-count-excel-google-sheets/maple-sap-to-syrup-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Boils** tab, type your number of taps in **B1** (for the per-tap lines).
2. From row **5**, type one row per boil: **A** Boil date, **B** Sap (gallons) and **C** Sugar %. Type the reading from your refractometer or hydrometer as a plain number: 2.0 for 2.0%, not 2% or 0.02.
3. If you want to compare, type the syrup you actually got in **D**. **H** shows actual vs expected.
4. Column **E** is gallons of sap per gallon of syrup, `=IF(N(C5)>0,ROUND(86/C5,1),"")`. At 2.0% that is 43.0; at 1.4% it is 61.4.
5. Column **F** is expected syrup in gallons (the formula above) and **G** is the same in fl oz, `=IF(N(C5)>0,ROUND(N(B5)*C5/86*128,1),"")`, at 128 fl oz to the gallon.
6. Read the season block in **K4:L16**. **L8** is expected gallons `=SUM(F5:F104)`, **L9** is fl oz, and **L10** is sugar weighted by sap: `=IF(N(L7)=0,"",ROUND(SUMPRODUCT(ISNUMBER(F5:F104)*1,B5:B104,C5:C104)/L7,2))`. **L11** is the season ratio, sap with a reading / expected syrup. See [Microsoft's SUMPRODUCT help](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e).
7. On the **Jars** tab, **B1** is `=Boils!L9`. Type over it with the fl oz you really have once the season is bottled.
8. From row **4**, list jar sizes largest first: **A** Jar, **B** Size (fl oz), **C** Wanted (blank = all the rest) and **D** Price.
9. **E4** fills each size with `=IF(OR(NOT(ISNUMBER(B4)),N(B4)<=0),"",MAX(0,MIN(IF(C4="",99999,N(C4)),INT(N($B$1)/B4))))`. **F** carries what is left to the next row, and rows **5** to **9** use the row above's **F** in place of **B1**. See [Microsoft's INT help](https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef).
10. Read **C11** jars filled, **C12** syrup left over and **C13** revenue, `=SUMPRODUCT(E4:E9,D4:D9)`. **L16** on Boils and **C15** on Jars say OK when every row passed.

The rule of 86 is an estimate from the [University of New Hampshire Extension](https://extension.unh.edu/resource/maple-sugaring-tips-beginners-and-backyard-maple-sugar-producers): divide 86 by the sugar percent to get gallons of sap per gallon of syrup. Your evaporator and how you finish change the real yield. The sheet makes no claim about grading, labeling, food safety or the rules for selling syrup; check those with your state.

## Example

The sample data is fictional: a backyard season with 45 taps and six boils from 02/21/2026 to 03/28/2026.

| Boil date | Sap (gal) | Sugar % | Sap per gal syrup | Syrup (gal) | Syrup (fl oz) |
|---|---|---|---|---|---|
| 02/21/2026 | 55 | 2.4 | 35.8 | 1.535 | 196.5 |
| 02/28/2026 | 80 | 2.2 | 39.1 | 2.047 | 262.0 |
| 03/07/2026 | 95 | 2.0 | 43.0 | 2.209 | 282.8 |
| 03/14/2026 | 70 | 1.8 | 47.8 | 1.465 | 187.5 |
| 03/21/2026 | 60 | 1.6 | 53.8 | 1.116 | 142.9 |
| 03/28/2026 | 40 | 1.4 | 61.4 | 0.651 | 83.3 |

The season block shows 400.0 gallons of sap, 9.023 gallons of syrup (1,155.0 fl oz), sugar 1.94% weighted by sap and a season ratio of 44.3 to 1. Per tap, that is 8.9 gallons of sap and 0.80 quart of syrup.

On Jars, 1,155.0 fl oz fills 6 quarts (963.0 fl oz left), 20 pints (643.0 left) and 80 half pints with 3.0 fl oz left over. That is 106 jars, and at $24.00, $14.00 and $8.00 the revenue if every jar sells is $1,064.00.

The trap: a scratch copy that used a flat 40:1 (`SUM(B)/40`) said 10.000 gallons, or 1,280.0 fl oz, 10.8% above 9.023. Its jar plan filled 96 half pints instead of 80, so 16 of those jars and $128.00 of the $1,192.00 it showed were for syrup that will not exist.

## Troubleshooting

### The season total is about 10% higher than what you bottle
A flat 40:1 rule was used for every boil. Late sap is thin: at 40:1 the 03/28 boil says 1.000 gallon, but at 1.4% sugar it makes 0.651, 53.6% less. Type each boil's reading in **C** so **F** uses 86 / sugar % for that boil.

### Expected syrup is a little low after averaging the readings
A plain average of the six readings is 1.90%, and 400 x 1.90 / 86 gives 8.837 gallons instead of 9.023. Big early boils carry more sugar, so **L10** weights each reading by its sap with SUMPRODUCT.

### A row says "Check: sugar below 0.5 (type 2.0 for 2.0%)"
The reading was typed as 2% or 0.02. In an edge copy, 0.02 made that boil 0.022 gallon. Retype it as 2.0.

### A row says "Note: no sugar reading (not counted)"
The boil's sap counts in **L6** but not in **L7** or the syrup total. Type the reading when you have it.

### Jars show "Note: not enough syrup for all wanted"
You asked for more jars than the syrup fills. In an edge copy with 50 quarts wanted, 36 quarts used everything and the pints got 0. Lower **C** or type your real syrup in **B1**.

## Template

[Download the .xlsx](templates/tidy-tabs-maple-sap-to-syrup.xlsx)

**Boils** has taps in **B1**, 100 boil rows in **5** to **104** (yellow inputs in **A:D**, formulas in **E:H**, Check in **I**) and the season block in **K4:L16**.

**Jars** has syrup to pack in **B1**, six jar rows in **4** to **9** (the sample uses quart, pint and half pint) with Filled, Left after and Check, and the totals in **C11:C15**. Rows fill in row order, so put the largest size first; a 1-gallon jug is a 128 fl oz row.

**How to use** lists the steps, the rule of 86 source and common mistakes. Every tab prints on US Letter.

Type over the yellow sample rows with your own season.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
