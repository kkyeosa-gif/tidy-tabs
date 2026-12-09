---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-scale-bread-recipe-with-bakers.html
title: How to Scale a Bread Recipe With Baker's Percentages in Excel and Google Sheets
labels: excel-formulas, small-business, food-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with two flours, percents typed as decimals, a blank row, 1 loaf, loaf weight in grams, 0% extra, a 40% add-in, a percent typed as text, a missing name, a negative percent, a loaf count typed as text, the percent-of-total trap and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Scale a bread recipe with baker's percentages in Excel and Google Sheets: set loaves and loaf weight, get flour and every ingredient in grams and ounces.
image_prompts: A small bakery workbench dusted with flour, with a digital kitchen scale holding a bowl of dough, a row of empty greased loaf pans, and a bowl of dried cranberries beside a block of butter, warm early morning light, no people, all writing and scale display blurred and unreadable, no logos
image_alt: Kitchen scale holding a bowl of dough beside empty loaf pans on a floured bench
threads: Scaling bread by baker's percentage: find the flour first.\nTotal dough divided by the sum of the percents over 100: 8,327.96 g over 2.165 is 3,846.63 g of flour.\nMultiply the percents by the whole dough instead and 12 loaves weigh 18,031 g, not 8,328 g.
---
Find the flour by dividing the total dough you need by the sum of the percents over 100, `=B4/(J7/100)` with J7 `=SUM($B$7:$B$26)`, then weigh each ingredient as `=ROUND($J$8*B7/100,0)` grams. In the sample, 12 loaves of 24 oz plus 2% extra need 8,327.96 g (293.76 oz) of dough, and percents that add up to 216.5% give 3,847 g (135.70 oz) of flour.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only SUM, SUMIF, SUMPRODUCT, ROUND, IF, OR, AND, NOT and ISNUMBER.

![Dough tab scaling a sweet bread formula to 12 loaves in grams and ounces](images/2026-12-08-team-04-bakers-percentage-dough-calculator-scale-bread-recipe-to-loaf-count-and-weight-grams-ounces-sum-round-excel-google-sheets/bakers-percentage-dough-calculator-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Dough** tab, type how many loaves you are making in **B1**, the dough weight of one loaf in ounces in **B2**, and a little extra for dough left in the bowl and on the bench in **B3**, such as 2%.
2. **B4** turns that into total grams: `=IF(OR(NOT(ISNUMBER(B1)),NOT(ISNUMBER(B2)),NOT(ISNUMBER(B3))),"",B1*B2*28.349523125*(1+B3))`. Grams are the baker's math convention, and 28.349523125 is the number of grams in an ounce.
3. Type your formula in rows **7** to **26**: **A** Ingredient, **B** Baker's %. Flour is 100 and every other ingredient is a percent of the flour weight. Type 45 for 45%, not 0.45.
4. Type Yes in column **C** for every flour row and Yes in column **D** for liquid rows such as milk and eggs.
5. **J7** adds up all the percents with `=SUM($B$7:$B$26)`. **J8** finds the flour: `=IF(OR(NOT(ISNUMBER(B4)),J7<=0),"",B4/(J7/100))`. This is the step most scaled recipes skip.
6. Column **E** weighs each ingredient in whole grams with `=ROUND($J$8*B7/100,0)`, and column **F** shows ounces with `=IF(E7="","",ROUND(E7/28.349523125,2))`. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c).
7. **J9** adds the flour rows with `=SUMIF($C$7:$C$26,"Yes",$B$7:$B$26)`, which must come to 100. See [Microsoft's SUMIF help](https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b) or [Google's SUMIF help](https://support.google.com/docs/answer/3093583).
8. Read **J11** for total grams, **J12** for grams a loaf, **J13** for ounces a loaf and **J16** for OK.

## Example

The sample data is fictional: a holiday sweet bread order of 12 loaves at 24 oz each, plus 2% extra.

| Ingredient | Baker's % | Grams | Ounces |
|---|---|---|---|
| Bread flour | 100 | 3,847 | 135.70 |
| Whole milk | 45 | 1,731 | 61.06 |
| Eggs | 20 | 769 | 27.13 |
| Butter | 20 | 769 | 27.13 |
| Sugar | 12 | 462 | 16.30 |
| Salt | 2 | 77 | 2.72 |
| Instant yeast | 1.5 | 58 | 2.05 |
| Orange zest | 1 | 38 | 1.34 |
| Dried cranberries | 15 | 577 | 20.35 |
| Total | 216.5 | 8,328 | |

B4 shows 8,327.96 g of dough. J8 divides it by 2.165 and gets 3,846.63 g of flour, which rounds to 3,847 g. The rounded lines add up to 8,328 g in J11, so J14 shows a rounding difference of 0.04 g.

J12 shows 694.0 g a loaf and J13 shows 24.48 oz a loaf: the 24 oz you asked for plus the 2% extra. J10 shows 65.0%, the milk and eggs as a share of the flour. J16 shows OK.

## Troubleshooting

### The dough comes out more than twice as big as the order
The percents were read as shares of the total dough, as in `=ROUND($B$4*B7/100,0)`. Baker's percentages are shares of the flour, so that gives the flour 100% of the whole batch before anything else is added. In a LibreOffice copy with that formula, the lines added up to 18,031 g instead of 8,328 g, 2.165 times too much, and 53.00 oz a loaf instead of 24.48 oz. Get the flour first with J8, then multiply each percent by the flour.

### J16 says the flour rows add up to 1, not 100
The percents were typed as decimals: 1 for flour, 0.45 for milk. In a copy typed that way, every gram weight came out the same, because the ratio did not change, but J16 showed "Check: flour rows add up to 1, not 100". Retype them as whole numbers so J9 reads 100. One decimal mixed in with whole numbers, such as 0.45 for the milk with 100 for the flour, is not caught, so read the B column once before you weigh.

### A row shows Check: percent must be a number
The percent was typed as text, such as "2%" with the sign. In a copy with salt typed that way, the row was left out of the sum, the flour moved to 3,882 g and J16 showed "Check the rows marked Check". Type 2 in the cell. A percent with no name shows "Check: no ingredient name", and a negative one shows "Check: negative percent".

### B4 is blank and J16 says Check B1:B3
B1, B2 or B3 holds text, such as "12 loaves". Type the number alone. If your loaf weight is in grams, type it in B2 as ounces with `=680/28.349523125`; in a copy with that, B4 showed 8,323.20 g and the flour came to 3,844 g.

### J10 is not your hydration
J10 adds every row marked Yes in column D as a percent of the flour. Milk and eggs are not all water, so this is liquid by weight, not true hydration. The percents themselves are your own formula; this sheet does weight arithmetic only.

## Template

[Download the .xlsx](templates/tidy-tabs-bakers-percentage-dough.xlsx)

**Dough** has the order inputs in yellow cells **B1:B3**, total dough in **B4**, and 20 yellow ingredient rows from **7** to **26** with Grams, Ounces and Check in **E:G**. Totals are in **I6:J16**: sum of percents, flour weight, flour rows, liquid % of flour, total grams, grams and ounces a loaf, rounding difference and the OK cell. A blank row in the middle is skipped. Two flours work too: in a copy with 80 bread flour and 20 whole wheat, they came to 3,077 g and 769 g. **How to use** explains each cell. Yellow cells are for typing; gray cells hold formulas.

To change the batch size of a recipe you already have in cups, see [how to scale a recipe up or down](https://tidytabs.blogspot.com/2026/10/how-to-scale-recipe-up-or-down-in-excel.html) and [how to convert cups, tablespoons and teaspoons](https://tidytabs.blogspot.com/2026/11/how-to-convert-cups-tablespoons-and.html).

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
