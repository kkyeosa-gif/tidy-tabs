---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-apply-sibling-discount-to-class.html
title: How to Apply a Sibling Discount to Class Fees in Excel and Google Sheets
labels: excel-formulas, small-business, formulas
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with row-order numbering, a trailing space in a Family ID, a fee typed as text, a missing Family ID, a Family ID not on Families, a 0%/20% table, two siblings at the same fee and 30 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Apply a sibling discount to class fees in Excel and Google Sheets: rank children by fee in each family and look up the rate. Free tuition template.
image_prompts: A small after-school studio front desk with three kids' backpacks of different sizes hanging on wall hooks behind it, a pair of small ballet shoes on the counter, and a stack of family registration envelopes held with a rubber band next to a receipt book and pen, bright afternoon light, no people, all writing blurred and unreadable, no logos
image_alt: Three kids' backpacks of different sizes on hooks behind a studio front desk
threads: Which sibling gets the discount, the one typed second?\nNumbering kids in typed order put the 10% on the wrong child and pushed the sample's discount to $118.50 instead of $95.00.\nRank by fee inside each family with two COUNTIFS, so the highest fee pays full.
---
Number each child inside the family from the highest fee down with `=COUNTIFS($A$5:$A$304,A5,$D$5:$D$304,">"&D5)+COUNTIFS($A$5:A5,A5,$D$5:D5,D5)`, then look up the discount with `=INDEX(Discounts!$B$5:$B$14,MIN(E5,COUNT(Discounts!$B$5:$B$14)))`, so the highest fee pays full and the lower fees get 10% and 15%. In the sample, 18 children in 8 families get $95.00 off in total.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only COUNTIFS, COUNTIF, INDEX, MIN, COUNT, ROUND, SUMIFS, IF, OR, TRIM and ISNUMBER.

![Students tab listing 18 children by family with child number, discount and net fee](images/2026-12-07-team-05-sibling-discount-for-class-fees-highest-fee-child-pays-full-rank-within-family-countifs-index-excel-google-sheets/sibling-discount-class-fees-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Discounts** tab, type your studio's table in **B5:B14**: the percent off for child 1, child 2, child 3 and so on. The last row with a percent applies to every later child.
2. On the **Students** tab, type one row per child starting in row 5: **A** Family ID, **B** Last name, **C** Child, **D** Monthly fee. Rows can be in any order.
3. Give siblings the same Family ID, even when their last names differ. In the sample, F06 is Grace Foster and Jayden Kim.
4. Column **E** (Child no. in family) ranks each child by fee inside the family. The first COUNTIFS counts siblings with a higher fee. The second counts siblings with the same fee from row 5 down to this row, so twins at one fee get 1 and 2, not 1 and 1. See [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842).
5. Column **F** (Discount) looks up the percent with INDEX. `COUNT(Discounts!$B$5:$B$14)` is the number of percents you typed, so with three rates the formula works like `INDEX(rates,MIN(E5,3))`: child 4 and later get the third rate. See [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd).
6. Column **G** (Discount $) is `=ROUND(D5*F5,2)`, and **H** (Net fee) is the fee minus the discount.
7. On the **Families** tab, type each Family ID once in column **A**. Columns **B:E** add up children, fees, discount and net with SUMIFS.
8. Read **H7:H9** for total fees, total discount and total net, and **H12** for OK.
9. Read column **I** (Check) on Students for rows that need a fix.

## Example

The sample data is fictional: 18 children in 8 families, monthly fees from $65.00 to $145.00. Here is the Alvarez family. Sofia was typed first, Mateo second and Lucia much lower in the list.

| Child | Monthly fee | Child no. | Discount | Discount $ | Net fee |
|---|---|---|---|---|---|
| Sofia | $85.00 | 2 | 10% | $8.50 | $76.50 |
| Mateo | $125.00 | 1 | 0% | $0.00 | $125.00 |
| Lucia | $65.00 | 3 | 15% | $9.75 | $55.25 |

Mateo has the highest fee, so he is child 1 and pays full, though he is not on the first row.

The Garcia family has four children. Mia ($125.00) is 1, Leo ($95.00) is 2, and Eli ($75.00) and Isla ($65.00) are 3 and 4, both at 15%.

Discount by family:

| Family | Discount |
|---|---|
| F01 Alvarez | $18.25 |
| F02 Brooks | $0.00 |
| F03 Chen | $19.25 |
| F04 Davis | $11.00 |
| F05 Evans | $7.50 |
| F06 Foster / Kim | $8.50 |
| F07 Garcia | $30.50 |
| F08 Hughes | $0.00 |
| Total | $95.00 |

On Families, H7 shows $1,830.00 in fees, H8 $95.00 in discounts and H9 $1,735.00 net. H12 shows OK.

## Troubleshooting

### The discount total is higher than it should be
The children are numbered in the order they were typed, with an expanding `COUNTIF($A$5:A5,A5)`. That puts the 10% on whichever child was typed second. In a LibreOffice copy with that formula, the total discount was $118.50, $23.50 more than the rule: Mateo got $12.50 off instead of Sofia getting $8.50, and Liam, Mia and Owen, each the highest fee in the family, got discounts too. Rank by fee with the two COUNTIFS in column E. The expanding COUNTIF is the right tool for [numbering items within each order](https://tidytabs.blogspot.com/2026/10/how-to-number-items-within-each-order.html), not for this.

### Twins at the same fee both get the full rate
The rank is the higher-fee COUNTIFS plus 1, so two siblings at the same fee both come out as child 1. Use the second COUNTIFS with the expanding range instead of +1. In the sample, Chen twins Lily and Max are both $95.00: Lily, on the higher row, pays full and Max gets 10%. The same tie-break works for [ranking products within each category](https://tidytabs.blogspot.com/2026/11/how-to-rank-products-within-each.html).

### A child pays full but has an older sibling enrolled
The Family ID has an extra space, such as "F03 ", which starts a new family. In a copy with that change, the child became child 1 of their own family and Check showed "Check: extra space in Family ID". Retype the ID.

### Check says Check fee: type a number, or Family ID not on Families
The fee was typed as text, such as "$80", so E to H stay blank. Type 80 and let the cell format add the dollar sign. A Family ID that is not on the Families tab is left out of the family totals and H12 shows Check; add the ID in column A of Families.

### Your studio discounts differently
The rule here is the sample studio's: highest fee pays full. Some studios discount the oldest child or use a flat amount instead. Change the percents on Discounts to match your own policy; in a copy with only 0% and 20%, every second and later child got 20% and the total was $163.00. This sheet does no pricing or legal review.

## Template

[Download the .xlsx](templates/tidy-tabs-sibling-discount.xlsx)

**Students** has yellow input columns A:D for rows **5** to **304**, with Child no. in family, Discount, Discount $, Net fee and Check in **E:I**. A child in two classes goes in once with the total monthly fee. **Families** has Family IDs in **A5:A44**, totals per family in **B:E** and the summary in **G4:H12**. **Discounts** holds the studio's table in **B5:B14**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the yellow sample rows on Students and Families, then type your own families.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
