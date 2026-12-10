---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-price-embroidery-order-by-stitch.html
title: How to Price an Embroidery Order by Stitch Count in Excel and Google Sheets
labels: excel-formulas, small-business, pricing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with the tier taken from each size line, ROUND instead of ROUNDUP, the fee on every piece, exactly 11, 12 and 48 pieces, a 7,000-stitch design, one design on two lines, a qty of 0, a design name with a trailing space, qty typed as text and as 2.5, a $0 minimum, and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Price an embroidery order by stitch count in Excel and Google Sheets: rate per 1,000 stitches, quantity tiers by design, minimum and digitizing fee.
image_prompts: A small embroidery shop table with a stack of folded navy work jackets, a hooped left-chest logo stitched in white thread, and a few spools of colored thread beside a baseball cap, bright workshop daylight, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Stack of folded jackets with a hooped stitched patch and thread spools
threads: Take the quantity tier from the design's total, not from each size line.\n25 logo jackets split into four sizes is still 25 pieces, so they get 15% off instead of 0%.\nAnd round stitches up per started 1,000: 7,350 bills as 8 thousand.
---
Round stitches up to the next 1,000 with `ROUNDUP(stitches/1000,0)`, take the discount from the design's total pieces across all size lines (`=IF(A5="","",SUMIF($A$5:$A$54,A5,$C$5:$C$54))` in D5), keep each piece at the minimum or above with `=MAX(Rates!$B$2,ROUND(...,2))` in F5, and charge the digitizing fee on the design's first line only with `COUNTIF($A$5:A5,A5)=1` in H5. In the sample, 25 logo jackets, 10 caps and 25 name pieces come to $527.50 in M8.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only SUMIF, COUNTIF, INDEX, MATCH, ROUNDUP, ROUND, MAX, SUM, SUMPRODUCT and basic IF checks.

![Quote tab with logo jackets, caps and name lines priced to a $527.50 total](images/2026-12-09-team-02-embroidery-order-price-per-1000-stitches-minimum-one-time-digitizing-fee-quantity-tier-by-design-roundup-sumif-excel-google-sheets/embroidery-order-quote-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Rates** tab, type your rate card in the yellow cells: **B1** rate per 1,000 stitches, **B2** minimum per piece (0 if none), and the tiers in **E2:F5**, smallest first, starting at 1 with 0%.
2. List your designs in rows **8** to **27**: **A** Design, **B** Stitches, **C** Digitizing fee (one time, $0.00 if none).
3. On the **Quote** tab, type the customer in **B1**, then one line per design and size from row 5: **A** Design (pick from the list), **B** Item / size, **C** Qty.
4. Column **D** (Pieces of this design) adds every line with the same design name. This is the number the tier uses, so jackets split into four sizes still count as 25. See [Microsoft's SUMIF help](https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b).
5. Column **E** (Discount) finds the tier with `INDEX(Rates!$F$2:$F$5,MATCH(D5,Rates!$E$2:$E$5,1))`. Match type 1 picks the largest "from pieces" value that is not more than D5.
6. Column **F** (Per piece) looks up the design's stitches, rounds them up to whole thousands, multiplies by the rate and by 1 minus the discount, rounds to cents, then takes the minimum if that is higher. 7,350 stitches bill as 8 thousand. See [Microsoft's ROUNDUP help](https://support.microsoft.com/en-us/office/roundup-function-f8bc9b23-e795-47db-8703-db171d0c42a7).
7. Column **H** (Digitizing) charges the design's fee only where `COUNTIF($A$5:A5,A5)=1`, which is true on the first line of each design and false on every line below it. See [Microsoft's COUNTIF help](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34).
8. Columns **G** and **I** give pieces total and line total. Read column **J** for rows marked Check, then the summary: order total in **M8**, and **M11** shows OK when the totals add up and each design used has its fee once.

The minimum applies after the discount (noted at Rates B2). Your rate, minimum, tiers and that choice are your shop's own rules; the sheet only does arithmetic.

## Example

The sample data is fictional: a company holiday order with a left chest logo on jackets in four sizes, a cap logo and a first name on each jacket. Rate $1.25 per 1,000 stitches, $6.00 minimum, tiers 1+ 0%, 12+ 10%, 24+ 15%, 48+ 20%.

| Design (stitches) | Line | Qty | Design pieces | Discount | Per piece | Digitizing | Line total |
|---|---|---|---|---|---|---|---|
| Logo left chest (7,350) | Jacket S | 6 | 25 | 15% | $8.50 | $45.00 | $96.00 |
| Logo left chest (7,350) | Jacket M | 8 | 25 | 15% | $8.50 | $0.00 | $68.00 |
| Logo left chest (7,350) | Jacket L | 7 | 25 | 15% | $8.50 | $0.00 | $59.50 |
| Logo left chest (7,350) | Jacket XL | 4 | 25 | 15% | $8.50 | $0.00 | $34.00 |
| Cap logo (5,200) | Cap | 10 | 10 | 0% | $7.50 | $45.00 | $120.00 |
| First name (1,800) | Jacket names | 25 | 25 | 15% | $6.00 | $0.00 | $150.00 |

The logo bills as 8 thousand stitches: 8 x $1.25 = $10.00, less 15% is $8.50. The caps have only 10 pieces, so no discount: 6 thousand x $1.25 = $7.50. The names work out to $2.13 a piece after the discount, so the $6.00 minimum takes over.

Summary: 60 pieces, $437.50 embroidery, $90.00 digitizing, $527.50 total, M11 OK.

## Troubleshooting

### The discount never kicks in on a split order
The tier was taken from each size line's own qty. Every logo line is under 12, so all four get 0%, and in a LibreOffice copy built that way the order came to $565.00, $37.50 more than $527.50. Keep the SUMIF in column D so the tier comes from the design's total. For tiers on a single line, see [wholesale price tiers by quantity](https://tidytabs.blogspot.com/2026/10/how-to-look-up-wholesale-price-tiers-by.html).

### Quotes come in low on odd stitch counts
ROUND was used instead of ROUNDUP on the thousands, so 7,350 stitches billed as 7 thousand and 5,200 as 5 thousand. That copy totaled $488.50, $39.00 under the sample's own per-started-1,000 rule. If your rate card charges per started 1,000, keep ROUNDUP. A design at exactly 7,000 stitches is not rounded up either way.

### The order total is in the thousands
The digitizing fee was added to every piece instead of once per design. In the sample that gives $2,012.50. The fee belongs in column H, where COUNTIF puts it on the first line of each design only.

### A line shows "Check: design not on Rates tab"
The design name on the Quote line does not match the Rates list exactly, often because of a trailing space such as "Logo left chest ". The line gets no price. Pick the name from the dropdown or retype it. A qty typed as "ten" or 2.5 also shows Check.

### A small name order costs more than the rate says
That is the minimum per piece at work. 1,800 stitches bill as 2 thousand, $2.50, and $2.13 after 15% off, so B2 lifts it to $6.00. Set B2 to 0 if you have no minimum; in a copy with B2 at 0, the order came to $430.75.

## Template

[Download the .xlsx](templates/tidy-tabs-embroidery-order-quote.xlsx)

**Quote** has yellow input columns **A:C** for rows **5** to **54**, formulas in **D:J** and the summary in **L5:M11**. **Rates** holds the rate, minimum, tiers and up to 20 designs. **How to use** explains each column and the three common mistakes. Yellow cells are for typing; gray cells hold formulas.

Delete the yellow sample lines, type your own rate card, then add your order.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
