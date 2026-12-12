---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-settle-merch-table-after-show-in.html
title: How to Settle the Merch Table After a Show in Excel and Google Sheets
labels: excel-formulas, small-business, sales
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus 3 edge-case copies (sold below 0, blank count out, a count typed as text, an item not on Items, a blank item, a missing price, an item listed twice, a bad type, lower case item names, a bundle row, a None type item, 0% cuts and no change bank, a blank cut), 3 trap copies (comps and damaged counted as sold, 20% on every item, starting cash left in) and 200 random workbooks checked against a Python model; 27,301 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Settle the merch table after a show in Excel and Google Sheets: sold from count in and out, comps, venue cut by type and cash over/short. Free template.
image_prompts: A merch table in a small music venue after the show with stacks of folded plain t-shirts, a crate of vinyl records, a metal cash box with bills and a card reader, stage lights dimmed in the background, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Merch table after a show with folded t-shirts, vinyl records and a cash box
threads: The merch table came up $260.00 short. It was really $15.00 short.\nComps and damaged items leave the count without money, so sold = in + added - out - comps - damaged.\nCount them as sold and the venue cut is $46.00 too much.
---
Count each item sold as `=B9+C9-D9-E9-F9` (count in + added - count out - comps - damaged), take the venue cut per item as `=ROUND(J9*IF(G9="Soft",$B$3,IF(G9="Music",$B$4,0)),2)`, and check the table in **P21** with `=ROUND(P20-P13,2)`, which is cash sales + card sales - gross. Comps and damaged items leave the count without money, so they are never counted as sold.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, edge-case copies, trap copies and 200 random workbooks were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Night tab with six sample merch items, units sold, venue cut and a cash short](images/2026-12-11-team-05-band-merch-settlement-count-in-count-out-comps-venue-cut-soft-goods-music-cash-and-card-over-short-sumif-excel-google-sheets/band-merch-settlement-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Items** tab, type one row per item from row **5**: **A** Item, **B** Type (Soft, Music or None) and **C** Price. None gets no venue cut. Sort items the way your venue deal does.
2. On the **Night** tab, fill **B1:B7**: show date, venue, the venue cut on soft goods (**B3**), the venue cut on music (**B4**), starting cash in the box before doors (**B5**), all the cash in the box at the end (**B6**) and card sales from the card reader report, without tips (**B7**).
3. From row **9**, pick an item in column **A** from the dropdown, then type **B** Count in, **C** Added during the show, **D** Count out, **E** Comps (given away) and **F** Damaged / missing. Columns **G** and **H** pull the type and price from Items.
4. Column **I** is Sold. The full formula in **I9** is `=IF(OR(A9="",H9=""),"",N(B9)+N(C9)-N(D9)-N(E9)-N(F9))`; the `N()` wrappers treat a blank count as 0.
5. Column **J** is Gross (sold x price) and column **K** is the venue cut. The cut is rounded to cents per row. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c).
6. Read the settlement in **O8:P25**. **P10** and **P11** split gross by type with `=SUMIF(G9:G58,"Soft",J9:J58)` and the Music version, **P16** is the venue cut total and **P17** is band net. See [Microsoft's SUMIF help](https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b).
7. **P18** is cash sales, `=N(B6)-N(B5)`, so the change bank is not counted as sales. **P20** adds card sales, and **P21** shows "Short $15.00", "Over $..." or "Even".
8. Check column **M** and **P25**. OK means every row passed.

The percents are your venue's deal; the sheet does not give contract advice. Sales tax is not handled here; the venue or your state handles it.

## Example

The sample data is fictional: a show on 12/19/2026 at "Fictional venue", 20% on soft goods, 10% on music, a $200.00 change bank, $935.00 in the box at the end and $1,690.00 in card sales.

| Item | Type | Price | In | Added | Out | Comps | Damaged | Sold | Gross | Venue cut |
|---|---|---|---|---|---|---|---|---|---|---|
| T-shirt | Soft | $30.00 | 48 | 24 | 31 | 3 | 0 | 38 | $1,140.00 | $228.00 |
| Hoodie | Soft | $55.00 | 20 | 0 | 9 | 1 | 0 | 10 | $550.00 | $110.00 |
| Beanie | Soft | $25.00 | 30 | 0 | 18 | 2 | 0 | 10 | $250.00 | $50.00 |
| Poster | Soft | $20.00 | 25 | 0 | 17 | 0 | 1 | 7 | $140.00 | $28.00 |
| Vinyl LP | Music | $30.00 | 15 | 0 | 6 | 0 | 0 | 9 | $270.00 | $27.00 |
| CD | Music | $15.00 | 30 | 0 | 22 | 2 | 0 | 6 | $90.00 | $9.00 |

The settlement shows 80 units sold and gross of $2,440.00 ($2,080.00 soft goods, $360.00 music). The venue cut is $452.00 ($416.00 soft, $36.00 music), so band net is $1,988.00.

Cash sales are $935.00 - $200.00 = $735.00. With $1,690.00 in card sales, collected is $2,425.00, and **P21** shows "Short $15.00". **P22** records $225.00 in comps at price and **P23** records $20.00 in damaged goods.

The trap: a scratch copy that used `=B9+C9-D9` (in + added - out) counted the 8 comps and 1 damaged poster as sold. It showed 89 sold, gross $2,685.00, a venue cut of $498.00 ($46.00 too much) and "Short $260.00" for a table that was really $15.00 short.

## Troubleshooting

### The table looks hundreds of dollars short
Comps and damaged items are being counted as sold, as in the trap copy above. Type comps in **E** and damaged or missing items in **F** so **I** leaves them out.

### The venue cut is higher than the venue's sheet
One percent was applied to every item. In a LibreOffice copy with 20% on all goods, the cut came to $488.00 instead of $452.00 ($36.00 too much, because music was charged $72.00 instead of $36.00) and band net dropped to $1,952.00. Set the music percent in **B4** and give each item the right type on Items.

### The night shows "Over $185.00"
The starting cash was left in cash sales. In the sample, counting the $200.00 bank as sales made collected $2,625.00 and the night looked $185.00 over instead of $15.00 short. Type the change bank in **B5**.

### A row says "Check: sold below 0 (recount)"
Count out plus comps and damaged is more than count in plus added. In an edge copy, a Beanie row with 5 in and 8 out showed -3 sold. Recount that item and fix the numbers.

### A row says "Check: no count out typed"
Count out is blank, so everything in that row counts as sold. Type the end count, even if it is 0.

## Template

[Download the .xlsx](templates/tidy-tabs-merch-settlement.xlsx)

**Items** holds up to 100 items in rows **5** to **104**: yellow Item, Type and Price columns, plus Check in **D** for a blank name, a duplicate, a bad type or a missing price.

**Night** has the show settings in **B1:B7**, 50 item rows in **9** to **58** (yellow inputs in **A:F**, formulas in **G:L**, Check in **M**) and the settlement in **O8:P25**, from units sold down to comps value, damaged value and the overall Check.

**How to use** lists the steps and common mistakes. A bundle (vinyl + shirt) sold as one item gets its own row and type on Items. For a price change during the night, add a second item name with the new price. Tips stay out of card sales.

Type over the yellow sample rows for your next show. Night prints on one US Letter page.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
