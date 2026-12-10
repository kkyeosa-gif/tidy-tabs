---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-silent-auction-bids-and.html
title: How to Track Silent Auction Bids and Winners in Excel and Google Sheets
labels: excel-formulas, small-business, nonprofit, events
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with an item with no bids, an equal bid, a bidder missing from Checkout, an amount typed as text, an unknown item #, a blank bidder #, a buy it now price, repeated item and bidder #s, 1,000 bid lines and 200 random sets checked against a Python replay of the bid rules; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Track silent auction bids in Excel and Google Sheets: opening bid and increment rules, a winner for each item and what each bidder owes. Free template.
image_prompts: A long folding table at a school fundraiser with clipboard bid sheets in front of a wrapped spa gift basket and a signed football on a small stand, a cup of pens beside them, soft gym lighting, no people, all writing blurred and unreadable, no logos
image_alt: Clipboard bid sheets in front of a wrapped gift basket and a football
threads: Bidder 131 owed $380.00 and won nothing. Classic.\nAdding up every bid each person wrote billed $2,237.00 instead of $645.00.\nBill each bidder from the winners list, and count a bid only if it beats the high so far plus the increment.
---
Type each paper bid sheet line by line, count a bid only if it reaches the opening bid (first bid) or the high so far plus the increment, take each item's winning bid with `=SUMPRODUCT(MAX((Bids!$A$5:$A$1004=A5)*Bids!$F$5:$F$1004))` in Items G5, and bill each bidder with `=SUMIF(Items!$H$5:$H$104,A5,Items!$G$5:$G$104)` in Checkout D5. In the sample, 21 bid lines on 6 items raise $645.00, and bidder 112 owes $130.00 for 2 items.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use SUMPRODUCT, MAX, SUMIF, COUNTIF, COUNTIFS, INDEX, MATCH, TEXT and basic IF checks.

![Items tab listing six donated items with winning bids, winner numbers and valid bid counts](images/2026-12-09-team-01-silent-auction-bid-tracker-winning-bid-minimum-increment-bidder-checkout-totals-sumproduct-max-sumif-excel-google-sheets/silent-auction-bid-tracker-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets. The opening bid, the increment and any buy it now price are your event's own rules; the sheet only applies them.

1. On **Items**, type one row per item from row 5: **A** Item #, **B** Item, **C** Donor (optional), **D** Opening bid, **E** Min increment, **F** Buy it now (optional).
2. On **Checkout**, type every registered bidder # in **A** from row 5.
3. After bidding closes, copy each paper bid sheet onto **Bids** top to bottom: **A** Item #, **B** Bidder #, **C** Amount. Keep the written order; each line is checked against the lines above it.
4. Column **D** (High before this line) finds the highest valid bid on the same item in the rows above: `=IF(A6="","",SUMPRODUCT(MAX(($A$5:A5=A6)*$F$5:F5)))`. See [Microsoft's SUMPRODUCT help](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e) and [Google's SUMPRODUCT help](https://support.google.com/docs/answer/3094294).
5. Column **E** (Needed) is the opening bid when nothing valid came before, and the high so far plus the increment after that.
6. Column **F** (Valid amount) keeps the amount only if it is a number with a bidder #, reaches Needed and comes before any buy it now price was reached. Anything else counts as 0.
7. Read column **H** (Status): OK, "Below minimum $75.00", "Closed: buy it now price reached" or a Check message.
8. On **Items**, **G** is the winning bid (the formula above), **H** the winner, found by matching item # and amount against the key in Bids column G, and **I** the valid bid count.
9. On **Checkout**, **C** counts items won and **D** adds each bidder's winning bids with SUMIF on the Items winner column. See [Microsoft's SUMIF help](https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b). Type payments in **E**; **F** shows the balance.
10. Checkout **J14** shows OK when no row shows Check and the owed total matches the winning bids.

SUMPRODUCT(MAX(...)) was checked in LibreOffice only; this post makes no claim about array entry in Excel or Sheets.

## Example

The sample data is fictional: a school gala with 6 donated items from Donor A to Donor F, 7 bidder numbers and 21 bid lines.

| Item # | Item | Opening bid | Increment | Winning bid | Winner |
|---|---|---|---|---|---|
| 1 | Spa gift basket | $50.00 | $5.00 | $70.00 | 112 |
| 2 | Signed football | $75.00 | $10.00 | $100.00 | 120 |
| 3 | Family photo session | $100.00 | $10.00 | No valid bid | |
| 4 | Restaurant gift cards | $40.00 | $5.00 | $60.00 | 112 |
| 5 | Handmade quilt | $120.00 | $10.00 | $165.00 | 105 |
| 6 | Weekend cabin stay | $200.00 | $25.00 | $250.00 | 118 |

Bidder 140's $72.00 on the spa basket came after a $70.00 high, so with a $5.00 increment it shows "Below minimum $75.00" and bidder 112 keeps the basket. The only photo session bid, $90.00, is under the $100.00 opening bid, so that item has no winner.

| Bidder # | Items won | Owes | Paid | Balance |
|---|---|---|---|---|
| 105 | 1 | $165.00 | | $165.00 |
| 112 | 2 | $130.00 | | $130.00 |
| 118 | 1 | $250.00 | $250.00 | $0.00 |
| 120 | 1 | $100.00 | | $100.00 |
| 126, 131, 140 | 0 | $0.00 | | $0.00 |

The Checkout summary shows $645.00 in winning bids, 5 items with a winner, 1 with no valid bid, $250.00 paid and $395.00 still to collect. J14 shows OK.

## Troubleshooting

### Bidders are billed for items they did not win
The total added up every bid each bidder wrote. A LibreOffice copy using SUMIF over the Bids tab billed $2,237.00 instead of $645.00, and bidder 131 owed $380.00 without winning anything. Point Checkout D at Items columns H and G.

### The highest number on the sheet is not the winner
A plain MAX of every amount ignores the rules and, in the sample, gives the basket to the $72.00 bid and the photo session to the $90.00 bid. Take the MAX of Bids column F (Valid amount), as the template does.

### A bid that looks fine says Below minimum
An equal bid is not a raise: in a scratch copy, $100.00 after a $100.00 high showed "Below minimum $110.00". Lines pasted out of order can also fail the rule. Copy each sheet top to bottom.

### A bid is ignored or shows Check
"Check: amount must be a number" means text such as "$70"; retype it as 70. Lines with "Check: no bidder #" or "Check: item # not on Items tab" are not counted. "Check: bidder # not on Checkout tab (bid counts)" still counts the bid; add that number to Checkout so J14 shows OK.

### Later bids say Closed
An earlier valid bid reached the buy it now price in Items F. In a scratch copy with $150.00 buy it now on the quilt, bidder 126 won at $150.00 and 105's $165.00 showed "Closed: buy it now price reached".

## Template

[Download the .xlsx](templates/tidy-tabs-silent-auction-bid-tracker.xlsx)

**Items** holds rows **5** to **104** with yellow inputs in **A:F** and the winning bid, winner, valid bid count and Check in **G:J**. **Bids** holds bid lines in rows **5** to **1004** with yellow **A:C** and the high before, needed amount, valid amount, key and status in **D:H**. **Checkout** lists up to 200 bidders in rows **5** to **204** with items won, amount owed, paid, balance and Check, plus a summary in **I5:J14**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

The sheet does arithmetic only; ask your tax preparer about donation receipts. Delete the yellow sample rows to start your own auction. To log gear you lend out for the event, see [tracking equipment checkouts](https://tidytabs.blogspot.com/2026/12/how-to-track-equipment-checkouts-and.html).

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
