---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-ticket-sales-by-seller.html
title: How to Track Ticket Sales by Seller From Numbered Booklets in Excel and Google Sheets
labels: excel-formulas, small-business, sales-tracking
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with the formula missing its +1, a fully returned booklet, a single-ticket booklet, overlapping ranges, Last # below First #, more returned than issued, a seller missing from the Sellers tab, a ticket number typed as text, booklets out of order, lookups of 0, 5000 and "117" as text, and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Track ticket sales by seller from numbered booklets in Excel and Google Sheets: tickets sold, money owed and who had each ticket number. Free template.
image_prompts: A church hall table with a cash box holding folded bills, a rubber-banded pile of raffle ticket booklets with torn stubs, and a roll of tickets beside a pencil, fluorescent hall lighting, no people, all writing and numbers blurred and unreadable, no logos
image_alt: Raffle ticket booklets with torn stubs next to an open cash box
threads: 0001 to 0020 is 20 tickets, not 19.\nCount sold as last number minus first number plus 1, minus the unsold ones returned.\nSkip the +1 and the sample's 7 booklets come up $105.00 short.
---
Count each booklet's sold tickets as last number minus first number plus 1, minus the unsold tickets returned, `=D4-C4+1-N(E4)` in F4, multiply by the ticket price in B1 for what each seller owes, and total by seller with SUMIF on the Sellers tab. In the sample, 7 booklets of $15.00 tickets come to 97 sold and $1,455.00 due, with $1,420.00 collected and $35.00 still owed.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only N, SUMIF, COUNTIF, INDEX, MATCH, MIN, SUMPRODUCT and basic IF checks.

![Booklets tab with seven sample booklets, tickets sold, money owed and a ticket lookup](images/2026-12-09-team-04-ticket-booklet-tracker-tickets-sold-by-seller-from-number-ranges-money-owed-who-had-ticket-number-index-match-excel-google-sheets/ticket-booklet-tracker-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Booklets** tab, type the price of one ticket in **B1** ($15.00).
2. Type one row per booklet from row 4: **A** Booklet, **B** Seller, **C** First #, **D** Last #, **E** Unsold returned and **H** Collected. Sort the rows by First #, smallest first.
3. Column **F** (Sold) is `=IF(OR(NOT(ISNUMBER(C4)),NOT(ISNUMBER(D4))),"",D4-C4+1-N(E4))`. A booklet of 0001 to 0020 holds 20 tickets, not 19, so the +1 adds back the first ticket. N(E4) treats a blank returned cell as 0.
4. Column **G** (Due) is `=F4*$B$1`, and column **I** (Owes) is `=G4-N(H4)`, the cash still to come in.
5. Read column **J** (Check). It flags overlapping ranges, Last # below First #, more returned than issued, ticket numbers typed as text, rows out of First # order and sellers missing from the Sellers tab.
6. On the **Sellers** tab, type each seller once in column **A**, spelled as on Booklets. Columns **B:F** count booklets with COUNTIF and add sold, due, collected and owes with SUMIF, such as `=SUMIF(Booklets!$B$4:$B$203,A5,Booklets!$I$4:$I$203)`. See [Google's SUMIF help](https://support.google.com/docs/answer/3093583).
7. To find who had a ticket, type its number in the yellow **L4:L8** lookup box on Booklets. Column **M** finds the booklet whose First # is the largest one at or below the ticket with `MATCH(L4,$C$4:$C$203,1)`, checks that the ticket is not past that booklet's Last # with INDEX, and returns the seller or "Not issued". Column **N** shows the booklet. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a) and [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd).
8. Check the summary in **L12:M18**. **M18** shows OK when no row shows Check and the Sellers tab accounts for every ticket sold.

This sheet does counting and money owed only. If your tickets are raffle tickets, your local and state rules decide how those work.

## Example

The sample data is fictional: a community choir selling $15.00 concert tickets in 7 numbered booklets.

| Booklet | Seller | First # | Last # | Returned | Sold | Due | Collected | Owes |
|---|---|---|---|---|---|---|---|---|
| 1 | Maria | 0001 | 0020 | 4 | 16 | $240.00 | $240.00 | $0.00 |
| 2 | James | 0021 | 0040 | 0 | 20 | $300.00 | $300.00 | $0.00 |
| 3 | Priya | 0041 | 0060 | 7 | 13 | $195.00 | $180.00 | $15.00 |
| 4 | Tom | 0061 | 0080 | 20 | 0 | $0.00 | $0.00 | $0.00 |
| 5 | Lena | 0081 | 0100 | 2 | 18 | $270.00 | $270.00 | $0.00 |
| 6 | Sam | 0101 | 0125 | 5 | 20 | $300.00 | $280.00 | $20.00 |
| 7 | Maria | 0126 | 0145 | 10 | 10 | $150.00 | $150.00 | $0.00 |

Totals: 97 sold, 48 returned, $1,455.00 due, $1,420.00 collected, $35.00 still owed. On Sellers, Maria has 2 booklets, 26 sold and $390.00 due.

The lookup box returns Sam (booklet 6) for ticket 117, Maria for ticket 1, Priya for ticket 60 and "Not issued" for ticket 146, which is past the last booklet.

## Troubleshooting

### The count is short by one ticket per booklet
The formula was last minus first without the +1. In a LibreOffice copy with `=D4-C4-E4`, the sample counted 90 sold and $1,350.00 due, $105.00 short, and showed -1 for Tom's booklet that came back unsold. Add 1 for the first ticket: `=D4-C4+1-N(E4)`.

### A row shows "Check: overlaps another booklet"
Two booklets share ticket numbers, often from a typo in Last #. In a copy with a booklet of 140 to 150, the Check appeared on that row and on the booklets it touched. Fix the range so every ticket number belongs to one booklet.

### The lookup returns the wrong seller or "Not issued"
MATCH with type 1 needs First # sorted smallest first. A row typed out of order shows "Check: First # out of order (sort by First #)"; sort the rows by column C. A number between two booklets, or past the last one, correctly returns "Not issued".

### A booklet is not counted at all
A ticket number was typed as text, such as "0190" with an apostrophe or pasted from another file. The row shows "Check: ticket numbers must be numbers" and Sold stays blank. Retype the number; the 0000 format adds the leading zeros for you. A lookup typed as text shows "Check: type a number".

### Sellers says a booklet seller is not on this tab
A name on Booklets is missing from Sellers or spelled differently, so its tickets are left out of the seller totals. Sellers **J9** shows "Check: a booklet seller is not on this tab". Add the name, or match the spelling. The same gap-finding idea works for [missing invoice numbers](https://tidytabs.blogspot.com/2026/10/how-to-find-missing-invoice-numbers-in.html).

## Template

[Download the .xlsx](templates/tidy-tabs-ticket-booklet-tracker.xlsx)

**Booklets** has the ticket price in **B1**, yellow input columns **A:E** and **H** for rows **4** to **203**, Sold, Due, Owes and Check in **F**, **G**, **I** and **J**, the ticket lookup in **L4:N8** and the summary in **L12:M18**. **Sellers** totals up to 50 sellers in rows **5** to **54** with a summary in **I5:J9**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the yellow sample rows on both tabs, type your price in B1, then add your booklets as you hand them out.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
