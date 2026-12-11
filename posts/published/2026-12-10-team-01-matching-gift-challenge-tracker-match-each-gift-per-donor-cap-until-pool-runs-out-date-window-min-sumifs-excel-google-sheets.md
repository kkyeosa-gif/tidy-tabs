---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-matching-gift-challenge.html
title: How to Track a Matching Gift Challenge Until the Match Runs Out in Excel and Google Sheets
labels: excel-formulas, nonprofit, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus 18 scratch copies (2:1, 1.5 and 0.5 ratios, a gift typed as text, a refund, rows out of date order, a gift at 12:30 AM on 01/01/2027, a blank donor, a donor name with a trailing space, a donor listed twice, no cap, a pool used up exactly, an empty sheet), the traps (cap each donor with no pool or order) and 200 random sets checked against a Python gift-by-gift model; 80,724 checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Track a matching gift challenge in Excel and Google Sheets: match each gift in order with a per-donor cap until the pool runs out. Free template.
image_prompts: A nonprofit office table with a stack of donation envelopes and checks fanned beside a cardboard fundraising thermometer poster colored in red marker and a small cash receipt book, soft afternoon window light, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Donation envelopes and checks next to a hand-colored fundraising thermometer poster
threads: A matching gift is capped three ways: gift x ratio, the donor's cap left, and the pool left.\nCap only each donor and the sample matches $4,550.50 from a $4,000.00 pool.\nTake the MIN of all three, gift by gift in date order: the pool runs out on 12/22 with Rosa's $400.00 gift matched $274.50.
---
Match each gift in the order it arrived with `=ROUND(MIN(D5*$B$2,MAX(0,$B$3-E5),MAX(0,$B$1-SUM($F$4:F4))),2)`, where E5 is `=SUMIFS($F$4:F4,$B$4:B4,B5)`, the amount this donor was already matched. In the sample $4,000.00 challenge, the pool runs out on 12/22/2026 with Rosa Alvarez's $400.00 gift matched only $274.50.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and 18 scratch copies with changed inputs were recalculated there, and 200 random gift lists matched a gift-by-gift Python model with 0 mismatches. Excel and Google Sheets were not opened for this post. The formulas use only IF, AND, OR, NOT, ISNUMBER, N, INT, ROUND, MIN, MAX, SUM, SUMIF, SUMIFS, COUNTIF, INDEX, MATCH, SUMPRODUCT and LEFT.

![Gifts tab listing thirteen sample gifts with match, pool left, notes and summary totals](images/2026-12-10-team-01-matching-gift-challenge-tracker-match-each-gift-per-donor-cap-until-pool-runs-out-date-window-min-sumifs-excel-google-sheets/matching-gift-challenge-tracker-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

The pool, ratio, cap and dates come from your sponsor's agreement; the sheet only does the arithmetic and does not make tax receipts or say what is deductible.

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Gifts** tab, type the challenge terms in the yellow cells: **B1** the match pool ($4,000.00), **B2** the ratio (1 for 1:1, 2 for 2:1, 0.5 for 50 cents per $1) and **B3** the per-donor cap ($1,000.00). For no cap, type the pool amount in B3.
2. Type the first day in **D1** (12/01/2026) and the last day in **D2** (12/31/2026). Both days count, and a gift at 3:45 PM on the last day still counts.
3. Sort your gifts by date, oldest first. The sheet matches in row order, so the earliest gift gets the match first.
4. From row **5**, type one gift per row: **A** the date, **B** the donor and **C** the gift amount.
5. List each donor once on the **Donors** tab in column **A**, spelled exactly as on Gifts.
6. Column **D** (Eligible) keeps a gift only if it has a date inside D1:D2, a number above zero and a donor.
7. Column **E** (Matched for this donor before) is the SUMIFS above. Its ranges start at the header row and grow as you copy down, so it adds only matches above this gift. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
8. Column **F** (Match) takes the MIN of three limits: gift times ratio, cap left, and pool left (`$B$1-SUM($F$4:F4)`). MAX(0,...) keeps a used-up cap or pool at zero. See [Microsoft's MIN help](https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152).
9. Column **G** shows the pool left after each gift, **H** says which limit applied, and **I** flags problems.
10. Read the summary in **K4:L14**: **L7** total matched, **L8** pool left, **L9** the date the pool ran out, and **L14** OK or Check.

L9 is `=IF(L8>0,"Not yet",INDEX(A5:A504,MATCH(0,G5:G504,0)))`: the date of the first row where the pool left hits $0.00.

## Example

The sample data is fictional: 13 gifts from 9 donors, a $4,000.00 pool, a 1:1 ratio and a $1,000.00 cap per donor from 12/01/2026 to 12/31/2026.

| Date | Donor | Gift | Match | Note |
|---|---|---|---|---|
| 11/29/2026 | Maya Ortiz | $250.00 | $0.00 | Outside dates |
| 12/01/2026 | Grace Lee | $500.00 | $500.00 | Matched |
| 12/03/2026 | Raj Patel | $1,500.00 | $1,000.00 | Partial: donor cap reached |
| 12/05/2026 | Brooks Hardware | $2,000.00 | $1,000.00 | Partial: donor cap reached |
| 12/08/2026 | Tam Nguyen | $125.50 | $125.50 | Matched |
| 12/12/2026 | Grace Lee | $750.00 | $500.00 | Partial: donor cap reached |
| 12/15/2026 | Raj Patel | $300.00 | $0.00 | Donor cap reached |
| 12/18/2026 | Dana Kim | $600.00 | $600.00 | Matched |
| 12/22/2026 | Rosa Alvarez | $400.00 | $274.50 | Partial: pool ran out |
| 12/27/2026 | Dana Kim | $200.00 | $0.00 | Pool empty |
| 12/30/2026 | Sean Brennan | $150.00 | $0.00 | Pool empty |
| 12/31/2026 | Lena Park | $75.00 | $0.00 | Pool empty |
| 01/02/2027 | Maya Ortiz | $100.00 | $0.00 | Outside dates |

Grace's second gift sees $500.00 in E, so $500.00 of cap is left. After Dana's gift, $274.50 of pool is left for Rosa.

The summary shows $6,600.50 in gifts inside the dates (L6), $4,000.00 matched (L7), $0.00 pool left (L8) and 12/22/2026 in L9. L11 shows $425.00 given after the pool ran out, and L14 shows OK. On the Donors tab, gift plus match is $2,250.00 for Grace, $2,800.00 for Raj and $3,000.00 for Brooks. Use those for thank-you notes, not receipts.

## Troubleshooting

### The total match is more than the pool
The match was figured per donor and added up, with no pool and no gift order. In a LibreOffice copy, capping each donor's in-date gifts at $1,000.00 and adding them gave $4,550.50, which is $550.50 more than the $4,000.00 pool. Keep the pool term `MAX(0,$B$1-SUM($F$4:F4))` inside the MIN. A running cap per person works the same way in [real estate commission split with an annual cap](https://tidytabs.blogspot.com/2026/12/how-to-track-real-estate-commission.html).

### A donor was matched past the cap
The name is spelled differently on one row, often with a trailing space. In a LibreOffice copy with "Grace Lee " typed on her second gift, SUMIFS saw a new donor, matched the full $750.00, and column I showed "Check: donor not on Donors tab" with L14 on Check. Retype the name so it matches. Upper and lower case do not matter: "grace lee" counted as the same donor.

### L9 says "Not yet" but you expected the pool to be gone
A gift was typed as text, such as "$600". That row shows "Check: gift must be a number" and is not matched. In a LibreOffice copy, L7 dropped to $3,950.50, L9 showed "Not yet" and L14 showed Check. Retype the amount as a number.

### A row says "date before the row above (sort by date)"
The gifts are not in date order, so a later gift could take match money first. Sort the rows by column A, oldest first.

### A refund did not reduce the match
A negative amount, such as -$200.00, shows "Not matched: zero or refund" and does not take back the match an earlier gift already received. L14 still shows OK. If your sponsor's terms say a refund cancels its match, adjust that by hand; the sheet does not.

## Template

[Download the .xlsx](templates/tidy-tabs-matching-gift-challenge.xlsx)

**Gifts** has the pool, ratio and cap in **B1:B3**, the first and last day in **D1:D2**, yellow input columns **A:C** for rows **5** to **504**, formula columns **D:I** (Eligible, Matched for this donor before, Match, Pool left, Note, Check) and the summary in **K4:L14**. **Donors** holds up to 300 donors with all gifts, gifts in the dates, matched, gift plus match, match cap left and Check. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the yellow sample rows, type your sponsor's terms, list your donors, then add gifts as they arrive.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
