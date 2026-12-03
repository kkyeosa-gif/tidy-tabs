---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-find-which-lot-to-use-first-by.html
title: How to Find Which Lot to Use First by Expiration Date in Excel and Google Sheets
labels: excel-formulas, inventory, dates, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 434 workbooks and 743,442 cell comparisons, 0 mismatches, 0 error values, plus the sample, the plain-MINIFS trap copy and the edge cases described in the post. Not opened in Excel or Google Sheets. The expired and empty lots picked by the plain formulas, the 12/30/1899 date and the case-insensitive item match were seen in LibreOffice Calc only.
search_description: Pick the lot to pull first: MINIFS finds the earliest expiration with stock that is not expired, INDEX/MATCH returns its lot number. Free template.
image_prompts: A farm stand back pantry with wooden shelves of glass honey jars and clear bags of granola, each with a small white lot sticker on the lid or bag, older jars pulled to the front edge and newer ones lined up behind, a few empty spaces on the shelf and a cardboard case of jars on the floor, soft overhead light, realistic photo, no screens, no readable text, no logos
image_alt: Pantry shelf of honey jars and granola bags with lot stickers, older jars in front
threads: Plain MINIFS on expiration dates will happily pick the expired lot. Or the empty one.\nAdd ">0" on quantity and ">=" the as-of date, then match the lot on a key column that lists only usable lots.\nA lot expiring on the as-of date still counts.
---
Find the earliest expiration among lots that still have stock and have not expired with `=MINIFS(Lots!$C$5:$C$304,Lots!$A$5:$A$304,A5,Lots!$D$5:$D$304,">0",Lots!$C$5:$C$304,">="&Lots!$B$1)`, where Lots **B1** holds your as-of date. Then pull that lot's number with INDEX and MATCH on a key column that lists only usable lots, so an empty or expired lot is never the answer.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (434 workbooks, 743,442 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post. MINIFS needs Excel 2019 or Microsoft 365, per [Microsoft's MINIFS help](https://support.microsoft.com/en-us/office/minifs-function-6ca1ddaa-079b-4e74-80cc-72eef32e6599).

![Pick list showing which lot to pull first, its use-by date and shortfall per item](images/2026-12-02-team-04-which-lot-to-use-first-by-expiration-date-fefo-skip-empty-and-expired-minifs-index-match-excel-google-sheets/lot-to-use-first-by-expiration-template.png) *Pick tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The sheet picks a lot by the date printed on it and nothing else; whether an expired product can be sold, used or donated is your call, so follow your label and your state or local food rules. The steps are the same in Excel and Google Sheets.

1. On the **Lots** tab, type one row per lot in rows 5 to 304, in any order: item in **A**, lot number in **B**, expiration date in **C**, quantity on hand in **D**.
2. Type the as-of date in Lots **B1**. A lot that expires on that date still counts as usable. `=TODAY()` works too, but the answers then change daily.
3. Lots column **E** builds the usable key: `=IF(AND(D5>0,C5>=$B$1),A5&"|"&C5,"")`, plus a guard for blanks and text. It holds item and date only for lots with stock that are not expired.
4. On the **Pick** tab, type each item in **A5:A104** (a dropdown lists the Lots items) and how many you need in **B**. In LibreOffice, extra spaces and case in a Pick item were ignored.
5. Pick **C** (Use by) runs the MINIFS above. Its format `mm/dd/yyyy;;` shows a 0 result as blank. See [Google's MINIFS help](https://support.google.com/docs/answer/7014063).
6. Pick **D** (Lot to pull first) is `=IF(C5=0,"No usable lot",INDEX(Lots!$B$5:$B$304,MATCH(A5&"|"&C5,Lots!$E$5:$E$304,0)))`. Matching on the usable key skips an empty lot with the same date. See the [MATCH help from Microsoft](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a).
7. Pick **E** is the quantity in that lot and **F** is `=MAX(0,B5-E5)`, what you still need after it. **G:H** count and add all usable lots with COUNTIFS and SUMIFS; **I** is the shortfall after all of them.
8. Read **Status** in Pick **J**: OK, Also pull the next lot, Short: no other usable lot, No usable lot, or Check.
9. After pulling stock, lower Qty on hand. At 0 the lot shows Empty and Pick moves on.
10. Read **CHECK** in Pick **M17**. It says OK when no row shows Check and nothing is typed below the input rows.

## Example

The lots are fictional: a small honey and pantry maker, as of 12/02/2026.

| Item | Lot | Expires | Qty | Status |
|---|---|---|---|---|
| Honey 12 oz | L-0412 | 03/15/2027 | 24 | OK |
| Honey 12 oz | L-0388 | 11/30/2026 | 6 | Expired |
| Honey 12 oz | L-0399 | 01/20/2027 | 0 | Empty |
| Honey 12 oz | L-0405 | 02/10/2027 | 10 | OK |
| Granola 1 lb | G-219 | 12/20/2026 | 0 | Empty |
| Granola 1 lb | G-221 | 12/20/2026 | 15 | OK |
| Granola 1 lb | G-230 | 12/20/2026 | 8 | OK |
| Strawberry jam 8 oz | J-77 | 11/25/2026 | 4 | Expired |
| Apple butter 8 oz | A-15 | 12/02/2026 | 5 | OK |
| Apple butter 8 oz | A-18 | 01/05/2027 | 12 | OK |

The Pick tab gives:

| Item | Need | Use by | Lot | Qty in lot | Short after this lot | Status |
|---|---|---|---|---|---|---|
| Honey 12 oz | 12 | 02/10/2027 | L-0405 | 10 | 2 | Also pull the next lot |
| Granola 1 lb | 6 | 12/20/2026 | G-221 | 15 | 0 | OK |
| Strawberry jam 8 oz | 3 | (blank) | No usable lot | | 3 | No usable lot |
| Apple butter 8 oz | 4 | 12/02/2026 | A-15 | 5 | 0 | OK |
| Salsa verde 16 oz | 2 | (blank) | No usable lot | | 2 | Check: not on the Lots tab |

Honey's other usable lot, L-0412, covers the 2 short. Empty G-219 is skipped for G-221. A-15 expires on the as-of date and still counts. CHECK says Check on purpose (Salsa verde); delete that row and it is OK.

The usual shortcut picks wrong lots. In a LibreOffice copy:

| Formula | Honey | Granola | Salsa verde |
|---|---|---|---|
| `=MINIFS(Lots!$C$5:$C$304,Lots!$A$5:$A$304,A5)` | L-0388, expired 11/30/2026 | G-219, 0 on hand | 12/30/1899, lot #N/A |
| Template | L-0405, 02/10/2027 | G-221 | No usable lot |

Adding `">0"` alone still picked expired L-0388. Even with the right date, a lot lookup on item and date without the stock filter returned empty G-219, so the filter belongs in the key column too.

## Troubleshooting

### Use by shows 12/30/1899
MINIFS returned 0 for no match, which a plain date format showed as 12/30/1899 in LibreOffice. Use the `mm/dd/yyyy;;` format.

### A lot with stock is never picked
Read its Lots Status. A date typed as text shows "Check: expires missing or text"; a trailing space in the item shows "Check: extra space in item". Retype the cell.

### Two lots share a date and the wrong one comes up
The lot listed higher on the Lots tab wins. Move the one you want above the other.

### A lot that expires today shows Expired
Your as-of date has a time, such as 3:00 PM. Pick M5 shows "Check: has a time". Type the date only.

### Every row says Check: as-of date
Lots B1 is blank or holds text. Type a real date.

## Template

[Download the .xlsx](templates/tidy-tabs-lot-pick-by-expiration.xlsx)

**Lots** holds 300 lots with key, days left and Status. **Pick** holds 100 items with Use by, lot, shortfalls, Status and the totals and CHECK in **L4:M17**. **How to use** explains each formula. Prints on US Letter.

Clear Lots A5:D304 and Pick A5:B104, then enter your own lots.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
