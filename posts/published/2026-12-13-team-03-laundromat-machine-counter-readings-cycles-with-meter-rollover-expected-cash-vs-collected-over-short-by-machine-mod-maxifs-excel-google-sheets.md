---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-check-laundromat-collections.html
title: How to Check Laundromat Collections Against Meter Readings in Excel and Google Sheets
labels: excel-formulas, small-business, sales-tracking
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
image_prompts: Inside a small neighborhood laundromat after hours, a row of front-load washers with their coin boxes pulled open, a canvas coin bag and a plastic tray of quarters on top of a washer, a small paper meter reading sheet on a clipboard, no people, all writing and machine displays blurred and unreadable, no logos or brand names
image_alt: Laundromat washers with open coin boxes, a bag of quarters and a reading sheet
search_description: Check laundromat collections against meter readings in Excel and Google Sheets: cycles past counter rollover, expected cash and over or short per machine.
threads: Counter went from 9851 to 0066 and now a washer shows -9,785 cycles?\nCount cycles as MOD(new reading - previous reading, 10^digits) and it's 215.\nIn the sample, eight machines should have held $3,938.25 and $3,890.25 came out, $48.00 short, $35.00 of it from W2.
---
Count each machine's cycles as `MOD(new reading - previous reading, 10^digits)`, so a 4-digit counter that passes 9,999 still gives the right count. Expected cash = (counts - test counts) x value per count, and over/short = cash collected - expected. In the sample laundromat, eight machines should have held $3,938.25 and $3,890.25 came out: $48.00 short, $35.00 of it from washer W2.

> Works in: Excel 2019, Excel 2021 and Microsoft 365 (MAXIFS needs Excel 2019 or later), plus Google Sheets. Tested only in LibreOffice Calc 24.2.7.2 on Linux: the template with its fictional sample data, edge cases and 200 random sets were recalculated there and checked against a Python model. Not tested in Excel or Google Sheets.

![Collections tab with counter readings, expected cash and over or short for eight machines](images/2026-12-13-team-03-laundromat-machine-counter-readings-cycles-with-meter-rollover-expected-cash-vs-collected-over-short-by-machine-mod-maxifs-excel-google-sheets/laundromat-collections-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Machines** tab, type your tolerance in **B1** ($10.00 in the sample). A machine off by this much or more gets flagged.
2. From row **5**, type one row per machine: **A** Machine ID, **B** Type and size, **C** Value per count, **D** Counter digits and **E** Group (Washer or Dryer). Value per count is the price of one cycle, or $0.25 for a dryer whose counter counts quarters.
3. On the **Collections** tab, add one row per machine each time you read the counter and empty the coin box: **A** Date, **B** Machine (dropdown), **C** Counter reading, **D** Test or free counts and **E** Cash collected. Leave cash blank on a machine's first reading.
4. Column **F** finds the machine's previous date: `=IF(OR(B5="",NOT(ISNUMBER(A5))),"",MAXIFS($A$5:$A$504,$B$5:$B$504,B5,$A$5:$A$504,"<"&A5))`. It shows "First" when there is no earlier date. Machines can be collected on different days. See [Microsoft's MAXIFS help](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883) or [Google's MAXIFS help](https://support.google.com/docs/answer/7013817).
5. Column **G** pulls the reading from that date: `=IF(N(F5)=0,"",SUMIFS($C$5:$C$504,$B$5:$B$504,B5,$A$5:$A$504,F5))`.
6. Column **H** counts cycles with MOD, using the digits from Machines: `MOD(C5-G5,10^digits)`. A 4-digit counter that goes from 9851 to 0066 gives 215, not -9,785. See [Microsoft's MOD help](https://support.microsoft.com/en-us/office/mod-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3).
7. Column **I** subtracts test counts. Column **J** is expected cash: `=IF(I5="","",ROUND(I5*N(INDEX(Machines!$C$5:$C$54,MATCH(B5,Machines!$A$5:$A$54,0))),2))`.
8. Column **K** is over/short, `=IF(J5="","",ROUND(N(E5)-J5,2))`, and **L** shows Short, Over or OK against the tolerance. Read column **M** for Check messages.
9. On the **Summary** tab, set **B1** From and **B2** To. Each machine row adds up expected cash and collected cash with SUMIFS for collections dated in that range. **J5:M7** total washers, dryers and all machines.
10. Read **J9:J12**: machines Short, machines Over, rows showing Check, and the overall Check (OK when every row passes).

"Short" is a number to look into (a jam, a counter fault, a miscount), not proof of anything.

## Example

The store, machines, prices, readings and cash are fictional. Readings were taken on 11/28/2026 and 12/12/2026, and the Summary covers 12/01/2026 to 12/31/2026.

| Machine | Previous | New | Counts | Test | Expected | Collected | Over/short |
|---|---|---|---|---|---|---|---|
| W1 | 4812 | 5009 | 197 | 0 | $689.50 | $689.50 | $0.00 |
| W2 | 7305 | 7488 | 183 | 2 | $633.50 | $598.50 | -$35.00 |
| W3 | 9851 | 0066 | 215 | 1 | $749.00 | $742.00 | -$7.00 |
| W4 | 2264 | 2350 | 86 | 0 | $494.50 | $500.25 | $5.75 |
| W5 | 15090 | 15161 | 71 | 1 | $525.00 | $522.00 | -$3.00 |
| D1 | 8125 | 9218 | 1,093 | 0 | $273.25 | $273.25 | $0.00 |
| D2 | 9632 | 0781 | 1,149 | 3 | $286.50 | $283.00 | -$3.50 |
| D3 | 40418 | 41566 | 1,148 | 0 | $287.00 | $281.75 | -$5.25 |

W1 to W3 charge $3.50 a cycle, W4 $5.75 and W5 $7.50. The dryers count quarters at $0.25.

Washers should have held $3,091.50 and gave $3,052.25, short $39.25 (-1.3%). Dryers should have held $846.75 and gave $838.00, short $8.75 (-1.0%). All machines: $3,938.25 expected, $3,890.25 collected, short $48.00 (-1.2%). W2 at -5.5% is the only machine flagged Short, and Check says OK.

The trap: a scratch copy that used plain subtraction, (new - old - tests) x value, broke on both rollovers. W3 came out at -9,785 counts and -$34,251.00 expected, and D2 at -8,851 counts and -$2,213.50. The period's expected cash fell to -$33,561.75, so the store looked $37,452.00 "over".

## Troubleshooting

### A machine shows thousands of counts and a huge Short
The counter was replaced or reset. In an edge copy, W1 went from 5009 to 35 on a new counter. MOD read that as 5,026 counts and $17,591.00 expected, the row was flagged Short, and Check said "counter replaced or misread". Type a new first-reading row for the new counter. A replaced counter is caught only when the jump is at least half the counter range; a smaller one shows up as a large Short.

### Cash on a first reading is not counted
A first reading has nothing to compare. If you type cash there, Check says "Note: first reading (cash not compared)" and that cash stays out of Collected on Summary.

### Two rows say "same machine twice on one date"
One machine has two rows on the same date. Delete the extra row or fix its date.

### Test counts show a Check about whole numbers
Test counts were typed as dollars, such as 3.5. Type the cycles or quarters you ran yourself.

### Expected cash is off right after a price change
Expected cash uses today's value per count for the whole period. Collect and read right before the price change, then update column **C** on Machines.

## Template

[Download the .xlsx](templates/tidy-tabs-laundromat-collections.xlsx)

**Machines** has the tolerance in **B1** and 50 machine rows in **5** to **54**: yellow ID, Type and size, Value per count, Counter digits and Group, plus a Check column **F**.

**Collections** has 500 rows in **5** to **504**: yellow Date, Machine, Counter reading, Test or free counts and Cash collected, then gray Previous date, Previous reading, Counts, Paid counts, Expected cash, Over/short, Flag, Check and Counted cash.

**Summary** has From and To in **B1:B2**, one row per machine with expected, collected, over/short, percent of expected and Flag, the washer, dryer and store totals in **I4:M7** and the checks in **J9:J12**.

**How to use** lists the steps and the sample results.

Type over the yellow sample cells with your own data. Collections and Summary print in Landscape on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
