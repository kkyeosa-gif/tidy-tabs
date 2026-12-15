---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-total-hours-without-double.html
title: How to Total Hours Without Double-Counting Overlapping Time Entries in Excel and Google Sheets
labels: excel-formulas, small-business, freelancers
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Total hours without double-counting overlapping time entries in Excel and Google Sheets, sorted or not, with a dog walker's group walks as the example.
image_prompts: A quiet residential sidewalk on a cool autumn morning, three dogs of different sizes on leashes looped around the leg of a park bench, a bundle of spare leashes and a pouch of waste bags hanging from the bench arm, fallen leaves on the pavement, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Three leashed dogs waiting by a park bench with spare leashes and waste bags
threads: Group walks quietly inflate a dog walker's hours.\nAdding the rows gave Jess 9.00 hours when she was out 6.25, so $33.33 an hour instead of $48.00.\nCount only new minutes, MAX(0,H5-MAX(G5,K5)), with K from MAXIFS: how late she was already covered. Rows don't need sorting.
---
For each entry, use MAXIFS to find how late that walker was already covered that day by walks that started earlier, then count only the new minutes: `MAX(0,H5-MAX(G5,K5))`, with start (G) and end (H) in whole minutes and covered until in K. The rows do not have to be sorted. In the sample, dog walker Jess logs 9.00 hours of walks over two days but was out only 6.25 hours, so she earned $48.00 per walker hour, not $33.33.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Walks tab with overlap minutes per dog and Days tab with walker hours per day](images/2026-12-14-team-03-total-hours-without-double-counting-overlapping-time-entries-dog-walker-group-walks-covered-until-maxifs-excel-google-sheets/dog-walk-hours-overlap-template.png) *The Walks tab (first sample day) and Days tab of the template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Walks** tab, type one row per dog per walk from row **5**: **A** Walker, **B** Date, **C** Start, **D** End, **E** Dog, **F** Price. A group walk with three dogs is three rows with overlapping times. Rows can be in any order.
2. Column **G** turns the start into whole minutes after midnight: `=IF(OR(A5="",NOT(ISNUMBER(B5)),NOT(ISNUMBER(C5)),NOT(ISNUMBER(D5))),"",ROUND(MOD(C5,1)*1440,0))`. Column **H** does the same for the end. 9:15 AM becomes 555.
3. Whole minutes keep the comparisons exact. In LibreOffice, a `"<"&A5` criterion on raw time values counted the cell itself for 4 of the day's 1,440 minutes. This was not checked in Excel or Google Sheets.
4. Column **I** is this dog's walk minutes: `=IF(OR(G5="",H5=""),"",IF(H5>G5,H5-G5,""))`. Column **J** (`=ROW()`) breaks ties.
5. Column **K** is covered until, the latest end of this walker's walks that day that started earlier, or at the same minute in a row above: `=IF(I5="","",MAX(MAXIFS($H$5:$H$504,$A$5:$A$504,A5,$B$5:$B$504,B5,$G$5:$G$504,"<"&G5),MAXIFS($H$5:$H$504,$A$5:$A$504,A5,$B$5:$B$504,B5,$G$5:$G$504,G5,$J$5:$J$504,"<"&J5)))`. See [Microsoft's MAXIFS help](https://support.microsoft.com/en-us/office/maxifs-function-dfd611e6-da2c-488a-919b-9b6376b28883) or [Google's MAXIFS help](https://support.google.com/docs/answer/7013817).
6. Column **L** is new minutes, the walker's time: `=IF(I5="","",MAX(0,H5-MAX(G5,K5)))`. A walk that ends by the covered-until time adds 0, and **L** turns green.
7. Column **M** shows overlap minutes, and **N** shows a Check message when a row cannot be counted.
8. On the **Days** tab, type each walker and date once in **A** and **B** from row **5**. Column **D** adds up every row, and **E** adds up only the new minutes from **L**, so **E** is the real walker hours.
9. Column **F** is first start to last end, using MAXIFS and MINIFS ([Microsoft's MINIFS help](https://support.microsoft.com/en-us/office/minifs-function-6ca1ddaa-079b-4e74-80cc-72eef32e6599)), and **G** is the gaps between walks. **I** is revenue per walker hour: `=IF(N(E5)=0,"",ROUND(H5/E5,2))`.
10. Type walker names in **A58:A67**. The totals add each column with SUMIF and recompute the per-hour columns from the totals, not as an average.

Walker hours are for planning your schedule and prices. They are not paid hours or payroll.

## Example

The walkers, dogs, times and prices are fictional. Here is Jess on 12/07/2026, in the order the rows were typed:

| Dog | Start | End | Walk minutes | New minutes |
|---|---|---|---|---|
| Biscuit | 9:00 AM | 9:45 AM | 45 | 45 |
| Luna | 9:00 AM | 10:00 AM | 60 | 15 |
| Max | 9:30 AM | 10:15 AM | 45 | 15 |
| Pepper | 10:30 AM | 11:00 AM | 30 | 30 |
| Rocky | 11:00 AM | 11:30 AM | 30 | 30 |
| Daisy | 11:10 AM | 11:25 AM | 15 | 0 |
| Cooper | 1:00 PM | 2:00 PM | 60 | 60 |

Luna starts at the same minute as Biscuit, so the row above wins the tie: Luna's covered until is 585 (9:45 AM) and she adds 15 minutes. Daisy's walk sits inside Rocky's and adds 0.

The Days tab for the whole sample:

| Walker | Date | Walks | Rows added up | Walker hours | First to last | Revenue | Per walker hour |
|---|---|---|---|---|---|---|---|
| Jess | 12/07/2026 | 7 | 4.75 | 3.25 | 5.00 | $165.00 | $50.77 |
| Marco | 12/07/2026 | 4 | 3.00 | 2.25 | 4.25 | $100.00 | $44.44 |
| Jess | 12/08/2026 | 5 | 4.25 | 3.00 | 6.50 | $135.00 | $45.00 |
| Marco | 12/08/2026 | 4 | 3.00 | 2.00 | 4.50 | $100.00 | $50.00 |

In the totals, Jess earned $300.00 in 6.25 hours, $48.00 per walker hour. Marco earned $200.00 in 4.25 hours, $47.06.

## Troubleshooting

### Total hours are far higher than the time the walker was out
Adding up the rows counts shared minutes twice: Jess shows 9.00 hours and $33.33 per hour (Marco $33.33 too, instead of $47.06). First start to last end counts the gaps between walks: Jess shows 11.50 hours and $26.09 per hour. Use **Days** column **E**, which adds only the new minutes.

### Hours change when you re-sort the rows
A common fix compares each row only with the row above, `=IF(AND(A5=A4,B5=B4),MAX(0,H5-MAX(G5,H4)),I5)`, which needs sorted rows. On the sample it gave Jess 2.25 hours on 12/08/2026 instead of 3.00 (Cooper was typed after Pepper), Marco 2.50 on 12/07/2026 instead of 2.25, and Jess 5.50 in total instead of 6.25. Column **K** looks at every earlier start, so order does not matter.

### A row says "Check: end not after start (past midnight: split into two rows)"
A walk from 11:30 PM to 12:15 AM ends after midnight, so the sheet does not count it, and the Days row shows 1 in **Rows not counted**. Split it into two rows, one on each date.

### A Days row says "Check: no walks for this walker and date (spelling or a space)"
A trailing space ("Jess ") makes a separate walker whose walks land on no Days row. **E74** then says "Check: walks on no Days row: 1 (add that walker and date)". Delete the space on the Walks row.

### Two rows say "Check: same dog and start twice"
The same walk was typed twice. Walker hours stay at 3.25 for Jess on 12/07/2026, but rows added up rise to 5.50 and revenue to $190.00 until you delete the extra row.

## Template

[Download the .xlsx](templates/tidy-tabs-dog-walk-hours-overlap.xlsx)

**Walks** has 500 rows (5 to 504): yellow inputs in **A:F** with date and time validation, gray formulas for minutes, covered until, new minutes and overlap in **G:M**, and Check in **N**.

**Days** has 50 walker-and-date rows (5 to 54) with walks, rows added up, walker hours, first to last, gaps, revenue, revenue per walker hour, dogs at once, rows not counted and Check. Walker totals sit in rows **58** to **68**, and a summary with an overall Check is in **A70:E74**.

**How to use** lists the steps, the sample results and the common mistakes. For more rows, insert them above the last row so every range grows.

Type over the yellow sample rows with your own walks. The sheets print on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
