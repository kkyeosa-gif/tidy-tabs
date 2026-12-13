---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-add-membership-freeze-days-to.html
title: How to Add Membership Freeze Days to an End Date in Excel and Google Sheets
labels: excel-formulas, small-business, dates
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with 7 fictional members, a copy with the as-of date moved a day, edge-case copies (starts on the 31st and on 02/29, freeze days over the limit, overlapping freezes, a name typed two ways, months typed as text, a blank start, a freeze before the membership, end before start, an open freeze after the as-of date, a member not on Members, a freeze end typed as text), 2 trap copies (end - start without +1, a blank freeze end used as 0) and 200 random workbooks checked against a Python model; 1,016,421 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Add membership freeze days to an end date in Excel and Google Sheets: EDATE end dates, open freezes, and who is frozen or ending soon. Free template.
image_prompts: The front desk of a small neighborhood gym, a wall rack of plain membership key cards, a clipboard holding a paper freeze request form with a pen, a desk calendar, dumbbell racks softly blurred in the background, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Gym front desk with a membership card rack and a paper freeze form
threads: Count each freeze as end - start + 1. Without the +1, every freeze comes up a day short.\nNo end date yet? Use your as-of date.\nA 12-month membership from 12/01/2025 with 14 and 21 freeze days ends 01/04/2027, not 11/30/2026.
---
Set the end date to `EDATE(start, months) - 1` plus the member's freeze days, and count each freeze as freeze end - freeze start + 1, using your as-of date when the freeze has no end yet. In the template, **E5** on Freezes is `=IF(D5="","",MAX(0,D5-B5+1))` and **F6** on Members adds the total to the base end. A 12-month membership from 12/01/2025 with freezes of 14 and 21 days moves from 11/30/2026 to 01/04/2027.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, edge-case copies, trap copies and 200 random workbooks were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Members tab with seven sample members, freeze days, new end dates and status](images/2026-12-12-team-03-membership-freeze-days-end-date-open-freeze-status-active-frozen-expired-edate-sumifs-excel-google-sheets/membership-freeze-tracker-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Members** tab, fill **B1:B3**: the as-of date (today, or the date you check), how many days counts as "Ends soon" (**B2**, 30 in the sample) and your gym's own limit on freeze days per membership (**B3**, 60).
2. From row **6**, type one row per member: **A** Member, **B** Months (1, 3, 6, 12 or 24 from the dropdown; any whole number works) and **C** Start date.
3. Column **D** is the base end with no freezes: `=IF(OR(NOT(ISNUMBER(C6)),NOT(ISNUMBER(B6))),"",EDATE(C6,B6)-1)`. EDATE adds whole months, and the -1 ends the membership the day before the same date. If your gym ends on the same date, remove the -1. See [Microsoft's EDATE help](https://support.microsoft.com/en-us/office/edate-function-3c920eb2-6e66-44e7-a1f5-753ae47ee4f5).
4. On the **Freezes** tab, type one row per freeze from row **5**: **A** Member (dropdown from Members), **B** Freeze start and **C** Freeze end. Leave **C** blank while the member is still frozen.
5. Column **D** on Freezes is the date the freeze is counted through: `=IF(NOT(ISNUMBER(B5)),"",IF(C5="",Members!$B$1,IF(ISNUMBER(C5),C5,"")))`. A blank end uses the as-of date, so an open freeze grows by a day each day.
6. Column **E** counts the days with +1, so 06/01 to 06/30 is 30 days because both days count.
7. Back on Members, **E6** totals the freeze days for that member: `=IF(A6="","",SUMIFS(Freezes!$E$5:$E$504,Freezes!$A$5:$A$504,A6))`. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
8. **F6** is the end date, `=IF(D6="","",D6+E6)`, and **G6** is days left, `=IF(F6="","",F6-$B$1)`.
9. **H6** uses COUNTIFS to show "Yes" when a freeze covers the as-of date. **I6** sets the status: `=IF(F6="","",IF(F6<$B$1,"Expired",IF(H6="Yes","Frozen",IF(G6<=$B$2,"Ends soon","Active"))))`.
10. Read the counts in **L5:M12** and check column **J** and **M12**. OK means every row on both tabs passed.

The freeze policy (days allowed, how the end date falls) is your gym's own. The sheet says nothing about cancellation rights or state health-club rules.

## Example

The sample members are fictional, and the as-of date is 12/12/2026.

| Member | Months | Start | Base end | Freeze days | End date | Days left | Status |
|---|---|---|---|---|---|---|---|
| Nguyen | 12 | 01/10/2026 | 01/09/2027 | 30 | 02/08/2027 | 58 | Active |
| Ortiz | 3 | 09/20/2026 | 12/19/2026 | 0 | 12/19/2026 | 7 | Ends soon |
| Patel | 6 | 07/01/2026 | 12/31/2026 | 14 | 01/14/2027 | 33 | Active |
| Quinn | 12 | 03/01/2026 | 02/28/2027 | 23 | 03/23/2027 | 101 | Frozen |
| Reyes | 6 | 04/15/2026 | 10/14/2026 | 31 | 11/14/2026 | -28 | Expired |
| Shah | 12 | 12/01/2025 | 11/30/2026 | 35 | 01/04/2027 | 23 | Ends soon |
| Tran | 3 | 11/01/2026 | 01/31/2027 | 14 | 02/14/2027 | 64 | Active |

Quinn has an open freeze since 11/20/2026, so 23 days count so far. With the as-of date moved to 12/13/2026, Quinn shows 24 days and 03/24/2027. Shah has two freezes, 02/01/2026 to 02/14/2026 (14 days) and 09/10/2026 to 09/30/2026 (21 days). Tran's freeze from 12/20/2026 to 01/02/2027 has not started, but it is scheduled, so its 14 days count in full now.

The summary shows 7 members: Active 3, Ends soon 2, Frozen today 1, Expired 1, and 0 rows showing Check.

The trap: a scratch copy that counted days as end - start, without +1, put every freeze a day short. Nguyen ended 02/07/2027 and Shah ended 01/02/2027, two days short because Shah has two freezes.

## Troubleshooting

### A member says the end date is a day or two early
The freeze days were counted as end - start. That drops one day from every freeze, as in the trap copy above. Keep the +1 in column **E** on Freezes.

### An end date shows 04/10/1900
A blank freeze end was used as 0 in a plain subtraction. In a LibreOffice copy built that way, Quinn's open freeze became -46,345 days, the end date became 04/10/1900 and the status read Expired. Column **D** on Freezes uses the as-of date for a blank end, so keep that column.

### A row says "Check: overlaps another freeze of this member"
Two freezes for one member cover the same days, so those days count twice. In an edge copy, freezes of 03/01 to 03/20 and 03/15 to 03/31 still summed to 37 days. Fix the dates so they do not overlap.

### A row says "Check: freeze end must be a date or blank"
The end was typed as text, such as "Oct 9". That row adds 0 days until you retype the end as a date, like 10/09/2026.

### A member row says "Check: member listed twice"
The same name is on Members twice, even in different case ("Twice" and "twice"). SUMIFS ignores case, so both rows would get the same freezes. Give each member one row, with an initial if two members share a name.

## Template

[Download the .xlsx](templates/tidy-tabs-membership-freeze-tracker.xlsx)

**Members** has the as-of date, "Ends soon" days and freeze limit in **B1:B3**, 500 member rows in **6** to **505** (yellow inputs in **A:C**, gray formulas in **D:I**, Check in **J**) and the summary in **L5:M12**: members, Active, Ends soon, Frozen today, Expired, rows showing Check on both tabs, and the overall Check.

**Freezes** has 500 freeze rows in **5** to **504**: yellow Member, Freeze start and Freeze end, then Counted through, Days and Check. Check flags a member not on Members, an end before its start, a freeze before the membership starts and overlaps. Notes mark open freezes and scheduled freezes.

**How to use** lists the steps, the sample results and common mistakes.

Type over the yellow sample rows with your own members. Members prints in Landscape and Freezes in Portrait, both on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
