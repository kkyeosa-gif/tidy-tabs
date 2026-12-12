---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-church-pledges-and-who-is.html
title: How to Track Church Pledges and Who Is Behind in Excel and Google Sheets
labels: excel-formulas, nonprofit, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template, 8 edge-case copies (as-of dates 12/11/2026, 11/30/2026, 12/31/2026, 02/28/2026, 01/01/2026 and 02/01/2027, a July to June fiscal year, a year end before its start; plus due dates on the 31st, 53 Thursdays, a mid-year pledge, gifts outside the year, after the as-of date or with a clock time, a trailing space in a name, Biweekly, a text pledge and a household listed twice), 3 trap copies (SUMIF with no dates, pledge minus paid as "behind", prorating by days) and 200 random workbooks checked against a Python model; 53,664 checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Track church pledges in Excel and Google Sheets: installments due so far by week, month or quarter, gifts this year and who is behind. Free template.
image_prompts: A small church office desk with a stack of plain white offering envelopes, a few filled-in pledge cards fanned out and a wooden offering plate beside a box of numbered envelopes, soft afternoon light through a window, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Stack of offering envelopes and pledge cards beside a wooden offering plate
threads: Who is actually behind on their pledge?\nNot pledge minus paid. That would remind a household about $600.00 four days before its first installment is due.\nCount installments due so far: a $1,040.00 weekly pledge with 49 Sundays due should have $980.00 in.
---
Compare each household's gifts dated inside the pledge year with what is due so far, not with the whole pledge: count the weekly, monthly, quarterly or annual installments due from the first due date through your as-of date (**G6**), expected = `ROUND(pledge x due / payments a year, 2)` (**H6**, `=ROUND(B6*G6/E6,2)`), and paid = `SUMIFS` on the household with a date window from the year start to the as-of date (**I6**). A $1,040.00 weekly pledge with 49 Sundays due by 12/11/2026 is expected to have $980.00 in.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Pledges tab with seven fictional households, installments due so far, amounts behind and a summary](images/2026-12-11-team-03-church-pledge-tracker-expected-to-date-by-weekly-monthly-quarterly-installments-behind-ahead-sumifs-excel-google-sheets/church-pledge-tracker-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Pledges** tab, type the as-of date in **B1** (usually today), the first day of the pledge year in **B2** and the last day in **B3**.
2. From row **6**, type one household per row: **A** Household, **B** Annual pledge, **C** Frequency (pick Weekly, Monthly, Quarterly or Annually from the list), **D** First due date.
3. On the **Gifts** tab, type one gift per row from row **5**: **A** Date, **B** Household, **C** Amount. Last year's gifts can stay in the list.
4. Column **E** (Installments in the pledge year) shows 52, 12, 4 or 1, or fewer when the first due date falls later in the year (a monthly pledge from 07/01 gets 6).
5. Column **F** counts whole months from the first due date to the as-of date using YEAR, MONTH and DAY, so an installment counts on its due day.
6. Column **G** (Installments due so far) is `INT((as-of - first due)/7)+1` for weekly, months elapsed + 1 for monthly, `INT(months/3)+1` for quarterly and 1 for annually. It is 0 before the first due date and never goes above **E**. Counting installments at the start of each period is the treasurer's choice; the template uses it throughout.
7. Column **H** (Expected by the as-of date) is `=ROUND(B6*G6/E6,2)`. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c).
8. Column **I** (Paid this year) adds the household's gifts dated from **B2** through the as-of date: `=SUMIFS(Gifts!$C$5:$C$1004,Gifts!$B$5:$B$1004,A6,Gifts!$A$5:$A$1004,">="&$B$2,Gifts!$A$5:$A$1004,"<"&(MIN($B$1,$B$3)+1))`. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
9. Read **J** (Behind, `MAX(0,expected - paid)`), **K** (Left for the year), **L** (Status: Paid in full, Ahead, On track or Behind) and **M** (Check).
10. Read the summary in **O5:P15**: behind in **P10**, households behind in **P11** and OK in **P15**.

The sheet is a pledge reminder, not a giving statement or tax receipt. For what a statement must say, ask your tax preparer.

## Example

The sample data is fictional: seven households, as of 12/11/2026, pledge year 01/01/2026 to 12/31/2026.

| Household | Pledge | Frequency | First due | Due so far | Expected | Paid this year | Behind | Status |
|---|---|---|---|---|---|---|---|---|
| Alvarez | $2,400.00 | Monthly | 01/01/2026 | 12 of 12 | $2,400.00 | $2,200.00 | $200.00 | Behind |
| Baker | $1,040.00 | Weekly | 01/04/2026 | 49 of 52 | $980.00 | $920.00 | $60.00 | Behind |
| Chen | $1,200.00 | Quarterly | 01/01/2026 | 4 of 4 | $1,200.00 | $900.00 | $300.00 | Behind |
| Davis | $600.00 | Annually | 12/15/2026 | 0 of 1 | $0.00 | $0.00 | $0.00 | On track |
| Evans | $1,800.00 | Monthly | 01/01/2026 | 12 of 12 | $1,800.00 | $1,800.00 | $0.00 | Paid in full |
| Foster | $3,000.00 | Quarterly | 01/15/2026 | 4 of 4 | $3,000.00 | $3,000.00 | $0.00 | Paid in full |
| Garcia | $1,300.00 | Monthly | 01/01/2026 | 12 of 12 | $1,300.00 | $1,300.00 | $0.00 | Paid in full |

Totals: pledged $11,340.00, expected $10,680.00, paid in 2026 $10,120.00, behind $560.00 in 3 households, left for the year $1,220.00. Baker has $120.00 left for the year, but only $60.00 of it is due by 12/11.

The trap: pledge minus paid, used as "behind", gives these numbers in a LibreOffice copy.

| Household | Pledge minus paid ("behind") | Real behind |
|---|---|---|
| Baker | $120.00 | $60.00 |
| Davis | $600.00 | $0.00 |

That copy would send the Davis household a reminder for $600.00 four days before its first installment is due. Pledge minus paid is column **K**, left for the year.

## Troubleshooting

### A paid-up household shows $500.00 overpaid
The paid column uses SUMIF with no date window. Evans has a $500.00 gift dated 12/20/2025 in the same log, so a LibreOffice copy built that way showed $2,300.00 paid on an $1,800.00 pledge. Use the `SUMIFS` in **I6** with `">="&$B$2` and the upper bound. Gifts column **D** marks that row "Not counted: outside the pledge year".

### Behind amounts look too small, or a household is behind before anything is due
The expected amount was prorated by days (345/365) instead of counting installments. In a LibreOffice copy, that said Alvarez was $68.49 behind (real $200.00), Chen $234.25 (real $300.00) and Davis $567.12 (real $0.00). Count installments with column **G**.

### A gift is on the Gifts tab but Paid this year ignores it
Check column **D** on Gifts. "Check: household not on Pledges" usually means a different spelling or a trailing space, such as "Garcia " with a space at the end. "Not counted: after the as-of date" means the gift is dated after **B1**.

### A monthly pledge due on the 31st shows one fewer installment
A monthly first due date of 01/31 had 11 installments due on 12/11/2026 and 10 on 11/30/2026. In a shorter month, an installment due on the 29th, 30th or 31st counts from the 1st of the next month.

### Column M says "Check: pick a frequency"
The frequency is blank or not one of the four list values, such as Biweekly. Pick Weekly, Monthly, Quarterly or Annually.

## Template

[Download the .xlsx](templates/tidy-tabs-pledge-tracker.xlsx)

**Pledges** has the as-of date and pledge year in **B1:B3**, yellow input columns **A:D** for 300 households in rows **6** to **305**, gray formula columns **E:M** and the summary in **O5:P15**. **Gifts** takes 1,000 gifts in rows **5** to **1004** with a Check column **D**. **How to use** lists the formulas and common mistakes. Yellow cells are for typing; gray cells hold formulas. The sheets print on US Letter. Type over the yellow sample rows with your own data.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
