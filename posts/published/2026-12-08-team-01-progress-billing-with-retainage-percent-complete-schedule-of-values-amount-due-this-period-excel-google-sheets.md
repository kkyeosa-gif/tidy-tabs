---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-bill-progress-payments-with.html
title: How to Bill Progress Payments With Retainage in Excel and Google Sheets
labels: excel-formulas, small-business, invoicing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with a first pay app, a percent typed as 40 instead of 40%, a percent lower than last time, a change order line, retainage at 0% and 5%, percents and values typed as text, all lines at 100%, 40 full rows, both traps and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Bill progress payments with retainage in Excel and Google Sheets from percent complete, and get the amount due without billing twice. Free template.
image_prompts: A residential remodel job site table made from a sheet of plywood on two sawhorses, with a rolled set of blueprints held open by a tape measure, a clipboard with a printed billing form beside a contractor's pencil, and a half-installed kitchen cabinet run in the background, daylight from a window, no people, all writing blurred and unreadable, no logos
image_alt: Rolled blueprints, a tape measure and a billing clipboard on a plywood job site table
threads: Pay app came out $988.00 short. Retainage got held twice.\nSubtract the payments you actually received, not what you billed last time.\nIn the sample, a $48,500.00 job at 44.76% complete with 10% retainage comes to $10,647.00 due.
---
Bill each line from its percent complete to date with `=ROUND(B6*D6,2)`, hold retainage on the whole completed-to-date total with `=ROUND(L8*$B$1,2)`, and subtract the payments you already received, not what you billed last time. In the sample, a $48,500.00 kitchen remodel at 44.76% complete with 10% retainage comes to $10,647.00 due on this pay app.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only ROUND, SUM, SUMPRODUCT, IF, AND, OR, NOT, N and ISNUMBER.

![Pay app tab with eight schedule of values lines, 10% retainage and $10,647.00 due](images/2026-12-08-team-01-progress-billing-with-retainage-percent-complete-schedule-of-values-amount-due-this-period-excel-google-sheets/progress-billing-retainage-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Pay app** tab, type your retainage percent in **B1**, such as 10% or 5%. The percent comes from your contract; the sheet only does the math.
2. Type the pay app number in **B2** and, in **B3**, the payments the owner has already made on earlier pay apps. Use what you received, not what you billed.
3. Type one row per line of your schedule of values starting in row 6: **A** Item, **B** Scheduled value, **C** % complete last app, **D** % complete to date.
4. Type percents with the percent sign, such as 40%. Percent complete is cumulative: the share of the line done so far, not this month's share.
5. Column **E** (Previous completed) is `=ROUND(B6*N(C6),2)` and column **F** (Completed to date) is `=ROUND(B6*N(D6),2)`, each wrapped in `IF(NOT(ISNUMBER(B6)),"",...)` so blank rows stay blank. N turns a blank percent into 0. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c) or [Google's ROUND help](https://support.google.com/docs/answer/3093440).
6. Column **G** (This period) is `=F6-E6`, the work done since the last pay app. Column **H** (Balance to finish) is `=B6-F6`.
7. In the summary, **L8** adds up completed to date and **L12** holds retainage on that whole total with `=ROUND(L8*$B$1,2)`.
8. **L13** is earned less retainage, `=L8-L12`. **L14** repeats B3, and **L15** is the amount due, `=L13-L14`.
9. Read **L17** for OK. It checks that this period equals completed to date minus previous completed, that completed plus balance equals the contract, and that no row in column **I** shows Check.
10. Compare **L19** (previous completed less retainage) with B3. They match when every earlier pay app was paid in full at the same retainage percent.

For a change order, add a new line with its own scheduled value. For the first pay app, leave % complete last app at 0 and type 0 in B3.

## Example

The sample data is fictional: a $48,500.00 kitchen remodel on 8 lines, 10% retainage, pay app 2. Pay app 1 billed $9,880.00 of work, and the owner paid $8,892.00 after retainage.

| Item | Scheduled value | Last app | To date | Previous completed | Completed to date | This period |
|---|---|---|---|---|---|---|
| Demolition | $3,200.00 | 100% | 100% | $3,200.00 | $3,200.00 | $0.00 |
| Rough plumbing | $5,800.00 | 60% | 100% | $3,480.00 | $5,800.00 | $2,320.00 |
| Electrical | $6,400.00 | 50% | 90% | $3,200.00 | $5,760.00 | $2,560.00 |
| Cabinets | $14,500.00 | 0% | 40% | $0.00 | $5,800.00 | $5,800.00 |
| Countertops | $7,900.00 | 0% | 0% | $0.00 | $0.00 | $0.00 |
| Flooring | $4,600.00 | 0% | 25% | $0.00 | $1,150.00 | $1,150.00 |
| Paint and trim | $2,600.00 | 0% | 0% | $0.00 | $0.00 | $0.00 |
| Cleanup and punch list | $3,500.00 | 0% | 0% | $0.00 | $0.00 | $0.00 |

The summary on the right:

| Cell | Line | Value |
|---|---|---|
| L6 | Total contract | $48,500.00 |
| L7 | Previous completed | $9,880.00 |
| L8 | Completed to date | $21,710.00 |
| L9 | % complete | 44.76% |
| L10 | This period | $11,830.00 |
| L11 | Balance to finish | $26,790.00 |
| L12 | Retainage to date | $2,171.00 |
| L13 | Earned less retainage | $19,539.00 |
| L14 | Less previous payments | $8,892.00 |
| L15 | Amount due this pay app | $10,647.00 |

L17 shows OK, and L19 shows $8,892.00, the same as B3.

## Troubleshooting

### The amount due is lower than it should be
You subtracted last month's gross billing instead of the payments received. In a LibreOffice copy with `=L13-L7`, the amount due was $9,659.00, $988.00 short, because last month's retainage was held back twice. Type what the owner paid in B3 and keep `=L13-L14` in L15.

### The amount due is almost double
Percent complete to date times the scheduled value was billed as this month's work. In a LibreOffice copy that did this, the bill after retainage was $19,539.00 instead of $10,647.00, so the $8,892.00 already paid was billed again. Bill this period as completed to date minus previous completed, which is column G.

### Completed to date jumps to hundreds of thousands
A percent was typed as 40 instead of 40%. In a LibreOffice copy with Cabinets at 40, I9 showed "Check: over 100% (type 40%, not 40)", L8 jumped to $595,910.00 and L17 showed Check. Retype the percent with the % sign.

### This period is negative on one line
The percent to date is lower than last time. In a copy with Electrical down from 50% to 40%, I8 showed "Check: lower than last app", G8 was -$640.00 and the amount due fell to $7,767.00. Fix the percent, or deal with the reduction the way your contract says.

### A row shows Check scheduled value or Check: percent must be a number
The value or percent was typed as text, such as "7,900" or "25%" stored as text. A text scheduled value leaves the row blank; a text percent is counted as 0. Retype it as a number.

## Template

[Download the .xlsx](templates/tidy-tabs-progress-billing-retainage.xlsx)

**Pay app** has the inputs in yellow cells **B1:B3**, your schedule of values in rows **6** to **45** (columns A:D), the formulas and Check in **E:I** and the summary in **K5:L19**. It prints landscape on US Letter. **How to use** explains each column and the two traps.

Delete the yellow sample rows and type your own schedule of values. The retainage percent, when it drops and when it is released come from your contract. The sheet shows the amount held and gives no legal advice.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
