---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-build-accounts-payable-aging.html
title: How to Build an Accounts Payable Aging Report in Excel and Google Sheets
labels: vendors, cash-flow, bookkeeping
tested_in: Steps from Microsoft/Google help pages; not hands-on tested.
image_prompts: A small desk with a stack of vendor invoices and bills fanned out, a red "PAST DUE" rubber stamp resting on top, and a calculator beside the pile. No readable text or screens.
image_alt: Stack of unpaid vendor bills with a past-due stamp and calculator on a desk
search_description: Build an accounts payable aging report in Excel or Google Sheets with SUMIFS and IF formulas that sort what you owe vendors into Current, 1-30, 31-60, 61-90, and 90+ day buckets.
threads: Ever lose track of which vendor bills are actually overdue versus just due soon?\nAn AP aging report fixes that in one sheet: due date, balance owed, and a formula that drops each bill into Current, 1-30, 31-60, 61-90, or 90+ days late.\nTakes one SUMIFS summary to see your real cash crunch.
---

An accounts payable aging report sorts the bills you owe into buckets by how overdue they are, using one formula: `=IF(Balance<=0,"Paid",IF(TODAY()-DueDate<=0,"Current",IF(TODAY()-DueDate<=30,"1-30 Days",IF(TODAY()-DueDate<=60,"31-60 Days",IF(TODAY()-DueDate<=90,"61-90 Days","90+ Days")))))`. A summary table with SUMIFS then shows how much you owe in each bucket.

> Works in: Microsoft Excel (365, 2021, 2019) and Google Sheets. Steps use standard IF and SUMIFS formulas that work the same in both apps.

![Spreadsheet example with columns Vendor, Bill Date, Due Date, Amount](images/2026-12-03-zauto-02-how-to-build-an-accounts-payable-aging-r/how-to-build-an-accounts-payable-aging-report-in-e-example.png) *The example from this post laid out in a spreadsheet. Rendered with LibreOffice Calc.*

## Steps

1. List every open vendor bill in one sheet with columns for **Vendor**, **Bill Date**, **Due Date**, **Amount**, and **Amount Paid**.
2. Add a **Balance Due** column that subtracts Amount Paid from Amount.
3. Add a **Days Overdue** column that subtracts Due Date from today's date.
4. Add an **Aging Bucket** column with the nested IF formula from above.
5. Build a small summary table listing the five buckets, then total each one with SUMIFS.
6. Sort or filter the main list by Aging Bucket to see which vendors need payment first.

### In Excel

1. Select the header row and click **Home > Format as Table** to make the range easy to filter and sort.
2. Use `=TODAY()` for the current date so Days Overdue updates automatically every time you open the file.
3. If you have more than five buckets or prefer one formula instead of nested IFs, use the IFS function.

### In Google Sheets

1. Select the data range and click **Data > Create a filter** so you can filter the list by vendor or bucket.
2. Use `=TODAY()` the same way as in Excel; it recalculates each time the sheet opens.
3. For the summary table, SUMIFS works exactly as it does in Excel.

## Example

Sample vendor bills (fictional data) as of 12/02/2026:

| Vendor | Bill Date | Due Date | Amount | Paid | Balance Due | Days Overdue | Aging Bucket |
|---|---|---|---|---|---|---|---|
| Northside Packaging | 10/15/2026 | 11/14/2026 | $420.00 | $0.00 | $420.00 | 18 | 1-30 Days |
| Maple Street Printing | 09/20/2026 | 10/20/2026 | $185.00 | $0.00 | $185.00 | 43 | 31-60 Days |
| Riverbend Supply Co. | 11/22/2026 | 12/22/2026 | $960.00 | $0.00 | $960.00 | -20 | Current |
| Clearwater Labels | 08/01/2026 | 08/31/2026 | $75.00 | $75.00 | $0.00 | 93 | Paid |
| Granite Hill Fabric | 07/05/2026 | 08/04/2026 | $1,240.00 | $500.00 | $740.00 | 120 | 90+ Days |

Summary table:

| Aging Bucket | Total Owed |
|---|---|
| Current | $960.00 |
| 1-30 Days | $420.00 |
| 31-60 Days | $185.00 |
| 61-90 Days | $0.00 |
| 90+ Days | $740.00 |

## Troubleshooting

### Every bill shows "Current" even though some are overdue
Check that Due Date is stored as an actual date, not text. A date typed as text won't subtract correctly from `TODAY()`.

### Paid bills still show up in a bucket
Add a check for Balance Due equal to zero or less at the start of the formula so fully paid bills return "Paid" instead of falling into a date bucket.

### Days Overdue shows a negative number
That's normal for bills not due yet. A negative result means the bill is still current; the Aging Bucket formula should catch this with the `<=0` condition for "Current".

### SUMIFS summary totals don't match the detail list
Make sure the Aging Bucket text in your summary table matches the detail list exactly, including capitalization and spacing. SUMIFS criteria must match the cell text exactly to count it.

### The report changes every time you reopen the file
That's expected since Days Overdue depends on `TODAY()`. If you need a fixed snapshot for a specific date, copy the data and paste it as values elsewhere before the date changes.

## Copy-paste setup

Use these headers across the top row of your bill list:

```
