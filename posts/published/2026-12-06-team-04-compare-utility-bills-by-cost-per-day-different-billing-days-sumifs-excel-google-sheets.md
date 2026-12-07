---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-compare-utility-bills-by-cost.html
title: How to Compare Utility Bills by Cost per Day in Excel and Google Sheets
labels: excel-formulas, small-business, formulas
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with two single bills on Compare, end - start + 1 days, a service with no bills, a gas period, end on or before start, a text amount, a gap, overlapping bills and a typed Days on bill; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Compare utility bills by cost per day in Excel and Google Sheets so different billing period lengths don't skew the change. Free tracker template.
image_prompts: An outdoor electric meter on the vinyl siding of a suburban house, with a clipboard holding two printed utility bills of different lengths and a pencil resting on a ledge just below it, late afternoon autumn light, meter digits and bill text blurred and unreadable
image_alt: Clipboard of two utility bills held below an outdoor electric meter on house siding
threads: Electric bill up 11.8%. Great.\nExcept it covered 34 days instead of 28, and per day it went down 7.9%, $3.90 against $4.24.\nDivide by end read minus start read, =C5-B5, and skip the +1: the end read day starts the next bill.
---
Divide each bill by the days it covers with `=D5/F5`, where F5 is `=C5-B5`, the end read date minus the start read date printed on the bill. Do not add 1, because the end read day starts the next bill. In the sample, the latest electric bill was 11.8% higher in dollars but 7.9% lower per day, $3.90 against $4.24, because it covered 34 days instead of 28.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only SUMIFS, COUNTIFS, IF, OR, AND, NOT and ISNUMBER.

![Electric and gas bills listed with read dates, days, cost per day and change vs previous bill](images/2026-12-06-team-04-compare-utility-bills-by-cost-per-day-different-billing-days-sumifs-excel-google-sheets/utility-bills-cost-per-day-template.png) *Bills tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Bills** tab, type one bill per row starting in row 5: **A** Service, **B** Start read date, **C** End read date, **D** Amount. Use the read dates printed on your bill, not the statement or due date.
2. Optional: type usage (kWh, therms, gallons) in **E**, and the bill's own day count in **I** (Days on bill).
3. Column **F** (Days) holds `=IF(OR(NOT(ISNUMBER(B5)),NOT(ISNUMBER(C5))),"",C5-B5)`. Back-to-back bills share a read date: one ends 10/13/2026 and the next starts 10/13/2026. End minus start counts that day on one bill only.
4. Column **G** (Cost per day) divides the amount by the days, `D5/F5`, and stays blank when the dates are missing or the end is not after the start. Column **H** does the same for usage.
5. Columns **K** and **L** compare each bill with the previous one, which is the bill for the same service that ends on this bill's start date. K is dollars, `=D5/SUMIFS($D$5:$D$204,$A$5:$A$204,A5,$C$5:$C$204,B5)-1` inside a guard, and L is cost per day. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
6. Read column **J** (Check) for problems with dates, amounts or missing bills.
7. On the **Compare** tab, type the service in **B1** exactly as on Bills. Type two date ranges in **B5:C6** (From and To), such as this fall and last fall.
8. A bill counts in a range when its start and end read dates are both inside From and To. **F5** adds the amounts: `=SUMIFS(Bills!$D$5:$D$204,Bills!$A$5:$A$204,$B$1,Bills!$B$5:$B$204,">="&B5,Bills!$C$5:$C$204,"<="&C5)`. **E5** is the same SUMIFS over the Days column, and **G5** is `=IF(E5>0,F5/E5,"")`. See [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
9. Read row 7: **F7** is the change in dollars and **G7** the change per day. **E7** shows how many more or fewer days this period covers.

Adding the dollars and the days first, then dividing, gives every day the same weight. It is not an average of each bill's per-day rate.

## Example

The sample data is fictional: a home office with 15 electric bills from 08/13/2025 to 11/16/2026 and 2 gas bills. Here are the three fall electric bills of each year.

| Start read | End read | Amount | Days | Cost per day |
|---|---|---|---|---|
| 08/13/2025 | 09/16/2025 | $176.80 | 34 | $5.20 |
| 09/16/2025 | 10/14/2025 | $112.00 | 28 | $4.00 |
| 10/14/2025 | 11/12/2025 | $116.00 | 29 | $4.00 |
| 08/14/2026 | 09/15/2026 | $171.20 | 32 | $5.35 |
| 09/15/2026 | 10/13/2026 | $118.60 | 28 | $4.24 |
| 10/13/2026 | 11/16/2026 | $132.60 | 34 | $3.90 |

The last bill shows +11.8% in K and -7.9% in L. It is bigger in dollars only because it covers 6 more days.

On **Compare**, with Electric from 08/01/2026 to 11/30/2026 against 08/01/2025 to 11/30/2025:

| Period | Bills | Days | Amount | Cost per day |
|---|---|---|---|---|
| This period | 3 | 94 | $422.40 | $4.4936 |
| Same period last year | 3 | 91 | $404.80 | $4.4484 |
| Change | | +3 | +4.3% | +1.0% |

This fall looks 4.3% more expensive, but per day it is up only 1.0%, because it covers 3 more days.

## Troubleshooting

### Three bills add up to more days than the calendar
The days formula adds 1. In a LibreOffice copy, `end - start + 1` over the three 2026 fall bills gave 97 days, while 11/16/2026 minus 08/14/2026 is 94. The shared read day was counted twice, and the latest bill dropped to $3.79 a day. Use `=C5-B5` with no +1.

### The Compare tab shows blank instead of a number
No bill of that service falls fully inside the range. In a copy with B1 set to Water (no water bills), Bills, Days and Amount showed 0 and the rest stayed blank, with no #DIV/0! error. Check the spelling in B1, and widen From and To so both read dates fit inside.

### Check says Overlaps or Gap before this bill
Two bills of one service share days, or a bill starts after the last one ended. In a copy, Trash bills for 09/01 to 10/01 and 09/20 to 10/20 both showed "Overlaps another Trash bill". Retype the read dates from the bills; a gap means a bill is missing from the list.

### Check says End must be after start, Check amount, or Bill says 35 days
The end read date is the same as or before the start, the amount was typed as text such as "$60", or Days on bill (I) differs from F. In a copy with 35 typed on the latest electric bill, J showed "Bill says 35 days" because F is 34.

This sheet only divides by days. It says nothing about rates, providers, weather or how to use less. To estimate what one appliance costs to run, see [how to calculate the electricity cost of each batch](https://tidytabs.blogspot.com/2026/11/how-to-calculate-electricity-cost-of.html).

## Template

[Download the .xlsx](templates/tidy-tabs-utility-cost-per-day.xlsx)

**Bills** has yellow input columns A:E and I for rows **5** to **204**, with Days, Cost per day, Usage per day, Check, Dollars vs previous bill and Per day vs previous bill in **F:H** and **J:L**. **Compare** has the service in **B1**, two date ranges in **B5:C6**, the totals and cost per day in **D5:H6**, and the change in row **7**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the sample rows on Bills, then type your own bills.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
