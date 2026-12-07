---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-convert-weekly-every-2-weeks-and.html
title: How to Convert Weekly, Every-2-Weeks and Yearly Bills to a Monthly Amount in Excel and Google Sheets
labels: excel-formulas, small-business, formulas
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with the weekly x4 shortcut, labels typed with extra spaces and in capitals, "Biweekly", a text amount " 40", blank cells and a refund; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Convert weekly, every-2-weeks, quarterly and yearly bills to a monthly amount in Excel and Google Sheets with times per year / 12. Free template.
image_prompts: A kitchen counter in a family home with a stack of opened household bill envelopes, a paper wall calendar above it with several dates circled in pen, and a long grocery receipt held to the fridge with a magnet, morning window light, no readable text
image_alt: Opened bill envelopes on a kitchen counter below a wall calendar with circled dates
threads: Weekly bill to monthly: times 52, divided by 12. Not times 4.\nTimes 4 skips 4 weeks a year, so $150.00 of groceries a week is $650.00 a month, not $600.00.\nAcross the 11 sample bills, the shortcuts came up $88.33 a month short.
---
Convert each bill with `=ROUND(B5*D5/12,2)`, where B5 is the amount and D5 is how many times a year it comes: 52 for weekly, 26 for every 2 weeks, 4 for every 3 months. Multiplying by 4 leaves out 4 weeks a year, so $150.00 of groceries a week is $650.00 a month, not $600.00.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only INDEX, MATCH, TRIM, IFERROR, ISNUMBER, ROUND, SUM, SUMIF and COUNTIF.

![Bills list with times per year, monthly amounts, and summary totals](images/2026-12-06-team-02-convert-weekly-every-2-weeks-yearly-bills-to-monthly-amount-times-per-year-index-match-excel-google-sheets/bills-to-monthly-amount-template.png) *Bills tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **How often** tab, check the list in **A2:B10**: Weekly 52, Every 2 weeks 26, Twice a month 24, Every 4 weeks 13, Monthly 12, Every 2 months 6, Every 3 months 4, Every 6 months 2, Yearly 1. Rows 11 to 21 are free for your own schedules.
2. On the **Bills** tab, type one bill per row starting in row 5: the name in **A**, the amount you pay each time in **B**, and the schedule in **C** (pick it from the dropdown). **G** is an optional category.
3. Column **D** (Times per year) looks up the schedule: `=IF(AND(A5="",B5="",C5=""),"",IF(TRIM(C5)="","Check",IFERROR(INDEX('How often'!$B$2:$B$21,MATCH(TRIM(C5),'How often'!$A$2:$A$21,0)),"Check")))`. TRIM drops extra spaces before the lookup, and MATCH with 0 needs an exact label. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a) and [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd).
4. Column **E** (Monthly) converts the bill: `=IF(D5="","",IF(NOT(ISNUMBER(D5)),"Check how often",IF(NOT(ISNUMBER(B5)),"Check amount",ROUND(B5*D5/12,2))))`. Amount times the times per year is the yearly cost; dividing by 12 spreads it over 12 months. ROUND keeps it to the cent. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c).
5. Column **F** (Yearly) is `=IF(ISNUMBER(E5),B5*D5,"")`.
6. Read the summary in **J5:J10**: monthly total, yearly total, yearly total / 12, weekly equivalent (yearly / 52), rows showing Check, and a check that the monthly total matches yearly / 12 apart from cent rounding.
7. Type up to 8 category names in **I13:I20**. Each **J** cell adds the Monthly amounts with that category using SUMIF, and **J21** shows what is in no category above.

The sheet only converts amounts. What you pay, keep or cut is your call.

## Example

The sample data is fictional: 11 household bills on different schedules.

| Bill | Amount | How often | Times per year | Monthly |
|---|---|---|---|---|
| Rent | $1,650.00 | Monthly | 12 | $1,650.00 |
| Groceries | $150.00 | Weekly | 52 | $650.00 |
| Gas | $55.00 | Weekly | 52 | $238.33 |
| House cleaner | $120.00 | Every 2 weeks | 26 | $260.00 |
| Dog daycare | $90.00 | Twice a month | 24 | $180.00 |
| Phone | $85.00 | Monthly | 12 | $85.00 |
| Water and sewer | $96.00 | Every 3 months | 4 | $32.00 |
| Car insurance | $690.00 | Every 6 months | 2 | $115.00 |
| Streaming | $15.99 | Monthly | 12 | $15.99 |
| Warehouse club | $65.00 | Yearly | 1 | $5.42 |
| Trash pickup | $78.00 | Every 3 months | 4 | $26.00 |

The summary shows a monthly total of $3,257.74 in J5, a yearly total of $39,092.88 in J6, $3,257.74 again for yearly / 12 in J7, and $751.79 as the weekly equivalent in J8. J9 shows 0 rows with Check, and J10 shows OK.

By category: Housing $1,910.00, Food $655.42, Car $353.33, Utilities $143.00, Pets $180.00, Fun $15.99, and $0.00 not in a category.

## Troubleshooting

### The monthly total is too low
Weekly x4 and every-2-weeks x2 assume a month is exactly 4 weeks, which leaves out 4 weeks a year. In a LibreOffice copy using the shortcuts (weekly x4, every 2 weeks x2, twice a month x2, every 3 months / 3, every 6 months / 6, yearly / 12), the sample came to $3,169.41 a month, $88.33 below the $3,257.74 in J5. Groceries showed $600.00, Gas $220.00 and House cleaner $240.00. Use times per year / 12 instead.

### "Biweekly" shows Check
Biweekly is left off the **How often** list on purpose. People use it for both every 2 weeks (26 a year) and twice a month (24 a year). Pick the one that matches your calendar. In a LibreOffice copy, "Biweekly" gave Check in D and "Check how often" in E.

### A schedule with extra spaces or capitals
TRIM removes the extra spaces, so " every 2 weeks " still found 26 in a LibreOffice copy, and "WEEKLY" found 52. Microsoft's MATCH help says MATCH does not tell upper and lower case apart. Any label that is not on the list, such as a typo, shows Check.

### An amount shows Check amount
The amount is text, not a number. In a LibreOffice copy, " 40" with a leading space (the kind you get pasting from a bank site) showed Check amount and left F blank, while a plain `=B18*4` used it and returned 160. Retype the amount as a number. A blank amount also shows Check amount.

### You pay on a schedule that is not listed
Type the label in an empty row of **How often** (A11:A21) with its times per year in B, for example every 8 weeks at 6.5. It then shows up in the dropdown and the lookup.

## Template

[Download the .xlsx](templates/tidy-tabs-bills-to-monthly-amount.xlsx)

**Bills** has room for 100 bills in rows **5** to **104**: yellow input cells in A:C and G, and Times per year, Monthly and Yearly in **D:F**. The summary is in **I4:J10** and the category table in **I12:J21**. **How often** holds the schedule labels and times per year in **A2:B21**, with notes in **D1:D3**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the sample rows on Bills, then type your own list.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
