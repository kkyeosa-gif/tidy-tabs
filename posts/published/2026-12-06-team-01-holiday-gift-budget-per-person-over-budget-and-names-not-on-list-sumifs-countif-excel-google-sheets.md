---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-holiday-gift-budget-for.html
title: How to Track a Holiday Gift Budget for Each Person in Excel and Google Sheets
labels: excel-formulas, small-business, formulas
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template as shipped plus scratch copies with the "Grandma " name fixed, a person with no budget, a budget with no gifts, a cost typed as text, a return as a negative cost, a blank status, a row with no person and 200 random gift rows; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Track a holiday gift budget for each person in Excel and Google Sheets: planned, bought and left per person, and who is over. Free gift list template.
image_prompts: A living room floor in December with a small pile of wrapped presents tied with ribbon, a roll of wrapping paper with scissors, and a few loose store receipts tucked under a handwritten gift list on a clipboard, warm lamp and string-light glow, no readable text
image_alt: Wrapped holiday presents beside a roll of wrapping paper, scissors, and loose receipts
threads: $50.03 left on the whole gift list, and two people are still over budget.\nOne grand total nets the under against the over: Dad is $21.00 over, Jake $38.98.\nTotal each person with SUMIFS, then =MAX(0,C5-B5) shows who is over and by how much.
---
List each person's budget once, total their gifts with `=SUMIFS(Gifts!$D$5:$D$204,Gifts!$A$5:$A$204,A5)` and show how far over they are with `=MAX(0,C5-B5)`. In the sample, Dad is $21.00 over and Jake $38.98 over even though the whole list still shows $50.03 left once every gift name matches.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only SUMIFS, COUNTIF, SUMPRODUCT, MAX, SUM, TRIM, TEXT, ISNUMBER, IF, AND, OR and ROUND.

![People tab listing budgets, planned and bought totals, and two people over budget](images/2026-12-06-team-01-holiday-gift-budget-per-person-over-budget-and-names-not-on-list-sumifs-countif-excel-google-sheets/holiday-gift-budget-per-person-template.png) *People tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **People** tab, type each person or group you shop for in **A5:A34** and their budget in **B5:B34**.
2. On the **Gifts** tab, add one row per gift in rows **5** to **204**: Person in **A** (a dropdown from the People list), Gift in **B**, Store or link in **C**, Cost in **D** and Status in **E** (Idea, Bought, Wrapped or Given).
3. **People C5** (Planned) adds every gift for that person, ideas included: `=IF(A5="","",SUMIFS(Gifts!$D$5:$D$204,Gifts!$A$5:$A$204,A5))`. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b).
4. **D5** (Bought or wrapped) is the same SUMIFS with one more pair, `Gifts!$E$5:$E$204,"<>Idea"`, so it adds everything that is no longer just an idea.
5. **E5** (Left) is `B5-C5`. **F5** (Over) is `MAX(0,C5-B5)`, so a person under budget shows 0 instead of a negative number.
6. **G5** (Status) shows "Over by $21.00" style text, OK, or No budget when B is blank.
7. Read the summary in **J5:J13**: total budget, total planned, Left overall (**J7**), people over budget (**J8**) and total over (**J9**).
8. Check **J11** and **J13**. J11 counts gift rows whose person is not on the People tab: `=SUMPRODUCT((TRIM(Gifts!$A$5:$A$204)<>"")*(COUNTIF($A$5:$A$34,Gifts!$A$5:$A$204)=0))`. J13 compares all gift costs (**J12**) with total planned and shows OK or how much is not counted. See [Microsoft's COUNTIF help](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34).
9. On the **Gifts** tab, read column **F** (Check). It flags a name not on People, a missing person, a cost that is not a number and a blank status.

## Example

The sample data is fictional: a family list of 9 people and groups, 17 gifts and $720.00 of budgets. This is the People tab as the file opens.

| Person | Budget | Planned | Bought or wrapped | Left | Over | Status |
|---|---|---|---|---|---|---|
| Mom | $150.00 | $131.00 | $102.00 | $19.00 | $0.00 | OK |
| Dad | $120.00 | $141.00 | $103.00 | -$21.00 | $21.00 | Over by $21.00 |
| Jake | $100.00 | $138.98 | $123.99 | -$38.98 | $38.98 | Over by $38.98 |
| Lily | $100.00 | $84.99 | $84.99 | $15.01 | $0.00 | OK |
| Grandma | $75.00 | $32.00 | $32.00 | $43.00 | $0.00 | OK |
| Aunt Rosa | $50.00 | $26.00 | $26.00 | $24.00 | $0.00 | OK |
| Office exchange | $25.00 | $22.00 | $22.00 | $3.00 | $0.00 | OK |
| Teachers | $60.00 | $36.00 | $0.00 | $24.00 | $0.00 | OK |
| Neighbors | $40.00 | $30.00 | $30.00 | $10.00 | $0.00 | OK |

The file ships with one mistake on purpose. The Slippers row on Gifts (row 17) says "Grandma " with a space at the end, so its $28.00 is in no one's total. That is why the file opens with $641.97 planned and $78.03 left overall in J7, while all gift costs in J12 add to $669.97. J11 shows 1, J13 shows "Check: $28.00 not counted", and Gifts F17 says "Not on People: check spelling and spaces".

Pick Grandma from the dropdown in Gifts A17. In the LibreOffice copy with that fix, Grandma's Planned went from $32.00 to $60.00 (Left $15.00), J6 became $669.97, J7 became $50.03, J11 became 0 and J13 showed OK. Dad and Jake are still over, $59.98 together, with J8 showing 2.

## Troubleshooting

### The total says money is left, but someone is over
One overall total nets the people under budget against the people over. In a LibreOffice copy, `=SUM(B5:B34)-SUM(Gifts!D5:D204)` gave $50.03 left while column F added to $59.98 over. Read column F or J8:J9, not only J7. For the same idea on a business budget, see [how to create a budget vs actual template](https://tidytabs.blogspot.com/2026/10/how-to-create-budget-vs-actual-template.html).

### A gift is missing from a person's total
The name on Gifts does not match People exactly. In LibreOffice, SUMIFS left out the $28.00 "Grandma " row because of the trailing space, while the lower case "jake" on the Paperback row was counted for Jake. Gifts F shows "Not on People: check spelling and spaces"; pick the name from the dropdown instead of typing it. A row with a gift but no person shows "Pick a person" and is not in J11, but J13 still shows the amount not counted.

### Check cost: type a number
The cost was typed as text, such as $25 in a text cell. In a LibreOffice copy, that row was flagged and not added (Lily stayed at $84.99). Retype the cost as a plain number. A return can go in as a negative cost.

### Bought or wrapped includes a gift with no status
The `"<>Idea"` rule counts every status that is not Idea, and a blank status is not Idea. Gifts F shows "Pick a status" on that row. Pick Idea, Bought, Wrapped or Given.

### Left and Over are blank and Status says No budget
Budget in column B is blank or not a number. Planned still adds that person's gifts. Type a budget, even 0, to get Left, Over and the status.

## Template

[Download the .xlsx](templates/tidy-tabs-holiday-gift-budget.xlsx)

**People** holds up to 30 people in rows **5** to **34** with Budget (yellow), Planned, Bought or wrapped, Left, Over and Status, plus the summary in **I4:J13**. **Gifts** holds up to 200 gifts in rows **5** to **204** with a Person dropdown, a Status dropdown and the Check column in **F**. **How to use** explains each column and the "Grandma " example. Yellow cells are for typing; gray cells hold formulas. The People tab prints on US Letter, landscape.

Delete the sample rows on both tabs, then type your own list.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
