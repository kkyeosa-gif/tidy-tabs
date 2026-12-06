---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-make-daily-prep-list-from-par.html
title: How to Make a Daily Prep List From Par Levels by Day of the Week in Excel and Google Sheets
labels: excel-formulas, inventory, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template dated Sat 12/05/2026, copies dated Mon 12/07/2026 and Wed 12/02/2026, and a copy with the item typed as "Brisket " (trailing space), all compared with expected values, 0 mismatches and 0 error values. Not opened in Excel or Google Sheets.
search_description: Make a daily prep list from par levels by weekday in Excel and Google Sheets: par minus on hand, rounded up to full batches. Free template.
image_prompts: Inside a food truck kitchen before service, stainless steel counter with stacked hotel pans of pulled pork and coleslaw, a row of empty deli containers waiting to be filled, and a clipboard hanging on a hook out of focus, morning light through the service window, no readable text
image_alt: Food truck counter with hotel pans of pulled pork and empty deli containers
threads: Round prep up to whole batches: =ROUNDUP(D5/E5,0).\n105 portions short at 40 per batch is 3 batches, not 2.625.\nToday's par comes from INDEX/MATCH on the weekday, so change the date and the list follows.
---
Look up today's par for each item with `=INDEX(Pars!$D$2:$J$21,MATCH(A5,Pars!$A$2:$A$21,0),MATCH($B$2,Pars!$D$1:$J$1,0))`, subtract what is on hand with `=MAX(0,B5-C5)`, and round up to whole batches with `=ROUNDUP(D5/E5,0)`. On a Saturday with a 140-portion par for pulled pork, 35 portions on hand and 40 per batch, that is 3 batches, not 2.625.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there for Sat 12/05/2026, plus copies dated Mon 12/07/2026 and Wed 12/02/2026 and a copy with a trailing space after an item name. Excel and Google Sheets were not opened for this post. The formulas use INDEX, MATCH, ROUNDUP, WEEKDAY and CHOOSE, with no newer functions such as XLOOKUP.

![Saturday prep sheet listing par, on hand, batches to make, and status per menu item](images/2026-12-05-team-03-daily-prep-list-from-par-levels-by-weekday-round-up-to-batch-size-index-match-roundup-excel-google-sheets/daily-prep-list-par-levels-batches-template.png) *Prep List tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets. Yellow cells are for typing; gray cells hold formulas.

1. On the **Pars** tab, type one item per row in rows 2 to 21: item in **A**, unit in **B**, batch yield (how many one batch makes) in **C**.
2. Type a par for each day in **D:J**. Keep the headers in **D1:J1** exactly Mon, Tue, Wed, Thu, Fri, Sat, Sun. Leave a closed day blank or 0.
3. On the **Prep List** tab, type the service date in **B1**, such as 12/05/2026.
4. **B2** turns the date into a day name: `=IF(ISNUMBER(B1),CHOOSE(WEEKDAY(B1,2),"Mon","Tue","Wed","Thu","Fri","Sat","Sun"),"")`. `WEEKDAY(B1,2)` returns 1 for Monday through 7 for Sunday, and CHOOSE picks the matching header. `TEXT(B1,"ddd")` also gave "Sat" in LibreOffice's English setup, but its result depends on the language setting, so the template skips it.
5. Pick items in **A5:A24** from the dropdown, which lists Pars!A2:A21.
6. Column **B** finds today's par: `=IF(A5="","",IFERROR(INDEX(Pars!$D$2:$J$21,MATCH(A5,Pars!$A$2:$A$21,0),MATCH($B$2,Pars!$D$1:$J$1,0))+0,"Check"))`. The first MATCH finds the item's row, the second finds the day's column, and `+0` turns a blank par into 0. See [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd) and [Google's MATCH help](https://support.google.com/docs/answer/3093378).
7. Count what you have and type it in **C** (On hand). A real 0 is a count; blank means not counted yet.
8. Column **D** (Short) is `=IF(OR(A5="",NOT(ISNUMBER(B5)),NOT(ISNUMBER(C5))),"",MAX(0,B5-C5))`. MAX keeps an overstocked item at 0 instead of a negative number.
9. Column **E** pulls the batch yield from Pars column C with the same item MATCH.
10. Column **F** (Batches to make) is `=IF(OR(D5="",NOT(ISNUMBER(E5))),"",ROUNDUP(D5/E5,0))`. ROUNDUP with 0 digits always goes to the next whole number. See [Microsoft's ROUNDUP help](https://support.microsoft.com/en-us/office/roundup-function-f8bc9b23-e795-47db-8703-db171d0c42a7).
11. Column **G** (On hand after prep) is `=IF(F5="","",C5+F5*E5)`, so you can see the extra a full batch leaves.
12. Read **H** (Status): Prep, Enough, Count on hand, Not on today's menu, or Check item or date.
13. Read the summary in **J4:K7**: **K5** items to prep, **K6** items still to count, **K7** items to check.

## Example

The sample data is fictional: a BBQ food truck closed on Mondays, prepping for Saturday 12/05/2026.

| Item | Par today | On hand | Short | Batch yield | Batches | After prep | Status |
|---|---|---|---|---|---|---|---|
| Pulled pork | 140 | 35 | 105 | 40 | 3 | 155 | Prep |
| Brisket | 72 | 80 | 0 | 24 | 0 | 80 | Enough |
| Mac and cheese | 100 | 28 | 72 | 30 | 3 | 118 | Prep |
| Coleslaw | 90 | 40 | 50 | 50 | 1 | 90 | Prep |
| Cornbread | 110 | (blank) | | 36 | | | Count on hand |
| Smoked wings | 60 | 0 | 60 | 20 | 3 | 60 | Prep |
| Sweet tea | 150 | 30 | 120 | 48 | 3 | 174 | Prep |
| Banana pudding | 48 | 48 | 0 | 24 | 0 | 48 | Enough |

K5 shows 5 items to prep, K6 shows 1 item to count, and K7 shows 0.

Change B1 and the same rows follow the new day. In the LibreOffice copy dated Wed 12/02/2026, pulled pork had a par of 60 and needed 1 batch (75 after prep), mac and cheese and sweet tea needed 1 batch each, and smoked wings, with a Wednesday par of 0, showed "Not on today's menu". K5 dropped to 3.

## Troubleshooting

### Short shows a negative number
A plain `=B6-C6` gave -8 for brisket in LibreOffice (par 72, 80 on hand). Wrap it in MAX, `=MAX(0,B6-C6)`, so anything at or over par reads 0 and Enough.

### Batches show 2.625
`=D5/E5` divides 105 short by a 40-portion batch and leaves a fraction. Use `=ROUNDUP(D5/E5,0)` to get 3. ROUND would give 3 here but 2 for 2.4, which leaves you under par.

### Check item or date
In a LibreOffice copy with the item typed as "Brisket " (trailing space), MATCH found no exact match, B and E showed Check, and K7 counted 1. Delete the space or pick the item from the dropdown. The How to use tab notes that the same status appears when B1 is not a real date, since B2 then has no day to match.

### Count on hand instead of a batch count
On hand is blank, as for the cornbread in the sample. The sheet waits for a number rather than guessing. Type the count; type 0 if there is none, and the batches fill in.

### Every row says Not on today's menu
Today's par is 0 or blank for every item. In the copy dated Mon 12/07/2026, B2 showed Mon, all 8 items had a par of 0, and K5 was 0, because the sample truck is closed Mondays. If you are open that day, fill in the Mon column on Pars.

## Template

[Download the .xlsx](templates/tidy-tabs-daily-prep-list-par.xlsx)

**Prep List** has the date in B1, the day in B2, 20 item rows (A5:A24) with Par today, On hand, Short, Batch yield, Batches to make, On hand after prep and Status, and the summary in J4:K7. **Pars** holds 20 items with unit, batch yield and a par for each weekday. **How to use** explains each column. Prints on US Letter in portrait.

Par levels and batch sizes are your kitchen's call. The sheet only does the math. Replace the Pars rows and On hand with your own numbers.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
