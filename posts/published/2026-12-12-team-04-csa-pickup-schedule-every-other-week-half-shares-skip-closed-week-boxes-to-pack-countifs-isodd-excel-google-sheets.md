---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-schedule-csa-pickups-with-every.html
title: How to Schedule CSA Pickups With Every-Other-Week Half Shares in Excel and Google Sheets
labels: excel-formulas, small-business, scheduling, dates
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus edge-case copies (last date off the pickup weekday, a closed date that is not a pickup day, a closed date typed as text, a member starting after the last pickup, a Half share starting on the closed week and on a Saturday, a Half share with no group, a Full share with a group, a name typed twice in different case, a "Quarter" share, a 35-week season, a blank first date), 2 trap copies (A/B by ISODD(WEEKNUM(date)) and a half share as 0.5 box) and 200 random workbooks checked against a Python date-by-date model; 353,736 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Schedule CSA pickups with every-other-week half shares in Excel and Google Sheets: skip closed weeks, alternate A and B, count boxes. Free template.
image_prompts: A folding table under a canopy tent at a small American farm, stacked waxed cardboard produce boxes filled with lettuce, carrots and tomatoes, a clipboard with a paper pickup sheet, green fields behind, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Farm pickup table under a tent with stacked produce boxes and a clipboard
threads: One closed week and ISODD(WEEKNUM(date)) flips your half-share groups.\nIn the sample, group A went 4 weeks without a box.\nNumber only the open weeks with COUNT($D$4:D4)+1 and use ISODD on that number: 21 pickups, 11 for A and 10 for B.
---
List each pickup date as first date + 7 x (week - 1), skip your closed dates, number only the open weeks with a running count, and give half shares group A on odd pickup numbers and group B on even ones with `=IF(D5="","",IF(ISODD(D5),"A","B"))`. Then `COUNTIFS` by share type, group and member start date gives the boxes to pack each week: in the sample, Thursdays from 06/03/2027 to 10/28/2027 with 07/01/2027 closed give 21 pickups, 11 for group A and 10 for group B, and 174 boxes for the season.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, edge-case copies, trap copies and 200 random workbooks were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Weeks tab with pickup dates, a closed week, A and B groups and box counts](images/2026-12-12-team-04-csa-pickup-schedule-every-other-week-half-shares-skip-closed-week-boxes-to-pack-countifs-isodd-excel-google-sheets/csa-pickup-schedule-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Setup** tab, type the first pickup date in **B1** and the last pickup date in **B2**. **B3** shows the pickup day with `=IF(ISNUMBER(B1),TEXT(B1,"dddd"),"")`.
2. Type closed dates (a holiday week) in **A6:A15**. Column **B** flags text or a date that is not a pickup day.
3. Type the default prices in **B17** (Full share) and **B18** (Half share). **B20** is the Setup check and should say OK.
4. On the **Members** tab, type one row per share from row **5**: **A** Name, **B** Share (Full or Half), **C** Group (A or B, Half shares only), **D** Starts on (blank means the first pickup) and **E** Price (blank uses the Setup default).
5. On the **Weeks** tab, column **B** lists the dates: `=IF(Setup!$B$1+7*(A5-1)>Setup!$B$2,"",Setup!$B$1+7*(A5-1))`, wrapped in a check that both dates are filled. Column **C** marks a closed week.
6. Column **D** numbers only the open weeks: `=IF(OR(B5="",C5="Closed"),"",COUNT($D$4:D4)+1)`. The range grows as you go down, so a closed week gets no number.
7. Column **E** turns that number into the half-share group with `ISODD`. See [Microsoft's ISODD help](https://support.microsoft.com/en-us/office/isodd-function-1208a56d-4f10-4f44-a5fc-648cafd6c07a).
8. Columns **F** and **G** count the boxes. The Half count in **G5** is `=IF(D5="","",COUNTIFS(Members!$B$5:$B$304,"Half",Members!$C$5:$C$304,E5,Members!$F$5:$F$304,"<="&B5))`. **F5** does the same for Full shares without the group, and **H** adds them. See [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842).
9. Back on **Members**, column **G** counts each member's pickups from their first pickup date, and **I** is price per box, `=IF(OR(N(G5)=0,NOT(ISNUMBER(H5))),"",ROUND(H5/G5,2))`.
10. Read the summary in **Weeks J4:K17** and check that **K17** says OK.

The schedule, closed dates and prices are your farm's own. Price per box is for your information, not a pricing recommendation, and the sheet says nothing about sales tax on shares, food safety or farm licensing.

## Example

The sample data is fictional: a farm with Thursday pickups from 06/03/2027 to 10/28/2027, closed 07/01/2027, Full shares at $600.00 and Half shares at $340.00. Five members take Full shares (Ellison joins on 07/15/2027 for $480.00), four Half members are in group A and three in group B.

| Date | Closed | Pickup # | Half group | Full boxes | Half boxes | Total | WEEKNUM group (trap) |
|---|---|---|---|---|---|---|---|
| 06/03/2027 | | 1 | A | 4 | 4 | 8 | A |
| 06/10/2027 | | 2 | B | 4 | 3 | 7 | B |
| 06/17/2027 | | 3 | A | 4 | 4 | 8 | A |
| 06/24/2027 | | 4 | B | 4 | 3 | 7 | B |
| 07/01/2027 | Closed | | | | | | |
| 07/08/2027 | | 5 | A | 4 | 4 | 8 | B |
| 07/15/2027 | | 6 | B | 5 | 3 | 8 | A |

From 07/22/2027 on, A weeks pack 9 boxes and B weeks pack 8. The summary shows 21 pickups (11 A weeks, 10 B weeks), 1 closed week skipped, "No: 4 in A, 3 in B" for the group balance, 174 boxes for the season, 9 at most in one week and $5,260.00 in share income.

| Member | Share | Pickups | Price | Per box |
|---|---|---|---|---|
| Avery, Bishop, Castillo, Dunn | Full | 21 | $600.00 | $28.57 |
| Ellison (from 07/15/2027) | Full | 16 | $480.00 | $30.00 |
| Fleming, Gupta, Holt, Ibarra | Half A | 11 | $340.00 | $30.91 |
| Jordan, Keller, Lowe | Half B | 10 | $340.00 | $34.00 |

Group A gets one more pickup because the season has 21 open weeks. The farm may even the groups or the price.

The trap: a scratch copy that set the group with `ISODD(WEEKNUM(B5))` followed the calendar week, not the open weeks. The closed week still counted, so 07/08 became a B week and 07/15 an A week. Group A went from 06/17 to 07/15, 4 weeks, without a box while group B picked up on 06/24 and 07/08, and the season split came out A 10, B 11.

## Troubleshooting

### Group A members say they skipped a month
The groups come from `ISODD(WEEKNUM(date))`, as in the trap copy above, so the closed week flipped the turn. Number the open weeks with `COUNT($D$4:D4)+1` and use `ISODD` on that number.

### The packing count shows half boxes
A half share was counted as 0.5 box every week. In the sample that gives 7.5 boxes in every June week, when A weeks need 8 and B weeks need 7, and 8.5 from 07/15. Count each Half member as one whole box in their own group's week with `COUNTIFS`.

### A member row says "Check: no pickups (starts after the last pickup)"
The start date in **D** is after the last pickup date on Setup. In an edge copy, a Full member starting 11/04/2027 showed this. Fix the date.

### A late joiner gets fewer pickups than expected
The start date is not a pickup date. In an edge copy, a Half B member starting on the closed 07/01/2027 counted from the next pickup, got 8 pickups ($42.50 a box) and showed "Note: starts on a date with no pickup (counts from the next one)".

### Setup B20 says the season is longer than 30 weeks
The Weeks tab has 30 rows. Copy the last row down and widen the Weeks ranges in the Members formulas to match.

## Template

[Download the .xlsx](templates/tidy-tabs-csa-pickup-schedule.xlsx)

**Setup** holds the season dates, up to 10 closed dates in **A6:A15**, the default prices in **B17:B18** and the Setup check in **B20**.

**Members** has 300 rows (**5** to **304**): yellow Name, Share, Group, Starts on and Price, then gray First pickup counted, Pickups, Price used, Price per box and Check in **J**. Check flags a Half share with no group, a name listed twice and a start after the last pickup.

**Weeks** is all formulas: 30 week rows (**5** to **34**) with date, closed, pickup number, half group and boxes, plus the summary in **J4:K17**.

**How to use** lists the steps and common mistakes. A member who switches share mid-season gets two rows.

Type over the yellow sample cells with your farm's season. Every tab prints on US Letter paper.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
