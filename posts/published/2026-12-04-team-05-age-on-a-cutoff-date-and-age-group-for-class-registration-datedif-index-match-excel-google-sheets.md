---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-find-childs-age-on-cutoff-date.html
title: How to Find a Child's Age on a Cutoff Date in Excel and Google Sheets
labels: excel-formulas, dates, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 435 workbooks and 544,620 cell comparisons, 0 mismatches, 0 error values, plus the sample, the /365, /365.25 and YEARFRAC trap copy and the edge cases described in the post. Not opened in Excel or Google Sheets. The /365, /365.25 and YEARFRAC misses, the blank birth date giving 127 and the #VALUE! for a birth date after the cutoff were seen in LibreOffice Calc only.
search_description: Find a child's age on a cutoff date with DATEDIF in Excel and Google Sheets, then assign age groups and count each group. Free roster template.
image_prompts: A swim school check-in table by the pool with a clipboard of paper registration forms, a basket of colorful kids' swim caps and a pair of small goggles, pool water softly blurred behind, realistic photo, no screens, no readable text, no logos
image_alt: Swim school check-in table with registration clipboard, basket of kids' swim caps and goggles
threads: Dividing by 365 makes some kids a year older than they are.\nBorn 01/02/2019 with a 01/01/2027 cutoff means age 7, not 8.\n=DATEDIF(B5,$B$1,"y") counts whole years to the cutoff, then INDEX and MATCH pick the age group.
---
Find each child's age on your program's cutoff date with `=DATEDIF(B5,$B$1,"y")`, where B5 is the birth date and B1 the cutoff, then look up the group with `=INDEX('Age groups'!$C$5:$C$24,MATCH(C5,'Age groups'!$A$5:$A$24,1))`. A child born 01/02/2019 is 7 on 01/01/2027, not the 8 you get by dividing the days by 365.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (435 workbooks, 544,620 cell comparisons, 0 mismatches). Excel and Google Sheets were not opened for this post. DATEDIF is documented for both apps: [DATEDIF from Microsoft](https://support.microsoft.com/en-us/office/datedif-function-25dba1a4-2812-480b-84dd-8b32a451b35c), [DATEDIF from Google](https://support.google.com/docs/answer/6055612).

![Swim school roster showing each child's birth date, age on January 1 and group](images/2026-12-04-team-05-age-on-a-cutoff-date-and-age-group-for-class-registration-datedif-index-match-excel-google-sheets/age-on-cutoff-date-age-groups-template.png) *Roster tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The cutoff date and age groups are your program's rule, so check your league, school or camp rules. Keep the file private. The steps are the same in Excel and Google Sheets.

1. On the **Roster** tab, type the cutoff date in **B1**, such as 01/01/2027. A typed date, not TODAY, keeps ages fixed all season.
2. Type one child per row in rows 5 to 304: name in **A**, birth date in **B** as mm/dd/yyyy.
3. Roster **C** (Age on cutoff) counts whole years from birth to the cutoff with `=DATEDIF(B5,$B$1,"y")`. The template's guards show Check for a blank, text or too-late birth date.
4. In Excel, DATEDIF is not listed in the function picker, and Excel does not suggest it as you type. It still works when typed in full, per [Microsoft's DATEDIF page](https://support.microsoft.com/en-us/office/datedif-function-25dba1a4-2812-480b-84dd-8b32a451b35c).
5. On the **Age groups** tab, type each group in rows 5 to 24: min age in **A**, max age in **B**, group name in **C**. List the youngest group first, with no blank rows between groups.
6. Roster **D** (Age group) looks up the group with the INDEX and MATCH formula above. MATCH type 1 finds the last min age at or below the child's age. See [MATCH from Microsoft](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a) and [MATCH from Google](https://support.google.com/docs/answer/3093378).
7. The template's cell also shows Too young, Too old, No group (an age in a gap) or Check (a broken Age groups tab).
8. Roster **E** says Yes when the child's birthday in the cutoff year falls on or before the cutoff day: `=IF(NOT(ISNUMBER(C5)),"",IF(DATE(YEAR($B$1),MONTH(B5),DAY(B5))<=$B$1,"Yes","No"))`.
9. Roster **F** (Check) names the first problem in a row: no name, no birth date, birth date is text, born after the cutoff, age over 18, or listed twice (same name and birth date).
10. Age groups **D** counts kids per group with `=IF(TRIM(C5)="","",COUNTIF(Roster!$D$5:$D$304,C5))`. Column **E** flags broken group rows.
11. Read **CHECK** in Roster **I16**. OK means nothing shows Check and every child is accounted for.

## Example

The roster is fictional: 13 kids in a swim school's spring session, first names only, cutoff 01/01/2027, groups Ages 4-5, 6-7, 8-9 and 10-12.

| Child | Birth date | Age on cutoff | Age group | Birthday by cutoff day |
|---|---|---|---|---|
| Mia | 01/02/2019 | 7 | Ages 6-7 | No |
| Leo | 01/01/2019 | 8 | Ages 8-9 | Yes |
| Ava | 02/29/2020 | 6 | Ages 6-7 | No |
| Noah | 12/31/2016 | 10 | Ages 10-12 | No |
| Zoe | 01/01/2017 | 10 | Ages 10-12 | Yes |
| Eli | 06/15/2021 | 5 | Ages 4-5 | No |
| Lua | 01/01/2016 | 11 | Ages 10-12 | Yes |
| Owen | 01/03/2014 | 12 | Ages 10-12 | No |
| Rosa | 09/30/2020 | 6 | Ages 6-7 | No |
| June | 11/20/2018 | 8 | Ages 8-9 | No |
| Nina | 04/18/2022 | 4 | Ages 4-5 | No |
| Kai | 03/12/2023 | 3 | Too young | No |
| Theo | 07/04/2013 | 13 | Too old | No |

Every Check says OK, and Age groups counts 2, 3, 2 and 4 kids.

Leo's 8th birthday is the cutoff day itself, so he is 8. Mia's 8th birthday is one day later, so she is 7 and swims in a younger group.

### Why not divide by 365

In a LibreOffice copy of the sample, with Max added and his birth date left blank:

| Formula | Mia | Owen | Zoe | Max (blank) |
|---|---|---|---|---|
| `=INT(($B$1-B5)/365)` | 8 | 13 | 10 | 127 |
| `=INT(($B$1-B5)/365.25)` | 7 | 12 | 9 | 127 |
| `=INT(YEARFRAC(B5,$B$1,1))` | 7 | 12 | 10 | 127 |
| Template | 7 | 12 | 10 | Check |

/365 adds a year when a birthday falls a few days after the cutoff; /365.25 drops one on the birthday itself. A plain INDEX and MATCH on the /365 ages put Mia in Ages 8-9, Max in Ages 10-12 and Theo (13) in Ages 10-12.

Wrong ages in LibreOffice for all 3,287 birth dates, 01/01/2014 to 12/31/2022:

| Cutoff | /365 | /365.25 | INT(YEARFRAC, basis 1) | DATEDIF |
|---|---|---|---|---|
| 01/01/2027 | 19 | 5 | 0 | 0 |
| 09/01/2027 | 17 | 7 | 2 | 0 |

Excel was not run. YEARFRAC is documented by [Microsoft](https://support.microsoft.com/en-us/office/yearfrac-function-3844141e-c76d-4143-82b6-208454ddc6a8) and [Google](https://support.google.com/docs/answer/3092989).

## Troubleshooting

### Your own formula shows age 127
A blank birth date counted as 12/30/1899 in LibreOffice. The template shows "Check: no birth date" instead.

### Age shows Check
Read Roster F. For "Check: birth date is text", retype the date. "Check: born after the cutoff" usually means a wrong year. Plain DATEDIF gave #VALUE! there in LibreOffice; Microsoft's page says #NUM! for a start date after the end date.

### Every Age group says Check, or some say No group
An Age groups row shows Check: out of order, a blank row between groups, an overlap such as 6-8 then 8-9, a missing max or a repeated name. Fix it. No group means the age sits in a gap between groups.

### Kids born near the cutoff are a year off
Check B1. A cutoff of 12/31/2026 instead of 01/01/2027 made Leo 7, Zoe 9 and Lua 10. A cutoff with a time makes I5 say "Check: has a time"; type the date only.

## Template

[Download the .xlsx](templates/tidy-tabs-age-on-cutoff-date.xlsx)

**Roster** holds 300 kids with age, group, birthday and Check columns, plus totals and CHECK in **H4:I16**. **Age groups** holds 20 groups with counts. **How to use** explains each step. Prints on US Letter.

Clear Roster A5:B304 and Age groups A5:C24, then enter your own.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.

Related: [years and months with DATEDIF](https://tidytabs.blogspot.com/2026/10/how-to-calculate-how-long-client-has.html) and [workshop seats left](https://tidytabs.blogspot.com/2026/11/how-to-track-workshop-registrations-and.html).
