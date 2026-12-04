# Handoff 05: tidy-tabs-age-on-cutoff-date.xlsx (topic 5)

Slug: 2026-12-04-team-05-age-on-a-cutoff-date-and-age-group-for-class-registration-datedif-index-match-excel-google-sheets
Download: `templates/tidy-tabs-age-on-cutoff-date.xlsx` (built by `age_on_cutoff_date()`, snippet SCR/builders/05_age_on_cutoff_date.py; not yet registered in the `__main__` block of scripts/build-templates.py).
tested_in: LibreOffice Calc 24.2.7.2 (headless recalculation; 435 workbooks, 544,620 cell comparisons, 0 mismatches, 0 error values). Not opened in Excel or Google Sheets.
All values below were recalculated in LibreOffice Calc 24.2.7.2 only. The sample is fictional (13 kids in a swim school's spring session, first names only); say so once. Test record: tasks/briefs.md "2026-12-04 템플릿 제작/검증 — Topic 5".

## Tabs (in order): Roster, Age groups, How to use
### Roster (landscape)
- A1 "Cutoff date", **B1 = 01/01/2027** (yellow, typed; no TODAY), C1 note. A2 italic note (fictional sample, rows 5 to 304, keep this file private).
- Header row 4; rows 5 to 304: A Child name | B Birth date (yellow, mm/dd/yyyy) | C Age on cutoff | D Age group | E Birthday on or before the cutoff day (cutoff year) | F Check (gray formulas).
- Totals and checks H4:I16, **CHECK in I16**.
### Age groups (portrait)
- A1, A2 italic notes ("Sample groups only: use your league, school or camp rules.").
- Header row 4; rows 5 to 24: A Min age | B Max age | C Group name (yellow) | D Kids in group | E Check.
- Sample: 4-5 Ages 4-5, 6-7 Ages 6-7, 8-9 Ages 8-9, 10-12 Ages 10-12.
### How to use (portrait): 13 numbered lines + "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets." + "Google Sheets: File > Import > Upload this .xlsx."

## Exact formula text (row 5)
- Roster C5 Age on cutoff:
  `=IF(AND(TRIM(A5)="",B5=""),"",IF(OR(NOT(ISNUMBER(B5)),NOT(ISNUMBER($B$1))),"Check",IF(B5>$B$1,"Check",DATEDIF(B5,$B$1,"y"))))`
  - core for the post: `=DATEDIF(B5,$B$1,"y")`
  - mid form for Steps: `=IF(B5="","Check",IF(NOT(ISNUMBER(B5)),"Check",IF(B5>$B$1,"Check",DATEDIF(B5,$B$1,"y"))))` (same results as the template for a row that has a name; not separately recalculated as typed here)
  - no-DATEDIF alternative (recalculated, equal to DATEDIF on all 13 sample kids and all 6,574 full-range checks): `=YEAR($B$1)-YEAR(B5)-IF(DATE(YEAR($B$1),MONTH(B5),DAY(B5))>$B$1,1,0)`
- Roster D5 Age group:
  `=IF(C5="","",IF(NOT(ISNUMBER(C5)),"Check",IF(OR(COUNT('Age groups'!$A$5:$A$24)=0,COUNTIF('Age groups'!$E$5:$E$24,"Check*")>0),"Check",IF(C5<MIN('Age groups'!$A$5:$A$24),"Too young",IF(C5>MAX('Age groups'!$B$5:$B$24),"Too old",IF(C5>INDEX('Age groups'!$B$5:$B$24,MATCH(C5,'Age groups'!$A$5:$A$24,1)),"No group",INDEX('Age groups'!$C$5:$C$24,MATCH(C5,'Age groups'!$A$5:$A$24,1))&""))))))`
  - core for the post: `=INDEX('Age groups'!$C$5:$C$24,MATCH(C5,'Age groups'!$A$5:$A$24,1))` (MATCH type 1 = last min age at or below the age; table sorted youngest first)
  - short with the range ends: `=IF(C5<MIN('Age groups'!$A$5:$A$24),"Too young",IF(C5>MAX('Age groups'!$B$5:$B$24),"Too old",INDEX('Age groups'!$C$5:$C$24,MATCH(C5,'Age groups'!$A$5:$A$24,1))))`
- Roster E5: `=IF(NOT(ISNUMBER(C5)),"",IF(DATE(YEAR($B$1),MONTH(B5),DAY(B5))<=$B$1,"Yes","No"))`
- Roster F5: `=IF(AND(TRIM(A5)="",B5=""),"",IF(NOT(ISNUMBER($B$1)),"Check: cutoff date in B1",IF(TRIM(A5)="","Check: no name",IF(B5="","Check: no birth date",IF(NOT(ISNUMBER(B5)),"Check: birth date is text",IF(B5>$B$1,"Check: born after the cutoff",IF(C5>18,"Check: age over 18",IF(COUNTIFS($A$5:$A$304,A5,$B$5:$B$304,B5)>1,"Check: listed twice","OK"))))))))`
- Age groups D5: `=IF(TRIM(C5)="","",COUNTIF(Roster!$D$5:$D$304,C5))`
- Age groups E5: `=IF(AND(A5="",B5="",TRIM(C5)=""),"",IF(OR(NOT(ISNUMBER(A5)),NOT(ISNUMBER(B5))),"Check: min or max age missing",IF(A5<0,"Check: age below 0",IF(B5<A5,"Check: max below min",IF(TRIM(C5)="","Check: no group name",IF(COUNTIF($C$5:$C$24,C5)>1,"Check: name listed twice","OK"))))))`; from E6 on, before "OK": `IF(NOT(ISNUMBER(B5)),"Check: row above is blank or not a group",IF(A6<=B5,"Check: overlaps or out of order","OK"))`
- Roster I5 `=IF(AND(ISNUMBER(B1),B1>=1),IF(INT(B1)=B1,"OK","Check: has a time"),"Check")`; I6 Kids listed `=SUMPRODUCT(((TRIM(A5:A304)<>"")+(B5:B304<>"")>0)*1)`; I7 Placed `=SUM('Age groups'!$D$5:$D$24)`; I8 `=COUNTIF(D5:D304,"Too young")`; I9 "Too old"; I10 "No group"; I11 "Check"; I12 `=COUNTIF(F5:F304,"Check*")`; I13 `=COUNTIF('Age groups'!$E$5:$E$24,"Check*")`; I14 `=COUNTA(A305:B3000)`; I15 `=I7+I8+I9+I10+I11-I6`; **I16 CHECK** `=IF(AND(I5="OK",I11=0,I12=0,I13=0,I14=0,I15=0),"OK","Check")`.

## Sample rows (fictional, cutoff 01/01/2027) and recalculated results
| Child | Birth date | Age on cutoff | Age group | Birthday by cutoff day | Check |
|---|---|---|---|---|---|
| Mia | 01/02/2019 | 7 | Ages 6-7 | No | OK |
| Leo | 01/01/2019 | 8 | Ages 8-9 | Yes | OK |
| Ava | 02/29/2020 | 6 | Ages 6-7 | No | OK |
| Noah | 12/31/2016 | 10 | Ages 10-12 | No | OK |
| Zoe | 01/01/2017 | 10 | Ages 10-12 | Yes | OK |
| Eli | 06/15/2021 | 5 | Ages 4-5 | No | OK |
| Lua | 01/01/2016 | 11 | Ages 10-12 | Yes | OK |
| Owen | 01/03/2014 | 12 | Ages 10-12 | No | OK |
| Rosa | 09/30/2020 | 6 | Ages 6-7 | No | OK |
| June | 11/20/2018 | 8 | Ages 8-9 | No | OK |
| Nina | 04/18/2022 | 4 | Ages 4-5 | No | OK |
| Kai | 03/12/2023 | 3 | Too young | No | OK |
| Theo | 07/04/2013 | 13 | Too old | No | OK |

Age groups D (Kids in group): Ages 4-5 **2**, Ages 6-7 **3**, Ages 8-9 **2**, Ages 10-12 **4**; all E OK.
Summary I5:I16: OK, 13 listed, 11 placed, 1 too young, 1 too old, 0 gap, 0 no age, 0 roster checks, 0 group checks, 0 below, 0, **CHECK = OK**.
Leo's 8th birthday is the cutoff day itself, so he is **8** (Ages 8-9). Mia's 8th birthday is one day after the cutoff, so she is **7** (Ages 6-7), although she is only one day younger than Leo.

With Max (blank birth date), Ivy (05/01/2028) and Sam ("3/4/2018" stored as text) added (edge e02): Age and Age group "Check"; F "Check: no birth date", "Check: born after the cutoff", "Check: birth date is text"; I6 16, I7 11, I11 3, I12 3, **CHECK = Check**.

## Naive-trap numbers (LibreOffice Calc 24.2.7.2, scratch copy of the sample + Max + Ivy, not in the template)
- `=INT(($B$1-B5)/365)`: Mia **8** (really 7), Owen **13** (really 12; 13 is above the table's top age 12). Every other sample kid right.
- `=INT(($B$1-B5)/365.25)`: Zoe **9** on her 10th birthday (really 10). Every other sample kid right.
- `=INT(YEARFRAC(B5,$B$1,1))`: all 13 sample kids right at 01/01/2027 (see the full range for its misses).
- Blank birth date (Max): **127** with /365, /365.25, YEARFRAC, plain DATEDIF and the YEAR formula (a blank counts as 12/30/1899).
- Birth after the cutoff (Ivy 05/01/2028): /365 **-2**, INT(YEARFRAC) **1**, plain DATEDIF **#VALUE!**, YEAR formula -2. The template shows Check.
- Naive group `=INDEX('Age groups'!$C$5:$C$24,MATCH(K5,'Age groups'!$A$5:$A$24,1))` on the /365 age: Mia **Ages 8-9** (wrong group), Max 127 **Ages 10-12**, Theo 13 Ages 10-12 (no max age check), Kai 3 and Ivy **#N/A**.
- Full range, every birth date 01/01/2014 to 12/31/2022 (3,287 dates):
  - cutoff 01/01/2027: DATEDIF 0 wrong, YEAR formula 0, **/365 19 wrong** (e.g. 01/02/2014 shown 13, really 12), **/365.25 5 wrong** (e.g. 01/01/2017 shown 9, really 10), INT(YEARFRAC basis 1) 0.
  - cutoff 09/01/2027: DATEDIF 0, YEAR formula 0, /365 **17**, /365.25 **7**, INT(YEARFRAC basis 1) **2** (09/01/2016 shown 10, really 11; 09/01/2020 shown 6, really 7). YEARFRAC results are LibreOffice's; Excel was not run.

## Edge results worth a Troubleshooting line (LibreOffice)
- Leap-day birthday: Ava (02/29/2020) is **6 on 02/28/2027 and 7 on 03/01/2027**; on 02/28/2028 she is 7, on 02/29/2028 she is 8.
- Cutoff 12/31/2026 instead of 01/01/2027: Leo 7, Zoe 9, Lua 10 (one day moves three kids down a year; group counts 2, 4, 2, 3).
- Cutoff 02/28/2027: Mia 8, Owen 13 (Too old).
- Cutoff blank or typed as text "01/01/2027": every Age and Group "Check", F "Check: cutoff date in B1", I5 Check, no error values.
- Cutoff with a time (01/01/2027 3:00 PM): ages unchanged, I5 "Check: has a time", CHECK Check.
- Birth date typed as text: "Check: birth date is text" (the template does not guess the date; retype it).
- Groups with a gap (no 6-7 row): Mia, Ava and Rosa show **No group**, I10 3.
- Group table out of order, a blank row between groups, overlapping groups (6-8 then 8-9), a missing max or a duplicate group name: that Age groups row shows Check and every Roster Age group shows Check (CHECK Check) until the table is fixed. Empty table: every Age group Check, CHECK Check.
- Last group 10 to 99: Theo (13) is placed in it instead of Too old.
- Same name and birth date twice (also "mia" vs "Mia"): all copies "Check: listed twice".
- A year typed as a number (2018 = 07/10/1905, age 121), 0 (127) or a 2000 birth (26): "Check: age over 18", Too old.
- Birth date with a time 01/01/2027 8:00 AM and cutoff 01/01/2027: "Check: born after the cutoff" (the time makes it later than midnight).
- 300 kids: works (224 placed, 21 too young, 55 too old in the test set, CHECK OK).

## Wording notes for the post
- DATEDIF: reuse the 10-16 tenure post wording: DATEDIF is not listed in the Excel function picker and Excel does not suggest it as you type, but it works when typed in full; link Microsoft's DATEDIF page. Microsoft's page says DATEDIF returns #NUM! when the start date is after the end date (LibreOffice gave #VALUE! for Ivy; say the LibreOffice result only as LibreOffice's).
- One line: the cutoff date and the age groups are your program's rule; check your league, school or camp rules. Children's data: only "keep the file private".
- No Excel or Sheets behavior beyond what help pages say (text dates, typed "10-12", case in COUNTIF were not checked there).

## Help links (from tasks/team-topics-2026-12-04.md, all 200 on 12/03/2026 per the researcher; COUNTIFS and MAX from tasks/team-2026-12-02-handoff.md)
- DATEDIF: https://support.microsoft.com/en-us/office/datedif-function-25dba1a4-2812-480b-84dd-8b32a451b35c and https://support.google.com/docs/answer/6055612
- YEARFRAC (trap only): https://support.microsoft.com/en-us/office/yearfrac-function-3844141e-c76d-4143-82b6-208454ddc6a8 and https://support.google.com/docs/answer/3092989
- INDEX: https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd and https://support.google.com/docs/answer/3098242
- MATCH: https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a and https://support.google.com/docs/answer/3093378
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- COUNTIFS: https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842 and https://support.google.com/docs/answer/3256550
- ISNUMBER: https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665 and https://support.google.com/docs/answer/3093296
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- SUM: https://support.microsoft.com/en-us/office/sum-function-043e1c7d-7726-4e80-8f32-07b23e057f89 and https://support.google.com/docs/answer/3093669
- MAX: https://support.microsoft.com/en-us/office/max-function-e0012414-9ac8-4b34-9a47-73e662c08098 and https://support.google.com/docs/answer/3094013
- YEAR, DATE, MONTH, DAY, MIN have no link in the topic file (check with curl before quoting them in the post).

## Print
US Letter. Roster landscape, Age groups and How to use portrait, row 4 repeated, fit to 1 page wide. PDF 11 pages (Roster 9, Age groups 1, How to use 1), no error values or ###.

## Hero (scripts/make-heroes.py)
Sheet "Roster", rows 1 to 17 (header row 4 + the 13 sample kids), all of A:F, hide G:I (or keep H:I to show CHECK OK). Shows Mia 7 / Leo 8 next to each other with the Yes/No birthday column, green group names, orange Too young / Too old. Suggested call in the 12-02 style: `render(compact_copy(src, "Roster", 17, "acd"), "Roster", hide_cols="GHI", name="acd")`. File name: age-on-cutoff-date-age-group-template.png.

## Not for the post
Anything about Excel or Google Sheets behavior; which cutoff date or age groups a program must use; collecting or storing children's data beyond "keep the file private"; more than 300 kids or 20 groups.
