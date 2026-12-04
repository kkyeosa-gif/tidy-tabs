# Handoff 03: tidy-tabs-sum-through-chosen-month.xlsx (topic 3)

All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a small gift and candle shop's monthly sales). Function: `sum_through_chosen_month` (SCR/builders/03_sum_through_chosen_month.py, not yet registered in scripts/build-templates.py `__main__`). Test record: tasks/briefs.md "2026-12-04 템플릿 제작/검증 — Topic 3".

## Tabs (in order): Months, How to use

### Months (landscape)
- B1 **Through month** (yellow; dropdown Jan to Dec, warning only, so typed values work; spaces and capitals ignored). B2 Months included (1 to 12, or "Check month"). A3 italic note (fictional sample).
- Q1:R3 top-right: This year to date (`=B30`), Change vs last year (`=B33`), **CHECK** (`=B40`).
- Header row 4: A Line | B:M Jan, Feb, Mar, Apr, May, Jun, Jul, Aug, Sep, Oct, Nov, Dec (fixed text) | N Jan through chosen month | O Full year (all 12) | P Months filled in range | Q Compare as | R Row check.
- Rows **5 to 24** (20 lines): yellow inputs A:M and Q (dropdown This year / Last year). Gray formulas N, O, P, R.
- Row 25 **This year total**, row 26 **Last year total** (SUMIF on column Q per month, then the same N and O formulas).
- Rows 28 to 40: Year to date comparison (A label, B value, C note).
- Included month headers turn gold when the month is picked; Row check OK green, "Not entered yet" orange, Check red.

### How to use (portrait, 11 numbered lines + "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets." + "Google Sheets: File > Import > Upload this .xlsx.")

## Exact formula text (row 5)
- N5 Jan through chosen month: `=IF(COUNTA($A5:$M5)=0,"",IFERROR(SUM($B5:INDEX($B5:$M5,MATCH(TRIM($B$1),$B$4:$M$4,0))),"Check month"))`
- O5 Full year: `=IF(COUNTA($A5:$M5)=0,"",SUM($B5:$M5))`
- P5 Months filled in range: `=IF(COUNTA($A5:$M5)=0,"",IF(ISNA(MATCH(TRIM($B$1),$B$4:$M$4,0)),"",COUNT($B5:INDEX($B5:$M5,MATCH(TRIM($B$1),$B$4:$M$4,0)))))`
- R5 Row check: `=IF(COUNTA(A5:M5,Q5)=0,"",IF(NOT(ISNUMBER($B$2)),"Check: month in B1",IF(TRIM(A5)="","Check: no line name",IF(COUNTA(B5:M5)>COUNT(B5:M5),"Check: text in a month cell",IF(AND(Q5<>"",Q5<>"This year",Q5<>"Last year"),"Check: Compare as",IF(P5<MATCH(TRIM($B$1),$B$4:$M$4,0),"Not entered yet: "&(MATCH(TRIM($B$1),$B$4:$M$4,0)-P5)&" blank","OK"))))))`
- B2 Months included: `=IF(SUMPRODUCT(($B$4:$M$4=TRIM($B$1))*1)=0,"Check month",IFERROR(MATCH(TRIM($B$1),$B$4:$M$4,0),"Check month"))` (the `=` test is there because MATCH with 0 accepted wildcards in Calc: S* found Sep)
- B25 This year total (per month, B25:M25): `=SUMIF($Q$5:$Q$24,"This year",B$5:B$24)`; B26 the same with "Last year"
- N25: `=IFERROR(SUM($B25:INDEX($B25:$M25,MATCH(TRIM($B$1),$B$4:$M$4,0))),"Check month")`; O25 `=SUM($B25:$M25)` (N26, O26 the same on row 26)
- B29 `=B2`; B30 `=IF(ISNUMBER(B29),N25,"Check month")`; B31 `=IF(ISNUMBER(B29),N26,"Check month")`
- B32 Change ($): `=IF(AND(ISNUMBER(B30),ISNUMBER(B31)),B30-B31,"")`
- B33 Change (%): `=IF(AND(ISNUMBER(B32),N(B31)>0),B32/B31,"")` (format 0.0%)
- B34 Last year, full year: `=O26` (labeled "shown for reference only")
- B35 This year: blank months in range: `=IF(ISNUMBER(B29),SUMPRODUCT(($Q$5:$Q$24="This year")*(COLUMN($B$5:$M$24)-1<=B29)*($B$5:$M$24="")),"")`
- B36 `=COUNTIF($Q$5:$Q$24,"This year")&" / "&COUNTIF($Q$5:$Q$24,"Last year")`; B37 `=COUNTIF($R$5:$R$24,"Check*")`
- B38 Line sums minus total rows: `=IF(ISNUMBER(B29),ROUND(SUMIF($Q$5:$Q$24,"This year",$N$5:$N$24)+SUMIF($Q$5:$Q$24,"Last year",$N$5:$N$24)-N25-N26,2),"")`
- B39 `=IF(AND(B4="Jan",C4="Feb",D4="Mar",E4="Apr",F4="May",G4="Jun",H4="Jul",I4="Aug",J4="Sep",K4="Oct",L4="Nov",M4="Dec"),"OK","Check")`
- **B40 CHECK**: `=IF(AND(ISNUMBER(B29),B37=0,N(B38)=0,B39="OK",COUNTIF($Q$5:$Q$24,"This year")>0,COUNTIF($Q$5:$Q$24,"Last year")>0),"OK","Check")`

Short forms for the post (reading only; the template adds the blank-row and error wrappers):
- Year to date through the month in B1: `=SUM(B5:INDEX(B5:M5,MATCH(B1,B4:M4,0)))`
- With spaces trimmed and a friendly error: `=IFERROR(SUM($B5:INDEX($B5:$M5,MATCH(TRIM($B$1),$B$4:$M$4,0))),"Check month")`
- Same months last year: the same formula on the last-year row (row 6 in the sample).
- Percent change: `=(N5-N6)/N6`, blank when N6 is 0.

## Sample rows (fictional, Months tab)
| Line | Jan | Feb | Mar | Apr | May | Jun | Jul | Aug | Sep | Oct | Nov | Dec | Compare as |
|---|---|---|---|---|---|---|---|---|---|---|---|---|---|
| 2026 sales | $3,200.00 | $2,850.00 | $3,410.00 | $3,900.00 | $4,120.00 | $4,480.00 | $4,010.00 | $3,760.00 | $3,980.00 | $4,620.00 | $6,850.00 | (blank) | This year |
| 2025 sales | $2,900.00 | $2,700.00 | $3,100.00 | $3,550.00 | $3,800.00 | $4,050.00 | $3,900.00 | $3,600.00 | $3,700.00 | $4,300.00 | $6,200.00 | $8,900.00 | Last year |

B1 = Sep in the shipped file.

## Numbers the post may quote (LibreOffice recalculation of the shipped file, Sep picked)
- Months included 9.
- 2026 sales: Jan through Sep **$33,710.00**, full year so far $45,180.00, months filled 9, Row check OK.
- 2025 sales: Jan through Sep **$31,300.00**, full year **$50,700.00**, months filled 9, Row check OK.
- Change **$2,410.00**, **7.7%** (0.07699...).
- Last year full year (reference line) $50,700.00; this year blank months in range 0; lines marked 1 / 1; lines showing Check 0; line sums minus total rows $0.00; headers OK; **CHECK OK**.
- Other months (scratch copies, B1 changed only):
  - Jan: $3,200.00 vs $2,900.00, +$300.00, +10.3%
  - Mar: $9,460.00 vs $8,700.00, +$760.00, +8.7%
  - Jun: $21,960.00 vs $20,100.00, +$1,860.00, +9.3%
  - Nov: $45,180.00 vs $41,800.00, +$3,380.00, +8.1%
  - Dec: $45,180.00 vs $50,700.00, -$5,520.00, -10.9%; 2026 row shows "Not entered yet: 1 blank", blank months 1, CHECK still OK (a blank month is a warning, not a Check).

## Trap numbers (scratch copies of the sample, LibreOffice only, cells outside the template)
- `=SUMIF(B4:M4,"<="&"Sep",B5:M5)` = **$45,180.00** for 2026 and **$50,700.00** for 2025: every month name is alphabetically "<=" Sep, so it adds all 12 months. Shown as a change: 45,180 / 50,700 - 1 = **-10.9%** instead of +7.7%.
- Comparing this year to date with all of last year: 33,710 / 50,700 - 1 = **-33.5%** instead of +7.7%.
- "Mar" with SUMIF "<=": $25,610.00 and $32,700.00 (Apr, Aug, Dec, Feb, Jan, Jul, Jun, Mar), vs the right $9,460.00 and $8,700.00.
- "Nov" with SUMIF "<=": $36,580.00 and $42,700.00 (leaves out Oct and Sep), vs $45,180.00 and $41,800.00.
- "Dec" with SUMIF "<=": $7,660.00 and $16,050.00 (Apr, Aug, Dec only).
- Typed `=SUM(B5:J5)`: $33,710.00 and $31,300.00 whether Mar, Nov or Dec is picked (right only for Sep).
- `=SUM(OFFSET(B5,0,0,1,MATCH(...)))` gave the same as the template for every valid month (OFFSET is volatile per Microsoft's OFFSET page; INDEX:INDEX is the template method).
- If your month headers are real dates (not text), `=SUMIF(B4:M4,"<="&DATE(2026,9,1),B5:M5)` = $33,710.00 and $31,300.00 (right). The template keeps text headers; with date headers its B39 and CHECK show Check.

## Edge results worth a Troubleshooting line (LibreOffice)
- "Sept", "September", blank B1, the number 9: Check month in N, B2 and B30; every line "Check: month in B1"; CHECK Check.
- "sep", "SEP", " Sep ": 9 months, $33,710.00 (TRIM and case-insensitive MATCH).
- "S*", "*", "J?n": B2 Check month, CHECK Check (MATCH alone took them as wildcards: N showed $33,710.00 or $3,200.00). Leave * ? and ~ out of B1.
- 2026 Mar pasted as text "3,410": N5 $30,300.00 (SUM skips text), "Check: text in a month cell", CHECK Check. A single space in a month cell does the same ($30,860.00).
- A blank May in 2026: $29,590.00, "Not entered yet: 1 blank", blank months 1, CHECK OK.
- Refund line (2026 refunds, This year, -$45.00 Jan, -$120.00 Mar, -$60.00 Jun, -$30.00 Sep): this year $33,455.00, change $2,155.00, +6.9%; the refund line shows "Not entered yet: 5 blank" (its empty months).
- Last year all $0.00 or all blank: change $33,710.00, change % blank, CHECK OK.
- Compare as "this year" (lower case) is counted; "Last year " (trailing space) is "Check: Compare as" and not counted; no line marked Last year: CHECK Check.
- Header J4 retyped "Sept": with Sep picked, Check month; with Mar picked $9,460.00 but "Month headers" Check and CHECK Check.
- 20 lines (10 categories per year): Sep $45,434.00 vs $45,628.00; Dec $54,913.00 vs $61,167.00. Line sums minus total rows 0.
- Cents: 2026 with .37 added to every month through Nov: $33,713.33, line sums minus totals $0.00.
- Inserting a column inside B:M was not tested; the post should just say keep the 12 month columns together, in order.

## Print
Months landscape, How to use portrait, both US Letter, fit to one page wide, Months print titles row 4. LibreOffice PDF export: 2 pages (792 x 612 and 612 x 792), no error text, no ###.

## Help links (functions used; from tasks/team-topics-2026-12-04.md, checked 200 by the researcher on 12/03/2026 PT)
- SUM: https://support.microsoft.com/en-us/office/sum-function-043e1c7d-7726-4e80-8f32-07b23e057f89 and https://support.google.com/docs/answer/3093669
- INDEX: https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd and https://support.google.com/docs/answer/3098242
- MATCH: https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a and https://support.google.com/docs/answer/3093378
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- IFERROR: https://support.microsoft.com/en-us/office/iferror-function-c526fd07-caeb-47b8-8bb6-63f3e417f611 and https://support.google.com/docs/answer/3093304
- SUMIF (trap and total rows): https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b and https://support.google.com/docs/answer/3093583
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- ISNUMBER: https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665 and https://support.google.com/docs/answer/3093296
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- OFFSET (only to say it also works but is volatile): https://support.microsoft.com/en-us/office/offset-function-c8de19ae-dd79-4b9b-a14e-b4d906d11b66 and https://support.google.com/docs/answer/3093379
- Related posts: 2026-10-08-team-05-year-to-date-sales-total-sumifs (dated log instead of months across), 2026-11-09-team-02-fiscal-year-quarter-from-date-custom-start-month (fiscal year starting mid-year, out of scope here), 2026-10-06-team-02-percent-change-month-over-month.

## Wording notes for the post
- Say "checked in LibreOffice Calc"; do not say what Excel or Sheets do with SUMIF "<=" on text or with MATCH wildcards unless quoting the help page.
- No forecast, no tax-year talk. "Same period last year" means the same months, Jan through the chosen month.
