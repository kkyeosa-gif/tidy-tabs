# Handoff 01: tidy-tabs-class-session-dates.xlsx (topic 1)

All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a small dance studio's January 2027 sessions; the closed dates are the studio's own, not a holiday list). Function: `class_session_dates` (SCR/builders/01_class_session_dates.py, SCR = /tmp/claude-0/-home-user-tidy-tabs/15a94e44-aa24-594b-81b0-58d7a43ad3fe/scratchpad). Test record: tasks/briefs.md "2026-12-04 템플릿 제작/검증 — Topic 1".

## Tabs (in order): Sessions, Closed dates, Meets on, How to use

### Sessions
- Six sessions side by side, one per column B:G. A1:A2 italic notes. F1 "CHECK" / **G1 `=$B$62`**; F2 "Sessions to check" / G2 `=$B$53`.
- Yellow inputs: row 3 Class name, row 4 First class date (shown as ddd mm/dd/yyyy), row 5 Meets on (dropdown from the Meets on tab, warning only), row 6 Number of classes (whole number 1 to 30, warning only).
- Gray formulas: row 7 Weekday mask (from Meets on), row 8 Session check, row 9 header (class name, or "Session 1" etc. if blank), rows **10 to 39** class dates (up to 30), A10:A39 Class # 1 to 30.
- Rows 41 to 48 Session summary: First class, Last class, Classes listed, Class days first to last by NETWORKDAYS.INTL (= classes), Closed dates skipped (on a class day, first to last class), Closed dates in the list (should be 0), First date typed is the first class?
- A50:B62 Totals and checks: B51 Sessions in use, B52 Sessions OK, B53 Sessions showing Check, B54 Classes asked for (OK sessions), B55 Class dates listed, B56 Class days counted by NETWORKDAYS.INTL, B57 Closed dates found in the class lists, B58 Closed dates listed (each date once), B59 Closed dates rows showing Check, B60 Meets on rows showing Check, B61 Typed below the last rows (not read), **B62 CHECK**.

### Closed dates
- A5:A104 Closed date (yellow, ddd mm/dd/yyyy), B What for (note, yellow), C Date used, D Counts once, E Check. No holiday list is built in.

### Meets on
- A5:A24 Meets on name (yellow, the dropdown list), B Mask typed (yellow, cell format Text), C Mask used, D Classes a week, E Class days ("Tue, Thu"), F Check.
- Sample rows: Mon 0111111, Tue 1011111, Wed 1101111, Thu 1110111, Fri 1111011, Sat 1111101, Sun 1111110, Mon + Wed 0101111, Tue + Thu 1010111, Mon + Wed + Fri 0101011; rows 15 to 24 empty for the reader's own sets.
- Mask = 7 characters, Monday first, **0 = class that day, 1 = no class** (WORKDAY.INTL's "1 = non-workday"; cite the help pages).

## Exact formula text
- Class # A10: `=ROWS($A$10:A10)`
- **Class date B10: `=IF(OR($A10>N(B$6),B$8<>"OK"),"",WORKDAY.INTL(B$4-1,$A10,B$7,'Closed dates'!$C$5:$C$104))`**
- Weekday mask B7: `=IF(TRIM(B5)="","",IFERROR(IF(AND(INDEX('Meets on'!$F$5:$F$24,MATCH(TRIM(B5),'Meets on'!$A$5:$A$24,0))="OK",INDEX('Meets on'!$A$5:$A$24,MATCH(TRIM(B5),'Meets on'!$A$5:$A$24,0))=TRIM(B5)),INDEX('Meets on'!$C$5:$C$24,MATCH(TRIM(B5),'Meets on'!$A$5:$A$24,0)),"Check"),"Check"))`
- Session check B8: `=IF(AND(TRIM(B3&"")="",TRIM(B4&"")="",TRIM(B5&"")="",TRIM(B6&"")=""),"",IF(NOT(ISNUMBER(B4)),"Check: first class date",IF(B4<1,"Check: first class date",IF(TRIM(B5&"")="","Check: pick Meets on",IF(B7="Check","Check: Meets on not usable",IF(NOT(ISNUMBER(B6)),"Check: number of classes",IF(OR(B6<1,B6>30,B6<>INT(B6)),"Check: classes 1 to 30, whole","OK")))))))`
- Header B9: `=IF(TRIM(B3&"")="","Session 1",TRIM(B3))`
- B42 `=IF(B$8<>"OK","",B10)`; B43 `=IF(B$8<>"OK","",INDEX(B10:B39,B6))`; B44 `=IF(B$8<>"OK","",COUNT(B10:B39))`
- B45 `=IF(B$8<>"OK","",NETWORKDAYS.INTL(B42,B43,B7,'Closed dates'!$C$5:$C$104))`
- B46 `=IF(B$8<>"OK","",SUMPRODUCT(('Closed dates'!$C$5:$C$104>=B42)*('Closed dates'!$C$5:$C$104<=B43)*('Closed dates'!$D$5:$D$104=1)*(MID(B7,WEEKDAY('Closed dates'!$C$5:$C$104,2),1)="0")))`
- B47 `=IF(B$8<>"OK","",SUMPRODUCT(COUNTIF(B10:B39,'Closed dates'!$C$5:$C$104)*('Closed dates'!$D$5:$D$104=1)))`
- B48 `=IF(B$8<>"OK","",IF(B10=INT(B4),"Yes",IF(MID(B7,WEEKDAY(B4,2),1)="1","Not a class day: moved to ","Closed: moved to ")&TEXT(B10,"ddd mm/dd/yyyy")))`
- Totals: B51 `=COUNTIF($B$8:$G$8,"?*")`; B52 `=COUNTIF($B$8:$G$8,"OK")`; B53 `=COUNTIF($B$8:$G$8,"Check*")`; B54 `=SUMIF($B$8:$G$8,"OK",$B$6:$G$6)`; B55 `=COUNT($B$10:$G$39)`; B56 `=SUM($B$45:$G$45)`; B57 `=SUM($B$47:$G$47)`; B58 `=SUM('Closed dates'!$D$5:$D$104)`; B59 `=COUNTIF('Closed dates'!$E$5:$E$104,"Check*")`; B60 `=COUNTIF('Meets on'!$F$5:$F$24,"Check*")`; B61 `=COUNTA('Closed dates'!A105:B2000)+COUNTA('Meets on'!A25:B300)`
- **CHECK B62: `=IF(AND(B53=0,B54=B55,B55=B56,B57=0,B59=0,B60=0,B61=0),"OK","Check")`**
- Closed dates C5: `=IF(ISNUMBER(A5),IF(A5>=1,INT(A5),0),0)`; D5 `=IF(C5=0,0,IF(COUNTIF($C$5:C5,C5)=1,1,0))`; E5 `=IF(AND(TRIM(A5&"")="",TRIM(B5&"")=""),"",IF(TRIM(A5&"")="","Check: no date",IF(NOT(ISNUMBER(A5)),"Check: date typed as text",IF(A5<1,"Check: not a date",IF(D5=0,"Listed twice (counted once)",IF(A5<>INT(A5),"OK (time ignored)","OK"))))))`
- Meets on C5: `=IF(B5="","",IF(ISNUMBER(B5),TEXT(B5,"0000000"),TRIM(B5)))`; D5 `=IF(F5<>"OK","",LEN(C5)-LEN(SUBSTITUTE(C5,"0","")))`; F5 `=IF(AND(TRIM(A5)="",C5=""),"",IF(TRIM(A5)="","Check: no name",IF(OR(LEN(C5)<>7,LEN(SUBSTITUTE(SUBSTITUTE(C5,"0",""),"1",""))>0),"Check: mask must be 7 digits, 0 or 1",IF(C5="1111111","Check: 1111111 has no class day",IF(COUNTIF($A$5:$A$24,TRIM(A5))>1,"Check: name listed twice","OK")))))`; E5 joins the day names where C5 has a 0 ("Mon, Wed").

Short forms for the post (reading only; the template uses the Date used helper column C and the guards above):
- Class number in A2 down: `=ROWS($A$2:A2)`
- Tuesday class dates, first date in B1, closed dates in Closed!A2:A50: `=WORKDAY.INTL($B$1-1,A2,"1011111",Closed!$A$2:$A$50)`
- Tuesday and Thursday: the same with `"1010111"`.
- Stop after N classes (N in B2): `=IF(A2>$B$2,"",WORKDAY.INTL($B$1-1,A2,"1011111",Closed!$A$2:$A$50))`
- Count check: `=NETWORKDAYS.INTL(first,last,"1011111",Closed!$A$2:$A$50)` equals the number of classes.
- In Calc, pointing WORKDAY.INTL at the raw closed-date column gave the same dates as the helper column on all 21 edge sets (text dates were skipped, times dropped). Excel and Sheets were not tested, so the post should not say what they do with a text date in the list.

## Sample rows (fictional)
Sessions inputs:
| Class name | First class date | Meets on | Classes | Mask |
|---|---|---|---|---|
| Ballet basics | Tue 01/05/2027 | Tue | 8 | 1011111 |
| Tap and jazz | Tue 01/05/2027 | Tue + Thu | 8 | 1010111 |
| Adult hip hop | Mon 01/04/2027 | Mon + Wed | 10 | 0101111 |
| Teen contemporary | Wed 01/06/2027 | Wed | 10 | 1101111 |
| Saturday tots | Sat 01/09/2027 | Sat | 6 | 1111101 |
| Stretch and tone | Mon 01/04/2027 (not a Thursday, on purpose) | Thu | 8 | 1110111 |

Closed dates:
| Closed date | What for |
|---|---|
| Wed 01/20/2027 | Staff training day |
| Tue 01/26/2027 | Floor refinishing |
| Sat 02/13/2027 | Studio rented for a private event |
| Tue 02/16/2027 | Recital rehearsal at the theater |

## Numbers the post may quote (LibreOffice recalculation of the shipped file)
| Class # | Ballet basics | Tap and jazz | Adult hip hop | Teen contemporary | Saturday tots | Stretch and tone |
|---|---|---|---|---|---|---|
| 1 | Tue 01/05/2027 | Tue 01/05/2027 | Mon 01/04/2027 | Wed 01/06/2027 | Sat 01/09/2027 | Thu 01/07/2027 |
| 2 | Tue 01/12/2027 | Thu 01/07/2027 | Wed 01/06/2027 | Wed 01/13/2027 | Sat 01/16/2027 | Thu 01/14/2027 |
| 3 | Tue 01/19/2027 | Tue 01/12/2027 | Mon 01/11/2027 | Wed 01/27/2027 | Sat 01/23/2027 | Thu 01/21/2027 |
| 4 | Tue 02/02/2027 | Thu 01/14/2027 | Wed 01/13/2027 | Wed 02/03/2027 | Sat 01/30/2027 | Thu 01/28/2027 |
| 5 | Tue 02/09/2027 | Tue 01/19/2027 | Mon 01/18/2027 | Wed 02/10/2027 | Sat 02/06/2027 | Thu 02/04/2027 |
| 6 | Tue 02/23/2027 | Thu 01/21/2027 | Mon 01/25/2027 | Wed 02/17/2027 | Sat 02/20/2027 | Thu 02/11/2027 |
| 7 | Tue 03/02/2027 | Thu 01/28/2027 | Wed 01/27/2027 | Wed 02/24/2027 | | Thu 02/18/2027 |
| 8 | Tue 03/09/2027 | Tue 02/02/2027 | Mon 02/01/2027 | Wed 03/03/2027 | | Thu 02/25/2027 |
| 9 | | | Wed 02/03/2027 | Wed 03/10/2027 | | |
| 10 | | | Mon 02/08/2027 | Wed 03/17/2027 | | |

- Session summary (B to G): last class 03/09/2027, 02/02/2027, 02/08/2027, 03/17/2027, 02/20/2027, 02/25/2027; classes listed 8, 8, 10, 10, 6, 8; NETWORKDAYS.INTL 8, 8, 10, 10, 6, 8; closed dates skipped **2, 1, 1, 1, 1, 0**; closed dates in the list 0 in every session; first date typed: Yes x5, Stretch and tone **"Not a class day: moved to Thu 01/07/2027"**.
- Totals: sessions in use 6, OK 6, Check 0; classes asked 50, dates listed 50, NETWORKDAYS.INTL 50; closed dates found in lists 0; closed dates listed 4; Closed dates Check 0; Meets on Check 0; typed below 0; **CHECK = OK** (G1 OK, G2 0).
- Meets on: classes a week 1 for single days, 2 for Mon + Wed and Tue + Thu, 3 for Mon + Wed + Fri.
- `NETWORKDAYS.INTL(01/05/2027,03/31/2027,"1011111",closed)` = **11** open Tuesdays (13 without the closed list).

## Traps (LibreOffice results, scratch copy of the sample, Ballet basics)
- Add 7 days, `=$B$4+7*(A10-1)`: 01/05, 01/12, 01/19, **01/26**, 02/02, 02/09, **02/16**, 02/23/2027. Both closed Tuesdays are in the list and the session ends **02/23/2027** instead of **03/09/2027**.
- WORKDAY.INTL without the -1, `=WORKDAY.INTL($B$4,k,"1011111",closed)`: 01/12, 01/19, 02/02, 02/09, 02/23, 03/02, 03/09, 03/16/2027. The 01/05 first class is lost and the session ends **03/16/2027**.
- WORKDAY.INTL with no closed list: same dates as +7 (ends 02/23/2027).
- Mask typed without quotes, `WORKDAY.INTL(...,1,1011111)`: #VALUE!. Mask "1111111" (no class day): #VALUE!.
- Do not say CHECK catches a wrong formula you add elsewhere; it checks counts, closed dates in the lists, the input checks and the rows below the tables.

## Edge results worth a Troubleshooting line (LibreOffice)
- First date typed on a closed Tuesday (01/26/2027): list starts **02/02/2027**, 8 classes end 03/30/2027, row 48 "Closed: moved to Tue 02/02/2027".
- First date typed on a non-class day: moves to the next class day (sample Stretch and tone, Mon 01/04 to Thu 01/07/2027). This is the WORKDAY.INTL(first-1, ...) behavior.
- Two closed dates in one week (01/12 and 01/14): Tue list 01/05, 01/19, 02/02, 02/09, 02/23, 03/02, 03/09, 03/16; Tue + Thu list 01/05, 01/07, 01/19, 01/21, 01/28, 02/02, 02/04, 02/09.
- Closed date typed as text "2/16/2027": Check: date typed as text, 02/16 is **not** skipped (Ballet basics then meets 02/16 and ends 03/02/2027), CHECK Check. Retype it as a date.
- Closed date with a time (02/16/2027 9:00 AM): OK (time ignored), dates unchanged.
- Closed date listed twice: "Listed twice (counted once)", nothing changes.
- Number of classes 0, blank, 2.5, "8" as text, 31: Session check flags it and no dates show.
- Mask "1111111" on the Meets on tab: Check there, and the session using it says "Check: Meets on not usable". Mask typed as a number 111111 (lost leading zero) is read as 0111111 (Mon).
- Meets on " tue " and "TUE + THU" match; "Tues", "T*", "?ue" do not (Check).
- Session crossing the new year: Tue from 12/01/2026 with 12/22 and 12/29/2026 closed: 12/01, 12/08, 12/15/2026, 01/05, 01/12, 01/19, 02/02, 02/09/2027.
- 30 classes: Tue from 01/05/2027 ends 08/10/2027; Tue + Thu ends 04/22/2027.
- Empty template: all totals 0, CHECK OK.

## How to use tab
13 numbered lines: inputs, closed dates (no holiday list, the reader decides), the Meets on masks (0 = class), ROWS, the WORKDAY.INTL formula, why not +7 (02/23 vs 03/09/2027), why the -1 (starts 01/12, ends 03/16/2027), first date moved, the Date used helper, the session summary, session checks, CHECK, printing class lists; then "Sample data is fictional", "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets.", "Google Sheets: File > Import > Upload this .xlsx."

## Print
US Letter: Sessions landscape 2 pages (header row 9 repeated), Closed dates portrait 3 pages (rows to 104), Meets on portrait 1 page, How to use portrait 1 page; fit to one page wide; no error text in the PDF.

## Help links (functions used; Microsoft HEAD 200 and Google GET titles checked 12/04/2026 for WORKDAY.INTL, NETWORKDAYS.INTL, WEEKDAY, SUMPRODUCT, INT, COUNT, ROWS; the rest from tasks/team-topics-2026-12-04.md)
- WORKDAY.INTL: https://support.microsoft.com/en-us/office/workday-intl-function-a378391c-9ba7-4678-8a39-39611a9bf81d and https://support.google.com/docs/answer/3294972
- NETWORKDAYS.INTL: https://support.microsoft.com/en-us/office/networkdays-intl-function-a9b26239-4f20-46a1-9ab8-4e925bfd5e28 and https://support.google.com/docs/answer/3295902
- ROWS: https://support.microsoft.com/en-us/office/rows-function-b592593e-3fc2-47f2-bec1-bda493811597 and https://support.google.com/docs/answer/3093382
- WEEKDAY: https://support.microsoft.com/en-us/office/weekday-function-60e44483-2ed1-439f-8bd0-e404c190949a and https://support.google.com/docs/answer/3092985
- SUMPRODUCT: https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e and https://support.google.com/docs/answer/3094294
- INT: https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef and https://support.google.com/docs/answer/3093490
- COUNT: https://support.microsoft.com/en-us/office/count-function-a59cd7fc-b623-4d93-87a4-d23bf411294c and https://support.google.com/docs/answer/3093620
- INDEX: https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd and https://support.google.com/docs/answer/3098242
- MATCH: https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a and https://support.google.com/docs/answer/3093378
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- SUMIF: https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b and https://support.google.com/docs/answer/3093583
- MID: https://support.microsoft.com/en-us/office/mid-midb-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028 and https://support.google.com/docs/answer/3094129
- TEXT: https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c and https://support.google.com/docs/answer/3094139
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- ISNUMBER: https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665 and https://support.google.com/docs/answer/3093296
- IFERROR: https://support.microsoft.com/en-us/office/iferror-function-c526fd07-caeb-47b8-8bb6-63f3e417f611 and https://support.google.com/docs/answer/3093304
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- SUBSTITUTE / LEN (Meets on checks): https://support.microsoft.com/en-us/office/substitute-function-6434944e-a904-4336-a9b0-1e58df3bc332, https://support.google.com/docs/answer/3094215, https://support.microsoft.com/en-us/office/len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb, https://support.google.com/docs/answer/3094081
