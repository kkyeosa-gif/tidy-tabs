# Handoff 04: tidy-tabs-minutes-seconds-durations.xlsx (topic 4)

All values below were recalculated in LibreOffice Calc 24.2.7.2 (headless) only. Nothing was opened in Excel or Google Sheets. Sample data is fictional (a podcast and online course creator; invented episode and lesson names). Function: `minutes_seconds_durations` (SCR/builders/04_minutes_seconds_durations.py, SCR = /tmp/claude-0/-home-user-tidy-tabs/15a94e44-aa24-594b-81b0-58d7a43ad3fe/scratchpad). Test record: tasks/briefs.md "2026-12-04 템플릿 제작/검증 — Topic 4".

## Tabs (in order): Lengths, How to use

### Lengths
- A1:A3 italic notes. E1 "Total (m:ss)" / **F1 `=N7`**; E2 "CHECK" / **F2 `=N16`**.
- Header row 4: A Item | B Length typed (text, m:ss or h:mm:ss) | C Seconds | D Length (m:ss) | E Minutes | F Check | G Project (optional) | H Colons | I First part (m or h) | J Middle part (mm) | K Last part (ss). Rows **5 to 504** (500 lengths).
- Yellow inputs: A, B (cell format @ = text), G. Gray formulas: C:F and H:K (H:K are the working parts of the text).
- Totals and checks M4:N16 (labels in M, values in N): N5 Lengths counted (Check = OK); N6 Total seconds; N7 Total (m:ss); N8 Total (h:mm:ss); N9 Total minutes (decimal); N10 Total hours (decimal); N11 Longest; N12 Shortest; N13 Average length; N14 Rows showing Check (left out); N15 Typed below row 504 (not read); **N16 CHECK**. M17 italic note.
- Projects (optional) M20:O28: yellow project names M21:M28, N total (m:ss), O minutes.
- Fills: F "Check..." red, "OK" green; N14:N15 red when above 0; N16 and F2 red/green.

## Exact formula text (row 5)
- Colons H5: `=IF(OR(ISNUMBER(B5),TRIM(B5)=""),"",LEN(TRIM(B5))-LEN(SUBSTITUTE(TRIM(B5),":","")))`
- First part I5: `=IF(N(H5)=0,"",LEFT(TRIM(B5),FIND(":",TRIM(B5))-1))`
- Middle part J5: `=IF(N(H5)<2,"",MID(TRIM(B5),FIND(":",TRIM(B5))+1,FIND("|",SUBSTITUTE(TRIM(B5),":","|",2))-FIND(":",TRIM(B5))-1))`
- Last part K5: `=IF(N(H5)=0,"",MID(TRIM(B5),FIND("|",SUBSTITUTE(TRIM(B5),":","|",H5))+1,99))`
- Check F5: `=IF(ISNUMBER(B5),IF(B5<0,"Check: negative number",IF(B5<1,"Check: time value, not text. As m:ss: "&TEXT(ROUND(B5*1440,0)/86400,"[m]:ss"),"Check: number, not text (type m:ss)")),IF(TRIM(B5)="",IF(AND(TRIM(A5)="",TRIM(G5)=""),"","Check: no length"),IF(H5=0,IF(ISNUMBER(FIND(".",B5)),"Check: dot, not colon (type 12:34)","Check: no colon (type m:ss)"),IF(H5>2,"Check: too many colons",IF(LEFT(TRIM(B5),1)="-","Check: negative length",IF(NOT(AND(IFERROR(AND(LEN(I5)>0,TEXT(VALUE(I5),REPT("0",LEN(I5)))=I5),FALSE),IFERROR(AND(LEN(K5)>0,TEXT(VALUE(K5),REPT("0",LEN(K5)))=K5),FALSE),OR(H5=1,IFERROR(AND(LEN(J5)>0,TEXT(VALUE(J5),REPT("0",LEN(J5)))=J5),FALSE)))),"Check: not a whole number between colons",IF(LEN(K5)<>2,"Check: seconds need 2 digits",IF(VALUE(K5)>=60,"Check: seconds 60 or more",IF(H5=1,"OK",IF(LEN(J5)<>2,"Check: minutes need 2 digits",IF(VALUE(J5)>=60,"Check: minutes 60 or more","OK")))))))))))`
- Seconds C5: `=IF(F5<>"OK","",IF(H5=1,VALUE(I5)*60+VALUE(K5),VALUE(I5)*3600+VALUE(J5)*60+VALUE(K5)))`
- Length D5: `=IF(C5="","",TEXT(C5/86400,"[m]:ss"))`
- Minutes E5: `=IF(C5="","",ROUND(C5/60,2))`
- N5 `=COUNT($C$5:$C$504)`; N6 `=SUM($C$5:$C$504)`; N7 `=TEXT(N6/86400,"[m]:ss")`; N8 `=TEXT(N6/86400,"[h]:mm:ss")`; N9 `=ROUND(N6/60,2)`; N10 `=ROUND(N6/3600,2)`
- N11 `=IF(N5=0,"",TEXT(MAX($C$5:$C$504)/86400,"[m]:ss"))`; N12 same with MIN; N13 `=IF(N5=0,"",TEXT(ROUND(N6/N5,0)/86400,"[m]:ss"))`
- N14 `=COUNTIF($F$5:$F$504,"Check*")`; N15 `=COUNTA(A505:G3000)`
- **N16 `=IF(AND(N14=0,N15=0,N5=COUNTIF($F$5:$F$504,"OK")),"OK","Check")`**
- Project N21: `=IF(TRIM(M21)="","",TEXT(SUMIF($G$5:$G$504,TRIM(M21),$C$5:$C$504)/86400,"[m]:ss"))`; O21 `=IF(TRIM(M21)="","",ROUND(SUMIF($G$5:$G$504,TRIM(M21),$C$5:$C$504)/60,2))`

Short forms for the post (reading only; tested in a scratch copy of the sample, LibreOffice):
- m:ss and h:mm:ss text to seconds (no checks): `=IF(LEN(TRIM(B5))-LEN(SUBSTITUTE(TRIM(B5),":",""))=2,LEFT(TRIM(B5),FIND(":",TRIM(B5))-1)*3600+MID(TRIM(B5),FIND(":",TRIM(B5))+1,2)*60+RIGHT(TRIM(B5),2),LEFT(TRIM(B5),FIND(":",TRIM(B5))-1)*60+RIGHT(TRIM(B5),2))` gave the sample total 12,124 s; it also takes "3:75" as 255 s without complaint, which is why the template has a Check column.
- m:ss only: `=VALUE(LEFT(TRIM(B5),FIND(":",TRIM(B5))-1))*60+VALUE(MID(TRIM(B5),FIND(":",TRIM(B5))+1,2))` (gets 1:02:03 wrong: 62 s).
- Show seconds as minutes:seconds: `=TEXT(C5/86400,"[m]:ss")`; as hours: `=TEXT(SUM(C5:C504)/86400,"[h]:mm:ss")`. 86,400 = seconds in a day; the brackets let minutes or hours run past 59 or 23.
- Fix a length that already became a time value (12:34 read as 12 h 34 min): `=TEXT(B5/60,"[m]:ss")` gave 12:34.

## Sample rows (fictional)
| Item | Length typed | Seconds | Length (m:ss) | Minutes | Check | Project |
|---|---|---|---|---|---|---|
| Ep. 12 trailer | 0:45 | 45 | 0:45 | 0.75 | OK | Podcast |
| Ep. 13 Pricing your first gig | 12:34 | 754 | 12:34 | 12.57 | OK | Podcast |
| Ep. 14 Live Q&A | 48:05 | 2,885 | 48:05 | 48.08 | OK | Podcast |
| Workshop replay | 1:02:03 | 3,723 | 62:03 | 62.05 | OK | Course |
| Intro sting | 0:07 | 7 | 0:07 | 0.12 | OK | Podcast |
| Module 2 full lesson | 75:10 | 4,510 | 75:10 | 75.17 | OK | Course |
| Bonus tip | " 3:20 " (spaces) | 200 | 3:20 | 3.33 | OK | Course |

Working parts on the sample: Colons 1 on every row except Workshop replay (2: parts 1 / 02 / 03); 12:34 splits as 12 and 34.

## Numbers the post may quote (LibreOffice recalculation of the shipped file)
- Lengths counted 7; **total 12,124 seconds = 202:04 (m:ss) = 3:22:04 (h:mm:ss)**; 202.07 minutes; 3.37 hours.
- Longest 75:10; shortest 0:07; average 28:52.
- Rows showing Check 0; typed below row 504 0; **CHECK OK**.
- Projects: Podcast 61:31 (61.52 min), Course 140:33 (140.55 min).

## Naive traps (scratch copy of the sample, plus one "3:75" row for the 8-row numbers; LibreOffice)
- `=TIMEVALUE(B5)*86400` reads hours:minutes: 0:45 = 2,700 s (45 minutes), 12:34 = 45,240 s (12 h 34 min), **48:05 = 300 s (48 hours wrapped to 0:05)**, 1:02:03 = 3,723 (right), 0:07 = 420, 75:10 = 11,400 (3 h 10 min), 3:20 = 12,000.
- 7 sample rows: **75,783 s vs 12,124 s** (shown 21:03 as h:mm). With 3:75 (= 15,300) added: **91,083 s vs 12,379 s** (parse that keeps 3:75), shown **1:18 in h:mm**, 25:18 in [h]:mm, 25:18:03 in [h]:mm:ss.
- Per-row `TEXT(TIMEVALUE(B5),"h:mm")`: 0:45, 12:34, 0:05, 1:02, 0:07, 3:10, 3:20 (and 4:15 for 3:75).
- `=SUM(B5:B11)` on the text column = 0; `=COUNT(B5:B11)` = 0.
- The total formatted without brackets: `TEXT(12124/86400,"mm:ss")` = **22:04** (hours dropped), "h:mm" 3:22, vs "[m]:ss" 202:04.
- `TIMEVALUE("0:"&TRIM(B5))*86400`: right for m:ss (75:10 = 4,510), error on 1:02:03, and 3:75 = 255.
- CSV import in LibreOffice (same 8 lengths): default import kept all as text; with detect special numbers on (en-US), 0:45 became 12:45:00 AM (45 minutes), 12:34 became 12:34:00 PM, 48:05 became 48:05:00, 75:10 became 75:10:00, 1:02:03 / 0:07 / 3:20 became times, 3:75 stayed text. Say this is LibreOffice's import, not Excel's or Sheets'.

## Edge results worth a Troubleshooting line (LibreOffice, all compared with the Python model)
- "3:75": Check: seconds 60 or more, left out; probe set with it shows total 12,124 (202:04) and CHECK Check.
- "3:5" and "1:2:3": Check: seconds need 2 digits. "1:60:00": minutes 60 or more. "1:002:03": minutes need 2 digits.
- "12.34": Check: dot, not colon (type 12:34). "12m 34s", "1h 30m": Check: no colon (point to the 1h 30m post: posts/ready/2026-11-09-team-01-convert-text-hours-minutes-1h-30m-to-minutes-find-mid-excel-google-sheets.md, check its live URL).
- A real time value in B (12:34 PM): "Check: time value, not text. As m:ss: 12:34"; 45 minutes as a time: "As m:ss: 0:45"; 48:05:00 (over a day) and the number 45: "Check: number, not text (type m:ss)"; -0.01: negative number.
- "-3:20": negative length; "1:02:03:04": too many colons; ":45", "45:", "::", "+3:20", "3 :20", "3:20.5", "1,000:00": not a whole number between colons.
- "  12:34  " = 754 (spaces trimmed); "007:05" = 425 (7:05); "0:00" counted as 0 (shortest becomes 0:00); "999:59" = 59,999.
- Item typed with no length: Check: no length. Fully blank row: blank.
- Over 24 hours: 30 x 59:59 = 107,970 s = 1799:30 = 29:59:30 (no wrap). 500 rows filled: 1,289,710 s = 21495:10 = 358:15:10, CHECK OK.
- Typed at row 505: N15 = 2 (A505 and B505), CHECK Check. Empty sheet: 0:00, CHECK OK.
- Project "Podcast " with a trailing space in column G is not added to Podcast; "PODCAST" is (match ignores case).

## How to use tab
11 numbered lines: inputs as text (12:34 = 12 min 34 s, 1:02:03 = h:mm:ss), why text, the working parts H:K, Seconds, Length and Minutes, the Check list, the time-value hint (retype as text or with an apostrophe), the totals, CHECK, projects (SUMIF, no * ? ~), and "12m 34s" / "1h 30m" not read here; then "Sample data is fictional...", "Checked in LibreOffice Calc only; not opened in Excel or Google Sheets.", "Google Sheets: File > Import > Upload this .xlsx." No pricing, billing or platform rules.

## Print
US Letter: Lengths landscape (10 pages, formula rows to 504, header row 4 repeated, fit to 1 page wide), How to use portrait 1 page; 11 pages; no error text in the PDF.

## Help links (functions used; Microsoft HEAD 200, Google titles checked; TIMEVALUE, TEXT, ROUND, REPT re-checked 12/04/2026)
- TIMEVALUE (trap only): https://support.microsoft.com/en-us/office/timevalue-function-0b615c12-33d8-4431-bf3d-f3eb6d186645 and https://support.google.com/docs/answer/3267350
- TEXT: https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c and https://support.google.com/docs/answer/3094139
- FIND: https://support.microsoft.com/en-us/office/find-findb-functions-c7912941-af2a-4bdf-a553-d0d89b0a0628 and https://support.google.com/docs/answer/3094126
- LEFT: https://support.microsoft.com/en-us/office/left-leftb-functions-9203d2d2-7960-479b-84c6-1ea52b99640c and https://support.google.com/docs/answer/3094079
- MID: https://support.microsoft.com/en-us/office/mid-midb-functions-d5f9e25c-d7d6-472e-b568-4ecb12433028 and https://support.google.com/docs/answer/3094129
- VALUE: https://support.microsoft.com/en-us/office/value-function-257d0108-07dc-437d-ae1c-bc2d3953d8c2 and https://support.google.com/docs/answer/3094220
- LEN: https://support.microsoft.com/en-us/office/len-lenb-functions-29236f94-cedc-429d-affd-b5e33d2c67cb and https://support.google.com/docs/answer/3094081
- SUBSTITUTE: https://support.microsoft.com/en-us/office/substitute-function-6434944e-a904-4336-a9b0-1e58df3bc332 and https://support.google.com/docs/answer/3094215
- TRIM: https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9 and https://support.google.com/docs/answer/3094140
- ROUND: https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c and https://support.google.com/docs/answer/3093440
- REPT: https://support.microsoft.com/en-us/office/rept-function-04c4d778-e712-43b4-9c15-d656582bb061 and https://support.google.com/docs/answer/3094134
- SUM: https://support.microsoft.com/en-us/office/sum-function-043e1c7d-7726-4e80-8f32-07b23e057f89 and https://support.google.com/docs/answer/3093669
- SUMIF: https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a712-1697a653039b and https://support.google.com/docs/answer/3093583
- COUNTIF: https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34 and https://support.google.com/docs/answer/3093480
- IF: https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2 and https://support.google.com/docs/answer/3093364
- IFERROR: https://support.microsoft.com/en-us/office/iferror-function-c526fd07-caeb-47b8-8bb6-63f3e417f611 and https://support.google.com/docs/answer/3093304
- ISNUMBER: https://support.microsoft.com/en-us/office/is-functions-0f2d7971-6019-40a0-a171-f2d869135665 and https://support.google.com/docs/answer/3093296
- MAX: https://support.microsoft.com/en-us/office/max-function-e0012414-9ac8-4b34-9a47-73e662c08098 and https://support.google.com/docs/answer/3094013
- MIN: https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152 and https://support.google.com/docs/answer/3094017
- COUNT: https://support.microsoft.com/en-us/office/count-function-a59cd7fc-b623-4d93-87a4-d23bf411294c and https://support.google.com/docs/answer/3093620
- AND: https://support.microsoft.com/en-us/office/and-function-5f19b2e8-e1df-4408-897a-ce285a19e9d9 and https://support.google.com/docs/answer/3093301
- OR: https://support.microsoft.com/en-us/office/or-function-7d17ad14-8700-4281-b308-00b131e22af0 and https://support.google.com/docs/answer/3093306
- COUNTA: https://support.microsoft.com/en-us/office/counta-function-7dc98875-d5c1-46f1-9a82-53f3219e2509 and https://support.google.com/docs/answer/3093991

## Hero (scripts/make-heroes.py)
Suggested: `render(short_sheet_copy(src, "Lengths", 11, "msd"), "Lengths", hide_cols="H:K", name="msd")` (check the helper's hide_cols syntax): header row 4 and the 7 sample rows, A:G, shows 12:34 = 754 s, 48:05 = 2,885 s, 1:02:03 shown as 62:03, and Total 202:04 / CHECK OK in E1:F2. Alternative: Totals block M4:N16.

Paths: builder SCR/builders/04_minutes_seconds_durations.py; harness SCR/t4/harness.py, SCR/t4/run.py (edge cases and random sets), SCR/t4/extra.py (clean sets and mutations); trap copy SCR/t4/trap/out/trap.xlsx; CSV test SCR/t4/csv; PDF SCR/t4/pdf/tidy-tabs-minutes-seconds-durations.pdf.
