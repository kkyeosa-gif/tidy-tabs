---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-add-up-minutes-and-seconds-in.html
title: How to Add Up Minutes and Seconds in Excel and Google Sheets
labels: excel-formulas, small-business, time-tracking
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 262 workbooks and 1,055,860 cell comparisons, 0 mismatches, 0 error values, plus the sample, the TIMEVALUE trap copy, the CSV import and the edge cases described in the post. Not opened in Excel or Google Sheets. TIMEVALUE reading 12:34 as 12 hours 34 minutes, 48:05 wrapping to 0:05 and the CSV import turning lengths into times were seen in LibreOffice Calc only.
search_description: Add up video and audio lengths typed as mm:ss in Excel and Google Sheets: convert to seconds, total with [m]:ss and flag bad entries. Free template.
image_prompts: A home podcast studio corner with a microphone on a boom arm, closed-back headphones resting on a stack of handwritten episode note cards, and a stopwatch lying beside them, realistic photo, no screens, no readable text, no logos
image_alt: Podcast microphone and headphones beside a stopwatch and stacked episode note cards
threads: Typed 12:34 for a clip and TIMEVALUE read it as 12 hours 34 minutes?\nKeep lengths as text, split at the colon with LEFT, MID and FIND, and add up seconds.\nThen =TEXT(SUM(C5:C504)/86400,"[m]:ss") shows 202:04 instead of 22:04.
---
Keep each length as text, such as 12:34, and turn it into seconds with `=VALUE(LEFT(TRIM(B5),FIND(":",TRIM(B5))-1))*60+VALUE(MID(TRIM(B5),FIND(":",TRIM(B5))+1,2))`. Then show the total with `=TEXT(SUM(C5:C504)/86400,"[m]:ss")`, so 12:34 always counts as 12 minutes 34 seconds and a total past an hour reads 202:04 instead of starting over. The template's full formula also reads h:mm:ss lengths such as 1:02:03.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (262 workbooks, 1,055,860 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post. The template uses no TIMEVALUE and no newer functions such as TEXTSPLIT or LET.

![Podcast and course clip lengths converted to seconds and minutes, totaling 202 minutes](images/2026-12-04-team-04-add-up-minutes-and-seconds-video-and-audio-lengths-text-mm-ss-to-seconds-left-mid-find-excel-google-sheets/add-up-minutes-seconds-lengths-template.png) *Lengths tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets. The template does the work in helper columns, so each piece can be checked on its own.

1. On the **Lengths** tab, type one clip per row in rows 5 to 504: item in **A**, length in **B**, project in **G** (optional). Column B is formatted as text, so 12:34 stays the characters 12:34.
2. Type minutes and seconds as m:ss (12:34, 0:45, 75:10) and anything with hours as h:mm:ss (1:02:03). Seconds always take 2 digits.
3. Column **H** counts the colons: `=IF(OR(ISNUMBER(B5),TRIM(B5)=""),"",LEN(TRIM(B5))-LEN(SUBSTITUTE(TRIM(B5),":","")))`. One colon means m:ss, two mean h:mm:ss. See [Microsoft's SUBSTITUTE help](https://support.microsoft.com/en-us/office/substitute-function-6434944e-a904-4336-a9b0-1e58df3bc332).
4. Columns **I:K** split the text at the colons with LEFT, MID and FIND. **I** is `=IF(N(H5)=0,"",LEFT(TRIM(B5),FIND(":",TRIM(B5))-1))`, the part before the first colon. **K** takes everything after the last colon. See [Google's FIND help](https://support.google.com/docs/answer/3094126) and [Google's MID help](https://support.google.com/docs/answer/3094129).
5. Column **F** checks each length before it is added: seconds need 2 digits, seconds and minutes stay under 60, only digits between the colons. It shows OK or a reason starting with "Check".
6. Column **C** turns the parts into whole seconds, but only when F says OK: `=IF(F5<>"OK","",IF(H5=1,VALUE(I5)*60+VALUE(K5),VALUE(I5)*3600+VALUE(J5)*60+VALUE(K5)))`.
7. Column **D** shows the length back as minutes:seconds with `=IF(C5="","",TEXT(C5/86400,"[m]:ss"))`. 86,400 is the number of seconds in a day, and the square brackets let the minutes run past 59. Column **E** gives decimal minutes with `ROUND(C5/60,2)`. See [Microsoft's TEXT help](https://support.microsoft.com/en-us/office/text-function-20d5ac4d-7b94-49fd-bb38-93d29371225c).
8. Read the totals in **M4:N16**: total seconds in **N6**, `=TEXT(N6/86400,"[m]:ss")` in **N7**, the same with `"[h]:mm:ss"` in **N8**, plus decimal minutes and hours, longest, shortest and average. **F1** repeats the m:ss total.
9. For totals per show or course, type project names in **M21:M28**. Column N adds them with SUMIF.
10. Read **CHECK** in **N16** (also in **F2**). It says OK when no row shows Check and nothing is typed below row 504.

Building your own sheet without the Check column? This shorter formula reads both m:ss and h:mm:ss:

`=IF(LEN(TRIM(B5))-LEN(SUBSTITUTE(TRIM(B5),":",""))=2,LEFT(TRIM(B5),FIND(":",TRIM(B5))-1)*3600+MID(TRIM(B5),FIND(":",TRIM(B5))+1,2)*60+RIGHT(TRIM(B5),2),LEFT(TRIM(B5),FIND(":",TRIM(B5))-1)*60+RIGHT(TRIM(B5),2))`

It gave the same 12,124 seconds on the sample in LibreOffice. It also took a typo like 3:75 as 255 seconds without complaint, which is why the template checks first. The m:ss-only formula from the top read 1:02:03 as 62 seconds.

## Example

The sample data is fictional: a podcast and online course creator.

| Item | Length typed | Seconds | Length (m:ss) | Minutes | Check | Project |
|---|---|---|---|---|---|---|
| Ep. 12 trailer | 0:45 | 45 | 0:45 | 0.75 | OK | Podcast |
| Ep. 13 Pricing your first gig | 12:34 | 754 | 12:34 | 12.57 | OK | Podcast |
| Ep. 14 Live Q&A | 48:05 | 2,885 | 48:05 | 48.08 | OK | Podcast |
| Workshop replay | 1:02:03 | 3,723 | 62:03 | 62.05 | OK | Course |
| Intro sting | 0:07 | 7 | 0:07 | 0.12 | OK | Podcast |
| Module 2 full lesson | 75:10 | 4,510 | 75:10 | 75.17 | OK | Course |
| Bonus tip | " 3:20 " (spaces) | 200 | 3:20 | 3.33 | OK | Course |

Total: 12,124 seconds, shown as 202:04 in m:ss, 3:22:04 in h:mm:ss, 202.07 minutes or 3.37 hours. Longest 75:10, shortest 0:07, average 28:52. Podcast adds to 61:31 and Course to 140:33. CHECK says OK.

The usual shortcut is TIMEVALUE, which [Microsoft](https://support.microsoft.com/en-us/office/timevalue-function-0b615c12-33d8-4431-bf3d-f3eb6d186645) and [Google](https://support.google.com/docs/answer/3267350) describe as turning text into a time of day. In a LibreOffice copy of the sample, `=TIMEVALUE(B5)*86400` read each length as hours:minutes:

| Length typed | Template | TIMEVALUE |
|---|---|---|
| 0:45 | 45 s | 2,700 s (45 minutes) |
| 12:34 | 754 s | 45,240 s (12 h 34 min) |
| 48:05 | 2,885 s | 300 s (48 hours wrapped to 0:05) |
| 75:10 | 4,510 s | 11,400 s (3 h 10 min) |
| 7 rows total | 12,124 s | 75,783 s |

`=SUM(B5:B11)` on the text column itself returned 0 there, because text is not added.

## Troubleshooting

### The total shows 22:04 instead of 202:04
The format has no brackets. In LibreOffice, `TEXT(12124/86400,"mm:ss")` dropped the 3 hours and gave 22:04. Use `"[m]:ss"`, or `"[h]:mm:ss"` for 3:22:04. For totals of hours, see [How to Sum Hours Over 24 in Excel and Google Sheets](https://tidytabs.blogspot.com/2026/10/how-to-sum-hours-over-24-in-excel-and.html).

### Check: time value, not text
The cell holds a time, not the text 12:34, often from a paste or an import. In LibreOffice, a CSV import with special numbers detected turned 12:34 into 12:34:00 PM and 0:45 into 12:45:00 AM; the default import kept them as text. The Check message shows the length it guesses, such as "As m:ss: 12:34". Retype it, or type an apostrophe first ('12:34).

### Check: seconds 60 or more
A typo such as 3:75. The row is left out of the total until you fix it. "Seconds need 2 digits" catches 3:5, and "minutes 60 or more" catches 1:60:00.

### Check: no colon, or dot, not colon
The length was typed as 12.34 or 12m 34s. Retype it as 12:34. For a column of text like 1h 30m, use [How to Convert Text Like 2h 30m Into Minutes in Excel and Google Sheets](https://tidytabs.blogspot.com/2026/11/how-to-convert-text-like-2h-30m-into.html).

### A project total is missing a clip
Column G has a trailing space, such as "Podcast ". In LibreOffice it was not added to Podcast, while "PODCAST" was (the match ignores case). Delete the space.

## Template

[Download the .xlsx](templates/tidy-tabs-minutes-seconds-durations.xlsx)

**Lengths** holds 500 rows with Seconds, Length (m:ss), Minutes, Check and the working parts in **H:K**, the totals and CHECK in **M4:N16**, and 8 project totals in **M20:O28**. **How to use** explains each column. Prints on US Letter, Lengths in landscape.

Clear A5:B504 and G5:G504 on Lengths, then type your own lengths.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
