---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-find-how-many-days-each-job.html
title: How to Find How Many Days Each Job Spent in Each Stage in Excel and Google Sheets
labels: excel-formulas, small-business, dates, orders
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
image_prompts: A small sign shop workroom, a large printed vinyl banner half rolled on a worktable, a wall rack of paper job tickets clipped in a row of colored stages, a stack of blank aluminum yard signs leaning against the bench, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Sign shop worktable with a rolled vinyl banner and job tickets clipped on the wall
search_description: Find how many days each job spent in each stage in Excel and Google Sheets from a plain status log: averages, the slowest stage and jobs waiting now.
threads: A status log that subtracts the next row's date will lie to you.\nThat row usually belongs to another job, which is how Production came out at 0.4 days.\nKey each row as job|step, like 1041|2, and MATCH the same job's next step. Production is really 7.8 days, the slowest stage.
---
Number each job's rows with a running `COUNTIF($A$5:A5,A5)`, join job and step into a key such as 1041|2, and look up the same job's next date with `INDEX/MATCH` on job & "|" & (step + 1); days in that stage = next date - this date, and a stage with no next step counts to your as-of date. In the sample sign shop log, Production averages 7.8 days and is the slowest stage.

> Works in: Excel 2019 or later, Excel for Microsoft 365 and Google Sheets, with steps from Microsoft and Google help pages. The template was checked only in LibreOffice Calc 24.2.7.2 on Linux (sample data, edge cases and 200 random sets against a Python model), not in Excel or Google Sheets.

![Stages tab with average and longest days per stage beside a dated job log](images/2026-12-13-team-01-job-status-log-days-in-each-stage-next-step-same-job-key-index-match-slowest-stage-jobs-in-stage-now-averageifs-excel-google-sheets/job-stage-days-template.png) *The Stages and Log tabs of the template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Stages** tab, type your as-of date in **B1** (today, or the date you check) and your final stage in **B2** ("Picked up" in the sample).
2. Type your stages in order in **A5:A14**: Design, Client review, Production, Ready, Picked up.
3. On the **Log** tab, add one row each time a job moves, from row **5**: **A** Job #, **B** Stage (dropdown from the Stages list) and **C** Date entered, like 11/02/2026. Add rows at the bottom in date order; jobs can be mixed.
4. Column **D** numbers each job's rows 1, 2, 3: `=IF(A5="","",COUNTIF($A$5:A5,A5))`.
5. Column **E** builds the key: `=IF(A5="","",A5&"|"&D5)`, so job 1041's second row is 1041|2.
6. Column **F** finds the date this job left the stage: `=IF(A5="","",IFERROR(INDEX($C$5:$C$404,MATCH(A5&"|"&(D5+1),$E$5:$E$404,0)),""))`. MATCH looks for the same job's next step wherever it sits in the log. See [Microsoft's MATCH help](https://support.microsoft.com/en-us/office/match-function-e8dffd45-c762-47d6-bf89-533f4a37673a) or [Google's MATCH help](https://support.google.com/docs/answer/3093378).
7. Column **G** is the finished stay, `F5-C5`. Column **H** is days so far for a job's current stage: as-of date minus date entered (blank for the final stage).
8. Back on **Stages**, **D5** averages the finished stays: `=IF(N(C5)=0,"",ROUND(AVERAGEIFS(Log!$G$5:$G$404,Log!$B$5:$B$404,A5,Log!$G$5:$G$404,">=0"),1))`. See [Microsoft's AVERAGEIFS help](https://support.microsoft.com/en-us/office/averageifs-function-48910c45-1fc0-4389-a028-f7c5c3001690).
9. **F5** counts jobs in that stage now with `COUNTIFS` on column H, and **B16** names the slowest stage: `=IF(COUNT(D5:D14)=0,"",INDEX(A5:A14,MATCH(MAX(D5:D14),D5:D14,0)))`.
10. Check **B19** on Stages. OK means every log row passed.

Days are calendar days, not business days.

## Example

The sample shop, jobs and dates are fictional: 24 log rows for jobs 1041 to 1046, as of 12/11/2026.

Job 1041's rows sit far apart, but the key pairs each with its next step:

| Key | Stage | Date entered | Left this stage on | Days |
|---|---|---|---|---|
| 1041\|1 | Design | 11/02/2026 | 11/05/2026 | 3 |
| 1041\|2 | Client review | 11/05/2026 | 11/12/2026 | 7 |
| 1041\|3 | Production | 11/12/2026 | 11/18/2026 | 6 |
| 1041\|4 | Ready | 11/18/2026 | 11/23/2026 | 5 |
| 1041\|5 | Picked up | 11/23/2026 | | |

The Stages tab sums it up:

| Stage | Finished stays | Average days | Longest | In this stage now | Oldest now (days) |
|---|---|---|---|---|---|
| Design | 6 | 4.0 | 6 | 0 | |
| Client review | 5 | 7.0 | 13 | 1 | 1 |
| Production | 4 | 7.8 | 11 | 1 | 9 |
| Ready | 3 | 7.3 | 10 | 1 | 2 |
| Picked up | 0 | | | 0 | |

**B16** shows Production, and **B17** shows 3 jobs in a stage now. Job 1045 was approved and sent to Production the same day, 12/02/2026, so its Client review stay is 0 days and still counts.

On **Jobs**, 1041, 1042 and 1043 were picked up after 21, 31 and 32 days. Job 1044 has been open 25 days so far.

The wrong way: a scratch copy that subtracted the next row's date from this row's date mixed jobs together. It gave Design 1.7, Client review 2.2, Production 0.4 and Ready 2.5, so Production looked like the fastest stage and Ready the slowest.

## Troubleshooting

### Production looks like it takes less than a day
You subtracted the date on the next row of the log. That row usually belongs to another job, which is how the scratch copy got 0.4 days for Production. Match on the same job's next step with the key in column **E** instead.

### Client review is 8.8 days and job 1045 is in two stages at once
You used `MINIFS` to find the first later date for the job. It skips a move made on the same day, so 1045's 0-day Client review vanished and that row counted as "now" in Client review and Production. The step number in column **D** keeps same-day moves in order.

### A row says "Check: date before this job's previous step"
The row was typed late, after a later step of the same job. The row before it then shows "next step dated earlier (days below 0)" and is left out of the averages. Insert the late row in date order.

### A row says "Check: stage not on the Stages list"
The stage has a typo or a trailing space, like "Design ". Pick the stage from the dropdown so it matches **A5:A14** exactly.

### A job finished but shows Open, or a row says "Check: row after the final stage"
Someone logged a step after Picked up, so the job is no longer at its final stage. Delete the extra row, or move the final stage to the end of the job. A job # typed as text also gets a Check; retype it as a number.

## Template

[Download the .xlsx](templates/tidy-tabs-job-stage-days.xlsx)

**Log** has 400 rows (5 to 404): yellow inputs in **A:C**, gray formulas and Check in **D:I**. For more rows, insert them above the last row so every range grows.

**Stages** has **B1:B2**, up to 10 stages in **A5:A14**, and per stage: Rows in log, Finished stays, Average days, Longest, In this stage now and Oldest now. **B16:B19** hold the slowest stage, jobs in a stage now and the Checks.

**Jobs** lists each job # once with its current stage, total days and Done or Open, plus a summary in **J4:K9**.

Type over the yellow sample cells with your own jobs. The sheet counts days in your log and makes no promise about turnaround times. Log and Jobs print in Landscape and Stages in Portrait, all on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
