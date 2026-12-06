---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-calculate-weighted-grade-when.html
title: How to Calculate a Weighted Grade When Some Scores Are Missing in Excel and Google Sheets
labels: excel-formulas, small-business, formulas
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with the divide-by-all-weights formula, the letter without ROUND and Final test weight changed to 25% so the weights add to 95%; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Calculate a weighted grade when some scores are blank or excused in Excel and Google Sheets by reweighting only graded work. Free template.
image_prompts: A home tutoring room table with a short stack of graded quiz papers marked in red pen, a manila folder of ungraded project packets, and a red pen resting on a three-ring binder, soft evening lamp light, handwriting blurred and unreadable
image_alt: Graded quiz papers in red pen beside a folder of ungraded projects
threads: Ungraded work quietly counting as zero.\nDivide by the weight that has a score, not by 100%. Ben's 85 and 78 on half the weight is 80.8, not 40.4.\nBlanks and "EX" are skipped, and a real 0 still counts.
---
Divide the weighted sum only by the weights that have a score. `=SUMPRODUCT($B$3:$E$3*ISNUMBER(B6:E6))` adds up the weight counted, and `=SUMPRODUCT($B$3:$E$3,B6:E6)/F6` gives the grade so far. A student with 85 and 78 on half the weight gets 80.8, not 40.4, while blanks and "EX" are skipped and a real 0 still counts.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only SUMPRODUCT, ISNUMBER, INDEX, MATCH, ROUND, COUNTA, COUNT and COUNTIF.

![Gradebook with category weights, blank and excused scores, reweighted averages, and letter grades](images/2026-12-05-team-04-weighted-grade-average-with-missing-scores-reweight-skip-blank-and-excused-sumproduct-isnumber-excel-google-sheets/weighted-grade-missing-scores-template.png) *Grades tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Grades** tab, type your categories in **B2:E2** (the sample uses Homework, Quizzes, Project, Final test).
2. Type each category's weight in **B3:E3** as a percent: 20%, 30%, 20%, 30% in the sample.
3. Check **F3**, which holds `=ROUND(SUM(B3:E3),6)=1`. It says TRUE when the weights add to 100%. If not, **G3** shows "Weights must add to 100%".
4. Type one student per row in **A6:A15** and the scores, 0 to 100, in **B6:E15**.
5. Leave a score cell blank when that work is not graded yet. Type **EX** when the student is excused from it. Type 0 only when the student earned a 0.
6. Column **F** (Weight counted) adds the weights of the categories that hold a number: `=IF(A6="","",SUMPRODUCT($B$3:$E$3*ISNUMBER(B6:E6)))`. ISNUMBER returns TRUE for a number and FALSE for a blank or text, so blanks and EX add nothing. See [Microsoft's SUMPRODUCT help](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e) and [Google's ISNUMBER help](https://support.google.com/docs/answer/3093296).
7. Column **G** (Weighted average) divides the weighted sum by that weight: `=IF(A6="","",IF(F6=0,"No scores",SUMPRODUCT($B$3:$E$3,B6:E6)/F6))`. A student with no scores yet shows "No scores" instead of a #DIV/0! error.
8. Column **H** (Letter) looks up the letter on the **Scale** tab: `=IF(ISNUMBER(G6),INDEX(Scale!$B$2:$B$6,MATCH(ROUND(G6,1),Scale!$A$2:$A$6,1)),"")`. MATCH with type 1 finds the highest minimum score at or below the average, so **Scale** must list the lowest score first. See [Google's MATCH help](https://support.google.com/docs/answer/3093378).
9. Column **I** (Check) shows "Check text" when a score cell holds text other than EX, such as n/a or a typo.
10. Read the class average in **G17** and the number of students with a Check in **G18**.

The grading scale, the weights and the rounding rule are the teacher's call (or the program's). The template uses a sample scale (90 A, 80 B, 70 C, 60 D) and rounds to 1 decimal before the letter. Change both to match your policy.

## Example

The sample data is fictional: a tutor's class of 10 students. Weights are Homework 20%, Quizzes 30%, Project 20%, Final test 30%.

| Student | Homework | Quizzes | Project | Final test | Weight counted | Weighted avg | Letter | Check |
|---|---|---|---|---|---|---|---|---|
| Ava | 92 | 88 | 95 | 90 | 100% | 90.8 | A | |
| Ben | 85 | 78 | | | 50% | 80.8 | B | |
| Chloe | 100 | 94 | 88 | | 70% | 94.0 | A | |
| Diego | 70 | 65 | 72 | 68 | 100% | 68.3 | D | |
| Emma | 88 | EX | 91 | | 40% | 89.5 | B | |
| Finn | | | | | 0% | No scores | | |
| Grace | 90 | 89.9 | 90 | | 70% | 90.0 | A | |
| Hannah | 0 | 80 | 75 | 82 | 100% | 63.6 | D | |
| Isaac | 76 | n/a | 80 | 74 | 70% | 76.3 | C | Check text |
| Julia | 98 | 101 | 96 | 97 | 100% | 98.2 | A | |

The class average in G17 is 83.5 (the 9 students with a number; Finn is left out). G18 shows 1. Julia's 101 is allowed, for extra credit.

## Troubleshooting

### The grade is far too low for a student with missing work
The formula divides by all the weights (100%) instead of the weight counted. In a LibreOffice copy, Ben's `SUMPRODUCT($B$3:$E$3,B7:E7)/SUM($B$3:$E$3)` gave 40.4, an F, because his ungraded Project and Final test counted as zeros. Divide by F7 instead to get 80.8.

### A real 0 is being skipped, or a blank is counting as 0
Only numbers count. A typed 0 is a number, so Hannah's 0 on Homework stays in her grade (63.6, a D). A blank cell is skipped. If a missed assignment should count as 0, type 0; if it should not count yet, leave it blank.

### Check text: n/a or another note in a score cell
Isaac's Quizzes cell says n/a. Text is left out like a blank, so his grade (76.3) uses 70% of the weight, and column I flags the row. Use EX for excused work, leave it blank for not graded, or type the score.

### The letter is B but the average shows 90.0
Grace's average is 89.957, which displays as 90.0. The template rounds to 1 decimal inside MATCH, `ROUND(G12,1)`, so she gets an A. In a LibreOffice copy without ROUND, MATCH used 89.957 and returned B. Whether 89.95 rounds up is your policy, so set the ROUND to match it, or remove it.

### Weights must add to 100%
F3 is FALSE when B3:E3 does not add to 100%. In a copy with Final test set to 25%, F3 turned FALSE and G3 showed the message. The ROUND in F3 is there so a tiny decimal difference in the sum does not count as a mismatch.

## Template

[Download the .xlsx](templates/tidy-tabs-weighted-grade-missing-scores.xlsx)

**Grades** holds the categories and weights in **B2:E3**, the weight check in **F3:G3**, 10 student rows (**6** to **15**) with Weight counted, Weighted average, Letter and Check in **F:I**, and the class average and Check count in **G17:G18**. **Scale** lists the minimum score and letter in **A2:B6**, lowest first. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas.

Delete the sample names and scores in A6:E15, then type your own class.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
