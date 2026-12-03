---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-score-agree-and-disagree-survey.html
title: How to Score Agree and Disagree Survey Answers in Excel and Google Sheets
labels: excel-formulas, google-sheets, customers, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 231 workbooks and 392,469 cell comparisons, 0 mismatches, 0 error values, plus the sample, the "*agree*" and AVERAGE trap copies and the edge cases described in the post. Not opened in Excel or Google Sheets. The wildcard, AVERAGE, trailing-space and lower-case results were seen in LibreOffice Calc only.
search_description: Score Strongly agree to Strongly disagree text answers with SUMPRODUCT and COUNTIF for a real average and top-2-box percent. Free template.
image_prompts: A small pottery studio workbench after a weekend class, a stack of filled-in paper feedback cards with pencil marks in tick boxes, a freshly glazed blue ceramic bowl drying on a wooden board, a clay-dusted sponge and a cup of pencils nearby, natural daylight from a high window, realistic photo, no screens, no readable text, no logos
image_alt: Stack of filled paper feedback cards beside a glazed ceramic bowl on a studio bench
threads: 81.8% agreed. Except they didn't.\nCOUNTIF "*agree*" also counts Disagree and Strongly disagree. The real top-2-box was 55.6%.\nScore each label on a Scale tab and let SUMPRODUCT(COUNTIF(...)) do the averaging.
---
List your answer labels and scores on a Scale tab (Strongly disagree = 1 up to Strongly agree = 5 in **A5:B9**), then count a question's answers on the scale with `=SUMPRODUCT(COUNTIF(Responses!B$5:B$504,Scale!$A$5:$A$11)*(Scale!$D$5:$D$11="OK"))` in **B5** and average them with `=ROUND(SUMPRODUCT(COUNTIF(Responses!B$5:B$504,Scale!$A$5:$A$11)*Scale!$C$5:$C$11)/B5,2)`. Top-2-box is `=SUMPRODUCT(COUNTIF(Responses!B$5:B$504,Scale!$A$5:$A$11)*(Scale!$E$5:$E$11="Top 2"))/B5`, so blanks, N/A and typos stay out of the base.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (231 workbooks, 392,469 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post.

![Survey summary with answered count, average score, top-2-box percent and bars per question](images/2026-12-02-team-03-survey-agree-disagree-answers-to-scores-average-and-top-2-box-percent-sumproduct-countif-excel-google-sheets/survey-agree-disagree-scores-template.png) *Summary tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The sheet counts and averages answers; it does not test whether a difference between questions is meaningful, so read the average next to the top-2-box. The steps are the same in Excel and Google Sheets.

1. On the **Scale** tab, type each answer label in **A5:A11** and its score in **B5:B11**. Use 4 to 7 labels in any order; the sample uses five rows.
2. Type the label your form uses for skipped questions in **B13** (the sample uses N/A).
3. Read **Label check** in column **D**. It shows OK, or a problem such as "Check: extra space in label" or "Check: score listed twice". Only OK rows count, through **Score used** in column **C** (`=IF(D5="OK",B5,0)`).
4. Column **E** marks the two highest scores Top 2 and the two lowest Bottom 2, using LARGE and SMALL on **B5:B11**.
5. On the **Responses** tab, type or paste each question's text in **B4:K4** (up to 10 questions) and one reply per row in rows 5 to 504, with a timestamp or name in **A**.
6. Column **N** (Row check) shows "Check: answer not on the scale" when a row holds an answer that is not a Scale label or the skip answer.
7. On the **Summary** tab, each question gets one row in **A5:A14**. **Answered** in **B** counts each Scale label once with COUNTIF and adds the counts with SUMPRODUCT. See the SUMPRODUCT help from [Microsoft](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e) or [Google](https://support.google.com/docs/answer/3094294).
8. **Average score** in **C** multiplies each label count by its score and divides by Answered, rounded to 2 decimals. **Top-2-box** in **D** and **Bottom-2-box** in **E** divide the Top 2 and Bottom 2 counts by the same Answered.
9. **F** counts skipped answers, **G** blank cells and **H** answers not on the scale (`=COUNTA(Responses!B$5:B$504)-B5-F5`). **I** draws a bar with REPT, and **J:P** count each label.
10. Read **CHECK** in **B25**, also shown in **I1**. It says OK when nothing is off the scale, the label counts match Answered, 4 to 7 Scale labels are OK, no Scale row shows Check and nothing is typed below row 504.

## Example

The replies are fictional: 12 answers to a pottery studio's fall wheel-throwing class feedback form, sent between 11/18/2026 and 11/24/2026.

| Question | Answered | Average | Top-2-box | N/A | Blank | Not on scale |
|---|---|---|---|---|---|---|
| The class was worth the price | 9 | 3.44 | 55.6% | 1 | 1 | 1 |
| The instructor explained each step clearly | 11 | 4.45 | 90.9% | 0 | 1 | 0 |
| The studio had the tools I needed | 11 | 3.27 | 45.5% | 1 | 0 | 0 |
| I would sign up for another class | 11 | 4.27 | 81.8% | 0 | 1 | 0 |

CHECK says Check on purpose: the reply from 11/20/2026 9:14 AM has "Agree " with a trailing space in the first question, so Responses **N11** shows "Check: answer not on the scale". After fixing it to "Agree", the first question shows 10 answered, an average of 3.50 and a top-2-box of 60.0%, and CHECK says OK.

The usual shortcuts give different numbers. In a LibreOffice copy of the sample, first question:

| Formula | Result | Template |
|---|---|---|
| `=COUNTIF(B5:B504,"*agree*")/COUNTA(B5:B504)` | 81.8% (9 / 11) | 55.6% top-2-box |
| `=AVERAGE(B5:B504)` | #DIV/0! | 3.44 |
| Top 2 count over COUNTA | 45.5% (5 / 11) | 55.6% |
| Score total over COUNTA | 2.82 | 3.44 |

The wildcard also counted two Disagree answers, one Strongly disagree and the "Agree ". On the third question it gave 66.7% against 45.5%.

## Troubleshooting

### Agreement looks far too high
A formula such as `COUNTIF(B5:B504,"*agree*")` matches any answer containing "agree", including Disagree and Strongly disagree. In LibreOffice it turned 55.6% into 81.8% on the sample. Count the top two labels by their exact text, as column **D** does.

### AVERAGE shows #DIV/0!
The answer cells hold text like "Agree", not numbers, and AVERAGE skips text. In LibreOffice `=AVERAGE(B5:B504)` gave #DIV/0! on every sample question. Use the Average score column, which scores each label from the Scale tab. See [AVERAGE in Microsoft help](https://support.microsoft.com/en-us/office/average-function-047bac88-d466-426c-a32b-8f33eb960cf6).

### Not on scale shows 1 or more
An answer does not match any Scale label: often a trailing space ("Agree "), a double space, a typed number such as 4 or a label from another scale. Find the rows showing Check in Responses column **N** and retype the answer. In LibreOffice a lower-case "agree" still matched Agree.

### A whole label is not being counted
Look at Scale column **D**. A label with an extra space, a score typed as text, a label listed twice or a repeated score shows Check, and that row adds nothing to Answered, Average or the box percents until you fix it.

### Skipped (N/A) shows 0 when people chose N/A
**B13** must match the skip answer exactly as your form exports it, such as "Not applicable". If **B13** matches a Scale label, **D13** shows "Check: also a scale label" and skips are not counted.

## Template

[Download the .xlsx](templates/tidy-tabs-survey-rating-scores.xlsx)

**Summary** scores up to 10 questions in rows 5 to 14, with totals and CHECK in **A16:B25**. **Responses** takes 500 replies in rows 5 to 504 with a row check per reply. **Scale** holds up to 7 labels and the skip answer. **How to use** explains each formula. Every tab prints on US Letter, landscape for the data tabs.

To reuse it, clear Responses A5:K504, type your question text in **B4:K4**, set your labels on the Scale tab and paste in your replies.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
