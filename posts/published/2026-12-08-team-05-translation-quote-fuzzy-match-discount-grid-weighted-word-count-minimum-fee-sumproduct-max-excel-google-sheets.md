---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-quote-translation-job-with-fuzzy.html
title: How to Quote a Translation Job With Fuzzy Match Discounts in Excel and Google Sheets
labels: excel-formulas, small-business, pricing
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with discounts typed in the pay % row, a pay % typed as 25 instead of 25%, a blank pay %, only new words, only repetitions, a blank row between files, a $0.00 minimum, repetitions at 0%, a file with 0 words, a count typed as text, a negative count, counts without a file name, both minimum modes, 50 full rows and 200 random sets checked against a Python model; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Quote a translation job with fuzzy match discounts in Excel and Google Sheets: weighted word count from your rate grid and a minimum fee. Free template.
image_prompts: A freelance translator's desk corner with a thick bilingual dictionary lying open, a printed product catalog with pencil marks in the margins, and a pair of reading glasses resting on a stack of sticky-note-tagged pages, soft window light, no people, all writing blurred and unreadable, no logos
image_alt: Open bilingual dictionary beside a marked up printed catalog and reading glasses
threads: The fuzzy match grid says 75% off. The cell wants 25%.\nType the share you charge, or the quote drops from $970.37 to $486.38.\nBand words times pay % with SUMPRODUCT: 8,621 words become 6,467.05 weighted words.
---
Multiply each match band's word count by the share of your rate you charge for it with `=SUMPRODUCT(B10:G10,$B$6:$G$6)` to get weighted words, then price each file with `=ROUND(I10*$B$1,2)` and apply the minimum with `=MAX($B$2,J10)`. In the sample, 8,621 words in four files come to 6,467.05 weighted words and $970.37 at $0.14 a word with a $75.00 minimum per file.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post. The formulas use only SUMPRODUCT, ROUND, MAX, SUM, COUNT, COUNTA, COUNTIF, IF, OR, ISNUMBER, ISTEXT and N.

![Quote tab weighting four files by fuzzy match band with a $75 minimum per file](images/2026-12-08-team-05-translation-quote-fuzzy-match-discount-grid-weighted-word-count-minimum-fee-sumproduct-max-excel-google-sheets/translation-fuzzy-match-quote-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Quote** tab, type your full rate for a new word in **B1** and your minimum fee in **B2**. Type 0 in B2 if you have no minimum.
2. In **B3**, pick **Each file** or **Whole job**. This decides which total becomes the quote.
3. In **B5:G5**, type your match band names. The template starts with Repetitions, 100%, 95-99%, 85-94%, 75-84% and No match.
4. In **B6:G6**, type the pay % for each band: the share of the full rate you charge, not the discount. If your grid says 75% off, type 25%. Row 7 shows the discount (1 - pay %) so you can compare it with your grid.
5. Check **H6**. It says OK when every band has a pay % and none is over 100% or negative.
6. Type one row per file starting in row 10: **A** File name, then the word count for each band in **B:G**, copied from your analysis report. There is room for 50 files, rows 10 to 59.
7. Column **H** adds the total words. Column **I** (Weighted words) is `=IF(OR(H10="",H10=0),"",SUMPRODUCT(B10:G10,$B$6:$G$6))`: each band's words times its pay %, added up. See [Microsoft's SUMPRODUCT help](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e).
8. Column **J** (Fee at rate) is `=IF(I10="","",ROUND(I10*$B$1,2))`, rounded to the cent. See [Microsoft's ROUND help](https://support.microsoft.com/en-us/office/round-function-c018c5d8-40fb-4053-90b1-b3e7f61a213c).
9. Column **K** (Fee with per-file minimum) is `=IF(J10="","",MAX($B$2,J10))`. MAX keeps a small file from going below your minimum.
10. Read the summary in **N9:O20**. **O14** is the total with the minimum on each file, **O15** is `=IF(O10=0,0,MAX($B$2,O13))` with one minimum for the whole job, and **O16** is the quote that B3 picks.
11. Read column **L** (Check) and **O20** for OK.

## Example

The sample data is fictional: one translator, $0.14 a word, a $75.00 minimum and four year-end files. The grid pays 25% for Repetitions and 100% matches, 60% for 95-99% and 85-94%, and 100% for 75-84% and No match.

| File | Total words | Weighted words | Fee at rate | Fee with minimum |
|---|---|---|---|---|
| Product catalog | 6,340 | 4,473.00 | $626.22 | $626.22 |
| Website FAQ | 1,500 | 1,386.75 | $194.15 | $194.15 |
| Gift card terms | 361 | 187.30 | $26.22 | $75.00 |
| Holiday email | 420 | 420.00 | $58.80 | $75.00 |
| Total | 8,621 | 6,467.05 | $905.39 | $970.37 |

The Gift card terms file has 361 words, but 210 of them are 100% matches and 12 are repetitions, so it comes to 187.30 weighted words and $26.22. The minimum lifts it to $75.00. The Holiday email is all new words, $58.80, and also rises to $75.00.

The summary shows the three totals side by side:

| Summary | Value |
|---|---|
| O13 Total at rate (no minimum) | $905.39 |
| O14 Total with the minimum on each file | $970.37 |
| O15 Total with one minimum for the whole job | $905.39 |
| O17 All words at the full rate | $1,206.94 |

With B3 on Each file, O16 shows $970.37 and O18 shows $236.57 less than the full rate. Switch B3 to Whole job and O16 shows $905.39, because the job as a whole is far above $75.00.

The bands, pay percents, rate and minimum are your own. This sheet applies your grid and gives no pricing advice. If you need a word count from text in a cell first, see [how to count words in a cell](https://tidytabs.blogspot.com/2026/11/how-to-count-words-in-cell-in-excel-and.html).

## Troubleshooting

### The quote is about half of what it should be
You typed the discount in row 6 instead of the pay %. In a LibreOffice copy with 75%, 75%, 40%, 40%, 0% and 0% in B6:G6, the weighted words dropped to 2,153.95 and the total with the per-file minimum was $486.38 instead of $970.37. Row 6 wants the share you charge: 75% off is 25%.

### The total equals every word at the full rate
You multiplied the total words by the rate and skipped the grid. In the sample that gives $1,206.94 (O17), not $970.37. Use the weighted words in column I. The same SUMPRODUCT pattern is how you [calculate a weighted average cost](https://tidytabs.blogspot.com/2026/10/how-to-calculate-weighted-average-cost.html).

### H6 says Check: pay % over 100%
A pay % was typed as 25 instead of 25%. In a copy with that change, the total jumped to $5,596.14 and O20 showed "Check the pay % grid". Retype it as 25%. A blank band shows "Check: a pay % in every band".

### A file is missing from the totals
A word count was typed or pasted as text, such as "420" stored as text. Column L shows "Check: word counts must be numbers" and the file is left out; in the sample copy the total fell to $895.37. Retype the number. Column L also flags a negative count, counts without a file name, and a file with 0 words.

### O16 is blank
B3 holds something other than Each file or Whole job, such as "Per file". O20 shows "Check B3: Each file or Whole job". Pick one of the two.

## Template

[Download the .xlsx](templates/tidy-tabs-translation-fuzzy-match-quote.xlsx)

**Quote** has your rate, minimum and minimum mode in **B1:B3**, the band names and pay % in **B5:G6**, the discount in row 7 and the grid check in **H6**. File rows **10** to **59** have yellow inputs in **A:G**, with Total words, Weighted words, Fee at rate, Fee with per-file minimum and Check in **H:L**. The summary is in **N9:O20**. **How to use** explains each column. Yellow cells are for typing; gray cells hold formulas. The sheet prints Landscape on US Letter.

Delete the yellow sample rows, then type the counts from your own analysis report.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
