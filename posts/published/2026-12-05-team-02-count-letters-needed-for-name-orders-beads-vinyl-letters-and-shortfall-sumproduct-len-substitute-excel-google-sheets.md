---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-count-how-many-of-each-letter.html
title: How to Count How Many of Each Letter You Need for Name Orders in Excel and Google Sheets
labels: excel-formulas, small-business, inventory
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with its fictional sample, plus scratch copies with the COUNTIF "*A*" shortcut, the formulas without UPPER, a Qty of 2.5 and a Qty typed as the text "2"; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Count how many of each letter your name orders need, times quantity, and see which letters to reorder in Excel and Google Sheets. Free template.
image_prompts: A home craft studio workbench with a divided plastic organizer tray of white alphabet letter beads, a few half-strung bracelets on elastic cord, and small zip bags sorted for orders, bright daylight from a side window, letters on beads too small and blurred to read
image_alt: Divided tray of alphabet beads with half-strung bracelets and small order bags
threads: Your name orders need 11 A's, not 7.\nCOUNTIF "*A*" counts names that contain an A and ignores Qty.\nLEN minus LEN(SUBSTITUTE(...)) counts every copy in every name, times the order quantity.
---
Next to each letter A to Z, count every copy of it in every name, times the order quantity, with `=SUMPRODUCT((LEN(UPPER(Orders!$B$5:$B$34))-LEN(SUBSTITUTE(UPPER(Orders!$B$5:$B$34),A2,"")))*Orders!$C$5:$C$34)`. Then `=IF(ISNUMBER(C2),MAX(0,B2-C2),"")` shows how many of that letter you are short. A COUNTIF with `"*A*"` counts orders, not letters, so it finds 7 A's where the fictional sample needs 11.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with the COUNTIF shortcut, the formulas without UPPER, a decimal Qty and a text Qty were recalculated there, and every expected value matched. Excel and Google Sheets were not opened for this post.

![Name orders with letter counts next to a per-letter needed, on hand, and shortfall table](images/2026-12-05-team-02-count-letters-needed-for-name-orders-beads-vinyl-letters-and-shortfall-sumproduct-len-substitute-excel-google-sheets/letter-count-name-orders-shortfall-template.png) *Orders and Letters tabs of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets. A name's length minus its length with one letter removed is how many times that letter appears.

1. On the **Orders** tab, type one name per row in rows 5 to 34: order number in **A**, the name exactly as it goes on the bracelet or sign in **B**, and **Qty** (how many of that name) in **C**.
2. On the **Letters** tab, with A to Z in **A2:A27**, go to **B2** (Needed), type the formula from the top and fill it down to **B27**. SUBSTITUTE removes every copy of the letter in A2, LEN measures what is left, and SUMPRODUCT multiplies each name's count by its Qty and adds them up. See [Microsoft's SUMPRODUCT help](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e) and [Google's SUBSTITUTE help](https://support.google.com/docs/answer/3094215).
3. Keep UPPER in both places. SUBSTITUTE matches case, and the letters in A2:A27 are capitals, so UPPER makes Liam count the same as LIAM.
4. Type what you have on hand for each letter in **C2:C27**.
5. In **D2** (Short), type `=IF(ISNUMBER(C2),MAX(0,B2-C2),"")` and fill down. MAX keeps it from going negative.
6. Column **E** (Status) says Order more when Short is above 0, OK when it is 0, and Type on hand when a needed letter has no count in C.
7. On **Orders**, column **D** counts the A to Z letters in one name with the same LEN and SUBSTITUTE idea against `Letters!$A$2:$A$27`. Column **E** subtracts that from the name's length without spaces, using [LEN](https://support.google.com/docs/answer/3094081), so a hyphen, apostrophe or accented letter shows up as an "other character".
8. Read **F** (Check) on each order. It flags other characters, and a Qty that is blank, below 1 or not a whole number. A row with a bad Qty adds 0 to Needed.
9. Read the checks in **G1:H7** on **Letters**: **H2** sums Needed, **H3** multiplies each order's letter count by its Qty, and **H4** says OK when they match. **H5** counts letters to order, **H6** totals the letters short and **H7** counts orders showing Check.

## Example

The sample data is fictional: name bracelet orders from an Etsy shop.

| Order # | Name | Qty | Letters A-Z | Other characters | Check |
|---|---|---|---|---|---|
| 1001 | EMMA | 1 | 4 | 0 | |
| 1002 | Liam | 2 | 4 | 0 | |
| 1004 | MOM | 3 | 3 | 0 | |
| 1005 | Anne-Marie | 1 | 9 | 1 | Check: 1 other character(s) |
| 1006 | JOSÉ | 1 | 3 | 1 | Check: 1 other character(s) |
| 1007 | BE KIND | 1 | 6 | 0 | |
| 1009 | O'NEIL | 1 | 5 | 1 | Check: 1 other character(s) |
| 1011 | Grace | (blank) | 5 | 0 | Check qty |

Spaces are not counted. Grace adds nothing until a Qty is typed. The full sample also has SOPHIA, AVA (Qty 2) and NOAH.

On the **Letters** tab:

| Letter | Needed | On hand | Short | Status |
|---|---|---|---|---|
| A | 11 | 8 | 3 | Order more |
| E | 5 | 10 | 0 | OK |
| I | 6 | 4 | 2 | Order more |
| M | 11 | 6 | 5 | Order more |
| N | 5 | 5 | 0 | OK |
| O | 7 | 10 | 0 | OK |

**H2** and **H3** are both 60, so **H4** says OK. **H5** shows 3 letters to order, **H6** shows 10 letters short in total, and **H7** shows 4 orders with a Check. N needs exactly what is on hand, so it is not short.

## Troubleshooting

### COUNTIF "*A*" says you need 7 A's, not 11
`=COUNTIF(names,"*A*")` counts names that contain an A at least once and ignores Qty. In a LibreOffice copy of the sample it returned 7 for A and 4 for M, where the orders need 11 of each. Use the SUMPRODUCT formula instead.

### Lowercase letters are missing from the count
The formula has no UPPER. In LibreOffice, removing UPPER dropped A from 11 to 8 and M from 11 to 9, because the lowercase letters in Liam and Anne-Marie were not matched by the capital in A2. Wrap the names in UPPER in both the LEN and the SUBSTITUTE.

### An order shows "Check: 1 other character(s)"
The name has a character outside A to Z: the hyphen in Anne-Marie, the É in JOSÉ or the apostrophe in O'NEIL. The A to Z letters are still counted. Count the hyphen, apostrophe or accented bead by hand from the Check rows, since the Letters tab covers A to Z only.

### An order shows "Check qty", or H4 says Check
Qty is blank, below 1, a decimal like 2.5, or a number typed as text. A blank Qty adds 0. In a LibreOffice copy with Qty 2.5 and a text "2", Needed used both values while the cross-check skipped the text, so **H2** was 71.5, **H3** was 67.5 and **H4** said Check. Retype Qty as a whole number.

## Template

[Download the .xlsx](templates/tidy-tabs-letter-count-name-orders.xlsx)

- **Orders**: 30 order rows (5 to 34) with Letters A-Z, Other characters and Check filled in by formula. Inputs are the yellow cells in A:C.
- **Letters**: A to Z in rows 2 to 27 with Needed, On hand, Short and Status, plus the totals and checks in **G1:H7**.
- **How to use**: what each column does.

It works the same for vinyl or wood letters. Delete the sample rows on Orders and type your own on-hand counts in Letters C2:C27. Both tabs print portrait on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
