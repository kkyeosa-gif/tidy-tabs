---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-make-holiday-card-list-with.html
title: How to Make a Holiday Card List With Envelope Names for Couples in Excel and Google Sheets
labels: excel-formulas, small-business, customers, text-functions
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 206 workbooks and 516,030 cell comparisons, 0 mismatches, 0 error values, plus the edge cases and wrong-formula copies described in the post. Not opened in Excel or Google Sheets, and no mail merge was run. The case-insensitive last-name match (lopez = Lopez) and the "Sam and   Ortiz" result were seen in LibreOffice Calc only.
search_description: Build envelope names for couples with one IF formula: "Ana and Ben Lopez" or "Raj Patel and Mei Chen", with TRIM on every part. Free template.
image_prompts: A home office table with a stack of addressed holiday card envelopes in red and cream, a sheet of postage stamps half used, a box of folded holiday cards with a pen resting on top, a sprig of pine and a spool of twine at the edge, warm lamp light, realistic photo, no screens, no readable text, no logos
image_alt: Stack of addressed holiday card envelopes with postage stamps and a box of cards
threads: "Ana and Ben Lopez" or "Raj Patel and Mei Chen"?\nOne IF in K5 checks the partner's last name: blank or the same gets the short line, different gets both full names.\nEvery part sits in TRIM, so a stray space doesn't print a gap on the envelope.
---
Build each envelope line with one IF formula in **K5**: when the partner's last name in **D5** is blank or the same as **B5**, it joins `TRIM(A5)&" and "&TRIM(C5)&" "&TRIM(B5)` for a line like "Ana and Ben Lopez", and when it differs, it writes both full names, like "Raj Patel and Mei Chen". Wrap every name part in TRIM so a stray space in a cell does not leave a gap on the printed envelope.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (206 workbooks, 516,030 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post, and no mail merge was run.

![Card list rows turning first and last names into envelope lines and greetings](images/2026-12-01-team-03-holiday-card-list-envelope-names-for-couples-same-or-different-last-names-trim-if-excel-google-sheets/holiday-card-envelope-names-template.png) *Card list tab of 12 made-up households: Ana and Ben Lopez share one last name, Raj Patel and Mei Chen get both full names, an override prints The Walsh Family, each row gets a greeting such as Dear Raj and Mei, and Dev Shah's ZIP typed as 6103 shows Check. PDF export of the template from LibreOffice Calc 24.2.7.2.*

## Steps

The sheet builds names only. It adds no titles such as Mr., Mrs. or Dr., and it joins two people with "and" (change the `" and "` text to `" & "` if you prefer). The steps are the same in Excel and Google Sheets.

1. On the **Card list** tab, type one row per card from row 5, in the yellow columns: **A** first name, **B** last name, **C** partner first, **D** partner last, **E** envelope override, **F** street, **G** city, **H** state, **I** ZIP and **J** Card sent (Y or blank).
2. Leave **D** blank when both people share the last name. Typing the same last name also works.
3. Type a ZIP like 02108 into column **I**, which is formatted as Plain text so the leading zero stays ([why ZIP codes lose zeros](https://tidytabs.blogspot.com/2026/09/how-to-keep-leading-zeros-in-excel-zip.html)).
4. Use **E** only for a household that fits no rule, such as "The Walsh Family". It wins over A:D.
5. Column **K** builds envelope line 1: `=IF(TRIM(E5)<>"",TRIM(E5),IF(TRIM(A5)="","",IF(TRIM(C5)="",TRIM(A5)&" "&TRIM(B5),IF(OR(TRIM(D5)="",TRIM(D5)=TRIM(B5)),TRIM(A5)&" and "&TRIM(C5)&" "&TRIM(B5),TRIM(A5)&" "&TRIM(B5)&" and "&TRIM(C5)&" "&TRIM(D5)))))`. It checks, in order: override, blank row, one person, shared last name, two full names. See the IF help from [Microsoft](https://support.microsoft.com/en-us/office/if-function-69aed7c9-4e8a-4755-a9bc-aa8bbff73be2) or [Google](https://support.google.com/docs/answer/3093364) and the OR help from [Microsoft](https://support.microsoft.com/en-us/office/or-function-7d17ad14-8700-4281-b308-00b131e22af0) or [Google](https://support.google.com/docs/answer/3093306).
6. Every part is wrapped in TRIM, which drops spaces at the ends and doubles in the middle. See the TRIM help from [Microsoft](https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9) or [Google](https://support.google.com/docs/answer/3094140).
7. Column **L** builds the greeting from first names: "Dear Ana and Ben,". With no first name, it uses the override.
8. Column **M** is the street (`=TRIM(F5)`) and column **N** is the city line, `=IF(TRIM(G5)&TRIM(H5)&TRIM(I5)="","",TRIM(G5)&", "&UPPER(TRIM(H5))&" "&TRIM(I5))`, so "vt" prints as "VT".
9. Column **O** shows OK or the first thing to fix, such as a missing name or street, a state that is not 2 letters, a ZIP stored as a number or not 5 digits or ZIP+4, or Card sent other than Y.
10. Read row 3: **K3** envelopes on the list, **L3** marked sent, **M3** left to send, **N3** rows showing Check and **CHECK** in **O3**. CHECK says OK when no row shows Check and nothing is typed below row 504.

Different-last-name couples always list A:B first. Swap the two people if you want the other order.

For a mail merge or labels, use **K**, **M** and **N** as the three address lines and **L** as the greeting. If your mail merge tool reads formulas badly, copy K:O and paste as values into a new tab first. Related: [mailing labels 3 across](https://tidytabs.blogspot.com/2026/10/how-to-make-mailing-labels-from-address.html) and [combine address columns with TEXTJOIN](https://tidytabs.blogspot.com/2026/10/how-to-combine-address-columns-with.html).

## Example

The names and addresses are made up.

| A First | B Last | C Partner first | D Partner last | E Override | K Envelope name | O Check |
|---|---|---|---|---|---|---|
| Ana | Lopez | Ben | Lopez | | Ana and Ben Lopez | OK |
| Grace | Kim | | | | Grace Kim | OK |
| Raj | Patel | Mei | Chen | | Raj Patel and Mei Chen | OK |
| Tom | Reyes | Lisa | | | Tom and Lisa Reyes | OK |
| Sam | Ortiz | (one space) | | | Sam Ortiz | OK |
| Pat | Walsh | Jo | Walsh | The Walsh Family | The Walsh Family | OK |
| Carmen | Diaz | Luis | Diaz-Ortega | | Carmen Diaz and Luis Diaz-Ortega | OK |
| Erin | O'Neil | Chris | o'neil | | Erin and Chris O'Neil | OK |
| Dev | Shah | | | | Dev Shah | Check: ZIP stored as number (06103) |

Ana and Ben's line 3 reads "Boston, MA 02108" and their greeting "Dear Ana and Ben,". Dev Shah's ZIP was typed as the number 6103, so line 3 shows "Hartford, CT 6103" and the row is flagged.

The full sample has 12 rows. Row 3 reads 12 envelopes, 3 marked sent, 9 left, 1 row showing Check, and CHECK says Check on purpose, because of Dev Shah's ZIP.

## Troubleshooting

### The envelope says "Sam and   Ortiz"
A cell that looks empty holds a space. In a LibreOffice copy of the sample, the plain formula `=IF(C5="",A5&" "&B5,A5&" and "&C5&" "&B5)` gave "Sam and   Ortiz" because Partner first held one space. Testing `TRIM(C5)=""` gives "Sam Ortiz".

### Envelopes on the list shows 500, not 12
In the same LibreOffice copy, the plain formula returned a single space on every empty row, so the count read 500 instead of 12. It also gave "Carmen and Luis Diaz" (losing Diaz-Ortega) and ignored the override. The template's K returns "" for an empty row and checks D and E.

### A ZIP lost its leading zero
The ZIP went in as a number, and the row shows "Check: ZIP stored as number (06103)". Retype it as text. A number formatted to display 02108 still joined into line 3 as 2108 in LibreOffice, and every ZIP stored as a number is flagged, even one with no leading zero like 90210.

### The same last name prints as two full names
D holds a different spelling, such as Lopez-Kim, which counts as a different name. Case alone does not matter in LibreOffice: "lopez" and " LOPEZ " both gave "Ana and Ben Lopez", using the spelling in B.

### A row says OK but the name looks wrong
The Check column does not flag numbers typed as names (7 and 12 gave "7 12" with OK). Accented letters such as é or ñ were not tested. Read the K column once before you print.

## Template

[Download the .xlsx](templates/tidy-tabs-holiday-card-list.xlsx)

**Card list** holds the yellow inputs in A5:J504 (500 cards), the envelope lines, greeting and Check in K:O, and the totals and CHECK in K3:O3. Card sent has a Y dropdown. **How to use** explains each formula. It prints on US Letter, Card list in Landscape and How to use in Portrait.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
