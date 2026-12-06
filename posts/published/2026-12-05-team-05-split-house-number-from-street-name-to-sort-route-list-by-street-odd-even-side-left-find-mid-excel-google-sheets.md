---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-split-house-number-from-street.html
title: How to Split the House Number From the Street Name to Sort a Route List in Excel and Google Sheets
labels: excel-formulas, small-business, customers
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation) of the template plus scratch copies with edge addresses (4-12 Oak St, 1/2 Elm St, one-word Main, spaces only), and a two-key sort (Street, then Sort number) run through LibreOffice's sort API rather than the Data > Sort dialog. Not opened in Excel or Google Sheets.
search_description: Split the house number from the street name in Excel and Google Sheets, then sort a route list by street, number and odd or even side. Free template.
image_prompts: The open tailgate of a lawn care pickup truck parked on a suburban street, with a gas leaf blower, a clipboard of route sheets weighed down by work gloves, and a row of house mailboxes with blurred numbers along the curb, early morning autumn light, no readable text
image_alt: Lawn care truck tailgate with route clipboard, gloves, and a row of curbside mailboxes
threads: Why does 1020 Oak St sort before 214 Oak St?\nText sorts character by character.\nSplit off the house number, turn it into a real number, then sort by Street and then that number.
---
Take the first word of the address with `=LEFT(TRIM(B5),FIND(" ",TRIM(B5)&" ")-1)`, keep it as the house number when it starts with a digit, and take the rest as the street with `=TRIM(MID(TRIM(B5),LEN(D5)+1,200))`. Then sort by Street A to Z and by a numeric house number, so 3, 418 and 1503A Maple Ave stay in route order and 1020 Oak St no longer lands before 214.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there, along with copies holding edge addresses, and the two-level sort was run through LibreOffice's sort API, not the Data > Sort dialog. Excel and Google Sheets were not opened for this post; their menu steps come from Microsoft and Google help pages.

![Client addresses split into house number, street name, sort number, and odd or even side](images/2026-12-05-team-05-split-house-number-from-street-name-to-sort-route-list-by-street-odd-even-side-left-find-mid-excel-google-sheets/house-number-street-split-route-list-template.png) *Clients tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The formulas are the same in Excel and Google Sheets. Only the sort menu differs, so steps 1 to 7 apply to both.

1. On the **Clients** tab, type one client per row in rows 5 to 40: name in **A**, address line 1 in **B** (house number first, then street). Unit, city, state and ZIP go in **I:L**. Column L is text, so 07090 keeps its 0.
2. Column **C** pulls the first word: `=IF(TRIM(B5)="","",LEFT(TRIM(B5),FIND(" ",TRIM(B5)&" ")-1))`. The `&" "` keeps FIND from failing on a one-word address. See [Google's MID help](https://support.google.com/docs/answer/3094129) for how MID counts characters.
3. Column **D** keeps that word as the house number only when it starts with a digit: `=IF(C5="","",IF(ISNUMBER(--LEFT(C5,1)),C5,""))`. PO Box 77 gets no house number.
4. Column **E** returns the street, everything after the house number: `=IF(C5="","",IF(D5="",TRIM(B5),TRIM(MID(TRIM(B5),LEN(D5)+1,200))))`.
5. Column **F** turns the house number into a real number for sorting. 12B becomes 12 and 1503A becomes 1503. A range such as 12-14 or a fraction such as 1/2 shows **Check**.
6. Column **G** shows **Odd** or **Even** from `MOD(F5,2)`, for routes that work one side of the street at a time. Column **H** counts stops on the same street with `=IF(E5="","",COUNTIF($E$5:$E$40,E5))`.
7. Select **A4** through the last filled row, across to column **L** (A4:L16 in the sample). Do not include the empty rows below your list.

### In Excel

1. Click **Data > Sort** and check **My data has headers**.
2. Set **Sort by** to **Street**, **A to Z**.
3. Click **Add Level** and set **Then by** to **Sort number**, **Smallest to Largest**. Click **OK**. See [Microsoft's sort help](https://support.microsoft.com/en-us/office/sort-data-in-a-range-or-table-62d0b95d-2a90-4610-a6ae-2e545c4a4654).

### In Google Sheets

1. Click **Data > Sort range > Advanced range sorting options** and check **Data has header row**.
2. Sort by **Street**, **A to Z**.
3. Click **Add another sort column**, pick **Sort number**, **A to Z**, then click **Sort**. See [Google's sort and filter help](https://support.google.com/docs/answer/3540681).

## Example

The sample data is fictional: 12 lawn care clients in Westfield, NJ 07090. After the formulas, LibreOffice Calc showed:

| Address line 1 | House no. | Street | Sort number | Side | Stops |
|---|---|---|---|---|---|
| 418 Maple Ave | 418 | Maple Ave | 418 | Even | 3 |
| 1020 Oak St | 1020 | Oak St | 1020 | Even | 3 |
| "  25   Cedar Ct " (spaces) | 25 | Cedar Ct | 25 | Odd | 2 |
| 12B Elm St | 12B | Elm St | 12 | Even | 2 |
| PO Box 77 | (blank) | PO Box 77 | (blank) | (blank) | 1 |
| 7 oak st | 7 | oak st | 7 | Odd | 3 |
| 1503A Maple Ave | 1503A | Maple Ave | 1503 | Odd | 3 |
| 12-14 Birch Rd | 12-14 | Birch Rd | Check | (blank) | 1 |

The lowercase "7 oak st" still counts toward Oak St's 3 stops, because COUNTIF ignores case.

Sorting A4:L16 by Street A to Z, then Sort number, gave this route order in LibreOffice:

| Street | Stops in order |
|---|---|
| Birch Rd | 12-14 |
| Cedar Ct | 25, 88 |
| Elm St | 12B, 96 |
| Maple Ave | 3, 418, 1503A |
| Oak St | 7, 214, 1020 |
| PO Box 77 | (no house number) |

The formulas stayed correct on every row after the sort.

## Troubleshooting

### Blank rows jump to the top after sorting
You selected the empty rows below your list. Their formulas return empty text, which sorts before A. In LibreOffice, sorting A4:L40 put the 24 empty rows at rows 5 to 28 and pushed the list down to rows 29 to 40. Undo, then select A4 through your last filled row only.

### 1020 Oak St sorts before 214 Oak St
You sorted by the whole address or by the text in column D. Text sorts character by character, so "1020" comes before "214" and "7". Sort by **Street** first, then by **Sort number** in column F, which holds real numbers.

### Sort number shows Check for 12-14 or 4-12
F shows Check for any house number with a dash or slash, such as 12-14 Birch Rd, 4-12 Oak St or 1/2 Elm St. That keeps a range from turning into a date or a wrong number. Overwrite F on that row with the number you want the stop sorted by, such as 12.

### Main St and Main Street do not group
They are different text, so they sort as two streets and get separate stop counts. Pick one spelling and fix the addresses in column B before you sort. Capitals are not the problem: oak st and Oak St grouped together in the sample.

### A PO Box sits at the bottom with no number
PO Box 77 does not start with a digit, so D, F and G stay blank and E holds the whole line. It sorts under P with the streets. A PO box is not a stop, so add the street address for that client in column B.

## Template

[Download the .xlsx](templates/tidy-tabs-house-number-street-split.xlsx)

**Clients** has 36 rows (5 to 40) with yellow input columns for Client, Address line 1, Unit / Apt, City, State and ZIP, and gray formula columns C:H: First word, House no. (text), Street, Sort number, Side and Stops on street. **How to use** explains each column and the sort.

Delete the sample rows and type your own clients in A5:B40 and I5:L40.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
