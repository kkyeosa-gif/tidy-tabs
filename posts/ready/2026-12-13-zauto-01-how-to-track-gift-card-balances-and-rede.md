---
title: How to Track Gift Card Balances and Redemptions in Excel and Google Sheets
labels: gift-cards, sumif, retail
tested_in: Steps from Microsoft/Google help pages; not hands-on tested.
image_prompts: A small stack of physical store gift cards fanned out on a shop counter next to a paper sales receipt and a calculator, no screens visible.
image_alt: Stack of store gift cards and a receipt next to a calculator on a counter
search_description: Track gift card balances and redemptions in Excel or Google Sheets with a two-tab log and a SUMIF formula that updates each card's remaining balance automatically.
threads: Selling gift cards and losing track of who has how much left on each one?\nTwo tabs fix it: one logs cards you sell, one logs every time someone uses one.\nA single SUMIF formula adds up each card's redemptions and shows the balance left, no manual math.
---
Track gift card balances by keeping two simple tables: one row per card sold, and one row per redemption. A `SUMIF` formula totals each card's redemptions and subtracts that from the amount issued to show the balance left.

> Works in: Excel (Microsoft 365, Excel 2019+) and Google Sheets. Steps come from Microsoft and Google help pages; not hands-on tested by Tidy Tabs.

![Spreadsheet example with columns Card Number, Date Issued, Amount Issued, Total Redeemed](images/2026-12-13-zauto-01-how-to-track-gift-card-balances-and-rede/how-to-track-gift-card-balances-and-redemptions-in-example.png) *The example from this post laid out in a spreadsheet. Rendered with LibreOffice Calc.*

## Steps

1. Create a tab named **Gift Cards** with one row for every card you sell.
2. Create a second tab named **Redemptions** with one row for every time a customer uses a card, even if they use the same card more than once.
3. In **Gift Cards**, add a **Total Redeemed** column that uses `SUMIF` to add up every matching redemption row.
4. Add a **Balance Remaining** column that subtracts **Total Redeemed** from **Amount Issued**.
5. Add a **Status** column that flags a card as Empty once the balance hits zero.
6. Format the **Card Number** column as Plain text (or Text format in Excel) on both tabs before typing any numbers, so a code like `0045` doesn't turn into `45`.

### In Excel

1. Select the Card Number column on both tabs.
2. Go to **Home > Number Format** and choose **Text**. See [Format numbers as text](https://support.microsoft.com/en-us/office/format-numbers-as-text-2370463a-24e6-4a40-9a01-7d4ea8f0d6c6).
3. In the Gift Cards tab, enter the `SUMIF` formula shown below in the Total Redeemed column. See [SUMIF function](https://support.microsoft.com/en-us/office/sumif-function-169b8c99-c05c-4483-a0c1-a5901336d1dc).

### In Google Sheets

1. Select the Card Number column on both tabs.
2. Go to **Format > Number > Plain text**.
3. In the Gift Cards tab, enter the `SUMIF` formula in the Total Redeemed column. See [SUMIF function](https://support.google.com/docs/answer/3093583).

## Example

Sample data below is fictional.

**Gift Cards tab**

| Card Number | Date Issued | Amount Issued | Total Redeemed | Balance Remaining | Status |
|---|---|---|---|---|---|
| GC-1001 | 11/15/2026 | $50.00 | $20.00 | $30.00 | Active |
| GC-1002 | 11/20/2026 | $25.00 | $25.00 | $0.00 | Empty |
| GC-1003 | 12/01/2026 | $100.00 | $0.00 | $100.00 | Active |

**Redemptions tab**

| Card Number | Date Redeemed | Amount Redeemed |
|---|---|---|
| GC-1001 | 11/28/2026 | $20.00 |
| GC-1002 | 11/22/2026 | $15.00 |
| GC-1002 | 11/30/2026 | $10.00 |

Formulas used in the Gift Cards tab, row 2:

- Total Redeemed: `=SUMIF(Redemptions!A:A,A2,Redemptions!C:C)`
- Balance Remaining: `=C2-D2`
- Status: `=IF(E2<=0,"Empty","Active")`

## Troubleshooting

### Total Redeemed shows $0.00 for a card you know was used
The card numbers probably don't match exactly. Check for extra spaces with `=TRIM(A2)=A2`, and confirm both tabs are formatted as Plain text, not mixed text and number formats.

### Balance Remaining goes negative
Someone redeemed more than the card had left, likely from a typo in the redemption amount. Wrap the formula in a check like `=MAX(C2-D2,0)` to stop balances from showing negative, then fix the source row.

### A redemption row doesn't show up in Total Redeemed
`SUMIF` only matches if the card numbers are the exact same data type on both tabs. A number stored as text on one tab and as a real number on the other won't match; reformat both columns the same way and retype the card number.

### Card numbers display without leading zeros
This happens when the column is formatted as a number instead of text. Reformat the column as Plain text (Google Sheets) or Text (Excel) before retyping the card numbers; reformatting after the fact won't fix cells already entered as numbers.

### A card was issued but never appears as a row in Redemptions
That's expected and correct. A card with no redemption rows will show $0.00 Total Redeemed and the full Amount Issued as its Balance Remaining.

## Copy-paste setup

**Gift Cards tab headers (row 1):**

```
Card Number | Date Issued | Customer Name | Amount Issued | Total Redeemed | Balance Remaining | Status
```

**Redemptions tab headers (row 1):**

```
Card Number | Date Redeemed | Amount Redeemed | Notes
```

**Formulas for Gift Cards row 2** (adjust column letters to match your layout):

```
Total Redeemed:     =SUMIF(Redemptions!A:A,A2,Redemptions!C:C)
Balance Remaining:  =MAX(D2-E2,0)
Status:             =IF(F2<=0,"Empty","Active")
```

Fill all three formulas down for every card row. Format the Card Number column on both tabs as Plain text before entering any card numbers, and format Amount Issued, Amount Redeemed, and Balance Remaining as Currency.
