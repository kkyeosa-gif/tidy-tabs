---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-find-donors-who-gave-last-year.html
title: How to Find Donors Who Gave Last Year but Not This Year (LYBUNT) in Excel and Google Sheets
labels: excel-formulas, small-business, nonprofit
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with its sample, plus scratch copies with This year set to 2025, with the last-year SUMIFS changed to "<="&DATE(year,12,31), and with retention counted from gift rows instead of donors; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Find donors who gave last year but not this year (LYBUNT) and your donor retention rate in Excel and Google Sheets. Free template.
image_prompts: A folding table in a small nonprofit office with a stack of handwritten thank-you cards, an open cardboard box of blank donation reply envelopes, and a rubber-banded bundle of last year's donor envelopes beside a desk lamp, late afternoon window light, no readable text
image_alt: Stack of thank-you cards beside a box of blank reply envelopes on a table
threads: Who gave last year but nothing yet this year?\nSUMIFS each donor's gifts by year and tag them. The sample finds 4 LYBUNT donors worth $665.00.\nEnd the range with "<"&DATE(year+1,1,1). A "<=" 12/31 bound drops a gift made at 4:30 PM that day.
---
Total each donor's gifts for last year with `=SUMIFS(Gifts!$C$2:$C$41,Gifts!$B$2:$B$41,$A5,Gifts!$A$2:$A$41,">="&DATE($B$2,1,1),Gifts!$A$2:$A$41,"<"&DATE($B$1,1,1))` and for this year with the same SUMIFS one year later; a donor with a last-year total above 0 and nothing this year is LYBUNT. Your donor retention rate is `=COUNTIF(F5:F24,"Retained")` divided by `=COUNTIF(D5:D24,">0")`, which in the template's sample finds 4 LYBUNT donors worth $665.00 and a 33.3% retention rate.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there, along with copies set to 2025, with a "<=" 12/31 date bound, and with gifts counted instead of donors. Excel and Google Sheets were not opened for this post. The formulas use only SUMIFS, COUNTIF, DATE, IF and SUMPRODUCT.

![Donor table with yearly gift totals, status tags, and a retention summary showing 33.3%](images/2026-12-05-team-01-lybunt-sybunt-donors-gave-last-year-not-this-year-and-donor-retention-rate-sumifs-countif-excel-google-sheets/lybunt-donor-report-retention-rate-template.png) *Donors tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets. The template keeps gifts and donors on separate tabs, so one gift list feeds every year.

1. On the **Gifts** tab, type one gift per row in rows 2 to 41: gift date in **A**, Donor ID in **B**, amount in **C**, an optional note in **D**. A date with a time from an online export, such as 12/31/2025 4:30 PM, is fine.
2. On the **Donors** tab, type one donor per row in rows 5 to 24: Donor ID in **A** and name in **B**. The ID must match the Gifts tab exactly.
3. Type the year you are checking in **B1** (2026 in the sample). **B2** is last year with `=B1-1`. Next year, change B1 to 2027 and nothing else.
4. Column **D** (Last year) adds a donor's gifts from January 1 of last year up to, but not including, January 1 of this year: `=IF($A5="","",SUMIFS(Gifts!$C$2:$C$41,Gifts!$B$2:$B$41,$A5,Gifts!$A$2:$A$41,">="&DATE($B$2,1,1),Gifts!$A$2:$A$41,"<"&DATE($B$1,1,1)))`. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) and [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
5. Column **E** (This year) uses the same SUMIFS with `">="&DATE($B$1,1,1)` and `"<"&DATE($B$1+1,1,1)`. Column **C** (Before last year) keeps only `"<"&DATE($B$2,1,1)`.
6. Column **F** labels each donor: `=IF($A5="","",IF(E5>0,IF(D5>0,"Retained",IF(C5>0,"Recaptured","New")),IF(D5>0,"LYBUNT",IF(C5>0,"SYBUNT","No gifts"))))`. LYBUNT means Last Year But Unfortunately Not This year. SYBUNT means Some Year But Unfortunately Not This year, here a donor whose last gift was before last year.
7. Read the summary in **H4:I13**. **I5** counts last-year donors with `=COUNTIF(D5:D24,">0")`, **I6** counts Retained with `=COUNTIF(F5:F24,"Retained")`, and **I7** divides them with `=IF(I5=0,"",I6/I5)`. See [Google's COUNTIF help](https://support.google.com/docs/answer/3093480).
8. **I8** counts LYBUNT donors and **I9** totals what they gave last year with `=SUMIFS(D5:D24,F5:F24,"LYBUNT")`. **I10:I12** count SYBUNT, New and Recaptured.
9. Check **I13**. It counts gift rows whose Donor ID is not in A5:A24 on the Donors tab, and it should be 0.
10. Filter or sort column **F** for LYBUNT to get your year-end appeal list.

## Example

The sample data is fictional: 11 donors and 15 gifts from 03/14/2024 to 12/01/2026, with This year set to 2026.

| Donor ID | Name | Before last year | Last year (2025) | This year (2026) | Status |
|---|---|---|---|---|---|
| D-101 | Maria Lopez | $75.00 | $50.00 | $50.00 | Retained |
| D-102 | Riverside Hardware | $0.00 | $250.00 | $350.00 | Retained |
| D-103 | James Carter | $0.00 | $40.00 | $0.00 | LYBUNT |
| D-104 | Linda Nguyen | $100.00 | $0.00 | $0.00 | SYBUNT |
| D-105 | Sunrise Rotary Club | $0.00 | $500.00 | $0.00 | LYBUNT |
| D-106 | Kevin Brooks | $0.00 | $25.00 | $0.00 | LYBUNT |
| D-107 | Patricia Ellis | $50.00 | $0.00 | $60.00 | Recaptured |
| D-108 | Oak Street Bakery | $0.00 | $100.00 | $0.00 | LYBUNT |
| D-109 | Daniel Reyes | $0.00 | $0.00 | $35.00 | New |
| D-110 | Hilltop Garden Club | $0.00 | $0.00 | $300.00 | New |
| D-111 | Susan Park | $0.00 | $0.00 | $0.00 | No gifts |

Summary: 6 donors gave last year, 2 of them gave again, so the retention rate is 33.3%. There are 4 LYBUNT donors whose last-year gifts total $665.00, plus 1 SYBUNT, 2 New and 1 Recaptured. I13 is 0.

D-108's $100.00 gift is dated 12/31/2025 at 4:30 PM, and it still counts as last year. With B1 changed to 2025 in a LibreOffice copy, D-104 and D-107 became LYBUNT ($150.00), 3 donors gave the year before, 1 was retained, and the rate was again 33.3%.

## Troubleshooting

### A gift dated 12/31 is missing from last year
The date range ends with `"<="&DATE($B$2,12,31)`. That means 12/31 at midnight, so a gift at 12/31/2025 4:30 PM is later and drops out. In a LibreOffice copy of the sample, D-108 turned into No gifts and the summary showed 5 last-year donors and 40.0%. End every range with `"<"&DATE(year+1,1,1)` instead, as the template does.

### The retention rate shows 100%
You counted gift rows, not donors. In the sample, 6 gifts fall in 2026 and 6 in 2025, so a gift count gives 6 / 6. One donor can give several times, so count donors with a last-year total above 0, as **I5** and **I6** do.

### I13 is above 0
A gift's Donor ID is not on the Donors tab, often a typo such as D101 for D-101. That gift is in no donor's total. Fix the ID on the Gifts tab, or add the donor to rows 5 to 24 on Donors.

### A loyal donor shows LYBUNT in December
This year is not over until 12/31. LYBUNT only means no gift has been recorded yet this year, so the donor may still give before the year ends.

## Template

[Download the .xlsx](templates/tidy-tabs-lybunt-donor-report.xlsx)

**Gifts** holds 40 gift rows with Gift date, Donor ID (a dropdown from the Donors tab), Amount and Note. **Donors** has the year in B1, 20 donor rows with Before last year, Last year, This year and Status, and the summary in **H4:I13**. **How to use** explains each column and the 12/31 date rule. Yellow cells are for typing; gray cells hold formulas. Prints on US Letter, Donors in landscape.

The sheet only adds up gift amounts by date. It does not decide tax receipts or whether a gift is deductible.

Delete the yellow sample rows on Gifts and Donors, then type your own.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
