---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-count-party-rsvps-headcount-and.html
title: How to Count Party RSVPs, Headcount and Meal Choices in Excel and Google Sheets
labels: excel-formulas, google-sheets, data-cleanup, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): template compared with an independent Python model, 268 workbooks and 167,500 cell comparisons, 0 mismatches, 0 error values, plus the sample, the COUNTIF "Yes" trap copy and the edge cases described in the post. Not opened in Excel or Google Sheets. The missed "yes " and "Y" replies and the non-breaking space result were seen in LibreOffice Calc only.
search_description: Clean each RSVP with TRIM and LOWER, then SUMIFS adults, kids and each meal on Yes rows so the caterer gets a real headcount. Free template.
image_prompts: A church fellowship hall side table set for a small business holiday open house, a basket of returned RSVP reply cards with a few checkmarks in pen, foil catering trays of sandwiches and roasted vegetables under clear lids, a stack of red paper plates and a small pine centerpiece, warm string light glow, realistic photo, no screens, no readable text, no logos
image_alt: Basket of returned RSVP reply cards beside covered catering trays and red paper plates
threads: Counting RSVPs with COUNTIF "Yes"?\nIt counts invitations, not guests, and skips replies like "yes " and "Y".\nIn the sample it said 2. Cleaning each reply with TRIM and LOWER, then SUMIFS on adults and kids, gave 11 people.
---
Count people, not invitations: clean each reply in a Status column with `=IF(TRIM(B5)="","No reply",IF(OR(LOWER(TRIM(B5))="yes",LOWER(TRIM(B5))="y"),"Yes",IF(OR(LOWER(TRIM(B5))="no",LOWER(TRIM(B5))="n"),"No","Check")))`, then add adults and kids with `=SUMIFS(C5:C204,I5:I204,"Yes")+SUMIFS(D5:D204,I5:I204,"Yes")`. Total each meal the same way, `=SUMIFS(E5:E204,I5:I204,"Yes")` for the first dish, so the caterer gets one number per dish.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated there and compared with an independent Python model (268 workbooks, 167,500 cell comparisons, 0 mismatches), plus the edge cases below. Excel and Google Sheets were not opened for this post.

![Guest list with typed replies cleaned to Yes, No reply or Check, and party sizes](images/2026-12-02-team-01-holiday-party-rsvp-headcount-and-meal-counts-from-guest-list-sumifs-trim-excel-google-sheets/party-rsvp-headcount-meal-counts-template.png) *Guest list tab of the template with fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The sheet only counts guests and meals; venue, alcohol and other rules are up to your venue and caterer. The steps are the same in Excel and Google Sheets.

1. On the **Guest list** tab, type one row per invitation in rows 5 to 204: the name on the invitation in **A**, the reply in **B**, adults in **C** and kids in **D**.
2. Type the meal count per dish in **E:H** (Chicken, Salmon, Vegetarian, Kids meal). Rename those headers in **E4:H4** if your menu differs; the Summary labels follow.
3. Type the reply the way it came in. Column **B** has a Yes/No dropdown, but it only warns, so "Y" or "yes " with a trailing space is allowed and cleaned.
4. Column **I** (Status) cleans the reply with the formula above, plus a guard so empty rows stay blank. TRIM drops extra spaces and LOWER ignores case, so "YES", "y" and "yes " become Yes; "Maybe" becomes Check. See the [TRIM help from Microsoft](https://support.microsoft.com/en-us/office/trim-function-410388fa-c5df-49c6-b16c-9e5630b479f9).
5. Column **J** (Coming) is `=IF(I5="Yes",SUM(C5:D5),IF(I5="","",0))`. A No, No reply or Check row counts 0 people.
6. Column **K** (Check) flags a Yes row whose meals do not add up to its people, such as "Check meals: 4 for 5 people". It also flags a missing name, a count typed as text, a negative or fractional number and a Yes with no count.
7. On the **Summary** tab, read the headcount in **B14** (`=SUM('Guest list'!$J$5:$J$204)`), adults in **B12** and kids in **B13**. Both use SUMIFS on Status "Yes". See the SUMIFS help from [Microsoft](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google](https://support.google.com/docs/answer/3238496).
8. Read each meal in **B16:B19**, the meals total in **B20** and **Meals minus headcount** in **B21**, which should be 0.
9. Chase the replies counted in **B11** (No reply + Check) before the RSVP-by date in **B3**.
10. Read **CHECK** in **B24**, also shown at the top of the Guest list in **K2**. It says OK when adults plus kids match the headcount, meals match the headcount, no guest row shows Check and nothing is typed below row 204.

## Example

The guest list is fictional: a print shop's client holiday open house on 12/11/2026, RSVP by 12/04/2026.

| Name | RSVP typed | Adults | Kids | Status | Coming | Check |
|---|---|---|---|---|---|---|
| Lopez household | Yes | 2 | 1 | Yes | 3 | OK |
| Patel | "yes " | 2 | 0 | Yes | 2 | OK |
| Chen | No | 2 | 0 | No | 0 | |
| Walsh | (blank) | 1 | 0 | No reply | 0 | |
| Ortiz | Y | 1 | 0 | Yes | 1 | OK |
| Reyes | Yes | 3 | 2 | Yes | 5 | Check meals: 4 for 5 people |
| Kim | Maybe | 2 | 0 | Check | 0 | Check: reply is not Yes or No |

Summary: 7 invitations, 4 Yes, 1 No, 1 No reply, 1 Check, 2 still to chase. Headcount 11 (8 adults, 3 kids). Meals: chicken 4, salmon 2, vegetarian 1, kids meal 3, total 10, so Meals minus headcount is -1 and CHECK says Check on purpose.

After fixing the two flagged rows in a copy (Reyes added 1 salmon, Kim replied No): 2 No, 0 Check, headcount 11, salmon 3, meals total 11, CHECK OK.

The usual shortcut gives a much lower count. In a LibreOffice copy of the sample:

| Formula on the typed reply | Result | Template |
|---|---|---|
| `=COUNTIF(B5:B204,"Yes")` | 2 invitations | 4 Yes replies |
| SUMIFS adults + kids on B "Yes" | 8 people | 11 people |
| SUM of every row's adults and kids | 16 people | 11 people |
| Meals by SUMIFS on B "Yes" | 3 / 1 / 0 / 3 | 4 / 2 / 1 / 3 |

COUNTIF "Yes" counts invitations, not guests, and skipped Patel's "yes " and Ortiz's "Y". The plain SUM also counts the No, No reply and Maybe parties.

## Troubleshooting

### A guest who said yes is missing from the count
The reply probably has an extra space or a short form. In LibreOffice, `=COUNTIF(B6,"Yes")` on Patel's "yes " returned 0. Count on the cleaned Status, not the typed reply.

### A pasted "Yes" shows Check
Replies pasted from an email or a form can end in a non-breaking space, which TRIM does not remove. In LibreOffice that reply showed Check, not Yes. Retype it.

### A row says "Check meals: 0 for 2 people"
The guests said yes but left the meal cells blank. Ask them and type the meals. A Yes with no adults or kids shows "Check: no count" and adds 0 people.

### A party of 2 adds nothing to the headcount
The count was typed as text, such as "2" pasted from a form. The row shows "Check: number typed as text" and the 2 is not counted until you retype it.

### Meals on a No row are not in the totals
On purpose: meals on a No, No reply or Maybe row are ignored in every total, so a guest who cancels drops out once you change the reply.

## Template

[Download the .xlsx](templates/tidy-tabs-party-rsvp-headcount.xlsx)

**Guest list** takes 200 invitations in rows 5 to 204, with Status, Coming and Check filled in and Headcount and CHECK at the top in **K1:K2**. **Summary** holds the event name, event date and RSVP-by date in **B1:B3**, then replies, people, meals and CHECK in **B6:B24**. **How to use** explains each formula. Everything prints on US Letter.

Clear Guest list A5:H204 and L5:L204, type your event details on the Summary and start logging replies.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
