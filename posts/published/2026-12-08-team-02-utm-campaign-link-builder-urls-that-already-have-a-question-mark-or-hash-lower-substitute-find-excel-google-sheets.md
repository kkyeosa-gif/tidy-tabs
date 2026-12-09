---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-build-utm-campaign-links-in.html
title: How to Build UTM Campaign Links in Excel and Google Sheets
labels: excel-formulas, text-functions, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template plus scratch copies with URLs that already have a ? or a #, URLs ending in ? or &, padded URLs and values, capitals, double spaces, http and HTTPS, a URL with no scheme, a URL that already has utm_ tags, & ? # inside a value, blank required fields, 200 full rows, the plain-join trap and 200 random sets checked against a Python model and Python urllib.parse; every expected value matched, 0 error values. Not opened in Excel or Google Sheets.
search_description: Build UTM campaign links in Excel and Google Sheets, even for URLs that already have a ? or #. Lowercase, dash-joined values and row checks. Free template.
image_prompts: A small home office shelf with a stack of printed holiday postcards bearing a blank square where a QR code would go, a pile of kraft mailing envelopes, and a phone lying face up showing a blurred shop page, soft morning light, no people, all writing and screens blurred and unreadable, no logos
image_alt: Stack of printed holiday postcards and kraft mailing envelopes beside a phone on a shelf
threads: Two question marks in your UTM link again?\nIf the page URL already has a ?, join the tags with & instead, and slip them in before any #.\nThe FAQ link then gets its tags first and keeps its # part at the end.
---
Join the tags with "?" when the page URL has no "?" yet and with "&" when it does, put them before any "#", and clean each value first with `=SUBSTITUTE(LOWER(TRIM(B5))," ","-")`. In the sample, `https://shop.example.com/faq#shipping` becomes `https://shop.example.com/faq?utm_source=facebook&utm_medium=social&utm_campaign=holiday-sale-2026#shipping`.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template and scratch copies with changed inputs were recalculated there, and every built link matched a Python check. Excel and Google Sheets were not opened for this post. The formulas use only SUBSTITUTE, LOWER, TRIM, FIND, ISNUMBER, LEFT, RIGHT, MID, LEN, IF, AND, OR and SUMPRODUCT.

![Links tab building UTM tagged URLs, including links with an existing question mark or hash](images/2026-12-08-team-02-utm-campaign-link-builder-urls-that-already-have-a-question-mark-or-hash-lower-substitute-find-excel-google-sheets/utm-link-builder-template.png) *The template with fictional sample data, PDF export from LibreOffice Calc 24.2.*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Links** tab, type one link per row starting in row 5: **A** Page URL, **B** Source, **C** Medium, **D** Campaign, **E** Content (optional), **F** Term (optional). The names utm_source, utm_medium, utm_campaign, utm_content and utm_term come from [Google's URL builder help page](https://support.google.com/analytics/answer/10917952).
2. Columns **H:L** clean each value. **H5** is `=SUBSTITUTE(LOWER(TRIM(B5))," ","-")`, and **I5:L5** do the same for C to F. TRIM drops spaces at the ends, LOWER makes the text lowercase and SUBSTITUTE turns the spaces left inside into dashes, so "Holiday Sale 2026" and " Holiday Sale 2026 " both become `holiday-sale-2026`.
3. Lowercase matters because Google's page says: "Keywords with different capitalization, such as Meta and meta, are treated as different values. Use lowercase as a standard practice."
4. Column **M** finds where the "#" starts: `=IF(TRIM(A5)="","",IF(ISNUMBER(FIND("#",TRIM(A5))),FIND("#",TRIM(A5)),LEN(TRIM(A5))+1))`. With no "#", it points one past the end of the URL.
5. Column **N** (Tagged link) builds the link from four pieces: the URL up to the "#" (`LEFT(TRIM(A5),M5-1)`), then the joiner, then the tags, then the "#" part (`MID(TRIM(A5),M5,LEN(TRIM(A5)))`). The part after "#", such as `#shipping`, stays at the end.
6. The joiner comes from the URL itself. If FIND sees a "?" before the "#", N uses "&". If the URL already ends in "?" or "&", N adds nothing. Otherwise it uses "?".
7. Content and term are added only when filled: `IF(K5="","","&utm_content="&K5)`.
8. Before building, N checks the row and shows a message instead of a link when something is wrong (see Troubleshooting). The value check counts &, ? and # in the cleaned values with `SUMPRODUCT(LEN(H5:L5)-LEN(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(H5:L5,"&",""),"?",""),"#","")))`. See [Microsoft's SUMPRODUCT help](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e).
9. Read **Q1** for links built and **Q2** for rows showing Check. Column **O** shows each link's length.
10. Copy column N and paste it as values wherever you need the links.

The full formula in N5 is:

`=IF(AND(TRIM(A5)="",H5="",I5="",J5="",K5="",L5=""),"",IF(OR(TRIM(A5)="",H5="",I5="",J5=""),"Check: fill URL, source, medium, campaign",IF(AND(LEFT(LOWER(TRIM(A5)),8)<>"https://",LEFT(LOWER(TRIM(A5)),7)<>"http://"),"Check: URL must start with https://",IF(ISNUMBER(FIND("utm_",LOWER(A5))),"Check: URL already has utm_ tags",IF(SUMPRODUCT(LEN(H5:L5)-LEN(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(H5:L5,"&",""),"?",""),"#","")))>0,"Check: remove & ? # from values",LEFT(TRIM(A5),M5-1)&IF(ISNUMBER(FIND("?",LEFT(TRIM(A5),M5-1))),IF(OR(RIGHT(LEFT(TRIM(A5),M5-1),1)="?",RIGHT(LEFT(TRIM(A5),M5-1),1)="&"),"","&"),"?")&"utm_source="&H5&"&utm_medium="&I5&"&utm_campaign="&J5&IF(K5="","","&utm_content="&K5)&IF(L5="","","&utm_term="&L5)&MID(TRIM(A5),M5,LEN(TRIM(A5))))))))`

## Example

The sample data is fictional: 7 links for a holiday sale on shop.example.com, a reserved example domain.

| Page URL | Source / Medium / Campaign | Tagged link (N) |
|---|---|---|
| https://shop.example.com/holiday-gifts | Newsletter / Email / Holiday Sale 2026, content Top Banner | `https://shop.example.com/holiday-gifts?utm_source=newsletter&utm_medium=email&utm_campaign=holiday-sale-2026&utm_content=top-banner` |
| https://shop.example.com/products/candle?variant=12 | instagram / social / holiday sale 2026 | `https://shop.example.com/products/candle?variant=12&utm_source=instagram&utm_medium=social&utm_campaign=holiday-sale-2026` |
| https://shop.example.com/faq#shipping | facebook / social / holiday-sale-2026 | `https://shop.example.com/faq?utm_source=facebook&utm_medium=social&utm_campaign=holiday-sale-2026#shipping` |
| https://shop.example.com/?ref=card | postcard / print / " Holiday Sale 2026 ", content qr code | `https://shop.example.com/?ref=card&utm_source=postcard&utm_medium=print&utm_campaign=holiday-sale-2026&utm_content=qr-code` |
| shop.example.com/sale | email / email / new-year-2027 | Check: URL must start with https:// |
| https://shop.example.com/sale | email / (blank) / new-year-2027 | Check: fill URL, source, medium, campaign |
| https://shop.example.com/sale | Pinterest / paid social / gifts & more | Check: remove & ? # from values |

The candle and postcard URLs already had a "?", so their tags start with "&". The FAQ link keeps `#shipping` at the end. Four different spellings of the campaign all came out as `holiday-sale-2026`. Q1 shows 4 links built and Q2 shows 3 rows with Check.

## Troubleshooting

### A link has two question marks, or the tags come after the #
The link was built with a plain join such as `=A5&"?utm_source="&B5&"&utm_medium="&C5&"&utm_campaign="&D5`. In a LibreOffice copy with that formula, 2 of the 7 sample links got two "?" (`...candle?variant=12?utm_source=instagram...` and `...?ref=card?utm_source=postcard...`), and the FAQ link became `...faq#shipping?utm_source=facebook...`, with the tags inside the "#" part. That join also kept "Holiday Sale 2026" and "paid social" with spaces and capitals, and still "built" the rows with no https:// and no medium. Use the formula in N5, which picks "?" or "&" from the URL and puts the tags before the "#".

### The same campaign shows up under two spellings
One row says "Holiday Sale 2026" and another "holiday-sale-2026". Build every link from the cleaned values in H:L so they come out the same. In LibreOffice, TRIM also turned "New  Year  2027" with double spaces into `new-year-2027` with single dashes. Keep one spelling per channel, such as always `instagram`, not `ig` on some rows; the sheet only fixes case and spaces.

### Check: remove & ? # from values
A value contains one of the characters that split a URL into parts, such as the campaign "gifts & more". Retype it without them, for example `gifts-and-more`. The sheet blocks these instead of encoding them.

### Check: URL already has utm_ tags
The page URL was copied from an earlier tagged link. Delete everything from `utm_` on (and the "?" or "&" before it), or paste the plain page URL.

### Check: URL must start with https://
The URL was typed without the scheme, such as `shop.example.com/sale`. Add `https://` in front. URLs starting with `http://` are accepted, and in LibreOffice a URL typed in capitals, such as `HTTPS://SHOP.EXAMPLE.COM/Gifts`, was kept exactly as typed while the values were lowercased.

## Template

[Download the .xlsx](templates/tidy-tabs-utm-link-builder.xlsx)

**Links** has yellow input columns **A:F** for rows **5** to **204**, the cleaned values in **H:L**, the "#" position in **M**, the tagged link in **N** and its length in **O**. **Q1** counts links built and **Q2** counts rows showing Check. **How to use** explains each column and quotes the formulas. Yellow cells are for typing; gray cells hold formulas. The sheet only builds text; which sources, mediums and campaign names you use is your call.

For related text jobs, see how to [turn product titles into URL handles](https://tidytabs.blogspot.com/2026/11/how-to-turn-product-titles-into-url.html) and how to [turn order numbers into clickable links](https://tidytabs.blogspot.com/2026/10/how-to-turn-order-numbers-into.html).

Delete the yellow sample rows on Links, then type your own pages and campaigns.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
