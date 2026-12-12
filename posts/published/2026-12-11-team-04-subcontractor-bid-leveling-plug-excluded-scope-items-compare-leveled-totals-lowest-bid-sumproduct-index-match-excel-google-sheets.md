---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-level-subcontractor-bids-with.html
title: How to Level Subcontractor Bids With Plug Numbers in Excel and Google Sheets
labels: excel-formulas, small-business, lookup
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template, 2 trap copies (pick the lowest base bid, count a blank line as included), 14 edge-case copies (exc and EXC in lower and upper case, $500 typed as text, Excluded typed, a tie, a missing plug, all lines Inc, a blank or text base bid, a 4th bidder, an add on a row with no scope item, no bidder names, all 30 scope lines filled) and 200 random workbooks checked against a Python model; 16,325 checks, 0 mismatches. Not opened in Excel or Google Sheets.
search_description: Level subcontractor bids in Excel and Google Sheets: add your plug for each excluded or blank scope line and pick the lowest leveled total. Free template.
image_prompts: A plywood table inside an unfinished office build-out with a rolled set of electrical drawings held open by a tape measure, three stapled printed bids side by side and a highlighter, bare metal studs and a work light in the background, no faces visible, all writing blurred and unreadable, no logos or brand names
image_alt: Rolled electrical drawings and three stapled printed bids on a plywood jobsite table
threads: Level the bids before you pick the cheapest.\nAdd your plug for every Exc or blank scope line, plus any add the bidder priced.\nSample: the $36,900.00 low base bid levels to $41,600.00, $500.00 above the low leveled bid.
---
Level every bid before you compare: leveled total = base bid + your plug value for each scope line the bidder marks "Exc" or leaves blank + any add the bidder priced, `=C5+SUMPRODUCT(((C6:C35="Exc")+(C6:C35=""))*($A$6:$A$35<>""),$B$6:$B$35)+SUM(C6:C35)` in row **37**, then pick the lowest leveled total with `=MIN(C37:H37)` in **B45** and the bidder with `=INDEX($C$4:$H$4,MATCH(B45,$C$37:$H$37,0))` in **B46**. Blank lines count at your plug and are flagged so you can ask the bidder.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, trap copies, edge-case copies and 200 random workbooks were recalculated there and matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Bids tab leveling three fictional electrical bids with plug values, ranks and the low bidder](images/2026-12-11-team-04-subcontractor-bid-leveling-plug-excluded-scope-items-compare-leveled-totals-lowest-bid-sumproduct-index-match-excel-google-sheets/subcontractor-bid-leveling-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Bids** tab, type the job in **B1** and the trade in **B2**.
2. Type up to 6 bidder names in **C4:H4** and each base bid in row **5**, as plain numbers.
3. From row **6** to row **35**, type one scope item per row in column **A**: only the lines bidders handle differently, such as permits or cleanup.
4. In column **B**, type your plug for each line: your own estimate of what that line costs you if a bidder leaves it out.
5. In each bidder cell, type **Inc** if the bid includes the line, **Exc** if it excludes it, a plain number if they priced it as an add (500, not $500), or leave it blank if the bid does not say. Blank cells on a named line turn red.
6. Row **37** (Leveled total) adds the base bid, your plug for every Exc or blank line, and the priced adds. `($A$6:$A$35<>"")` skips rows with no scope item. See [Microsoft's SUMPRODUCT help](https://support.microsoft.com/en-us/office/sumproduct-function-16753e75-9f68-4874-94ac-4d2145a2fd2e).
7. Read the rows under it: **38** Plugs added, **39** Priced adds `=SUM(C6:C35)`, **40** Lines to ask about `=SUMPRODUCT((C$6:C$35="")*($A$6:$A$35<>""))`, **41** Rank `=COUNTIF($C$37:$H$37,"<"&C37)+1` and **42** Check.
8. Read column **I** (Line check) for lines with a problem or a blank to ask about.
9. Read the summary: **B45** lowest leveled total, **B46** low bidder, **B47** next lowest `=SMALL(C37:H37,2)`, **B48** the gap, and **B49:B52** for what the lowest base bid looks like once leveled. **B55** says OK, Check, or a tie note. See [Microsoft's INDEX and MATCH help](https://support.microsoft.com/en-us/office/look-up-values-with-vlookup-index-or-match-68297403-7c3c-4150-9e3c-4d348188976b).

Plugs are your own estimates. The sheet compares the numbers on the bids only; it is not advice on contract terms, bonding, licensing or which sub to hire.

## Example

The sample data is fictional: three electrical bids for a 2nd floor tenant build-out, with these plugs.

| Scope item | Plug | Bright Line Electric | Cedar Electric Co. | Delta Power & Light |
|---|---|---|---|---|
| Base bid | | $38,900.00 | $41,250.00 | $36,900.00 |
| Permit and inspection fees | $850.00 | Exc | Inc | Exc |
| Install owner-supplied light fixtures | $1,200.00 | Inc | Inc | Exc |
| Temporary power | $600.00 | Inc | Inc | Exc |
| Cleanup and haul-off | $450.00 | Exc | Inc | (blank) |
| Patch walls after rough-in | $900.00 | Exc | Inc | Exc |
| After-hours work (2 nights) | $700.00 | Inc | $500.00 | Exc |
| Plugs added | | $2,200.00 | $0.00 | $4,700.00 |
| Priced adds | | $0.00 | $500.00 | $0.00 |
| **Leveled total** | | **$41,100.00** | **$41,750.00** | **$41,600.00** |
| Rank | | 1 | 3 | 2 |
| Check | | OK | OK | Ask about 1 line(s) |

The summary shows **B45** $41,100.00, **B46** Bright Line Electric, **B47** $41,600.00 and **B48** $500.00. **I9** shows "Ask: 1 bidder(s) left this blank" for Delta's cleanup line.

The trap is the lowest base bid. **B49** shows $36,900.00 and **B50** Delta Power & Light, $2,000.00 under Bright Line. Once leveled, **B51** shows Delta at $41,600.00, and **B52** shows it is $500.00 above the low leveled bid.

## Troubleshooting

### The cheapest bid turns out to cost more
You compared base bids. Delta's $36,900.00 base leaves out five lines and is silent on a sixth, so it levels to $41,600.00. Compare row **37**, not row **5**.

### A bidder who skipped a line looks almost as cheap as the low bid
The blank line was treated as included. In a LibreOffice copy where only "Exc" got the plug, Delta showed $41,150.00, only $50.00 from the low bid instead of $500.00. Leave blanks counted at the plug until the bidder answers, then type Inc, Exc or their price.

### A priced add is not in the leveled total
The add was typed as text, such as "$500". In a LibreOffice copy, Cedar dropped to $41,250.00, and **C42** and **B55** showed Check. Type 500 as a plain number. Typing "Excluded" instead of Exc also shows Check, and that line gets no plug.

### A leveled total dropped and Check says "plug missing"
A line that a bidder marked Exc or left blank has no plug in column **B**. With the cleanup plug blank, Bright Line showed $40,650.00 and Delta $41,150.00, and **I9** showed "Check: plug needed". Type your estimate in **B9**.

### Two bidders have the same lowest total
`MATCH` returns the first bidder from the left, **B53** counts the tied bidders, and **B55** shows "Note: tie for lowest (first one shown)". In LibreOffice, "exc" and "EXC" also matched "Exc"; that was not checked in Excel or Google Sheets.

## Template

[Download the .xlsx](templates/tidy-tabs-bid-leveling.xlsx)

**Bids** has the job and trade in **B1:B2**, up to 6 bidder names in **C4:H4**, base bids in row **5**, 30 scope lines in rows **6** to **35** with plugs in column **B** and a Line check in column **I**. Rows **37** to **42** hold Leveled total, Plugs added, Priced adds, Lines to ask about, Rank and Check, and the summary is in **A44:B55**. Yellow cells are for typing. The Bids tab prints on one US Letter page in landscape.

**How to use** repeats the steps, the sample results and the two common mistakes.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
