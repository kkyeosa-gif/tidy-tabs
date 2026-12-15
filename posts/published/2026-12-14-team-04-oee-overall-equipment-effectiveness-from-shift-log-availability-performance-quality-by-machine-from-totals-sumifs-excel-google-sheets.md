---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-calculate-oee-from-shift-log-in.html
title: How to Calculate OEE From a Shift Log in Excel and Google Sheets
labels: excel-formulas, small-business
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Calculate OEE from a shift log in Excel and Google Sheets: availability, performance and quality by machine from weekly totals, plus the biggest loss.
image_prompts: A small machine shop floor, a CNC milling machine with its door open beside a manual lathe, a wire bin of finished metal brackets and a smaller red bin of scrapped parts on a steel cart, a paper shift log on a clipboard hanging from the mill, no people, all writing and machine screens blurred and unreadable, no logos or brand names
image_alt: Machine shop mill and lathe with bins of finished and scrapped metal parts
threads: Averaging shift OEEs to get the week?\nThe 2-hour setup shift at 25.0% weighs as much as a full shift, so Mill 1 shows 63.1% instead of 69.7%.\nAdd the minutes with SUMIFS first. Then OEE = ideal minutes of good parts / planned time.
---
OEE = availability x performance x quality, where availability = run time / planned time, performance = ideal cycle time x total parts / run time and quality = good parts / total parts. For a week, add each shift's minutes with `SUMIFS` and take the ratios from the totals, which makes OEE = ideal minutes of good parts / planned time. In the sample shop, Mill 1 runs at 69.7% for the week, not the 63.1% you get by averaging its shift OEEs, and its biggest loss is downtime.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Summary tab with availability, performance, quality and OEE for a mill and a lathe](images/2026-12-14-team-04-oee-overall-equipment-effectiveness-from-shift-log-availability-performance-quality-by-machine-from-totals-sumifs-excel-google-sheets/oee-by-machine-summary-template.png) *The Summary tab of the template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

OEE stands for overall equipment effectiveness. The steps are the same in Excel and Google Sheets.

1. On the **Parts** tab, type one row per part from row **5**: **A** Part #, **B** Description, **C** Ideal cycle time in seconds per part, the fastest steady time the machine can hold.
2. On the **Log** tab, type one row per machine per shift from row **5**: **A** Date, **B** Machine, **C** Part #, **D** Shift minutes, **E** Planned breaks, **F** Downtime, **G** Total parts, **H** Scrap and rework parts.
3. Decide once what counts as downtime and log it the same way every shift. In this sheet, planned breaks are not downtime; stops, waiting and setups are.
4. Column **I** is planned time, shift minus breaks: `=IF(NOT(ISNUMBER(D5)),"",D5-N(E5))`. Column **J** is run time, planned minus downtime: `=IF(I5="","",I5-N(F5))`.
5. Column **K** looks up the part's ideal seconds with INDEX and MATCH (see [Microsoft's INDEX help](https://support.microsoft.com/en-us/office/index-function-a5dcf0dd-996d-40a4-a822-b56b061328bd)).
6. Column **M** turns the parts into ideal minutes: `=IF(OR(K5="",L5=""),"",K5*G5/60)`. Column **N** does the same for good parts only.
7. Columns **O:R** show availability, performance, quality and OEE for that one shift. Performance divides by run time: `=IF(OR(M5="",N(J5)<=0),"",M5/J5)`.
8. On the **Summary** tab, type the **From** date in **B1**, the **To** date in **B2** and each machine name in **A5:A14**.
9. Columns **B:E** add each machine's minutes for those dates. Planned time in **B5** is `=IF($A5="","",SUMIFS(Log!$I$5:$I$504,Log!$B$5:$B$504,$A5,Log!$A$5:$A$504,">="&$B$1,Log!$A$5:$A$504,"<="&$B$2))`. See [Microsoft's SUMIFS help](https://support.microsoft.com/en-us/office/sumifs-function-c9e748f5-7ea7-455d-9406-611cebce642b) or [Google's SUMIFS help](https://support.google.com/docs/answer/3238496).
10. Columns **F:I** take the ratios from those totals: availability `=IF(N(B5)=0,"",C5/B5)`, performance `=IF(N(C5)=0,"",D5/C5)`, quality `=IF(N(D5)=0,"",E5/D5)` and OEE `=IF(N(B5)=0,"",E5/B5)`.
11. Columns **J:L** show the downtime, speed and quality losses in minutes, and **M5** names the largest: `=IF(N(B5)=0,"",IF(MAX(J5:L5)<=0,"None",CHOOSE(MATCH(MAX(J5:L5),J5:L5,0),"Downtime","Speed","Quality")))`.
12. Read row **16** for the whole shop. **B21** says "OK" when nothing needs a look.

This is a production measure from your own log. It makes no benchmark claim and says nothing about safety, staffing or labor.

## Example

The shop, machines, parts and counts are fictional: two machines, nine shifts from 12/07/2026 to 12/11/2026. Here are Mill 1's five shifts.

| Date | Part | Shift | Breaks | Downtime | Parts | Scrap | Avail. | Perf. | Quality | OEE |
|---|---|---|---|---|---|---|---|---|---|---|
| 12/07/2026 | P-310 | 480 | 30 | 45 | 150 | 4 | 90.0% | 92.6% | 97.3% | 81.1% |
| 12/08/2026 | P-310 | 480 | 30 | 120 | 110 | 2 | 73.3% | 83.3% | 98.2% | 60.0% |
| 12/09/2026 | P-100 | 480 | 30 | 60 | 420 | 15 | 86.7% | 80.8% | 96.4% | 67.5% |
| 12/10/2026 | P-100 | 480 | 30 | 20 | 500 | 8 | 95.6% | 87.2% | 98.4% | 82.0% |
| 12/11/2026 | P-310 | 120 | 0 | 75 | 15 | 3 | 37.5% | 83.3% | 80.0% | 25.0% |

On 12/07/2026, 150 parts of P-310 x 150 seconds / 60 = 375 ideal minutes in 405 minutes of run time, so performance is 92.6%.

The Summary for the week:

| Machine | Planned | Run | Availability | Performance | Quality | OEE | Biggest loss |
|---|---|---|---|---|---|---|---|
| Mill 1 | 1,920 | 1,600 | 83.3% | 86.1% | 97.1% | 69.7% | Downtime |
| Lathe 2 | 1,575 | 1,440 | 91.4% | 88.9% | 98.2% | 79.8% | Speed |
| Shop | 3,495 | 3,040 | 87.0% | 87.4% | 97.6% | 74.2% | Downtime |

Mill 1 lost 320 minutes to downtime, 222.5 to speed and 39.75 to quality. Lathe 2 lost more to speed (160) than to downtime (135).

## Troubleshooting

### The weekly OEE does not match the average of the shift OEEs
That is expected. A plain average gives the 2-hour 12/11/2026 setup shift (25.0%) as much weight as a full shift, so it says Mill 1 is at 63.1% and the shop at 70.8%, instead of 69.7% and 74.2%. Multiplying the three averaged factors gives 61.6%. Add the minutes first, then divide, as the Summary does.

### OEE looks too low and downtime seems to count twice
Performance was divided by planned time instead of run time. In a scratch copy of the sample, that made Mill 1's performance 71.7% and its OEE 58.1% instead of 69.7%, and the shop 64.6% instead of 74.2%. Availability already takes out the stops, so performance must use run time (column **J**).

### A row says "Check: performance over 100% (ideal cycle time too slow or count wrong)"
In an edge copy, a Lathe 2 row with 240 shift minutes, 15 of breaks and 500 parts of P-220 at 30 seconds showed performance 111.1%. Fix the part count, or lower the ideal cycle time on **Parts** to what the machine really holds.

### A machine's shifts are missing from the Summary
The name in **Log** column **B** does not match **Summary A5:A14**. In an edge copy, "mill 1 " typed with a trailing space showed "Note: machine not listed on Summary (not counted)", and **B19** counted the rows left out. Fix the name or add it to **A5:A14**.

## Template

[Download the .xlsx](templates/tidy-tabs-oee-shift-log.xlsx)

**Parts** has 100 rows: yellow inputs in **A:C** and a gray Check in **D**.

**Log** has 500 shift rows: yellow inputs in **A:H**, gray formulas from planned time to OEE in **I:R**, and Check in **S**. Machine and Part # have dropdown lists.

**Summary** has the dates in **B1:B2**, up to 10 machines in **A5:A14** with minutes, ratios, losses, biggest loss and shift count, the shop total in row **16**, and row counts plus an overall Check in **B18:B21**.

**How to use** lists the steps, the sample results and the common mistakes.

Type over the yellow sample rows with your own. All tabs print on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
