---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-increase-or-decrease-evenly.html
title: How to Increase or Decrease Evenly Across a Row in Excel and Google Sheets
labels: excel-formulas, small-business, etsy-sellers
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation): the template with 5 fictional sample rows, a 20-row edge-case copy (change that divides evenly, change 0, change of 1 flat and in the round, more decreases than stitches, k2tog all around, stitches typed as text, negative and decimal stitches, blank Round or Flat, lower-case "round"), a trap copy (every ROUND(n/k) stitches and INT spacing) and 200 random workbooks with 10,389 rows checked against a Python model; 109,829 cell checks, 0 mismatches, 0 error values. Not opened in Excel or Google Sheets.
search_description: Increase or decrease evenly across a row or round in Excel and Google Sheets: the sheet writes the knitting instruction for every size. Free template.
image_prompts: A cozy craft table with a ball of oatmeal wool yarn, a circular knitting needle holding a half-knit hat brim with a bright stitch marker on the needle and a pencil beside a folded paper pattern, soft window light, no people, all writing blurred and unreadable, no logos or brand names
image_alt: Ball of wool yarn beside a circular knitting needle holding a stitch marker
threads: 104 stitches, 12 increases, and "every 9 stitches" leaves you at 115.\nINT(104/12) and MOD(104,12) split it into 8 sections of 9 and 4 sections of 8.\nThe sheet writes *K9, M1* 8 times, *K8, M1* 4 times and ends at 116.
---
Divide the plain stitches into sections with INT and give the leftover sections (MOD) one extra stitch: there is one section per increase in the round and one more when you work flat, and for k2tog decreases you take 2 stitches per decrease out first. For 104 stitches in the round with 12 increases, that writes `*K9, M1* 8 times, *K8, M1* 4 times` and ends at 116 stitches.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template, an edge-case copy, a trap copy and 200 random workbooks were recalculated there, and every value matched an independent Python model. Excel and Google Sheets were not opened for this post.

![Rows tab with five fictional knitting pieces, stitch counts and written increase or decrease instructions](images/2026-12-11-team-01-knitting-increase-or-decrease-evenly-across-a-row-or-round-stitch-instructions-for-every-size-int-mod-excel-google-sheets/knitting-increase-evenly-template.png) *The template with its fictional sample data, PDF export from LibreOffice Calc 24.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Rows** tab, type one piece and size per row from row **5**: **A** Piece / size, **B** Round or Flat (pick from the dropdown), **C** Stitches now, **D** Change. Type `12` for 12 increases (M1) and `-12` for 12 decreases (k2tog).
2. Column **E** (Sections) counts the stretches of plain knitting. In the round there is one section per change. Flat, there is one more, because the row ends with plain stitches after the last change.
3. Column **F** (Plain stitches) is `=IF(E5="","",IF(D5>0,C5,C5-2*ABS(D5)))`. M1 adds a stitch between stitches, so increases use all the stitches. Each k2tog uses 2 stitches, so decreases take 2 per decrease out first.
4. Column **G** (Base) is `=IF(E5="","",IF(F5<0,"",INT(F5/E5)))`, the smaller section size. See [Microsoft's INT help](https://support.microsoft.com/en-us/office/int-function-a6c4af9e-356d-4369-ab6a-cb1fd9d343ef).
5. Column **H** (Sections with one more) is `=IF(G5="","",MOD(F5,E5))`. That many sections get one extra stitch, so the sections add back to the stitch count exactly. See [Microsoft's MOD help](https://support.microsoft.com/en-us/office/mod-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3).
6. Read column **I** (Instruction). It joins the pieces with IF and `&`: the bigger sections first, then the smaller ones, then `K` plus the base for a flat row. It writes "time" when the count is 1 and drops empty parts with their comma.
7. Read column **J** (New count), which is `C5+D5`, and column **K** (Check). Check says OK only when `H5*(G5+1)+(E5-H5)*G5`, plus 2 per k2tog, equals the stitches you typed. **J1** counts Rows OK and **J2** counts Rows showing Check.

The sheet puts the bigger sections first. You can alternate big and small sections around the row instead; the stitch count is the same. It does stitch arithmetic only and does not copy or check any published pattern.

## Example

The sample data is fictional: five pattern rows for one hat in two sizes and three pieces of a size M cardigan.

| Piece / size | Round or Flat | Stitches now | Change | Sections | Base | One more | Instruction | New count |
|---|---|---|---|---|---|---|---|---|
| Hat, child | Round | 80 | 8 | 8 | 10 | 0 | `*K10, M1* 8 times` | 88 |
| Hat, adult | Round | 104 | 12 | 12 | 8 | 8 | `*K9, M1* 8 times, *K8, M1* 4 times` | 116 |
| Cardigan body, M | Flat | 118 | 9 | 10 | 11 | 8 | `*K12, M1* 8 times, *K11, M1* 1 time, K11` | 127 |
| Yoke, M | Round | 100 | -12 | 12 | 6 | 4 | `*K7, k2tog* 4 times, *K6, k2tog* 8 times` | 88 |
| Sleeve, M | Flat | 61 | -5 | 6 | 8 | 3 | `*K9, k2tog* 3 times, *K8, k2tog* 2 times, K8` | 56 |

All five rows show OK, so **J1** shows 5 and **J2** shows 0.

Take the adult hat. INT(104/12) is 8 and MOD(104,12) is 8, so 8 sections of 9 and 4 sections of 8: 72 + 32 = 104 stitches, 12 increases, 116 at the end.

For the yoke, 12 k2tog use 24 stitches, leaving 76 plain. INT(76/12) is 6 and MOD is 4, so 4 sections of 7 and 8 of 6: 28 + 48 + 24 = 100.

The trap is "increase every 9 stitches." 104 / 12 is 8.67, which rounds to 9, but 9 goes into 104 only 11 times. You end at **115 stitches** with **5** stitches left over instead of 116. Rounding down to every 8 is no better: 12 increases use the first 96 stitches and leave 8 plain at the end, so the stretch with no increase across the round join is **16** stitches.

## Troubleshooting

### Your round ends one increase short
You divided the stitches by the increases and rounded, so the spacing was too wide. Split the stitches into two section sizes with INT and MOD as in columns **G** and **H**; Check in **K** confirms the sections add back to your count.

### K says "Check: not enough stitches for that many decreases"
Each k2tog uses 2 stitches, so the decreases need more stitches than you have, such as 20 stitches flat with -12. Lower the change or check the stitch count.

### K says "Check: more changes than plain stitches"
There are fewer plain stitches than sections, such as k2tog all the way around 24 stitches (-12) or 12 increases on 8 stitches. The sheet cannot write a repeat for that; write the row by hand.

### K says "Check: stitches and change must be numbers"
The stitch count or change was typed as text, such as "104" stored as text. Retype it as a plain number. Decimals and negative counts show "Check: whole numbers, stitches 1 or more".

### You use kfb instead of M1
The sheet writes M1, which adds a stitch between stitches. kfb is worked into a stitch, so knit one fewer plain stitch before each kfb: `K8, kfb` instead of `K9, M1`. Decreases are written as k2tog; ssk works the same way in the count.

## Template

[Download the .xlsx](templates/tidy-tabs-knitting-increase-evenly.xlsx)

**Rows** has yellow input columns **A:D** for 100 rows (**5** to **104**), with a Round or Flat dropdown in **B**. Gray formula columns **E:K** hold Sections, Plain stitches, Base, Sections with one more, Instruction, New count and Check. **J1** shows Rows OK and **J2** shows Rows showing Check. **How to use** explains each column, the rounding trap and the kfb note. The sheet prints on US Letter.

Type over the yellow sample rows to grade your own pattern, one row per size.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
