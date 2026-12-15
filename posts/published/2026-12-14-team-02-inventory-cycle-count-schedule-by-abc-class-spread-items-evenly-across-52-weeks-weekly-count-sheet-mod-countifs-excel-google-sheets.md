---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-make-inventory-cycle-count.html
title: How to Make an Inventory Cycle Count Schedule in Excel and Google Sheets
labels: excel-formulas, small-business, inventory
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Make an inventory cycle count schedule in Excel and Google Sheets: count A, B and C items on their own intervals, spread evenly over 52 weeks.
image_prompts: The back storeroom of a small tea and teaware shop, metal shelving with plastic bins of tea tins and boxed teapots, a clipboard with a printed count sheet and a pencil resting on one shelf, a small step stool in the aisle, no people, all writing and labels blurred and unreadable, no logos or brand names
image_alt: Storeroom shelves of tea tins and boxed teapots with a count sheet on a clipboard
threads: Spread cycle counts by slot instead of starting every item in week 1.\nNumber items inside their class with COUNTIF($D$5:D5,D5), then slot = MOD(E5-1,F5).\n40 items counted every 4, 13 and 26 weeks: 179 counts in 2027, never more than 4 in one week.
---
Number each item inside its class with a running `=COUNTIF($D$5:D5,D5)`, give it the slot `=MOD(E5-1,F5)` (the remainder of position minus 1 over the class interval), and count it in week w whenever `MOD(w-1, interval)` equals that slot. `COUNTIFS` on class and slot then shows each week's load. In the sample shop, 40 items with A, B and C items counted every 4, 13 and 26 weeks need 179 counts in 2027 and never more than 4 in one week.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its fictional sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Weeks tab counting A, B and C items weekly beside the week 3 count sheet](images/2026-12-14-team-02-inventory-cycle-count-schedule-by-abc-class-spread-items-evenly-across-52-weeks-weekly-count-sheet-mod-countifs-excel-google-sheets/cycle-count-schedule-template.png) *The Weeks tab (weeks 1 to 14 of 52) and Count Sheet tab of the template with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On **Settings**, type the Monday of your first counting week in **B1** and the weeks in the plan in **B2**.
2. In rows **5** to **7**, type each class in **A** and how often to count it in **B**, in weeks (the sample uses 4, 13 and 26). The classes and intervals are your call.
3. On the **Items** tab, type one row per item from row **5**: **A** SKU, **B** Item, **C** Bin and **D** Class.
4. Column **E** numbers each item inside its class: `=IF(D5="","",COUNTIF($D$5:D5,D5))`. The third A item gets 3 on any row.
5. Column **F** looks up the class's interval on Settings, and column **G** turns the position into a slot: `=IF(OR(E5="",N(F5)<1),"",MOD(E5-1,F5))`. Seven A items on a 4-week interval get slots 0, 1, 2, 3, 0, 1, 2. See [Microsoft's MOD help](https://support.microsoft.com/en-us/office/mod-function-9b6cd169-b6ee-406a-a97b-edf2a9dc24f3) or [Google's MOD help](https://support.google.com/docs/answer/3093497).
6. Columns **H** and **I** show the first count week and its date, and **J** the number of counts in the plan.
7. On the **Weeks** tab, each class column counts the items whose slot matches that week. The core of **C5** is `COUNTIFS(Items!$D$5:$D$504,Settings!$A$5,Items!$G$5:$G$504,MOD(A5-1,Settings!$B$5))`. See [Microsoft's COUNTIFS help](https://support.microsoft.com/en-us/office/countifs-function-dda3dc6e-f74e-4aee-88bc-aa8c2a866842).
8. Under the weeks, **F58:F62** show counts in plan, most and fewest in a week, the busiest week and weeks with nothing to count.
9. On the **Count Sheet** tab, type a week number in **B1** and print. **B3** shows how many items are due, and rows **6** onward list them with **Counted** and **Notes** blank for a pen.
10. Before printing, check **Settings B9**, **Items** column **M** and **Count Sheet C1**.

This is a counting schedule only. It is not an inventory valuation for taxes or books. Ask your accountant whether you still need a full year-end count.

To sort items into classes, see [How to Find the Products That Make Up 80 Percent of Your Sales](https://tidytabs.blogspot.com/2026/10/how-to-find-products-that-make-up-80.html).

## Example

The shop, items and bins are fictional: an online tea and kitchen goods shop with 40 items (7 A, 11 B, 22 C), week 1 starting Monday 01/04/2027, 52 weeks.

| Class | Count every | Items | Counts per item | Counts in plan | Average per week |
|---|---|---|---|---|---|
| A | 4 weeks | 7 | 13 | 91 | 1.75 |
| B | 13 weeks | 11 | 4 | 44 | 0.85 |
| C | 26 weeks | 22 | 2 | 44 | 0.85 |
| Total | | 40 | | 179 | 3.44 |

On the Weeks tab, 30 weeks have 4 items, 16 have 3, 5 have 2 and 1 week has 1 (week 52, 12/27/2027). No week is empty.

With **B1** set to 3, the Count Sheet shows week of 01/18/2027, 4 items to count and OK in **C1**:

| # | SKU | Item | Bin | Class |
|---|---|---|---|---|
| 1 | TK-107 | Cast iron teapot | A2-02 | C |
| 2 | TK-108 | Matcha whisk | A2-03 | B |
| 3 | TK-109 | Ceramic mug 12 oz | A2-04 | A |
| 4 | TK-132 | Measuring spoons | D1-02 | A |

The A items start in weeks 1, 2, 3, 4, 1, 2 and 3 in list order, the B items in weeks 1 to 11 and the C items in weeks 1 to 22.

## Troubleshooting

### Week 1 has 40 items and most weeks have none
Every item was given week 1 as its start (slot 0 for all). In a copy of the sample, that put 40 items in week 1 and 33 in week 27, and left 36 of 52 weeks with nothing to count. Use the slot from **G** instead.

### Some weeks have 7 items and others 1
The slot was taken from the row number across all items (`MOD(ROW()-5,F5)`) instead of the position inside the class. In the sample that gave weeks from 1 to 7 items and put 4 of the 7 A items (TK-101, TK-109, TK-113 and TK-125) in week 1. Keep the running `COUNTIF($D$5:D5,D5)` in **E**.

### Deleting a discontinued item moved other items to new weeks
Every later item in that class moves up one position, so its slot changes. In a copy of the sample, deleting TK-106 moved TK-109 from week 3 to 2 and TK-119 from 1 to 4, among others. Typing X as the class does the same thing (the row shows "Note: discontinued (X), not counted"). To keep everyone's weeks, type a new item of the same class over the old row instead.

### A row says "Check: class not on Settings (not scheduled)"
The class in **D** is not on Settings, so the item is never counted. Fix the class or add it on Settings. Lower case is fine: LibreOffice counted "a" as "A".

### The Count Sheet list is empty
**B1** is not a whole number from 1 to the weeks in your plan. A week of 53, 0, 2.5 or text leaves the list empty, and **C1** says "Check: week # must be a whole number from 1 to 52".

## Template

[Download the .xlsx](templates/tidy-tabs-cycle-count-schedule.xlsx)

**Settings** has the week 1 date and weeks in plan, three classes with their intervals (yellow), counts per class, a Settings check in **B9** and the how-to notes. Counts per item is labeled "at least": an interval like 6 weeks gives some items 8 counts and some 9, and **Items** column **J** shows the real number.

**Items** holds 500 rows: yellow SKU, Item, Bin and Class, then the gray schedule columns and Check. Rows due in the Count Sheet week are shaded green.

**Weeks** lists up to 52 weeks with the count per class and in total.

**Count Sheet** lists up to 100 items for the chosen week, with "Counted by" and "Date counted" lines, and prints with gridlines on US Letter.

Type over the yellow sample cells with your own items. Add new items at the bottom; if a new item's first count week is already past, it is next due in the next week with its slot.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
