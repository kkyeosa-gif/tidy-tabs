---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-convert-cups-tablespoons-and.html
title: How to Convert Cups, Tablespoons and Teaspoons in Excel and Google Sheets
labels: measurements, food-business, handmade-business
tested_in: Steps from Microsoft/Google help pages; not hands-on tested.
image_prompts: A kitchen counter with a set of nested measuring cups, a row of measuring spoons, and a handwritten recipe card scaled up with doubled quantities crossed out and rewritten.
image_alt: Measuring cups, measuring spoons and a recipe card on a kitchen counter
search_description: Convert cups, tablespoons, teaspoons and fluid ounces in Excel and Google Sheets with CONVERT, plus a formula table for scaling recipes.
threads: Scaling a recipe or candle batch and tired of doing cup-to-tablespoon math by hand? Excel and Google Sheets both have a CONVERT function that does it for you, like =CONVERT(1,"cup","tbs") which returns 16. One catch: the unit codes are case sensitive, so "tbs" and "TBS" aren't the same thing.
---
Use the built-in `CONVERT` function with US volume unit codes like `"tsp"`, `"tbs"`, `"cup"`, `"oz"`, `"pt"`, `"qt"`, and `"gal"`. For example, `=CONVERT(1,"cup","tbs")` returns 16, and the same formula works in both Excel and Google Sheets.

> Works in: Excel (Microsoft 365, Excel 2016 and later) and Google Sheets. Steps come from Microsoft's and Google's help pages for the CONVERT function, not from hands-on testing.

![Spreadsheet example with columns Original amount, Formula, Result](images/2026-12-04-zauto-02-how-to-convert-cups-tablespoons-and-teas/how-to-convert-cups-tablespoons-and-teaspoons-in-e-example.png) *The example from this post laid out in a spreadsheet. Rendered with LibreOffice Calc.*

## Steps

1. Pick the cell where you want the converted amount to show.
2. Type `=CONVERT(value, "from_unit", "to_unit")`, where `value` is the amount or a cell reference.
3. Use the unit codes exactly as written below, in quotes, and matching the upper/lower case shown.
4. Press **Enter**. Wrap the formula in `ROUND()` if you want a cleaner number instead of a long decimal.

### Unit codes to use

| Measurement | Code |
|---|---|
| Teaspoon (US) | `"tsp"` |
| Tablespoon (US) | `"tbs"` |
| Fluid ounce (US) | `"oz"` |
| Cup (US) | `"cup"` |
| Pint (US) | `"pt"` |
| Quart (US) | `"qt"` |
| Gallon (US) | `"gal"` |

These are US customary units, which is what US recipes and product labels use. Metric volume codes like `"l"` (liter) and `"ml"` also work if you ever need them.

## Example

Sample recipe quantities, scaled with `CONVERT`:

| Original amount | Formula | Result |
|---|---|---|
| 1 cup | `=CONVERT(1,"cup","tbs")` | 16 tbs |
| 3 tbs | `=CONVERT(3,"tbs","tsp")` | 9 tsp |
| 8 oz | `=CONVERT(8,"oz","cup")` | 1 cup |
| 2 cups | `=CONVERT(2,"cup","qt")` | 0.5 qt |
| 1.5 qt | `=CONVERT(1.5,"qt","cup")` | 6 cup |

If a batch recipe lists "2/3 cup oil" and you're scaling it up by 1.5x, put `0.666667` and `1.5` in two cells, multiply them, then wrap the result in a `CONVERT` call to see it in tablespoons:

```
=CONVERT(0.666667*1.5, "cup", "tbs")
```

That returns 16, which is easier to measure out than 1 cup of oil.

## Troubleshooting

### The formula returns #N/A or #NAME?
A unit code is misspelled or missing its quote marks. Unit codes must be typed exactly, including quotes around each one, like `"tbs"` not `tbs`.

### The result looks wrong for the unit I meant
Unit codes are case sensitive. `"pt"` is pint; other letter combinations map to different units entirely. Copy the code straight from the table above instead of retyping it.

### The number has too many decimal places
`CONVERT` doesn't round. Wrap it: `=ROUND(CONVERT(2,"cup","tbs"),1)`. For amounts you'll measure by hand, round to the nearest 1/4 teaspoon or tablespoon rather than showing six decimal places.

### I need UK or Imperial cups, not US
`CONVERT`'s `"cup"`, `"tbs"`, and `"tsp"` codes are US customary measures. There's no built-in Imperial cup code, so for UK conversions you'd need to multiply by a conversion factor instead of relying on `CONVERT`.

### The cell shows a formula instead of a result
Check that the cell isn't formatted as Text. Select the cell, set the format back to **Number** or **General**, then retype the formula.

## Copy-paste setup

Use this layout for a simple recipe scaling sheet:

| A: Ingredient | B: Original Amount | C: Original Unit | D: Scale Factor | E: Scaled Amount | F: Convert To | G: Converted Result |
|---|---|---|---|---|---|---|
| Butter | 0.5 | cup | 1.5 | `=B2*D2` | tbs | `=CONVERT(E2,C2,F2)` |
| Vanilla | 2 | tsp | 1.5 | `=B3*D3` | tsp | `=CONVERT(E3,C3,F3)` |
| Flour (cups) | 2.25 | cup | 1.5 | `=B4*D4` | cup | `=CONVERT(E4,C4,F4)` |

Column headers to type into row 1: `Ingredient`, `Original Amount`, `Original Unit`, `Scale Factor`, `Scaled Amount`, `Convert To`, `Converted Result`.

Notes on the setup:
- Column C and F hold the unit codes as plain text (`cup`, `tbs`, `tsp`, `oz`, `pt`, `qt`, `gal`) without quotes in the cell itself; the formula in column G adds the quotes for you by referencing the cells.
- `=B2*D2` in column E just multiplies the original amount by your scale factor (1.5 for a batch and a half, 0.5 to cut a recipe in half).
- If you want the converted result rounded to one decimal, change column G's formula to `=ROUND(CONVERT(E2,C2,F2),1)`.

For the official list of unit codes CONVERT supports, see Microsoft's [CONVERT function page](https://support.microsoft.com/en-us/office/convert-function-d785bef1-808e-4aac-bdcd-666c810f9af2) and the [Google Sheets function list](https://support.google.com/docs/table/25273).
