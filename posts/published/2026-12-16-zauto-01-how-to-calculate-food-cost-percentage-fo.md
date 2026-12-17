---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-calculate-food-cost-percentage.html
title: How to Calculate Food Cost Percentage for a Restaurant Menu in Excel and Google Sheets
labels: food-business, pricing, formulas
tested_in: Steps from Microsoft/Google help pages; not hands-on tested.
image_prompts: A restaurant kitchen prep counter with a digital kitchen scale, a stack of handwritten recipe index cards, and a clipboard with a price list clipped to it, no readable text or UI visible.
image_alt: Kitchen prep counter with a scale, recipe cards and a clipboard price list
search_description: Calculate food cost percentage for each menu item in Excel or Google Sheets, compare it to a target, and find the price that hits your margin.
threads: Menu pricing math in two cells: food cost % = ingredient cost / menu price\nIf a dish is running 35% and your target is 30%, flip the formula around (cost / target %) to see what you should actually be charging\nFull breakdown with a sample menu on Tidy Tabs
---
Divide each dish's ingredient cost by its menu price to get its food cost percentage, then compare that to your target (many full-service restaurants aim for roughly 28% to 35%, though targets vary by concept and dish). The formula is `=IngredientCost/MenuPrice`, formatted as a percentage. To find the price that would hit a target percentage instead, use `=IngredientCost/TargetPercent`.

> Works in: Excel (Windows, Mac, and Excel for the web) and Google Sheets. These are plain division and percentage formatting, so the formulas themselves don't change between versions — only the menu paths for formatting and conditional formatting differ slightly, as noted below.

![Spreadsheet example with columns Dish, Ingredient Cost, Menu Price, Food Cost %](images/2026-12-16-zauto-01-how-to-calculate-food-cost-percentage-fo/how-to-calculate-food-cost-percentage-for-a-restau-example.png) *The example from this post laid out in a spreadsheet. Rendered with LibreOffice Calc.*

## Steps

1. Make a column for each menu item's **ingredient cost** — the plate cost of everything in the dish, not the menu price.
2. Add a column for the current **menu price**.
3. In a new column, type `=B2/C2` (ingredient cost divided by menu price) to get food cost percentage.
4. Format that column as a percentage.
   - **Excel:** select the column, then on the **Home** tab, open the **Number Format** dropdown and choose **Percentage** (or click the **%** button in the Number group). The keyboard shortcut `Ctrl+Shift+%` also applies percentage formatting.
   - **Google Sheets:** select the column, then **Format > Number > Percent**.
5. Add a **target %** column with your goal food cost percentage for that dish (steak and seafood usually run higher than pasta or salads).
6. Add a **suggested price** column with `=IngredientCost/TargetPercent` to see what the dish would need to sell for to hit that target.
7. Use conditional formatting to flag any dish where food cost % is higher than target %, so you can see which items need a price change or a recipe fix at a glance.
   - **Excel:** **Home > Conditional Formatting > New Rule** with a formula like `=D2>E2`.
   - **Google Sheets:** **Format > Conditional formatting** with a custom formula of `=D2>E2`.

## Example

Sample data below is fictional, built for this post.

| Dish | Ingredient Cost | Menu Price | Food Cost % | Target % | Suggested Price |
|---|---|---|---|---|---|
| Classic Burger | $2.75 | $12.00 | 22.9% | 30% | $9.17 |
| Caesar Salad | $1.40 | $9.50 | 14.7% | 28% | $5.00 |
| Ribeye Steak | $9.80 | $28.00 | 35.0% | 32% | $30.63 |
| Veggie Wrap | $1.90 | $8.00 | 23.8% | 28% | $6.79 |

The Ribeye is running hotter than its 32% target. Either the menu price needs to move closer to $30.63, or the plate cost needs to come down — smaller portion, different cut, or a cheaper side.

## Troubleshooting

### Food cost percentage looks way too high
Check that the ingredient cost includes everything on the plate — sides, sauce, garnish — and not just the protein. A burger's cost should include the bun, cheese, and fries, not just the patty.

### The column shows 0.229 instead of 22.9%
The cell has the right value but the wrong number format
