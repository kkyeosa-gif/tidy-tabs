---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-track-gift-card-balances-and.html
title: How to Track Gift Card Balances and Redemptions in Excel and Google Sheets
labels: gift-cards, small-business-finance, customer-tracking
tested_in: Steps from Microsoft/Google help pages; not hands-on tested.
image_prompts: A short stack of blank plastic gift cards fanned out next to a small receipt printer roll and a spiral notepad with handwritten tally marks on a retail counter, no visible text or screens.
image_alt: Stack of blank gift cards and a receipt printer on a store counter
search_description: Track what each gift card was sold for and what's been redeemed with a simple log and a SUMIFS formula, so you always know the outstanding balance per code.
threads: Selling gift cards this season? Keep one log for "sold" and one for "redeemed," then let a formula net them out per code.\nOne SUMIFS pulls total sold minus total redeemed so you catch an overdrawn card before someone tries to spend more than they have left.
---

Track gift card balances by logging every sale and every redemption as rows in one transaction log, then use `SUMIFS` on a summary tab to net sold minus redeemed for each code: `=SUMIFS(Transactions!D:D,Transactions!B:B,A2,Transactions!C:C,"Sold")-SUMIFS(Transactions!D:D,Transactions!B:B,A2,Transactions!C:C,"Redeemed")`.

> Works in: Excel (Microsoft 365 and Excel 2016 or later) and Google Sheets. Steps from Microsoft/Google help pages; not hands-on tested.

## Steps

1. Create a sheet named **Transactions** with columns for Date, Gift Card Code, Type, and Amount. Every row is one event: a card being sold or a card being redeemed.
