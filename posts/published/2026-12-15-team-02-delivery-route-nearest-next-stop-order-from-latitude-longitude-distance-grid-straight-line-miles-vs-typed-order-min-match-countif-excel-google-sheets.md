---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-plan-shorter-delivery-route-with.html
title: How to Plan a Shorter Delivery Route With the Nearest Next Stop in Excel and Google Sheets
labels: excel-formulas, small-business, shipping
tested_in: LibreOffice Calc 24.2.7.2 (Linux, headless recalculation of the template with its fictional sample data, edge cases and 200 random sets checked against a Python model); not tested in Excel or Google Sheets
search_description: Plan a shorter delivery route in Excel and Google Sheets: a miles grid from latitude and longitude, then the nearest stop you have not visited yet.
image_prompts: The open rear hatch of a small delivery van at a quiet residential curb, plastic crates of paper-wrapped parcels and boxed orders stacked inside, a printed stop list with handwritten check marks clipped to a clipboard on top of the crates, a folded paper road map on the cargo floor, no people, all writing, labels and maps blurred and unreadable, no logos or brand names
image_alt: Van hatch open with crates of parcels and a stop list on a clipboard
threads: The order the orders came in is not a route.\n12 sample deliveries: 70.68 straight-line miles as typed, 29.56 going to the nearest stop not yet visited.\nCOUNTIF($B$6:$B6,H$4) skips stops already on the route, and MATCH on MIN picks the closest one left.
---
Build a grid of straight-line miles between every pair of stops from their latitude and longitude, then at each step go to the closest stop you have not visited yet: `COUNTIF($B$6:$B6,H$4)` on the route so far skips visited stops and `INDEX($H$4:$AF$4,MATCH(MIN(H7:AF7),H7:AF7,0))` picks the nearest one left. In the sample, 12 deliveries driven in the order they were typed come to 70.68 straight-line miles round trip, and the nearest-next order comes to 29.56.

> Works in: LibreOffice Calc 24.2.7.2 (Linux) only. The template was recalculated headless with its sample data, edge cases and 200 random sets, and every value matched a Python model. Excel and Google Sheets were not tested for this post.

![Route tab ordering 12 deliveries by nearest stop, 29.56 miles versus 70.68 as typed](images/2026-12-15-team-02-delivery-route-nearest-next-stop-order-from-latitude-longitude-distance-grid-straight-line-miles-vs-typed-order-min-match-countif-excel-google-sheets/delivery-route-nearest-stop-template.png) *The Route tab of the template (candidate miles grid, Map links and empty step rows hidden) with its fictional sample data, PDF export from LibreOffice Calc 24.2.7.2*

## Steps

The steps are the same in Excel and Google Sheets.

1. On the **Stops** tab, type the start name in **B1** ("Shop"), its latitude in **B2** and its longitude in **B3**. Pick Yes or No in **B4** for the drive back. **B5** (25 miles) flags stops that far out, which catches typos.
2. From row **7**, type each stop in the order the orders came in: **B** Stop, **C** Address, **D** Latitude, **E** Longitude. Up to 25 stops fit in rows 7 to 31. To copy coordinates, follow [Google's Maps Help page](https://support.google.com/maps/answer/18539). In the US, latitude is positive and longitude has a minus sign.
3. The **Distances** tab builds a 26 x 26 grid in **D5:AC30**, with the start as 0 and stops 1 to 25. Each cell is the haversine distance with a 3958.8-mile Earth radius: `=IF(OR($B5="",D$2=""),"",2*3958.8*ASIN(MIN(1,SQRT(SIN(RADIANS(D$2-$B5)/2)^2+COS(RADIANS($B5))*COS(RADIANS(D$2))*SIN(RADIANS(D$3-$C5)/2)^2))))`. See [Microsoft's ASIN help](https://support.microsoft.com/en-us/office/asin-function-81fb95e5-6d6f-48c4-bc45-58f955c6d347) or [Google's RADIANS help](https://support.google.com/docs/answer/3093437).
4. On the **Route** tab, the candidate grid in **H7:AF31** shows, for each step, the miles from the stop you are at to every stop not yet on the route: `=IF(OR($A7>$B$1,$B6=""),"",IF(INDEX(Stops!$F$7:$F$31,H$4)=0,"",IF(COUNTIF($B$6:$B6,H$4)>0,"",INDEX(Distances!$D$5:$AC$30,$B6+1,H$4+1))))`. See [Microsoft's COUNTIF help](https://support.microsoft.com/en-us/office/countif-function-e0de10c6-f885-4e71-abb4-1f464816df34) or [Google's COUNTIF help](https://support.google.com/docs/answer/3093480).
5. **B7** picks the closest stop left: `=IF(OR($A7>$B$1,COUNT(H7:AF7)=0),"",INDEX($H$4:$AF$4,MATCH(MIN(H7:AF7),H7:AF7,0)))`. See [Microsoft's MIN help](https://support.microsoft.com/en-us/office/min-function-61635d12-920f-4ce2-a70f-96f202dcc152) or [Google's MIN help](https://support.google.com/docs/answer/3094017).
6. **C7** and **D7** pull the stop name and address, **E7** the miles from the previous stop and **F7** the running miles. **G7** is a Map link built with `HYPERLINK` to a Google Maps search for the coordinates. See [Microsoft's HYPERLINK help](https://support.microsoft.com/en-us/office/hyperlink-function-333c7ce6-c5ae-4164-9c47-7de9b76f577f) or [Google's HYPERLINK help](https://support.google.com/docs/answer/3093313).
7. Row **33** adds the leg back to the start. **E35** is the total for this order, **E36** the total in the order you typed and **E37** the miles saved. **B3** says OK or what to fix.
8. Print the Route tab for the driver. The print area, **A1:G38**, leaves out the candidate grid.

These are straight-line miles, not road miles or drive time. Road miles are longer, so use the totals to compare orders, not to bill.

Nearest next stop is a rule of thumb, not the shortest possible route. For the sample, an exact search in Python (not in the template) found 28.67 miles by swapping the last two stops, about 0.9 mile (3.1%) shorter than 29.56.

## Example

The shop, orders, names, addresses and coordinates are fictional sample data.

| Step | Stop # | Stop | Address | Miles from previous | Running miles |
|---|---|---|---|---|---|
| 1 | 7 | Order 1207 Rivera | 14 Elm St | 1.40 | 1.40 |
| 2 | 4 | Order 1204 Garcia | 27 Oak Ct | 2.00 | 3.40 |
| 3 | 9 | Order 1209 Foster | 77 Water St | 2.65 | 6.04 |
| 4 | 11 | Order 1211 Lopez | 9 Market St | 1.63 | 7.67 |
| 5 | 2 | Order 1202 Brooks | 42 Mill St | 1.24 | 8.91 |
| 6 | 5 | Order 1205 Kim | 310 Park Pl | 2.21 | 11.12 |
| 7 | 8 | Order 1208 Cohen | 220 Grove Ave | 2.00 | 13.13 |
| 8 | 3 | Order 1203 Nguyen | 905 Ridge Rd | 1.96 | 15.09 |
| 9 | 12 | Order 1212 Shah | 402 North Rd | 1.90 | 16.99 |
| 10 | 6 | Order 1206 Walsh | 61 Hilltop Dr | 3.68 | 20.67 |
| 11 | 1 | Order 1201 Patel | 118 Linden Ave | 2.55 | 23.21 |
| 12 | 10 | Order 1210 Adams | 1500 West Ln | 2.56 | 25.77 |
| Back | 0 | Shop | Start | 3.79 | 29.56 |

**E35** shows 29.56 straight-line miles. Driven in the order typed (Patel, Brooks, Nguyen and so on), the trip is 70.68 miles in **E36**, so **E37** shows 41.12 saved.

With **B4** set to No, the route ends at Adams: 25.77 miles against 65.52 in the order typed, 39.75 saved.

## Troubleshooting

### Sorting by distance from the shop still zigzags
Closest-to-the-shop first ignores where the van is after each stop. With the sample stops typed that way, **E36** came to 53.24 miles; the nearest-next route stayed at 29.56.

### The total jumped to thousands of miles
A longitude lost its minus sign. Typing Kim's longitude as 82.96 put that stop 6,840.91 miles from the shop, and **E35** rose to 13,706.78. Column **I** on Stops shows "Check: longitude needs its minus sign in the US"; the stop stays on the route until you fix it.

### A stop is missing from the route
Its coordinates were typed as text, such as "39.9905 N", or its name is blank. Column **I** on Stops shows a Check and the stop is left out. Type plain numbers and a name.

### Two stops show 0.00 miles between them
Two orders go to the same address. The tie goes to the lower stop #, and the other order follows at 0.00 miles. That is expected.

### Every distance and the totals are blank
The start latitude or longitude in **B2:B3** is blank or text. Stops **B33** and Route **B3** both show "Check: start latitude and longitude".

## Template

[Download the .xlsx](templates/tidy-tabs-delivery-route-nearest-stop.xlsx)

**Stops** has yellow inputs in **B1:B5** and 25 stop rows (**7** to **31**): yellow **B:E**, gray formulas and Check in **F:I**.

**Route** is the driver's sheet: steps in rows **6** to **31**, the trip back in row **33**, totals in **E35:E37** and the straight-line note in **A38**. Columns **H:AF** hold the candidate grid, grouped so you can collapse them.

**Distances** holds the miles grid. **How to use** lists the steps and common mistakes.

Type over the yellow sample rows with your own stops. Every tab prints on US Letter.

To open it in Google Sheets, go to **File > Import > Upload** and select the file.
