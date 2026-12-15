#!/usr/bin/env python3
"""Builds each post's hero image: a real LibreOffice render of the post's
template (or a before/after of the real print output), placed on a 1600x900
(16:9) canvas. The hero is the first image in the post, so Blogger uses it
as og:image, and Google Discover wants >=1200px-wide 16:9 images that are
"relevant and representative" (see tasks/briefs.md 2026-09-26).

Run from the repo root: python3 scripts/make-heroes.py
Needs libreoffice-calc, openpyxl, pymupdf, pillow.
"""
import io
import os
import sys

import pymupdf
from openpyxl import load_workbook
from PIL import Image, ImageFilter

from importlib.util import spec_from_file_location, module_from_spec

_spec = spec_from_file_location("rp", os.path.join(os.path.dirname(__file__), "render-previews.py"))
rp = module_from_spec(_spec)
_spec.loader.exec_module(rp)

W, H, PAD = 1600, 900, 50
BG = (244, 246, 243)


def render(src, sheet, hide_cols="", name="hero", zoom=3.0, widths=None):
    """PDF-render one sheet (optionally hiding columns) and return a cropped PIL image."""
    wb = load_workbook(src)
    wb.move_sheet(sheet, -wb.index(wb[sheet]))
    for ws in wb.worksheets:
        ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
        ws.page_setup.orientation = "landscape"
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = ws.page_setup.fitToHeight = 1
        ws.print_options.gridLines = True
    for col in hide_cols:
        wb[sheet].column_dimensions[col].hidden = True
    for col, width in (widths or {}).items():
        wb[sheet].column_dimensions[col].width = width
    path = f"{rp.TMP}/{name}.xlsx"
    wb.save(path)
    page = pymupdf.open(rp.to_pdf(path))[0]
    rects = [b[:4] for b in page.get_text("blocks")] + [d["rect"] for d in page.get_drawings()]
    clip = pymupdf.Rect(rects[0])
    for r in rects[1:]:
        clip |= pymupdf.Rect(r)
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom), clip=clip + (-6, -6, 6, 6))
    return Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")


def card(img, max_w, max_h):
    scale = min(max_w / img.width, max_h / img.height)
    img = img.resize((int(img.width * scale), int(img.height * scale)), Image.LANCZOS)
    shadow = Image.new("RGBA", (img.width + 24, img.height + 24), (0, 0, 0, 0))
    shadow.paste((0, 0, 0, 60), (12, 16, img.width + 12, img.height + 16))
    shadow = shadow.filter(ImageFilter.GaussianBlur(8))
    shadow.paste(img, (12, 12))
    return shadow


def save(out, *images):
    canvas = Image.new("RGB", (W, H), BG)
    n = len(images)
    slot_w = (W - PAD * (n + 1)) // n
    for i, img in enumerate(images):
        c = card(img, slot_w, H - 2 * PAD)
        x = PAD + i * (slot_w + PAD) + (slot_w - c.width) // 2
        canvas.paste(c, (x, (H - c.height) // 2), c)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    canvas.save(out, optimize=True)
    print("wrote", out, os.path.getsize(out) // 1024, "KB")


def heroes_2026_10_06():
    t = "templates/"
    d = "images/2026-10-06-team-0%d-%s/"
    save(d % (1, "loan-payment-calculator-pmt-excel-google-sheets") + "loan-payment-calculator-template.png",
         render(t + "tidy-tabs-loan-payment-calculator.xlsx", "Loans", name="loans"))
    save(d % (2, "percent-change-month-over-month-excel-google-sheets") + "percent-change-template.png",
         render(t + "tidy-tabs-percent-change.xlsx", "Sales", name="pctchange"))
    save(d % (3, "rank-top-customers-excel-google-sheets") + "rank-top-customers-template.png",
         render(t + "tidy-tabs-rank-top-customers.xlsx", "Customers", name="rank"))
    save(d % (4, "invoice-number-generator-text-excel-google-sheets") + "invoice-number-generator-template.png",
         render(t + "tidy-tabs-invoice-number-generator.xlsx", "Invoices", name="invnum"))
    save(d % (5, "combine-address-columns-textjoin-excel-google-sheets") + "combine-address-columns-textjoin-template.png",
         render(t + "tidy-tabs-combine-address-columns.xlsx", "Addresses", hide_cols="H", name="addr"))


def heroes_2026_10_07():
    t = "templates/"
    d = "images/2026-10-07-team-0%d-%s/"
    save(d % (1, "sale-price-discount-calculator-excel-google-sheets") + "sale-price-discount-calculator-template.png",
         render(t + "tidy-tabs-sale-price-discount-calculator.xlsx", "Sale prices", hide_cols="F", name="saleprice"))
    save(d % (2, "shipping-cost-weight-tier-lookup-excel-google-sheets") + "shipping-weight-tier-lookup-template.png",
         render(t + "tidy-tabs-shipping-weight-tier-lookup.xlsx", "Orders", hide_cols="DE", name="shiptier"))
    save(d % (3, "reorder-point-calculator-excel-google-sheets") + "reorder-point-calculator-template.png",
         render(t + "tidy-tabs-reorder-point-calculator.xlsx", "Reorder", hide_cols="I", name="reorder"))
    save(d % (4, "freelance-hourly-rate-calculator-excel-google-sheets") + "freelance-hourly-rate-calculator-template.png",
         render(t + "tidy-tabs-freelance-hourly-rate-calculator.xlsx", "Hourly rate", name="hourly"))
    save(d % (5, "convert-text-to-numbers-dollar-signs-excel-google-sheets") + "convert-text-to-numbers-template.png",
         render(t + "tidy-tabs-convert-text-to-numbers.xlsx", "Pasted amounts", hide_cols="EF", name="text2num"))


def heroes_2026_10_08():
    t = "templates/"
    d = "images/2026-10-08-team-0%d-%s/"
    save(d % (1, "sales-tax-calculator-excel-google-sheets") + "sales-tax-calculator-template.png",
         render(t + "tidy-tabs-sales-tax-calculator.xlsx", "Sales tax", name="salestax"))
    save(d % (2, "sum-expenses-by-category-sumif-excel-google-sheets") + "sum-expenses-by-category-template.png",
         render(t + "tidy-tabs-sum-expenses-by-category.xlsx", "Expenses", name="sumexp"))
    save(d % (3, "round-prices-nearest-nickel-99-excel-google-sheets") + "round-prices-nearest-nickel-99-template.png",
         render(t + "tidy-tabs-round-prices-nearest-nickel-99.xlsx", "Prices", name="roundprices"))
    save(d % (4, "remove-non-breaking-spaces-clean-substitute-excel-google-sheets") + "remove-non-breaking-spaces-template.png",
         render(t + "tidy-tabs-remove-non-breaking-spaces.xlsx", "Pasted names", hide_cols="DIJKLM", name="nbsp"))
    save(d % (5, "year-to-date-sales-total-sumifs-excel-google-sheets") + "year-to-date-sales-total-template.png",
         render(t + "tidy-tabs-year-to-date-sales-total.xlsx", "Sales", name="ytd"))


def heroes_2026_10_09():
    t = "templates/"
    d = "images/2026-10-09-team-0%d-%s/"
    save(d % (1, "quantity-price-tiers-lookup-excel-google-sheets") + "quantity-price-tiers-lookup-template.png",
         render(t + "tidy-tabs-quantity-price-tiers.xlsx", "Orders", name="tiers"))
    save(d % (2, "weighted-average-cost-sumproduct-excel-google-sheets") + "weighted-average-cost-summary-template.png",
         render(t + "tidy-tabs-weighted-average-cost.xlsx", "Summary", name="wavg"))
    save(d % (3, "last-order-date-per-customer-maxifs-excel-google-sheets") + "last-order-date-per-customer-template.png",
         render(t + "tidy-tabs-last-order-date-maxifs.xlsx", "Summary", name="maxifs"))
    save(d % (4, "count-orders-by-month-countifs-excel-google-sheets") + "count-orders-by-month-template.png",
         render(t + "tidy-tabs-count-orders-by-month.xlsx", "Monthly", name="bymonth"))
    save(d % (5, "average-order-value-by-channel-averageifs-excel-google-sheets") + "average-order-value-by-channel-template.png",
         render(t + "tidy-tabs-average-order-value-by-channel.xlsx", "By channel", name="aov"))


def etsy_only_copy(src):
    """Temp copy of the subtotal template with every non-Etsy row hidden (what the filter does)."""
    wb = load_workbook(src)
    ws = wb["Sales"]
    for r in range(2, ws.max_row + 1):
        if ws.cell(r, 2).value != "Etsy":
            ws.row_dimensions[r].hidden = True
    path = f"{rp.TMP}/subtotal-etsy.xlsx"
    wb.save(path)
    return path


def heroes_2026_10_10():
    t = "templates/"
    d = "images/2026-10-10-team-0%d-%s/"
    etsy = etsy_only_copy(t + "tidy-tabs-subtotal-filtered-sales.xlsx")
    save(d % (1, "sum-visible-rows-only-subtotal-excel-google-sheets") + "subtotal-filtered-sales-template.png",
         render(etsy, "Sales", name="subsales"),
         render(etsy, "Totals", hide_cols="B", name="subtotals"))
    save(d % (2, "rolling-3-month-average-sales-excel-google-sheets") + "rolling-average-sales-template.png",
         render(t + "tidy-tabs-rolling-average-sales.xlsx", "Monthly sales", hide_cols="DE", name="rolling"))
    save(d % (3, "prorate-first-month-subscription-excel-google-sheets") + "prorate-partial-month-template.png",
         render(t + "tidy-tabs-prorate-partial-month.xlsx", "Proration", hide_cols="F", name="prorate"))
    save(d % (4, "two-way-rate-card-lookup-index-match-excel-google-sheets") + "two-way-rate-card-template.png",
         render(t + "tidy-tabs-two-way-rate-card.xlsx", "Quote", name="quote"))
    save(d % (5, "in-cell-bar-chart-rept-excel-google-sheets") + "in-cell-bars-template.png",
         render(t + "tidy-tabs-in-cell-bars.xlsx", "Units sold", hide_cols="DE", name="bars"))


def heroes_2026_10_11():
    t = "templates/"
    d = "images/2026-10-11-team-0%d-%s/"
    save(d % (1, "quarterly-sales-totals-sumifs-excel-google-sheets") + "quarterly-sales-totals-by-quarter-template.png",
         render(t + "tidy-tabs-quarterly-sales-totals.xlsx", "By quarter", name="quarters"))
    save(d % (2, "find-missing-invoice-numbers-countif-excel-google-sheets") + "missing-invoice-numbers-check-template.png",
         render(t + "tidy-tabs-missing-invoice-numbers.xlsx", "Check", name="missinginv", widths={"E": 46}))
    save(d % (3, "sum-if-cell-contains-text-wildcard-sumif-excel-google-sheets") + "sumif-contains-text-totals-template.png",
         render(t + "tidy-tabs-sumif-contains-text.xlsx", "Totals", name="sumifwild"))
    save(d % (4, "split-invoice-into-installments-excel-google-sheets") + "invoice-installments-payment-plan-template.png",
         render(t + "tidy-tabs-invoice-installments.xlsx", "Payment plan", name="installments", widths={"A": 34}))
    save(d % (5, "marketplace-fee-net-payout-calculator-excel-google-sheets") + "marketplace-net-payout-calculator-template.png",
         render(t + "tidy-tabs-marketplace-net-payout.xlsx", "Net payout", name="netpayout"))


def heroes_2026_10_12():
    t = "templates/"
    d = "images/2026-10-12-team-0%d-%s/"
    save(d % (1, "compare-two-lists-find-missing-countif-excel-google-sheets") + "compare-two-lists-find-missing-template.png",
         render(t + "tidy-tabs-compare-two-lists.xlsx", "Lists", name="lists"))
    save(d % (2, "tiered-sales-commission-sumproduct-excel-google-sheets") + "tiered-sales-commission-template.png",
         render(t + "tidy-tabs-tiered-commission.xlsx", "Commission", name="commission"))
    save(d % (3, "monthly-sales-goal-progress-excel-google-sheets") + "monthly-sales-goal-progress-template.png",
         render(t + "tidy-tabs-sales-goal-progress.xlsx", "Goal", name="goal"))
    save(d % (4, "batch-cost-per-unit-excel-google-sheets") + "batch-cost-per-unit-template.png",
         render(t + "tidy-tabs-batch-cost-per-unit.xlsx", "Batch cost", name="batch"))
    save(d % (5, "percent-of-total-product-sales-excel-google-sheets") + "percent-of-total-sales-by-product-template.png",
         render(t + "tidy-tabs-percent-of-total-sales.xlsx", "Sales by product", name="pct"))


def heroes_2026_10_13():
    t = "templates/"
    d = "images/2026-10-13-team-0%d-%s/"
    save(d % (1, "invoice-due-date-payment-terms-excel-google-sheets") + "invoice-due-date-payment-terms-template.png",
         render(t + "tidy-tabs-invoice-due-dates.xlsx", "Due dates", name="duedates"))
    save(d % (2, "sales-by-day-of-week-sumif-excel-google-sheets") + "sales-by-day-of-week-template.png",
         render(t + "tidy-tabs-sales-by-weekday.xlsx", "By weekday", name="weekday"))
    save(d % (3, "repeat-customer-rate-countif-excel-google-sheets") + "repeat-customer-rate-template.png",
         render(t + "tidy-tabs-repeat-customers.xlsx", "Customers", name="repeat"))
    save(d % (4, "cheapest-supplier-cost-per-ounce-index-match-excel-google-sheets") + "cheapest-supplier-cost-per-ounce-template.png",
         render(t + "tidy-tabs-supplier-price-compare.xlsx", "Compare", name="supplier"))
    save(d % (5, "split-sku-code-into-parts-left-mid-find-excel-google-sheets") + "split-sku-code-into-parts-template.png",
         render(t + "tidy-tabs-split-sku-code.xlsx", "SKUs", name="sku"))


def heroes_2026_10_14():
    t = "templates/"
    d = "images/2026-10-14-team-0%d-%s/"
    save(d % (3, "count-listing-characters-tags-len-substitute-excel-google-sheets") + "listing-length-check-template.png",
         render(t + "tidy-tabs-listing-length-check.xlsx", "Listings", name="listinglen"))
    save(d % (1, "convert-ounces-to-pounds-and-ounces-int-mod-excel-google-sheets") + "ounces-to-pounds-and-ounces-template.png",
         render(t + "tidy-tabs-ounces-to-pounds-ounces.xlsx", "Weights", name="ounces"))
    save(d % (2, "convert-time-zones-client-calls-excel-google-sheets") + "time-zone-converter-client-calls-template.png",
         render(t + "tidy-tabs-time-zone-converter.xlsx", "Calls", name="timezone"))
    save(d % (4, "last-number-in-column-lookup-excel-google-sheets") + "last-number-in-column-lookup-template.png",
         render(t + "tidy-tabs-last-number-in-column.xlsx", "Log", name="lastlog"),
         render(t + "tidy-tabs-last-number-in-column.xlsx", "Summary", name="lastsum"))
    save(d % (5, "count-market-saturdays-in-month-networkdays-intl-excel-google-sheets") + "count-market-saturdays-by-month-template.png",
         render(t + "tidy-tabs-count-weekdays-in-month.xlsx", "Months", name="saturdays"))


def heroes_2026_10_15():
    t = "templates/"
    d = "images/2026-10-15-team-0%d-%s/"
    save(d % (1, "average-days-to-get-paid-excel-google-sheets") + "days-to-get-paid-template.png",
         render(t + "tidy-tabs-days-to-get-paid.xlsx", "Invoices", name="daystopaid"))
    save(d % (2, "early-payment-discount-2-10-net-30-excel-google-sheets") + "early-payment-discount-template.png",
         render(t + "tidy-tabs-early-payment-discount.xlsx", "Discounts", name="earlydisc"))
    save(d % (3, "sell-through-rate-inventory-excel-google-sheets") + "sell-through-rate-template.png",
         render(t + "tidy-tabs-sell-through-rate.xlsx", "Products", name="sellthru"))
    save(d % (4, "how-many-boxes-needed-roundup-excel-google-sheets") + "boxes-needed-template.png",
         render(t + "tidy-tabs-boxes-needed.xlsx", "Orders", name="boxes"))
    save(d % (5, "median-order-value-vs-average-excel-google-sheets") + "median-order-value-template.png",
         render(t + "tidy-tabs-median-order-value.xlsx", "Orders", name="median"))


def short_log_copy(src, last_row=20):
    """Temp copy of the week-ending Log tab with the empty rows below the data hidden (keeps the hero 16:9 readable)."""
    wb = load_workbook(src)
    ws = wb["Log"]
    for r in range(last_row + 1, ws.max_row + 1):
        ws.row_dimensions[r].hidden = True
    path = f"{rp.TMP}/weekending-short.xlsx"
    wb.save(path)
    return path


def heroes_2026_10_16():
    t = "templates/"
    d = "images/2026-10-16-team-0%d-%s/"
    save(d % (1, "week-ending-friday-date-weekday-excel-google-sheets") + "week-ending-date-template.png",
         render(short_log_copy(t + "tidy-tabs-week-ending-date.xlsx"), "Log", name="weekending"))
    save(d % (2, "free-shipping-threshold-amount-to-add-if-and-excel-google-sheets") + "free-shipping-threshold-template.png",
         render(t + "tidy-tabs-free-shipping-threshold.xlsx", "Orders", name="freeship"))
    save(d % (3, "forecast-next-month-sales-forecast-linear-excel-google-sheets") + "forecast-next-month-sales-template.png",
         render(t + "tidy-tabs-forecast-next-month.xlsx", "Sales", name="forecast"))
    save(d % (4, "client-tenure-years-months-datedif-excel-google-sheets") + "client-tenure-years-months-template.png",
         render(t + "tidy-tabs-client-tenure.xlsx", "Clients", name="tenure"))
    save(d % (5, "find-incomplete-customer-rows-countblank-excel-google-sheets") + "incomplete-customer-rows-template.png",
         render(t + "tidy-tabs-incomplete-rows.xlsx", "Customers", name="incomplete"))


def short_sheet_copy(src, sheet, last_row, name):
    """Temp copy of a template tab with the empty rows below the data hidden (keeps the hero 16:9 readable)."""
    wb = load_workbook(src)
    ws = wb[sheet]
    for r in range(last_row + 1, ws.max_row + 1):
        ws.row_dimensions[r].hidden = True
    path = f"{rp.TMP}/{name}-short.xlsx"
    wb.save(path)
    return path


def heroes_2026_10_17():
    t = "templates/"
    d = "images/2026-10-17-team-0%d-%s/"
    save(d % (1, "find-overlapping-bookings-date-ranges-countifs-excel-google-sheets") + "overlapping-bookings-template.png",
         render(short_sheet_copy(t + "tidy-tabs-overlapping-bookings.xlsx", "Bookings", 14, "bookings"), "Bookings", name="bookings"))
    save(d % (2, "cash-drawer-count-over-short-farmers-market-excel-google-sheets") + "cash-drawer-count-template.png",
         render(t + "tidy-tabs-cash-drawer-count.xlsx", "Count", name="cashdrawer"))
    save(d % (3, "date-of-nth-weekday-in-month-second-saturday-excel-google-sheets") + "nth-weekday-of-month-template.png",
         render(t + "tidy-tabs-nth-weekday-of-month.xlsx", "Dates", name="nthweekday"),
         render(t + "tidy-tabs-nth-weekday-of-month.xlsx", "Schedule", name="nthschedule"))
    save(d % (4, "format-phone-numbers-substitute-left-mid-right-excel-google-sheets") + "format-phone-numbers-template.png",
         render(short_sheet_copy(t + "tidy-tabs-format-phone-numbers.xlsx", "Phones", 14, "phones"), "Phones", name="phones"))
    save(d % (5, "scale-recipe-batch-quantities-absolute-references-excel-google-sheets") + "scale-recipe-batch-template.png",
         render(short_sheet_copy(t + "tidy-tabs-scale-recipe-batch.xlsx", "Recipe", 14, "recipe"), "Recipe", name="recipe"))


def heroes_2026_10_18():
    t = "templates/"
    d = "images/2026-10-18-team-0%d-%s/"
    save(d % (1, "lookup-with-two-criteria-index-match-sumifs-excel-google-sheets") + "lookup-two-criteria-price-lookup-template.png",
         render(short_sheet_copy(t + "tidy-tabs-lookup-two-criteria.xlsx", "Prices", 11, "twocritprices"), "Prices", hide_cols="E", name="twocritprices"),
         render(t + "tidy-tabs-lookup-two-criteria.xlsx", "Lookup", name="twocritlookup"))
    save(d % (2, "stock-on-hand-from-in-out-log-sumifs-excel-google-sheets") + "stock-on-hand-log-template.png",
         render(short_sheet_copy(t + "tidy-tabs-stock-on-hand-log.xlsx", "Stock", 10, "stockonhand"), "Stock", name="stockonhand"))
    save(d % (3, "extract-domain-from-email-address-left-mid-find-excel-google-sheets") + "email-domain-split-template.png",
         render(short_sheet_copy(t + "tidy-tabs-email-domain-split.xlsx", "Emails", 16, "emaildomain"), "Emails", name="emaildomain"))
    save(d % (4, "on-time-shipping-rate-promised-vs-shipped-date-excel-google-sheets") + "on-time-shipping-rate-template.png",
         render(short_sheet_copy(t + "tidy-tabs-on-time-shipping-rate.xlsx", "Orders", 16, "ontimeorders"), "Orders", name="ontimeorders"),
         render(t + "tidy-tabs-on-time-shipping-rate.xlsx", "Summary", name="ontimesummary"))
    save(d % (5, "price-per-square-foot-with-minimum-charge-excel-google-sheets") + "price-per-square-foot-quote-template.png",
         render(short_sheet_copy(t + "tidy-tabs-price-per-square-foot.xlsx", "Quote", 14, "sqftquote"), "Quote", name="sqftquote"))


def heroes_2026_10_19():
    t = "templates/"
    d = "images/2026-10-19-team-0%d-%s/"
    save(d % (1, "highlight-expiring-dates-next-30-days-conditional-formatting-excel-google-sheets") + "expiring-dates-status-template.png",
         render(short_sheet_copy(t + "tidy-tabs-expiring-dates.xlsx", "Items", 21, "expiring"), "Items", name="expiring"))
    save(d % (2, "stop-duplicate-invoice-numbers-data-validation-custom-excel-google-sheets") + "validation-rules-invoice-template.png",
         render(short_sheet_copy(t + "tidy-tabs-validation-rules.xlsx", "Entries", 13, "valentries"), "Entries", name="valentries"),
         render(short_sheet_copy(t + "tidy-tabs-validation-rules.xlsx", "Rules check", 13, "valrules"), "Rules check", hide_cols="FGH", name="valrules"))
    save(d % (3, "sum-with-or-condition-two-channels-sumproduct-excel-google-sheets") + "sum-with-or-two-channels-template.png",
         render(short_sheet_copy(t + "tidy-tabs-sum-with-or.xlsx", "Orders", 25, "oror"), "Orders", name="oror"),
         render(t + "tidy-tabs-sum-with-or.xlsx", "Totals", name="ortotals", widths={"A": 70}))
    save(d % (4, "fill-blank-cells-with-value-above-excel-google-sheets") + "fill-blanks-vendor-report-template.png",
         render(short_sheet_copy(t + "tidy-tabs-fill-blanks-above.xlsx", "Report", 16, "fillrep"), "Report", name="fillrep"),
         render(short_sheet_copy(t + "tidy-tabs-fill-blanks-above.xlsx", "Filled", 16, "fillfilled"), "Filled", hide_cols="BEFGHI", name="fillfilled"))
    save(d % (5, "mailing-labels-3-across-from-address-list-index-row-column-excel-google-sheets") + "mailing-labels-3-across-template.png",
         render(t + "tidy-tabs-mailing-labels.xlsx", "Labels", hide_cols="DEF", name="labels"))


def hide_rows_copy(src, sheet, rows, name):
    """Temp copy of a template tab with the given row numbers hidden."""
    wb = load_workbook(src)
    ws = wb[sheet]
    for r in rows:
        ws.row_dimensions[r].hidden = True
    path = f"{rp.TMP}/{name}-short.xlsx"
    wb.save(path)
    return path


def heroes_2026_10_20():
    t = "templates/"
    d = "images/2026-10-20-team-0%d-%s/"
    save(d % (1, "months-to-pay-off-equipment-balance-nper-excel-google-sheets") + "months-to-pay-off-template.png",
         render(short_sheet_copy(t + "tidy-tabs-months-to-pay-off.xlsx", "Payoff", 10, "payoff"), "Payoff", hide_cols="C", name="payoff"),
         render(short_sheet_copy(t + "tidy-tabs-months-to-pay-off.xlsx", "Schedule", 15, "payoffsched"), "Schedule", name="payoffsched"))
    save(d % (2, "sum-same-cell-across-monthly-sheets-3d-sum-indirect-excel-google-sheets") + "sum-across-monthly-sheets-template.png",
         render(hide_rows_copy(t + "tidy-tabs-sum-across-monthly-sheets.xlsx", "Summary", [5, 6, 7] + list(range(13, 21)) + list(range(22, 25)), "sumsheets"), "Summary", name="sumsheets", widths={"A": 26}))
    save(d % (3, "find-outlier-order-amounts-quartile-iqr-excel-google-sheets") + "outlier-order-amounts-template.png",
         render(hide_rows_copy(t + "tidy-tabs-outlier-order-amounts.xlsx", "Orders", list(range(2, 10)) + list(range(25, 101)), "outliers"), "Orders", name="outliers"),
         render(short_sheet_copy(t + "tidy-tabs-outlier-order-amounts.xlsx", "Fences", 7, "fences"), "Fences", hide_cols="C", name="fences"))
    save(d % (4, "return-on-ad-spend-roas-break-even-excel-google-sheets") + "roas-calculator-template.png",
         render(hide_rows_copy(t + "tidy-tabs-roas-calculator.xlsx", "Campaigns", [13, 14, 15, 16, 18, 19], "roas"), "Campaigns", name="roas"))
    save(d % (5, "pareto-80-20-top-products-cumulative-percent-excel-google-sheets") + "pareto-top-products-template.png",
         render(short_sheet_copy(t + "tidy-tabs-pareto-top-products.xlsx", "Products", 16, "pareto"), "Products", name="pareto"))


def heroes_2026_10_21():
    t = "templates/"
    d = "images/2026-10-21-team-0%d-%s/"
    save(d % (1, "average-annual-sales-growth-cagr-rri-excel-google-sheets") + "annual-growth-rate-template.png",
         render(short_sheet_copy(t + "tidy-tabs-annual-growth-rate.xlsx", "Growth", 10, "growth"), "Growth", hide_cols="F", name="growth"))
    save(d % (2, "count-orders-by-dollar-size-range-countifs-frequency-excel-google-sheets") + "order-size-ranges-template.png",
         render(short_sheet_copy(t + "tidy-tabs-order-size-ranges.xlsx", "Ranges", 8, "sizeranges"), "Ranges", name="sizeranges"))
    save(d % (3, "price-in-effect-on-order-date-price-history-lookup-excel-google-sheets") + "price-in-effect-on-order-date-template.png",
         render(short_sheet_copy(t + "tidy-tabs-price-by-effective-date.xlsx", "Orders", 14, "priceorders"), "Orders", hide_cols="FG", name="priceorders"),
         render(short_sheet_copy(t + "tidy-tabs-price-by-effective-date.xlsx", "Prices", 14, "priceprices"), "Prices", hide_cols="D", name="priceprices"))
    save(d % (4, "how-many-batches-from-materials-on-hand-min-int-excel-google-sheets") + "batches-from-materials-template.png",
         render(short_sheet_copy(t + "tidy-tabs-batches-from-materials.xlsx", "Materials", 15, "batchmat"), "Materials", name="batchmat"))
    save(d % (5, "appointment-schedule-end-times-gaps-buffer-excel-google-sheets") + "appointment-schedule-template.png",
         render(short_sheet_copy(t + "tidy-tabs-appointment-schedule.xlsx", "Schedule", 12, "appts"), "Schedule", hide_cols="HIJKL", name="appts"))


def heroes_2026_10_22():
    t = "templates/"
    d = "images/2026-10-22-team-0%d-%s/"
    save(d % (1, "compare-market-events-profit-per-hour-booth-fee-excel-google-sheets") + "market-event-comparison-template.png",
         render(short_sheet_copy(t + "tidy-tabs-market-event-comparison.xlsx", "Events", 7, "events"), "Events", name="events"))
    save(d % (2, "sales-by-hour-of-day-hour-countifs-sumifs-excel-google-sheets") + "sales-by-hour-template.png",
         render(short_sheet_copy(t + "tidy-tabs-sales-by-hour.xlsx", "By hour", 15, "byhour"), "By hour", name="byhour"))
    save(d % (3, "convert-yyyymmdd-number-to-date-date-left-mid-excel-google-sheets") + "yyyymmdd-to-date-template.png",
         render(short_sheet_copy(t + "tidy-tabs-yyyymmdd-to-date.xlsx", "Convert", 9, "yyyymmdd"), "Convert", name="yyyymmdd"))
    save(d % (4, "average-days-between-orders-per-customer-maxifs-minifs-excel-google-sheets") + "days-between-orders-template.png",
         render(short_sheet_copy(t + "tidy-tabs-days-between-orders.xlsx", "Customers", 10, "gaps"), "Customers", name="gaps"))
    save(d % (5, "convert-foreign-currency-orders-to-usd-index-match-excel-google-sheets") + "currency-to-usd-template.png",
         render(short_sheet_copy(t + "tidy-tabs-currency-to-usd.xlsx", "Orders", 12, "currency"), "Orders", name="currency"))


def heroes_2026_10_23():
    t = "templates/"
    d = "images/2026-10-23-team-0%d-%s/"
    save(d % (1, "equipment-payback-period-months-cumulative-profit-excel-google-sheets") + "equipment-payback-period-template.png",
         render(short_sheet_copy(t + "tidy-tabs-equipment-payback.xlsx", "Payback", 18, "payback"), "Payback", hide_cols="EFG", name="payback"))
    save(d % (2, "seasonal-sales-index-by-month-averageif-excel-google-sheets") + "seasonal-sales-index-template.png",
         render(t + "tidy-tabs-seasonal-sales-index.xlsx", "Index", hide_cols="EF", name="seasonal"))
    save(d % (3, "number-items-within-each-order-countif-expanding-range-excel-google-sheets") + "order-line-numbers-template.png",
         render(short_sheet_copy(t + "tidy-tabs-order-line-numbers.xlsx", "Orders", 13, "orderlines"), "Orders", hide_cols="GHI", name="orderlines"))
    save(d % (4, "split-shared-booth-fee-by-sales-share-round-excel-google-sheets") + "split-booth-fee-template.png",
         render(hide_rows_copy(t + "tidy-tabs-split-shared-cost.xlsx", "Split", [2], "splitfee"), "Split", hide_cols="EFGH", name="splitfee"))
    save(d % (5, "monthly-income-steadiness-stdev-lowest-months-excel-google-sheets") + "income-steadiness-template.png",
         render(t + "tidy-tabs-income-steadiness.xlsx", "Steadiness", hide_cols="C", name="steadiness", widths={"A": 62}))


def heroes_2026_10_24():
    t = "templates/"
    d = "images/2026-10-24-team-0%d-%s/"
    save(d % (1, "client-retainer-hours-remaining-sumifs-excel-google-sheets") + "retainer-hours-remaining-by-client-template.png",
         render(short_sheet_copy(t + "tidy-tabs-retainer-hours.xlsx", "Clients", 6, "retainer"), "Clients", hide_cols="GHI", name="retainer"))
    save(d % (2, "monthly-calendar-grid-from-month-year-weekday-excel-google-sheets") + "monthly-calendar-october-2026-template.png",
         render(short_sheet_copy(t + "tidy-tabs-monthly-calendar.xlsx", "Calendar", 11, "calendar"), "Calendar", hide_cols="HIJ", name="calendar"))
    save(d % (3, "trailing-12-month-sales-total-sumifs-edate-excel-google-sheets") + "trailing-12-month-sales-total-template.png",
         render(t + "tidy-tabs-trailing-12-month-sales.xlsx", "Trailing", hide_cols="C", name="trailing", widths={"A": 78}))
    save(d % (4, "inventory-count-variance-physical-vs-system-excel-google-sheets") + "inventory-count-variance-template.png",
         render(short_sheet_copy(t + "tidy-tabs-inventory-count-variance.xlsx", "Count", 15, "invcount"), "Count", hide_cols="IJK", name="invcount"))
    save(d % (5, "compare-options-weighted-score-sumproduct-rank-excel-google-sheets") + "weighted-score-vendor-comparison-template.png",
         render(t + "tidy-tabs-weighted-score-matrix.xlsx", "Score", hide_cols="HIJ", name="weighted"))


def heroes_2026_10_25():
    t = "templates/"
    d = "images/2026-10-25-team-0%d-%s/"
    save(d % (1, "categorize-expenses-by-keyword-search-lookup-excel-google-sheets") + "categorize-expenses-by-keyword-template.png",
         render(short_sheet_copy(t + "tidy-tabs-categorize-expenses-by-keyword.xlsx", "Expenses", 16, "catkw"), "Expenses", name="catkw"))
    save(d % (2, "dimensional-weight-billable-weight-roundup-max-excel-google-sheets") + "dimensional-weight-template.png",
         render(t + "tidy-tabs-dimensional-weight.xlsx", "Calculator", hide_cols="C", name="dimw"))
    save(d % (3, "simple-gantt-chart-conditional-formatting-excel-google-sheets") + "simple-gantt-chart-template.png",
         render(short_sheet_copy(t + "tidy-tabs-simple-gantt-chart.xlsx", "Plan", 12, "gantt"), "Plan", hide_cols=["AH", "AI", "AJ"], name="gantt"))
    save(d % (4, "add-up-hours-over-24-hours-h-mm-format-excel-google-sheets") + "total-hours-over-24-template.png",
         render(short_sheet_copy(t + "tidy-tabs-total-hours-over-24.xlsx", "Hours", 22, "hours24"), "Hours", hide_cols="JK", name="hours24"))
    save(d % (5, "expenses-by-category-by-month-two-way-sumifs-excel-google-sheets") + "expenses-by-category-and-month-template.png",
         render(t + "tidy-tabs-expenses-by-category-and-month.xlsx", "Summary", hide_cols="IJK", name="catmonth"))


def heroes_2026_10_26():
    t = "templates/"
    d = "images/2026-10-26-team-0%d-%s/"
    save(d % (1, "most-common-value-mode-index-match-countif-excel-google-sheets") + "most-common-value-template.png",
         render(t + "tidy-tabs-most-common-value.xlsx", "Summary", name="mostcommon"))
    save(d % (2, "monthly-sales-column-chart-with-goal-line-excel-google-sheets") + "monthly-sales-chart-with-goal-line-template.png",
         render(t + "tidy-tabs-sales-vs-goal-chart.xlsx", "Chart", name="goalchart"))
    save(d % (3, "flag-invalid-email-addresses-find-substitute-len-excel-google-sheets") + "flag-bad-email-addresses-template.png",
         render(short_sheet_copy(t + "tidy-tabs-flag-bad-emails.xlsx", "Emails", 20, "bademail"), "Emails", hide_cols="EFG", name="bademail"))
    save(d % (4, "clickable-order-links-from-order-numbers-hyperlink-excel-google-sheets") + "clickable-order-links-template.png",
         render(short_sheet_copy(t + "tidy-tabs-order-links.xlsx", "Orders", 18, "orderlinks"), "Orders", name="orderlinks"))
    save(d % (5, "next-anniversary-date-days-until-date-year-month-day-excel-google-sheets") + "next-anniversary-and-days-until-template.png",
         render(short_sheet_copy(t + "tidy-tabs-next-anniversary.xlsx", "Customers", 25, "anniv"), "Customers", name="anniv"))


def note_cleared_copy(src, sheet, last_row, cell, name):
    """Short copy of a tab with one long note cell emptied so the hero does not show clipped text."""
    path = short_sheet_copy(src, sheet, last_row, name)
    wb = load_workbook(path)
    wb[sheet][cell] = None
    wb.save(path)
    return path


def heroes_2026_10_28():
    t = "templates/"
    d = "images/2026-10-28-team-0%d-%s/"
    save(d % (1, "loan-payment-schedule-ipmt-ppmt-remaining-balance-excel-google-sheets") + "loan-payment-schedule-template.png",
         render(note_cleared_copy(t + "tidy-tabs-loan-payment-schedule.xlsx", "Schedule", 22, "D1", "loansched"), "Schedule", name="loansched"))
    save(d % (2, "recurring-billing-dates-twice-monthly-every-14-days-eomonth-excel-google-sheets") + "recurring-billing-dates-template.png",
         render(short_sheet_copy(t + "tidy-tabs-recurring-billing-dates.xlsx", "Dates", 22, "billdates"), "Dates", name="billdates"))
    save(d % (3, "find-closest-value-in-a-list-abs-min-index-match-excel-google-sheets") + "closest-match-size-template.png",
         render(short_sheet_copy(t + "tidy-tabs-closest-match.xlsx", "Sizes", 24, "closest"), "Sizes", hide_cols="QRS", name="closest"))
    save(d % (4, "convert-decimal-inches-to-fractions-sixteenths-mround-text-excel-google-sheets") + "decimal-inches-to-fractions-template.png",
         render(short_sheet_copy(t + "tidy-tabs-inches-to-fractions.xlsx", "Inches", 24, "inchfrac"), "Inches", name="inchfrac"))
    save(d % (5, "split-order-list-into-batches-and-assign-helpers-int-mod-index-excel-google-sheets") + "order-batches-and-helper-rotation-template.png",
         render(short_sheet_copy(t + "tidy-tabs-batches-and-rotation.xlsx", "Orders", 28, "batches"), "Orders", name="batches"),
         render(t + "tidy-tabs-batches-and-rotation.xlsx", "Summary", name="batchsummary"))


def heroes_2026_10_29():
    t = "templates/"
    d = "images/2026-10-29-team-0%d-%s/"
    save(d % (1, "hide-div-zero-error-iferror-if-excel-google-sheets") + "hide-div-zero-errors-template.png",
         render(note_cleared_copy(t + "tidy-tabs-hide-div-zero-errors.xlsx", "Examples", 16, "A1", "divzero"), "Examples", hide_cols="IJ", name="divzero"))
    save(d % (2, "totals-off-by-one-cent-round-each-line-excel-google-sheets") + "round-each-line-invoice-template.png",
         render(short_sheet_copy(t + "tidy-tabs-totals-off-by-a-cent.xlsx", "Invoice", 12, "cents"), "Invoice", hide_cols="G", widths={"I": 60}, name="cents"))
    save(d % (3, "pick-random-giveaway-winners-no-repeats-rand-rank-excel-google-sheets") + "giveaway-random-winners-sheet.png",
         render(short_sheet_copy(t + "tidy-tabs-giveaway-random-winners.xlsx", "Winners", 9, "giveaway"), "Winners", widths={"A": 36}, name="giveaway"))
    save(d % (4, "average-ignore-zeros-blanks-text-averageif-excel-google-sheets") + "average-ignore-zeros-daily-sales-template.png",
         render(t + "tidy-tabs-average-ignore-zeros.xlsx", "Daily sales", name="avgzero"))
    save(d % (5, "label-customers-bronze-silver-gold-by-spend-ifs-excel-google-sheets") + "customer-tiers-bronze-silver-gold-template.png",
         render(short_sheet_copy(t + "tidy-tabs-customer-tiers.xlsx", "Customers", 29, "tiers"), "Customers", name="tiers"))


def compact_copy(src, sheet, last_row, name, hide_rows=(), labels=None, clear=()):
    """Short copy of a tab: rows below last_row and hide_rows hidden, long wrapped labels
    replaced (labels={cell: text}) so no row grows tall, and note cells in clear emptied."""
    wb = load_workbook(src)
    ws = wb[sheet]
    for r in list(hide_rows) + list(range(last_row + 1, ws.max_row + 1)):
        ws.row_dimensions[r].hidden = True
    for cell, text in (labels or {}).items():
        ws[cell] = text
        ws.row_dimensions[ws[cell].row].height = 15
    for cell in clear:
        ws[cell] = None
    path = f"{rp.TMP}/{name}-compact.xlsx"
    wb.save(path)
    return path


def heroes_2026_10_30():
    t = "templates/"
    d = "images/2026-10-30-team-0%d-%s/"
    save(d % (1, "round-billable-time-up-to-15-minutes-roundup-excel-google-sheets") + "billable-time-rounding-template.png",
         render(compact_copy(t + "tidy-tabs-billable-time-rounding.xlsx", "Time log", 19, "billable", hide_rows=[1, 2, 3], labels={"L11": "Check"}), "Time log", hide_cols="ACKLM", name="billable"))
    save(d % (2, "list-all-orders-for-one-customer-countif-index-match-excel-google-sheets") + "all-orders-for-customer-template.png",
         render(short_sheet_copy(t + "tidy-tabs-all-orders-for-customer.xlsx", "Customer view", 16, "custview"), "Customer view", name="custview"))
    save(d % (3, "hours-worked-overnight-shift-unpaid-break-mod-excel-google-sheets") + "overnight-shift-hours-template.png",
         render(compact_copy(t + "tidy-tabs-overnight-shift-hours.xlsx", "Shifts", 18, "overnight", hide_rows=[3], labels={"L10": "Check"}, clear=["D1"]), "Shifts", hide_cols="GKLM", widths={"J": 40}, name="overnight"))
    save(d % (4, "flag-customers-no-order-in-90-days-maxifs-excel-google-sheets") + "lapsed-customer-flag-template.png",
         render(compact_copy(t + "tidy-tabs-lapsed-customer-flag.xlsx", "Customers", 19, "lapsed", hide_rows=[1, 2, 3], labels={"G12": "Check"}), "Customers", name="lapsed"))
    save(d % (5, "year-over-year-sales-by-month-sumifs-excel-google-sheets") + "year-over-year-sales-template.png",
         render(short_sheet_copy(t + "tidy-tabs-year-over-year-sales.xlsx", "Year over year", 22, "yoy"), "Year over year", name="yoy"))


def heroes_2026_11_01():
    t = "templates/"
    d = "images/2026-11-01-team-0%d-%s/"
    save(d % (1, "quote-template-valid-until-date-excel-google-sheets") + "price-quote-valid-until-template.png",
         render(compact_copy(t + "tidy-tabs-price-quote.xlsx", "Quote", 23, "pricequote",
                             hide_rows=[1, 14, 15, 16, 17], clear=["A1"], labels={"A6": "As-of date"}),
                "Quote", name="pricequote"))
    save(d % (2, "price-increase-planner-new-price-margin-excel-google-sheets") + "price-increase-new-margin-template.png",
         render(compact_copy(t + "tidy-tabs-price-increase.xlsx", "Prices", 16, "priceincrease"),
                "Prices", hide_cols="GHIJK", name="priceincrease"))
    save(d % (3, "promo-code-results-sumifs-excel-google-sheets") + "promo-code-results-template.png",
         render(compact_copy(t + "tidy-tabs-promo-code-results.xlsx", "Summary", 14, "promocodes",
                             hide_rows=[1, 2, 3], clear=["A1"], labels={"A13": "Orders with an unlisted code"}),
                "Summary", hide_cols="FH", name="promocodes"))
    save(d % (4, "sales-lead-pipeline-conversion-rate-excel-google-sheets") + "sales-lead-tracker-win-rate-template.png",
         render(compact_copy(t + "tidy-tabs-lead-tracker.xlsx", "Summary", 26, "leadtracker",
                             hide_rows=[1, 2, 3, 19, 20], clear=["A1"]),
                "Summary", widths={"B": 18}, name="leadtracker"))
    save(d % (5, "gift-set-bundle-cost-margin-excel-google-sheets") + "gift-set-cost-margin-template.png",
         render(compact_copy(t + "tidy-tabs-gift-set-cost.xlsx", "Sets", 20, "giftset",
                             hide_rows=[1, 2, 3], clear=["A1"]),
                "Sets", hide_cols="JK", name="giftset"))


def heroes_2026_11_02():
    t = "templates/"
    d = "images/2026-11-02-team-0%d-%s/"
    save(d % (1, "workshop-registrations-seats-left-waitlist-countifs-excel-google-sheets") + "workshop-seats-left-waitlist-template.png",
         render(compact_copy(t + "tidy-tabs-workshop-registrations.xlsx", "Workshops", 8, "workshops",
                             hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Workshops", name="workshops"))
    save(d % (2, "price-to-net-target-after-card-fee-excel-google-sheets") + "price-to-net-target-card-fee-calculator.png",
         render(compact_copy(t + "tidy-tabs-price-after-card-fee.xlsx", "Calculator", 21, "cardfee",
                             hide_rows=[1], clear=["A1"]),
                "Calculator", name="cardfee"))
    save(d % (3, "three-biggest-unpaid-invoices-large-match-excel-google-sheets") + "top-3-unpaid-invoices-template.png",
         render(compact_copy(t + "tidy-tabs-top-unpaid-invoices.xlsx", "Invoices", 22, "unpaidinv",
                             hide_rows=[1, 2, 3], clear=["A1"]),
                "Invoices", hide_cols="G", name="unpaidinv"),
         render(compact_copy(t + "tidy-tabs-top-unpaid-invoices.xlsx", "Top 3", 8, "unpaidtop3", hide_rows=[1, 2, 3], clear=["A1"]),
                "Top 3", hide_cols="B", name="unpaidtop3"))
    save(d % (4, "pull-number-out-of-text-12-oz-value-left-find-excel-google-sheets") + "weights-text-to-number-template.png",
         render(compact_copy(t + "tidy-tabs-number-from-text-units.xlsx", "Weights", 16, "weights", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Weights", name="weights"))
    save(d % (5, "payment-reminder-message-from-invoice-data-text-excel-google-sheets") + "payment-reminder-message-list.png",
         render(compact_copy(t + "tidy-tabs-payment-reminders.xlsx", "Invoices", 16, "reminders", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Invoices", hide_cols="IJK", widths={"H": 125}, name="reminders"))


def heroes_2026_11_03():
    t = "templates/"
    d = "images/2026-11-03-team-0%d-%s/"
    save(d % (1, "weekly-sales-totals-from-daily-log-sumifs-excel-google-sheets") + "weekly-sales-totals-by-week-template.png",
         render(compact_copy(t + "tidy-tabs-weekly-sales-totals.xlsx", "Weeks", 13, "weeklysales", hide_rows=[1], clear=["A1"]),
                "Weeks", widths={"A": 32}, name="weeklysales"))
    save(d % (2, "best-by-date-from-made-on-date-shelf-life-edate-excel-google-sheets") + "best-by-date-edate-template.png",
         render(compact_copy(t + "tidy-tabs-best-by-dates.xlsx", "Batches", 15, "bestby", hide_rows=[1, 4], clear=["A1", "C2"]),
                "Batches", name="bestby"))
    save(d % (3, "buy-2-get-1-free-price-calculator-int-excel-google-sheets") + "buy-2-get-1-free-price-calculator.png",
         render(compact_copy(t + "tidy-tabs-buy-x-get-y-free.xlsx", "Deal", 30, "buyxgety", hide_rows=[1, 7], clear=["A1"]),
                "Deal", name="buyxgety"))
    save(d % (4, "flip-last-first-names-to-first-last-find-mid-excel-google-sheets") + "flip-last-first-names-template.png",
         render(compact_copy(t + "tidy-tabs-flip-last-first-names.xlsx", "Names", 16, "flipnames", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Names", name="flipnames"))
    save(d % (5, "loyalty-punch-card-free-reward-tracker-countifs-excel-google-sheets") + "loyalty-punch-card-tracker-template.png",
         render(compact_copy(t + "tidy-tabs-loyalty-punch-card.xlsx", "Customers", 14, "punchcard", hide_rows=[1], clear=["A1"]),
                "Customers", widths={"A": 34}, name="punchcard"))


def heroes_2026_11_04():
    t = "templates/"
    d = "images/2026-11-04-team-0%d-%s/"
    save(d % (1, "shipping-charged-vs-label-cost-difference-sumif-excel-google-sheets") + "shipping-charged-vs-label-cost-template.png",
         render(compact_copy(t + "tidy-tabs-shipping-charged-vs-label-cost.xlsx", "Orders", 21, "shipcost", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Orders", name="shipcost"))
    save(d % (2, "inventory-age-groups-days-in-stock-countifs-excel-google-sheets") + "inventory-age-groups-by-days-in-stock-template.png",
         render(compact_copy(t + "tidy-tabs-inventory-age-buckets.xlsx", "Summary", 10, "invage", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Summary", hide_cols="GHI", name="invage"))
    save(d % (3, "initials-from-full-name-monogram-left-substitute-excel-google-sheets") + "initials-from-full-names-template.png",
         render(compact_copy(t + "tidy-tabs-initials-from-names.xlsx", "Names", 16, "initials", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Names", name="initials"))
    save(d % (4, "return-rate-by-product-sumifs-excel-google-sheets") + "return-rate-by-product-template.png",
         render(compact_copy(t + "tidy-tabs-return-rate-by-product.xlsx", "Products", 12, "retrate", hide_rows=[1, 4], clear=["A1"]),
                "Products", widths={"A": 40}, name="retrate"))
    save(d % (5, "real-hourly-rate-fixed-price-project-sumifs-excel-google-sheets") + "real-hourly-rate-fixed-price-projects-template.png",
         render(compact_copy(t + "tidy-tabs-real-hourly-rate-fixed-price.xlsx", "Projects", 12, "realrate", hide_rows=[1], clear=["A1"]),
                "Projects", name="realrate"))


def heroes_2026_11_05():
    t = "templates/"
    d = "images/2026-11-05-team-0%d-%s/"
    save(d % (1, "orders-by-state-countifs-sumifs-excel-google-sheets") + "orders-and-sales-by-state-template.png",
         render(compact_copy(t + "tidy-tabs-orders-by-state.xlsx", "States", 18, "bystate", hide_rows=[2, 3], clear=["A2"]),
                "States", name="bystate"))
    save(d % (2, "order-status-counts-oldest-open-order-countif-excel-google-sheets") + "order-status-counts-oldest-open-order-template.png",
         render(compact_copy(t + "tidy-tabs-order-status-counts.xlsx", "Summary", 11, "statuscounts", hide_rows=[2, 3], clear=["A2"]),
                "Summary", name="statuscounts"))
    save(d % (3, "count-words-in-cell-product-description-len-substitute-excel-google-sheets") + "product-description-word-count-template.png",
         render(compact_copy(t + "tidy-tabs-word-count-descriptions.xlsx", "Descriptions", 15, "wordcount"),
                "Descriptions", widths={"G": 26}, name="wordcount"))
    save(d % (4, "clearance-price-minimum-margin-floor-max-roundup-excel-google-sheets") + "clearance-price-margin-floor-template.png",
         render(compact_copy(t + "tidy-tabs-clearance-price-floor.xlsx", "Clearance", 17, "clearance"),
                "Clearance", hide_cols="LMN", name="clearance"))
    save(d % (5, "pieces-per-letter-sheet-int-roundup-excel-google-sheets") + "pieces-per-us-letter-sheet-template.png",
         render(compact_copy(t + "tidy-tabs-pieces-per-letter-sheet.xlsx", "Sheet fit", 15, "letterfit"),
                "Sheet fit", hide_cols="LMN", widths={"A": 30}, name="letterfit"))


def seconds_shown_copy(path, sheet, cells):
    """Show seconds in the order time cells so 2:00:00 PM and 2:00:01 PM can be told apart."""
    wb = load_workbook(path)
    for row in wb[sheet][cells]:
        for c in row:
            c.number_format = "mm/dd/yyyy h:mm:ss AM/PM"
    wb.save(path)
    return path


def heroes_2026_11_06():
    t = "templates/"
    d = "images/2026-11-06-team-0%d-%s/"
    save(d % (1, "extract-text-between-parentheses-mid-find-excel-google-sheets") + "text-between-parentheses-listing-titles-template.png",
         render(compact_copy(t + "tidy-tabs-text-between-parentheses.xlsx", "Listings", 16, "parens", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Listings", hide_cols="HI", widths={"A": 38}, name="parens"))
    save(d % (2, "ship-date-daily-cutoff-time-workday-excel-google-sheets") + "ship-date-with-cutoff-time-template.png",
         render(seconds_shown_copy(compact_copy(t + "tidy-tabs-ship-date-cutoff-time.xlsx", "Orders", 18, "cutoff", hide_rows=[1, 5], clear=["A1"]), "Orders", "B7:B18"),
                "Orders", hide_cols="HIJ", widths={"A": 40, "B": 27}, name="cutoff"))
    save(d % (3, "change-due-count-bills-coins-int-sumproduct-excel-google-sheets") + "change-due-bills-and-coins-template.png",
         render(compact_copy(t + "tidy-tabs-change-due-bills-coins.xlsx", "Change", 17, "changedue", hide_rows=[1, 2, 3, 6], clear=["A1", "A2"]),
                "Change", hide_cols="NOPQ", name="changedue"))
    save(d % (4, "shipping-zone-from-zip-code-index-match-excel-google-sheets") + "shipping-zone-from-zip-code-template.png",
         render(compact_copy(t + "tidy-tabs-shipping-zone-from-zip.xlsx", "Orders", 20, "zipzone", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Orders", name="zipzone"))
    save(d % (5, "new-vs-returning-customers-by-month-minifs-countifs-excel-google-sheets") + "new-vs-returning-customers-by-month-template.png",
         render(compact_copy(t + "tidy-tabs-new-vs-returning-customers.xlsx", "Months", 17, "newret", hide_rows=[1, 3], clear=["A1"]),
                "Months", hide_cols="IJKL", name="newret"))


def heroes_2026_11_07():
    t = "templates/"
    d = "images/2026-11-07-team-0%d-%s/"
    save(d % (1, "split-file-name-and-extension-last-dot-substitute-excel-google-sheets") + "split-file-name-extension-template.png",
         render(compact_copy(t + "tidy-tabs-split-file-name-extension.xlsx", "Files", 17, "splitname", hide_rows=[1, 2, 3], clear=["A1", "A2"]),
                "Files", hide_cols="BCGH", widths={"A": 30}, name="splitname"))
    save(d % (2, "return-by-date-from-delivery-date-days-left-excel-google-sheets") + "return-by-date-and-days-left-template.png",
         render(compact_copy(t + "tidy-tabs-return-deadline.xlsx", "Orders", 19, "returnby", hide_rows=[1, 6],
                             labels={"A3": "As-of date (typed)", "A4": "Closing soon at (days or fewer)", "C7": "Window (days)",
                                     "D7": "Window used", "F7": "Return-by day", "G7": "Days left"}),
                "Orders", hide_cols="I", widths={"D": 13, "F": 14, "G": 11}, name="returnby"))
    save(d % (3, "look-up-price-by-part-of-product-name-wildcard-match-excel-google-sheets") + "look-up-price-by-part-of-product-name-template.png",
         render(compact_copy(t + "tidy-tabs-lookup-by-part-of-name.xlsx", "Search", 13, "partname", hide_rows=[1, 2, 3], clear=["A1", "A2"],
                             labels={"J8": "Too long"}),
                "Search", hide_cols="BDI", name="partname"))
    save(d % (4, "customers-by-number-of-orders-frequency-table-countif-excel-google-sheets") + "customers-by-number-of-orders-template.png",
         render(compact_copy(t + "tidy-tabs-customers-by-number-of-orders.xlsx", "Orders", 18, "ordersfreq", hide_rows=[1, 2, 3], clear=["A1", "A2"],
                             labels={"G16": "Amounts not a number", "G17": "Amounts with no name"}),
                "Orders", hide_cols="CDEF", name="ordersfreq"))
    save(d % (5, "wholesale-price-from-retail-price-margin-check-excel-google-sheets") + "wholesale-price-from-retail-price-template.png",
         render(compact_copy(t + "tidy-tabs-wholesale-from-retail-price.xlsx", "Prices", 17, "wholesale", hide_rows=[1, 5], clear=["A1", "C2"],
                             labels={"A2": "Wholesale % of retail", "A3": "Target margin"}),
                "Prices", hide_cols="GHL", name="wholesale"))


def heroes_2026_11_08():
    t = "templates/"
    d = "images/2026-11-08-team-0%d-%s/"
    save(d % (1, "profit-by-product-from-sales-log-sumifs-excel-google-sheets") + "profit-by-product-from-sales-log-template.png",
         render(compact_copy(t + "tidy-tabs-profit-by-product.xlsx", "Products", 7, "profitprod"),
                "Products", hide_cols="IJK", name="profitprod"))
    save(d % (2, "state-name-to-abbreviation-lookup-index-match-excel-google-sheets") + "state-name-to-abbreviation-lookup-template.png",
         render(compact_copy(t + "tidy-tabs-state-abbreviations.xlsx", "Customers", 14, "stateabbr"),
                "Customers", hide_cols="GHI", name="stateabbr"))
    save(d % (3, "combine-order-items-into-one-cell-running-join-excel-google-sheets") + "order-items-in-one-cell-template.png",
         render(compact_copy(t + "tidy-tabs-items-per-order-one-cell.xlsx", "Orders", 6, "orderitems"),
                "Orders", hide_cols="DEFG", widths={"B": 70}, name="orderitems"))
    save(d % (4, "last-business-day-of-month-eomonth-workday-excel-google-sheets") + "last-business-day-of-month-template.png",
         render(compact_copy(t + "tidy-tabs-last-business-day.xlsx", "Months", 17, "lastbizday", clear=["C2"], labels={"A2": "First month"}),
                "Months", hide_cols="FGHIJ", name="lastbizday"))
    save(d % (5, "date-you-hit-sales-goal-cumulative-total-match-excel-google-sheets") + "date-you-hit-sales-goal-template.png",
         render(compact_copy(t + "tidy-tabs-date-hit-sales-goal.xlsx", "Daily sales", 17, "goaldate", labels={"G9": "Rows showing Check"}),
                "Daily sales", hide_cols="E", name="goaldate"))


def heroes_2026_11_09():
    t = "templates/"
    d = "images/2026-11-09-team-0%d-%s/"
    save(d % (1, "convert-text-hours-minutes-1h-30m-to-minutes-find-mid-excel-google-sheets") + "text-duration-to-minutes-template.png",
         render(compact_copy(t + "tidy-tabs-text-duration-to-minutes.xlsx", "Entries", 15, "textdur", hide_rows=[1, 2], clear=["C1"]),
                "Entries", hide_cols="ADEIJKL", name="textdur"))
    save(d % (2, "fiscal-year-quarter-from-date-custom-start-month-excel-google-sheets") + "fiscal-year-quarter-from-date-template.png",
         render(compact_copy(t + "tidy-tabs-fiscal-year-quarter.xlsx", "Sales", 21, "fiscalq", clear=["C1"], labels={"A1": "First month"}),
                "Sales", hide_cols="F", name="fiscalq"))
    save(d % (3, "running-total-that-restarts-each-month-sumifs-excel-google-sheets") + "monthly-running-total-expenses-template.png",
         render(compact_copy(t + "tidy-tabs-monthly-running-total.xlsx", "Expenses", 11, "monthrun", clear=["C1"], labels={"A1": "Monthly limit"}),
                "Expenses", hide_cols="GHIJ", name="monthrun"))
    save(d % (4, "alternate-row-colors-by-group-order-number-conditional-formatting-excel-google-sheets") + "shaded-order-groups-vs-plain-banding-template.png",
         render(compact_copy(t + "tidy-tabs-shade-groups.xlsx", "Lines", 27, "shadegrp", hide_rows=[1, 2], clear=["C1"]),
                "Lines", name="shadegrp"))
    save(d % (5, "compare-old-and-new-price-lists-change-percent-index-match-excel-google-sheets") + "compare-old-and-new-price-lists-template.png",
         render(compact_copy(t + "tidy-tabs-compare-price-lists.xlsx", "Compare", 11, "pricecmp"),
                "Compare", hide_cols="GHIJK", name="pricecmp"))


def heroes_2026_11_10():
    t = "templates/"
    d = "images/2026-11-10-team-0%d-%s/"
    save(d % (1, "look-up-most-recent-price-paid-last-match-lookup-excel-google-sheets") + "last-price-paid-lookup-template.png",
         render(compact_copy(t + "tidy-tabs-last-price-paid.xlsx", "Lookup", 9, "lastprice", hide_rows=[1, 2], clear=["A1"]),
                "Lookup", hide_cols="IJ", name="lastprice"))
    save(d % (2, "round-order-quantity-up-to-case-size-minimum-order-roundup-excel-google-sheets") + "order-quantity-case-size-template.png",
         render(compact_copy(t + "tidy-tabs-order-quantity-case-size.xlsx", "Order", 11, "casesize", hide_rows=[1, 2], clear=["A1"]),
                "Order", hide_cols="KLM", name="casesize"))
    save(d % (3, "count-orders-with-exact-tag-comma-separated-cell-find-sumproduct-excel-google-sheets") + "count-exact-tag-template.png",
         render(compact_copy(t + "tidy-tabs-count-exact-tag.xlsx", "Orders", 15, "exacttag", hide_rows=[1, 2], clear=["A1"]),
                "Orders", hide_cols="KLM", name="exacttag"))
    save(d % (4, "convert-cents-to-dollars-payments-export-round-divide-100-excel-google-sheets") + "cents-to-dollars-payments-template.png",
         render(compact_copy(t + "tidy-tabs-cents-to-dollars.xlsx", "Payments", 11, "cents", hide_rows=[2], clear=["C1"],
                             labels={"A1": "Payout"}),
                "Payments", hide_cols="IJKLMN", name="cents"))
    save(d % (5, "group-dates-into-14-day-billing-periods-int-excel-google-sheets") + "billing-periods-14-day-template.png",
         render(compact_copy(t + "tidy-tabs-billing-periods.xlsx", "Entries", 17, "billperiods", hide_rows=[3], clear=["C1"],
                             labels={"A1": "Start", "A2": "Days"}),
                "Entries", hide_cols="GHIJKL", name="billperiods"))


def heroes_2026_11_11():
    t = "templates/"
    d = "images/2026-11-11-team-0%d-%s/"
    save(d % (1, "shorten-title-to-character-limit-whole-word-left-find-substitute-excel-google-sheets") + "shorten-title-whole-word-template.png",
         render(compact_copy(t + "tidy-tabs-shorten-title-whole-word.xlsx", "Titles", 15, "shorttitle", clear=["C1"],
                             labels={"A1": "Limit"}),
                "Titles", hide_cols="GH", name="shorttitle"))
    save(d % (2, "check-zip-code-format-5-digit-zip-plus-4-len-isnumber-excel-google-sheets") + "check-zip-code-format-template.png",
         render(compact_copy(t + "tidy-tabs-check-zip-format.xlsx", "ZIPs", 18, "zipformat", hide_rows=[1], clear=["A1"]),
                "ZIPs", name="zipformat"))
    save(d % (3, "split-address-with-line-breaks-into-columns-char-10-mid-excel-google-sheets") + "split-address-line-breaks-template.png",
         render(compact_copy(t + "tidy-tabs-split-line-breaks.xlsx", "Addresses", 13, "linebreaks", hide_rows=[1, 2], clear=["A1"]),
                "Addresses", hide_cols="HIJ", widths={"F": 26}, name="linebreaks"))
    save(d % (4, "month-name-to-month-number-match-left-excel-google-sheets") + "month-name-to-month-number-template.png",
         render(compact_copy(t + "tidy-tabs-month-name-to-number.xlsx", "Sales", 20, "monthnum", hide_rows=[1, 2], clear=["A1"],
                             labels={"F18": "All sales", "F19": "Not numbers"}),
                "Sales", name="monthnum"))
    save(d % (5, "average-last-n-entries-growing-list-index-count-excel-google-sheets") + "average-last-5-entries-template.png",
         render(compact_copy(t + "tidy-tabs-average-last-n.xlsx", "Log", 17, "avglastn", hide_rows=[2], clear=["C1"],
                             labels={"A1": "Last N", "E8": "Numbers in last N", "E9": "Not numbers"}),
                "Log", name="avglastn"))


def heroes_2026_11_12():
    t = "templates/"
    d = "images/2026-11-12-team-0%d-%s/"
    save(d % (1, "rank-products-within-each-category-countifs-excel-google-sheets") + "rank-within-category-template.png",
         render(compact_copy(t + "tidy-tabs-rank-within-category.xlsx", "Sales", 17, "rankcat", hide_rows=[2], clear=["C1"]),
                "Sales", name="rankcat"))
    save(d % (2, "apply-payment-to-oldest-invoices-first-sumifs-min-excel-google-sheets") + "apply-payment-oldest-invoices-first-template.png",
         render(compact_copy(t + "tidy-tabs-apply-payment-oldest-first.xlsx", "Invoices", 13, "payoldest", hide_rows=[3], clear=["C1"]),
                "Invoices", name="payoldest"))
    save(d % (3, "rental-price-weekday-weekend-day-rates-networkdays-excel-google-sheets") + "rental-weekday-weekend-rate-template.png",
         render(compact_copy(t + "tidy-tabs-rental-weekend-rate.xlsx", "Rentals", 11, "rentalrate", hide_rows=[3], clear=["C1"],
                             labels={"A2": "Weekend or holiday rate"}),
                "Rentals", hide_cols="JKL", name="rentalrate"))
    save(d % (4, "convert-24-hour-time-numbers-like-1430-to-am-pm-time-int-mod-excel-google-sheets") + "24-hour-time-to-am-pm-template.png",
         render(compact_copy(t + "tidy-tabs-24-hour-time-numbers.xlsx", "Times", 16, "time24", hide_rows=[1, 2], clear=["A1"]),
                "Times", name="time24"))
    save(d % (5, "check-upc-barcode-check-digit-mid-sumproduct-mod-excel-google-sheets") + "upc-check-digit-template.png",
         render(compact_copy(t + "tidy-tabs-upc-check-digit.xlsx", "Barcodes", 15, "upccheck", hide_rows=[1, 2], clear=["A1"]),
                "Barcodes", hide_cols="HIJ", widths={"G": 60}, name="upccheck"))


def heroes_2026_11_13():
    t = "templates/"
    d = "images/2026-11-13-team-0%d-%s/"
    save(d % (1, "flag-possible-duplicate-orders-same-customer-day-amount-countifs-excel-google-sheets") + "possible-duplicate-orders-template.png",
         render(compact_copy(t + "tidy-tabs-possible-duplicate-orders.xlsx", "Orders", 18, "dupord", hide_rows=[1, 2], clear=["A1"]),
                "Orders", name="dupord"))
    save(d % (2, "materials-shopping-list-from-orders-bill-of-materials-sumifs-roundup-excel-google-sheets") + "materials-shopping-list-template.png",
         render(compact_copy(t + "tidy-tabs-materials-from-orders.xlsx", "Materials", 14, "matlist", hide_rows=[1, 2, 3], clear=["A1"]),
                "Materials", name="matlist"))
    save(d % (3, "convert-unix-timestamp-to-date-and-time-seconds-milliseconds-excel-google-sheets") + "unix-timestamp-to-date-template.png",
         render(compact_copy(t + "tidy-tabs-unix-timestamp-to-date.xlsx", "Timestamps", 15, "unixts", hide_rows=[2], clear=["C1"]),
                "Timestamps", name="unixts"))
    save(d % (4, "write-check-amount-in-words-dollars-and-cents-index-mod-excel-google-sheets") + "check-amount-in-words-template.png",
         render(compact_copy(t + "tidy-tabs-check-amount-in-words.xlsx", "Checks", 15, "chkwords", hide_rows=[1, 2], clear=["A1"]),
                "Checks", hide_cols="BEFIJK", name="chkwords"))
    save(d % (5, "pull-size-and-scent-from-variations-column-by-label-find-mid-excel-google-sheets") + "variation-values-by-label-template.png",
         render(compact_copy(t + "tidy-tabs-variation-values-by-label.xlsx", "Orders", 15, "varlabel", hide_rows=[1, 2], clear=["A1"]),
                "Orders", hide_cols="CHIJ", name="varlabel"))


def heroes_2026_11_14():
    t = "templates/"
    d = "images/2026-11-14-team-0%d-%s/"
    save(d % (1, "find-best-and-worst-month-per-product-column-header-of-max-index-match-excel-google-sheets") + "best-and-worst-month-per-product-template.png",
         render(compact_copy(t + "tidy-tabs-best-month-per-product.xlsx", "Products", 12, "bestmonth", hide_rows=[1, 2, 3]),
                "Products", hide_cols="LMNTVWX", name="bestmonth"))
    save(d % (2, "convert-date-to-julian-date-code-yyddd-batch-lot-number-excel-google-sheets") + "julian-date-lot-codes-template.png",
         render(compact_copy(t + "tidy-tabs-julian-date-lot-codes.xlsx", "Make codes", 13, "julmake", hide_rows=[1, 2]),
                "Make codes", hide_cols="CHIJ", name="julmake"),
         render(compact_copy(t + "tidy-tabs-julian-date-lot-codes.xlsx", "Read codes", 12, "julread", hide_rows=[1, 2]),
                "Read codes", hide_cols="BGHI", name="julread"))
    save(d % (3, "match-payouts-to-bank-deposits-repeat-amounts-countif-match-excel-google-sheets") + "match-payouts-to-bank-deposits-template.png",
         render(compact_copy(t + "tidy-tabs-match-payouts-to-deposits.xlsx", "Payouts", 14, "payoutmatch", hide_rows=[1, 2, 3]),
                "Payouts", hide_cols="DFG", name="payoutmatch"))
    save(d % (4, "split-booking-days-and-amount-across-months-eomonth-min-max-excel-google-sheets") + "split-amount-across-months-template.png",
         render(compact_copy(t + "tidy-tabs-split-dates-across-months.xlsx", "Amounts", 10, "splitmonths", hide_rows=[1, 2, 3]),
                "Amounts", hide_cols="EMNOPQR", name="splitmonths"))
    save(d % (5, "find-interest-rate-of-payment-plan-offer-rate-function-excel-google-sheets") + "payment-plan-interest-rate-template.png",
         render(compact_copy(t + "tidy-tabs-payment-plan-interest-rate.xlsx", "Offers", 12, "planrate", hide_rows=[1, 2, 3]),
                "Offers", hide_cols="CDHJNOP", widths={"A": 29, "F": 11, "G": 14, "M": 22}, name="planrate"))


def heroes_2026_11_15():
    t = "templates/"
    d = "images/2026-11-15-team-0%d-%s/"
    save(d % (1, "reverse-list-order-newest-to-oldest-first-index-rows-excel-google-sheets") + "reverse-list-newest-to-oldest-template.png",
         render(compact_copy(t + "tidy-tabs-reverse-list-order.xlsx", "Export", 12, "revexport", hide_rows=[1, 2, 3]),
                "Export", name="revexport"),
         render(compact_copy(t + "tidy-tabs-reverse-list-order.xlsx", "Flipped", 12, "revflip", hide_rows=[1, 2, 3]),
                "Flipped", hide_cols="FGH", name="revflip"))
    save(d % (2, "list-all-size-and-color-variant-combinations-index-int-mod-excel-google-sheets") + "size-color-variant-combinations-template.png",
         render(compact_copy(t + "tidy-tabs-size-color-combinations.xlsx", "Variants", 17, "sizecolor", hide_rows=[4]),
                "Variants", hide_cols="FHIJ", name="sizecolor"))
    save(d % (3, "find-next-scheduled-date-after-a-date-small-countif-excel-google-sheets") + "next-date-on-schedule-template.png",
         render(compact_copy(t + "tidy-tabs-next-date-on-schedule.xlsx", "Schedule", 11, "nextdate", hide_rows=[2, 3], clear=["C1"]),
                "Schedule", hide_cols="CDHLMN", name="nextdate"))
    save(d % (4, "plan-backward-from-event-date-task-start-dates-workday-excel-google-sheets") + "plan-backward-from-event-date-template.png",
         render(compact_copy(t + "tidy-tabs-plan-backward-from-event.xlsx", "Plan", 10, "planback", hide_rows=[3], clear=["C1"]),
                "Plan", name="planback"))
    save(d % (5, "five-star-reviews-needed-to-reach-target-rating-roundup-excel-google-sheets") + "five-star-reviews-needed-template.png",
         render(compact_copy(t + "tidy-tabs-reviews-needed-for-rating.xlsx", "Calculator", 11, "reviewsneeded", hide_rows=[1, 2, 3]),
                "Calculator", hide_cols="FIJK", name="reviewsneeded"))


def heroes_2026_11_16_01():
    t = "templates/"
    d = "images/2026-11-16-team-01-local-delivery-distance-miles-from-latitude-longitude-fee-radians-asin-excel-google-sheets/"
    save(d + "delivery-distance-and-fee-template.png",
         render(compact_copy(t + "tidy-tabs-delivery-distance-from-coordinates.xlsx", "Deliveries", 12, "delivmiles", clear=["D1", "D2"]),
                "Deliveries", hide_cols="IJK", name="delivmiles"))


def heroes_2026_11_16_02():
    t = "templates/"
    d = "images/2026-11-16-team-02-electricity-cost-per-batch-from-watts-hours-kwh-rate-excel-google-sheets/"
    save(d + "electricity-cost-per-batch-template.png",
         render(compact_copy(t + "tidy-tabs-electricity-cost-per-batch.xlsx", "Equipment", 8, "elecbatch", hide_rows=[2], clear=["C1", "C2"]),
                "Equipment", hide_cols="LMN", name="elecbatch"))


def heroes_2026_11_16_03():
    t = "templates/"
    d = "images/2026-11-16-team-03-price-custom-size-between-price-list-sizes-linear-interpolation-index-match-excel-google-sheets/"
    save(d + "custom-size-price-quote-template.png",
         render(compact_copy(t + "tidy-tabs-custom-size-price-interpolation.xlsx", "Quote", 10, "customsize", hide_rows=[1, 2, 3]),
                "Quote", hide_cols="C", name="customsize"))


def heroes_2026_11_16_04():
    t = "templates/"
    d = "images/2026-11-16-team-04-convert-hex-color-codes-to-rgb-and-back-hex2dec-dec2hex-excel-google-sheets/"
    save(d + "hex-to-rgb-color-converter-template.png",
         render(compact_copy(t + "tidy-tabs-hex-rgb-color-converter.xlsx", "HEX to RGB", 9, "hexrgb", hide_rows=[1, 2, 3]),
                "HEX to RGB", hide_cols="CDKLM", name="hexrgb"))


def heroes_2026_11_16_05():
    t = "templates/"
    d = "images/2026-11-16-team-05-check-if-temperature-and-market-sales-move-together-correl-rsq-excel-google-sheets/"
    save(d + "temperature-vs-market-sales-correl-template.png",
         render(compact_copy(t + "tidy-tabs-correlation-sales-vs-temperature.xlsx", "Log", 19, "correltemp", hide_rows=[1, 2, 3]),
                "Log", hide_cols="DFG", name="correltemp"))


def heroes_2026_11_17_01():
    t = "templates/"
    d = "images/2026-11-17-team-01-pick-smallest-shipping-box-that-fits-item-dimensions-match-index-excel-google-sheets/"
    save(d + "smallest-shipping-box-per-item-template.png",
         render(compact_copy(t + "tidy-tabs-smallest-box-that-fits.xlsx", "Orders", 11, "smallbox", hide_rows=[2, 3], clear=["C1"]),
                "Orders", hide_cols="HIJK", name="smallbox"))


def heroes_2026_11_17_02():
    t = "templates/"
    d = "images/2026-11-17-team-02-true-cost-per-usable-unit-after-waste-percent-excel-google-sheets/"
    save(d + "cost-per-usable-unit-after-waste-template.png",
         render(compact_copy(t + "tidy-tabs-cost-per-usable-unit-after-waste.xlsx", "Materials", 9, "usablecost", hide_rows=[1, 2, 3]),
                "Materials", hide_cols="BGJLMNOP", name="usablecost"))


def heroes_2026_11_17_03():
    t = "templates/"
    d = "images/2026-11-17-team-03-three-point-estimate-project-hours-quote-range-pert-sumsq-excel-google-sheets/"
    save(d + "three-point-estimate-hours-and-quotes-template.png",
         render(compact_copy(t + "tidy-tabs-three-point-project-estimate.xlsx", "Estimate", 15, "pertest", hide_rows=[2, 3], clear=["C1"]),
                "Estimate", hide_cols="GH", widths={"A": 24}, name="pertest"))


def heroes_2026_11_17_04():
    t = "templates/"
    d = "images/2026-11-17-team-04-net-promoter-score-from-customer-survey-0-10-countifs-excel-google-sheets/"
    save(d + "nps-score-by-channel-template.png",
         render(compact_copy(t + "tidy-tabs-nps-survey-score.xlsx", "Summary", 8, "npsscore", hide_rows=[1, 2, 3]),
                "Summary", hide_cols="I", name="npsscore"))


def heroes_2026_11_17_05():
    t = "templates/"
    d = "images/2026-11-17-team-05-average-without-highest-and-lowest-value-trimmean-excel-google-sheets/"
    save(d + "average-without-highest-and-lowest-template.png",
         render(compact_copy(t + "tidy-tabs-average-without-highest-lowest.xlsx", "Sales", 14, "trimavg", hide_rows=[1, 2, 3],
                             clear=["F14", "G14"]),
                "Sales", hide_cols="DE", name="trimavg"))


def heroes_2026_11_20_01():
    t = "templates/"
    d = "images/2026-11-20-team-01-subscription-box-churn-rate-by-month-active-subscribers-countifs-excel-google-sheets/"
    save(d + "subscription-churn-rate-by-month-template.png",
         render(compact_copy(t + "tidy-tabs-subscription-churn-rate.xlsx", "Monthly", 10, "churnrate", hide_rows=[2], clear=["C1"]),
                "Monthly", hide_cols="IJKLM", name="churnrate"))


def heroes_2026_11_20_02():
    t = "templates/"
    d = "images/2026-11-20-team-02-how-many-more-sales-to-make-up-for-a-discount-break-even-volume-excel-google-sheets/"
    save(d + "discount-break-even-extra-sales-template.png",
         render(compact_copy(t + "tidy-tabs-discount-break-even-sales.xlsx", "Products", 12, "discountbe", hide_rows=[1, 2, 3]),
                "Products", hide_cols="KLNOP", widths={"M": 9}, name="discountbe"))


def heroes_2026_11_20_03():
    t = "templates/"
    d = "images/2026-11-20-team-03-add-st-nd-rd-th-to-dates-and-numbers-ordinal-suffix-mod-choose-excel-google-sheets/"
    save(d + "ordinal-date-suffix-template.png",
         render(compact_copy(t + "tidy-tabs-ordinal-dates.xlsx", "Dates", 16, "ordinaldates", hide_rows=[2], clear=["C1"]),
                "Dates", hide_cols="FGHI", name="ordinaldates"))


def heroes_2026_11_20_04():
    t = "templates/"
    d = "images/2026-11-20-team-04-convert-cups-tablespoons-teaspoons-recipe-units-convert-function-excel-google-sheets/"
    save(d + "recipe-cups-tablespoons-teaspoons-converter-template.png",
         render(compact_copy(t + "tidy-tabs-recipe-unit-converter.xlsx", "Converter", 10, "recipeunits", hide_rows=[1, 2, 3]),
                "Converter", hide_cols="EFHIJK", name="recipeunits"))


def heroes_2026_11_20_05():
    t = "templates/"
    d = "images/2026-11-20-team-05-percent-of-time-elapsed-vs-percent-complete-project-status-excel-google-sheets/"
    save(d + "percent-time-elapsed-vs-complete-template.png",
         render(compact_copy(t + "tidy-tabs-project-time-elapsed-tracker.xlsx", "Projects", 12, "timeelapsed", clear=["C1", "C2"]),
                "Projects", hide_cols="JKL", name="timeelapsed"))


def save_stacked(out, *images, gap=30):
    """Like save(), but the cards sit one above the other (for wide, short tabs)."""
    canvas = Image.new("RGB", (W, H), BG)
    max_w, max_h = W - 2 * PAD, H - 2 * PAD - gap * (len(images) - 1)
    scale = min(max_w / max(i.width for i in images), max_h / sum(i.height for i in images))
    cards = [card(i, i.width * scale, i.height * scale) for i in images]
    y = (H - sum(c.height - 24 for c in cards) - gap * (len(cards) - 1)) // 2 - 12
    for c in cards:
        canvas.paste(c, ((W - c.width) // 2, y), c)
        y += c.height - 24 + gap
    os.makedirs(os.path.dirname(out), exist_ok=True)
    canvas.save(out, optimize=True)
    print("wrote", out, os.path.getsize(out) // 1024, "KB")


def trimmed_copy(src, sheet, last_row, name, hide_rows=(), clear=(), drop_print_area=False):
    """Copy of a tab with the empty rows below last_row deleted (their gray formula
    fill would otherwise shrink a fit-to-page render), plus hidden note rows."""
    wb = load_workbook(src)
    ws = wb[sheet]
    if ws.max_row > last_row:
        ws.delete_rows(last_row + 1, ws.max_row - last_row)
    for r in hide_rows:
        ws.row_dimensions[r].hidden = True
    for cell in clear:
        ws[cell] = None
    if drop_print_area:  # a saved print area (e.g. A1:I204) would still print the deleted rows' space
        ws.print_area = None
    path = f"{rp.TMP}/{name}-trimmed.xlsx"
    wb.save(path)
    return path


def heroes_2026_11_21():
    t = "templates/"
    d = "images/2026-11-21-team-0%d-%s/"
    save_stacked(d % (1, "split-shared-expenses-who-owes-whom-sumif-round-excel-google-sheets") + "shared-expense-split-who-owes-whom-template.png",
         render(trimmed_copy(t + "tidy-tabs-shared-expense-split.xlsx", "Expenses", 10, "expsplitlog", hide_rows=[1, 2, 3]),
                "Expenses", hide_cols="EFGH", name="expsplitlog"),
         render(compact_copy(t + "tidy-tabs-shared-expense-split.xlsx", "People", 7, "expsplit", hide_rows=[2, 3], clear=["C1"]),
                "People", hide_cols="GHIJ", name="expsplit"))
    save(d % (2, "week-number-from-date-us-and-iso-week-weeknum-excel-google-sheets") + "week-number-us-vs-iso-week-template.png",
         render(trimmed_copy(t + "tidy-tabs-week-number-from-date.xlsx", "Dates", 19, "weeknum", hide_rows=[1, 2, 3]),
                "Dates", hide_cols="HIKLM", name="weeknum"))
    save(d % (3, "economic-order-quantity-how-much-to-order-sqrt-roundup-excel-google-sheets") + "economic-order-quantity-supplies-template.png",
         render(trimmed_copy(t + "tidy-tabs-economic-order-quantity.xlsx", "Supplies", 9, "eoq", hide_rows=[1, 2, 3]),
                "Supplies", hide_cols="JKOPQR", name="eoq"))
    save_stacked(d % (4, "find-value-in-grid-return-row-and-column-label-sumproduct-index-excel-google-sheets") + "shelf-bin-location-finder-template.png",
         render(compact_copy(t + "tidy-tabs-shelf-bin-location-finder.xlsx", "Map", 10, "binmap", hide_rows=[1, 2, 3]),
                "Map", hide_cols="JKL", name="binmap"),
         render(trimmed_copy(t + "tidy-tabs-shelf-bin-location-finder.xlsx", "Find", 15, "binfind", hide_rows=[1, 2, 3]),
                "Find", hide_cols="HIJ", name="binfind"))
    save(d % (5, "product-titles-to-url-handles-slugs-substitute-trim-excel-google-sheets") + "product-title-to-url-handle-template.png",
         render(trimmed_copy(t + "tidy-tabs-url-handle-from-title.xlsx", "Titles", 16, "urlhandle", hide_rows=[1, 2, 3]),
                "Titles", hide_cols="DFHJKL", name="urlhandle"))


def heroes_2026_11_22():
    t = "templates/"
    d = "images/2026-11-22-team-0%d-%s/"
    save(d % (1, "sort-list-alphabetically-with-formula-no-sort-function-countif-index-match-excel-google-sheets") + "alphabetical-sort-formula-template.png",
         render(trimmed_copy(t + "tidy-tabs-alphabetical-sort-formula.xlsx", "Vendors", 24, "azvendors", hide_rows=[1, 2, 3]),
                "Vendors", hide_cols="DFGHI", name="azvendors"),
         render(trimmed_copy(t + "tidy-tabs-alphabetical-sort-formula.xlsx", "A to Z", 23, "azsorted", hide_rows=[1, 2, 3], drop_print_area=True),
                "A to Z", hide_cols="GHI", name="azsorted"))
    save_stacked(d % (2, "combined-shipping-first-item-each-additional-item-countifs-sumif-excel-google-sheets") + "combined-shipping-first-additional-item-template.png",
         render(trimmed_copy(t + "tidy-tabs-combined-shipping-calculator.xlsx", "Orders", 18, "combship", hide_rows=[1, 3]),
                "Orders", hide_cols="LMN", name="combship"))
    save(d % (3, "generate-random-unique-coupon-codes-randbetween-mid-excel-google-sheets") + "random-coupon-codes-template.png",
         render(t + "tidy-tabs-random-coupon-codes.xlsx", "Settings", hide_cols="C", name="couponset"),
         render(trimmed_copy(t + "tidy-tabs-random-coupon-codes.xlsx", "Codes", 20, "coupons", hide_rows=[1, 2, 3]),
                "Codes", hide_cols="DEFGHI", name="coupons"))
    save_stacked(d % (4, "production-queue-finish-dates-from-daily-capacity-workday-roundup-excel-google-sheets") + "production-queue-finish-dates-template.png",
         render(trimmed_copy(t + "tidy-tabs-production-queue-finish-dates.xlsx", "Queue", 11, "prodqueue", hide_rows=[3]),
                "Queue", hide_cols="CKLM", name="prodqueue"))
    save_stacked(d % (5, "products-frequently-bought-together-pair-counts-countifs-sumproduct-index-excel-google-sheets") + "products-bought-together-pairs-template.png",
         render(trimmed_copy(t + "tidy-tabs-bought-together-pairs.xlsx", "Pairs", 10, "pairs", hide_rows=[1, 2, 3]),
                "Pairs", hide_cols="HIJKLMN", name="pairs"))


def cells_set_copy(path, sheet, values, name):
    """Copy of a (temp) workbook with some input cells retyped, e.g. a second criteria row."""
    wb = load_workbook(path)
    for cell, value in values.items():
        wb[sheet][cell] = value
    out = f"{rp.TMP}/{name}-set.xlsx"
    wb.save(out)
    return out


T_1123 = "templates/"
D_1123 = "images/2026-11-23-team-0%d-%s/"


def heroes_2026_11_23_01():
    src = T_1123 + "tidy-tabs-invoices-that-add-up-to-payment.xlsx"
    save(D_1123 % (1, "find-which-invoices-add-up-to-a-payment-amount-mod-int-sumproduct-excel-google-sheets") + "invoices-that-add-up-to-payment-template.png",
         render(compact_copy(src, "Invoices", 18, "invmatch", hide_rows=[3], clear=["C1", "C2"]),
                "Invoices", hide_cols="G", widths={"C": 10}, name="invmatch"))


def heroes_2026_11_23_02():
    src = T_1123 + "tidy-tabs-print-size-dpi-checker.xlsx"
    save(D_1123 % (2, "check-image-pixels-for-print-size-300-dpi-crop-percent-min-max-excel-google-sheets") + "print-size-dpi-checker-template.png",
         render(trimmed_copy(src, "Images", 10, "dpiimages", hide_rows=[1, 2, 3], drop_print_area=True),
                "Images", hide_cols="DEHKMNPQSTUVWX", widths={c: 18 for c in "IJLOR"}, name="dpiimages"))


def heroes_2026_11_23_03():
    src = T_1123 + "tidy-tabs-maintenance-due-tracker.xlsx"
    save(D_1123 % (3, "maintenance-due-date-by-months-or-miles-whichever-comes-first-edate-min-excel-google-sheets") + "maintenance-due-tracker-template.png",
         render(trimmed_copy(src, "Equipment", 11, "maintdue", hide_rows=[3], clear=["C1", "C2"]),
                "Equipment", hide_cols="IOPQ", widths={"A": 30, "N": 11}, name="maintdue"))


def heroes_2026_11_23_04():
    src = T_1123 + "tidy-tabs-dsum-criteria-box-report.xlsx"
    report = cells_set_copy(trimmed_copy(src, "Report", 6, "dsumreport", hide_rows=[1, 2]),
                            "Report", {"C5": '="=Market"'}, "dsumreport")
    save_stacked(D_1123 % (4, "total-sales-with-criteria-box-and-or-conditions-dsum-dcount-excel-google-sheets") + "dsum-criteria-box-report-template.png",
         render(report, "Report", name="dsumreport"),
         render(trimmed_copy(src, "Sales", 14, "dsumsales", hide_rows=[1, 2, 3]),
                "Sales", hide_cols="FGHI", name="dsumsales"))


def heroes_2026_11_23_05():
    src = T_1123 + "tidy-tabs-season-from-date.xlsx"
    save(D_1123 % (5, "assign-season-and-rate-to-any-date-seasons-crossing-new-year-month-day-match-excel-google-sheets") + "season-and-rate-from-date-template.png",
         render(trimmed_copy(src, "Seasons", 10, "seasons", hide_rows=[1, 2, 3]),
                "Seasons", hide_cols="FGHI", name="seasons"),
         render(trimmed_copy(src, "Dates", 21, "seasondates", hide_rows=[1, 2, 3]),
                "Dates", hide_cols="EFGH", name="seasondates"))


T_1124 = "templates/"
D_1124 = "images/2026-11-24-team-0%d-%s/"


def heroes_2026_11_24_01():
    src = T_1124 + "tidy-tabs-hourly-rental-daily-max.xlsx"
    save(D_1124 % (1, "hourly-rental-fee-with-daily-maximum-and-minimum-hours-int-ceiling-min-excel-google-sheets") + "hourly-rental-daily-max-template.png",
         render(short_sheet_copy(src, "Bookings", 16, "rent"), "Bookings", name="rent"))


def heroes_2026_11_24_02():
    src = T_1124 + "tidy-tabs-cheapest-pack-mix.xlsx"
    save(D_1124 % (2, "cheapest-mix-of-pack-sizes-to-buy-at-least-a-quantity-int-mod-roundup-min-excel-google-sheets") + "cheapest-pack-mix-template.png",
         render(src, "Order", hide_cols="E", name="packs"),
         render(short_sheet_copy(src, "Mixes", 24, "mixes"), "Mixes", name="mixes"))


def heroes_2026_11_24_03():
    src = T_1124 + "tidy-tabs-ab-test-significance.xlsx"
    save(D_1124 % (3, "ab-test-two-listing-versions-conversion-rate-significance-normsdist-sqrt-excel-google-sheets") + "ab-test-significance-template.png",
         render(short_sheet_copy(src, "Tests", 10, "ab"), "Tests", hide_cols="IJPQR", name="ab"))


def heroes_2026_11_24_04():
    src = T_1124 + "tidy-tabs-replace-words-from-list.xlsx"
    save(D_1124 % (4, "find-and-replace-multiple-words-from-a-list-whole-word-substitute-trim-excel-google-sheets") + "replace-words-from-list-template.png",
         render(short_sheet_copy(src, "Text", 14, "repl"), "Text", name="repl"))


def heroes_2026_11_24_05():
    src = T_1124 + "tidy-tabs-find-transposed-digits.xlsx"
    save(D_1124 % (5, "find-transposed-digits-when-totals-dont-match-divisible-by-9-mid-mod-excel-google-sheets") + "find-transposed-digits-template.png",
         render(short_sheet_copy(src, "Entries", 19, "trans"), "Entries", hide_cols="CDEPQR", name="trans"))


T_1125 = "templates/"
D_1125 = "images/2026-11-25-team-0%d-%s/"


def heroes_2026_11_25_01():
    src = T_1125 + "tidy-tabs-black-friday-vs-last-year.xlsx"
    save(D_1125 % (1, "compare-black-friday-weekend-sales-to-last-year-same-sale-day-thanksgiving-weekday-sumifs-excel-google-sheets") + "black-friday-vs-last-year-template.png",
         render(short_sheet_copy(src, "Compare", 22, "bf"), "Compare", name="bf"))


def heroes_2026_11_25_02():
    src = T_1125 + "tidy-tabs-petty-cash-log.xlsx"
    save(D_1125 % (2, "petty-cash-log-with-running-balance-and-replenishment-by-category-sumifs-countif-excel-google-sheets") + "petty-cash-replenishment-template.png",
         render(short_sheet_copy(src, "Replenish", 20, "pc"), "Replenish", name="pc"))


def heroes_2026_11_25_03():
    src = T_1125 + "tidy-tabs-purchase-order-tracker.xlsx"
    save(D_1125 % (3, "purchase-order-tracker-partial-deliveries-open-quantity-supplier-on-time-rate-sumifs-sumproduct-excel-google-sheets") + "purchase-order-tracker-template.png",
         render(short_sheet_copy(src, "PO lines", 11, "po"), "PO lines", hide_cols="EFNQRS", name="po"))


def heroes_2026_11_25_04():
    src = T_1125 + "tidy-tabs-stockout-lost-sales.xlsx"
    save(D_1125 % (4, "stockout-days-and-estimated-lost-sales-from-daily-inventory-log-countifs-sumifs-excel-google-sheets") + "stockout-lost-sales-template.png",
         render(short_sheet_copy(src, "Summary", 7, "so"), "Summary", hide_cols="OPQ", name="so"))


def heroes_2026_11_25_05():
    src = T_1125 + "tidy-tabs-4-4-5-fiscal-calendar.xlsx"
    save(D_1125 % (5, "retail-4-4-5-fiscal-calendar-week-period-quarter-from-date-int-match-excel-google-sheets") + "4-4-5-fiscal-calendar-template.png",
         render(short_sheet_copy(src, "Dates", 20, "fy"), "Dates", hide_cols="BLMN", name="fy"))


T_1126 = "templates/"
D_1126 = "images/2026-11-26-team-0%d-%s/"


def heroes_2026_11_26_01():
    src = T_1126 + "tidy-tabs-spend-and-save-tiers.xlsx"
    save(D_1126 % (1, "spend-and-save-tiered-discount-amount-to-reach-next-tier-countif-index-excel-google-sheets") + "spend-and-save-tiered-discount-template.png",
         render(short_sheet_copy(src, "Orders", 19, "ss"), "Orders", hide_cols="I", name="ss"))


def heroes_2026_11_26_02():
    src = T_1126 + "tidy-tabs-holiday-hours-schedule.xlsx"
    save(D_1126 % (2, "holiday-hours-schedule-open-or-closed-at-a-date-and-time-weekday-index-match-excel-google-sheets") + "holiday-hours-schedule-template.png",
         render(short_sheet_copy(src, "Schedule", 30, "hh"), "Schedule", hide_cols="H", name="hh"),
         render(short_sheet_copy(src, "Check a time", 18, "hc"), "Check a time", hide_cols="IJ", name="hc"))


def heroes_2026_11_26_03():
    src = T_1126 + "tidy-tabs-average-daily-balance.xlsx"
    save(D_1126 % (3, "average-daily-balance-from-transaction-list-end-of-day-balance-sumifs-excel-google-sheets") + "average-daily-balance-template.png",
         render(short_sheet_copy(src, "Daily", 37, "adb"), "Daily", hide_cols="C", name="adb"))


def heroes_2026_11_26_04():
    src = T_1126 + "tidy-tabs-daily-sales-year-heatmap.xlsx"
    save(D_1126 % (4, "year-at-a-glance-daily-sales-heatmap-calendar-grid-sumifs-color-scale-excel-google-sheets") + "daily-sales-year-heatmap-template.png",
         render(short_sheet_copy(src, "Year grid", 16, "heat"), "Year grid", hide_cols=["AK", "AL", "AM", "AN"], name="heat"))


def heroes_2026_11_26_05():
    src = T_1126 + "tidy-tabs-sales-change-price-volume.xlsx"
    save(D_1126 % (5, "sales-change-vs-last-year-price-effect-and-volume-effect-by-product-sumifs-excel-google-sheets") + "sales-change-price-volume-template.png",
         render(short_sheet_copy(src, "Compare", 21, "pv"), "Compare", name="pv"))


T_1128 = "templates/"
D_1128 = "images/2026-11-28-team-0%d-%s/"


def heroes_2026_11_28_01():
    src = T_1128 + "tidy-tabs-december-daily-sales-targets.xlsx"
    save(D_1128 % (1, "december-daily-sales-targets-from-monthly-goal-weighted-by-weekday-ahead-or-behind-weekday-index-sumifs-excel-google-sheets") + "december-daily-sales-targets-template.png",
         render(short_sheet_copy(src, "Targets", 36, "dst"), "Targets", hide_cols="DI", name="dst"))


def heroes_2026_11_28_02():
    src = T_1128 + "tidy-tabs-year-end-sales-projection.xlsx"
    save(D_1128 % (2, "project-year-end-sales-from-year-to-date-run-rate-vs-last-year-pattern-sumifs-date-excel-google-sheets") + "year-end-sales-projection-template.png",
         render(short_sheet_copy(src, "Projection", 24, "yep"), "Projection", name="yep"))


def heroes_2026_11_28_03():
    src = T_1128 + "tidy-tabs-unbilled-hours-by-client.xlsx"
    save(D_1128 % (3, "unbilled-hours-and-amount-by-client-blank-invoice-number-sumifs-sumproduct-excel-google-sheets") + "unbilled-hours-by-client-template.png",
         render(compact_copy(src, "Clients", 15, "unb", labels={"A2": "Older than (days)"}), "Clients", name="unb"))


def heroes_2026_11_28_04():
    src = T_1128 + "tidy-tabs-processing-time-percentile.xlsx"
    save(D_1128 % (4, "set-order-processing-time-from-90th-percentile-business-days-networkdays-percentile-excel-google-sheets") + "processing-time-percentile-template.png",
         render(short_sheet_copy(src, "Promise", 23, "pt"), "Promise", name="pt"))


def heroes_2026_11_28_05():
    src = T_1128 + "tidy-tabs-recurring-charges-finder.xlsx"
    save(D_1128 % (5, "find-recurring-charges-and-subscriptions-in-bank-export-distinct-months-countifs-sumif-excel-google-sheets") + "recurring-charges-finder-template.png",
         render(compact_copy(src, "Recurring", 18, "rc", hide_rows=[1, 2, 3, 4, 5]), "Recurring", hide_cols="C", name="rc"))


T_1129 = "templates/"
D_1129 = "images/2026-11-29-team-0%d-%s/"


def heroes_2026_11_29_01():
    src = T_1129 + "tidy-tabs-customer-sales-vs-last-year.xlsx"
    save(D_1129 % (1, "customer-sales-vs-last-year-new-lost-up-down-customers-bridge-sumifs-excel-google-sheets") + "customer-sales-vs-last-year-bridge-template.png",
         render(compact_copy(src, "Customers", 17, "csly", hide_rows=[2, 3, 4, 5, 6, 7], clear=["C1"]), "Customers", name="csly"))


def heroes_2026_11_29_02():
    src = T_1129 + "tidy-tabs-barcode-scan-tally.xlsx"
    save(D_1129 % (2, "tally-barcode-scans-into-inventory-counts-lost-leading-zeros-sumproduct-countif-excel-google-sheets") + "barcode-scan-tally-template.png",
         render(compact_copy(src, "Items", 13, "bst", hide_rows=[1, 2, 3]), "Items", hide_cols="HI", name="bst", widths={"G": 13}))


def heroes_2026_11_29_03():
    src = T_1129 + "tidy-tabs-pack-boxes-by-weight.xlsx"
    save(D_1129 % (3, "pack-items-into-boxes-under-weight-limit-running-weight-starts-new-box-excel-google-sheets") + "pack-boxes-by-weight-template.png",
         render(compact_copy(src, "Boxes", 10, "pbw", hide_rows=[1, 2, 3]), "Boxes", name="pbw"))


def heroes_2026_11_29_04():
    src = T_1129 + "tidy-tabs-product-mix-quadrant.xlsx"
    save(D_1129 % (4, "product-mix-quadrant-units-sold-vs-profit-margin-median-split-countif-sumif-excel-google-sheets") + "product-mix-quadrant-template.png",
         render(compact_copy(src, "Products", 15, "pmq", hide_rows=[4], clear=["E2", "E3"]), "Products", hide_cols="HIJKL", name="pmq"))


def heroes_2026_11_29_05():
    src = T_1129 + "tidy-tabs-split-date-and-time.xlsx"
    save(D_1129 % (5, "split-date-and-time-into-separate-columns-daily-totals-from-timestamps-int-mod-sumifs-excel-google-sheets") + "split-date-and-time-daily-totals-template.png",
         render(compact_copy(src, "Export", 12, "sdte", hide_rows=[1, 2, 3]), "Export", hide_cols="EFHIJ", name="sdte"),
         render(compact_copy(src, "By day", 6, "sdt", hide_rows=[1, 2, 3]), "By day", hide_cols="GHI", name="sdt"))


T_1130 = "templates/"
D_1130 = "images/2026-11-30-team-0%d-%s/"


def heroes_2026_11_30_01():
    src = T_1130 + "tidy-tabs-invoiced-vs-collected.xlsx"
    save(D_1130 % (1, "invoiced-vs-collected-by-month-and-unpaid-balance-at-each-month-end-eomonth-sumifs-excel-google-sheets") + "invoiced-collected-open-at-month-end-template.png",
         render(compact_copy(src, "Months", 10, "ivc", hide_rows=[2, 3], clear=["C1"]), "Months", hide_cols="FGH", name="ivc"))


def heroes_2026_11_30_02():
    src = T_1130 + "tidy-tabs-bank-statement-reconciliation.xlsx"
    save(D_1130 % (2, "reconcile-check-register-to-bank-statement-outstanding-checks-deposits-in-transit-sumifs-trim-excel-google-sheets") + "check-register-bank-reconciliation-template.png",
         render(compact_copy(src, "Reconcile", 17, "bsr"), "Reconcile", hide_cols="C", name="bsr"))


def heroes_2026_11_30_03():
    src = T_1130 + "tidy-tabs-lookup-across-supplier-tabs.xlsx"
    save(D_1130 % (3, "look-up-sku-across-multiple-supplier-tabs-which-tab-iferror-vlookup-indirect-excel-google-sheets") + "sku-lookup-across-supplier-tabs-template.png",
         render(compact_copy(src, "Lookup", 12, "lst", hide_rows=[1, 2, 3], labels={"T11": "Chain differs"}), "Lookup", hide_cols="BCDJKLOPQSTU", name="lst"))


def heroes_2026_11_30_04():
    src = T_1130 + "tidy-tabs-retainer-rollover-hours.xlsx"
    save(D_1130 % (4, "retainer-rollover-hours-with-cap-carried-in-overage-expired-min-max-sumif-excel-google-sheets") + "retainer-rollover-hours-template.png",
         render(compact_copy(src, "Months", 15, "rrh", hide_rows=[4, 5, 6, 7, 8]), "Months", hide_cols="LMN", name="rrh", widths={"A": 24}))


T_1201 = "templates/"
D_1201 = "images/2026-12-01-team-0%d-%s/"


def heroes_2026_12_01_01():
    src = T_1201 + "tidy-tabs-time-off-tracker.xlsx"
    save(D_1201 % (1, "time-off-tracker-days-used-and-left-skip-weekends-holidays-split-at-year-end-networkdays-excel-google-sheets") + "time-off-tracker-split-at-year-end-template.png",
         render(compact_copy(src, "Requests", 17, "tot"), "Requests", name="tot"))


def heroes_2026_12_01_02():
    src = T_1201 + "tidy-tabs-keep-latest-duplicate.xlsx"
    save(D_1201 % (2, "remove-duplicates-keep-most-recent-row-per-customer-maxifs-countifs-excel-google-sheets") + "keep-most-recent-row-per-customer-template.png",
         render(compact_copy(src, "Customers", 15, "kld"), "Customers", hide_cols="DEFK", name="kld"))


def heroes_2026_12_01_03():
    src = T_1201 + "tidy-tabs-holiday-card-list.xlsx"
    save(D_1201 % (3, "holiday-card-list-envelope-names-for-couples-same-or-different-last-names-trim-if-excel-google-sheets") + "holiday-card-envelope-names-template.png",
         render(compact_copy(src, "Card list", 16, "hcl", clear=["A2"]), "Card list", hide_cols="FGHJM", name="hcl"))


def heroes_2026_12_01_04():
    src = T_1201 + "tidy-tabs-mpg-fuel-log.xlsx"
    save(D_1201 % (4, "gas-mileage-log-mpg-with-partial-fill-ups-and-cost-per-mile-by-vehicle-maxifs-sumifs-excel-google-sheets") + "mpg-partial-fill-ups-fuel-log-template.png",
         render(compact_copy(src, "Fill-ups", 16, "mpg", hide_rows=[3], labels={"A1": "Fill-ups: one row per fill-up, Full tank? = Y or N (fictional sample)", "A2": "MPG = miles since the previous full fill / all gallons since, partials included"}), "Fill-ups", hide_cols="GHJL", name="mpg"))


def heroes_2026_12_01_05():
    src = T_1201 + "tidy-tabs-equipment-checkout-log.xlsx"
    save(D_1201 % (5, "equipment-checkout-log-who-has-each-item-and-days-overdue-countif-index-match-excel-google-sheets") + "equipment-checkout-status-overdue-template.png",
         render(compact_copy(src, "Items", 17, "ecl"), "Items", hide_cols="IK", name="ecl"))


T_1202 = "templates/"
D_1202 = "images/2026-12-02-team-0%d-%s/"


def heroes_2026_12_02_01():
    src = T_1202 + "tidy-tabs-party-rsvp-headcount.xlsx"
    save(D_1202 % (1, "holiday-party-rsvp-headcount-and-meal-counts-from-guest-list-sumifs-trim-excel-google-sheets") + "party-rsvp-headcount-meal-counts-template.png",
         render(short_sheet_copy(src, "Guest list", 11, "rsvp"), "Guest list", hide_cols="L", name="rsvp"))


def heroes_2026_12_02_02():
    src = T_1202 + "tidy-tabs-repeat-rows-by-quantity.xlsx"
    save(D_1202 % (2, "repeat-each-row-by-quantity-one-label-per-item-running-total-countif-index-excel-google-sheets") + "repeat-rows-by-quantity-labels-template.png",
         render(short_sheet_copy(src, "Labels", 13, "rrq"), "Labels", name="rrq"))


def heroes_2026_12_02_03():
    src = T_1202 + "tidy-tabs-survey-rating-scores.xlsx"
    save(D_1202 % (3, "survey-agree-disagree-answers-to-scores-average-and-top-2-box-percent-sumproduct-countif-excel-google-sheets") + "survey-agree-disagree-scores-template.png",
         render(short_sheet_copy(src, "Summary", 8, "survey"), "Summary", hide_cols="JKLMNOP", name="survey"))


def heroes_2026_12_02_04():
    src = T_1202 + "tidy-tabs-lot-pick-by-expiration.xlsx"
    save(D_1202 % (4, "which-lot-to-use-first-by-expiration-date-fefo-skip-empty-and-expired-minifs-index-match-excel-google-sheets") + "lot-to-use-first-by-expiration-template.png",
         render(compact_copy(src, "Pick", 9, "lpe", hide_rows=[2, 3]), "Pick", hide_cols="GHKLM", name="lpe"))


def heroes_2026_12_02_05():
    src = T_1202 + "tidy-tabs-time-clock-punch-hours.xlsx"
    save(D_1202 % (5, "hours-worked-from-time-clock-punch-export-pair-in-and-out-missing-punch-countifs-maxifs-isodd-excel-google-sheets") + "time-clock-punches-hours-template.png",
         render(compact_copy(src, "Punches", 21, "tcp", hide_rows=[3], labels={"A1": "One row per punch, any order (fictional sample)", "A2": "Odd punch # = In, even = Out; odd count = Missing punch"}), "Punches", hide_cols="CE", name="tcp"))


T_1204 = "templates/"
D_1204 = "images/2026-12-04-team-0%d-%s/"


def heroes_2026_12_04_01():
    src = T_1204 + "tidy-tabs-class-session-dates.xlsx"
    save(D_1204 % (1, "class-session-dates-every-tuesday-skip-closed-dates-workday-intl-excel-google-sheets") + "class-session-dates-skip-closed-dates-template.png",
         render(compact_copy(src, "Sessions", 19, "csd", hide_rows=[7]), "Sessions", name="csd"))


def heroes_2026_12_04_02():
    src = T_1204 + "tidy-tabs-compare-list-versions.xlsx"
    save(D_1204 % (2, "compare-two-versions-of-a-list-changed-new-removed-rows-by-id-index-match-countif-excel-google-sheets") + "compare-list-versions-changed-new-rows-template.png",
         render(short_sheet_copy(src, "New", 10, "clv"), "New", hide_cols="OP", name="clv"))


def heroes_2026_12_04_03():
    src = T_1204 + "tidy-tabs-sum-through-chosen-month.xlsx"
    save(D_1204 % (3, "sum-january-through-chosen-month-months-across-same-period-last-year-sum-index-match-excel-google-sheets") + "sum-january-through-chosen-month-template.png",
         render(compact_copy(src, "Months", 26, "stm", hide_rows=range(7, 25)), "Months", hide_cols="OP", name="stm"))


def heroes_2026_12_04_04():
    src = T_1204 + "tidy-tabs-minutes-seconds-durations.xlsx"
    save(D_1204 % (4, "add-up-minutes-and-seconds-video-and-audio-lengths-text-mm-ss-to-seconds-left-mid-find-excel-google-sheets") + "add-up-minutes-seconds-lengths-template.png",
         render(short_sheet_copy(src, "Lengths", 16, "msd"), "Lengths", hide_cols="HIJK", name="msd"))


def heroes_2026_12_04_05():
    src = T_1204 + "tidy-tabs-age-on-cutoff-date.xlsx"
    save(D_1204 % (5, "age-on-a-cutoff-date-and-age-group-for-class-registration-datedif-index-match-excel-google-sheets") + "age-on-cutoff-date-age-groups-template.png",
         render(short_sheet_copy(src, "Roster", 17, "aoc"), "Roster", name="aoc"))


T_1205 = "templates/"
D_1205 = "images/2026-12-05-team-0%d-%s/"


def heroes_2026_12_05_01():
    src = T_1205 + "tidy-tabs-lybunt-donor-report.xlsx"
    save(D_1205 % (1, "lybunt-sybunt-donors-gave-last-year-not-this-year-and-donor-retention-rate-sumifs-countif-excel-google-sheets") + "lybunt-donor-report-retention-rate-template.png",
         render(compact_copy(src, "Donors", 15, "lyb", labels={"C1": "Year to check (yellow)", "C2": "Fictional sample"}), "Donors", name="lyb"))


def heroes_2026_12_05_02():
    src = T_1205 + "tidy-tabs-letter-count-name-orders.xlsx"
    labels = {"A1": "One row per name (fictional sample)", "A2": "Qty = how many of that name", "A3": "Letters A-Z counted per name"}
    save(D_1205 % (2, "count-letters-needed-for-name-orders-beads-vinyl-letters-and-shortfall-sumproduct-len-substitute-excel-google-sheets") + "letter-count-name-orders-shortfall-template.png",
         render(compact_copy(src, "Orders", 15, "lco", labels=labels), "Orders", name="lco"),
         render(compact_copy(src, "Letters", 27, "lcl", hide_rows=[18, 21, 22, 24, 25, 26, 27]), "Letters", name="lcl"))


def heroes_2026_12_05_03():
    src = T_1205 + "tidy-tabs-daily-prep-list-par.xlsx"
    save(D_1205 % (3, "daily-prep-list-from-par-levels-by-weekday-round-up-to-batch-size-index-match-roundup-excel-google-sheets") + "daily-prep-list-par-levels-batches-template.png",
         render(compact_copy(src, "Prep List", 12, "dpl", labels={"C1": "Service date (yellow)", "C2": "Fictional sample: BBQ food truck"}), "Prep List", name="dpl"))


def heroes_2026_12_05_04():
    src = T_1205 + "tidy-tabs-weighted-grade-missing-scores.xlsx"
    save(D_1205 % (4, "weighted-grade-average-with-missing-scores-reweight-skip-blank-and-excused-sumproduct-isnumber-excel-google-sheets") + "weighted-grade-missing-scores-template.png",
         render(compact_copy(src, "Grades", 18, "wgm", labels={"A1": "Fictional sample: blank = not graded yet, EX = excused"}), "Grades", name="wgm"))


def heroes_2026_12_05_05():
    src = T_1205 + "tidy-tabs-house-number-street-split.xlsx"
    labels = {"A1": "Addresses in B (yellow), fictional sample", "A2": "Gray C:H split number from street", "A3": "Sort by Street, then Sort number"}
    save(D_1205 % (5, "split-house-number-from-street-name-to-sort-route-list-by-street-odd-even-side-left-find-mid-excel-google-sheets") + "house-number-street-split-route-list-template.png",
         render(compact_copy(src, "Clients", 16, "hns", labels=labels), "Clients", hide_cols="JKL", name="hns"))


T_1206 = "templates/"
D_1206 = "images/2026-12-06-team-0%d-%s/"


def heroes_2026_12_06_01():
    src = T_1206 + "tidy-tabs-holiday-gift-budget.xlsx"
    labels = {"A1": "One row per person (fictional sample)", "A2": "Planned adds up the Gifts tab", "A3": "Overall Left can hide who is over"}
    save(D_1206 % (1, "holiday-gift-budget-per-person-over-budget-and-names-not-on-list-sumifs-countif-excel-google-sheets") + "holiday-gift-budget-per-person-template.png",
         render(compact_copy(src, "People", 13, "hgb", labels=labels), "People", name="hgb"))


def heroes_2026_12_06_02():
    src = T_1206 + "tidy-tabs-bills-to-monthly-amount.xlsx"
    labels = {"A1": "One row per bill (fictional sample)", "A2": "Monthly = Amount x Times per year / 12", "A3": "Not weekly x 4 (that drops 4 weeks)"}
    save(D_1206 % (2, "convert-weekly-every-2-weeks-yearly-bills-to-monthly-amount-times-per-year-index-match-excel-google-sheets") + "bills-to-monthly-amount-template.png",
         render(compact_copy(src, "Bills", 21, "btm", hide_rows=[19, 20], labels=labels), "Bills", name="btm"))


def heroes_2026_12_06_03():
    src = T_1206 + "tidy-tabs-card-statement-cycle.xlsx"
    labels = {"C1": "Fictional sample (yellow)", "C2": "From the Purchases tab"}
    save(D_1206 % (3, "total-card-purchases-by-statement-closing-date-not-calendar-month-eomonth-sumifs-excel-google-sheets") + "card-statement-cycle-totals-template.png",
         render(compact_copy(src, "Statements", 10, "csc", labels=labels), "Statements", name="csc"))


def heroes_2026_12_06_04():
    src = T_1206 + "tidy-tabs-utility-cost-per-day.xlsx"
    labels = {"A1": "One row per bill (fictional sample)", "A2": "Days = end read - start read", "A3": "Cost per day = Amount / Days"}
    save(D_1206 % (4, "compare-utility-bills-by-cost-per-day-different-billing-days-sumifs-excel-google-sheets") + "utility-bills-cost-per-day-template.png",
         render(compact_copy(src, "Bills", 21, "ucd", labels=labels), "Bills", hide_cols="EHIJ", name="ucd"))


def heroes_2026_12_06_05():
    src = T_1206 + "tidy-tabs-rental-turnover-schedule.xlsx"
    labels = {"A1": "One row per booking (fictional sample)", "A2": "Next check-in: same property only", "A3": "0 nights = Same-day turnover"}
    save(D_1206 % (5, "rental-turnover-time-between-guests-next-check-in-same-property-same-day-minifs-countifs-excel-google-sheets") + "rental-turnover-cleaning-schedule-template.png",
         render(compact_copy(src, "Bookings", 19, "rts", labels=labels), "Bookings", hide_cols="H", name="rts"))


T_1207 = "templates/"
D_1207 = "images/2026-12-07-team-0%d-%s/"


def heroes_2026_12_07_01():
    src = T_1207 + "tidy-tabs-three-paycheck-months.xlsx"
    labels = {"A1": "Paydays per month (fictional sample: every 2 weeks)", "A2": "Extra payday month = 3 paydays"}
    save(D_1207 % (1, "months-with-three-paychecks-every-2-weeks-pay-dates-27-paydays-in-a-year-mod-countifs-excel-google-sheets") + "three-paycheck-months-template.png",
         render(compact_copy(src, "Months", 16, "tpm", labels=labels), "Months", hide_cols="I", name="tpm"))


def heroes_2026_12_07_02():
    src = T_1207 + "tidy-tabs-bill-due-calendar.xlsx"
    labels = {"C1": "Year to show (yellow)", "A2": "One row per bill (fictional sample)"}
    save(D_1207 % (2, "bill-due-calendar-which-months-quarterly-yearly-every-2-years-bills-are-due-12-month-grid-mod-excel-google-sheets") + "bill-due-calendar-12-month-grid-template.png",
         render(compact_copy(src, "Bills", 66, "bdc", hide_rows=range(17, 66), labels=labels), "Bills", hide_cols="CR", name="bdc"))


def heroes_2026_12_07_03():
    src = T_1207 + "tidy-tabs-add-year-to-month-day-dates.xlsx"
    labels = {"C1": "Yellow: last day of the statement", "A2": "Statement lines pasted in A:C (fictional sample)", "A3": "December lines get the year before"}
    save(D_1207 % (3, "add-the-right-year-to-month-day-dates-without-a-year-december-january-statement-lines-date-left-mid-find-excel-google-sheets") + "add-year-to-month-day-dates-template.png",
         render(compact_copy(src, "Lines", 14, "aym", labels=labels), "Lines", name="aym"))


def heroes_2026_12_07_04():
    src = T_1207 + "tidy-tabs-heating-degree-days-refill.xlsx"
    labels = {"A1": "One row per delivery (fictional sample)", "A2": "Degree days per gallon: between two fills to full"}
    save(D_1207 % (4, "heating-oil-propane-refill-estimate-heating-degree-days-per-gallon-k-factor-gallons-left-sumifs-maxifs-excel-google-sheets") + "heating-oil-refill-estimate-template.png",
         render(compact_copy(src, "Fills", 8, "hdf", labels=labels), "Fills", hide_cols="HI", name="hdf"),
         render(src, "Estimate", hide_cols="C", name="hde"))


def heroes_2026_12_07_05():
    src = T_1207 + "tidy-tabs-sibling-discount.xlsx"
    labels = {"A1": "One row per child (fictional sample)", "A2": "Highest fee in each family = child no. 1, pays full", "A3": "Next children get the Discounts tab rate"}
    save(D_1207 % (5, "sibling-discount-for-class-fees-highest-fee-child-pays-full-rank-within-family-countifs-index-excel-google-sheets") + "sibling-discount-class-fees-template.png",
         render(compact_copy(src, "Students", 22, "sdc", labels=labels), "Students", hide_cols="I", name="sdc"))


T_1208 = "templates/"
D_1208 = "images/2026-12-08-team-0%d-%s/"


def heroes_2026_12_08_01():
    src = T_1208 + "tidy-tabs-progress-billing-retainage.xlsx"
    labels = {"D1": "Yellow: from your contract", "D2": "Yellow: for your records", "D3": "Yellow: paid on earlier pay apps"}
    save(D_1208 % (1, "progress-billing-with-retainage-percent-complete-schedule-of-values-amount-due-this-period-excel-google-sheets") + "progress-billing-retainage-template.png",
         render(compact_copy(src, "Pay app", 17, "pbr", labels=labels), "Pay app", hide_cols="IJ", name="pbr"))


def heroes_2026_12_08_02():
    src = T_1208 + "tidy-tabs-utm-link-builder.xlsx"
    labels = {"A1": "One row per link (fictional sample)", "A2": "Tagged link: ?utm_ before the #, or &utm_ after an existing ?"}
    save(D_1208 % (2, "utm-campaign-link-builder-urls-that-already-have-a-question-mark-or-hash-lower-substitute-find-excel-google-sheets") + "utm-link-builder-template.png",
         render(compact_copy(src, "Links", 11, "utm", labels=labels), "Links", hide_cols="GHIJKLMO", widths={"A": 52}, name="utm"))


def heroes_2026_12_08_03():
    src = T_1208 + "tidy-tabs-commission-cap-tracker.xlsx"
    labels = {"D1": "Yellow: brokerage share", "D2": "Yellow: annual cap", "D3": "Yellow: anniversary date", "D4": "Yellow: flat fee per deal"}
    save(D_1208 % (3, "real-estate-commission-split-with-annual-cap-anniversary-cap-year-min-max-sumifs-edate-excel-google-sheets") + "commission-split-annual-cap-template.png",
         render(compact_copy(src, "Deals", 16, "rcc", labels=labels), "Deals", hide_cols="FL", name="rcc"))


def heroes_2026_12_08_04():
    src = T_1208 + "tidy-tabs-bakers-percentage-dough.xlsx"
    labels = {"D1": "Yellow: how many you are making", "D2": "Yellow: weight of one piece", "D3": "Yellow: dough lost in the bowl", "D4": "Loaves x ounces x 28.35 x (1 + loss)"}
    save(D_1208 % (4, "bakers-percentage-dough-calculator-scale-bread-recipe-to-loaf-count-and-weight-grams-ounces-sum-round-excel-google-sheets") + "bakers-percentage-dough-calculator-template.png",
         render(compact_copy(src, "Dough", 16, "bpd", labels=labels), "Dough", hide_cols="G", name="bpd"))


def heroes_2026_12_08_05():
    src = T_1208 + "tidy-tabs-translation-fuzzy-match-quote.xlsx"
    labels = {"D1": "Yellow: full rate per word", "D2": "Yellow: 0 if no minimum", "D3": "Yellow: Each file or Whole job"}
    save(D_1208 % (5, "translation-quote-fuzzy-match-discount-grid-weighted-word-count-minimum-fee-sumproduct-max-excel-google-sheets") + "translation-fuzzy-match-quote-template.png",
         render(compact_copy(src, "Quote", 20, "tfq", labels=labels), "Quote", hide_cols="LM", name="tfq"))


T_1209 = "templates/"
D_1209 = "images/2026-12-09-team-0%d-%s/"


def heroes_2026_12_09_01():
    src = T_1209 + "tidy-tabs-silent-auction-bid-tracker.xlsx"
    labels = {"A2": "Yellow: opening bid and minimum increment. Gray fills in from the Bids tab."}
    save(D_1209 % (1, "silent-auction-bid-tracker-winning-bid-minimum-increment-bidder-checkout-totals-sumproduct-max-sumif-excel-google-sheets") + "silent-auction-bid-tracker-template.png",
         render(compact_copy(src, "Items", 10, "sab", labels=labels), "Items", hide_cols="CJ", name="sab"))


def heroes_2026_12_09_02():
    src = T_1209 + "tidy-tabs-embroidery-order-quote.xlsx"
    labels = {"A2": "Yellow: one line per design and size", "L9": "Digitizing fees (Rates)"}
    save(D_1209 % (2, "embroidery-order-price-per-1000-stitches-minimum-one-time-digitizing-fee-quantity-tier-by-design-roundup-sumif-excel-google-sheets") + "embroidery-order-quote-template.png",
         render(compact_copy(src, "Quote", 11, "eoq", labels=labels), "Quote", hide_cols="JK", name="eoq"))


def heroes_2026_12_09_03():
    src = T_1209 + "tidy-tabs-quilt-fabric-yardage.xlsx"
    labels = {"C1": "Yellow: selvage to selvage", "C2": "Yellow: extra, 0 for none"}
    save(D_1209 % (3, "quilt-fabric-yardage-from-pieces-strips-across-width-of-fabric-round-up-to-eighth-yard-int-roundup-sumif-excel-google-sheets") + "quilt-fabric-yardage-template.png",
         render(compact_copy(src, "Cutting", 9, "qfy", labels=labels), "Cutting", hide_cols="HI", name="qfy"))


def heroes_2026_12_09_04():
    src = T_1209 + "tidy-tabs-ticket-booklet-tracker.xlsx"
    labels = {"C1": "Yellow: price of one ticket", "L9": "Needs First # sorted"}
    save(D_1209 % (4, "ticket-booklet-tracker-tickets-sold-by-seller-from-number-ranges-money-owed-who-had-ticket-number-index-match-excel-google-sheets") + "ticket-booklet-tracker-template.png",
         render(compact_copy(src, "Booklets", 18, "tbt", labels=labels), "Booklets", hide_cols="JK", widths={"A": 14}, name="tbt"))


def heroes_2026_12_09_05():
    src = T_1209 + "tidy-tabs-day-pass-weekly-cap.xlsx"
    bill = {"C1": "Yellow: any date in week 1", "A2": "One column per Monday-to-Sunday week"}
    save(D_1209 % (5, "cap-day-pass-charges-at-weekly-price-coworking-week-across-new-year-duplicate-check-ins-countifs-min-excel-google-sheets") + "day-pass-weekly-cap-template.png",
         render(compact_copy(src, "Bill", 10, "dpc-bill", labels=bill), "Bill", hide_cols="GHJK", widths={"B": 16}, name="dpc-bill"))


T_1210 = "templates/"
D_1210 = "images/2026-12-10-team-0%d-%s/"


def heroes_2026_12_10_01():
    src = T_1210 + "tidy-tabs-matching-gift-challenge.xlsx"
    labels = {"E1": "Yellow: sponsor's terms", "E2": "Yellow: 1 = $1 per $1", "E3": "Yellow: most matched per donor"}
    save(D_1210 % (1, "matching-gift-challenge-tracker-match-each-gift-per-donor-cap-until-pool-runs-out-date-window-min-sumifs-excel-google-sheets") + "matching-gift-challenge-tracker-template.png",
         render(compact_copy(src, "Gifts", 17, "mgc", labels=labels), "Gifts", hide_cols="IJ", name="mgc"))


def heroes_2026_12_10_02():
    src = T_1210 + "tidy-tabs-weekly-workload-planner.xlsx"
    labels = {"C1": "Yellow: project hours per workday", "C2": "Yellow: any date in week 1"}
    save(D_1210 % (2, "spread-project-hours-over-workdays-weekly-workload-vs-capacity-overbooked-weeks-holidays-vacation-networkdays-min-max-excel-google-sheets") + "weekly-workload-planner-template.png",
         render(compact_copy(src, "Planner", 40, "wwp", hide_rows=range(12, 31), labels=labels), "Planner", hide_cols="T", name="wwp"))


def heroes_2026_12_10_03():
    src = T_1210 + "tidy-tabs-gift-subscription-box-schedule.xlsx"
    labels = {"C1": "Yellow: day of the month", "C2": "Yellow: month you are packing"}
    save(D_1210 % (3, "gift-subscription-first-and-last-box-month-order-cutoff-day-boxes-left-monthly-packing-count-eomonth-edate-countifs-excel-google-sheets") + "gift-subscription-box-schedule-template.png",
         render(compact_copy(src, "Subscriptions", 13, "gsb", labels=labels), "Subscriptions", hide_cols="KL", name="gsb"))


def heroes_2026_12_10_04():
    src = T_1210 + "tidy-tabs-size-run-order-split.xlsx"
    labels = {"A1": "Size run order split", "A2": "Yellow: style, size, units to order", "A3": "Leftovers go to the largest remainders"}
    save(D_1210 % (4, "split-order-quantity-across-sizes-by-last-season-sales-whole-units-add-up-largest-remainder-int-countifs-excel-google-sheets") + "size-run-order-split-template.png",
         render(compact_copy(src, "Order split", 29, "sro", labels=labels), "Order split", hide_cols="KLS", name="sro"))


def heroes_2026_12_10_05():
    src = T_1210 + "tidy-tabs-snow-plowing-seasonal-vs-per-push.xlsx"
    labels = {"A9": "Yellow cells are inputs"}
    save(D_1210 % (5, "snow-plowing-seasonal-contract-vs-per-push-price-past-winters-winter-season-across-new-year-depth-tier-sumifs-index-match-excel-google-sheets") + "snow-plowing-seasonal-vs-per-push-template.png",
         render(compact_copy(src, "Compare", 24, "spp", labels=labels), "Compare", name="spp"))


T_1211 = "templates/"
D_1211 = "images/2026-12-11-team-0%d-%s/"


def heroes_2026_12_11_01():
    src = T_1211 + "tidy-tabs-knitting-increase-evenly.xlsx"
    labels = {"A1": "Increase or decrease evenly", "A2": "Yellow: piece, stitches, change (+ inc, - dec)"}
    save(D_1211 % (1, "knitting-increase-or-decrease-evenly-across-a-row-or-round-stitch-instructions-for-every-size-int-mod-excel-google-sheets") + "knitting-increase-evenly-template.png",
         render(compact_copy(src, "Rows", 9, "kie", hide_rows=[3], labels=labels), "Rows", hide_cols="FK", name="kie"))


def heroes_2026_12_11_02():
    src = T_1211 + "tidy-tabs-bar-liquor-inventory-by-weight.xlsx"
    save(D_1211 % (2, "bar-liquor-inventory-by-weight-open-bottle-ounces-left-usage-vs-pos-pours-variance-excel-google-sheets") + "bar-liquor-inventory-by-weight-template.png",
         render(compact_copy(src, "Count", 11, "bli", hide_rows=[1, 2, 3]), "Count", hide_cols="BCDEOPQRS", name="bli"))


def heroes_2026_12_11_03():
    src = T_1211 + "tidy-tabs-pledge-tracker.xlsx"
    labels = {"C1": "Yellow: usually today", "C2": "Yellow: first day", "C3": "Yellow: last day"}
    save(D_1211 % (3, "church-pledge-tracker-expected-to-date-by-weekly-monthly-quarterly-installments-behind-ahead-sumifs-excel-google-sheets") + "church-pledge-tracker-template.png",
         render(compact_copy(src, "Pledges", 15, "cpt", hide_rows=[4], labels=labels), "Pledges", hide_cols="EFMN", widths={"G": 13}, name="cpt"))


def heroes_2026_12_11_04():
    src = T_1211 + "tidy-tabs-bid-leveling.xlsx"
    labels = {"A3": "Yellow: Inc, Exc, a priced add, or blank"}
    save(D_1211 % (4, "subcontractor-bid-leveling-plug-excluded-scope-items-compare-leveled-totals-lowest-bid-sumproduct-index-match-excel-google-sheets") + "subcontractor-bid-leveling-template.png",
         render(compact_copy(src, "Bids", 48, "sbl", hide_rows=range(12, 37), labels=labels), "Bids", hide_cols="FGH", widths={"E": 18}, name="sbl"))


def heroes_2026_12_11_05():
    src = T_1211 + "tidy-tabs-merch-settlement.xlsx"
    save(D_1211 % (5, "band-merch-settlement-count-in-count-out-comps-venue-cut-soft-goods-music-cash-and-card-over-short-sumif-excel-google-sheets") + "band-merch-settlement-template.png",
         render(compact_copy(src, "Night", 25, "bms", clear=["C%d" % i for i in range(1, 8)]), "Night", hide_cols="MN", name="bms"))


T_1212 = "templates/"
D_1212 = "images/2026-12-12-team-0%d-%s/"


def heroes_2026_12_12_01():
    src = T_1212 + "tidy-tabs-booth-rent-vs-commission.xlsx"
    labels = {"A2": "Yellow: one row per week you worked"}
    save(D_1212 % (1, "booth-rent-vs-commission-stylist-weekly-take-break-even-supplies-card-fees-retail-margin-weeks-off-excel-google-sheets") + "booth-rent-vs-commission-template.png",
         render(compact_copy(src, "Weeks", 22, "brc", labels=labels), "Weeks", hide_cols="HI", name="brc"))


def heroes_2026_12_12_02():
    src = T_1212 + "tidy-tabs-gig-driver-earnings-per-hour.xlsx"
    labels = {"A1": "Summary: net per hour by app and time block", "A2": "All gray. A shift counts in its start block."}
    save(D_1212 % (2, "gig-driver-net-earnings-per-hour-by-app-and-time-block-cost-per-mile-shifts-past-midnight-mod-sumifs-excel-google-sheets") + "gig-driver-earnings-per-hour-template.png",
         render(compact_copy(src, "Summary", 26, "gde", labels=labels), "Summary", name="gde"))


def heroes_2026_12_12_03():
    src = T_1212 + "tidy-tabs-membership-freeze-tracker.xlsx"
    labels = {"C1": "Yellow: today or the date you check", "C2": "Yellow", "C3": "Yellow: your gym's policy"}
    save(D_1212 % (3, "membership-freeze-days-end-date-open-freeze-status-active-frozen-expired-edate-sumifs-excel-google-sheets") + "membership-freeze-tracker-template.png",
         render(compact_copy(src, "Members", 12, "mft", labels=labels), "Members", hide_cols="JK", name="mft"))


def heroes_2026_12_12_04():
    src = T_1212 + "tidy-tabs-csa-pickup-schedule.xlsx"
    labels = {"A2": "All gray. Half shares: odd pickup # = A, even = B"}
    save(D_1212 % (4, "csa-pickup-schedule-every-other-week-half-shares-skip-closed-week-boxes-to-pack-countifs-isodd-excel-google-sheets") + "csa-pickup-schedule-template.png",
         render(compact_copy(src, "Weeks", 26, "csa", labels=labels), "Weeks", hide_cols="I", name="csa"))


def heroes_2026_12_12_05():
    src = T_1212 + "tidy-tabs-maple-sap-to-syrup.xlsx"
    labels = {"C1": "Yellow: taps this season", "A2": "Yellow: sugar % as a plain number (2.0 for 2.0%)"}
    save(D_1212 % (5, "maple-sap-to-syrup-rule-of-86-gallons-per-boil-sugar-percent-jar-count-excel-google-sheets") + "maple-sap-to-syrup-template.png",
         render(compact_copy(src, "Boils", 16, "mss", labels=labels), "Boils", hide_cols="IJ", name="mss"))


T_1213 = "templates/"
D_1213 = "images/2026-12-13-team-0%d-%s/"


def heroes_2026_12_13_01():
    src = T_1213 + "tidy-tabs-job-stage-days.xlsx"
    labels = {"C1": "Yellow: today or the date you check", "C2": "Yellow: the done stage"}
    log = compact_copy(src, "Log", 28, "jsd-log", labels={"A2": "Yellow: one row each time a job moves"})
    save(D_1213 % (1, "job-status-log-days-in-each-stage-next-step-same-job-key-index-match-slowest-stage-jobs-in-stage-now-averageifs-excel-google-sheets") + "job-stage-days-template.png",
         render(compact_copy(src, "Stages", 19, "jsd", hide_rows=range(10, 15), labels=labels), "Stages", name="jsd"),
         render(log, "Log", hide_cols="DEI", name="jsd-log"))


def heroes_2026_12_13_02():
    src = T_1213 + "tidy-tabs-open-to-buy-plan.xlsx"
    labels = {"C1": "Yellow", "C2": "Yellow: count at retail", "C3": "Yellow"}
    save(D_1213 % (2, "retail-open-to-buy-plan-by-month-planned-sales-markdowns-end-of-month-stock-minus-on-order-at-retail-and-cost-sumifs-eomonth-excel-google-sheets") + "open-to-buy-plan-template.png",
         render(compact_copy(src, "Plan", 16, "otb", hide_rows=[12], labels=labels), "Plan", hide_cols="KL", name="otb"))


def heroes_2026_12_13_03():
    src = T_1213 + "tidy-tabs-laundromat-collections.xlsx"
    labels = {"A1": "Collections: one row per machine per pickup", "A2": "Yellow: date, machine, reading, test counts, cash"}
    save(D_1213 % (3, "laundromat-machine-counter-readings-cycles-with-meter-rollover-expected-cash-vs-collected-over-short-by-machine-mod-maxifs-excel-google-sheets") + "laundromat-collections-template.png",
         render(compact_copy(src, "Collections", 20, "lmc", labels=labels), "Collections", hide_cols="FIMN", name="lmc"))


def heroes_2026_12_13_04():
    src = T_1213 + "tidy-tabs-prime-time-court-rental.xlsx"
    labels = {"A2": "Yellow: customer, date, start, end, court"}
    save(D_1213 % (4, "court-rental-split-booking-hours-into-prime-time-and-non-prime-weekday-and-weekend-windows-monthly-customer-invoice-min-max-sumifs-excel-google-sheets") + "court-rental-prime-time-template.png",
         render(compact_copy(src, "Bookings", 16, "pcr", labels=labels), "Bookings", hide_cols="L", name="pcr"))


def heroes_2026_12_13_05():
    src = T_1213 + "tidy-tabs-project-cost-forecast.xlsx"
    labels = {"D1": "Yellow", "D2": "Yellow: day you updated spent and % done"}
    save(D_1213 % (5, "project-budget-forecast-final-cost-from-percent-complete-earned-value-estimate-at-completion-by-cost-line-over-under-budget-excel-google-sheets") + "project-cost-forecast-template.png",
         render(compact_copy(src, "Lines", 12, "pcf", labels=labels), "Lines", hide_cols="I", name="pcf"))


T_1214 = "templates/"
D_1214 = "images/2026-12-14-team-0%d-%s/"


def heroes_2026_12_14_01():
    src = T_1214 + "tidy-tabs-cleaning-bid-calculator.xlsx"
    labels = {"C1": "Yellow", "C2": "Yellow", "C3": "Yellow", "C4": "Yellow", "C5": "Yellow", "C6": "Yellow", "C7": "Yellow"}
    save(D_1214 % (1, "commercial-cleaning-bid-from-production-rates-square-feet-per-hour-by-area-type-visits-per-week-monthly-price-with-profit-margin-roundup-excel-google-sheets") + "cleaning-bid-calculator-template.png",
         render(compact_copy(src, "Bid", 56, "cbc", hide_rows=list(range(18, 41)) + [42, 55], labels=labels), "Bid", hide_cols="J", name="cbc"))


def heroes_2026_12_14_02():
    src = T_1214 + "tidy-tabs-cycle-count-schedule.xlsx"
    weeks = compact_copy(src, "Weeks", 62, "ccs-weeks", hide_rows=list(range(19, 57)) + [57],
                         labels={"A1": "Weeks: items to count each week", "A2": "Weeks 1-14 of 52 shown"})
    sheet = compact_copy(src, "Count Sheet", 9, "ccs-sheet")
    save(D_1214 % (2, "inventory-cycle-count-schedule-by-abc-class-spread-items-evenly-across-52-weeks-weekly-count-sheet-mod-countifs-excel-google-sheets") + "cycle-count-schedule-template.png",
         render(weeks, "Weeks", name="ccs-weeks"),
         render(sheet, "Count Sheet", hide_cols="G", widths={"C": 22}, name="ccs-sheet"))


def heroes_2026_12_14_03():
    src = T_1214 + "tidy-tabs-dog-walk-hours-overlap.xlsx"
    walks = compact_copy(src, "Walks", 15, "dwh-walks", hide_rows=[1, 2, 3])
    days = compact_copy(src, "Days", 68, "dwh-days", hide_rows=[1, 2, 3] + list(range(9, 57)) + list(range(60, 68)))
    save(D_1214 % (3, "total-hours-without-double-counting-overlapping-time-entries-dog-walker-group-walks-covered-until-maxifs-excel-google-sheets") + "dog-walk-hours-overlap-template.png",
         render(walks, "Walks", hide_cols="BFGHJN", name="dwh-walks"),
         render(days, "Days", hide_cols="FGJKL", name="dwh-days"))


def heroes_2026_12_14_04():
    src = T_1214 + "tidy-tabs-oee-shift-log.xlsx"
    labels = {"C1": "Yellow: shifts dated from this day...", "C2": "Yellow: ...to this day"}
    save(D_1214 % (4, "oee-overall-equipment-effectiveness-from-shift-log-availability-performance-quality-by-machine-from-totals-sumifs-excel-google-sheets") + "oee-by-machine-summary-template.png",
         render(compact_copy(src, "Summary", 21, "oee", hide_rows=list(range(7, 16)) + [17], labels=labels), "Summary", hide_cols="DEN", widths={"A": 37}, name="oee"))


def heroes_2026_12_14_05():
    src = T_1214 + "tidy-tabs-silver-jewelry-repricing.xlsx"
    labels = {"A1": "Silver price list: which pieces to reprice at today's spot"}
    save(D_1214 % (5, "reprice-sterling-silver-jewelry-when-spot-price-changes-pennyweight-troy-ounce-metal-cost-change-roundup-excel-google-sheets") + "silver-jewelry-repricing-template.png",
         render(compact_copy(src, "Pieces", 14, "sjr", labels=labels), "Pieces", hide_cols="LM", name="sjr"))


T_1215 = "templates/"
D_1215 = "images/2026-12-15-team-0%d-%s/"


def heroes_2026_12_15_01():
    src = T_1215 + "tidy-tabs-self-storage-occupancy-report.xlsx"
    save(D_1215 % (1, "self-storage-occupancy-report-unit-area-and-economic-occupancy-by-unit-size-vacancy-loss-and-rent-below-street-rate-countifs-sumifs-excel-google-sheets") + "self-storage-occupancy-report-template.png",
         render(compact_copy(src, "Report", 26, "sso", hide_rows=range(11, 16)), "Report", hide_cols="CIKLNOQRU", widths={"A": 24}, name="sso"))


def heroes_2026_12_15_02():
    src = T_1215 + "tidy-tabs-delivery-route-nearest-stop.xlsx"
    grid = [c.column_letter for c in load_workbook(src)["Route"][4][7:]]
    save(D_1215 % (2, "delivery-route-nearest-next-stop-order-from-latitude-longitude-distance-grid-straight-line-miles-vs-typed-order-min-match-countif-excel-google-sheets") + "delivery-route-nearest-stop-template.png",
         render(compact_copy(src, "Route", 37, "drn", hide_rows=range(19, 33)), "Route", hide_cols=["G"] + grid, name="drn"))


def heroes_2026_12_15_03():
    src = T_1215 + "tidy-tabs-same-store-sales-growth.xlsx"
    save(D_1215 % (3, "same-store-sales-growth-comparable-locations-only-open-12-full-months-new-and-closed-stores-left-out-edate-eomonth-sumifs-excel-google-sheets") + "same-store-sales-growth-template.png",
         render(compact_copy(src, "Summary", 27, "ssg", hide_rows=[17], clear=["F1", "F2", "F3"]), "Summary", hide_cols="JK", name="ssg"))


def heroes_2026_12_15_04():
    src = T_1215 + "tidy-tabs-bom-cost-rollup.xlsx"
    labels = {"C1": "Yellow: your own number", "A3": "Level 0 = bought, 1-3 = made from lower levels"}
    save(D_1215 % (4, "multi-level-bill-of-materials-cost-rollup-parts-subassemblies-finished-products-level-columns-no-circular-reference-shop-rate-margin-sumifs-excel-google-sheets") + "bom-cost-rollup-template.png",
         render(compact_copy(src, "Items", 20, "bom", labels=labels), "Items", hide_cols="DOPQ", name="bom"))


def heroes_2026_12_15_05():
    src = T_1215 + "tidy-tabs-booklet-page-order.xlsx"
    labels = {"A3": "Sheets per signature", "A11": "Page order"}
    save(D_1215 % (5, "saddle-stitch-booklet-page-order-which-pages-print-on-each-sheet-front-and-back-blank-pages-before-back-cover-signatures-roundup-match-excel-google-sheets") + "booklet-page-order-template.png",
         render(compact_copy(src, "Booklet", 18, "bpo", labels=labels), "Booklet", hide_cols="CDEFGHIP", widths={"A": 26, "B": 17}, name="bpo"))


def main():
    if "--only-2026-12-15" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_15_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-15-0") for a in sys.argv) or f"--only-2026-12-15-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-14" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_14_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-14-0") for a in sys.argv) or f"--only-2026-12-14-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-13" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_13_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-13-0") for a in sys.argv) or f"--only-2026-12-13-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-12" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_12_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-12-0") for a in sys.argv) or f"--only-2026-12-12-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-11" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_11_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-11-0") for a in sys.argv) or f"--only-2026-12-11-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-10" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_10_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-10-0") for a in sys.argv) or f"--only-2026-12-10-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-09" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_09_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-09-0") for a in sys.argv) or f"--only-2026-12-09-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-08" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_08_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-08-0") for a in sys.argv) or f"--only-2026-12-08-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-07" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_07_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-07-0") for a in sys.argv) or f"--only-2026-12-07-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-06" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_06_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-06-0") for a in sys.argv) or f"--only-2026-12-06-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-05" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_05_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-05-0") for a in sys.argv) or f"--only-2026-12-05-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-04" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_04_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-04-0") for a in sys.argv) or f"--only-2026-12-04-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-02" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_02_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-02-0") for a in sys.argv) or f"--only-2026-12-02-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-12-01" in sys.argv:
        for n in "123456789":
            fn = globals().get(f"heroes_2026_12_01_0{n}")
            if fn and (not any(a.startswith("--only-2026-12-01-0") for a in sys.argv) or f"--only-2026-12-01-0{n}" in sys.argv):
                fn()
        return
    if "--only-2026-11-30" in sys.argv:
        for n in "1234":
            if not any(a.startswith("--only-2026-11-30-0") for a in sys.argv) or f"--only-2026-11-30-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_30_0{n}"]()
        return
    if "--only-2026-11-29" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-29-0") for a in sys.argv) or f"--only-2026-11-29-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_29_0{n}"]()
        return
    if "--only-2026-11-28" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-28-0") for a in sys.argv) or f"--only-2026-11-28-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_28_0{n}"]()
        return
    if "--only-2026-11-26" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-26-0") for a in sys.argv) or f"--only-2026-11-26-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_26_0{n}"]()
        return
    if "--only-2026-11-25" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-25-0") for a in sys.argv) or f"--only-2026-11-25-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_25_0{n}"]()
        return
    if "--only-2026-11-24" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-24-0") for a in sys.argv) or f"--only-2026-11-24-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_24_0{n}"]()
        return
    if "--only-2026-11-23" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-23-0") for a in sys.argv) or f"--only-2026-11-23-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_23_0{n}"]()
        return
    if "--only-2026-11-22" in sys.argv:
        heroes_2026_11_22()
        return
    if "--only-2026-11-21" in sys.argv:
        heroes_2026_11_21()
        return
    if "--only-2026-11-20" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-20-0") for a in sys.argv) or f"--only-2026-11-20-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_20_0{n}"]()
        return
    if "--only-2026-11-17" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-17-0") for a in sys.argv) or f"--only-2026-11-17-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_17_0{n}"]()
        return
    if "--only-2026-11-16" in sys.argv:
        for n in "12345":
            if not any(a.startswith("--only-2026-11-16-0") for a in sys.argv) or f"--only-2026-11-16-0{n}" in sys.argv:
                globals()[f"heroes_2026_11_16_0{n}"]()
        return
    if "--only-2026-11-15" in sys.argv:
        heroes_2026_11_15()
        return
    if "--only-2026-11-14" in sys.argv:
        heroes_2026_11_14()
        return
    if "--only-2026-11-13" in sys.argv:
        heroes_2026_11_13()
        return
    if "--only-2026-11-12" in sys.argv:
        heroes_2026_11_12()
        return
    if "--only-2026-11-11" in sys.argv:
        heroes_2026_11_11()
        return
    if "--only-2026-11-10" in sys.argv:
        heroes_2026_11_10()
        return
    if "--only-2026-11-09" in sys.argv:
        heroes_2026_11_09()
        return
    if "--only-2026-11-08" in sys.argv:
        heroes_2026_11_08()
        return
    if "--only-2026-11-07" in sys.argv:
        heroes_2026_11_07()
        return
    if "--only-2026-11-06" in sys.argv:
        heroes_2026_11_06()
        return
    if "--only-2026-11-05" in sys.argv:
        heroes_2026_11_05()
        return
    if "--only-2026-11-04" in sys.argv:
        heroes_2026_11_04()
        return
    if "--only-2026-11-03" in sys.argv:
        heroes_2026_11_03()
        return
    if "--only-2026-11-02" in sys.argv:
        heroes_2026_11_02()
        return
    if "--only-2026-11-01" in sys.argv:
        heroes_2026_11_01()
        return
    if "--only-2026-10-31" in sys.argv:
        for fn in (heroes_2026_10_31_01, heroes_2026_10_31_02, heroes_2026_10_31_03,
                   heroes_2026_10_31_04, heroes_2026_10_31_05):
            fn()
        return
    if "--only-2026-10-30" in sys.argv:
        heroes_2026_10_30()
        return
    if "--only-2026-10-29" in sys.argv:
        heroes_2026_10_29()
        return
    if "--only-2026-10-28" in sys.argv:
        heroes_2026_10_28()
        return
    if "--only-2026-10-26" in sys.argv:
        heroes_2026_10_26()
        return
    if "--only-2026-10-25" in sys.argv:
        heroes_2026_10_25()
        return
    if "--only-2026-10-24" in sys.argv:
        heroes_2026_10_24()
        return
    if "--only-2026-10-23" in sys.argv:
        heroes_2026_10_23()
        return
    if "--only-2026-10-22" in sys.argv:
        heroes_2026_10_22()
        return
    if "--only-2026-10-21" in sys.argv:
        heroes_2026_10_21()
        return
    if "--only-2026-10-20" in sys.argv:
        heroes_2026_10_20()
        return
    heroes_2026_10_19()
    if "--new" in sys.argv:
        return
    heroes_2026_10_18()
    if "--new" in sys.argv:
        return
    heroes_2026_10_17()
    heroes_2026_10_16()
    heroes_2026_10_15()
    heroes_2026_10_14()
    heroes_2026_10_13()
    heroes_2026_10_12()
    heroes_2026_10_11()
    return
    # older heroes (rebuilding rewrites their PNGs; the early return above skips them)
    t = "templates/"
    save("images/2026-09-25-a-split-city-state-zip-excel-google-sheets/split-city-state-zip-template.png",
         render(t + "tidy-tabs-split-city-state-zip.xlsx", "Split", name="split"))
    save("images/2026-09-28-a-keep-leading-zeros-zip-codes-excel/zip-codes-leading-zeros-fixed.png",
         render(t + "tidy-tabs-zip-codes-leading-zeros.xlsx", "Broken (numbers)", name="zip"))
    save("images/2026-09-30-a-freelance-project-tracker-google-sheets/freelance-project-tracker-template.png",
         render(t + "tidy-tabs-freelance-project-tracker.xlsx", "Projects", hide_cols="CFGHIKLM", name="proj"))
    save("images/2026-10-01-a-craft-inventory-tracker-google-sheets/craft-inventory-tracker-template.png",
         render(t + "tidy-tabs-craft-inventory-tracker.xlsx", "Items", hide_cols="CDEFGHLNO", name="items"))
    save("images/2026-09-29-team-01-dependent-dropdown-list-excel-google-sheets/dependent-dropdown-lists-tab.png",
         render(t + "tidy-tabs-dependent-dropdown-list.xlsx", "Lists", name="dropdown"))
    save("images/2026-09-29-team-02-client-contact-list-template-google-sheets/client-contact-list-template.png",
         render(t + "tidy-tabs-client-contact-list.xlsx", "Clients", hide_cols="G", name="clients"))
    save("images/2026-09-29-team-03-packing-slip-template-google-sheets/packing-slip-template.png",
         render(t + "tidy-tabs-packing-slip-template.xlsx", "Packing slip", name="packing"))
    save("images/2026-09-29-team-04-running-balance-column-excel-google-sheets/running-balance-cash-log-template.png",
         render(t + "tidy-tabs-running-balance-cash-log.xlsx", "Cash log", name="cashlog"))
    save("images/2026-09-29-team-05-highlight-duplicate-values-excel-google-sheets/highlight-duplicate-emails-template.png",
         render(t + "tidy-tabs-highlight-duplicates-sample.xlsx", "Orders", name="dupes"))
    # 2026-09-30 team posts
    d = "images/2026-09-30-team-0%d-%s/"
    save(d % (1, "receivables-aging-report-excel-google-sheets") + "receivables-aging-report-template.png",
         render(t + "tidy-tabs-receivables-aging-report.xlsx", "Aging", name="aging"))
    save(d % (2, "time-to-decimal-hours-excel-google-sheets") + "time-to-decimal-hours-template.png",
         render(t + "tidy-tabs-time-to-decimal-hours.xlsx", "Shifts", hide_cols="AGI", name="shifts"))
    save(d % (3, "markup-vs-margin-calculator-excel-google-sheets") + "markup-vs-margin-calculator-template.png",
         render(t + "tidy-tabs-markup-vs-margin-calculator.xlsx", "Pricing", hide_cols="EI", name="pricing"))
    save(d % (4, "business-days-ship-by-date-excel-google-sheets") + "business-days-ship-by-date-template.png",
         render(t + "tidy-tabs-business-days-ship-by-date.xlsx", "Orders", hide_cols="BF", name="orders"))
    save(d % (5, "vlookup-price-list-excel-google-sheets") + "vlookup-price-list-template.png",
         render(t + "tidy-tabs-vlookup-price-list.xlsx", "Order lines", hide_cols="FG", name="orderlines"))
    # 2026-10-02 team posts
    d = "images/2026-10-02-team-0%d-%s/"
    save(d % (1, "break-even-calculator-excel-google-sheets") + "break-even-calculator-template.png",
         render(t + "tidy-tabs-break-even-calculator.xlsx", "Break-even", name="breakeven"))
    save(d % (2, "subscription-renewal-tracker-excel-google-sheets") + "subscription-renewal-tracker-template.png",
         render(t + "tidy-tabs-subscription-renewal-tracker.xlsx", "Subscriptions", hide_cols="CDHIJK", name="subs"))
    save(d % (3, "budget-vs-actual-variance-excel-google-sheets") + "budget-vs-actual-variance-template.png",
         render(t + "tidy-tabs-budget-vs-actual.xlsx", "Budget vs actual", hide_cols="GHI", name="budget"))
    save(d % (4, "farmers-market-sales-log-excel-google-sheets") + "farmers-market-sales-log-template.png",
         render(t + "tidy-tabs-farmers-market-sales-log.xlsx", "Sales", name="market"))
    save(d % (5, "clean-customer-list-trim-proper-excel-google-sheets") + "clean-customer-list-trim-proper-template.png",
         render(t + "tidy-tabs-clean-customer-list.xlsx", "Clean names", hide_cols="DE", name="clean"))
    # Print post: the real 6-page default printout next to the real 1-page result.
    d = "images/2026-09-29-a-print-excel-one-page-us-letter/"
    save(d + "print-excel-one-page-before-after.png",
         Image.open(d + "before-six-pages-libreoffice.png").convert("RGB"),
         Image.open(d + "after-one-page-libreoffice.png").convert("RGB"))


def heroes_2026_10_31_02():
    t = "templates/"
    d = "images/2026-10-31-team-02-consignment-payout-by-shop-sumifs-excel-google-sheets/"
    save(d + "consignment-payouts-by-shop-template.png",
         render(compact_copy(t + "tidy-tabs-consignment-payouts.xlsx", "Shops", 15, "consignpay",
                             hide_rows=[1, 2, 3, 12, 13, 14], clear=["A1"]),
                "Shops", hide_cols="IJKL", name="consignpay"))


def heroes_2026_10_31_01():
    t = "templates/"
    d = "images/2026-10-31-team-0%d-%s/"
    save(d % (1, "track-custom-order-deposits-balance-due-sumif-excel-google-sheets") + "custom-order-deposits-balance-due-template.png",
         render(compact_copy(t + "tidy-tabs-custom-order-deposits.xlsx", "Orders", 16, "orderdeposits", hide_rows=[1], clear=["A1"],
                             labels={"K5": "Total balance due", "K2": "Orders listed", "K8": "Payments to fix", "K9": "Order # listed twice",
                                     "K10": "Orders with a bad total", "K11": "Check"}),
                "Orders", hide_cols="CIJ", name="orderdeposits"))


def heroes_2026_10_31_03():
    t = "templates/"
    d = "images/2026-10-31-team-03-look-up-value-to-the-left-index-match-excel-google-sheets/"
    save(d + "lookup-to-the-left-index-match-template.png",
         render(compact_copy(t + "tidy-tabs-lookup-to-the-left.xlsx", "Lookup", 20, "lookupleft",
                             hide_rows=[1, 2, 3], labels={"I9": "Duplicate SKUs in Products", "I10": "Check"}),
                "Lookup", hide_cols="DGH", widths={"C": 18}, name="lookupleft"))


def heroes_2026_10_31_05():
    t = "templates/"
    d = "images/2026-10-31-team-05-weekly-cash-flow-forecast-lowest-balance-sumifs-excel-google-sheets/"
    save(d + "weekly-cash-flow-forecast-lowest-balance-template.png",
         render(compact_copy(t + "tidy-tabs-weekly-cash-flow.xlsx", "Forecast", 19, "cashflow", clear=["A4"],
                             labels={"I2": "Week the lowest balance begins", "I7": "Check"}),
                "Forecast", name="cashflow"))


def heroes_2026_10_31_04():
    t = "templates/"
    d = "images/2026-10-31-team-04-days-of-stock-left-from-recent-sales-sumifs-excel-google-sheets/"
    save(d + "days-of-stock-left-template.png",
         render(compact_copy(t + "tidy-tabs-days-of-stock-left.xlsx", "Products", 16, "stockleft",
                             hide_rows=[1, 2, 3], clear=["A1"], labels={"J15": "Check"}),
                "Products", hide_cols="IJK", name="stockleft"))


if __name__ == "__main__":
    main()
