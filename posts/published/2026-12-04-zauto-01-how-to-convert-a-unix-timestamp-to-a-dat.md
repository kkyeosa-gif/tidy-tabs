---
blogger_url: https://tidytabs.blogspot.com/2026/12/how-to-convert-unix-timestamp-to-date.html
title: How to Convert a Unix Timestamp to a Date and Time in Excel and Google Sheets
labels: dates-and-times, formulas
tested_in: Steps from Microsoft/Google help pages; not hands-on tested.
image_prompts: A stack of printed order-export spreadsheet pages showing a column of long number timestamps, next to a desk calendar with a date circled in red marker, labels and numbers blurred.
image_alt: Printed export pages with long timestamp numbers next to a circled desk calendar date
search_description: Convert a Unix timestamp like 1735689600 into a readable date and time in Excel or Google Sheets with one formula, for seconds or milliseconds timestamps.
threads: Got an export full of numbers like 1735689600 instead of real dates? That's a Unix timestamp, seconds since Jan 1 1970.\nOne formula fixes it in Excel or Sheets: timestamp/86400+DATE(1970,1,1), then format the cell as a date.\nIf your numbers are 13 digits, divide by 1000 first (milliseconds, not seconds).
---
Convert a Unix timestamp to a date by dividing it by 86400 and adding the date serial for 01/01/1970, then formatting the result as a date. In Excel or Google Sheets, type `=A2/86400+DATE(1970,1,1)` and format the cell as a date and time.

> Works in: Excel (Windows and Mac) and Google Sheets. Steps come from Microsoft and Google's help pages; nobody on this team has run every version by hand.

![Spreadsheet example with columns Unix Timestamp, Type, Converted Date (UTC)](images/2026-12-04-zauto-01-how-to-convert-a-unix-timestamp-to-a-dat/how-to-convert-a-unix-timestamp-to-a-date-and-time-example.png) *The example from this post laid out in a spreadsheet. Rendered with LibreOffice Calc.*

A Unix timestamp (also called epoch time) is the number of seconds that have passed since 01/01/1970 at midnight UTC. Some exports (analytics tools, payment processors, app logs) use milliseconds instead of seconds, which looks like the same kind of number but with three extra digits.

## Steps

1. Put your timestamps in one column, for example column A starting at A2.
2. In B2, enter the conversion formula for your timestamp type (see below).
3. Copy the formula down column B.
4. Select column B and format it as a date, or date and time.

### In Excel

- For seconds-based timestamps: `=A2/86400+DATE(1970,1,1)`
- For millisecond-based timestamps: `=A2/86400000+DATE(1970,1,1)`
- Select the result cells, press **Ctrl+1** (Windows) or **Cmd+1** (Mac), and under **Number > Date** choose a format that includes both date and time.

### In Google Sheets

- The same formula works: `=A2/86400+DATE(1970,1,1)` for seconds, or divide by 86400000 for milliseconds.
- Select the result column, then use **Format > Number > Date time** to show both the date and time.
- Sheets also has a built-in function for this: `=EPOCHTODATE(A2)` for a seconds timestamp, or `=EPOCHTODATE(A2,2)` for milliseconds. It returns a date value you can format the same way.

Both formulas work because Excel and Sheets store dates as a serial number counting days from a fixed starting point. Dividing seconds by 86400 (seconds in a day) turns the timestamp into a day count, and adding `DATE(1970,1,1)` lines it up with the spreadsheet's own date system.

## Example

Sample data below is fictional.

| Unix Timestamp | Type | Converted Date (UTC) |
|---|---|---|
| 1704067200 | seconds | 01/01/2024 12:00:00 AM |
| 1735689600 | seconds | 01/01/2025 12:00:00 AM |
| 1718064000000 | milliseconds | 06/11/2024 12:00:00 AM |

## Troubleshooting

### The result shows a 5-digit number instead of a date
The formula worked, but the cell is still formatted as a plain number. Select the cell and apply a date or date-time number format.

### Dates land far in the future, like the year 1970 plus thousands of years
Your source data is in milliseconds, not seconds. Divide by 86400000 instead of 86400, or use `EPOCHTODATE(A2,2)` in Sheets.

### The date is off by one day from what you expected
Unix timestamps are in UTC. If your business is not in the UTC time zone, the converted date and time will be the UTC value, not your local time. Add or subtract your time zone offset as a fraction of a day, for example `-5/24` for Eastern Standard Time.

### You get a #VALUE! error
The timestamp was pasted in as text, often with a leading apostrophe from a CSV import. Wrap the reference in `VALUE()`, like `=VALUE(A2)/86400+DATE(1970,1,1)`.

### Negative dates or a #NUM! error
This usually means the cell has text, blanks, or a timestamp that is actually zero or negative (before 1970). Check the source column for stray characters or empty rows before converting.

## Copy-paste setup

Use these headers and formulas in a blank sheet:

| A: Timestamp | B: Converted Date |
|---|---|
| 1704067200 | `=A2/86400+DATE(1970,1,1)` |

For a milliseconds column, use:

```
=A2/86400000+DATE(1970,1,1)
```

After entering the formula, format column B as a date and time in both Excel (**Ctrl+1** on Windows, **Cmd+1** on Mac, then **Number > Date**) and Google Sheets (**Format > Number > Date time**).

Helpful references:
- [Format numbers as dates or times (Excel)](https://support.microsoft.com/en-us/office/format-numbers-as-dates-or-times-418bd3fe-0577-47c8-8caa-b4d30c528309)
- [DATE function (Excel)](https://support.microsoft.com/en-us/office/date-function-e36c0c8c-4104-49da-ab83-82328b832349)
- [Format numbers in a spreadsheet (Google Sheets)](https://support.google.com/docs/answer/3093137)
