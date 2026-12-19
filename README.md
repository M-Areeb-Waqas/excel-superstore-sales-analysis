# Superstore Sales Analysis (Excel)

A small Excel project built on the Superstore sales dataset from Kaggle (about 10k order lines, 2014-2017). I wanted to practise cleaning a messy-ish file, using formulas, pivot tables and building a dashboard in one workbook.

## Files

- `sales_analysis.xlsx` - the workbook
- `data/original_dataset.csv` - the data as downloaded
- `data/cleaned_dataset.csv` - the data after cleaning, with the extra columns
- `data_source.md` - where the data comes from

## Sheets

- **Raw Data** - the original file, untouched (dates are still text here).
- **Cleaned Data** - cleaned table (`tblSales`) plus extra formula columns.
- **Pivot Analysis** - 5 pivot tables (category, year, sub-category, region, segment), each with a pivot chart.
- **Dashboard** - KPI cards, 6 charts and four dropdown filters (Year, Region, Category, Segment).

## Cleaning

- Converted the order and ship dates from text to real dates
- Trimmed extra spaces in the text columns (16 product names had leading/trailing spaces, some had double spaces inside)
- Postal codes had lost their leading zeros, so I made them 5-character text
- Removed 1 duplicate order line (rows 3406 and 3407 are identical apart from Row ID), so the cleaned data has 9,993 rows
- Sorted by order date and order ID
- No missing values and no ship dates before order dates

## Formulas

Extra columns on Cleaned Data use `YEAR`, `MONTH`, `ROUNDUP`, `IFERROR` and `IF` (order year/month/quarter, days to ship, profit margin, profit/loss, discount band, and a flag for the first line of each order).

The dashboard uses `SUMIFS`, `COUNTIFS`, `IFERROR`, `DATE`, `TEXT` and `XLOOKUP`. The filter cells feed a few helper cells (right of the dashboard), and the KPIs and chart tables all read from those.

## Notes

- Pivot tables refresh when the file is opened. If Excel asks about refreshing or enabling editing, allow it.
- The pivot tables use the Cleaned Data range, so use Data > Refresh All if you change that data.
- `XLOOKUP` needs Excel 2021 or Microsoft 365.
- The chart data tables sit to the right of the dashboard (column P onwards).
