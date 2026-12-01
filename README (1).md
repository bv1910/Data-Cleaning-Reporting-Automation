# Data Cleaning and Reporting Automation in Excel

An Excel workbook that automatically cleans a messy sales dataset with Power Query and turns it into a self-updating sales report and data quality log. Once it is set up, new raw data can be cleaned and reported with a single **Refresh All**, with no manual editing.

## Dataset

A deliberately messy copy of the **Superstore Sales Dataset** (Kaggle), created to practise data cleaning:

- 9,950 rows, 18 columns, order dates from 2015 to 2018
- 150 duplicate rows
- Missing values in Sales, Region, Ship Mode and Customer Name
- Inconsistent text: mixed case and extra spaces (for example "west", "WEST", " West ")
- Abbreviated categories (for example "Std Class" instead of "Standard Class")
- Sales stored as text with dollar signs and commas (for example "$1,234.50")
- Dates stored as DD/MM/YYYY text

## Tools

- Microsoft Excel
- Power Query (M language) for automated cleaning
- Excel formulas (SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, EXACT) for reporting
- Excel charts
- VBA (optional) for one-click refresh and PDF export

## Workbook Structure

| Sheet | Purpose |
|---|---|
| Report | KPI summary, sales breakdowns and charts, all driven by formulas |
| Data_Quality | Log of each data issue, with counts before and after cleaning and the action taken |
| Clean_Data | Cleaned table loaded by Power Query, plus helper columns |
| Raw_Data | Original messy data, kept for comparison |
| Automation_Steps | Power Query M code, refresh settings and the optional macro |

## Cleaning Steps (Power Query)

1. Removed unneeded columns (Row ID, Country, Postal Code). Row ID made every row unique and hid the duplicates.
2. Removed duplicate rows.
3. Trimmed spaces and removed non-printable characters from the text columns.
4. Standardised capitalisation for Region, Segment, Category and City.
5. Replaced the abbreviated ship modes with their standard names.
6. Filled missing Region, Ship Mode and Customer Name with "Unknown".
7. Removed "$" and "," from Sales and converted it to a number.
8. Removed rows with no Sales value, since they cannot be estimated.
9. Converted Order Date and Ship Date from DD/MM/YYYY text to real dates using the English (UK) locale.
10. Added Order Year, Order Month and Days to Ship columns.

## Data Quality Results

| Check | Raw Data | After Cleaning |
|---|---|---|
| Total rows | 9,950 | 9,760 |
| Duplicate rows | 150 | 0 |
| Missing Sales | 40 | 0 (rows removed) |
| Sales stored as text | 306 | 0 |
| Missing Customer Name | 62 | 0 (filled as "Unknown") |
| Missing Region | 35 | 0 (filled as "Unknown") |
| Missing Ship Mode | 45 | 0 (filled as "Unknown") |
| Inconsistent Region text | 1,478 | 0 |
| Inconsistent Segment text | 997 | 0 |
| Inconsistent Category text | 993 | 0 |
| Ship Mode abbreviations | 793 | 0 |
| Dates stored as text | 9,950 | 0 |

Raw counts include the duplicate rows, and the inconsistent Region count includes blank cells.

## Automated Report

**KPIs:**
- Total sales: $2,254,112
- Orders: 4,911
- Customers: 793
- Average order value: $458.99
- Average days to ship: 4.0

**Breakdowns:**
- Sales, orders and share of sales by Region
- Sales and order lines by Category
- Sales, orders and year-on-year growth by Year
- Orders, sales and average shipping days by Ship Mode
- Sales and customers by Customer Segment
- Monthly sales trend from 2015 to 2018

**Charts:**
- Sales by Region
- Sales Share by Category
- Sales by Year
- Orders by Ship Mode
- Monthly Sales Trend

## Key Insights

- **Region:** the West and East regions generate about 61% of total sales, and the South is the smallest region.
- **Category:** Technology is the top category (37% of sales). Office Supplies has the most order lines but the lowest value per line.
- **Growth:** sales dipped 4.2% in 2016, then grew 30.9% in 2017 and 20.0% in 2018.
- **Shipping:** Standard Class handles about 60% of orders, with an average of 5 days to ship. Same Day orders ship on the order date.
- **Segment:** the Consumer segment brings in about half of total sales.

## How the Automation Works

1. Power Query records every cleaning step once.
2. When a new or updated raw file is saved in place of `superstore_messy.csv`, **Data > Refresh All** re-runs every step automatically.
3. The Report and Data_Quality sheets are built entirely from formulas on the cleaned table, so they update instantly.
4. The query is set to refresh when the workbook opens, and background refresh is turned off so the report always waits for clean data.
5. Optional: the `RefreshAndExportReport` macro refreshes everything and saves the Report sheet as a dated PDF with one click.

### Test performed
New duplicate rows were added to the raw CSV and the workbook was refreshed. The duplicates were removed automatically and the clean row count stayed at 9,760.

## How to Use

1. Download `Data_Cleaning_Reporting_Automation.xlsx` and `superstore_messy.csv` into the same folder.
2. Open the workbook and update the file path in the Power Query source: **Data > Queries & Connections > Clean_Data > Edit > Advanced Editor**.
3. Click **Data > Refresh All**.

## Repository Structure

```
Data-Cleaning-Reporting-Automation/
├── Data_Cleaning_Reporting_Automation.xlsx   # Workbook with query, report and quality log
├── superstore_messy.csv                      # Messy raw data
├── report_screenshot.png                     # Screenshot of the Report sheet
└── README.md
```

## Author

Varshini Balaji
B.Tech Artificial Intelligence and Data Science, Amrita Vishwa Vidyapeetham, Coimbatore
GitHub: [bv1910](https://github.com/bv1910)
