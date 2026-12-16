# Sales Dashboard Pro

![Sales dashboard preview](Code_Generated_Image.png)

An interactive Excel sales dashboard for analyzing 2,050 cleaned orders across cities, products, sales channels, order status, and year.

## Dashboard Features

- Interactive filters for city, category, sales channel, order status, and order year
- KPI cards for total revenue, profit, orders, customers, and average customer rating
- Revenue and profit analysis by city, category, product, and channel
- Monthly revenue trend for 2025–2026
- Customer, order-priority, and delivery-status breakdowns
- 7 charts plus a supporting calculation engine and pivot analysis sheet

## Use the Dashboard

1. Download `Task20_Sales_Dashboard_Pro.xlsx`.
2. Open it in Microsoft Excel on desktop.
3. Go to the `Dashboard` sheet.
4. Choose values from the filter cells or select `All` to remove a filter.
5. The KPI cards and charts update automatically from the cleaned dataset.

The workbook contains these sheets:

| Sheet | Purpose |
| --- | --- |
| `Dashboard` | Interactive dashboard and KPI cards |
| `Analysis_Pivots` | Executive analysis and business questions |
| `Dashboard_Engine` | Filter logic and chart source tables |
| `Clean_Data` | 2,050 validated and cleaned records |
| `Raw_Data` | Original source records |
| `Cleaning_Summary` | Data-cleaning actions and validation results |

## Data Cleaning Summary

The workbook cleaned and validated `2,069` raw records down to `2,050` unique orders.

- Removed duplicate and conflicting `SalesOrderID` records.
- Trimmed text and standardized capitalization across text fields.
- Unified gender, city, region, and country values.
- Standardized 16 product names, 6 categories, payment methods, and order statuses.
- Repaired malformed email addresses and explicitly labeled missing values.
- Converted text numerics and removed currency/percentage formatting artifacts.
- Restored or corrected quantity, discount, and unit-price values.
- Unified dates and removed two invalid shipment/date combinations.
- Added an `OrderYear` helper column.
- Verified zero duplicate sales-order IDs and valid ranges for age, quantity, discount, rating, shipping days, and shipment dates.

## Project Files

- `Task20_Sales_Dashboard_Pro.xlsx` — workbook, cleaned data, analysis, and dashboard
- `Task20_Data_Cleaning_Summary.pdf` — standalone cleaning summary
- `Code_Generated_Image.png` — dashboard preview
- `scripts/validate_workbook.py` — validates the workbook structure and cleaned data

## Validation

Run the built-in workbook check:

```bash
python scripts/validate_workbook.py Task20_Sales_Dashboard_Pro.xlsx
```

The check verifies required sheets, the 33 cleaned columns, 2,050 clean orders, unique sales-order IDs, and key numeric ranges.
