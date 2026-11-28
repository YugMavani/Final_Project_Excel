# Sales Data Intelligence Dashboard

An Excel-based analytics project that turns 250 retail transactions into an interactive dashboard, pivot-table summaries, and a set of analytical formula demonstrations.

**File:** `fainal_project_1.xlsx` | **Tool:** Microsoft Excel (365 / 2021+) | **Period covered:** 11 Apr 2024 – 11 Apr 2025

---

## Table of Contents

1. [Overview](#overview)
2. [Key Results](#key-results)
3. [Workbook Structure](#workbook-structure)
4. [Dataset Description](#dataset-description)
5. [Features and Techniques](#features-and-techniques)
6. [How to Use](#how-to-use)
7. [Requirements](#requirements)
8. [Data Quality Notes](#data-quality-notes)
9. [Known Limitations](#known-limitations)
10. [Possible Improvements](#possible-improvements)

---

## Overview

This project analyses a transactional sales dataset covering 50 customers, 10 products, 3 product categories, 5 regions, and 4 payment methods. It answers questions such as:

- How much revenue is generated, and where does it come from (region, category, product, customer segment)?
- Which products and categories drive the business?
- How has revenue changed over time?
- Who are the highest-value customers?
- What would revenue look like under different pricing scenarios?

## Key Results

| Metric | Value |
|---|---|
| Total revenue | **229,192.47** |
| Total transactions | **250** |
| Total units sold | **753** |
| Unique customers | **51** (see [Data Quality Notes](#data-quality-notes)) |
| Average order value | **916.77** |

**Highlights from the pivot tables**

- **Category:** Electronics generates 171,756 (about 75% of revenue), followed by Furniture (49,098) and Appliances (8,339).
- **Products:** Laptop (67,499) and Smartphone (67,199) together account for roughly 59% of revenue. Blender, Coffee Maker, and Headphones contribute the least.
- **Region:** East leads with 59,288; South is lowest with 36,399.
- **Customer segment:** Premium customers contribute the most revenue (84,657), ahead of Standard (82,358) and Basic (62,178).
- **Year:** 2024 shows 160,445 across 178 transactions; 2025 shows 68,748 across 72 transactions (partial year, data ends 11 Apr 2025).
- **Payment method:** Credit Card leads (61,448), followed by PayPal (58,198), Cash (57,428), and Debit Card (52,118).

## Workbook Structure

| Sheet | Purpose |
|---|---|
| **Dashbooard** | Executive dashboard with five KPI cards, four charts, and interactive slicers (Region, Year, Customer Name, Category). |
| **Raw Data** | Source data stored as an Excel Table (`Table1`): 250 rows, one per transaction. |
| **Pivot Tables** | Five pivot tables that feed the dashboard charts: Revenue by Region, Revenue by Category, Customer Segment, Monthly/Yearly Revenue, and Product Performance. |
| **Analysis** | Formula showcase and statistical analysis (details below). |

## Dataset Description

The `Raw Data` sheet contains the following columns:

| Column | Description |
|---|---|
| `Transaction_ID` | Unique transaction identifier (TRX0001 – TRX0250) |
| `Date` | Transaction date |
| `Customer_ID` / `Customer_Name` | Customer identifier and full name |
| `Product_ID` / `Product_Name` | Product identifier and name (10 products) |
| `Category` | Electronics, Furniture, or Appliances |
| `Quantity` | Units purchased (1–5 per order) |
| `Unit_Price` | Price per unit |
| `Payment_Method` | Cash, Credit Card, Debit Card, or PayPal |
| `Region` | Central, East, North, South, or West |
| `Customer_Segment` | Basic, Standard, or Premium |
| `Customer_Since` | Date the customer joined |
| `Total_Amount` | Order value (`Quantity × Unit_Price`) |

## Features and Techniques

### Dashboard
- KPI cards driven by live formulas (`SUM`, `COUNTA`, `AVERAGE`, `UNIQUE`).
- Four charts linked to pivot tables: revenue by region (3D pie), transactions by year (3D surface), product performance (3D column), and category performance (3D column).
- Slicers for Region, Year, Customer Name, and Category to filter the dashboard interactively.

### Pivot Tables
- Summaries by region, category, customer segment, year, and product.
- Measures include revenue, transaction count, quantity, and average order value.

### Analysis Sheet

| Section | Techniques |
|---|---|
| Date and time functions | `TODAY`, `NOW`, `DATEDIF`, `EOMONTH` |
| Timestamp | Self-referencing `NOW` formula with iterative calculation |
| Dynamic filtering | `FILTER` with a region selector (supports "All") |
| Customer value summary | `COUNTIF` and `SUMIF` for orders, units, and revenue per customer |
| List comparison | `IF` + `COUNTIF` to find matching names between two lists |
| Text functions | `UPPER`, `LEFT`, `MID`, `FIND` to build customer initials |
| What-if analysis | Scenario table (Conservative 0.9×, Base 1.0×, Growth 1.1×, Aggressive 1.2×) for Scenario Manager and Goal Seek |
| Linear regression | Regression of revenue against date, with summary output and ANOVA |

## How to Use

1. Open `fainal_project_1.xlsx` in Excel 365 or Excel 2021 or later.
2. Go to the **Dashbooard** sheet to view KPIs and charts.
3. Use the slicers to filter by region, year, customer, or category.
4. In the **Analysis** sheet, change the region in cell `B16` (for example `East`, or `All`) to update the `FILTER` output.
5. To add new transactions, append rows to the table on **Raw Data**, then use **Data → Refresh All** to update the pivot tables and charts.

## Requirements

- **Microsoft Excel 365 or Excel 2021+** (the workbook uses the dynamic-array functions `UNIQUE` and `FILTER`).
- **Iterative calculation** must be enabled (File → Options → Formulas) for the timestamp formula on the Analysis sheet.
- Older Excel versions and some other spreadsheet apps may show errors for `UNIQUE` and `FILTER`.

## Data Quality Notes

- **Customer count:** The dashboard shows 51 unique customers, but `Customer_ID` contains only 50 distinct values. The `UNIQUE` range (`C2:C1000`) includes blank cells, so the blank is counted as one extra entry. Wrapping the formula with `FILTER` to exclude blanks, or limiting the range to `C2:C251`, gives the correct figure of 50.
- **Empty column:** `Column1` in the Raw Data table is empty (an artifact of the table) and can be deleted.
- **No duplicates or mismatches:** All 250 `Transaction_ID` values are unique, and `Total_Amount` equals `Quantity × Unit_Price` on every row.

## Known Limitations

- **Partial year:** 2025 covers only about three months, so year-over-year comparisons are not like-for-like.
- **Regression:** The revenue-vs-date model has an R² of about 0.0003 (p ≈ 0.78), meaning date has no meaningful linear relationship with order value. It should be read as a demonstration of the technique, not a forecast.
- **Per-customer region:** The same customer appears under different regions and segments in different transactions, so region and segment reflect the transaction rather than a fixed customer attribute.
- **Sheet name:** The dashboard sheet is named "Dashbooard" (typo); renaming it to "Dashboard" is safe because no formulas reference it.

## Possible Improvements

- Add a time-series line chart of monthly revenue with a trend line.
- Replace 3D charts with 2D equivalents for easier reading.
- Add profit or cost data to analyse margins, not just revenue.
- Add a customer lifetime-value or repeat-purchase analysis using `Customer_Since`.
- Move the dashboard into Power BI or Tableau for sharing beyond Excel.

---

*Prepared as a final project for data analysis with Excel.*
