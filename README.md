# Swiggy Sales Analysis using Microsoft Excel

[Download the Excel workbook](./Swiggy_sales_analysis.xlsx) · [View the full-size dashboard](./swiggy_sales_dashboard.png)

## Project Overview

This independent portfolio project explores **197,430 food sales records** from January through August 2025. The Excel dashboard lets users compare sales across time periods, cities, restaurants and food types.

Vegetarian items accounted for **63.81% of recorded sales**, even though the average non-vegetarian item price was higher. The difference in record counts helps explain why.

## Dashboard Preview

![Excel dashboard showing five KPIs, monthly and weekday sales, a regional map, city and restaurant rankings, food types and a quarterly summary](./swiggy_sales_dashboard.png)

## Problem Statement

A sales total alone cannot show whether a segment leads because it has more records or because its items cost more. How do these factors vary across food types and restaurants, and how do sales patterns change over time and by location?

## Business Objectives

- Compare monthly, weekday and quarterly sales across the available dates.
- Identify the leading cities and restaurant names by sales.
- Examine the relationship between sales, record counts and average prices.
- Compare ratings and sales within selected categories and regions.

## Dataset Description

| Attribute | Coverage |
| --- | --- |
| Records | 197,430, excluding the header |
| Columns | 14, including three derived date fields |
| Period | 1 January to 31 August 2025, covering 243 calendar days |
| Geography | 28 cities across 28 distinct values in the State field |
| Restaurant names | 993 distinct names |
| Currency | Indian rupees (INR) |

| Field group | Columns |
| --- | --- |
| Time | `Order Date`, `Month`, `Day`, `Quarter` |
| Geography | `State`, `City`, `Location` |
| Restaurant and menu | `Restaurant Name`, `Category`, `Dish Name`, `Food Type` |
| Measures | `Price (INR)`, `Rating`, `Rating Count` |

Each record lists a dish and a price. The dataset has no order ID or quantity field. The dashboard treats each row as one order and sums prices to estimate sales. Unique orders and basket values cannot be verified from these fields.

## Tools and Technologies Used

Microsoft Excel for data preparation, PivotTables, charts and interactive slicers.

## Data Cleaning and Preparation

The **Swiggy Data** worksheet stores the records in the `Swiggy_Data` Excel table. Three formulas derive reporting fields from `Order Date`.

| Field | Excel calculation | Example |
| --- | --- | --- |
| Month | `=TEXT([@[Order Date]],"MMM")` | Jan |
| Day | `=TEXT([@[Order Date]],"DDD")` | Wed |
| Quarter | `="Q"&ROUNDUP(MONTH([@[Order Date]])/3,0)` | Q1 |

The formulas use structured references to the current row. A check across all 14 columns found 27 repeated rows beyond their first occurrence. The reported totals include them because identical entries may represent separate purchases.

## Data Analysis and Methodology

The **Analyze** worksheet contains eight PivotTables. One calculates the five headline metrics. The other seven group sales by month, weekday, quarter, state, city, restaurant name and food type. The quarterly summary also reports average rating and record count.

The **Dashboard** worksheet links its KPI cards to `Analyze!A4:E4`. The restaurant, state and quarterly summaries use `OFFSET` and `COUNTA` to size their supporting ranges.

The analysis below uses the unfiltered data. Sales shares divide each segment's sales by total sales. Average prices divide segment sales by the number of records in that segment.

## Key Performance Indicators (KPIs)

| Dashboard metric | Definition and calculation | Unfiltered value |
| --- | --- | ---: |
| Total Sales | Sum of `Price (INR)` across all records | ₹5,30,12,505.77 |
| Total Orders | Count of nonblank `State` entries, used as a record count | 1,97,430 |
| Average price per record | Average of `Price (INR)`, representing price per record | ₹268.51 |
| Avg Rating | Arithmetic mean of `Rating`, with equal weight per row | 4.34 |
| Rating Count | Sum of the values in `Rating Count` | 55,91,574 |

The preview labels the average price card “Avg Orders.” The dashboard rounds total sales to the nearest rupee. Rating Count does not establish how many distinct people submitted ratings.

## Dashboard Features and Visualizations

| View | What it shows |
| --- | --- |
| Monthly and weekday line charts | Sales by month and totals for each day of the week |
| Regional map | Sales by state or territory |
| Top 5 cities bar chart | The five cities with the highest sales |
| Top 10 restaurants treemap | Relative sales by restaurant name |
| Food type doughnut chart | Vegetarian and non-vegetarian sales |
| Quarterly table | Sales, average rating and record count by quarter |

Four slicers support filtering by **Month**, **Food Type**, **State** and **Category**. All four update the KPI cards. The monthly chart ignores Month, the food type chart ignores Food Type, and the regional map ignores State and Category.

## Key Business Insights

- **Food type.** Vegetarian items generated ₹3,38,28,244.75 from 1,40,604 records. Their average price was ₹240.59, compared with ₹337.60 for the 56,826 non-vegetarian records.
- **Restaurants.** KFC led sales at ₹42,46,951.70 despite having fewer records than McDonald's (12,961 versus 13,530). KFC's average price was ₹327.67 compared with ₹247.09 for McDonald's.
- **Geography.** Bengaluru contributed 10.29% of sales (₹54,56,798.41). Each state or territory in the dataset represents only one city, so the map cannot establish sales across an entire state.
- **Monthly totals.** January had the highest sales and February the lowest. Dividing each total by calendar days reverses their ranking. February averaged ₹2,23,897 per day versus ₹2,20,167 in January.
- **Quarterly comparison.** Q2 sales exceeded Q1 by 1.19%. Q3 covers July and August only, so its total cannot establish a full-quarter decline.

**Suggested follow-up.** Compare sales per calendar day across all months before using monthly totals to plan staffing. This would account for differences in month length.

## Repository Structure

| File | Purpose |
| --- | --- |
| [README.md](./README.md) | Project overview, methodology and findings |
| [Swiggy_sales_analysis.xlsx](./Swiggy_sales_analysis.xlsx) | Source data, PivotTables and interactive dashboard |
| [swiggy_sales_dashboard.png](./swiggy_sales_dashboard.png) | Static dashboard preview |

## How to Download and Use the Interactive Excel Dashboard

1. Open the [Excel workbook](./Swiggy_sales_analysis.xlsx) on GitHub and select **Download raw file**.
2. Open the downloaded workbook in Microsoft Excel and select the **Dashboard** worksheet.
3. Select **Veg** in the **Food Type** slicer and compare the sales and average price cards with the unfiltered values.
4. Open **Analyze** to inspect the PivotTables or **Swiggy Data** to review the underlying records.
5. Use **Clear Filter** on each active slicer to restore the full dataset.

## Skills Demonstrated

- Preparing date fields with structured Excel formulas
- Summarizing sales, counts and averages with PivotTables
- Designing an interactive dashboard with slicers and linked visualizations
- Interpreting sales alongside record volume, average price and period coverage

## Conclusion

Record volume explains the vegetarian segment's sales lead, while higher average prices help explain KFC's lead over McDonald's. The January and February comparison also shows why the choice between monthly totals and daily averages matters when interpreting performance.

## Acknowledgment

This independent learning project was developed with guidance from a YouTube Excel dashboard tutorial. It is unaffiliated with Swiggy. The findings describe only the records in this workbook.
