# Sales Performance and Profitability Analysis


## Table of Contents
1. [Project Title](#Sales-Performance-and-Profitability-Analysis)
2. [Project Overview](#project-overview)
3. [Business Objectives](#business-objectives)
4. [Business Questions](#business-questions)
5. [Dataset Description](#dataset-description)
6. [DAX Measures Used](#dax-measures-used)
7. [Tools Used](#tools-used)
8. [Data Cleaning Process](#data-cleaning-process)
9. [KPIs](#kpis)
10. [Visualizations Created](#visualizations-created)
11. [Key Findings](#key-findings)
12. [Business Insights](#business-insights)
13. [Recommendations](#recommendations)
14. [Skills Demonstrated](#skills-demonstrated)
15. [Conclusion](#conclusion)
16. [Author](#author)

---

## Project Overview
This project analyzes sales transactions for electronics, home appliances and furniture across four regions and four cities in Nigeria. Using Excel Tables, PivotTables and PivotCharts, I calculated the core KPIs and built an interactive dashboard with Region and Category slicers to show how products, sales reps, cities and months are performing.

## Business Objectives
- Calculate and track the core KPIs: Revenue, COGS, Profit and Customers.
- Identify the most profitable product.
- Identify the top-performing sales rep by revenue.
- Understand cost distribution (COGS) across cities.
- Spot the worst-performing month by customer activity.

## Business Questions
1. Which product generates the highest profit?
2. Which sales rep brings in the most revenue?
3. Which city has the highest cost of goods sold (COGS)?
4. Which month is the worst performing in terms of customers?
5. Which product category and region contribute the most to revenue?

## Dataset Description
Source: `Excel_Sales_Analysis_Dataset.xlsx` (one table, **2,098 rows and 16 columns**, covering January to May 2025).

| Column | Description |
|---|---|
| Date, Month | Transaction date and month name |
| Region, City | Sales location (4 regions, 4 cities) |
| Customer Type, Channel | Corporate or Retail; Store or Online |
| Product, Category | 10 products in 3 categories |
| Unit Price, Cost Price, Quantity | Pricing and units sold |
| Revenue, COGS, Profit | Calculated financial columns |
| Total Customer, Sales Rep | Customer count and the salesperson (6 reps) |

## DAX Measures Used
This project was built in Excel with table formulas and PivotTables, so no DAX was needed. The calculations are below, with the equivalent DAX for Power BI.

| Metric | Excel Table Formula | Equivalent DAX |
|---|---|---|
| Revenue | `=[@Quantity]*[@[Unit Price]]` | `Total Revenue = SUMX(Sales, Sales[Quantity] * Sales[Unit Price])` |
| Cost Price | `=[@[Unit Price]]-[@[Unit Price]]*0.2` | `Cost Price = Sales[Unit Price] * 0.8` |
| COGS | `=[@Quantity]*[@[Cost Price]]` | `Total COGS = SUMX(Sales, Sales[Quantity] * Sales[Cost Price])` |
| Profit | `=[@Revenue]-[@COGS]` | `Total Profit = [Total Revenue] - [Total COGS]` |
| Total Customers | `=COUNTA(Table_1[Customer Type])` | `Total Customers = COUNTROWS(Sales)` |
| Month | `=TEXT([@Date],"mmm")` | `Month = FORMAT(Sales[Date], "mmm")` |

## Tools Used
- **Microsoft Excel**: Tables, calculated columns, PivotTables, PivotCharts and Slicers
- **GitHub**: documentation and version control

## Data Cleaning Process
Every column was checked for problems.

| Check | Result | Action |
|---|---|---|
| Missing values | None found in any column | None needed |
| Duplicate rows | None found | None needed |
| Text consistency (Region, City, Product, Category, Channel, Sales Rep) | Clean, no spelling or spacing variations | None needed |
| Date column | Dates stored as text (`YYYY-MM-DD`) | Converted to Date type |
| Calculated columns | Revenue, COGS, Profit and Month recomputed and verified | Totals match the dashboard |
| Total Customer column | Formula range shrinks row by row (`COUNTA(D2:D2099)`, `D3:D2100`, ...) | Used a full-column count (2,098) for the KPI instead |

**Note:** The dataset has no customer ID, so "Total Customers" counts customer records (transactions), not unique people.

## KPIs

| Total Revenue | Total COGS | Total Profit | Total Customers |
|:---:|:---:|:---:|:---:|
| **₦2,328,370,000** | **₦1,862,696,000** | **₦465,674,000** | **2,098** |

Profit margin: **20%** (COGS is 80% of unit price).

## Visualizations Created
- **KPI cards**: Revenue, Profit, COGS and Customers
- **Bar chart**: Top 10 Products by Profit
- **Column chart**: Total Sales Rep by Revenue
- **Column chart**: Top 4 Cities by COGS
- **Line chart**: Monthly Customers
- **Slicers**: Region and Category

## Key Findings
Answers to the business questions:

1. **Most profitable product: Laptop A13**, with ₦105.3M profit (about 23% of total). Sofa Classic (₦69.2M) and Desktop PC D21 (₦68.6M) follow. Blender B10 is the lowest at ₦6.9M.
2. **Top sales rep: Peter**, with ₦434.8M revenue, followed by Musa (₦397.7M) and David (₦378.7M). Grace is lowest at ₦367.8M.
3. **Highest COGS city: Lagos**, at ₦493.8M, followed by Kano (₦486.8M), Port Harcourt (₦458.8M) and Abuja (₦423.3M).
4. **Worst performing month: May**, with only 18 customers, against April (536), March (525), January (520) and February (499). The dataset only includes May 1st, so **February is the weakest full month**.
5. **Top category and region: Electronics** brings in ₦1.32B (57% of revenue), and **East** leads the regions at ₦643.2M.

## Business Insights
- High-priced products drive profit. Laptop A13 sells at ₦420,000 per unit and earns more than twice the profit of any product outside the top three.
- Electronics is the backbone of the business, while Furniture contributes the least (₦436.7M).
- Lagos has the highest COGS because it also has the highest revenue (₦617.3M), so its cost is driven by sales volume.
- Sales rep performance is fairly close. Peter leads Grace by about ₦67M.
- Stores account for 53% of revenue and Corporate customers for 51%, so the business is balanced across channels and customer types.
- Every product has the same 20% margin, so profit depends on sales volume and price level.

## Recommendations
1. **Prioritize high-value products** (Laptop A13, Sofa Classic, Desktop PC D21) in stock and promotions.
2. **Review low performers** such as Blender B10 and Microwave M20, using bundles or price adjustments.
3. **Reward and replicate Peter's approach** through coaching and training for lower-ranked reps.
4. **Strengthen weaker areas**: South, North and Abuja, with regional campaigns.
5. **Run a February promotion** to lift the weakest full month.
6. **Review pricing and supplier costs** to improve the flat 20% margin.

## Skills Demonstrated
- Data cleaning and validation in Excel
- Calculated columns and Excel formulas
- PivotTables and PivotCharts
- Slicers and interactive dashboard design
- KPI tracking and data storytelling
- Business insight generation and recommendations 
- Documentation (GitHub README)

## Conclusion
The business generated **₦2.33B in revenue and ₦465.7M in profit** at a 20% margin. Laptop A13 is the top product, Peter is the top sales rep, Lagos carries the highest costs, and Electronics drives most of the revenue. Focusing on high-value products, supporting weaker reps and regions, and boosting February sales offers the clearest path to growth.

## Author
**Udeme**
Data Analyst 
[LinkedIn](www.linkedin.com/in/udeme-jackson-0a0887144) | [GitHub](https://github.com/udeme054/Sales-Performance-and-Profitability-Analysis.git) | [Email](udemejackson2016@gmail.com)

# Project Gallery
![Alt text](https://github.com/udeme054/Sales-Performance-and-Profitability-Analysis/blob/b0440ca13178b6ad328f21913114786480f9e426/Sales%20performance%20Dashboard.png)
