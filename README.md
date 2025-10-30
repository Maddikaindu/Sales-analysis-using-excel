### 📊 Sales Analysis and Dashboard in Excel

### 📘 Overview

This project is a Sales Data Analysis Dashboard created using Microsoft Excel.
It focuses on data cleaning, analysis, and visualization to generate business insights such as sales performance, order status, product demand, and country-wise distribution.

The dashboard uses Excel formulas, pivot tables, and slicers to dynamically explore key sales trends.


---

### 🧩 Dataset Description

The dataset contains fields such as:

Order Number

Quantity Ordered

Price Each

Sales

Order Date

Product Name

MSRP (Manufacturer Suggested Retail Price)

Status

Country

Deal Size



---

### 🧹 Data Cleaning

Steps performed:

Removed duplicate entries using Remove Duplicates feature.

Checked for missing values and corrected inconsistencies.

Standardized data formats (dates, numeric fields).

Cleaned column names for better readability.



---

### 📈 Data Analysis

🔹 Basic Statistics

Average Sales using =AVERAGE(Sales_Range)

Sum of Sales using =SUM(Sales_Range)

Count of Sales using =COUNT(Sales_Range)


🔹 Product Insights

Found unique product types using =UNIQUE(Product_Range)

Counted number of unique products using =COUNTA(UNIQUE(Product_Range))

Calculated Average MSRP (Manufacturer Suggested Retail Price) using =AVERAGE(MSRP_Range)


🔹 Country-Based Analysis

Found unique countries using =UNIQUE(Country_Range)

Calculated Total Sales per Country using =SUMIF(Country_Range, Country, Sales_Range)

Counted Number of Orders per Country using =COUNTIF(Country_Range, Country)


🔹 Price Analysis

Average Total Price: =ROUND(AVERAGE(TotalPrice_Range),2)

Maximum Total Price: =MAX(TotalPrice_Range)

Minimum Total Price: =MIN(TotalPrice_Range)

Sum of Total Price: =SUM(TotalPrice_Range)

Standard Deviation: =STDEV(TotalPrice_Range)


🔹 Order Status Analysis

Found unique statuses: On Hold, Shipped, Disputed

Used =COUNTIF(Status_Range, "Shipped"), etc., to count each status.

Disputed → orders currently under review due to complaints or errors.


🔹 Quantity Overview

Average Quantity Ordered: =AVERAGE(Quantity_Range)

Orders with Quantity > 35: used =COUNTIF(Quantity_Range, ">35")

Max Quantity Ordered: =MAX(Quantity_Range)

Min Quantity Ordered: =MIN(Quantity_Range)


🔹 Lookup Operations

Used INDEX and LOOKUP functions to retrieve data dynamically:

=INDEX(Sales_Range, MATCH(ProductName, Product_Range, 0))



---

### 📊 Pivot Tables and Visualizations

🔹 Pivot Tables Created For:

Product and their total sales

Order status and their count

Country and total sales

Country-wise total and average quantity

Country and deal size distribution


🔹 Charts Used:

Chart Type	Purpose

📊 Bar Chart	Show sum of sales per product
📈 Line Chart	Display monthly or numerical sales trends
🥧 Pie Chart	Show order status distribution
📊 Horizontal Bar Chart	Compare product count or quantity vs max quantity


🔹 Dynamic Dashboard:

Added Slicers linked to pivot tables and charts.

Slicers allow real-time filtering of data by Country, Product, or Status.

Created interactive visualizations where charts update automatically when slicers change.



---

### 🧠 Key Insights

Identified top-selling products.

Found countries contributing the highest sales.

Analyzed order statuses and dispute trends.

Observed variations in product pricing and sales performance.

Used Excel functions and pivot tools for meaningful visual summaries.



---

### 🧩 Skills Used

Data Cleaning

Excel Formulas (SUMIF, COUNTIF, AVERAGE, STDEV, INDEX, LOOKUP)

Pivot Tables and Charts

Slicers and Dynamic Dashboards

Data Visualization

Business Insights and Reporting
