<div align="center">

# Amazon vs Flipkart
## Comparative E-Commerce Performance Analytics

**Student Capstone Project | Business Analytics | Data Analyst Portfolio**

**Prepared by: Uday Garg**

[![Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)](#-excel-analysis)
[![MySQL](https://img.shields.io/badge/MySQL-4479A1?style=for-the-badge&logo=mysql&logoColor=white)](#-mysql-analysis)
[![Python](https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white)](#-python-analysis)
[![Jupyter](https://img.shields.io/badge/Jupyter_Notebook-F37626?style=for-the-badge&logo=jupyter&logoColor=white)](#-python-analysis)
[![Power BI](https://img.shields.io/badge/Power_BI-F2C811?style=for-the-badge&logo=powerbi&logoColor=black)](#-power-bi-dashboard)

*A multi-tool analytics case study comparing two simulated e-commerce platforms across orders, order value, products, customers, payments, reviews and delivery operations.*

</div>

---

## Table of Contents

- [1. Project Overview](#1-project-overview)
- [2. Business Problem](#2-business-problem)
- [3. Project Objectives](#3-project-objectives)
- [4. Tools and Technologies](#4-tools-and-technologies)
- [5. Dataset Overview](#5-dataset-overview)
- [6. End-to-End Workflow](#6-end-to-end-workflow)
- [7. Analysis by Tool](#7-analysis-by-tool)
  - [Excel Analysis](#excel-analysis)
  - [Python Analysis](#python-analysis)
  - [MySQL Analysis](#mysql-analysis)
  - [Power BI Dashboard](#power-bi-dashboard)
- [8. Business Questions](#8-business-questions)
- [9. Key Findings](#9-key-findings)
- [10. Business Recommendations](#10-business-recommendations)
- [11. Data Quality and Limitations](#11-data-quality-and-limitations)
- [12. Repository Structure](#12-repository-structure)
- [13. How to Run the Project](#13-how-to-run-the-project)
- [14. Skills Demonstrated](#14-skills-demonstrated)
- [15. Conclusion](#15-conclusion)
- [16. Source Acknowledgement](#16-source-acknowledgement)

---

## 1. Project Overview

This project conducts a comparative business analysis of two simulated e-commerce platforms: **Amazon** and **Flipkart**. It brings together structured data relating to customers, products, categories, orders, order items, payments and reviews, then analyses the information using four commonly used data-analytics applications.

The project follows an end-to-end workflow:

1. Review the source workbooks and understand the data structure in **Microsoft Excel**.
2. Load, inspect, clean, standardise and combine the platform datasets in **Python using Jupyter Notebook**.
3. Store and analyse the prepared data in **MySQL**, answering business questions with SQL.
4. Present the results through an interactive, multi-page **Power BI** report.
5. Consolidate key metrics, comparisons and methodology in an **Excel analysis workbook**.

The objective is not simply to create charts. It is to use data to identify performance patterns, surface data-quality concerns and develop practical recommendations that an e-commerce business team could investigate.

> **Dataset disclosure:** The Amazon and Flipkart data supplied with this project are simulated educational data. They are not proprietary transaction records, nor are the results verified measures of the actual companies. All findings in this README refer only to the supplied simulated dataset.

## 2. Business Problem

E-commerce businesses need a consistent view of sales, customer behaviour and operational performance to understand what is working and where improvement may be required. When data is stored across multiple tables, it can be difficult to compare platforms, identify customer patterns or connect operational indicators with order outcomes.

This case study addresses the following business problem:

**How do the two simulated platforms compare across order value, product categories, customer behaviour, payment preferences, customer reviews and delivery operations—and which areas should business teams investigate for improvement?**

The analysis is organised around five business areas:

- **Sales performance:** order volume, recorded order value, average order value and monthly patterns.
- **Product performance:** category contribution and leading revenue-generating categories.
- **Customer behaviour:** customer distribution, repeat purchasing and estimated customer lifetime value metrics.
- **Customer experience:** review ratings and the relationship between delivery experience and ratings.
- **Operations:** order status, cancellations, delivery timing and payment-method completeness.

## 3. Project Objectives

1. Understand the structure and relationships within the two source datasets.
2. Prepare a consistent, platform-tagged dataset for comparative analysis.
3. Compare order volume and recorded order value across Amazon and Flipkart.
4. Identify leading product categories and examine category-level contribution.
5. Analyse customer distribution, repeat purchasing and customer value indicators.
6. Examine payment preferences, review ratings and order-status patterns.
7. Investigate delivery timing, delayed orders and cancellations.
8. Build SQL queries and interactive Power BI reports to communicate the results.
9. Present evidence-based findings, data limitations and practical business recommendations.

## 4. Tools and Technologies

| Tool | Role in this project | Key work performed |
|---|---|---|
| **Microsoft Excel** | Source-data review and business reporting | Inspect source workbooks; review structured data; present summary metrics, comparisons, trends and charts in the final analysis workbook. |
| **Python** | Data preparation and exploratory analysis | Use Pandas and NumPy to load worksheets, inspect data, handle data-quality issues, standardise records and create combined datasets. |
| **Jupyter Notebook** | Python development environment | Execute the analysis in an organised, reproducible notebook with code, outputs and explanations. |
| **MySQL Workbench / MySQL** | Relational storage and SQL analysis | Store the combined tables and answer business questions using joins, aggregations, CTEs and window functions. |
| **Power BI Desktop** | Interactive reporting | Build a three-page dashboard with business KPIs, charts, filters and cross-filtering. |

## 5. Dataset Overview

### 5.1 Source workbooks

The project contains two Excel workbooks:

- `Amazon_Sales_DB.xlsx`
- `Flipkart_Sales_DB.xlsx`

Each workbook contains seven related worksheets.

| Table / worksheet | Amazon rows | Flipkart rows | Description |
|---|---:|---:|---|
| Customers | 12,000 | 12,000 | Customer identifiers and profile/location attributes. |
| Products | 2,500 | 2,500 | Product master records. |
| Categories | 500 | 500 | Product category records. |
| Orders | 18,000 | 18,000 | Order dates, status, customer references, ETA and order totals. |
| Order Items | 25,000 | 25,000 | Products and quantities associated with orders. |
| Payments | 18,000 | 18,000 | Payment records and payment methods. |
| Reviews | 5,958 | 5,986 | Ratings and review-related records. |

### 5.2 Combined datasets

The `Merged_Ecomm_Data` folder contains seven CSV files created for combined analysis:

- `Combined_Orders.csv`
- `Combined_Order_Items.csv`
- `Combined_Customers.csv`
- `Combined_Products.csv`
- `Combined_Categories.csv`
- `Combined_Payments.csv`
- `Combined_Reviews.csv`

The combined data contains **36,000 order rows**, **50,000 order-item rows** and **11,944 review rows**. A platform identifier distinguishes records originating from Amazon and Flipkart.

The order records in the supplied files cover **26 July 2024 to 26 July 2026**.

### 5.3 Data model concept

The data is organised around orders and related customer, product, category, payment and review tables. Order items connect orders with products, while product records connect to categories. The platform field supports side-by-side comparison.

## 6. End-to-End Workflow

```mermaid
flowchart TD
    A[Amazon source Excel workbook] --> C[Python: inspect and prepare data]
    B[Flipkart source Excel workbook] --> C
    C --> D[Seven combined CSV datasets]
    D --> E[MySQL database: a_vs_f]
    E --> F[SQL business analysis]
    E --> G[Power BI data connection]
    F --> H[Business findings and validation]
    G --> H
    A --> I[Excel analysis workbook]
    B --> I
    H --> J[Recommendations and presentation]
    I --> J
```

The work is separated into stages so that the source data remains available, the preparation process can be reviewed, and the final reporting layer uses the prepared data.

## 7. Analysis by Tool

### Excel Analysis

The project uses Excel in two ways:

1. **Source-data review:** the original Amazon and Flipkart workbooks contain seven worksheets each and are used to understand the source tables and fields.
2. **Final analysis workbook:** `Amazon_Flipkart_Excel_Analysis.xlsx` consolidates the main comparisons and summary metrics into the following worksheets:

| Worksheet | Purpose |
|---|---|
| Executive Summary | High-level KPI snapshot and monthly recorded order-value trend. |
| Platform Comparison | Side-by-side Amazon and Flipkart metrics. |
| Monthly Trends | Monthly order counts, recorded order value and month-over-month comparisons. |
| Category Analysis | Leading categories and their contribution to item sales value. |
| Customers & Payments | Repeat-customer metrics, review ratings and payment-method distribution. |
| Operations & Data Quality | Order-status patterns and key data-quality checks. |
| Methodology & Notes | Metric definitions, assumptions, disclosures and limitations. |
| Source Inventory | Worksheet-level source-data inventory. |

The workbook includes formula-driven calculations, formatted summary tables and charts. It should be interpreted alongside the methodology and data-quality notes rather than as an independently audited financial report.

### Python Analysis

The Jupyter Notebook uses **Pandas** and **NumPy** to prepare the source data. The workflow includes:

- Importing the Amazon and Flipkart Excel workbooks.
- Reading the seven worksheets from each workbook.
- Reviewing data dimensions, columns, data types and missing values.
- Checking and handling duplicate and incomplete records.
- Standardising the platform datasets and retaining a platform identifier.
- Combining corresponding tables from both platforms.
- Exporting the prepared data as CSV files.
- Optionally uploading the prepared tables to the local MySQL database.

The notebook is designed to be run in Jupyter. File paths and local database settings may need to be adjusted for another computer. Database passwords should be entered locally and must not be committed to GitHub.

### MySQL Analysis

The combined tables are stored in the local MySQL schema **`a_vs_f`**. The SQL analysis contains 14 business questions and demonstrates relational querying techniques, including:

- `SELECT`, filtering and sorting.
- Aggregations with `GROUP BY` and `HAVING`.
- Joins across customers, orders, products, categories, payments and reviews.
- Common Table Expressions (CTEs).
- Window functions such as `ROW_NUMBER()` and `LAG()`.
- Monthly trend and growth calculations.
- Customer and product segmentation.

The SQL analysis is intended to convert the prepared data into business-relevant answers. Query outputs should be re-run and checked against the local database before quoting them in a presentation.

### Power BI Dashboard

The Power BI report contains three report pages:

#### 1. Executive Sales Overview

Provides an overall view of recorded order value, order volume, average order value, customer metrics, sales trends, platform contribution and leading products.

#### 2. Logistics & Operations

Focuses on order status, delivery performance, late or delayed orders, cancellations and city-level operational patterns.

#### 3. Customer Insights

Highlights customer-value metrics, ratings and reviews, repeat versus one-time purchasing patterns and leading customers.

The report includes filters/cross-filtering for **City, Platform, Year and Month**. The dashboard is connected to the local MySQL database through the MySQL ODBC driver. Connection credentials are environment-specific and are intentionally not included in this repository documentation.

## 8. Business Questions

The project is designed to answer the following 14 questions:

1. How do total order volume and recorded order value compare between Amazon and Flipkart?
2. How are registered customers distributed across cities on each platform?
3. Which payment methods are most frequently used on each platform?
4. Which products have low stock and may require replenishment?
5. What are the recorded order value and average order value for delivered orders?
6. Which three product categories generate the highest item sales value on each platform?
7. What is the average delivery delay for orders delivered later than the estimated date?
8. What recorded order value is associated with cancelled orders?
9. How do product ratings and reviews vary by category?
10. What are the monthly order-value trends and month-over-month growth rates?
11. How do repeat and one-time buyers compare, and what customer lifetime value indicators can be estimated?
12. What relationship is observed between delivery delays and customer ratings?
13. What share of Amazon item/order value is concentrated among the leading products (Pareto analysis)?
14. Which product categories are frequently purchased together?

## 9. Key Findings

The following summary metrics were recalculated from the supplied source workbooks for this project. They describe the simulated dataset only.

### 9.1 Platform-level comparison

| Metric | Amazon | Flipkart |
|---|---:|---:|
| Order rows | 18,000 | 18,000 |
| Sum of recorded order totals | ₹50.87 crore | ₹59.72 crore |
| Average recorded order total per order | ₹28,261 | ₹33,179 |
| Distinct customer IDs in orders | 9,322 | 9,371 |
| Repeat customer IDs | 5,313 | 5,306 |
| Repeat customer rate | 56.99% | 56.62% |
| Cancelled orders | 1,600 | 1,742 |
| Cancellation rate | 8.89% | 9.68% |
| Average review rating | 3.01 / 5 | 3.00 / 5 |
| Review records used for rating | 5,431 | 5,452 |
| Average delivery variance versus ETA | +0.36 days | +0.36 days |

### 9.2 Interpretation

- Flipkart has the higher sum of recorded order totals in the supplied data, while both platforms have the same number of order rows.
- Flipkart's average recorded order total is higher than Amazon's in this dataset.
- The repeat-customer rates are similar across the two platform datasets.
- Flipkart's calculated cancellation rate is higher than Amazon's; cancellation reasons should be investigated before recommending operational changes.
- Average review ratings are close to 3 out of 5 on both platforms, indicating an area for further customer-experience investigation.
- The average delivery variance is approximately 0.36 days later than the recorded ETA for both platforms, based on records with the relevant date fields.

> **Metric definition:** The order-value figures above are calculated as the sum of the source `total_amount` field across the order rows. They are not audited net sales, recognised revenue or profit. Unless a specific analysis filters to delivered orders, the total can include orders in different statuses, including cancelled, pending and unknown-status records. Average order value is calculated using the recorded order total divided by the order-row count.

## 10. Business Recommendations

The following are **recommendations suggested by patterns in the simulated data**, not claims that either company has implemented these actions.

1. **Investigate cancellations:** Compare cancellation rates by platform, city, category, payment method and order status. Identify the main cancellation drivers before proposing process changes.
2. **Review category strategy:** Examine the leading categories and their contribution to item sales value. Use the findings to support category-level assortment, promotion and inventory discussions.
3. **Strengthen customer retention analysis:** Monitor repeat-purchase behaviour and customer-value indicators. Consider targeted retention campaigns for customer groups with lower repeat activity.
4. **Improve customer experience:** Review low ratings and review themes alongside delivery and product categories to identify areas for service or product-quality investigation.
5. **Monitor delivery performance:** Track the difference between actual delivery dates and estimated delivery dates by city and order status. Investigate recurring delays before changing delivery promises.
6. **Improve data completeness:** Review records with missing order status, payment method, city or other important attributes. Better completeness will improve the reliability of future reporting.
7. **Use consistent metric definitions:** Distinguish recorded order value, delivered order value, cancelled order value and profit. Do not use these measures interchangeably.

## 11. Data Quality and Limitations

The following limitations must be considered when interpreting the analysis:

- **Simulated data:** The dataset is for educational analysis and is not verified internal Amazon or Flipkart data.
- **Not a profitability analysis:** Cost of goods, marketing expenditure, commissions, returns costs and other margin inputs are not established by the supplied order totals. Revenue-like order-value measures must not be described as profit.
- **Order-status completeness:** Some order records have blank or unknown status values. These are retained or classified as `Unknown` in the relevant preparation/reporting steps and should be monitored.
- **Payment completeness:** Some payment records have blank or unknown payment-method values. They should not be silently interpreted as a specific payment type.
- **Zero-value order totals:** Zero-value orders are present. Their treatment should be made explicit in order-value and average-order-value calculations.
- **Category comparability:** Category labels differ between the Amazon and Flipkart source datasets. Similar labels should not be treated as equivalent without a documented mapping.
- **Generic subcategory labels:** The source category data contains generic placeholder subcategory labels. Subcategory-level conclusions are therefore not reliable.
- **Customer identity:** Customer identifiers are analysed within each platform's dataset. They are not proof of deduplicated real-world people across the two platforms.
- **Correlation versus causation:** An observed relationship between delivery timing, ratings or other variables does not prove that one caused the other.
- **Time coverage:** The supplied order data covers a defined period and should not be presented as current company performance.

## 12. Repository Structure

The recommended GitHub repository layout is:

```text
Amazon_Flipkart_Business_Analytics/
│
├── Raw Data/
│   ├── Amazon_Sales_DB.xlsx
│   └── Flipkart_Sales_DB.xlsx
│
├── Merged_Ecomm_Data/
│   ├── Combined_Orders.csv
│   ├── Combined_Order_Items.csv
│   ├── Combined_Customers.csv
│   ├── Combined_Products.csv
│   ├── Combined_Categories.csv
│   ├── Combined_Payments.csv
│   └── Combined_Reviews.csv
│
├── Python/
│   └── Amazon_Flipkart_Analytics_Cleaned.ipynb
│
├── SQL/
│   └── Amazon_Flipkart_SQL_Analysis.sql
│
├── Power BI/
│   └── Amazon_Flipkart_Business_Analytics.pbix
│
├── Excel/
│   └── Amazon_Flipkart_Excel_Analysis.xlsx
│
├── images/
│   └── dashboard and workflow screenshots (optional)
│
└── README.md
```

If the files in your local folder still have their original names, either keep those names and update this structure, or rename your own working copies and ensure that notebook paths and Power BI sources are updated accordingly.

## 13. How to Run the Project

### Prerequisites

- Microsoft Excel.
- Python with Anaconda/Jupyter Notebook.
- MySQL Server and MySQL Workbench.
- MySQL Connector/ODBC (64-bit) for the Power BI ODBC connection.
- Microsoft Power BI Desktop.

### Step 1 — Prepare the project files

1. Download or clone the repository.
2. Keep `Raw Data` and `Merged_Ecomm_Data` in the project directory.
3. Confirm that both source Excel workbooks and all seven combined CSV files are present.

### Step 2 — Run the Python notebook

1. Open the notebook in Jupyter Notebook.
2. Check that the paths point to the local `Raw Data` and `Merged_Ecomm_Data` folders.
3. Install the required packages if they are not already available:

   ```bash
   pip install pandas numpy openpyxl sqlalchemy pymysql
   ```

4. Run the notebook from top to bottom so the data-loading and preparation steps execute in order.
5. Configure the optional MySQL upload with your own local database credentials. Do not place passwords in notebook cells that will be shared publicly.

### Step 3 — Prepare MySQL

1. Start the local MySQL Server and open MySQL Workbench.
2. Create or select the project schema:

   ```sql
   CREATE DATABASE IF NOT EXISTS a_vs_f;
   USE a_vs_f;
   ```

3. Upload the seven prepared/combined tables to the schema, either through the notebook's database-upload step or the MySQL Table Data Import Wizard.
4. Open the project SQL script and run the analysis after confirming that all required tables exist.
5. Check the query outputs and verify the metrics used in the report.

### Step 4 — Open Power BI

1. Open the `.pbix` file in Power BI Desktop.
2. Install the 64-bit MySQL ODBC driver if it is not already installed.
3. Configure the data source to use your local MySQL server and the `a_vs_f` schema.
4. Enter your own credentials in Power BI's credential prompt; never store them in the README or publish them to GitHub.
5. Refresh the data and check all three report pages, slicers and visuals.

A DSN-less ODBC connection string may use this general pattern (adjust the driver name to the version installed on your computer):

```text
Driver={MySQL ODBC Unicode Driver};Server=localhost;Port=3306;Database=a_vs_f;
```

This example intentionally excludes username and password.

### Step 5 — Review the Excel workbook

Open `Amazon_Flipkart_Excel_Analysis.xlsx` and review all eight worksheets. Check the summary metrics against the SQL and Power BI outputs before using the figures in a formal presentation.

## 14. Skills Demonstrated

This project provides practical exposure to the following Data Analyst skills:

- Spreadsheet-based data inspection and business reporting.
- Data loading, cleaning and transformation using Python.
- Working with multiple related datasets and consistent platform labels.
- Relational database concepts and MySQL table management.
- SQL joins, aggregations, subqueries, CTEs and window functions.
- Exploratory analysis and business metric interpretation.
- KPI design and interactive dashboard reporting in Power BI.
- Data-quality checks and transparent metric definitions.
- Translating analytical findings into business recommendations.
- Communicating assumptions, limitations and results to a business audience.

## 15. Conclusion

The Amazon vs Flipkart Comparative E-Commerce Performance Analytics project demonstrates an end-to-end business analytics workflow using Excel, Python, MySQL and Power BI. By bringing together order, customer, product, payment, review and operational data, the project creates a structured basis for comparing the two simulated platforms and identifying areas for further investigation.

The central outcome is a repeatable analytical process: prepare data, query it, validate key metrics, communicate patterns and recommend practical next steps. The project also highlights why clear definitions and data-quality checks are essential before business decisions are made.


- **Project prepared by:** Uday Garg
- **Project category:** Student Capstone | Business Analytics | E-Commerce Analytics

---

<div align="center">

**Thank you for viewing this project.**

*Data → Analysis → Insight → Business Action*

</div>
