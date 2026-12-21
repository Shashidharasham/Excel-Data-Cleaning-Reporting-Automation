# Retail Sales – Data Cleaning & Reporting Automation Using Microsoft Excel

## Project Overview

The Retail Sales Data Cleaning and Reporting Automation project is an end-to-end data analytics solution developed using Microsoft Excel. The project focuses on transforming inconsistent and unstructured retail sales data into a clean, reliable and meaningful dataset through an automated data preprocessing and reporting workflow.

The system automatically identifies duplicate orders, handles missing values, standardizes inconsistent text, validates transaction details and calculates important business performance indicators.

An interactive visual dashboard and automated reporting system provide insights into data quality, sales performance, revenue trends, regional performance and product category contributions.

The entire project is implemented using Excel formulas, structured tables, data validation rules and native Excel charts without requiring macros or external programming tools.

---

## Project Objectives

- Automate repetitive data cleaning and preprocessing activities.
- Identify and exclude duplicate transaction records.
- Handle missing values and inconsistent data formats.
- Validate transaction dates, quantities, prices and discounts.
- Standardize customer, region, product category and payment information.
- Generate accurate and reliable sales reports.
- Develop a professional Excel dashboard for business analysis.
- Reduce manual reporting effort and improve operational efficiency.
- Support data-driven business decision-making.

---

## Tools and Technologies Used

| Tool / Technology | Purpose |
|---|---|
| Microsoft Excel | Data cleaning, analysis and reporting |
| Excel Formulas | Automated data processing and calculations |
| Excel Tables | Structured data management |
| Conditional Logic | Transaction validation and classification |
| Lookup Functions | Data mapping and standardization |
| Excel Charts | Dashboard and visual reporting |
| CSV | Raw dataset storage |
| GitHub | Project documentation and version management |

---

## Dataset Description

The project uses a synthetic retail sales dataset containing transaction information for the year 2026.

The raw dataset intentionally includes missing values, repeated order IDs, inconsistent text formats, numeric values stored as text and invalid transaction details to simulate common real-world data quality challenges.

### Dataset Summary

| Description | Value |
|---|---:|
| Total Raw Records | 635 |
| Original Dataset Columns | 9 |
| Accepted Records | 600 |
| Duplicate Orders Excluded | 25 |
| Invalid Records Rejected | 10 |
| Total Excluded Records | 35 |
| Data Acceptance Rate | 94.49% |
| Missing Optional Values Resolved | 130 |
| Accepted Records with Text Changes | 595 |
| Reporting Year | 2026 |

### Dataset Columns

| Column Name | Description |
|---|---|
| Order ID | Unique identifier assigned to each order |
| Order Date | Date of the sales transaction |
| Customer | Customer name or identifier |
| Region | Geographical sales region |
| Category | Product category |
| Quantity | Number of products purchased |
| Unit Price (INR) | Price per product in Indian rupees |
| Discount (%) | Discount applied to the transaction |
| Payment Method | Customer payment method |

Additional calculated fields such as Gross Sales, Net Revenue and Month are generated during the cleaning and reporting process.

---

## Project Workflow

```text
Raw Sales Dataset
        |
        v
Data Quality Assessment
        |
        v
Data Cleaning and Standardization
        |
        v
Transaction Validation
        |
        v
Duplicate Detection
        |
        v
Accepted Cleaned Dataset
        |
        v
Automated KPI Calculations
        |
        v
Sales and Data Quality Report
        |
        v
Excel Dashboard
        |
        v
Business Insights
```

---

## Data Cleaning and Preprocessing

### 1. Duplicate Detection

Repeated order IDs are identified after standardizing their text format.

The first valid occurrence of an order ID is retained, while subsequent eligible occurrences are classified as duplicates and excluded from revenue calculations.

A total of 25 duplicate orders were excluded.

### 2. Missing Value Treatment

Missing values are handled according to predefined business rules.

| Missing Field | Treatment |
|---|---|
| Customer | Replaced with UNKNOWN |
| Region | Replaced with Unknown |
| Category | Replaced with Unknown |
| Payment Method | Replaced with Unknown |
| Discount | Replaced with 0% |
| Order ID | Record rejected |
| Quantity | Record rejected |
| Unit Price | Record rejected |
| Order Date | Record rejected if missing or invalid |

A total of 130 missing optional field values were resolved across accepted records.

### 3. Text Standardization

Inconsistent capitalization, unnecessary spaces and alternative naming conventions are standardized using Excel text and lookup functions.

Examples:

| Raw Value | Standardized Value |
|---|---|
| north zone | North |
| SOUTH ZONE | South |
| ELEC | Electronics |
| APPAREL | Fashion |
| HOME | Home Appliances |
| GROCERY | Groceries |
| PERSONAL CARE | Beauty |
| U.P.I. | UPI |
| CREDIT CARD | Card |
| NETBANKING | Net Banking |

This process improves consistency and prevents incorrect grouping during analysis.

### 4. Data Type Conversion

Numeric values stored as text are converted into appropriate numerical formats.

Transaction dates are converted into Excel date values, allowing accurate monthly and yearly reporting.

### 5. Data Validation

Each transaction is validated using predefined business rules.

- Order ID must not be empty.
- Transaction dates must fall within the selected reporting year.
- Quantity must be a positive whole number.
- Unit price must be zero or greater.
- Discount percentage must be between 0 and 100.
- Repeated eligible order IDs must be excluded.

### 6. Invalid Record Handling

Invalid records are excluded from the cleaned dataset but retained in the Cleaning Log for auditing and review.

| Exception Reason | Records |
|---|---:|
| Missing Order ID | 2 |
| Invalid Date | 2 |
| Invalid Quantity | 3 |
| Invalid Unit Price | 2 |
| Invalid Discount | 1 |
| **Total Invalid Records** | **10** |

---

## Excel Functions Used

The project uses Excel formulas to automate data processing and reporting.

| Excel Function | Purpose |
|---|---|
| IF | Conditional decision-making |
| IFERROR | Error handling |
| COUNTIF | Duplicate detection and record counting |
| COUNTA | Identification of populated records |
| SUM | Calculation of totals |
| SUMIF / SUMIFS | Conditional aggregation |
| TRIM | Removal of unnecessary spaces |
| UPPER | Text standardization |
| VLOOKUP | Mapping inconsistent values |
| VALUE | Conversion of numeric text |
| INDEX | Retrieval of cleaned records |
| MATCH | Identification of accepted records |
| DATE | Date creation and conversion |
| YEAR | Year extraction |
| MONTH | Month extraction |
| ROUND | Financial calculation precision |
| EXACT | Detection of text changes |
| OR | Validation of multiple conditions |

---

## Automated Business Calculations

### Gross Sales

```text
Gross Sales = Quantity × Unit Price
```

### Net Revenue

```text
Net Revenue = Quantity × Unit Price × (1 − Discount / 100)
```

### Discount Amount

```text
Discount Amount = Gross Sales − Net Revenue
```

### Average Order Value

```text
Average Order Value = Total Net Revenue / Accepted Orders
```

### Data Acceptance Rate

```text
Acceptance Rate = (Accepted Records / Total Input Records) × 100
```

Only accepted transactions contribute to financial calculations.

---

## Excel Workbook Structure

The completed Excel workbook contains seven organized worksheets.

| Worksheet | Description |
|---|---|
| Dashboard | Visual representation of sales and data quality KPIs |
| Report | Automated sales and data quality reports |
| Clean_Data | Formula-generated accepted transaction records |
| Cleaning_Log | Row-level validation, cleaning and exception tracking |
| Raw_Data | Original retail sales transactions |
| Rules | Standardization mappings and validation rules |
| START.HERE | Instructions for operating and updating the workbook |

### Raw_Data

Stores the original retail transaction dataset. Users can replace the existing transaction values with new data without changing the workbook structure.

### Cleaning_Log

Acts as the main data processing layer. It automatically standardizes values, validates transactions, identifies duplicate orders and classifies each record as Accepted, Duplicate or Rejected.

### Clean_Data

Automatically retrieves accepted transactions from the Cleaning Log and generates a compact cleaned dataset containing validated transaction details and calculated financial fields.

### Rules

Contains standardized category names, geographical regions, payment methods, reporting period settings and data validation rules.

### Report

Provides detailed summaries of sales performance, record acceptance, exception reasons, regional revenue, category revenue and monthly revenue.

### Dashboard

Provides a professional visual summary of data quality and retail business performance through KPI cards and Excel charts.

### START.HERE

Contains instructions for updating the raw dataset, recalculating reports and verifying the results.

---

## Dashboard Features

The dashboard contains four primary KPI cards and four analytical charts.

### Key Performance Indicators

- Total Input Records
- Accepted Records
- Excluded Records
- Total Net Revenue

Additional indicators include the reporting year, data acceptance rate and missing optional values resolved.

### Dashboard Visualizations

#### Record Quality Analysis

Displays accepted, duplicate and rejected transactions to evaluate the overall quality of the input dataset.

#### Monthly Net Revenue Trend

A line chart showing monthly revenue performance throughout 2026. It helps identify revenue fluctuations and high-performing months.

#### Regional Revenue Analysis

Compares revenue contributions across North, South, East, West, Central and Unknown regions.

#### Product Category Revenue Analysis

Compares revenue generated by Electronics, Fashion, Home Appliances, Groceries, Beauty and Unknown categories.

---

## Key Performance Results

| Business Metric | Result |
|---|---:|
| Total Input Records | 635 |
| Accepted Orders | 600 |
| Duplicate Orders | 25 |
| Invalid Records | 10 |
| Acceptance Rate | 94.49% |
| Gross Sales | ₹99,50,660.00 |
| Net Revenue | ₹90,12,630.45 |
| Total Discount Amount | ₹9,38,029.55 |
| Total Units Sold | 1,788 |
| Average Order Value | ₹15,021.05 |

---

## Key Business Insights

### Data Quality Performance

Approximately 94.49% of the original records were accepted after automated validation and cleaning.

A total of 35 duplicate or invalid transactions were excluded, preventing inaccurate sales reporting.

### Regional Performance

The East region generated the highest net revenue of approximately ₹19.69 lakh, making it the leading geographical sales region in the dataset.

### Product Category Performance

Electronics was the highest revenue-generating product category, contributing approximately ₹40.48 lakh in net revenue.

Groceries generated approximately ₹2.21 lakh, representing the lowest revenue among the named product categories.

### Monthly Revenue Performance

May recorded the highest monthly net revenue of ₹9,74,153.

August recorded the lowest monthly net revenue of ₹6,12,192.

These insights can support seasonal planning, inventory management and promotional strategies.

### Discount Analysis

Total discounts amounted to approximately ₹9.38 lakh, demonstrating the impact of promotional discounts on overall sales revenue.

### Customer Transaction Performance

The average accepted order value was ₹15,021.05, providing a useful indicator of customer purchasing value.

---

## Reporting Automation

The primary feature of this project is its formula-based reporting automation.

When new transaction data is entered into the prepared Raw_Data worksheet, the workbook automatically:

1. Identifies populated records.
2. Standardizes inconsistent text.
3. Handles missing optional values.
4. Converts numeric text into numerical values.
5. Validates transaction information.
6. Identifies duplicate order IDs.
7. Classifies accepted and rejected records.
8. Generates the cleaned dataset.
9. Recalculates financial KPIs.
10. Updates reports and dashboard charts.

This approach reduces repetitive manual work and improves reporting consistency.

No VBA macros, Python scripts or external database connections are required.

---

## Data Quality and Reconciliation Checks

The workbook includes automated reconciliation checks to verify reporting accuracy.

| Validation Check | Difference |
|---|---:|
| Input Records vs Record Decisions | 0 |
| Net Revenue vs Regional Revenue | 0 |
| Net Revenue vs Category Revenue | 0 |
| Net Revenue vs Monthly Revenue | 0 |
| Accepted Records vs Cleaned Order IDs | 0 |

All five reconciliation checks returned zero differences for the supplied dataset, indicating that the reported totals are internally consistent.

---

## Business Applications

This solution can be adapted for:

- Retail sales monitoring
- Transaction data quality management
- Revenue performance analysis
- Monthly business reporting
- Regional sales analysis
- Product category performance monitoring
- Operational reporting automation
- Duplicate transaction identification
- Management information system reporting

---

## Project Benefits

- Reduces repetitive manual data cleaning.
- Improves data accuracy and consistency.
- Prevents duplicate transactions from inflating revenue.
- Provides transparent exception tracking.
- Simplifies recurring sales reporting.
- Enables faster identification of business trends.
- Supports reliable KPI monitoring.
- Improves data-driven decision-making.
- Provides a reusable Excel reporting framework.

---

## Repository Structure

```text
Excel-Data-Cleaning-Reporting-Automation/
│
├── Excel_Data_Cleaning_Reporting_Automation(1).xlsx
├── Raw_Sales_Data(1).csv
└── README.md
```

### Project Files

- [Complete Excel Project](Excel_Data_Cleaning_Reporting_Automation%281%29.xlsx)
- [Raw Sales Dataset](Raw_Sales_Data%281%29.csv)

The Excel workbook includes the cleaned dataset, cleaning log, automated reports, validation rules and dashboard.

---

## How to Use the Project

1. Download or clone this GitHub repository.
2. Open the Excel workbook using Microsoft Excel.
3. Open the START.HERE worksheet and review the instructions.
4. Navigate to the Raw_Data worksheet.
5. Clear the previous transaction values in the range B7:J706 if replacing the dataset.
6. Paste the new transaction values into the prepared input area.
7. Set the reporting year in cell C20 of the Rules worksheet.
8. Review the Cleaning_Log worksheet for duplicate and invalid records.
9. Open Clean_Data to view the accepted transactions.
10. Open Report to review the updated sales and data quality summaries.
11. Navigate to Dashboard to view the updated KPIs and charts.
12. If calculations do not update automatically, press F9 in Excel.
13. Verify that all reconciliation differences in the Report worksheet are zero.

---

## Project Limitations

- The supplied dataset is synthetic and is intended for educational and analytical demonstration purposes.
- The current workbook supports a maximum of 700 input records.
- Additional records require extending the relevant formulas and reporting ranges.
- The reporting period is controlled through the Rules worksheet.
- The automation relies on Excel formula recalculation rather than scheduled background processing.
- The project does not include external database integration.

---

## Future Enhancements

- Integrate Power Query for larger dataset processing.
- Connect the reporting system to external databases.
- Introduce advanced interactive filters and slicers.
- Develop automated email reporting.
- Integrate the cleaned dataset with Power BI.
- Implement historical sales forecasting.
- Expand the system to support larger transaction volumes.
- Introduce additional data quality monitoring metrics.

---

## Skills Demonstrated

- Microsoft Excel
- Data Cleaning
- Data Preprocessing
- Data Transformation
- Data Validation
- Data Quality Management
- Exploratory Data Analysis
- Sales and Revenue Analysis
- KPI Development
- Dashboard Development
- Reporting Automation
- Business Intelligence
- Financial Data Analysis
- Analytical Problem-Solving
- GitHub Project Documentation

---

## Learning Outcomes

Through this project, practical knowledge was gained in handling inconsistent datasets, implementing business validation rules, detecting duplicate transactions, automating Excel-based data cleaning workflows and developing meaningful business reports.

The project demonstrates how Microsoft Excel can be used as an effective data analytics and reporting automation tool without relying on external programming languages.

---

## Conclusion

The Retail Sales Data Cleaning and Reporting Automation project demonstrates an end-to-end approach to transforming raw transactional data into reliable and actionable business insights using Microsoft Excel.

By combining automated data cleaning, transaction validation, duplicate detection, financial calculations and dashboard visualization, the solution improves data quality and reporting efficiency.

The project highlights the practical application of Excel in Data Analytics, Business Intelligence, MIS Reporting and business decision-making.

---

**Project Domain:** Retail Analytics and Business Intelligence

**Project Type:** Data Cleaning and Reporting Automation

**Platform:** Microsoft Excel

**Project Status:** Completed

---

If you find this project useful, consider giving the repository a star.
