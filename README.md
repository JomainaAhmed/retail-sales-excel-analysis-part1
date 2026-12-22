<div align="center">

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:0D47A1,50:2196F3,100:0D47A1&height=230&section=header&text=Retail%20Sales%20Analysis&fontSize=42&fontColor=ffffff&fontAlignY=38&desc=Excel%20%7C%20Data%20Cleaning%20%7C%20Business%20Insights&descAlignY=59&descSize=19&animation=fadeIn" width="100%" />

<img src="https://readme-typing-svg.demolab.com?font=Fira+Code&weight=600&size=20&duration=3000&pause=1000&color=D4AF37&center=true&vCenter=true&width=750&lines=Transforming+Raw+Data+into+Business+Insights;Data+Cleaning+and+Quality+Validation;Exploratory+Data+Analysis+with+Excel;Sales+Performance+and+Customer+Segmentation;Data+Visualization+and+Business+Intelligence" />

### From Raw Transactions to Actionable Business Insights

An end-to-end data analytics project using Microsoft Excel to clean, validate, analyze, and visualize retail sales data.

![Microsoft Excel](https://img.shields.io/badge/Microsoft_Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![Data Cleaning](https://img.shields.io/badge/Data_Cleaning-138D75?style=for-the-badge)
![EDA](https://img.shields.io/badge/Exploratory_Data_Analysis-2196F3?style=for-the-badge)
![Data Visualization](https://img.shields.io/badge/Data_Visualization-F4B400?style=for-the-badge)
![Business Intelligence](https://img.shields.io/badge/Business_Intelligence-8E44AD?style=for-the-badge)
![CSV](https://img.shields.io/badge/CSV-Dataset-blue?style=for-the-badge)

**[Overview](#-project-overview) · [Key Results](#-key-results) · [Methodology](#-analysis-methodology) · [Visualizations](#-visualizations) · [Business Insights](#-business-insights)**

</div>

---

## 📌 Project Overview

This project explores retail sales performance through an end-to-end data analytics workflow using **Microsoft Excel**.

The analysis involves transforming raw transactional data into a structured, analysis-ready dataset, performing systematic data quality checks, calculating key performance indicators (KPIs), and developing visualizations to uncover meaningful business insights.

The primary focus is on understanding revenue distribution, product category performance, customer demographics, and purchasing patterns to support data-driven decision-making.

| Project Details | Description |
|---|---|
| Project Type | Independent Data Analytics Project |
| Domain | Retail & Business Analytics |
| Primary Tool | Microsoft Excel |
| Dataset Size | 1,000 Transactions |
| Total Revenue Analyzed | $456,000 |
| Techniques | Data Cleaning, EDA, Statistical Analysis, Visualization |

---

## 🎯 Business Objectives

- Identify the highest and lowest revenue-generating product categories.
- Evaluate overall sales performance using key business metrics.
- Analyze purchasing patterns across customer demographics.
- Compare sales and quantity distribution across product categories.
- Validate dataset accuracy, completeness, and consistency.
- Translate analytical findings into meaningful business insights.
- Develop clear and stakeholder-friendly visualizations.

---

## 📊 Key Results

<div align="center">

| Key Performance Indicator | Result |
|:---|---:|
| 💰 Total Revenue | **$456,000** |
| 🧾 Total Transactions | **1,000** |
| 📈 Average Transaction Value | **$456** |
| 📦 Total Units Sold | **2,514** |
| 🛒 Average Units per Transaction | **2.51** |
| 🔼 Highest Transaction Value | **$2,000** |
| 🔽 Lowest Transaction Value | **$25** |
| 👥 Average Customer Age | **41.4 Years** |
| 🗂️ Product Categories | **3** |
| ✅ Transaction Amount Validation | **100%** |

</div>

---

## 🗂️ Dataset Information

The dataset, `retail_sales_dataset.csv`, contains **1,000 retail sales transactions** across three product categories: Electronics, Clothing, and Beauty.

### Data Dictionary

| Column Name | Description |
|:---|:---|
| `Transaction ID` | Unique identifier for each transaction |
| `Date` | Date of purchase |
| `Customer ID` | Unique customer identifier |
| `Gender` | Customer gender |
| `Age` | Customer age |
| `Product Category` | Category of product purchased |
| `Quantity` | Number of units purchased |
| `Price per Unit` | Selling price of an individual unit |
| `Total Amount` | Total revenue generated per transaction |

---

## 🛠️ Tools & Technologies

| Tool / Technique | Application |
|---|---|
| Microsoft Excel | Data cleaning, analysis, and reporting |
| Excel Tables | Structured data management |
| Excel Formulas | KPI calculations and conditional aggregation |
| Sorting & Filtering | Exploratory data analysis |
| Conditional Logic | Data validation and consistency checks |
| Excel Charts | Data visualization |
| CSV | Raw dataset storage |
| GitHub | Project documentation and version control |

### Excel Functions Used

`SUM` · `AVERAGE` · `MIN` · `MAX` · `COUNT` · `COUNTIF` · `SUMIF` · `IF`

---

## 🔄 Analysis Methodology

```mermaid
flowchart TD
    A[Raw Retail Sales Dataset] --> B[Data Understanding]
    B --> C[Data Cleaning and Formatting]
    C --> D[Data Quality Validation]
    D --> E[Exploratory Data Analysis]
    E --> F[KPI Calculation]
    F --> G[Customer and Product Segmentation]
    G --> H[Data Visualization]
    H --> I[Business Insights]
```

---

## 🧹 Data Cleaning & Preparation

The raw dataset was transformed into a structured and analysis-ready Excel table.

The following preprocessing steps were performed:

- Imported the raw CSV dataset into Microsoft Excel.
- Converted the dataset into a native Excel Table.
- Standardized column headers and data formats.
- Formatted transaction dates using `yyyy-mm-dd`.
- Applied appropriate currency formatting to financial columns.
- Adjusted column widths for improved readability.
- Enabled sorting and filtering across all attributes.
- Froze the header row for efficient dataset navigation.
- Created a calculated transaction amount column.
- Validated calculated amounts against recorded transaction values.

### Calculated Transaction Amount

```excel
=[@Quantity]*[@[Price per Unit]]
```

This calculated field was used to independently verify the accuracy of recorded transaction amounts.

---

## ✅ Data Quality Validation

A dedicated **Data Quality Check** worksheet was created to evaluate dataset completeness, uniqueness, and consistency.

| Validation Check | Result | Status |
|---|---|---|
| Missing Values | 0 | ✅ Passed |
| Duplicate Transaction IDs | 0 | ✅ Passed |
| Invalid Quantity Values | 0 | ✅ Passed |
| Invalid Unit Prices | 0 | ✅ Passed |
| Transaction Amount Mismatches | 0 | ✅ Passed |
| Transaction Amount Accuracy | 100% | ✅ Passed |

### Transaction Validation Formula

```excel
=IF([@[Calculated Total]]=[@[Total Amount]],"Correct","Check")
```

The validation process confirmed that all recorded transaction amounts matched the independently calculated values.

---

## 📈 Exploratory Data Analysis

### 1. Revenue by Product Category

| Product Category | Total Revenue | Revenue Contribution |
|:---|---:|---:|
| Electronics | $156,905 | 34.4% |
| Clothing | $155,580 | 34.1% |
| Beauty | $143,515 | 31.5% |
| **Total** | **$456,000** | **100%** |

Electronics generated the highest revenue, followed closely by Clothing. Revenue was relatively balanced across all three categories.

### 2. Revenue by Customer Gender

| Customer Segment | Total Revenue | Revenue Contribution |
|:---|---:|---:|
| Female | $232,840 | 51.1% |
| Male | $223,160 | 48.9% |
| **Total** | **$456,000** | **100%** |

Female customers contributed approximately $9,680 more in total revenue than male customers.

### 3. Revenue by Age Group

| Customer Age Group | Total Revenue |
|:---|---:|
| Senior Adult | $193,880 |
| Adult | $144,345 |
| Young Adult | $84,550 |
| Older Customer | $33,225 |
| **Total** | **$456,000** |

The Senior Adult segment contributed the largest share of revenue among the defined age groups.

### 4. Transaction Analysis

| Metric | Value |
|---|---:|
| Average Transaction Value | $456 |
| Maximum Transaction Value | $2,000 |
| Minimum Transaction Value | $25 |
| Average Units per Transaction | 2.51 |
| Total Units Sold | 2,514 |

---

## 📊 Visualizations

Native Excel charts were developed to communicate sales performance and customer purchasing patterns.

### Sales by Product Category

<div align="center">

<img src="screenshots/sales-by-category-chart.jpeg" width="750" alt="Sales by Product Category"/>

</div>

This visualization compares revenue generated across Electronics, Clothing, and Beauty.

### Quantity Sold by Product Category

<div align="center">

<img src="screenshots/quantity-by-category-chart.jpeg" width="750" alt="Quantity Sold by Product Category"/>

</div>

This chart highlights differences in sales volume across product categories.

### Sales by Customer Gender

<div align="center">

<img src="screenshots/sales-by-gender-chart.jpeg" width="650" alt="Sales by Customer Gender"/>

</div>

This visualization illustrates the revenue distribution between male and female customer segments.

---

## 🔍 Sorting & Filtering

Sorting and filtering techniques were applied to investigate specific business questions and transaction-level patterns.

- Identified the highest and lowest value transactions.
- Filtered transactions belonging to the Clothing category.
- Analyzed transactions made by female customers.
- Filtered purchases containing more than two units.
- Ranked transactions by total revenue.
- Sorted customers according to age.

These operations enabled targeted exploration of the dataset without modifying the original records.

---

## 💡 Business Insights

### Product Category Performance

Electronics emerged as the highest revenue-generating category, contributing **$156,905 (34.4%)** of total sales.

Clothing followed closely with **$155,580 (34.1%)**, indicating relatively balanced revenue performance across the leading categories.

### Customer Purchasing Patterns

Female customers generated **51.1% of total revenue**, while male customers contributed **48.9%**.

The relatively small difference suggests that both customer segments are important contributors to overall sales.

### Customer Demographics

Customers ranged from **18 to 64 years old**, with an average age of **41.4 years**.

The Senior Adult segment generated the highest revenue at **$193,880**, representing a significant customer segment for further investigation.

### Transaction Performance

The business generated **$456,000 across 1,000 transactions**, resulting in an average transaction value of **$456**.

Transaction values ranged between $25 and $2,000, highlighting variation in customer basket values.

### Sales Volume

A total of **2,514 units** were sold, with an average of approximately **2.51 units per transaction**.

---

## 📋 Business Recommendations

Based on the descriptive findings, the following areas could be explored further:

- Investigate demand, pricing, and profitability across Electronics and Clothing.
- Examine potential opportunities to improve Beauty category sales.
- Develop customer segmentation strategies based on purchasing behavior.
- Explore targeted marketing campaigns for high-revenue customer segments.
- Analyze product combinations to identify cross-selling opportunities.
- Conduct monthly and seasonal trend analysis to support inventory planning.

Additional information on profit margins, operating costs, promotions, and historical sales would be required to validate these recommendations.

---

## 📁 Project Structure

```text
retail-sales-excel-analysis/
│
├── dataset/
│   └── retail_sales_dataset.csv
│
├── analysis/
│   └── Retail_Sales_Excel_Analysis.xlsx
│
├── screenshots/
│   ├── clothing-filter.png
│   ├── female-filter.png
│   ├── highest-sales-sort.png
│   ├── sales-by-category-chart.jpeg
│   ├── quantity-by-category-chart.jpeg
│   └── sales-by-gender-chart.jpeg
│
├── README.md
└── LICENSE
```

---

## 📑 Workbook Structure

| Worksheet | Purpose |
|---|---|
| Original Data | Preserves the original dataset |
| Cleaned Data | Contains structured and formatted transaction data |
| Dataset Understanding | Documents dataset attributes |
| Data Quality Check | Validates accuracy and consistency |
| Basic Analysis | Contains KPI calculations and summaries |
| Sorting & Filtering Screenshots | Documents exploratory operations |
| Charts | Contains sales visualizations |
| Observations | Summarizes analytical findings |

---

## 🚀 Getting Started

### Prerequisites

- Microsoft Excel
- Git (optional)

No additional libraries or software installations are required.

### Clone the Repository

```bash
git clone https://github.com/JomainaAhmed/retail-sales-excel-analysis.git
```

### Navigate to the Project

```bash
cd retail-sales-excel-analysis
```

### Open the Excel Workbook

Navigate to the `analysis/` directory and open:

```text
Retail_Sales_Excel_Analysis.xlsx
```

Explore the worksheets to review the complete data cleaning, validation, analysis, and visualization workflow.

---

## 🧠 Skills Demonstrated

- Data Cleaning & Preprocessing
- Exploratory Data Analysis (EDA)
- Data Quality Assurance
- Microsoft Excel
- Statistical Analysis
- KPI Development
- Conditional Aggregation
- Customer Segmentation
- Retail Sales Analysis
- Data Visualization
- Business Intelligence
- Analytical Problem-Solving
- Data Storytelling
- Technical Documentation

---

## 🔭 Future Enhancements

- [ ] Automate data cleaning using Power Query.
- [ ] Develop an interactive Excel dashboard with slicers.
- [ ] Perform advanced analysis using Pivot Tables.
- [ ] Recreate the analytical workflow using Python and Pandas.
- [ ] Implement SQL-based exploratory data analysis.
- [ ] Develop a Power BI dashboard for interactive reporting.
- [ ] Analyze monthly and seasonal sales trends.
- [ ] Explore customer purchasing behavior and basket analysis.
- [ ] Incorporate profitability metrics when cost data is available.

---

## 👩‍💻 Author

<div align="center">

### Jomaina Hafiz Ahmed

**Computer Science & Engineering Graduate**

*Data Analytics | Artificial Intelligence | Machine Learning | Business Intelligence*

[![GitHub](https://img.shields.io/badge/GitHub-JomainaAhmed-181717?style=for-the-badge&logo=github)](https://github.com/JomainaAhmed)

[![Portfolio](https://img.shields.io/badge/Portfolio-Visit_Website-0D47A1?style=for-the-badge&logo=vercel)](https://jomaina-portfolio.vercel.app)

</div>

---

<div align="center">

⭐ If you found this project useful, consider starring the repository!

*Transforming data into insights, and insights into informed decisions.*

<img src="https://capsule-render.vercel.app/api?type=waving&color=0:0D47A1,50:2196F3,100:0D47A1&height=100&section=footer" width="100%"/>

</div>
