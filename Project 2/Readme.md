# 📊 Advanced Excel Sales Analysis

## 📌 Project Overview

This project focuses on analyzing sales transaction data using Microsoft Excel. It demonstrates advanced Excel skills, including data analysis, financial calculations, statistical analysis, PivotTables, interactive dashboards, and data visualization.

The objective is to transform raw sales data into meaningful business insights that help understand sales performance, profitability, regional performance, and monthly trends.

## 🎯 Project Objectives

- Analyze sales and profit performance.
- Identify top-performing products and regions.
- Understand monthly sales trends.
- Perform statistical and regression analysis.
- Explore different business scenarios using What-If Analysis.
- Build an interactive dashboard using PivotTables, charts, and slicers.

## 📁 Project Structure

```text
Project 2
│
├── Advanced Excel Sales Analysis.xlsx
│
└── README.md
```

## 📂 Dataset Information

The dataset contains 500 sales transactions recorded during 2025.

| Column | Description |
|---|---|
| Order ID | Unique order identification |
| Order Date | Date of transaction |
| Customer ID | Unique customer identification |
| Customer Name | Name of customer |
| Region | Sales region |
| Product | Product name |
| Category | Product category |
| Quantity | Number of units sold |
| Unit Price | Price per unit |
| Discount (%) | Discount applied |
| Profit Margin (%) | Profit margin |
| Sales | Calculated sales amount |
| Profit | Calculated profit amount |
| Payment Method | Payment method used |

## 🛠️ Tools & Technologies

- Microsoft Excel
- Excel Tables
- Excel Formulas & Functions
- PivotTables
- Pivot Charts
- Slicers
- Analysis ToolPak
- Data Visualization

## ⚙️ Project Tasks & Implementation

### 1. Data Preparation

- Organized the raw sales dataset.
- Converted the dataset into an Excel Table named `SalesTable`.
- Applied Conditional Formatting to highlight the top 10 sales values.

### 2. Sales & Profit Calculations

**Sales Formula:**

```excel
=H2*I2*(1-J2)
```

**Profit Formula:**

```excel
=L2*K2
```

### 3. What-If Analysis

- Created a business scenario model.
- Analyzed the impact of different discount percentages on profit.
- Used Excel Data Tables to compare multiple scenarios.

### 4. Statistical Analysis

Used the Analysis ToolPak to perform:

- Descriptive Statistics
- Mean, Median, and Mode
- Standard Deviation
- Variance
- Skewness and Kurtosis
- Minimum and Maximum values

### 5. Regression Analysis

Performed regression analysis to understand the relationship between Sales and Profit.

- Dependent Variable: Profit
- Independent Variable: Sales
- R Square: Approximately 0.9531

The regression results indicate a strong positive relationship between sales and profit in the dataset.

### 6. Monthly Sales Analysis

Created a separate Monthly Analysis sheet to calculate:

- Monthly Total Sales
- Previous Month Sales
- Monthly Growth Percentage
- Monthly Sales Trend

Used functions such as `SUMIFS`, `EDATE`, and `IF`.

Created a Monthly Sales Trend chart to visualize sales performance throughout 2025.

### 7. Advanced Excel Functions

| Function | Purpose |
|---|---|
| COUNTIFS | Count orders based on conditions |
| INDEX | Retrieve values from a range |
| MATCH | Find the position of a value |
| XLOOKUP | Search and retrieve customer information |
| IFERROR | Handle formula errors |
| SUMIFS | Calculate conditional totals |
| AVERAGE | Calculate average sales |
| COUNTA | Count non-empty cells |

### 8. PivotTable Analysis

Created three PivotTables:

**Region-wise Analysis**
- Total Sales by Region.

**Product-wise Analysis**
- Total Sales by Product.
- Total Quantity by Product.

**Category-wise Analysis**
- Total Sales by Category.
- Total Profit by Category.

### 9. Data Visualization

Created charts to represent:

- Region-wise Sales Performance
- Product-wise Sales Performance
- Category-wise Sales Performance
- Monthly Sales Trend – 2025

### 10. Interactive Dashboard

Designed an interactive Dashboard containing:

**Key Performance Indicators (KPIs)**

- Total Sales
- Total Profit
- Total Orders
- Average Sales

**Charts**

- Monthly Sales Trend
- Region-wise Sales Performance
- Category-wise Sales Performance

**Interactive Slicers**

- Region
- Category

Connected slicers to the PivotTables to enable interactive filtering of the analysis and charts.

## 📈 Key Insights

- Total Sales: ₹17,858,204
- Total Profit: ₹2,873,408.01
- Total Transactions: 500
- Average Sales: ₹35,716.41
- Regression R Square: 95.31%

The analysis provides an overview of sales performance, profitability, and monthly business trends.

## 📚 Skills Demonstrated

- Data Cleaning and Preparation
- Advanced Excel Formulas
- Financial Calculations
- What-If Analysis
- Statistical Analysis
- Regression Analysis
- Data Summarization
- PivotTable Creation
- Data Visualization
- Interactive Dashboard Development
- Business Data Analysis

## 👩‍💻 Author

**Yatri Saglani**

Computer Engineering Student | Aspiring Data Analyst

---

⭐ If you find this project useful, feel free to explore the workbook!
