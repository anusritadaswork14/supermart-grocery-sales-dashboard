# Supermart Grocery Sales Dashboard

**Student:** Anusrita Das  
**Tool Used:** Microsoft Excel  
**Organisation:** Sapphire IQ  
**Domain:** Data Analytics – Retail Analytics

## 1. Project Overview

The Supermart Grocery Sales Dashboard is an Excel-based retail analytics project developed to help management understand the company's sales, profit, product performance, discount patterns and geographic performance.

The project uses the supplied grocery sales dataset to create a consolidated dashboard with key performance indicators (KPIs), charts and supporting analysis. It aims to convert raw sales records into meaningful business insights that can support management decisions.

## 2. Dataset

**Dataset:** Supermart Grocery Sales – Retail Analytics Dataset

- **Number of records:** 9,994
- **Number of columns:** 11
- **Date range:** 3 January 2015 – 30 December 2018
- **Geographic coverage:** Tamil Nadu, India

The dataset contains the following fields:

| Field | Description |
|---|---|
| Order ID | Unique order identifier |
| Customer Name | Customer associated with the order |
| Category | Product category |
| Sub Category | Product sub-category |
| City | City associated with the order |
| Order Date | Date of the order |
| Region | Geographic region |
| Sales | Sales amount |
| Discount | Discount applied |
| Profit | Profit generated |
| State | State associated with the order |

The project brief required analysis of overall sales performance, product performance, profit and discount relationships, and geographic performance.

## 3. Data Preparation

The original dataset was inspected before performing the analysis.

**Data quality checks:**

- Missing values: No missing values were identified across the 11 columns.
- Duplicate records: No completely duplicated rows were identified.
- Duplicate order IDs: No duplicate Order IDs were identified.
- Data types: The Order Date field was interpreted as a date, while Sales, Discount and Profit were treated as numerical fields.
- Date range: The first and last dates were checked against the source dataset.

**Fields and calculations:**

- Monthly sales and profit summaries were organised in the `Monthly_Trends` worksheet.
- Product and category summaries were prepared using the available Category and Sub Category fields.
- Discount values were grouped into discount bands in the `Discount_Profit` worksheet.
- Profit margin was calculated for individual sub-categories in the `Product_Analysis` worksheet.

**Treatment of the original dataset:**

The original CSV was retained as the source dataset. The analysis was carried out using a separate `Sales_Data` worksheet and supporting analysis worksheets in the Excel workbook.

The supplied dataset does not contain order status information, such as cancelled or returned orders. Therefore, cancelled and returned order analysis was not applicable to this project.

## 4. KPI Definitions

The dashboard presents six key performance indicators.

| KPI | Calculation / Definition |
|---|---|
| Total Sales | Sum of all Sales values |
| Total Profit | Sum of all Profit values |
| Total Orders | Count of unique Order IDs |
| Average Order Value (AOV) | Total Sales ÷ Total Orders |
| Profit Margin | Total Profit ÷ Total Sales × 100 |
| Average Discount | Average of all Discount values |

**Excel calculation examples:**

```excel
Total Sales       = SUM(Sales_Range)
Total Profit      = SUM(Profit_Range)
Total Orders      = COUNTA(Order_ID_Range)
Average Order Value = Total Sales / Total Orders
Profit Margin     = Total Profit / Total Sales
Average Discount  = AVERAGE(Discount_Range)
```

**Sub-category profit margin formula:**

```excel
=I26/J26
```

This formula divides the sub-category profit by its corresponding sales value. The formula is applied across the sub-category analysis rows in the `Product_Analysis` worksheet.

**Implementation note:** The dashboard KPI values are populated as calculated summary values in the current workbook. The sub-category profit margin calculations use Excel formulas, while the supporting analysis also contains PivotTable outputs. The KPI calculation definitions above explain how the displayed metrics are derived; they should not be interpreted as evidence that every KPI card is currently linked to a live Excel formula.

## 5. Dashboard Preview

![Supermart Grocery Sales Dashboard](screenshots/Supermart%20Grocery%20Sales%20Dashboard%20Image.png)

The dashboard provides a consolidated view of sales and profitability through six KPI indicators and seven charts.

## 6. Key Findings

The analysis produced the following findings:

1. **Overall business performance:** The dataset recorded total sales of 14,956,982 and total profit of 3,747,121.20 across 9,994 orders. The overall profit margin was approximately 25.05%.

2. **Category performance:** Eggs, Meat & Fish generated the highest category sales at 2,267,401. Snacks generated the highest category profit at 568,178.85.

3. **Sub-category performance:** Health Drinks was the highest-selling sub-category, generating 1,051,439 in sales, followed by Soft Drinks at 1,033,874.

4. **Monthly performance:** September 2018 recorded the highest monthly sales, amounting to 705,680. December 2018 followed with 687,245.

5. **Geographic performance:** The West region recorded the highest sales at 4,798,743 and the highest profit at 1,192,004.61. Kanyakumari was the leading city by sales, generating 706,764.

*Note: Monetary figures are reported in the dataset's recorded units. The source file does not explicitly specify a currency.*

## 7. Recommendations

1. **Strengthen category and sub-category performance:** Continue monitoring high-performing categories such as Eggs, Meat & Fish and Snacks, while maintaining focus on leading sub-categories such as Health Drinks and Soft Drinks. Sales and profit should be evaluated together to support product-level decisions.

2. **Review discount and regional strategies:** Compare profit performance across discount bands before planning promotional offers. The West and East regions could also be examined further to understand the factors contributing to their stronger sales and profitability.

## 8. How to Use the Dashboard

The workbook contains the following worksheets:

| Worksheet | Purpose |
|---|---|
| Dashboard | Main dashboard with KPI indicators and seven charts |
| Sales_Data | Sales records used for analysis |
| Monthly_Trends | Monthly sales, profit and order summaries |
| Category_Analysis | Category-level sales and profit analysis |
| Product_Analysis | Category and sub-category performance |
| Geographic_Analysis | Regional and city-level performance |
| Discount_Profit | Discount-band and profit analysis |
| README | Workbook notes and key project information |

The dashboard is a consolidated visual summary. The supporting worksheets can be opened to inspect the underlying analysis.

**Interactive controls:** The current workbook does not contain slicer controls. Therefore, the displayed KPI values should be treated as summary values rather than live slicer-responsive indicators.

## 9. Limitations

- The dataset contains only Tamil Nadu in the State field. Comparisons across multiple states are therefore not possible.
- The dataset does not include individual product names. Product performance is analysed using the available sub-category information.
- Order status information is not available, so cancelled and returned order analysis cannot be performed.
- Discount-band comparisons are descriptive and do not establish that discounts directly cause changes in profit.
- The current dashboard does not contain slicers or interactive filtering controls.
- Dashboard KPI values are stored as summary values rather than linked live KPI formulas.

## 10. Conclusion

The Supermart Grocery Sales Dashboard provides an overview of retail business performance through sales, profit, product, discount and geographic analysis.

The findings identify leading categories and sub-categories, highlight monthly sales patterns, and demonstrate differences in regional performance. The analysis also provides a basis for reviewing discount strategies and evaluating profitability alongside revenue.

Overall, this project demonstrates the use of Microsoft Excel for organising retail data, calculating business metrics, developing visualisations and communicating findings that can support data-informed business decisions.
