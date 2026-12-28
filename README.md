# Project 1: Electricity Distribution Financial Modelling and Revenue Analysis Using Microsoft Excel

## 1. Project Overview

This project involved developing an Excel-based financial model to analyse annual import fixed charges, customer distribution, customer growth and revenue distribution across three electricity distribution network areas in the United Kingdom:

- **London Power Networks (LPN)**
- **Eastern Power Networks (EPN)**
- **South Eastern Power Networks (SEPN)**

The analysis covers six financial years, from **2021 to 2026**, and uses Microsoft Excel to organise customer and charging information, calculate annual fixed charges, aggregate financial values by Residual Charging Group (RCG), and examine changes in customer numbers and revenue contributions across charging bands.

The project demonstrates the practical application of Excel formulas, lookup functions, conditional calculations, PivotTables, financial analysis and data validation in a structured financial modelling task.

## 2. Financial Analysis Highlights

- EPN recorded the highest annual aggregated fixed-charge values across all three network areas throughout 2021–2026.
- LPN and SEPN recorded their highest annual totals in 2024.
- In 2026, LPN Band 4 contributed approximately 78.40% of its annual fixed charges.
- In 2026, EPN Band 3 contributed approximately 34.31%, becoming its largest charging-band contributor.
- In 2026, SEPN Band 4 contributed approximately 65.18% of its annual fixed charges.
- Customer-count analysis identified changes across charging bands, including reductions in selected customer groups.

## 3. Project Objectives

The main objectives were to:

1. Retrieve and organise customer information and Residual Charging Group classifications.
2. Extract annual import fixed-charge rates for the relevant financial years.
3. Calculate annual fixed charges for individual customers.
4. Aggregate annual fixed-charge values by charging band.
5. Analyse year-on-year changes in aggregated fixed-charge values.
6. Calculate customer numbers across charging bands and measure customer growth.
7. Determine the percentage contribution of each charging band to total annual fixed charges.
8. Validate formula-based calculations against PivotTable summaries.
9. Present the results in structured tables and charts to support financial analysis and reporting.

## 4. Project Scope

The project focuses exclusively on three electricity distribution network areas.

| Network | Full Name | Analysis Period |
|---|---|---|
| LPN | London Power Networks | 2021–2026 |
| EPN | Eastern Power Networks | 2021–2026 |
| SEPN | South Eastern Power Networks | 2021–2026 |

The analysis groups customers into four Residual Charging Groups:

- Band 1
- Band 2
- Band 3
- Band 4

The financial-year reporting period runs from **1 April to 31 March of the following calendar year**.

Each network area was analysed separately to preserve the distinction between its customer classifications, annual charges and financial results.

## 5. Tools and Technologies

- Microsoft Excel 2024
- Excel formulas and functions
- Lookup and reference functions
- Conditional calculations
- PivotTables
- Data validation and reconciliation
- Financial modelling and reporting
- Charts and data visualisation

## 6. Excel Skills and Functions Applied

The project involved the use of Excel functions and analytical techniques, including:

- `XLOOKUP` and `VLOOKUP` for retrieving information from reference tables.
- `INDEX` and `MATCH` for lookup and reference operations.
- `SUMIF` and `SUMIFS` for aggregating fixed-charge values by charging band.
- `COUNTIF` and `COUNTIFS` for customer-count analysis.
- `IFERROR` for handling formula errors.
- `VALUE` for converting text-formatted values into numbers.
- `ROUND` for numerical presentation.
- `TEXT` for formatting and displaying values.
- Percentage-change calculations.
- PivotTables for summarising and independently checking aggregated results.
- Financial calculations and formula-based reconciliation.

## 7. Methodology

The analysis followed a structured financial modelling process.

### 7.1 Data Preparation and Customer Classification

Customer information and Residual Charging Group classifications were organised in the relevant network worksheets. Lookup functions were used to retrieve the required information from the supporting source data.

### 7.2 Annual Fixed-Charge Calculation

Annual import fixed charges were calculated for individual customers using the applicable daily import fixed-charge rates and the number of days in each financial year.

The calculation was:

**Annual Fixed Charge (£) = Daily Import Fixed Charge (pence) × Number of Days in Financial Year ÷ 100**

This converted the daily charge from pence into pounds and produced annual fixed-charge values.

### 7.3 Aggregation by Charging Band

The annual fixed-charge values were aggregated into Bands 1–4 using `SUMIF` and `SUMIFS` functions.

The aggregation provided annual totals for each charging band and made it possible to compare the financial contribution of different customer groups.

### 7.4 PivotTable Validation

PivotTables were created to independently summarise the annual fixed-charge values by charging band.

The PivotTable results were compared with the formula-based aggregation results to check the consistency of the calculations.

### 7.5 Year-on-Year Financial Analysis

Year-on-year percentage changes were calculated to examine movements in aggregated annual fixed-charge values between financial years.

The percentage-change calculation was:

**Percentage Change = (Current Year Value − Previous Year Value) ÷ Previous Year Value × 100**

### 7.6 Customer Growth Analysis

Customer numbers were calculated for each charging band and financial year using `COUNTIFS`.

The resulting customer counts were compared across years to identify increases, decreases and changes in the distribution of customers across the four bands.

### 7.7 Revenue Split Analysis

The percentage contribution of each charging band to the total annual fixed charges was calculated.

The calculation was:

**Revenue Split (%) = Charging Band Fixed Charges ÷ Total Annual Fixed Charges × 100**

This analysis helped identify the charging bands with the largest and smallest contributions to the annual fixed-charge totals.

## 8. Key Analytical Outputs

The model produced three principal customer and revenue analysis outputs, supported by annual fixed-charge aggregation and validation.

### Output 1: Customer Values

Annual customer counts were calculated and organised by Residual Charging Group for the reporting years available in each network worksheet.

This output provides a view of the distribution of customers across Bands 1–4 and allows comparisons between the network areas.

### Output 2: Customer Percentage Changes

Year-on-year percentage changes in customer numbers were calculated for each charging band.

This output helps identify customer growth, reductions and changes in the distribution of customers over the reporting period.

### Output 3: Revenue Split

The annual fixed-charge contribution of each charging band was expressed as a percentage of the total annual fixed charges.

This output provides insight into the relative financial contribution of Bands 1–4 across LPN, EPN and SEPN.

**Additional financial analysis:** Annual fixed-charge values were aggregated by charging band, and year-on-year movements in those aggregated values were also examined. These calculations provided the financial basis for the revenue split analysis.

## 9. Key Findings and Observations

### 9.1 Annual Aggregated Fixed Charges

The aggregated annual fixed-charge values showed differences in the financial contribution of the three network areas.

The results are summarised below.

| Financial Year | LPN (£) | EPN (£) | SEPN (£) |
|---|---:|---:|---:|
| 2021 | 529,359.97 | 1,543,645.19 | 726,137.31 |
| 2022 | 3,796,546.26 | 8,042,948.34 | 3,374,194.72 |
| 2023 | 2,891,485.06 | 6,331,464.38 | 2,697,934.38 |
| 2024 | 5,586,877.61 | 13,564,178.40 | 6,672,752.03 |
| 2025 | 4,107,491.80 | 14,384,810.93 | 5,570,621.09 |
| 2026 | 4,841,802.34 | 14,368,282.67 | 5,369,856.46 |

**Observations:**

- EPN recorded the highest aggregated annual fixed-charge values among the three network areas throughout the reporting period.
- LPN recorded its highest annual total in 2024, at approximately £5.59 million.
- SEPN also recorded its highest annual total in 2024, at approximately £6.67 million.
- All three network areas recorded lower aggregated values in 2023 than in 2022, followed by increases in 2024.
- Between 2025 and 2026, LPN increased, EPN remained broadly stable, and SEPN declined.

### 9.2 Revenue Distribution by Charging Band

The revenue split analysis showed that the contribution of each charging band varied across the network areas.

- **LPN:** Band 4 represented the largest share of annual fixed charges across the reporting period. In 2026, it contributed approximately 78.40%.
- **EPN:** Band 4 had the largest share during the earlier years, while Band 3 became the largest contributor from 2024 to 2026. In 2026, Band 3 contributed approximately 34.31%.
- **SEPN:** Band 4 consistently represented the largest share of annual fixed charges. Its contribution in 2026 was approximately 65.18%.

These differences demonstrate why the three network areas were analysed separately rather than combined into one financial summary.

### 9.3 Customer Growth Analysis

The customer growth analysis examined changes in customer numbers across Bands 1–4.

Some of the observed patterns included:

- LPN Band 1 customer numbers decreased from 10 to 8 in 2026, representing a 20% reduction compared with the previous count of 10.
- EPN Band 2 customer numbers increased from 33 in 2021 to 36 in 2023 before reducing to 35 in 2026.
- SEPN Band 4 customer numbers decreased from 14 in 2024 to 12 in 2026.

The analysis provides a clearer understanding of changes in customer distribution across the charging bands.

### 9.4 Analytical Significance

The results demonstrate that differences in customer distribution and charging-band contributions can influence the financial profile of each network area.

The combined analysis of customer values, customer percentage changes and revenue split provides a structured basis for understanding customer movements and the distribution of annual fixed charges.

### 9.5 Calculation Checks and Reconciliation

Formula-based annual fixed-charge aggregations were compared with PivotTable summaries.

This provided an additional validation step to assess whether the aggregated values produced by the formulas were consistent with the independently summarised results.

## 10. Skills Demonstrated

This project demonstrates practical experience in:

- Financial data analysis and modelling.
- Microsoft Excel 2024.
- Data preparation and organisation.
- Lookup and reference functions.
- Conditional aggregation using `SUMIF`, `SUMIFS`, `COUNTIF` and `COUNTIFS`.
- Customer-count and percentage-change analysis.
- Annual fixed-charge calculations.
- Revenue distribution and contribution analysis.
- PivotTable reporting.
- Formula validation and reconciliation.
- Financial reporting and data visualisation.
- Analytical interpretation and presentation of findings.

## 11. Project Deliverables

The Project 1 workbook contains the analysis for:

- London Power Networks (LPN).
- Eastern Power Networks (EPN).
- South Eastern Power Networks (SEPN).

The workbook includes the network-level calculations, annual fixed-charge aggregation, customer growth analysis, revenue split analysis and supporting calculation checks.

## 12. Project Repository Structure

The repository is organised into the main Excel financial modelling workbook and six supporting PDF reports covering revenue output and customer revenue growth across the three electricity distribution networks.

```text
Project-1-Electricity-Distribution-Financial-Modelling/
│
├── README.md
│
├── Financial_Modelling_Project.xlsx
│
└── Project Documentation/
    │
    ├── EPN_Financial_Modelling_Project 1_Customer_Revenue_Growth.pdf
    ├── EPN_Financial_Modelling_Project 1_Revenue_Output.pdf
    │
    ├── LPN_Financial_Modelling_Customer_Revenu_Growth_Project 1.pdf
    ├── LPN_Financial_Modelling_Revenue_Output_Project 1.pdf
    │
    ├── SEPN_Financial_Modelling_Project 1_Customer_Revenue_Growth.pdf
    └── SEPN_Financial_Modelling_Project 1_Revenue_Output.pdf
```

### 13. Supporting Project Reports

**Eastern Power Networks (EPN)**
- [Customer Revenue Growth Report](Project%20Documentation/EPN_Financial_Modelling_Project%201_Customer_Revenue_Growth.pdf)
- [Revenue Output Report](Project%20Documentation/EPN_Financial_Modelling_Project%201_Revenue_Output.pdf)

**London Power Networks (LPN)**
- [Customer Revenue Growth Report](Project%20Documentation/LPN_Financial_Modelling_Customer_Revenu_Growth_Project%201.pdf)
- [Revenue Output Report](Project%20Documentation/LPN_Financial_Modelling_Revenue_Output_Project%201.pdf)

**South Eastern Power Networks (SEPN)**
- [Customer Revenue Growth Report](Project%20Documentation/SEPN_Financial_Modelling_Project%201_Customer_Revenue_Growth.pdf)
- [Revenue Output Report](Project%20Documentation/SEPN_Financial_Modelling_Project%201_Revenue_Output.pdf)

## 14. Data and Methodology Note

The financial figures presented in this project represent calculated annual import fixed charges based on the applicable daily charging rates and customer classifications. They should not be interpreted as total electricity sales revenue or overall network revenue.

The analysis covers LPN, EPN and SEPN separately for the 2021–2026 financial years. Calculations were performed using Microsoft Excel formulas and checked against PivotTable summaries. Reported percentages represent each charging band's contribution to the relevant network's annual aggregated fixed charges.

## 15. Conclusion

This project provided practical experience in applying Microsoft Excel to a multi-year electricity distribution financial modelling task.

By combining customer classification, annual fixed-charge calculations, conditional aggregation, customer growth analysis, revenue split calculations and PivotTable validation, the model demonstrates how spreadsheet-based analytical techniques can support structured financial reporting and decision-making.

The project strengthened my ability to organise financial data, apply Excel functions to real-world analytical tasks, validate calculations and communicate findings through structured outputs.

---

**Project Category:** Financial Modelling | Data Analytics | Business Intelligence

**Tools:** Microsoft Excel 2024

**Reporting Period:** 2021–2026

**Network Areas:** LPN | EPN | SEPN
