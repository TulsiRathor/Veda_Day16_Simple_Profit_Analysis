# Day 16 – Simple Profit Analysis

## Project Overview
This project focuses on analyzing category-wise profit using Microsoft Excel and the Superstore dataset.

The objective was to calculate Total Profit and Average Profit for each product category and identify the highest-performing category.

## Dataset
- Dataset: Superstore Sales Dataset
- Tool: Microsoft Excel
- Sheets: Raw Data, Profit Analysis

## Analysis Performed
- Calculated total profit for each category using SUMIF.
- Calculated average profit using AVERAGEIF.
- Compared profit across Furniture, Office Supplies, and Technology.
- Identified the category with the highest total profit.

## Results

| Category | Total Profit | Average Profit |
|---|---:|---:|
| Furniture | 19,729.9956 | 8.96 |
| Office Supplies | 126,023.4434 | 20.57 |
| Technology | 146,543.3756 | 78.58 |

## Key Findings
- Technology generated the highest total profit of 146,543.38.
- Office Supplies ranked second with 126,023.44.
- Furniture generated the lowest total profit.
- Technology also had the highest average profit.

## Excel Formulas Used

**Total Profit**
```excel
=SUMIF('Raw Data'!$O$2:$O$10195,A2,'Raw Data'!$U$2:$U$10195)
```

**Average Profit**
```excel
=AVERAGEIF('Raw Data'!$O$2:$O$10195,A2,'Raw Data'!$U$2:$U$10195)
```

## Learning Outcomes
- Learned category-wise profit analysis.
- Practiced SUMIF and AVERAGEIF functions.
- Improved Excel data analysis and reporting skills.

## Conclusion
The analysis shows that Technology is the most profitable category in the dataset based on both total and average profit.

---
**Day 16 | Data Analytics Internship – Veda Technology**
