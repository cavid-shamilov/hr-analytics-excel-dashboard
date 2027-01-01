# HR Analytics & Employee Performance Dashboard

An end-to-end HR analytics project built entirely in Microsoft Excel, covering data cleaning, workforce analysis, employee attrition, compensation, performance insights, and an interactive HR dashboard.

> **Project Status:** Phase 1 — Data Cleaning & Preparation completed.
>
> **Tools:** Microsoft Excel only. No SQL, Python, or Power BI is used in this project.

---

## Table of Contents

1. [Project Overview](#project-overview)
2. [Project Objective](#project-objective)
3. [Business Questions](#business-questions)
4. [Data Source](#data-source)
5. [Dataset Overview](#dataset-overview)
6. [Workbook Structure](#workbook-structure)
7. [Project Roadmap](#project-roadmap)
8. [Phase 1 — Data Cleaning & Preparation](#phase-1--data-cleaning--preparation)
   - [Step 1 — CSV Import and Column Separation](#step-1--csv-import-and-column-separation)
   - [Step 2 — Data Type and Format Standardization](#step-2--data-type-and-format-standardization)
   - [Step 3 — Duplicate EmployeeNumber Audit](#step-3--duplicate-employeenumber-audit)
   - [Step 4 — Missing Values Audit](#step-4--missing-values-audit)
   - [Step 5 — Constant Columns Audit](#step-5--constant-columns-audit)
   - [Step 6 — Data Validation and Quality Checks](#step-6--data-validation-and-quality-checks)
   - [Step 7 — Convert Working Data into an Excel Table](#step-7--convert-working-data-into-an-excel-table)
9. [Phase 1 — Final Results](#phase-1--final-results)
10. [Excel Skills Demonstrated](#excel-skills-demonstrated)
11. [Next Steps](#next-steps)
12. [Notes on Interpretation](#notes-on-interpretation)

---

## Project Overview

This project explores employee data to understand workforce composition, employee satisfaction, performance, compensation, work experience, and attrition.

The project is being developed as an Excel-only portfolio case study. The workflow begins with preserving the source data, preparing a working copy, auditing data quality, validating values and categories, and structuring the prepared data for analysis.

The first phase focuses on data reliability. Analysis and dashboard development will follow in later phases.

## Project Objective

The main objective is to build an end-to-end HR analytics solution in Microsoft Excel that can help examine:

- Workforce composition across departments, job roles, education fields, and demographic categories.
- Employee attrition and the overall attrition rate.
- Relationships between attrition and employee satisfaction, involvement, work-life balance, overtime, and experience.
- Salary and compensation patterns across different employee groups.
- Performance ratings and workforce characteristics.
- HR trends through PivotTables, charts, and an interactive dashboard.

A key goal is also to demonstrate practical Excel skills through a documented workflow, including formulas, data validation checks, data preparation techniques, PivotTables, visualizations, and dashboard design.

## Business Questions

The project is intended to address questions such as:

1. How many employees are included in the dataset?
2. What are the average employee age and monthly income?
3. How is the workforce distributed across departments and job roles?
4. What is the overall employee attrition rate?
5. How does attrition vary across age groups?
6. How are work experience and monthly income associated with attrition?
7. Which departments have higher employee attrition?
8. How do job satisfaction, environment satisfaction, and work-life balance vary across employees?
9. How are performance ratings distributed?
10. Which employee groups may require further HR investigation?

These questions will be explored in the analysis phases. The initial data audit does not establish causal relationships.

## Data Source

**Dataset:** IBM HR Analytics Employee Attrition & Performance  
**Source platform:** Kaggle  
**Data type:** Fictional/synthetic employee data created by IBM data scientists.

The dataset was designed to investigate factors associated with employee attrition. It contains employee-level information, including demographics, job details, compensation, satisfaction ratings, work experience, and attrition status.

**Dataset link:** [Add the exact Kaggle dataset URL here]

### Dataset Coding Information

The dataset contains several fields represented by numerical codes.

| Field | Code | Meaning |
|---|---:|---|
| Education | 1 | Below College |
| Education | 2 | College |
| Education | 3 | Bachelor |
| Education | 4 | Master |
| Education | 5 | Doctor |
| EnvironmentSatisfaction | 1 | Low |
| EnvironmentSatisfaction | 2 | Medium |
| EnvironmentSatisfaction | 3 | High |
| EnvironmentSatisfaction | 4 | Very High |
| JobInvolvement | 1 | Low |
| JobInvolvement | 2 | Medium |
| JobInvolvement | 3 | High |
| JobInvolvement | 4 | Very High |
| JobSatisfaction | 1 | Low |
| JobSatisfaction | 2 | Medium |
| JobSatisfaction | 3 | High |
| JobSatisfaction | 4 | Very High |
| RelationshipSatisfaction | 1 | Low |
| RelationshipSatisfaction | 2 | Medium |
| RelationshipSatisfaction | 3 | High |
| RelationshipSatisfaction | 4 | Very High |
| PerformanceRating | 1 | Low |
| PerformanceRating | 2 | Good |
| PerformanceRating | 3 | Excellent |
| PerformanceRating | 4 | Outstanding |
| WorkLifeBalance | 1 | Bad |
| WorkLifeBalance | 2 | Good |
| WorkLifeBalance | 3 | Better |
| WorkLifeBalance | 4 | Best |

## Dataset Overview

| Attribute | Value |
|---|---:|
| Employee records | 1,470 |
| Original columns | 35 |
| Data grain | One row per employee |
| Employee identifier | EmployeeNumber |
| Original data format | CSV |

### Dataset Columns

| Excel Column | Field Name | Description |
|---|---|---|
| A | Age | Employee age |
| B | Attrition | Whether the employee left the company |
| C | BusinessTravel | Business travel frequency |
| D | DailyRate | Daily rate |
| E | Department | Employee department |
| F | DistanceFromHome | Distance from home |
| G | Education | Education level code |
| H | EducationField | Field of education |
| I | EmployeeCount | Employee count field |
| J | EmployeeNumber | Employee identifier |
| K | EnvironmentSatisfaction | Environment satisfaction rating |
| L | Gender | Gender category |
| M | HourlyRate | Hourly rate |
| N | JobInvolvement | Job involvement rating |
| O | JobLevel | Job level |
| P | JobRole | Employee job role |
| Q | JobSatisfaction | Job satisfaction rating |
| R | MaritalStatus | Marital status |
| S | MonthlyIncome | Monthly income |
| T | MonthlyRate | Monthly rate |
| U | NumCompaniesWorked | Number of companies previously worked for |
| V | Over18 | Over-18 indicator |
| W | OverTime | Overtime status |
| X | PercentSalaryHike | Salary hike percentage |
| Y | PerformanceRating | Performance rating code |
| Z | RelationshipSatisfaction | Relationship satisfaction rating |
| AA | StandardHours | Standard hours field |
| AB | StockOptionLevel | Stock option level |
| AC | TotalWorkingYears | Total working years |
| AD | TrainingTimesLastYear | Training sessions last year |
| AE | WorkLifeBalance | Work-life balance rating |
| AF | YearsAtCompany | Years at the company |
| AG | YearsInCurrentRole | Years in current role |
| AH | YearsSinceLastPromotion | Years since last promotion |
| AI | YearsWithCurrManager | Years with current manager |

## Workbook Structure

The workbook uses three worksheets:

| Worksheet | Purpose |
|---|---|
| `Raw_Data` | Preserves the original imported dataset without modifying it. |
| `Working_Data` | Contains the working copy used for data preparation and validation. |
| `Audit` | Stores audit formulas, validation results, and data-quality checks. |

Keeping the original dataset separate from the working copy provides traceability and makes it possible to compare prepared data with the original source.

## Project Roadmap

| Phase | Description | Status |
|---|---|---|
| Phase 1 | Data Cleaning & Preparation | Completed |
| Phase 2 | Excel Formulas & Functions | Planned |
| Phase 3 | Pivot Tables & Analysis | Planned |
| Phase 4 | Advanced Excel Analytics | Planned |
| Phase 5 | Interactive HR Dashboard | Planned |
| Phase 6 | Business Insights & Recommendations | Planned |

---

# Phase 1 — Data Cleaning & Preparation

## Phase Objective

The objective of Phase 1 was to prepare a reliable dataset for further HR analysis by:

- Separating the CSV data into individual columns.
- Standardizing data types and number formats.
- Checking employee identifier uniqueness.
- Checking for missing values.
- Identifying constant columns.
- Validating numeric ranges and logical relationships.
- Checking categorical values and category distributions.
- Converting the prepared data range into a structured Excel Table.

All checks were performed in Microsoft Excel using worksheet operations and formulas.

## Step 1 — CSV Import and Column Separation

### Objective

The source CSV initially opened with all comma-separated values in a single column. The data needed to be separated into the correct 35 columns.

### Method Used

Excel **Data → Text to Columns**.

### Implementation

1. Preserved the original worksheet as `Raw_Data`.
2. Duplicated the original worksheet and named the copy `Working_Data`.
3. Selected the imported data in `Working_Data`.
4. Opened **Data → Text to Columns**.
5. Selected **Delimited**.
6. Selected **Comma** as the delimiter.
7. Kept the column data format as **General** during separation.
8. Completed the wizard and confirmed that the dataset was separated into 35 columns.

### Result

The CSV data was successfully separated into 35 individual fields. The original source worksheet remained preserved.

## Step 2 — Data Type and Format Standardization

### Objective

To ensure that text fields, numeric fields, and percentage values were represented consistently and could be used correctly in later analysis.

### Method Used

Excel cell formatting and **Paste Special → Divide**.

### Implementation

- Text fields were retained as text.
- Numeric fields were formatted as Number with zero decimal places where appropriate.
- Education and satisfaction/rating codes remained numeric.
- `EmployeeNumber` was treated as an identifier, not as a measure.
- No date conversion was required because the dataset contains no date columns.
- No currency symbol was applied to rate and income fields because the dataset documentation used for the project did not specify a currency.

### Text Columns

The following fields were retained as text:

- Attrition
- BusinessTravel
- Department
- EducationField
- Gender
- JobRole
- MaritalStatus
- Over18
- OverTime

### Numeric Columns

The following fields were formatted as numeric values:

- Age
- DailyRate
- DistanceFromHome
- Education
- EmployeeCount
- EmployeeNumber
- EnvironmentSatisfaction
- HourlyRate
- JobInvolvement
- JobLevel
- JobSatisfaction
- MonthlyIncome
- MonthlyRate
- NumCompaniesWorked
- PercentSalaryHike
- PerformanceRating
- RelationshipSatisfaction
- StandardHours
- StockOptionLevel
- TotalWorkingYears
- TrainingTimesLastYear
- WorkLifeBalance
- YearsAtCompany
- YearsInCurrentRole
- YearsSinceLastPromotion
- YearsWithCurrManager

### PercentSalaryHike Conversion

The original `PercentSalaryHike` values were whole numbers, such as 11 and 25. These values needed to be converted into actual percentage values.

The following method was used:

1. Entered `100` into an empty cell.
2. Copied the cell containing 100.
3. Selected the `PercentSalaryHike` column.
4. Opened **Paste Special**.
5. Selected the **Divide** operation.
6. Applied Percentage Number Format to the column.

This divided every original value by 100.

| Original Value | Stored Decimal | Percentage Display |
|---:|---:|---:|
| 11 | 0.11 | 11% |
| 25 | 0.25 | 25% |

This ensured that Excel stored the values as real percentages rather than simply displaying a percent sign after the original whole number.

### Result

The data types and formats were standardized. `PercentSalaryHike` was converted into a true percentage field.

## Step 3 — Duplicate EmployeeNumber Audit

### Objective

To confirm that each employee has a unique identifier and that duplicate employee IDs do not exist.

### Method Used

Excel `COUNTIF`.

### Implementation

1. Copied the `EmployeeNumber` values from `Working_Data` into the `Audit` worksheet.
2. Created the audit columns `EmployeeNumber` and `Occurrence_Count`.
3. Entered the following formula in the occurrence-count column:

```excel
=COUNTIF(Working_Data!$J$2:$J$1471;A2)
