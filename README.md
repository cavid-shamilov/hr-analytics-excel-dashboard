# HR Analytics & Employee Performance Dashboard

An end-to-end HR analytics project built entirely in Microsoft Excel,
covering data cleaning, workforce analysis, employee attrition,
compensation, performance insights, and an interactive HR dashboard.

> **Project status:** Phase 1 — Data Cleaning & Preparation
> completed.  
> **Tools:** Microsoft Excel only. No SQL, Python, or Power BI is used
> in this project.

------------------------------------------------------------------------

## Table of Contents

1.  [Project Overview](#project-overview)
2.  [Project Objective](#project-objective)
3.  [Business Questions](#business-questions)
4.  [Data Source](#data-source)
5.  [Dataset Overview](#dataset-overview)
6.  [Workbook Structure](#workbook-structure)
7.  [Project Roadmap](#project-roadmap)
8.  [Phase 1 — Data Cleaning &
    Preparation](#phase-1--data-cleaning--preparation)
    - [Step 1 — CSV Import and Column
      Separation](#step-1--csv-import-and-column-separation)
    - [Step 2 — Data Type and Format
      Standardization](#step-2--data-type-and-format-standardization)
    - [Step 3 — Duplicate EmployeeNumber
      Audit](#step-3--duplicate-employeenumber-audit)
    - [Step 4 — Missing Values Audit](#step-4--missing-values-audit)
    - [Step 5 — Constant Columns
      Audit](#step-5--constant-columns-audit)
    - [Step 6 — Data Validation and Quality
      Checks](#step-6--data-validation-and-quality-checks)
    - [Step 7 — Convert Working Data into an Excel
      Table](#step-7--convert-working-data-into-an-excel-table)
9.  [Phase 1 — Final Results](#phase-1--final-results)
10. [Excel Skills Demonstrated](#excel-skills-demonstrated)
11. [Next Steps](#next-steps)

------------------------------------------------------------------------

## Project Overview

This project explores employee data to understand workforce composition,
employee satisfaction, performance, compensation, work experience, and
attrition.

The project is being developed as an Excel-only portfolio case study.
The workflow begins with preserving the source data, preparing a working
copy, auditing data quality, validating values and categories, and
structuring the prepared data for analysis.

The first phase focuses on data reliability. Analysis and dashboard
development will follow in later phases.

## Project Objective

The main objective is to build an end-to-end HR analytics solution in
Microsoft Excel that can help examine:

- Workforce composition across departments, job roles, education
  fields, and demographic categories.
- Employee attrition and the overall attrition rate.
- Relationships between attrition and employee satisfaction,
  involvement, work-life balance, overtime, and experience.
- Salary and compensation patterns across different employee groups.
- Performance ratings and workforce characteristics.
- HR trends through PivotTables, charts, and an interactive dashboard.

A key goal is also to demonstrate practical Excel skills through a
documented workflow, including formulas, data validation checks, data
preparation techniques, PivotTables, visualizations, and dashboard
design.

## Business Questions

The project is intended to address questions such as:

1.  How many employees are included in the dataset?
2.  What are the average employee age and monthly income?
3.  How is the workforce distributed across departments and job roles?
4.  What is the overall employee attrition rate?
5.  How does attrition vary across age groups?
6.  How are work experience and monthly income associated with
    attrition?
7.  Which departments have higher employee attrition?
8.  How do job satisfaction, environment satisfaction, and work-life
    balance vary across employees?
9.  How are performance ratings distributed?
10. Which employee groups may require further HR investigation?

These questions will be explored in the analysis phases. The initial
data audit does not establish causal relationships.

## Data Source

**Dataset:** IBM HR Analytics Employee Attrition & Performance  
**Source platform:** Kaggle  
**Data type:** Fictional/synthetic employee data created by IBM data
scientists.

The dataset was designed to investigate factors associated with employee
attrition. It contains employee-level information, including
demographics, job details, compensation, satisfaction ratings, work
experience, and attrition status.

The dataset’s supplied coding information includes:

| Field                    | Code | Meaning       |
|:-------------------------|-----:|:--------------|
| Education                |    1 | Below College |
| Education                |    2 | College       |
| Education                |    3 | Bachelor      |
| Education                |    4 | Master        |
| Education                |    5 | Doctor        |
| EnvironmentSatisfaction  |    1 | Low           |
| EnvironmentSatisfaction  |    2 | Medium        |
| EnvironmentSatisfaction  |    3 | High          |
| EnvironmentSatisfaction  |    4 | Very High     |
| JobInvolvement           |    1 | Low           |
| JobInvolvement           |    2 | Medium        |
| JobInvolvement           |    3 | High          |
| JobInvolvement           |    4 | Very High     |
| JobSatisfaction          |    1 | Low           |
| JobSatisfaction          |    2 | Medium        |
| JobSatisfaction          |    3 | High          |
| JobSatisfaction          |    4 | Very High     |
| RelationshipSatisfaction |    1 | Low           |
| RelationshipSatisfaction |    2 | Medium        |
| RelationshipSatisfaction |    3 | High          |
| RelationshipSatisfaction |    4 | Very High     |
| PerformanceRating        |    1 | Low           |
| PerformanceRating        |    2 | Good          |
| PerformanceRating        |    3 | Excellent     |
| PerformanceRating        |    4 | Outstanding   |
| WorkLifeBalance          |    1 | Bad           |
| WorkLifeBalance          |    2 | Good          |
| WorkLifeBalance          |    3 | Better        |
| WorkLifeBalance          |    4 | Best          |

*Note: Add the exact Kaggle dataset URL to this section when finalizing
the public repository. The source URL was not included in the project
notes used to prepare this README.*

## Dataset Overview

| Attribute            |                Value |
|:---------------------|---------------------:|
| Employee records     |                1,470 |
| Original columns     |                   35 |
| Data grain           | One row per employee |
| Employee identifier  |       EmployeeNumber |
| Original data format |                  CSV |

The dataset contains the following 35 columns:

| Column | Field Name               | Description                               |
|:-------|:-------------------------|:------------------------------------------|
| A      | Age                      | Employee age                              |
| B      | Attrition                | Whether the employee left the company     |
| C      | BusinessTravel           | Business travel frequency                 |
| D      | DailyRate                | Daily rate                                |
| E      | Department               | Employee department                       |
| F      | DistanceFromHome         | Distance from home                        |
| G      | Education                | Education level code                      |
| H      | EducationField           | Field of education                        |
| I      | EmployeeCount            | Employee count field                      |
| J      | EmployeeNumber           | Employee identifier                       |
| K      | EnvironmentSatisfaction  | Environment satisfaction rating           |
| L      | Gender                   | Gender category                           |
| M      | HourlyRate               | Hourly rate                               |
| N      | JobInvolvement           | Job involvement rating                    |
| O      | JobLevel                 | Job level                                 |
| P      | JobRole                  | Employee job role                         |
| Q      | JobSatisfaction          | Job satisfaction rating                   |
| R      | MaritalStatus            | Marital status                            |
| S      | MonthlyIncome            | Monthly income                            |
| T      | MonthlyRate              | Monthly rate                              |
| U      | NumCompaniesWorked       | Number of companies previously worked for |
| V      | Over18                   | Over-18 indicator                         |
| W      | OverTime                 | Overtime status                           |
| X      | PercentSalaryHike        | Salary hike percentage                    |
| Y      | PerformanceRating        | Performance rating code                   |
| Z      | RelationshipSatisfaction | Relationship satisfaction rating          |
| AA     | StandardHours            | Standard hours field                      |
| AB     | StockOptionLevel         | Stock option level                        |
| AC     | TotalWorkingYears        | Total working years                       |
| AD     | TrainingTimesLastYear    | Training sessions last year               |
| AE     | WorkLifeBalance          | Work-life balance rating                  |
| AF     | YearsAtCompany           | Years at the company                      |
| AG     | YearsInCurrentRole       | Years in current role                     |
| AH     | YearsSinceLastPromotion  | Years since last promotion                |
| AI     | YearsWithCurrManager     | Years with current manager                |

## Workbook Structure

The workbook uses three worksheets:

| Worksheet      | Purpose                            |
|:---------------|:-----------------------------------|
| `Raw_Data`     | Preserves the original imported    
                  dataset without modifying it.       |
| `Working_Data` | Contains the working copy used for 
                  data preparation and validation.    |
| `Audit`        | Stores audit formulas, validation  
                  results, and data-quality checks.   |

Keeping the original dataset separate from the working copy provides
traceability and makes it possible to compare prepared data with the
original source.

## Project Roadmap

| Phase   | Description                         | Status    |
|:--------|:------------------------------------|:----------|
| Phase 1 | Data Cleaning & Preparation         | Completed |
| Phase 2 | Excel Formulas & Functions          | Planned   |
| Phase 3 | Pivot Tables & Analysis             | Planned   |
| Phase 4 | Advanced Excel Analytics            | Planned   |
| Phase 5 | Interactive HR Dashboard            | Planned   |
| Phase 6 | Business Insights & Recommendations | Planned   |

------------------------------------------------------------------------

# Phase 1 — Data Cleaning & Preparation

## Phase Objective

The objective of Phase 1 was to prepare a reliable dataset for further
HR analysis by:

- Separating the CSV data into individual columns.
- Standardizing data types and number formats.
- Checking employee identifier uniqueness.
- Checking for missing values.
- Identifying constant columns.
- Validating numeric ranges and logical relationships.
- Checking categorical values and category distributions.
- Converting the prepared data range into a structured Excel Table.

All checks were performed in Microsoft Excel using worksheet operations
and formulas.

## Step 1 — CSV Import and Column Separation

### Objective

The source CSV initially opened with all comma-separated values in a
single column. The data needed to be separated into the correct 35
columns.

### Method Used

Excel **Data → Text to Columns**.

### Implementation

1.  Preserved the original worksheet as `Raw_Data`.
2.  Duplicated the original worksheet and named the copy `Working_Data`.
3.  Selected the imported data in `Working_Data`.
4.  Opened **Data → Text to Columns**.
5.  Selected **Delimited**.
6.  Selected **Comma** as the delimiter.
7.  Kept the column data format as **General** during separation.
8.  Completed the wizard and confirmed that the dataset was separated
    into 35 columns.

### Result

The CSV data was successfully separated into 35 individual fields. The
original source worksheet remained preserved.

## Step 2 — Data Type and Format Standardization

### Objective

To ensure that text fields, numeric fields, and percentage values were
represented consistently and could be used correctly in later analysis.

### Method Used

Excel cell formatting and **Paste Special → Divide**.

### Implementation

- Text fields were retained as text.
- Numeric fields were formatted as Number with zero decimal places
  where appropriate.
- Education and satisfaction/rating codes remained numeric.
- `EmployeeNumber` was treated as an identifier, not as a measure.
- No date conversion was required because the dataset contains no date
  columns.
- No currency symbol was applied to rate and income fields because the
  dataset documentation used for the project did not specify a
  currency.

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

The original `PercentSalaryHike` values were whole numbers, such as 11
and 25. These values needed to be converted into actual percentage
values.

The following method was used:

1.  Entered `100` into an empty cell.
2.  Copied the cell containing 100.
3.  Selected the `PercentSalaryHike` column.
4.  Opened **Paste Special**.
5.  Selected the **Divide** operation.
6.  Applied Percentage Number Format to the column.

This divided every original value by 100. For example:

| Original Value | Stored Decimal | Percentage Display |
|---------------:|---------------:|-------------------:|
|             11 |           0.11 |                11% |
|             25 |           0.25 |                25% |

This ensured that Excel stored the values as real percentages rather
than simply displaying a percent sign after the original whole number.

### Result

The data types and formats were standardized. `PercentSalaryHike` was
converted into a true percentage field.

## Step 3 — Duplicate EmployeeNumber Audit

### Objective

To confirm that each employee has a unique identifier and that duplicate
employee IDs do not exist.

### Method Used

Excel `COUNTIF`.

### Implementation

1.  Copied the `EmployeeNumber` values from `Working_Data` into the
    `Audit` worksheet.
2.  Created the audit columns `EmployeeNumber` and `Occurrence_Count`.
3.  Entered the following formula in the occurrence-count column:

``` excel
=COUNTIF(Working_Data!$J$2:$J$1471;A2)
```

4.  Filled the formula down across all 1,470 employee records.
5.  Checked the occurrence counts.

### Result

| Check                          | Result |
|:-------------------------------|-------:|
| Employee records checked       |  1,470 |
| Unique EmployeeNumber values   |  1,470 |
| Duplicate employee identifiers |      0 |

All 1,470 employee identifiers occurred exactly once. No duplicate
`EmployeeNumber` values were found.

## Step 4 — Missing Values Audit

### Objective

To identify blank cells across all 35 columns.

### Method Used

Excel `COUNTBLANK`.

### Formula

The following formula pattern was used for each column:

``` excel
=COUNTBLANK(Working_Data!A2:A1471)
```

The formula was adapted across columns A to AI.

### Implementation

1.  Used the `Audit` worksheet to store the missing-value counts.
2.  Counted blank cells in each of the 35 columns, covering rows 2 to
    1471. 
3.  Filled the formula across the complete set of fields.
4.  Reviewed all results.

### Result

| Check                    | Result |
|:-------------------------|-------:|
| Employee records         |  1,470 |
| Columns checked          |     35 |
| Total data cells checked | 51,450 |
| Columns with blank cells |      0 |
| Missing cells detected   |      0 |

No blank cells were detected across the 1,470 employee records and 35
columns.

## Step 5 — Constant Columns Audit

### Objective

To identify fields that contain only one repeated value and therefore do
not distinguish between employees.

### Columns Checked

- `EmployeeCount` — column I
- `Over18` — column V
- `StandardHours` — column AA

### Methods and Formulas

Numeric columns were checked using `MIN`, `MAX`, and distinct-value
counting. Record counts were checked with `COUNTA`.

Examples of the formulas used:

``` excel
=MIN(Working_Data!I2:I1471)
=MAX(Working_Data!I2:I1471)
=COUNTA(UNIQUE(Working_Data!I2:I1471))
=COUNTA(Working_Data!I2:I1471)
```

For the text field `Over18`, the first value was retrieved with:

``` excel
=INDEX(Working_Data!V2:V1471;1)
```

The distinct category count was checked using:

``` excel
=COUNTA(UNIQUE(Working_Data!V2:V1471))
```

### Results

| Column        | Only Value | Unique Values | Records |
|:--------------|-----------:|--------------:|--------:|
| EmployeeCount |          1 |             1 |   1,470 |
| StandardHours |         80 |             1 |   1,470 |
| Over18        |          Y |             1 |   1,470 |

### Interpretation

All three fields contain a constant value across the dataset. They do
not provide variation for employee-level comparisons and will generally
be excluded from analytical visuals and comparisons. They were retained
in the source and working data for traceability.

## Step 6 — Data Validation and Quality Checks

### Objective

To validate numeric ranges, categorical values, category distributions,
and logical relationships between related fields.

The checks used Excel functions including:

- `MIN`
- `MAX`
- `COUNTIF`
- `COUNTA`
- `UNIQUE`
- `SUMPRODUCT`

The argument separator in the formulas below is a semicolon (`;`),
matching the Excel regional settings used during the project.

### 6.1 Numeric Range Validation

The following table summarizes the minimum, maximum, and invalid-record
results.

| Column                   | Excel Column | Minimum | Maximum |  Invalid
                                                                Records | Validation |
|:-------------------------|:------------:|--------:|--------:|--------:|:-----------|
| Age                      |      A       |      18 |      60 |       0 | Passed     |
| DailyRate                |      D       |     102 |   1,499 |       0 | Passed     |
| DistanceFromHome         |      F       |       1 |      29 |       0 | Passed     |
| MonthlyIncome            |      S       |   1,009 |  19,999 |       0 | Passed     |
| MonthlyRate              |      T       |   2,094 |  26,999 |       0 | Passed     |
| HourlyRate               |      M       |      30 |     100 |       0 | Passed     |
| PercentSalaryHike        |      X       |     11% |     25% |       0 | Passed     |
| JobLevel                 |      O       |       1 |       5 |       0 | Passed     |
| NumCompaniesWorked       |      U       |       0 |       9 |       0 | Passed     |
| TrainingTimesLastYear    |      AD      |       0 |       6 |       0 | Passed     |
| StockOptionLevel         |      AB      |       0 |       3 |       0 | Passed     |
| TotalWorkingYears        |      AC      |       0 |      40 |     0\* | Passed     |
| YearsAtCompany           |      AF      |       0 |      40 |     0\* | Passed     |
| YearsInCurrentRole       |      AG      |       0 |      18 |     0\* | Passed     |
| YearsSinceLastPromotion  |      AH      |       0 |      15 |     0\* | Passed     |
| YearsWithCurrManager     |      AI      |       0 |      17 |     0\* | Passed     |
| Education                |      G       |       1 |       5 |       0 | Passed     |
| EnvironmentSatisfaction  |      K       |       1 |       4 |       0 | Passed     |
| JobInvolvement           |      N       |       1 |       4 |       0 | Passed     |
| JobSatisfaction          |      Q       |       1 |       4 |       0 | Passed     |
| RelationshipSatisfaction |      Z       |       1 |       4 |       0 | Passed     |
| PerformanceRating        |      Y       |       3 |       4 |       0 | Passed     |
| WorkLifeBalance          |      AE      |       1 |       4 |       0 | Passed     |

\* For the five experience/tenure fields, the reported 0 invalid result
refers to the logical consistency checks described below. Their minimum
and maximum values were inspected; zero is valid and represents no
completed years in the relevant category.

For fields where non-positive values were not valid, checks included
formulas such as:

``` excel
=COUNTIF(Working_Data!S2:S1471;"<=0")
```

For coded fields with a valid range of 1 to 5:

``` excel
=COUNTIF(Working_Data!G2:G1471;"<1")+COUNTIF(Working_Data!G2:G1471;">5")
```

For a coded field with a valid range of 1 to 4:

``` excel
=COUNTIF(Working_Data!K2:K1471;"<1")+COUNTIF(Working_Data!K2:K1471;">4")
```

For `PercentSalaryHike`, the valid percentage range was checked from 0%
to 100%:

``` excel
=COUNTIF(Working_Data!X2:X1471;"<0")+COUNTIF(Working_Data!X2:X1471;">100")
```

All relevant range checks returned zero invalid records.

**Important interpretation notes:**

- The Age range of 18–60 reflects the observed dataset range used in
  the audit; it is not presented as a universal HR rule.
- The experience ranges reflect the observed data.
- Zero values in experience, companies worked, training, and
  stock-option fields were treated as valid where appropriate.
- No measurement unit was specified for `DistanceFromHome`; therefore,
  no unit such as kilometres or miles was assigned.
- No currency was specified for rate and income fields; therefore, no
  currency symbol or currency label was assumed.

### 6.2 Logical Consistency Checks for Experience Fields

Related tenure fields were checked to ensure that a more specific tenure
value did not exceed its parent value.

The following `SUMPRODUCT` formulas were used:

**YearsAtCompany must not exceed TotalWorkingYears**

``` excel
=SUMPRODUCT(--(Working_Data!AF2:AF1471>Working_Data!AC2:AC1471))
```

**YearsInCurrentRole must not exceed YearsAtCompany**

``` excel
=SUMPRODUCT(--(Working_Data!AG2:AG1471>Working_Data!AF2:AF1471))
```

**YearsSinceLastPromotion must not exceed YearsAtCompany**

``` excel
=SUMPRODUCT(--(Working_Data!AH2:AH1471>Working_Data!AF2:AF1471))
```

**YearsWithCurrManager must not exceed YearsAtCompany**

``` excel
=SUMPRODUCT(--(Working_Data!AI2:AI1471>Working_Data!AF2:AF1471))
```

### Results

| Logical Check                             | Invalid Records |
|:------------------------------------------|----------------:|
| YearsAtCompany \> TotalWorkingYears       |               0 |
| YearsInCurrentRole \> YearsAtCompany      |               0 |
| YearsSinceLastPromotion \> YearsAtCompany |               0 |
| YearsWithCurrManager \> YearsAtCompany    |               0 |

All four logical consistency checks returned zero invalid records across
the 1,470 employees.

### 6.3 Additional Numeric Distribution Checks

The following counts were also calculated to understand valid zero and
positive values.

| Column                | Minimum | Maximum | Zero Values |  Positive
                                                              Values |  Negative
                                                                         Values |
|:----------------------|--------:|--------:|------------:|---------:|---------:|
| NumCompaniesWorked    |       0 |       9 |         197 |    1,273 |        0 |
| TrainingTimesLastYear |       0 |       6 |          54 |    1,416 |        0 |
| StockOptionLevel      |       0 |       3 |         631 |      839 |        0 |
| JobLevel              |       1 |       5 |           0 |    1,470 |        0 |
| DistanceFromHome      |       1 |      29 |           0 |    1,470 |        0 |
| DailyRate             |     102 |   1,499 |           0 |    1,470 |        0 |
| HourlyRate            |      30 |     100 |           0 |    1,470 |        0 |
| MonthlyRate           |   2,094 |  26,999 |           0 |    1,470 |        0 |
| PercentSalaryHike     |     11% |     25% |           0 |    1,470 |        0 |

For these checks, formulas followed this pattern:

``` excel
=MIN(Working_Data!U2:U1471)
=MAX(Working_Data!U2:U1471)
=COUNTIF(Working_Data!U2:U1471;0)
=COUNTIF(Working_Data!U2:U1471;">0")
=COUNTIF(Working_Data!U2:U1471;"<0")
=COUNTA(Working_Data!U2:U1471)
```

The column reference was changed for each field.

### 6.4 Categorical Validation and Distribution

Categorical columns were checked against their expected values.
`COUNTIF` was used to count each expected category, `COUNTA` to count
records, and `UNIQUE` to identify the number of distinct categories.

A general formula pattern used for category counts was:

``` excel
=COUNTIF(Working_Data!C2:C1471;"Non-Travel")
```

The unique category count was calculated using:

``` excel
=COUNTA(UNIQUE(Working_Data!C2:C1471))
```

Unexpected category counts were calculated by subtracting the expected
number of categories from the observed unique count. For example, for a
field expected to contain three categories:

``` excel
=COUNTA(UNIQUE(Working_Data!C2:C1471))-3
```

#### BusinessTravel

| Category          | Employees |    Share |
|:------------------|----------:|---------:|
| Non-Travel        |       150 |   10.20% |
| Travel_Rarely     |     1,043 |   70.95% |
| Travel_Frequently |       277 |   18.84% |
| **Total**         | **1,470** | **100%** |

Unique categories: 3. Unexpected categories: 0.

#### Department

| Category               | Employees |    Share |
|:-----------------------|----------:|---------:|
| Sales                  |       446 |   30.34% |
| Research & Development |       961 |   65.37% |
| Human Resources        |        63 |    4.29% |
| **Total**              | **1,470** | **100%** |

Unique categories: 3. Unexpected categories: 0.

#### EducationField

| Category         | Employees |    Share |
|:-----------------|----------:|---------:|
| Life Sciences    |       606 |   41.22% |
| Medical          |       464 |   31.56% |
| Marketing        |       159 |   10.82% |
| Technical Degree |       132 |    8.98% |
| Other            |        82 |    5.58% |
| Human Resources  |        27 |    1.84% |
| **Total**        | **1,470** | **100%** |

Unique categories: 6. Unexpected categories: 0.

#### Gender

| Category  | Employees |    Share |
|:----------|----------:|---------:|
| Male      |       882 |   60.00% |
| Female    |       588 |   40.00% |
| **Total** | **1,470** | **100%** |

Unique categories: 2. Unexpected categories: 0.

#### JobRole

| Category                  | Employees |    Share |
|:--------------------------|----------:|---------:|
| Sales Executive           |       326 |   22.18% |
| Research Scientist        |       292 |   19.86% |
| Laboratory Technician     |       259 |   17.62% |
| Manufacturing Director    |       145 |    9.86% |
| Healthcare Representative |       131 |    8.91% |
| Manager                   |       102 |    6.94% |
| Sales Representative      |        83 |    5.65% |
| Research Director         |        80 |    5.44% |
| Human Resources           |        52 |    3.54% |
| **Total**                 | **1,470** | **100%** |

Unique categories: 9. Unexpected categories: 0.

#### MaritalStatus

| Category  | Employees |    Share |
|:----------|----------:|---------:|
| Single    |       470 |   31.97% |
| Married   |       673 |   45.78% |
| Divorced  |       327 |   22.24% |
| **Total** | **1,470** | **100%** |

Unique categories: 3. Unexpected categories: 0.

#### Attrition

| Category  | Employees |    Share |
|:----------|----------:|---------:|
| Yes       |       237 |   16.12% |
| No        |     1,233 |   83.88% |
| **Total** | **1,470** | **100%** |

Unique categories: 2. Unexpected categories: 0.

The overall attrition rate was calculated using:

``` excel
=COUNTIF(Working_Data!B2:B1471;"Yes")/COUNTA(Working_Data!B2:B1471)
```

The result was formatted as Percentage: **16.12%**.

#### OverTime

| Category  | Employees |    Share |
|:----------|----------:|---------:|
| Yes       |       416 |   28.30% |
| No        |     1,054 |   71.70% |
| **Total** | **1,470** | **100%** |

Unique categories: 2. Unexpected categories: 0.

#### Education

| Education Level | Code | Employees |    Share |
|:----------------|-----:|----------:|---------:|
| Below College   |    1 |       170 |   11.56% |
| College         |    2 |       282 |   19.18% |
| Bachelor        |    3 |       572 |   38.91% |
| Master          |    4 |       398 |   27.07% |
| Doctor          |    5 |        48 |    3.27% |
| **Total**       |      | **1,470** | **100%** |

Unique categories: 5. Invalid records outside the 1–5 range: 0.

#### EnvironmentSatisfaction

| Satisfaction Level | Code | Employees |    Share |
|:-------------------|-----:|----------:|---------:|
| Low                |    1 |       284 |   19.32% |
| Medium             |    2 |       287 |   19.52% |
| High               |    3 |       453 |   30.82% |
| Very High          |    4 |       446 |   30.34% |
| **Total**          |      | **1,470** | **100%** |

Unique categories: 4. Invalid records outside the 1–4 range: 0.

#### JobInvolvement

| Involvement Level | Code | Employees |    Share |
|:------------------|-----:|----------:|---------:|
| Low               |    1 |        83 |    5.65% |
| Medium            |    2 |       375 |   25.51% |
| High              |    3 |       868 |   59.05% |
| Very High         |    4 |       144 |    9.80% |
| **Total**         |      | **1,470** | **100%** |

Unique categories: 4. Invalid records outside the 1–4 range: 0.

#### JobSatisfaction

| Satisfaction Level | Code | Employees |    Share |
|:-------------------|-----:|----------:|---------:|
| Low                |    1 |       289 |   19.66% |
| Medium             |    2 |       280 |   19.05% |
| High               |    3 |       442 |   30.07% |
| Very High          |    4 |       459 |   31.22% |
| **Total**          |      | **1,470** | **100%** |

Unique categories: 4. Invalid records outside the 1–4 range: 0.

#### RelationshipSatisfaction

| Satisfaction Level | Code | Employees |    Share |
|:-------------------|-----:|----------:|---------:|
| Low                |    1 |       276 |   18.78% |
| Medium             |    2 |       303 |   20.61% |
| High               |    3 |       459 |   31.22% |
| Very High          |    4 |       432 |   29.39% |
| **Total**          |      | **1,470** | **100%** |

Unique categories: 4. Invalid records outside the 1–4 range: 0.

#### PerformanceRating

| Performance Rating | Code | Employees |    Share |
|:-------------------|-----:|----------:|---------:|
| Low                |    1 |         0 |    0.00% |
| Good               |    2 |         0 |    0.00% |
| Excellent          |    3 |     1,244 |   84.63% |
| Outstanding        |    4 |       226 |   15.37% |
| **Total**          |      | **1,470** | **100%** |

Unique categories: 2. Invalid records outside the 1–4 range: 0.

The minimum value was 3 and the maximum value was 4. The absence of
codes 1 and 2 is a property of this dataset’s distribution, not a
data-quality error.

#### WorkLifeBalance

| Work-Life Balance Level | Code | Employees |    Share |
|:------------------------|-----:|----------:|---------:|
| Bad                     |    1 |        80 |    5.44% |
| Good                    |    2 |       344 |   23.40% |
| Better                  |    3 |       893 |   60.75% |
| Best                    |    4 |       153 |   10.41% |
| **Total**               |      | **1,470** | **100%** |

Unique categories: 4. Invalid records outside the 1–4 range: 0.

### Categorical Audit Summary

| Column                   | Records | Unique Categories | Invalid / Unexpected |
|:-------------------------|--------:|------------------:|---------------------:|
| BusinessTravel           |   1,470 |                 3 |                    0 |
| Department               |   1,470 |                 3 |                    0 |
| EducationField           |   1,470 |                 6 |                    0 |
| Gender                   |   1,470 |                 2 |                    0 |
| JobRole                  |   1,470 |                 9 |                    0 |
| MaritalStatus            |   1,470 |                 3 |                    0 |
| Attrition                |   1,470 |                 2 |                    0 |
| OverTime                 |   1,470 |                 2 |                    0 |
| Education                |   1,470 |                 5 |                    0 |
| EnvironmentSatisfaction  |   1,470 |                 4 |                    0 |
| JobInvolvement           |   1,470 |                 4 |                    0 |
| JobSatisfaction          |   1,470 |                 4 |                    0 |
| RelationshipSatisfaction |   1,470 |                 4 |                    0 |
| PerformanceRating        |   1,470 |                 2 |                    0 |
| WorkLifeBalance          |   1,470 |                 4 |                    0 |

All 15 audited categorical fields contained only the expected categories
or valid coded values. No unexpected category or invalid code was
detected.

## Step 7 — Convert Working Data into an Excel Table

### Objective

To structure the prepared dataset as an Excel Table so that it can be
used more reliably in later formulas, PivotTables, and dashboard
components.

### Method Used

Excel **Format as Table** using the keyboard shortcut `Ctrl + T`.

### Implementation

1.  Selected a cell within the prepared data in `Working_Data`.
2.  Pressed `Ctrl + T`.
3.  Confirmed that the selected range included the complete dataset.
4.  Checked **My table has headers**.
5.  Created the Excel Table.
6.  Assigned the table name:

``` text
tbl_HR_Employees
```

### Result

The prepared dataset was converted into an Excel Table named
`tbl_HR_Employees`.

This provides structured references, automatic expansion when new rows
are added, and a consistent source for later Excel analysis.

------------------------------------------------------------------------

# Phase 1 — Final Results

The data preparation and audit phase has been completed.

| Audit Area                     | Result                              |
|:-------------------------------|:------------------------------------|
| Dataset size                   | 1,470 rows × 35 columns             |
| CSV separation                 | Completed                           |
| Data type and format           
 standardization                 | Completed                           |
| EmployeeNumber duplicate check | 0 duplicates                        |
| Missing value check            | 0 blank cells                       |
| Constant columns identified    | 3                                   |
| Numeric range checks           | Completed; no invalid values        
                                  detected in the checks performed     |
| Experience logical consistency 
 checks                          | 0 violations across 4 checks        |
| Categorical validation         | 15 fields checked; 0                
                                  unexpected/invalid values            |
| PercentSalaryHike conversion   | Converted to true percentage values |
| Excel Table                    | Created as `tbl_HR_Employees`       |

### Constant Fields Identified

The following fields contain only one value across all 1,470 records:

- `EmployeeCount` = 1
- `StandardHours` = 80
- `Over18` = Y

They have been identified as non-discriminating fields for most employee
comparisons. They remain in the prepared dataset for traceability.

### Key Dataset Observations from the Audit

These are descriptive observations from the preparation stage, not
conclusions about causes:

- The overall recorded attrition rate is 16.12% (237 employees).
- Research & Development is the largest department, with 961 employees
  (65.37%).
- Bachelor is the most common education level, with 572 employees
  (38.91%).
- Travel_Rarely is the most common business travel category, with
  1,043 employees (70.95%).
- Excellent is the most common performance rating, representing 84.63%
  of employees.
- Better is the most common work-life balance rating, representing
  60.75% of employees.

## Excel Skills Demonstrated

Phase 1 demonstrates practical use of the following Excel capabilities:

- CSV import preparation and **Text to Columns**.
- Worksheet duplication and preservation of raw source data.
- Cell data type and number-format standardization.
- **Paste Special → Divide** for converting whole-number percentage
  values into true percentages.
- `COUNTIF` for duplicate detection and category counts.
- `COUNTBLANK` for missing-value audits.
- `MIN` and `MAX` for range validation.
- `COUNTA` for record counting.
- `UNIQUE` for distinct category identification.
- `INDEX` for retrieving a value from a range.
- `SUMPRODUCT` for row-by-row logical consistency checks.
- Percentage calculations and percentage number formatting.
- Excel Table creation using `Ctrl + T`.
- Structured Excel data organization and audit documentation.

## Next Steps

The next phases will build on the prepared table:

1.  **Phase 2 — Excel Formulas & Functions:** Develop analytical
    calculations using Excel functions and structured references.
2.  **Phase 3 — Pivot Tables & Analysis:** Explore employee
    composition, attrition, satisfaction, compensation, and performance
    through PivotTables.
3.  **Phase 4 — Advanced Excel Analytics:** Perform deeper comparisons
    and identify patterns across employee groups.
4.  **Phase 5 — Interactive HR Dashboard:** Build an interactive
    dashboard with KPI cards, PivotCharts, filters, and slicers.
5.  **Phase 6 — Business Insights & Recommendations:** Summarize
    findings and develop evidence-based HR recommendations.

------------------------------------------------------------------------

## Notes on Interpretation

- This is a fictional/synthetic dataset. Findings describe the dataset
  and should not be represented as verified facts about a real
  organization.
- Descriptive distributions and group comparisons do not, by
  themselves, establish causation.
- Currency and measurement units were not assumed where the dataset
  documentation did not specify them.
- Observed minimum and maximum values are reported as dataset audit
  results, not universal HR thresholds.
- The README documents the methods and results completed in Phase 1.
  Later phases should be added as they are actually completed.
