# HR Data Cleaning & Employee Analytics using Excel

## Project Overview

This project focuses on cleaning and preparing a **messy HR employee dataset** using **Microsoft Excel**, followed by deriving key HR analytics metrics such as **Age**, **Tenure**, **Employee Status**, and **Salary Imputation**.

The dataset intentionally contained common real-world data quality issues, and the goal was to simulate how HR analysts clean, validate, and prepare workforce data for reporting and analysis.

---

## Dataset Description

The dataset includes the following employee-related fields:

* EmployeeID
* FirstName
* LastName
* EmployeeName (derived)
* DateOfBirth
* Gender
* Department
* Position
* Salary
* StartDate
* EndDate

---

## Data Cleaning & Preparation Steps

### 1️.Column Separation

* Converted raw CSV-style data into structured columns using **Text to Columns**.

### 2️.Date Standardization

* Standardized all date fields (`DateOfBirth`, `StartDate`, `EndDate`) into a consistent **YYYY-MM-DD** format.
* Ensured all dates were stored as valid Excel date values.

### 3️.Handling Missing Values

* Created a **DOB_Missing_Flag** to identify employees with missing date of birth.
* Retained missing salary values in the original column to preserve raw data integrity.

### 4️.Gender Standardization

* Standardized gender values (e.g., `M`, `F`) into consistent labels (`Male`, `Female`) using controlled replacement.

### 5️.Name Consolidation

* Created a derived **EmployeeName** column by safely combining FirstName and LastName while preserving original columns.

---

## Derived Metrics & Formulas Used

### Age Calculation

Calculated employee age using completed years:

```excel
=IF(E2="", "", DATEDIF(E2, TODAY(), "Y"))
```

---

### Salary Imputation (Department Median)

For analytical purposes only, missing salary values were imputed using the **median salary by department**, without overwriting original data:

```excel
=IF(K13="", MEDIAN(IF($I$2:$I$41=I13, $K$2:$K$41)), K13)
```

*(Array formula confirmed using Ctrl + Shift + Enter)*

---

### Tenure Calculation (Years)

Calculated tenure based on StartDate and EndDate, accounting for active employees:

```excel
=IF(N2="", "", DATEDIF(N2, IF(O2="", TODAY(), O2), "Y"))
```

---

### Tenure Calculation (Years & Months)

Formatted tenure for HR-friendly reporting:

```excel
=IF(N2="","",DATEDIF(N2,IF(O2="",TODAY(),O2),"Y"))&" yrs "&DATEDIF(N2,IF(O2="",TODAY(),O2),"YM")&" mon"
```

---

### Employee Status Identification

Identified active vs exited employees based on EndDate:

* **Active** → EndDate is blank
* **Exited** → EndDate is present

---

## Key Learnings

* Learned to handle messy HR datasets realistically
* Used `DATEDIF` for the first time to calculate age and tenure
* Understood Excel quirks related to date formatting and array formulas
* Applied HR best practices by preserving raw data and using derived columns for analysis

---

## Tools Used

* Microsoft Excel
* Excel formulas & array formulas
* Data formatting & validation techniques

---

## Future Enhancements

* Build HR dashboards (Headcount, Attrition, Tenure distribution)
* Convert analysis to Power BI
* Perform department-wise attrition analysis

---

## Disclaimer

This dataset is **synthetic** and created for **learning and practice purposes only**.
