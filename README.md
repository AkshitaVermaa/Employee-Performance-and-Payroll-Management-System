# Employee-Performance-and-Payroll-Management-System
<div align="center">

# 📊 Employee Payroll & HR Analytics Dashboard

**An interactive Excel dashboard that turns 3 years of payroll data into clear HR insights.**

![Excel](https://img.shields.io/badge/Microsoft%20Excel-217346?style=for-the-badge&logo=microsoftexcel&logoColor=white)
![PivotTables](https://img.shields.io/badge/PivotTables-Slicers%20%26%20Timeline-0078D4?style=for-the-badge)
![Records](https://img.shields.io/badge/Records-1%2C601-orange?style=for-the-badge)
![Data](https://img.shields.io/badge/Data-Synthetic-lightgrey?style=for-the-badge)

[Overview](#-overview) · [Key Metrics](#-key-metrics) · [Dashboard](#-dashboard) · [Workbook](#-workbook-structure) · [Cleaning](#-data-cleaning) · [Insights](#-insights) · [Usage](#-how-to-use)

</div>

---

## 🎯 Overview

This project analyses monthly payroll records for **50 employees** from **Jan 2023 to Dec 2025**. It covers the full analyst workflow: cleaning raw data, calculating KPIs, building PivotTables, and presenting everything in an interactive dashboard with slicers and a month timeline.

| 🏢 Departments | 📍 Locations | 💼 Job Roles | 🗓️ Period |
|:---:|:---:|:---:|:---:|
| 5 | 4 | 10 | 36 months |

> 🔒 **Dataset note:** All employee names and figures are fictional (synthetic), created for portfolio and learning purposes.

---

## 📈 Key Metrics

| 💰 Total Net Payroll | 👤 Avg Net Salary | 🎁 Total Bonus | ⏱️ Overtime Hours |
|:---:|:---:|:---:|:---:|
| **₹67.43 M** | **₹42,118** | **₹2.53 M** | **4,654** |

| 📅 Attendance Rate | ⭐ Avg Performance | 🧾 Records | 👥 Employees |
|:---:|:---:|:---:|:---:|
| **92.6%** | **3.50 / 5** | **1,601** | **50** |

<sub>Currency shown as ₹ because all offices are in India; the workbook itself does not state one.</sub>

**Net payroll by year:** 2023 → ₹18.87 M · 2024 → ₹23.33 M · 2025 → ₹25.23 M

---

## 🖥️ Dashboard

> 📸 
>
> <img width="1920" height="1080" alt="image" src="https://github.com/user-attachments/assets/8ff92a6f-dd59-42b0-999c-8cef5be258b3" />


**What's on it**

- 🔢 **KPI cards:** Total Net Payroll, Average Net Salary, Employee Records, Average Attendance, Total Overtime
- 📊 **6 charts:** performance (pie), average attendance, employee headcount, monthly trend (line), payroll by job role, net payroll over time
- 🎛️ **Interactive filters:** Department slicer, Location slicer, Month timeline

---

## 🗂️ Workbook Structure

| Sheet | Purpose |
|---|---|
| 🧱 `Raw_Data` | Original, untouched data (1,610 records with duplicates, blanks and messy text) |
| 🧹 `Cleaned_Data` | Cleaned dataset (1,601 records), the source table `PayrollData` |
| 🎯 `KPI_Metrics` | Headline KPIs using structured-reference formulas |
| 🔄 `Pivot_Table` | PivotTables feeding the charts and KPI cards |
| 📊 `Dashboard` | Final presentation view with slicers and timeline |
| 🏆 `Performance_Payroll` | Department-wise performance, payroll, bonus, deductions, attendance |
| 📖 `Column_Guide` | Data dictionary |
| 🤖 `AI_Chatbot` / `Chat_Log` | Experimental "Ask Gemini" layout and log (see [Notes](#-notes)) |

<details>
<summary><b>📖 Data dictionary (click to expand)</b></summary>

<br>

| Column | Description |
|---|---|
| `Employee_ID` | Unique employee code; repeats across monthly records |
| `Employee_Name` | Fictional employee name |
| `Department` | Employee department |
| `Location` | Office location |
| `Job_Role` | Employee job role |
| `Joining_Date` | Date the employee joined |
| `Month` | Monthly record date |
| `Year` | Year of the record |
| `Working_Days` | Total working days in the month |
| `Present_Days` | Days the employee was present |
| `Leave_Days` | Days of approved leave |
| `Monthly_Salary` | Fixed monthly salary |
| `Overtime_Hours` | Overtime hours worked |
| `Bonus` | Monthly bonus amount |
| `Gross_Salary` | Salary + bonus + overtime pay |
| `Deduction` | Total monthly deductions |
| `Net_Salary` | Gross salary − deduction |
| `Performance_Score` | Monthly score from 1 to 5 |

</details>

---

## 🧹 Data Cleaning

1. 🧱 Kept the original data untouched in `Raw_Data`
2. ✂️ Standardised text with `PROPER(TRIM())`, fixing values like `" MARKETING "` and `" MUMBAI "`
3. 🗑️ Removed duplicate/invalid records (1,610 → 1,601 rows)
4. 🔧 Handled 10 blank `Overtime_Hours` values
5. 📋 Converted the result into the Excel Table `PayrollData` so formulas and PivotTables update automatically

---

## 💡 Insights

- 🏦 **Finance and Marketing** make up about half of net payroll (≈ ₹35.8 M of ₹67.4 M)
- ⭐ **Performance is steady** across departments (3.39–3.55): HR is highest, Sales lowest
- 📅 **Attendance is consistent** at about 92–93% in every department
- 📈 **Payroll grew ~34%** from 2023 to 2025 (₹18.9 M → ₹25.2 M), partly because 2023 has fewer records (454 vs 601 in 2025)

---

## 🛠️ Excel Skills Demonstrated

`Excel Tables` · `Structured References` · `PivotTables & PivotCharts` · `Slicers & Timeline` · `GETPIVOTDATA` · `SUMPRODUCT / COUNTIF` · `PROPER / TRIM` · `Data Validation` · `Dashboard Design`

---

## 🚀 How to Use

1. Download `Employee_Payroll_Presentation.xlsx`
2. Open it in **Microsoft Excel** (desktop). Slicers and timelines don't work in Google Sheets or LibreOffice
3. Go to the **Dashboard** sheet and use the slicers and timeline to filter
4. After changing data in `Cleaned_Data`, click **Data → Refresh All**

---

## 📝 Notes

- The `AI_Chatbot` sheet is a layout for asking preset questions to a Gemini model. The API key cell is blank and the `.xlsx` has no macro, so connecting it needs extra setup (VBA / Office Script / Power Query) and your own key. ⚠️ **Never commit an API key to GitHub.**

---

## 📁 Repository Structure

```
├── Employee_Payroll_Presentation.xlsx   # Main workbook
├── README.md
└── screenshots/                         # Add dashboard screenshots here
```

---

<div align="center">

### 👤 Author

**Akshita Verma**
[LinkedIn](www.linkedin.com/in/verma-akshita)

⭐ *If you found this project useful, give it a star!*

</div>
