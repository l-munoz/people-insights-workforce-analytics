# Workforce Health, Retention & Absence Analytics (People Insights)

An end-to-end People Analytics portfolio project built with **Excel, Power Query (M), and Power BI (DAX)** to transform multi-source HRIS and time-tracking exports into reliable workforce insights.

---

## 1. Business Context & Objectives
People & Culture teams rely on accurate, standardized workforce metrics to monitor organizational health, plan team capacity, and identify retention risks early. This project simulates a real-world People Insights reporting workflow by:
1. Ingesting raw employee master data (`hr_employees_raw.csv`) and monthly time-tracking logs (`hr_attendance_monthly.csv`).
2. Executing automated data-quality checks and transformations in **Power Query**.
3. Modeling time-intelligence calculations in **DAX** (Active Headcount, Monthly Turnover %, Absence Rate %, Overtime Trends).
4. Delivering an executive-ready **Power BI** dashboard with Row-Level Security (RLS) design principles.

---

## 2. Repository Structure
```text
├── data/
│   ├── raw/
│   │   ├── hr_employees_raw.csv          # Raw HRIS employee master table (251 rows)
│   │   └── hr_attendance_monthly.csv     # Monthly time, absence & overtime logs (4,058 rows)
│   └── cleaned/
│       └── hr_employees_cleaned.xlsx     # Validated & standardized employee table
├── power-query/
│   └── clean_employees.pq                # Power Query M-code transformation script
├── power-bi/ 
│   └── Workforce_Insights_Dashboard.pbix # Interactive Power BI report & data model (23 DAX measures)
├── assets/
│   ├── page1_overview.png                # Page 1 high-resolution dashboard screenshot
│   └── page2_capacity_absence.png        # Page 2 high-resolution dashboard screenshot
└── README.md
```

---

## 3. Data-Quality Audit & Cleaning Log
Before building visuals, source exports were audited in Excel and cleaned via **Power Query** (`power-query/clean_employees.pq`) to ensure single-source-of-truth integrity:

| Issue ID | Table & Column | Anomaly Detected | Root Cause & Remediation |
| :--- | :--- | :--- | :--- |
| **DQ-01** | `hr_employees_raw` (`Employee_ID`) | Duplicate employee record (`EMP-1021` appeared twice) | Applied `Table.Distinct` on `Employee_ID` to prevent double-counting headcount and payroll. |
| **DQ-02** | `hr_employees_raw` (`Location`) | Trailing whitespace (`"Lisbon "` vs `"Lisbon"`) | Applied `Text.Trim` so Lisbon employees aggregate into a single location category. |
| **DQ-03** | `hr_employees_raw` (`Hire_Date`, `Termination_Date`) | Mixed date delimiters (`YYYY/MM/DD` and `YYYY-MM-DD`) | Standardized separators with `Table.ReplaceValue` before enforcing strict `Date` data types. |

---

## 4. Data Dictionary & Data Model

### Table 1: `Employees` (`hr_employees_raw.csv` — Dimension, 250 Unique Rows)

| Column Name | Data Type | Description |
| :--- | :--- | :--- |
| `Employee_ID` | Text (PK) | Unique employee identifier (`EMP-1001` to `EMP-1250`). |
| `Department` | Text | Functional unit (`Digital Engineering`, `Product & UX`, `Data & Analytics`, `People & Culture`, `Finance & Operations`). |
| `Location` | Text | Primary work hub (`Lisbon`, `Braga`, `Remote (Portugal)`). |
| `Contract_Type` | Text | Employment agreement (`Permanent (Sem Termo)`, `Fixed-Term (12m)`, `Intern / Working Student`). |
| `Gender` | Text | Self-reported gender identity (`Female`, `Male`, `Non-Binary / Prefer not to say`). |
| `Hire_Date` | Date | Official onboarding start date (`2021-01-15` to `2026-11-30`). |
| `Termination_Date` | Date | Official offboarding date (`BLANK` if currently active). |
| `Employment_Status` | Text | Current status (`Active` or `Terminated`). |
| `Separation_Reason` | Text | Voluntary vs. Involuntary exit classification (`Voluntary - Career Growth`, `Voluntary - Compensation/Relocation`, `Involuntary - End of Fixed-Term`, `Involuntary - Performance/Restructuring`). |
| `Annual_Gross_Salary_EUR` | Integer | Annual gross base compensation in Euros. |
| `Engagement_Score_5pt` | Decimal | Latest pulse survey engagement rating (1.0 to 5.0 scale). |

### Table 2: `Attendance` (`hr_attendance_monthly.csv` — Fact, 4,058 Rows)

| Column Name | Data Type | Description |
| :--- | :--- | :--- |
| `Month` | Date (FK) | First day of the reporting month (`2025-01-01` to `2026-11-01`), linked to `Calendar[Date]`. |
| `Employee_ID` | Text (FK) | Foreign key linking to `Employees[Employee_ID]`. |
| `Scheduled_Hours` | Decimal | Standard contractual working hours for the month. |
| `Vacation_Hours` | Decimal | Approved annual leave / holiday hours taken. |
| `Sick_Absence_Hours` | Decimal | Unplanned medical / sick leave hours recorded. |
| `Overtime_Hours` | Decimal | Extra hours logged beyond scheduled capacity. |

### Table 3: `Calendar` (DAX Date Dimension — `2021-01-01` to `2026-12-31`)

| Column Name | Data Type | Description |
| :--- | :--- | :--- |
| `Date` | Date (PK) | Continuous daily calendar date (marked as Date Table). |
| `Year` | Integer | Calendar year (`2021`–`2026`), filtered to `2025–2026` in report slicers. |
| `Month Number` | Integer | Numeric month (`1`–`12`), used to sort `Month Name` chronologically. |
| `Month Name` | Text | Abbreviated month label (`Jan`–`Dec`). |
| `Year-Month` | Text | Year-month period key (`YYYY-MM`) for longitudinal trend axes. |
| `Quarter` | Text | Calendar quarter (`Q1`–`Q4`). |

### Star Schema Relationships & Modeling Notes
* **Active Relationships:**
  * `Employees[Employee_ID]` (`1`) $\rightarrow$ `Attendance[Employee_ID]` (`*`)
  * `Calendar[Date]` (`1`) $\rightarrow$ `Attendance[Month]` (`*`)
* **Point-in-Time Design:** `Hire_Date` and `Termination_Date` are intentionally left unlinked to `Calendar[Date]` so DAX measures evaluate active workforce snapshots across every month rather than filtering exclusively to hire or exit dates.

---

## 5. Core KPI Definitions & DAX Logic (`_Measures`)

All 17 DAX measures are centralized in a dedicated `_Measures` table:

### Core Workforce & Retention KPIs
* **`Active Headcount`:** Total employees employed as of the last day of the selected period (`Hire_Date <= SelectedDate` and `Termination_Date` is blank or `> SelectedDate`).
* **`New Hires`:** Count of employees whose `Hire_Date` falls between `MIN('Calendar'[Date])` and `MAX('Calendar'[Date])`.
* **`Separations`:** Count of employees whose `Termination_Date` falls between `MIN('Calendar'[Date])` and `MAX('Calendar'[Date])`.
* **`Turnover Rate %`:** Separations during the period divided by average headcount (`(Start Headcount + End Headcount) / 2`).
* **`Voluntary Turnover Rate %`:** Separates employee-initiated resignations (`LEFT('Employees'[Separation_Reason], 9) = "Voluntary"`) divided by average headcount.
* **`Avg Engagement Score`:** Average `Engagement_Score_5pt` across active employees as of `MAX('Calendar'[Date])`.

### Capacity, Absence & Overtime KPIs
* **`Total Scheduled Hours`:** `SUM('Attendance'[Scheduled_Hours])`.
* **`Total Vacation Hours`:** `SUM('Attendance'[Vacation_Hours])`.
* **`Total Sick Hours`:** `SUM('Attendance'[Sick_Absence_Hours])`.
* **`Total Overtime Hours`:** `SUM('Attendance'[Overtime_Hours])`.
* **`Absence Rate %`:** `DIVIDE([Total Sick Hours], [Total Scheduled Hours], 0)`.
* **`Overtime Ratio %`:** `DIVIDE([Total Overtime Hours], [Total Scheduled Hours], 0)`.

### Dynamic UI & Conditional Formatting Measures
* **`Absence Font Color`:** Compares each department's `[Absence Rate %]` against `CALCULATE([Absence Rate %], ALL('Employees'[Department]))`, dynamically returning `#E2231A` (Signal Red) for departments above the active slice average and `#222222` otherwise.
* **`Dynamic Header Subtitle`:** Concatenates active slicer selections (`Year`, `Location`, `Department`) via `ISFILTERED`, `SELECTEDVALUE`, and `CONCATENATEX` into the top report banner.
* **`Sub Active Headcount` / `Sub New Hires` / `Sub Turnover Rate` / `Sub Voluntary Turnover` / `Sub Engagement Score` / `Sub Absence Rate` / `Sub Overtime Ratio` / `Sub Sick Hours` / `Sub Vacation Hours`:** `fx`-bound DAX text measures displaying dynamic counts, dates, and active filter context on every KPI card.

---

## 6. Dashboard Preview & Portfolio Hub
* **Live Portfolio Case Study (Notion): (https://app.notion.com/p/Luis-Mu-oz-People-Insights-Data-Analytics-Portfolio-44095cff9ef1809eae3dc2e064981306?source=copy_link)**
* **Dashboard Preview:**
  > 🎥 **[Watch the Interactive Dashboard Walkthrough (Loom / Video Demo)](https://www.loom.com/share/5e4a6954d0a946f1a4b109091b6bf29b)**
* **Dashboard Screenshots:**
  * *Page 1: Executive Workforce Overview* (Active Headcount, Monthly Turnover %, Demographics, Contract Mix)
    ![Executive Workforce Overview](https://github.com/l-munoz/people-insights-workforce-analytics/blob/main/assets/page1_overview.png)
  * *Page 2: Capacity, Absence & Overtime Trends* (Departmental Absence Rates, Vacation Seasonality, Overtime Hotspots)
    ![Capacity, Absence & Overtime Trends](https://github.com/l-munoz/people-insights-workforce-analytics/blob/main/assets/page2_capacity_absence.png)

---

## 7. Governance & Confidentiality Note
All datasets in this repository are **100% synthetic** and generated specifically for portfolio demonstration purposes. No real employee or company records are used.

