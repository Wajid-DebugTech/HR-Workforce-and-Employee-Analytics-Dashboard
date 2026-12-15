# Power BI Build Guide - HR Workforce & Employee Analytics Dashboard

**Already built:** `HR_Workforce_Analytics_Dashboard.pbix` is the finished dashboard (8 pages, the measures below, relationships as described). Its editable source is `PBIP_Project/`. If the CSV folder moves, change the `DataFolder` parameter (Home > Transform data > Edit parameters) and refresh. This guide documents how it is built, or lets you rebuild it by hand.

Data: the 9 CSV files in `PowerBI_Data/` (created by `HR_Workforce_Analytics.ipynb`).
As-of date of the data: **28 Feb 2019**. Default report period: **last 12 months (1 Mar 2018 - 28 Feb 2019)**.

---

## 1. Load the data

Home > Get data > Text/CSV. Load all 9 files. In Power Query make sure these columns are **Date** type:

| Table | Date columns |
|---|---|
| Fact_Employee | HireDate, TerminationDate, BirthDate, LastReviewDate |
| Fact_Headcount_Monthly | MonthEnd |
| Dim_Date | Date, MonthEndDate |

Everything else keeps the type Power BI detects. IDs should be Whole number. `Ref_Annual_Movement` is only a check table.

## 2. Model (Model view)

Mark **Dim_Date** as the date table (Table tools > Mark as date table > `Date`).

| From (one) | To (many) | Active | Cross-filter |
|---|---|---|---|
| Dim_Department[DeptID] | Fact_Employee[DeptID] | Yes | Single |
| Dim_Position[PositionID] | Fact_Employee[PositionID] | Yes | Single |
| Dim_Manager[ManagerID] | Fact_Employee[ManagerID] | Yes | Single |
| Dim_RecruitmentSource[SourceID] | Fact_Employee[SourceID] | Yes | Single |
| Dim_ExitReason[ExitReasonID] | Fact_Employee[ExitReasonID] | Yes | Single |
| Fact_Employee[EmpID] | Fact_Headcount_Monthly[EmpID] | Yes | Single |
| Dim_Date[Date] | Fact_Headcount_Monthly[MonthEnd] | Yes | Single |
| Dim_Date[Date] | Fact_Employee[HireDate] | **No** | Single |
| Dim_Date[Date] | Fact_Employee[TerminationDate] | **No** | Single |

Do **not** create a relationship between Dim_Department and Dim_Position (Dim_Position has a DeptID column only for reference; a link would create two paths to Fact_Employee). Leave `Ref_Annual_Movement` unrelated.

**Why the two inactive date relationships:** one date slicer must mean "hired in the period" for hires and "left in the period" for exits, while headcount means "on the payroll at the end of the period". Headcount comes from the monthly snapshot table; hires and exits switch on the right date column with `USERELATIONSHIP`. This keeps the three numbers separate, as the assignment requires.

### Column settings

| Column | Setting |
|---|---|
| Fact_Employee[AgeGroup] | Sort by `AgeGroupSort` |
| Fact_Employee[AgeGroupAtHire] | Sort by `AgeGroupAtHireSort` (use this one for attrition by age; AgeGroup is age on the last day of employment or 28 Feb 2019) |
| Fact_Employee[TenureBand] | Sort by `TenureBandSort` |
| Fact_Employee[SalaryBand] | Sort by `SalaryBandSort` |
| Fact_Employee[RiskLevel] | Sort by `RiskLevelSort` |
| Fact_Employee[PerformanceScore] | Sort by `PerformanceScoreNum` |
| Dim_Date[MonthName], [MonthShort] | Sort by `MonthNumber` |
| All ID columns and sort helper columns | Hide in report view; Summarization = Don't summarize |

## 3. Measures

Create a blank table `_Measures` (Enter data) and add these measures. Format: counts = whole number, rates = percentage 1 decimal, salary = currency 0 decimals.

### Headcount (snapshot) and movements (period)

```DAX
Total Employees =
CALCULATE ( COUNTROWS ( Fact_Headcount_Monthly ), LASTDATE ( Fact_Headcount_Monthly[MonthEnd] ) )

New Hires =
CALCULATE ( COUNTROWS ( Fact_Employee ),
    USERELATIONSHIP ( Dim_Date[Date], Fact_Employee[HireDate] ) )

Employees Exited =
CALCULATE ( COUNTROWS ( Fact_Employee ), Fact_Employee[IsExit] = 1,
    USERELATIONSHIP ( Dim_Date[Date], Fact_Employee[TerminationDate] ) )

Voluntary Exits =
CALCULATE ( [Employees Exited], Fact_Employee[ExitType] = "Voluntary" )

Net Change = [New Hires] - [Employees Exited]
```

`Total Employees` is the headcount at the **last month-end inside the selected dates**, so with the default slicer it is 207 (28 Feb 2019), and on a monthly axis it shows month-end headcount.

### Attrition and retention

```DAX
Employee Months = COUNTROWS ( Fact_Headcount_Monthly )

Average Headcount =
DIVIDE ( [Employee Months], DISTINCTCOUNT ( Fact_Headcount_Monthly[MonthEnd] ) )

Attrition Rate =
DIVIDE ( [Employees Exited], [Average Headcount] )

Annualised Attrition % =
DIVIDE ( [Employees Exited], [Employee Months] / 12 )

Opening Date = EOMONTH ( MIN ( Dim_Date[Date] ), -1 )

Opening Headcount =
VAR OpeningDate = [Opening Date]
RETURN
    CALCULATE ( COUNTROWS ( Fact_Headcount_Monthly ), ALL ( Dim_Date ),
        Fact_Headcount_Monthly[MonthEnd] = OpeningDate )

Exits From Opening Group =
VAR OpeningDate = [Opening Date]
RETURN
    CALCULATE ( [Employees Exited], Fact_Employee[HireDate] <= OpeningDate )

Retention Rate =
DIVIDE ( [Opening Headcount] - [Exits From Opening Group], [Opening Headcount] )

Company Attrition Rate =
CALCULATE ( [Annualised Attrition %],
    REMOVEFILTERS ( Dim_Department ), REMOVEFILTERS ( Dim_Position ), REMOVEFILTERS ( Dim_Manager ),
    REMOVEFILTERS ( Dim_RecruitmentSource ), REMOVEFILTERS ( Dim_ExitReason ), REMOVEFILTERS ( Fact_Employee ) )

Attrition Colour =
IF ( [Annualised Attrition %] > [Company Attrition Rate], "#C8553D", "#2E5E8C" )
```

* `Attrition Rate` = exits / average month-end headcount in the period (KPI card, last 12 months).
* `Annualised Attrition %` = exits / employee-years. Use it on every chart that compares segments or uses a period longer or shorter than 12 months. It equals `Attrition Rate` for a 12-month period.
* `Retention Rate` only has a value when the date slicer starts after January 2006 (needs an opening month-end); with no date filter it is blank, which is correct.

### Current-employee measures (snapshot, not affected by the date slicer)

```DAX
Current Employees =
CALCULATE ( COUNTROWS ( Fact_Employee ), Fact_Employee[IsActive] = 1 )

Average Salary =
CALCULATE ( AVERAGE ( Fact_Employee[Salary] ), Fact_Employee[IsActive] = 1 )

Annual Payroll =
CALCULATE ( SUM ( Fact_Employee[Salary] ), Fact_Employee[IsActive] = 1 )

Average Tenure (Years) =
CALCULATE ( AVERAGE ( Fact_Employee[TenureYears] ), Fact_Employee[IsActive] = 1 )

Average Performance Score =
CALCULATE ( AVERAGE ( Fact_Employee[PerformanceScoreNum] ), Fact_Employee[IsActive] = 1 )

Low Performer % =
DIVIDE (
    CALCULATE ( COUNTROWS ( Fact_Employee ), Fact_Employee[IsActive] = 1, Fact_Employee[PerformanceScoreNum] <= 2 ),
    [Current Employees] )

Absenteeism Rate % =
DIVIDE ( CALCULATE ( AVERAGE ( Fact_Employee[AbsenteeismRate] ), Fact_Employee[IsActive] = 1 ), 100 )

Average Absence Days =
CALCULATE ( AVERAGE ( Fact_Employee[Absences] ), Fact_Employee[IsActive] = 1 )

Average Satisfaction =
CALCULATE ( AVERAGE ( Fact_Employee[SatisfactionScore] ), Fact_Employee[IsActive] = 1 )

Average Engagement =
CALCULATE ( AVERAGE ( Fact_Employee[EngagementScore] ), Fact_Employee[IsActive] = 1 )

Development Participation % =
DIVIDE (
    CALCULATE ( COUNTROWS ( Fact_Employee ), Fact_Employee[IsActive] = 1, Fact_Employee[HasSpecialProject] = 1 ),
    [Current Employees] )

High Risk Employees =
CALCULATE ( COUNTROWS ( Fact_Employee ), Fact_Employee[RiskLevel] = "High" )

Average Compa-Ratio =
CALCULATE ( AVERAGE ( Fact_Employee[CompaRatio] ), Fact_Employee[IsActive] = 1 )

Headcount Share % =
DIVIDE ( [Total Employees], CALCULATE ( [Total Employees], REMOVEFILTERS ( Dim_Department ) ) )
```

Label these cards "(current employees)". Promotion rate and training participation rate are **not** built because the data has no promotion or training fields; `Development Participation %` (special projects) is a proxy and must be titled that way.

## 4. Reconciliation checklist (do this before formatting)

Set the date slicer to 1 Mar 2018 - 28 Feb 2019 and compare with the notebook:

| Measure | Expected |
|---|---|
| Total Employees | 207 |
| New Hires | 1 |
| Employees Exited | 12 |
| Attrition Rate | 5.7% |
| Retention Rate | 94.5% |
| Average Salary | $70,694 |
| Average Tenure (Years) | 5.51 |
| Average Performance Score | 3.02 |
| Absenteeism Rate % | 3.78% |
| Average Satisfaction / Engagement | 3.89 / 4.12 |
| High Risk Employees | 16 (Production 10, Sales 4, IT/IS 2) |

Clear the date slicer: `Employees Exited` = 104, `Annualised Attrition %` = 7.0%, Production = 8.1%, Sales = 3.0%. Compare year by year with `Ref_Annual_Movement` (hires, exits, closing headcount per year).

## 5. Theme and layout

* Colours: main `#2E5E8C`, highlight/alert `#C8553D`, neutral `#9AA5B1`, risk amber `#E8C16A`. Font Segoe UI.
* 16:9 pages, KPI cards across the top of each page, slicers in a left or top band, one question per visual (use the question as the visual title).
* Slicers (sync across pages where marked): **Date range** (Dim_Date[Date], Between; default 1 Mar 2018 - 28 Feb 2019; sync all), Department (sync), Job title, Manager, Recruitment source, Gender, Age group, Tenure band, Salary band, Performance rating, Employment status.

## 6. Pages and the 15 visualizations

| Page | # | Visual | Type | Fields | Question |
|---|---|---|---|---|---|
| **1 Executive Overview** | cards | KPI cards | Card | Total Employees, New Hires, Employees Exited, Attrition Rate, Retention Rate, Average Salary, Average Tenure, Average Performance Score, Absenteeism Rate %, Average Satisfaction | What is the state of the workforce? |
| | 1 | Headcount trend | Line | Axis Dim_Date[YearMonth]; `Total Employees` | How has the workforce changed? |
| | 2 | Hires vs exits | Clustered column | Axis Dim_Date[YearMonth] or Year; `New Hires`, `Employees Exited` | Are we replacing leavers? |
| | 3 | Department headcount | Bar | Dim_Department[Department]; `Total Employees` | Which departments are largest? |
| **2 Workforce** | 4 | Age group by gender | Stacked column | Axis AgeGroup; Legend Gender; `Current Employees` | What is the age and gender mix? |
| | - | Tenure band | Column | Axis TenureBand; `Current Employees` | How long have people been here? |
| | - | Top job titles | Bar | Dim_Position[Position], Top N = 8 by `Current Employees` | Where is the workforce concentrated? |
| **3 Recruitment** | 5 | Hires by source | Bar | Dim_RecruitmentSource[RecruitmentSource]; `New Hires` | Which sources produce hires? |
| | 6 | Attrition by source | Bar, conditional colour | Same axis; `Annualised Attrition %`; colour by `Attrition Colour` | Which sources produce hires who stay? |
| | - | Hires by year and department | Stacked column | Axis Year; Legend Department; `New Hires` | Which departments recruit most? |
| **4 Attrition & Retention** | 7 | Attrition by department | Bar, conditional colour | Department; `Annualised Attrition %`; colour by `Attrition Colour` | Which departments lose people fastest? |
| | 8 | Exit reasons | Bar | Dim_ExitReason[ExitReason] (visual filter: ExitReasonGroup is not "Still Employed"); `Employees Exited` | Why do people leave? |
| | 9 | Exits by tenure band | Column | TenureBand; `Employees Exited` | At what stage do people leave? |
| | - | Team attrition | Bar | Dim_Manager[ManagerName]; `Annualised Attrition %` (optionally filter out teams with very few people) | Which teams need review? |
| **5 Attendance & Performance** | 10 | Absenteeism by department | Bar | Department; `Absenteeism Rate %` | Which departments have attendance challenges? |
| | 11 | Performance mix | 100% stacked bar | Axis Department; Legend PerformanceScore; `Current Employees` | Which departments have more low performers? |
| | - | Absence days by rating | Column | PerformanceScore; `Average Absence Days` | Is absence linked to performance? |
| **6 Compensation** | 12 | Average salary by department | Bar | Department; `Average Salary`; tooltip `Annual Payroll`, `Headcount Share %` | Who pays most / costs most? |
| | 13 | Attrition by salary band | Column | SalaryBand; `Annualised Attrition %` | Is pay linked to attrition? |
| | - | Pay vs performance | Column | PerformanceScore; `Average Compa-Ratio` | Do higher performers earn more than their role median? |
| **7 Engagement & Risk** | 14 | Attrition by satisfaction | Column | SatisfactionScore; `Annualised Attrition %` | Does satisfaction relate to attrition? |
| | 15 | Risk level by department | 100% stacked bar | Axis Department; Legend RiskLevel (filter not "Exited"); `Current Employees` | Where do current employees need retention attention? |
| | - | High-risk list | Table | EmployeeName, Department, Position, ManagerName, TenureYears, RiskScore, RiskDrivers (filter RiskLevel = High) | Who should managers talk to first? |
| **8 Employee Detail** | - | Drill-through | Table + cards | EmployeeName, Department, Position, Manager, HireDate, TenureYears, Salary, CompaRatio, PerformanceScore, Engagement, Satisfaction, Absences, RiskLevel, RiskDrivers | What is the full profile behind a number? |

Visuals 1-15 are the 15 numbered charts the report documents; the "-" rows are supporting visuals on the same pages (keep them if space allows; remove them first if a page gets crowded).

## 7. Interactivity (assignment section 7)

* **Drill-down:** time charts Year > Quarter > Month (Dim_Date hierarchy); department charts Department > Position (add Dim_Position[Position] below Department in the axis).
* **Drill-through:** on page 8 add `Fact_Employee[EmployeeName]` (and Department) under Drill through, keep all filters; right-click any bar or table row on pages 3-7 > Drill through > Employee Detail.
* **Tooltips:** create a tooltip page (Page size: Tooltip) with `Total Employees`, `Employees Exited`, `Annualised Attrition %`, `Average Salary`; set it on visuals 3, 7 and 12.
* **Conditional formatting:** visuals 6 and 7 bar colour by field value `Attrition Colour`; KPI cards: font colour red when `Attrition Rate` > 8% (Format > Callout value > fx); risk level cells coloured High red, Medium amber, Low grey (Table > Cell elements > Background colour > Rules).
* **Bookmarks (optional):** "All employees" vs "Production only".

## 8. Rules to keep the numbers honest

1. Never place `Total Employees` (snapshot) and `Employees Exited` (movement) in one calculation except through `Attrition Rate` / `Annualised Attrition %` / `Retention Rate`.
2. Title every card with its basis: "Total Employees (at period end)", "New Hires (in period)", "Employees Exited (in period)", "Average Salary (current employees)".
3. The 33% of everyone ever hired who has left is **cumulative**, not an annual rate. Do not show it as an attrition KPI.
4. Show the data limitations page note: absenteeism is a proxy (absence days / 260), promotion and training are not in the data, the sample is 311 employees.
5. Department Executive Office has one person; keep it out of rate comparisons (visual filter) or show it greyed.

## 9. Save

File > Save as `HR_Workforce_Analytics_Dashboard.pbix` in this folder, then Export to PDF for a static copy if the reviewer needs one.
