# Global Workforce & Compensation Analysis

![Project Banner](screenshots/banner.webp)

![Project Type](https://img.shields.io/badge/Project_Type-Hybrid_Analytics-blue)
![Primary Language](https://img.shields.io/badge/Primary_Language-Python-blue)
![Analytics Tools](https://img.shields.io/badge/Analytics_Tools-Microsoft_Excel_%7C_SciPy_%7C_Scikit--learn-orange)
![Data Processing](https://img.shields.io/badge/Data_Processing-Pandas_%7C_NumPy_%7C_PivotTables-informational)
![Visualization Tools](https://img.shields.io/badge/Visualization_Tools-Excel_Charts_%7C_PivotCharts-purple)
![Dashboard Platform](https://img.shields.io/badge/Dashboard_Platform-Excel_Dashboard-red)
![Dataset Format](https://img.shields.io/badge/Dataset_Format-XLSX_%2F_CSV-green)
![Project Status](https://img.shields.io/badge/Project_Status-Completed-success)
![Project Year](https://img.shields.io/badge/Project_Year-2026-blue)
![License](https://img.shields.io/badge/License-MIT-yellow)

## Project Overview

This project delivers an end-to-end workforce demographics and compensation analytics study covering **1,802 unique employees** across **7 countries**, **6 departments**, and **19 job roles** from an enterprise HR workbook (`2004-09-01` to `2020-01-13` hiring cohorts, evaluated at the `2026-11-05` workbook snapshot). Combining Microsoft Excel PivotTable dashboards (`DB Employee` and `DB Salary`) with reproducible Python profiling, cleaning, feature engineering, hypothesis testing, and OLS regression, the analysis reconciles **$316.84M/month** in gross payroll (**$3.80B/year**) and translates statistical evidence into prioritized pay equity, salary banding, and HRIS data governance actions.

## Business Understanding

Multinational HR and Finance teams must maintain consistent global compensation governance while monitoring workforce distribution, hiring cycles, and pay fairness across decentralized hubs. Initial workbook inspection revealed extreme monthly salary dispersion (**$256** to **$1,024,965**), a **25.76%** unadjusted gender mean pay gap, progressive tenure-based deductions (`5%`–`25%`), and cache synchronization discrepancies driven by volatile `TODAY()` formulas in Excel.

- **Workforce & Hiring Mapping:** Quantify headcount distribution by country, department, role, gender, age, tenure, and historical recruitment cohorts (`2004`–`2020`).
- **Compensation Structure Evaluation:** Measure gross salary, progressive deductions, and net take-home pay floors, medians, averages, and ceilings across all organizational dimensions.
- **Pay Driver & Equity Testing:** Test statistically whether salary variance is driven by geography, department, role, gender, age, or tenure using robust non-parametric tests and OLS modeling.
- **Anomaly & Governance Audit:** Detect key uniqueness risks, string formatting inconsistencies, payroll concentration, and low/high-end salary anomalies without altering the existing Excel dashboards.

## Dataset & Data Sources

The primary source is an 8-sheet Microsoft Excel workbook (`Global Workforce & HR Analytics Dataset.xlsx`) containing raw semi-structured employee records, business rules (`Guide`), formula-enriched `Main Data`, lookup tables (`Employee`, `Department`), 10 `Pivot` aggregations, and two interactive dashboards (`DB Employee`, `DB Salary`). Derivative CSV files were generated in `dataset/` to preserve the source workbook untouched.

| Dataset | Source | Period | Rows | Columns | Format |
| :--- | :--- | :--- | ---: | ---: | :--- |
| `Global Workforce & HR Analytics Dataset.xlsx` | Enterprise HR Workbook (8 sheets) | `2004-09-01` – `2020-01-13` (Snapshot `2026-11-05`) | 1,802 | 18 (`Main Data`) | XLSX |
| `raw_main_data_snapshot.csv` | Read-only XML extract of `Main Data` | `2004-09-01` – `2020-01-13` | 1,802 | 18 | CSV |
| `cleaned_workforce_data.csv` | Python cleaning pipeline (`02_clean_and_transform.py`) | `2004-09-01` – `2020-01-13` | 1,802 | 20 | CSV |
| `transformed_workforce_data.csv` | Python feature engineering (`02_clean_and_transform.py`) | `2004-09-01` – `2020-01-13` | 1,802 | 39 | CSV |

## Tech Stack

| Category | Technology | Purpose |
| :--- | :--- | :--- |
| Spreadsheet & BI | Microsoft Excel | Interactive `DB Employee` and `DB Salary` dashboards, 10 PivotTables, 4 Slicers, 2 Timelines, dynamic formulas (`VLOOKUP`, `IFS`, `YEARFRAC`, `CONCAT`) |
| Programming Language | Python | Read-only workbook XML auditing, data cleaning, feature engineering, statistical testing, and metric reconciliation |
| Data Processing | Pandas, NumPy | Tabular data manipulation, ISO date conversion, percentile/IQR profiling, and group aggregations |
| Statistical Modeling | SciPy, Scikit-learn | Welch's t-test, Mann-Whitney U, One-Way ANOVA, Kruskal-Wallis H, Pearson/Spearman correlations, and OLS regression (`R²`) |
| Export & Rendering | PyMuPDF, Excel COM | Full-page high-resolution dashboard PNG exports (`4134 × 2924` px) from temporary workbook copies |
| Reporting & Presentation | Markdown, PowerPoint, PDF | 10-stage analytical workflow reports and 15-slide executive presentation deliverables |

## Analytical Workflow

All ten standard analytical workflow stages were executed sequentially and documented in `reports/`, with full numerical reconciliation against `Main Data` and the Excel `Pivot` cache.

| No. | Workflow | Status | Documentation |
| :---: | :--- | :--- | :--- |
| 1 | Business Understanding | Mandatory — Completed | [01. Business Understanding.md](reports/01.%20Business%20Understanding.md) |
| 2 | Data Understanding & Inspection | Mandatory — Completed | [02. Data Understanding.md](reports/02.%20Data%20Understanding.md) |
| 3 | Data Profiling & Quality Assessment | Mandatory — Completed | [03. Data Profiling & Quality Assessment.md](reports/03.%20Data%20Profiling%20%26%20Quality%20Assessment.md) |
| 4 | Data Cleaning | Conditional — Completed | [04. Data Cleaning.md](reports/04.%20Data%20Cleaning.md) |
| 5 | Data Transformation & Preparation | Conditional — Completed | [05. Data Transformation.md](reports/05.%20Data%20Transformation.md) |
| 6 | Exploratory Data Analysis (EDA) | Mandatory — Completed | [06. Exploratory Data Analysis.md](reports/06.%20Exploratory%20Data%20Analysis.md) |
| 7 | Statistical Analysis | Conditional — Completed | [07. Data Analysis.md](reports/07.%20Data%20Analysis.md) |
| 8 | Data Visualization | Mandatory — Completed | [08. Data Visualization.md](reports/08.%20Data%20Visualization.md) |
| 9 | Insight Generation & Interpretation | Mandatory — Completed | [09. Business Insights & Recommendations.md](reports/09.%20Business%20Insights%20%26%20Recommendations.md) |
| 10 | Reporting & Business Recommendation | Mandatory — Completed | [10. Data Analysis Presentation.md](reports/10.%20Data%20Analysis%20Presentation.md) |

## Data Cleaning

Although `Main Data` achieved **100% completeness** across its 18 active columns (0 missing values across 32,436 cells), auditing via [`01_inspect_and_profile.py`](scripts/01_inspect_and_profile.py) uncovered structural and formatting issues that required deterministic cleaning in [`02_clean_and_transform.py`](scripts/02_clean_and_transform.py) without modifying the source `.xlsx` file.

| Issue Identified | Affected Field / Scope | Resolution Applied | Rationale |
| :--- | :--- | :--- | :--- |
| Trailing whitespace | `Role` (`"Presales "`, 90 rows / 4.99%) | Applied `.str.strip()` across all 10 string columns | Prevents category splitting in downstream Python/BI aggregations |
| Non-unique `Employee ID` | `Employee ID` (250 unique codes across 1,802 rows) | Flagged via `Is_Employee_ID_Unique`; enforced `Name_Id` as Primary Key | Preserves all 1,802 individuals rather than falsely deduplicating cohort codes |
| Excel serial dates | `Date_of_Birth`, `Join_Date` (1,802 rows) | Converted from `1899-12-30` base serial to ISO `YYYY-MM-DD` | Ensures unambiguous cross-platform date parsing |
| Extreme salary values | 63 high-end IQR outliers (`>$396,513.88`) and 6 low-end records (`<$10,000`) | Retained all rows; added boolean flag `Is_Salary_IQR_Outlier` | Preserves 100% payroll reconciliation (`$316,839,614.00/mo`) while enabling robust median analysis |
| Empty trailing XML columns | Columns `S`–`U` in `Main Data` | Excluded unpopulated trailing XML columns during extraction | Keeps schema strictly aligned to the 18 active business attributes |

1. Extract `Main Data` read-only from the workbook XML archive into [`raw_main_data_snapshot.csv`](dataset/raw_main_data_snapshot.csv).
2. Enforce strict numeric casting (`float64`) on age, tenure, salary, and deduction fields with zero coercion failures.
3. Convert `Date_of_Birth` and `Join_Date` serials to ISO `YYYY-MM-DD` strings and validate adult hiring age (`20.77`–`50.62` years).
4. Strip leading/trailing whitespace across all categorical fields, resolving the 90 `"Presales "` anomalies.
5. Generate quality flags (`Is_Employee_ID_Unique`, `Is_Salary_IQR_Outlier`) and verify exact `$0.00` payroll variance in [`cleaned_workforce_data.csv`](dataset/cleaned_workforce_data.csv).

## Data Transformation & Preparation

To support cohort analysis, annual payroll budgeting, and peer-relative compensation benchmarking, [`02_clean_and_transform.py`](scripts/02_clean_and_transform.py) engineered **19 derived features**, expanding the dataset from 20 to **39 columns** in [`transformed_workforce_data.csv`](dataset/transformed_workforce_data.csv) while preserving the `1 row = 1 unique employee` (`Name_Id`) grain.

| Feature Group | Engineered Columns | Analytical Purpose |
| :--- | :--- | :--- |
| Temporal & Cohort | `Join_Year`, `Join_Month`, `Join_Quarter`, `Birth_Year`, `Age_At_Join` | Tracks annual hiring waves (`2004`–`2020`), Q3 seasonality, and onboarding age validation |
| Annual Compensation | `Gross_Salary_Annual_USD`, `Total_Deduction_Annual_USD`, `Net_Salary_Annual_USD` | Quantifies `$3.80B` annual gross and `$3.29B` annual net payroll obligations |
| Demographic & Pay Brackets | `Age_Group`, `Tenure_Bracket`, `Salary_Quartile`, `Country_Short` | Aligns tenure bins with `Guide` deduction tiers (`10%`–`25%`) and salary quartiles |
| Role Benchmarks | `Role_Mean_Salary`, `Role_Median_Salary`, `Role_Std_Salary`, `Role_Min_Salary`, `Role_Max_Salary`, `Salary_vs_Role_Median_Ratio`, `Role_Salary_ZScore` | Measures internal pay dispersion and peer-group compa-ratios across all 19 roles |

1. Parse ISO dates to compute `Join_Year`, `Join_Month`, `Join_Quarter`, `Birth_Year`, and `Age_At_Join`.
2. Multiply monthly gross salary, deduction, and net salary by `12` for annualized compensation metrics.
3. Discretize `Age` (`<30`, `30-39`, `40-49`, `50+`), `Tenure_in_org_in_year` (`6-10`, `11-15`, `16-20`, `>20` matching `Guide` closed upper bounds), and salary quartiles (`Q1`–`Q4`).
4. Self-merge role-level summary statistics by `Role` (`Many-to-One`) to compute `Salary_vs_Role_Median_Ratio` and `Role_Salary_ZScore`.
5. Validate `0` missing values across all 39 columns and exact reconciliation with `Guide` deduction brackets.

## Statistical Analysis

Because monthly `Gross Salary` exhibits strong positive skewness (`+2.442`) and heavy tails (`kurtosis = +10.994`), [`03_eda_and_analysis.py`](scripts/03_eda_and_analysis.py) pairs non-parametric tests (Mann-Whitney U, Kruskal-Wallis H, Spearman $\rho$) with parametric benchmarks (Welch's t-test, One-Way ANOVA, Pearson $r$, OLS regression) to separate genuine pay drivers from noise.

| Statistical Method | Variables Tested | Test Statistic / Result | $p$-value / Explanatory Power | Analytical Conclusion |
| :--- | :--- | :--- | :--- | :--- |
| **Welch's t-test** | `Gross Salary` by `Gender` | $t = 10.6465$ | $p = 1.83 \times 10^{-25}$ | Statistically significant mean pay difference favoring Male employees |
| **Mann-Whitney U** | `Gross Salary` by `Gender` | $U = 424,321.0$ | $p = 1.03 \times 10^{-23}$ | Statistically significant distribution shift (`$166,308` vs `$119,557` median) |
| **ANOVA / Kruskal-Wallis** | `Gross Salary` by `Country` (7 groups) | $F = 0.4653$ / $H = 3.7666$ | $p = 0.8344$ / $p = 0.7082$ | Not significant — global compensation is homogeneous across countries |
| **ANOVA / Kruskal-Wallis** | `Gross Salary` by `Department` (6 groups) | $F = 1.1032$ / $H = 6.7481$ | $p = 0.3566$ / $p = 0.2401$ | Not significant — within-department variance dominates between-department variance |
| **ANOVA / Kruskal-Wallis** | `Gross Salary` by `Role` (19 groups) | $F = 0.8408$ / $H = 22.2307$ | $p = 0.6525$ / $p = 0.2219$ | Not significant — job title alone does not dictate salary bands |
| **Spearman / Pearson** | `Age` vs `Gross Salary` | $\rho = +0.6802$ / $r = +0.6497$ | Strong positive | Age is the strongest observed correlate with monthly compensation |
| **OLS Multiple Regression** | `Role + Country + Gender + Tenure + Age` | $R^2 = 0.4423$ (`Tenure + Age` alone: $0.4263$) | `44.23%` variance explained | Seniority (`Age + Tenure`) drives ~96% of explained variance; `Gender_Male` remains `+$24,057.67/mo` controlled |

```python
# Representative OLS variance decomposition and non-parametric validation (03_eda_and_analysis.py)
t_stat, t_p = stats.ttest_ind(m_sal, f_sal, equal_var=False)
u_stat, u_p = stats.mannwhitneyu(m_sal, f_sal, alternative="two-sided")
kw_ctry, kw_p_ctry = stats.kruskal(*[g[sal_col].values for _, g in df.groupby("Country")])
kw_role, kw_p_role = stats.kruskal(*[g[sal_col].values for _, g in df.groupby("Role")])
```

## Data Dictionary

The primary analytical schema comprises 18 core attributes from `Main Data` alongside quality flags and key engineered metrics in [`transformed_workforce_data.csv`](dataset/transformed_workforce_data.csv).

| Field | Data Type | Description |
| :--- | :--- | :--- |
| `Name_Id` | String (PK) | Unique employee identifier (`N1934`–`N20852`, 1,802 unique values) |
| `Employee ID` | String | Cohort group code `EMP-<DeptCode>-<RoleId>-<JoinYear>` (250 unique combinations; non-unique across individuals) |
| `Name` | String | Full employee name (1,802 unique records) |
| `Gender` / `Gender_Id` | Categorical | Employee gender (`Male` / `Female`; `M` / `F`) |
| `Role` / `Role_Id` | Categorical | Job title across 19 standardized roles (`R1`–`R19`) |
| `Department` | Categorical | Functional division across 6 departments (`Engineering and Data`, `Operation`, `Product Management`, `Sales and Marketing`, `HR`, `Finance`) |
| `Country` / `Country_Id` | Categorical | Employment hub across 7 countries (`C1`–`C7`) |
| `Date_of_Birth` | Date (`YYYY-MM-DD`) | Employee birth date (`1964-03-28` to `1998-09-23`) |
| `Age` | Float (Years) | Employee age computed via Excel `YEARFRAC(Date_of_Birth, TODAY())` |
| `Join_Date` | Date (`YYYY-MM-DD`) | Organization start date (`2004-09-01` to `2020-01-13`) |
| `Tenure_in_org_in_year` | Float (Years) | Length of service computed via `YEARFRAC(Join_Date, TODAY())` |
| `Gross Salary (US Dollar) per month` | Float (USD) | Monthly gross compensation before tenure-based deductions |
| `Deduction percentage per month` | Float (Proportion) | Progressive deduction rate (`10%`, `15%`, `20%`, `25%`) mapped to `Tenure_in_org_in_year` |
| `Total Deduction per month` | Float (USD) | Monthly deduction amount (`Gross Salary × Deduction percentage`) |
| `Net Salary (US Dollar) per month` | Float (USD) | Monthly net take-home compensation (`Gross Salary − Total Deduction`) |
| `Is_Employee_ID_Unique` | Boolean | Quality flag indicating whether `Employee ID` appears only once |
| `Is_Salary_IQR_Outlier` | Boolean | Quality flag identifying gross salaries outside `[Q1 − 1.5×IQR, Q3 + 1.5×IQR]` |
| `Salary_vs_Role_Median_Ratio` | Float (Ratio) | Employee gross salary divided by `Role_Median_Salary` |

## Data Pipeline & ETL

The project implements a non-destructive read-only extraction and analytical validation pipeline that keeps [`Global Workforce & HR Analytics Dataset.xlsx`](dataset/Global%20Workforce%20%26%20HR%20Analytics%20Dataset.xlsx) intact while generating reproducible CSV artifacts, statistical test logs, and full-page dashboard renders.

```mermaid
flowchart LR
    A["Source Workbook (.xlsx)<br/>8 Sheets & 10 PivotTables"] --> B["01_inspect_and_profile.py<br/>XML Schema & Quality Audit"]
    A --> C["02_clean_and_transform.py<br/>Read-Only Extraction"]
    C --> D["raw_main_data_snapshot.csv<br/>1,802 x 18"]
    D --> E["Cleaning Rules<br/>Trim Role, ISO Dates, Flags"]
    E --> F["cleaned_workforce_data.csv<br/>1,802 x 20"]
    F --> G["Feature Engineering<br/>19 Derived Columns"]
    G --> H["transformed_workforce_data.csv<br/>1,802 x 39"]
    H --> I["03_eda_and_analysis.py<br/>Tests, OLS & Pivot Reconciliation"]
    A --> J["Excel COM -> PDF -> PyMuPDF<br/>Full-Page PNG Exports"]
```

1. **Workbook XML Inspection:** `01_inspect_and_profile.py` reads workbook sheets, shared strings, formulas, PivotTable definitions, slicers, and charts directly from the `.xlsx` archive without altering file metadata.
2. **Snapshot & Cleaning:** `02_clean_and_transform.py` extracts `Main Data` into `raw_main_data_snapshot.csv`, trims whitespace on `Role`, formats ISO dates, and appends quality flags to produce `cleaned_workforce_data.csv`.
3. **Feature Engineering:** The same script computes annual compensation, tenure/age brackets, salary quartiles, and role-level benchmarks into `transformed_workforce_data.csv`.
4. **Statistical Testing & Reconciliation:** `03_eda_and_analysis.py` executes parametric/non-parametric tests, OLS variance decomposition, and cross-checks values against the cached `Pivot` sheet.
5. **Full-Page Dashboard Export:** Temporary read-only workbook copies were exported via Excel COM to A3 Landscape PDF and rendered at 250 DPI (`4134 × 2924` px) into `dashboard/exports/`.

## Dashboard

The existing Microsoft Excel workbook houses two synchronized interactive dashboards—**`DB Employee`** (demographics, global footprint, and recruitment trends) and **`DB Salary`** (compensation extremes and averages by department, country, and role)—built atop 10 PivotTables to serve HR leadership, People Analytics, and Finance stakeholders. Both sheets were preserved untouched and exported as full-page renders.

### Employee Analytics Dashboard (`DB Employee`)

![Employee Analytics Dashboard — Full Page](dashboard/exports/dashboard_excel_employee_full-page.png)

The `DB Employee` canvas pairs a left-hand navigation and filter rail (`Department` and `Role` slicers) with top horizontal `Country` and `Gender` slicers plus a `Join_Date` timeline (`2004`–`2020`). The main analytical area highlights five executive KPI cards (`1,802` Total Employees, `1,303` Male / `499` Female, `England` top country, `37.7` Avg Age, `9.7` Avg Tenure in PivotCache, `Engineering and Data` top department) alongside a `Gender Comparison` 3D pie chart, a `Global Employee Distribution` filled map, horizontal bar charts by country and department, a monthly `Recruitment Timeline` line chart, and a 19-role column chart.

### Compensation Analytics Dashboard (`DB Salary`)

![Compensation Analytics Dashboard — Full Page](dashboard/exports/dashboard_excel_salary_full-page.png)

The `DB Salary` canvas shares the same unified slicer cache and navigation panel while pivoting focus to monthly net compensation ranges across organizational dimensions. Paired blue (`Highest`) and red (`Lowest`) callout badges sit above three dual-axis combo charts—`Salary by Department (Per Month)`, `Salary by Country (Per Month)`, and `Salary by Role (Per Month)`—which overlay clustered column bars for maximum and minimum net salaries against an orange trend line tracking average monthly net pay.

**Key Performance Indicators (KPIs):**
- **Total Headcount & Gender Split:** `1,802` unique employees (`1,303` Male / `72.31%` and `499` Female / `27.69%`), reconciled `100%` between `Main Data` and `Pivot`.
- **Total Monthly & Annual Gross Payroll:** `$316,839,614.00/month` (`$3.80B/year`), with Mean `$175,826.64` and Median `$150,330.00`.
- **Total Monthly & Annual Net Payroll:** `$274,145,126.25/month` (`$3.29B/year`), reflecting a `13.48%` effective deduction rate (`$42.69M/month` total deductions).
- **Average Age & Tenure:** `38.32` years and `10.38` years in `Main Data` (`2026-11-05` `TODAY()` evaluation), compared against `37.7` years and `9.7` years in the earlier `PivotTable5` cache.
- **Departmental & Geographic Extremes (Net Salary in `DB Salary`):** Highest single net salary in `Germany` / `Sales and Marketing` (`$871,360`); lowest in `France` / `Finance` (`$230`).

**Interactive Features & Slicers:**
- **Four Cross-Sheet Slicers:** Shared `Department` (6 items), `Role` (19 items), `Country` (7 items), and `Gender` (2 items) slicers synchronize PivotTables across both dashboards.
- **Join Date Timeline:** Interactive `Join_Date` timeline slider filtering hiring cohorts across `2004`–`2020`.
- **Hyperlink Screen Navigation:** Dedicated `Employee` and `Salary` navigation buttons on the upper-left rail switch cleanly between demographic and compensation views.

**Deliverable & Live Access:**
- **Dashboard Source Workbook:** [Global Workforce & HR Analytics Dataset.xlsx](dataset/Global%20Workforce%20%26%20HR%20Analytics%20Dataset.xlsx) (`DB Employee` and `DB Salary` worksheets)
- **Full-Page Export (`DB Employee`):** [dashboard_excel_employee_full-page.png](dashboard/exports/dashboard_excel_employee_full-page.png)
- **Full-Page Export (`DB Salary`):** [dashboard_excel_salary_full-page.png](dashboard/exports/dashboard_excel_salary_full-page.png)

## Data Visualizations

Beyond the two full-page Excel dashboard exports above, the analytical findings and executive storytelling were synthesized into sixteen visual slides (`Slide 01` through `Slide 16` in `screenshots/`), spanning the live salary dashboard capture and the complete 15-slide executive presentation deck:

### Slide 01 — Salary Dashboard Interactive Overview (`DB Salary`)

![Slide 01 — Salary Dashboard Interactive Overview](screenshots/Slide%2001.webp)

This wide-format view captures the live `DB Salary` interface inside Microsoft Excel, displaying the unified navigation rail, shared `Department`, `Role`, `Country`, and `Gender` slicers, and the `Join_Date` timeline alongside the dual-axis combo charts. By juxtaposing highest, lowest, and average monthly net salaries side by side, the view immediately exposes extreme internal pay spreads across departments (`Sales and Marketing` peaking at `$871,360` vs `Finance` at `$230`) and countries (`Germany` vs `France`), signaling the need for formal role-based salary bands.

### Slide 02 — Cover Slide: Global Workforce & Compensation Analysis

![Slide 02 — Cover Slide: Global Workforce & Compensation Analysis](screenshots/Slide%2002.webp)

The title slide establishes the executive framing for the 2026 study authored by Yohanes Dimas Pratama, pairing clean dark-mode typography with a global enterprise backdrop. It sets the tone for a multi-country HR and Finance review focused on balancing distributed workforce growth with disciplined compensation governance.

### Slide 03 — Executive Summary

![Slide 03 — Executive Summary](screenshots/Slide%2003.webp)

The executive summary distills the organization's macro footprint into three headline KPI cards: `1,802` unique employees, `7` operating countries, and `USD 316.84M` in monthly gross payroll. Beneath the metrics, the core analytical takeaway emphasizes that headcount is evenly distributed globally, hiring peaked during `2017–2019`, and employee age and tenure explain compensation far more strongly than country or job role.

### Slide 04 — Business Context & Problem Statement

![Slide 04 — Business Context & Problem Statement](screenshots/Slide%2004.webp)

Four structured pillars frame the business challenge across global operations: **Consistency** (maintaining comparable cross-country pay policies), **Clarity** (separating true pay drivers from spurious correlations), **Fairness** (identifying gender pay gaps and payroll concentration), and **Control** (detecting data anomalies without altering the existing source workbook). Together, these four lenses prevent fragmented regional interpretation of a single global USD payroll dataset.

### Slide 05 — Business Objectives & Analytical Questions

![Slide 05 — Business Objectives & Analytical Questions](screenshots/Slide%2005.webp)

This two-column slide aligns stakeholders around four concrete business objectives—mapping global workforce distribution, reconciling primary payroll figures, evaluating compensation drivers, and prioritizing HR–Finance actions—paired with five guiding analytical questions. Framing objectives alongside explicit questions ensures every subsequent test and visualization answers a specific decision requirement.

### Slide 06 — Dataset Overview & Scope

![Slide 06 — Dataset Overview & Scope](screenshots/Slide%2006.webp)

Three summary cards document the technical scope of the source workbook: `8` structured worksheets, unique-employee granularity (`Name_Id`), and `7`-country coverage. The horizontal pipeline graphic at the bottom traces data lineage from `Main Data` through the Python `Feature Layer` to `Pivot / Dashboard`, illustrating how analytical enrichment preserves 1:1 traceability back to the original Excel source.

### Slide 07 — Data Quality & Preparation

![Slide 07 — Data Quality & Preparation](screenshots/Slide%2007.webp)

A four-step preparation workflow (`01 Audit`, `02 Clean`, `03 Engineer`, `04 Validate`) summarizes the non-destructive data hygiene pipeline implemented in Python. By highlighting structure/duplication checks, format standardization (`"Presales "` trimming and ISO dates), cohort feature engineering, and aggregate reconciliation, the slide demonstrates full reproducibility while leaving the source `.xlsx` file untouched.

### Slide 08 — Analytical Methodology & Approach

![Slide 08 — Analytical Methodology & Approach](screenshots/Slide%2008.webp)

This visual maps the complete 10-stage methodology from `01 Frame` and `02 Ingest` through `08 Model`, `09 Reconcile`, and `10 Recommend`. The footer highlights a critical methodological safeguard: because gross salary is heavily right-skewed (`+2.442`), the analysis prioritizes medians, rank-based non-parametric comparisons, robust model specifications, and effect-size interpretation rather than relying solely on raw averages or $p$-values.

### Slide 09 — Overall Performance Overview

![Slide 09 — Overall Performance Overview](screenshots/Slide%2009.webp)

Before presenting segmented insights, this overview anchors the `1,802` employee base, `7`-country footprint, and `USD 316.84M` monthly gross payroll against a reconciliation bridge linking `DB Employee` and `DB Salary`. Explicitly acknowledging the `TODAY()` cache offset between `Main Data` and `PivotTable5` prevents executive confusion when comparing dashboard numbers against Python outputs.

### Slide 10 — Key Findings I: Global Distribution & 2017–2019 Recruitment Wave

![Slide 10 — Key Findings I: Global Distribution & 2017–2019 Recruitment Wave](screenshots/Slide%2010.webp)

The first findings slide spotlights the `2017–2019` hiring surge—which accounts for **52.44%** (`945` employees) of the current workforce—alongside a timeline spanning `2016`–`2020`. The commentary notes that while headcount is evenly spread across seven countries (`12.99%`–`15.65%`), preventing single-market dependency, organizations still require local calibration around seasonal Q3 hiring peaks (`327` hires in July).

### Slide 11 — Key Findings II: Compensation Drivers (`Age + Tenure` vs `Country / Role`)

![Slide 11 — Key Findings II: Compensation Drivers](screenshots/Slide%2011.webp)

Horizontal strength bars visually contrast the explanatory power of demographic seniority (**Age** and **Tenure**, labeled strong) against structural categories (**Country** and **Role**, labeled weaker). This directly summarizes the Kruskal-Wallis and OLS regression evidence showing that age and tenure account for `42.63%` of salary variance, whereas country (`p = 0.7082`), department (`p = 0.2401`), and role (`p = 0.2219`) differences are statistically non-significant.

### Slide 12 — Key Findings III: Gender Pay Gap, Top 20% Concentration & Low-Salary Anomalies

![Slide 12 — Key Findings III: Gender Pay Gap, Top 20% Concentration & Low-Salary Anomalies](screenshots/Slide%2012.webp)

Three spotlight cards isolate critical compensation risks: **Pay Gap** (requiring controlled testing across age, tenure, country, and role), **Top 20%** (absorbing **38.13%** of total gross payroll and creating cost-concentration exposure), and **Low Salary** (flagging the `6` records below `$10,000/month`, down to `$256`, for currency, employment-status, and record-completeness verification).

### Slide 13 — Business Insights & Implications

![Slide 13 — Business Insights & Implications](screenshots/Slide%2013.webp)

A two-column governance matrix distinguishes what the evidence supports (**Decisions Supported**: prioritizing tenure/pay-progression governance, auditing `2017–2019` cohorts for consistency, and adopting unified HR–Finance metric reconciliation) from what cannot yet be claimed (**Claims Not Supported**: correlation does not prove causation, raw gender pay gaps are not proof of discrimination without `Job_Level`, and anomalies require operational validation).

### Slide 14 — Business Recommendations & Action Plan

![Slide 14 — Business Recommendations & Action Plan](screenshots/Slide%2014.webp)

Three prioritized execution rows translate analytical findings into a 90-day roadmap with explicit owners: **P0 (0–30 days, HR Analytics + Finance)** for KPI reconciliation, low-salary validation, and controlled pay-gap definitions; **P1 (31–60 days, Comp & Benefits)** for salary band calibration, `2017–2019` cohort review, and Top 20% cost analysis; and **P2 (61–90 days, HRBP + Leadership)** for recurring governance and monitoring dashboards.

### Slide 15 — Conclusion & Next Steps

![Slide 15 — Conclusion & Next Steps](screenshots/Slide%2015.webp)

The closing narrative emphasizes that global operational scale does not require uncontrolled complexity once metric reconciliation, tenure controls, and anomaly validation are institutionalized. Three milestone cards establish immediate 30-day accountability: locking KPI definitions (`Days 1–10`), validating pay gaps and anomalies (`Days 11–20`), and assigning owners and review cadences (`Days 21–30`).

### Slide 16 — Appendix: Technical Summary & Reconciliation

![Slide 16 — Appendix: Technical Summary & Reconciliation](screenshots/Slide%2016.webp)

The appendix provides an audit reconciliation table verifying alignment across four checkpoints between `Main Data` and `Pivot / DB`: `1,802` unique employees (`Reconciled`), `USD 316.84M` monthly gross payroll (`Reconciled`), `7`-country coverage (`Reconciled`), and right-skew-aware statistical modeling with reported $R^2$ (`Interpretative`). It closes with a transparency note confirming that all $R^2$ and hypothesis test figures reflect validated model outputs.

## Key Findings & Insights

- **Global Headcount Balance with Technical Core:** Workforce distribution across 7 countries is tightly balanced between **England (`282` / `15.65%`)** and **France (`234` / `12.99%`)**, while `Engineering and Data` (`562` / `31.19%`) and `Operation` (`460` / `25.53%`) form **56.71%** of organizational capacity.
- **2017–2019 Recruitment Surge & July Seasonality:** Over half of the workforce (**52.44%**, `945` hires) joined between `2017` and `2019`, with **38.18%** of all historical hiring concentrated in Q3 and peaking sharply in **July (`327` hires / `18.15%`)**.
- **Seniority & Age Drive Pay Far More Than Role or Country:** Non-parametric Kruskal-Wallis tests show no statistically significant gross salary difference across countries ($p = 0.7082$), departments ($p = 0.2401$), or roles ($p = 0.2219$), whereas `Age` ($\rho = +0.6802$) and `Tenure` ($\rho = +0.4218$) explain **42.63%** of salary variance ($R^2 = 0.4423$ full model).
- **Persistent Gender Representation & Pay Gap:** Female employees represent **27.69%** of headcount (`499` vs `1,303` Male) and receive **22.14%** of gross payroll, with a **28.11%** lower median salary (`$119,557` vs `$166,308`, $p = 1.03 \times 10^{-23}$) and an unexplained **`-$24,057.67/month`** residual gap after controlling for available factors—despite near-parity (`-2.68%`) under age 30 and rising female hiring share (**34.33%** in `2019`).
- **Extreme Intra-Role Spread & Payroll Concentration:** The top 20% of earners (`360` employees) absorb **38.13%** of monthly gross payroll (`23.15%` by top 10%), while 63 high-end IQR outliers (`>$396,513.88`, max `$1,024,965`) and 6 low-end records (`<$10,000`, min `$256`) coexist inside identical job titles.

| Finding | Evidence / Metric | Interpretation |
| :--- | :--- | :--- |
| Monthly & Annual Gross Payroll | `$316.84M/mo` (`$3.80B/yr`); Mean `$175,826.64`, Median `$150,330.00` | Right-skewed distribution (`+2.442`) requires median & IQR alongside mean reporting |
| Effective Deduction Impact | `$42.69M/mo` (`13.48%` effective rate); Net `$274.15M/mo` | Progressive `10%`–`25%` tenure deductions compress net skewness from `+2.442` to `+2.297` |
| Age Group Salary Progression | `<30`: `$73,813` median → `50+`: `$404,523` median (`5.48×`) | Compensation strongly rewards age/seniority rather than functional role bands |
| Gender Pay Gap (Unadjusted vs Controlled) | `-25.76%` mean / `-28.11%` median; `-$24,058/mo` OLS residual | Descriptive gap persists across departments (`HR` `-37.38%`) and countries (`Germany` `-33.64%`), but lacks `Job_Level` for causal proof |
| HRIS Key & Cache Governance Risks | `1,552` shared `Employee ID`s; `90` `"Presales "` strings; `Pivot` cache lag | `Name_Id` must serve as Primary Key; `TODAY()` formulas require snapshot locking and Pivot refresh |

## Reporting & Business Recommendations

While the organization enjoys a geographically diversified talent base and rising female representation in recent hiring cohorts, relying on unbanded seniority-driven pay and unrefreshed volatile Excel formulas creates financial, compliance, and reporting risks. Leadership should execute the following prioritized actions without inferring causality where `Job_Level` and `Performance_Rating` data are absent:

1. **Audit Extreme Salary Records & Enforce Master Data Governance (P0 — Weeks 1–2):** Verify the `6` low-salary records (`<$10,000/month`) and `63` high-end IQR outliers (`>$396,513.88/month`) against payroll contracts, designate `Name_Id` as the official Primary Key, trim `"Presales "` in `Department!B16`, replace `TODAY()` with an explicit snapshot date cell, and enable auto-refresh on Excel PivotTables.
2. **Enrich HRIS Schema & Conduct Grade-Controlled Pay Equity Audits (P1 — Months 1–2):** Capture `Job_Level` (Junior/Senior/Director), `Performance_Rating`, and `FTE_Status` so Compensation & Benefits can isolate unexplained gender pay variance, prioritizing `HR`, `Sales and Marketing`, and `Germany`.
3. **Establish Formal Global Salary Bands per Role & Grade (P1 — Quarter 1):** Define `Min–Mid–Max` USD compensation bands across all `19` roles to curb extreme intra-role dispersion (such as `$736`–`$942,563` in `Data Analyst`) and contain payroll escalation across the `$3.80B` annual budget.
4. **Sustain Inclusive Hiring Momentum & Pre-Plan Q3 Onboarding (P2 — Pre-Q2):** Maintain female hiring representation at `>=35%` (building on `34.33%` in `2019`), track female retention and promotion into `40+` leadership cohorts, and align Talent Acquisition budgets ahead of historical July hiring surges (`327` hires).

## Analysis Presentation

The executive 15-slide presentation summarizes the business context, data quality audit, robust statistical methodology, dashboard reconciliations, key findings, causal caveats, and 90-day action roadmap for HR, Finance, and Executive Leadership:

- **Summary of Deck Contents:** Cover & Executive Summary, Business Context & Objectives, Dataset & Data Quality Pipeline, Statistical Methodology (`Welch`, `Mann-Whitney U`, `Kruskal-Wallis`, `OLS`), Dashboard Reconciliation (`DB Employee` & `DB Salary`), Workforce & Recruitment Waves, Compensation Drivers, Gender Pay Gap & Payroll Concentration, Governance Matrix, and P0–P2 Action Plan.
- **PowerPoint Presentation (`.pptx`):** [Global_Workforce_and_Compensation_Analysis.pptx](presentation/Global_Workforce_and_Compensation_Analysis.pptx)
- **PDF Presentation (`.pdf`):** [Global_Workforce_and_Compensation_Analysis.pdf](presentation/Global_Workforce_and_Compensation_Analysis.pdf)

## Reproducibility & Execution

Both the interactive Microsoft Excel dashboards and the supporting Python validation pipeline can be reproduced locally without altering the source workbook:

1. **Clone the repository and navigate to the project directory:**
   ```bash
   git clone https://github.com/weztcy/Global-Workforce-Compensation-Analysis.git
   cd "Global-Workforce-Compensation-Analysis"
   ```
2. **Inspect the interactive Excel dashboards:** Open [`dataset/Global Workforce & HR Analytics Dataset.xlsx`](dataset/Global%20Workforce%20%26%20HR%20Analytics%20Dataset.xlsx) in Microsoft Excel, navigate between `DB Employee` and `DB Salary`, and interact with the `Department`, `Role`, `Country`, `Gender` slicers and `Join_Date` timeline. (Enable `Refresh All` on a copy if updating `TODAY()` calculations.)
3. **Install required Python packages (Python 3.10+):**
   ```bash
   pip install pandas numpy scipy scikit-learn
   ```
4. **Run the read-only workbook inspection and profiling script:**
   ```bash
   python scripts/01_inspect_and_profile.py
   ```
5. **Regenerate the cleaned and feature-engineered CSV datasets:**
   ```bash
   python scripts/02_clean_and_transform.py
   ```
6. **Execute statistical hypothesis tests, OLS regression, and Pivot reconciliation:**
   ```bash
   python scripts/03_eda_and_analysis.py
   ```

## Contributing

Contributions that enhance statistical diagnostics, automate data quality checks, or expand visualization tooling while preserving the integrity of the source dataset are welcome.

1. Fork the repository.
2. Create a branch for the change (`git checkout -b feature/your-improvement`).
3. Make the changes in scripts, documentation, or non-destructive derivative outputs.
4. Validate or test the changes by running the Python profiling and analysis scripts.
5. Commit and push the branch (`git commit -m "feat: describe improvement"`).
6. Open a pull request with a clear explanation.

## License

This project is licensed under the MIT License.
See the [LICENSE](LICENSE) file for details.

## Author & Contact

**Yohanes Dimas Pratama**

- GitHub: [github.com/weztcy](https://github.com/weztcy)
- Portfolio: [yohanesdimas.com](https://yohanesdimas.com)
- LinkedIn: [linkedin.com/in/yohanes-dimas](https://www.linkedin.com/in/yohanes-dimas)
