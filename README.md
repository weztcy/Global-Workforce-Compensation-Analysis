# Global Workforce & Compensation Analysis

![Project Banner](screenshots/banner.webp)

![Project Type](https://img.shields.io/badge/Project_Type-Hybrid_Analytics-blue)
![Primary Language](https://img.shields.io/badge/Primary_Language-Python_%7C_Excel-blue)
![Analytics Tools](https://img.shields.io/badge/Analytics_Tools-Microsoft_Excel_%7C_SciPy-orange)
![Data Processing](https://img.shields.io/badge/Data_Processing-Pandas_%7C_NumPy-informational)
![Visualization Tools](https://img.shields.io/badge/Visualization_Tools-Excel_Charts_%7C_PivotCharts-purple)
![Dashboard Platform](https://img.shields.io/badge/Dashboard_Platform-Microsoft_Excel-green)
![Dataset Format](https://img.shields.io/badge/Dataset_Format-XLSX_%2F_CSV-green)
![Project Status](https://img.shields.io/badge/Project_Status-Completed-success)
![Project Year](https://img.shields.io/badge/Project_Year-2026-blue)
![License](https://img.shields.io/badge/License-MIT-yellow)

## Project Overview

Global Workforce & Compensation Analysis is a hybrid data analytics project evaluating workforce distribution, historical hiring patterns, progressive salary deductions, and compensation drivers across 1,802 unique employees in 7 countries, 6 departments, and 19 roles. Combining a multi-sheet Microsoft Excel workbook (`DB Employee` and `DB Salary` PivotTable dashboards) with a reproducible read-only Python pipeline (`Pandas`, `NumPy`, `SciPy`, `Scikit-learn`), the project reconciles workbook metrics, tests compensation hypotheses, and delivers executive recommendations backed by full-page dashboard exports and a 15-slide presentation deck.

## Business Understanding

Multinational organizations operating distributed hubs face significant challenges in maintaining compensation consistency, diagnosing structural pay inequities, and governing HR reporting pipelines across regions and functions. While the existing Excel dashboards provide interactive visibility into headcount and net salary extremes, management requires rigorous statistical validation to separate true compensation drivers from superficial correlations and reconcile discrepancies caused by volatile Excel date formulas (`TODAY()`) and unrefreshed PivotCaches.

- **Workforce Distribution & Demographics:** Quantify headcount balance across 7 countries and 6 departments, monitor gender representation (72.31% Male vs. 27.69% Female), and track historical hiring waves from 2004 to 2020.
- **Compensation Structure & Extreme Dispersion:** Evaluate gross and net monthly salaries ranging from \$256 to \$1,024,965 per month across roles and regions, establishing whether pay variation stems from geography, role, or seniority.
- **Gender Pay Equity Assessment:** Test whether the observed -25.76% unadjusted gender pay gap persists after controlling for age, tenure, department, and country.
- **Progressive Deduction Impact & Data Governance:** Measure the effect of tenure-based progressive deductions (5%–25%) on take-home pay and identify master data integrity risks (`Employee ID` cohort collisions, trailing whitespace, and PivotCache drift) without altering the original Excel dashboards.

## Dataset & Data Sources

The primary source is an eight-sheet Excel workbook ([Global Workforce & HR Analytics Dataset.xlsx](dataset/Global%20Workforce%20%26%20HR%20Analytics%20Dataset.xlsx)) containing semi-structured source strings (`Original Main Data`), business rules (`Guide`), formula-driven employee records (`Main Data`), master lookups (`Employee` and `Department`), 10 PivotTables (`Pivot`), and two interactive dashboard sheets (`DB Employee` and `DB Salary`). Derivative CSV snapshots were extracted in read-only mode to keep the original workbook byte-identical.

| Dataset | Source | Period | Rows | Columns | Format |
| :--- | :--- | :--- | ---: | ---: | :--- |
| `Global Workforce & HR Analytics Dataset.xlsx` | Source HR workbook (8 sheets; `Main Data` snapshot 2026-11-05) | 2004-09-01 to 2020-01-13 | 1,802 | 18 | XLSX |
| [raw_main_data_snapshot.csv](dataset/raw_main_data_snapshot.csv) | Read-only XML extraction of `Main Data` cached values | 2004-09-01 to 2020-01-13 | 1,802 | 18 | CSV |
| [cleaned_workforce_data.csv](dataset/cleaned_workforce_data.csv) | Cleaned output from `02_clean_and_transform.py` | 2004-09-01 to 2020-01-13 | 1,802 | 20 | CSV |
| [transformed_workforce_data.csv](dataset/transformed_workforce_data.csv) | Feature-engineered analytical dataset with role benchmarks | 2004-09-01 to 2020-01-13 | 1,802 | 39 | CSV |

## Tech Stack

| Category | Technology | Purpose |
| :--- | :--- | :--- |
| Spreadsheet & BI | Microsoft Excel | Host workbook formulas (`YEARFRAC`, `IFS`, `VLOOKUP`, `CONCAT`), 10 PivotTables, slicers, timelines, and `DB Employee` / `DB Salary` dashboards |
| Programming Language | Python | Read-only XML workbook auditing, data cleaning, feature engineering, statistical testing, and regression modeling |
| Data Manipulation | Pandas, NumPy | Tabular transformations, quartile/bracket binning, role-level salary benchmarking, and Lorenz payroll concentration calculations |
| Statistical Analysis | SciPy, Scikit-learn | Welch's t-test, Mann-Whitney U, one-way ANOVA, Kruskal-Wallis H, Pearson/Spearman correlations, and OLS regression ($R^2$) |
| Dashboard Export | Excel COM, PyMuPDF | Read-only A3 landscape full-page PDF export and 250 DPI PNG rendering of the existing Excel dashboards |

## Analytical Workflow

All ten standard analytical stages were executed end-to-end and documented in detail within the [reports/](reports/) directory while preserving the original Excel dashboards intact.

| No. | Workflow | Status | Documentation |
| :---: | :--- | :--- | :--- |
| 1 | Business Understanding | Mandatory — Completed | [01. Business Understanding.md](reports/01.%20Business%20Understanding.md) |
| 2 | Data Understanding & Inspection | Mandatory — Completed | [02. Data Understanding.md](reports/02.%20Data%20Understanding.md) |
| 3 | Data Profiling & Quality Assessment | Mandatory — Completed | [03. Data Profiling & Quality Assessment.md](reports/03.%20Data%20Profiling%20%26%20Quality%20Assessment.md) |
| 4 | Data Cleaning | Conditional — Performed | [04. Data Cleaning.md](reports/04.%20Data%20Cleaning.md) |
| 5 | Data Transformation & Preparation | Conditional — Performed | [05. Data Transformation.md](reports/05.%20Data%20Transformation.md) |
| 6 | Exploratory Data Analysis (EDA) | Mandatory — Completed | [06. Exploratory Data Analysis.md](reports/06.%20Exploratory%20Data%20Analysis.md) |
| 7 | Statistical Analysis | Conditional — Performed | [07. Data Analysis.md](reports/07.%20Data%20Analysis.md) |
| 8 | Data Visualization | Mandatory — Completed | [08. Data Visualization.md](reports/08.%20Data%20Visualization.md) |
| 9 | Insight Generation & Interpretation | Mandatory — Completed | [09. Business Insights & Recommendations.md](reports/09.%20Business%20Insights%20%26%20Recommendations.md) |
| 10 | Reporting & Business Recommendation | Mandatory — Completed | [10. Data Analysis Presentation.md](reports/10.%20Data%20Analysis%20Presentation.md) |

## Data Cleaning

Data cleaning was executed deterministically in [02_clean_and_transform.py](scripts/02_clean_and_transform.py) on a read-only XML snapshot of `Main Data`, preserving 100% of the 1,802 employee records and exact payroll totals (\$316,839,614.00 monthly gross; \$274,145,126.25 monthly net). Rather than deleting extreme values or duplicate cohort codes, quality flags were appended so downstream analyses remain fully reconcilable with the source workbook.

| Data Issue | Scope & Count | Cleaning Action | Rationale |
| :--- | :--- | :--- | :--- |
| Trailing whitespace in `Role` | 90 rows (`"Presales "`, 4.99%) | Applied `.str.strip()` across all 10 string columns | Prevents category splitting during Python/SQL grouping and joins |
| Excel date serial numbers | 1,802 rows (`Date_of_Birth`, `Join_Date`) | Converted from `1899-12-30` epoch to ISO `YYYY-MM-DD` | Enables standardized temporal cohort and age-at-join calculations |
| Non-unique `Employee ID` | 1,552 rows sharing 250 cohort codes | Added `Is_Employee_ID_Unique` flag; enforced `Name_Id` as primary key | Avoids accidental 86.13% record loss from cohort-level `EMP-Dept-Role-Year` codes |
| Extreme salary values | 63 high IQR outliers (>\$396,513.88) and 6 low anomalies (<\$10,000) | Retained all rows; added `Is_Salary_IQR_Outlier` boolean flag | Preserves total payroll reconciliation while isolating anomalies for audit |
| Trailing empty XML columns | Columns `S`, `T`, `U` in `Main Data` | Excluded empty unheaded trailing columns during extraction | Produces a clean 20-column schema in `cleaned_workforce_data.csv` |

1. Extract `Main Data` cached values from XML without modifying `Global Workforce & HR Analytics Dataset.xlsx`.
2. Cast all six numeric compensation and demographic fields to `float64` with strict validation (`errors="raise"`).
3. Convert Excel serial dates for `Date_of_Birth` and `Join_Date` into ISO `YYYY-MM-DD` strings.
4. Strip leading/trailing whitespace across all categorical fields, resolving all 90 `"Presales "` entries.
5. Flag `Is_Employee_ID_Unique` and `Is_Salary_IQR_Outlier`, then export [cleaned_workforce_data.csv](dataset/cleaned_workforce_data.csv) and verify exact sum reconciliation.

## Data Transformation & Preparation

Feature engineering expanded the cleaned 20-column schema to 39 columns in [transformed_workforce_data.csv](dataset/transformed_workforce_data.csv), adding annualized payroll metrics, demographic and tenure brackets aligned to the workbook `Guide` rules, and role-level peer benchmarks while maintaining the 1-row-per-employee (`Name_Id`) grain.

| Transformation Group | Derived Features | Transformation Logic & Outcome |
| :--- | :--- | :--- |
| Temporal & Cohort Extraction | `Join_Year`, `Join_Month`, `Join_Quarter`, `Birth_Year`, `Age_At_Join` | Enables annual hiring wave analysis (2004–2020) and entry-age validation (20.77–50.62 years) |
| Annualized Compensation | `Gross_Salary_Annual_USD`, `Total_Deduction_Annual_USD`, `Net_Salary_Annual_USD` | Scales monthly USD figures by 12 (\$3.80B annual gross; \$3.29B annual net) |
| Demographic & Rule Segmentation | `Age_Group`, `Tenure_Bracket`, `Salary_Quartile`, `Country_Short` | Bins age (`<30`, `30-39`, `40-49`, `50+`) and tenure brackets (`0-5` to `>20` matching 5%–25% deduction tiers) |
| Role Peer Benchmarks | `Role_Mean_Salary`, `Role_Median_Salary`, `Role_Std_Salary`, `Role_Min_Salary`, `Role_Max_Salary`, `Salary_vs_Role_Median_Ratio`, `Role_Salary_ZScore` | Quantifies internal pay spread and compa-ratio positioning within each of the 19 roles |

1. Parse ISO date columns into `datetime64` to derive hiring year, month, quarter, birth year, and `Age_At_Join`.
2. Compute annualized gross, deduction, and net salary columns in USD.
3. Bin continuous variables into non-overlapping `Age_Group`, `Tenure_Bracket` (`right=True` matching Excel `IFS`), and `Salary_Quartile` (`qcut`) segments, plus `Country_Short` (`"USA"` for `"United States Of America"`).
4. Execute a many-to-one role aggregation merge to attach peer mean, median, standard deviation, min, max, median ratio, and within-role Z-score.
5. Validate zero missing values across all 39 columns and verify 100% alignment between `Tenure_Bracket` and `Deduction percentage per month`.

## Statistical Analysis

Because `Gross Salary` exhibits strong positive skewness (+2.442) and heavy tails (kurtosis +10.994), [03_eda_and_analysis.py](scripts/03_eda_and_analysis.py) pairs parametric tests (Welch's t-test, one-way ANOVA, OLS regression) with non-parametric rank tests (Mann-Whitney U, Kruskal-Wallis H, Spearman $\rho$). Statistical testing confirms that cross-country, cross-department, and cross-role pay differences are not significant, whereas gender differences and age/tenure associations are highly pronounced.

| Test / Model | Target & Grouping / Predictors | Statistic / $R^2$ | $p$-value | Analytical Conclusion ($\alpha = 0.05$) |
| :--- | :--- | :--- | :--- | :--- |
| Welch's t-test | `Gross Salary` by `Gender` | $t = 10.6465$ | $1.83 \times 10^{-25}$ | Statistically significant mean gap (Male \$189,332 vs. Female \$140,560) |
| Mann-Whitney U | `Gross Salary` by `Gender` | $U = 424,321.0$ | $1.03 \times 10^{-23}$ | Statistically significant median gap (Male \$166,308 vs. Female \$119,557) |
| ANOVA / Kruskal-Wallis | `Gross Salary` by `Country` (7 groups) | $F = 0.4653$ / $H = 3.7666$ | $0.8344$ / $0.7082$ | Not significant — global compensation is geographically homogeneous |
| ANOVA / Kruskal-Wallis | `Gross Salary` by `Department` (6 groups) | $F = 1.1032$ / $H = 6.7481$ | $0.3566$ / $0.2401$ | Not significant — within-department spread exceeds between-department variance |
| ANOVA / Kruskal-Wallis | `Gross Salary` by `Role` (19 groups) | $F = 0.8408$ / $H = 22.2307$ | $0.6525$ / $0.2219$ | Not significant — job titles do not drive distinct pay bands |
| OLS Regression (`Tenure + Age`) | `Gross Salary ~ Tenure + Age` | $R^2 = 0.4263$ (42.63%) | — | Age ($\rho = +0.6802$) and tenure ($\rho = +0.4218$) explain nearly all modeled variance |
| OLS Regression (Full Model) | `Role + Country + Gender + Tenure + Age` | $R^2 = 0.4423$ (44.23%) | — | Adding Role, Country, and Gender adds only +1.60% $R^2$; `Gender_Male` residual = +\$24,057.67/mo |

```python
# Excerpt from scripts/03_eda_and_analysis.py — Non-parametric tests & OLS variance decomposition
t_stat, t_p = stats.ttest_ind(m_sal, f_sal, equal_var=False)
u_stat, u_p = stats.mannwhitneyu(m_sal, f_sal, alternative="two-sided")

ctry_groups = [g[sal_col].values for _, g in df.groupby("Country")]
f_ctry, p_ctry = stats.f_oneway(*ctry_groups)
kw_ctry, kw_p_ctry = stats.kruskal(*ctry_groups)
```

## Data Dictionary

Core and engineered fields present in [transformed_workforce_data.csv](dataset/transformed_workforce_data.csv) (grain: 1 row per unique `Name_Id`):

| Field | Data Type | Description |
| :--- | :--- | :--- |
| `Employee ID` | String | Cohort group code formatted as `EMP-<Dept>-<RoleId>-<JoinYear>` (250 unique codes; non-unique identifier) |
| `Name_Id` | String | Official unique employee primary key (`N1934`–`N20852`, 1,802 unique values) |
| `Name` | String | Full employee name (1,802 unique values) |
| `Gender_Id` / `Gender` | String | Gender code (`M`/`F`) and full label (`Male`/`Female`) |
| `Role_Id` / `Role` | String | Role identifier (`R1`–`R19`) and cleaned job title (19 roles; trailing space fixed on `Presales`) |
| `Department` | String | Organizational unit across 6 departments (`Engineering and Data`, `Operation`, `Product Management`, `Sales and Marketing`, `HR`, `Finance`) |
| `Country_Id` / `Country` / `Country_Short` | String | Country code (`C1`–`C7`), full country name, and standardized short label (`USA` for `United States Of America`) |
| `Date_of_Birth` / `Age` | Date / Float | Birth date (`YYYY-MM-DD`) and decimal age evaluated as of `2026-11-05` via Excel `YEARFRAC` |
| `Join_Date` / `Tenure_in_org_in_year` | Date / Float | Hire date (`YYYY-MM-DD`, 2004-09-01 to 2020-01-13) and decimal organizational tenure in years |
| `Gross Salary (US Dollar) per month` | Float | Monthly gross compensation in USD (\$256.00 to \$1,024,965.00) |
| `Deduction percentage per month` | Float | Progressive tenure-based deduction tier (0.10, 0.15, 0.20, or 0.25) |
| `Total Deduction per month` / `Net Salary (US Dollar) per month` | Float | Monthly deduction amount (`Gross * Deduction %`) and monthly take-home pay (`Gross - Deduction`) in USD |
| `Is_Employee_ID_Unique` / `Is_Salary_IQR_Outlier` | Boolean | Data quality flags marking unique cohort IDs and `1.5 * IQR` salary outliers |
| `Join_Year` / `Join_Month` / `Join_Quarter` / `Age_At_Join` | Integer / String / Float | Temporal cohort attributes and validated entry age at hiring (20.77–50.62 years) |
| `Gross_Salary_Annual_USD` / `Net_Salary_Annual_USD` | Float | Annualized 12-month gross and net compensation in USD |
| `Age_Group` / `Tenure_Bracket` / `Salary_Quartile` | Categorical | Segment labels for age (`<30` to `50+`), deduction-aligned tenure brackets, and salary quartiles |
| `Salary_vs_Role_Median_Ratio` / `Role_Salary_ZScore` | Float | Employee gross salary relative to role median and within-role standardized Z-score |

## Data Pipeline & ETL

The analytical pipeline reads the source Excel workbook strictly in read-only XML mode, snapshots raw cached values, applies deterministic cleaning and feature enrichment, and cross-validates outputs against the workbook's `Pivot` sheet.

```mermaid
flowchart LR
    A["Global Workforce & HR Analytics Dataset.xlsx<br/>(8 Sheets, Read-Only XML)"] --> B["01_inspect_and_profile.py<br/>Schema, Formulas, PivotCache & Quality Audit"]
    A --> C["02_clean_and_transform.py<br/>Snapshot Extraction"]
    C --> D["raw_main_data_snapshot.csv<br/>(1,802 x 18)"]
    D --> E["Cleaning & Flagging<br/>Trim Role, ISO Dates, Quality Flags"]
    E --> F["cleaned_workforce_data.csv<br/>(1,802 x 20)"]
    F --> G["Feature Engineering<br/>19 Derived Columns & Role Benchmarks"]
    G --> H["transformed_workforce_data.csv<br/>(1,802 x 39)"]
    H --> I["03_eda_and_analysis.py<br/>Hypothesis Tests, OLS & Pivot Reconciliation"]
```

1. **Read-Only Workbook Inspection:** [01_inspect_and_profile.py](scripts/01_inspect_and_profile.py) parses `workbook.xml`, `sharedStrings.xml`, worksheet formulas, `pivotTables`, `charts`, and `slicers` without opening or altering the Excel file.
2. **Raw Snapshot & Cleaning:** [02_clean_and_transform.py](scripts/02_clean_and_transform.py) writes [raw_main_data_snapshot.csv](dataset/raw_main_data_snapshot.csv), standardizes types/dates/strings, adds quality flags, and exports [cleaned_workforce_data.csv](dataset/cleaned_workforce_data.csv).
3. **Feature Enrichment:** The same script engineers 19 temporal, annualized, segmented, and peer-benchmark columns into [transformed_workforce_data.csv](dataset/transformed_workforce_data.csv).
4. **Statistical Modeling & Reconciliation:** [03_eda_and_analysis.py](scripts/03_eda_and_analysis.py) executes univariate/multivariate breakdowns, non-parametric and parametric hypothesis tests, OLS $R^2$ decomposition, Lorenz shares, and cached `Pivot` reconciliation.

## Data Visualizations

The visual storytelling combines the compensation dashboard view and the 15-slide executive presentation deck (`Slide 01` through `Slide 16`), progressing from workbook dashboard telemetry through business context, statistical testing, and prioritized governance actions.

### Slide 01 — Salary Analytics Dashboard Overview (`DB Salary`)

![Slide 01 — Salary Analytics Dashboard Overview](screenshots/Slide%2001.webp)

This view captures the interactive `DB Salary` worksheet inside the source Excel workbook, comparing monthly net salary extremes (`Highest Salary` in blue bars and `Lowest Salary` in red bars) alongside `Average Salary` trendlines across departments, countries, and all 19 roles. Slicers for `Department`, `Role`, `Country`, `Gender`, and a `Join_Date` timeline enable dynamic filtering while callout cards highlight top and bottom segments (`Sales and Marketing` vs. `Finance`; `Germany` vs. `France`; `Marketing` vs. `Accounting`).

### Slide 02 — Executive Cover & Project Identity

![Slide 02 — Executive Cover & Project Identity](screenshots/Slide%2002.webp)

The opening presentation slide establishes the analytical scope for the 2026 review of **Global Workforce & Compensation Analysis** authored by Yohanes Dimas Pratama. Set against a dark executive theme with global network and analytics imagery, it frames the engagement as a unified HR and Finance evaluation of workforce distribution and pay equity.

### Slide 03 — Executive Summary & Core KPIs

![Slide 03 — Executive Summary & Core KPIs](screenshots/Slide%2003.webp)

Three headline KPI cards summarize the global operational footprint: **1,802** unique employees across **7** countries generating **\$316.84M** in monthly gross payroll (\$3.80B annualized). The summary distills the central analytical conclusion that workforce distribution is geographically balanced, hiring surged between 2017 and 2019, and age plus tenure drive compensation far more strongly than country or role.

### Slide 04 — Business Context & Four Analytical Pillars

![Slide 04 — Business Context & Four Analytical Pillars](screenshots/Slide%2004.webp)

This four-quadrant framework structures the core business problem around **01 Consistency** (cross-country policy comparability), **02 Explainability** (separating true pay drivers from spurious correlations), **03 Fairness** (diagnosing gender pay gaps and payroll concentration), and **04 Control** (flagging compensation anomalies without altering the source workbook). It aligns executive stakeholders on why descriptive dashboard metrics alone are insufficient for pay governance.

### Slide 05 — Business Objectives & Analytical Questions

![Slide 05 — Business Objectives & Analytical Questions](screenshots/Slide%2005.webp)

Structured into two columns, the left panel outlines the four business objectives—mapping global workforce distribution, reconciling core payroll metrics, evaluating compensation drivers, and prioritizing HR–Finance actions—while the right panel maps them to five explicit analytical questions. This pairing guarantees complete traceability from executive information needs to statistical tests.

### Slide 06 — Dataset Overview & Analytical Architecture

![Slide 06 — Dataset Overview & Analytical Architecture](screenshots/Slide%2006.webp)

Summary cards highlight the **8-sheet** workbook architecture, **unique employee** granularity (`Name_Id`), and **7-country** coverage, paired with a three-stage flow diagram (`Main Data` $\rightarrow$ `Feature Layer` $\rightarrow$ `Pivot / Dashboard`). The visual underscores how derived analytical features bridge raw cached Excel tables and executive dashboard reporting without breaking reconciliation.

### Slide 07 — Data Quality & Preparation Pipeline

![Slide 07 — Data Quality & Preparation Pipeline](screenshots/Slide%2007.webp)

A four-step pipeline card sequence (**01 Audit**, **02 Clean**, **03 Engineer**, **04 Validate**) documents how trailing whitespace on 90 `Presales` rows, cohort `Employee ID` duplication, and 69 extreme salary values were handled transparently. The footer reinforces the three governing pipeline principles: reproducible, traceable, and source-preserving execution.

### Slide 08 — Analytical Methodology & 10-Stage Framework

![Slide 08 — Analytical Methodology & 10-Stage Framework](screenshots/Slide%2008.webp)

This ten-card workflow grid spans **01 Frame** through **10 Recommend**, highlighting **08 Model** as the analytical pivot point. Because `Gross Salary` is heavily right-skewed (+2.442 skewness), the methodology emphasizes median and rank-based comparisons (`Mann-Whitney U`, `Kruskal-Wallis`), robust variance decomposition, and effect-size interpretation rather than relying solely on $p$-values.

### Slide 09 — Overall Performance & Dashboard Reconciliation

![Slide 09 — Overall Performance & Dashboard Reconciliation](screenshots/Slide%2009.webp)

Reconciling **1,802** employees, **7** countries, and **\$316.84M** monthly gross payroll across `DB Employee` and `DB Salary`, this slide illustrates the formal reconciliation bridge between raw `Main Data` (evaluated at `2026-11-05`) and cached `Pivot` views. Documenting the `TODAY()` cache drift upfront prevents stakeholders from misinterpreting minor differences in average age (38.32 vs. 37.68) and tenure (10.38 vs. 9.74).

### Slide 10 — Key Findings I: Global Footprint & Hiring Wave

![Slide 10 — Key Findings I: Global Footprint & Hiring Wave](screenshots/Slide%2010.webp)

Highlighting the **2017–2019** hiring surge on a five-year timeline (`2016`–`2020`), this visual demonstrates how 52.44% of the active workforce (945 hires) joined during those three peak years, with strong July seasonality (327 hires, 18.15%). Meanwhile, headcount across the 7 operating countries remains evenly distributed between 12.99% (France) and 15.65% (England), reducing single-market concentration risk.

### Slide 11 — Key Findings II: Compensation Drivers Comparison

![Slide 11 — Key Findings II: Compensation Drivers Comparison](screenshots/Slide%2011.webp)

Horizontal strength bars contrast demographic seniority indicators against structural categories, illustrating that **Age** ($\rho = +0.6802$) and **Tenure** ($\rho = +0.4218$) exhibit strong positive associations with salary ($R^2 = 42.63\%$), while **Country** ($p = 0.708$) and **Role** ($p = 0.222$) show weak explanatory power. The implication is clear: compensation currently scales with age and tenure rather than geographic cost of living or job family.

### Slide 12 — Key Findings III: Gender Pay Gap, Concentration & Anomalies

![Slide 12 — Key Findings III: Gender Pay Gap, Concentration & Anomalies](screenshots/Slide%2012.webp)

Three diagnostic cards surface the primary compensation risks: a statistically significant **Gender Pay Gap** (-25.76% unadjusted; -\$24,058/month residual after controls), **Top 20% Payroll Concentration** (absorbing **38.13%** of total gross payroll), and **Low Salary Anomalies** (6 records under \$10,000/month, down to \$256). Together, they pinpoint immediate targets for payroll verification and pay equity auditing.

### Slide 13 — Business Insights & Causal Boundaries

![Slide 13 — Business Insights & Causal Boundaries](screenshots/Slide%2013.webp)

A side-by-side decision matrix separates **Actionable Decisions** (prioritizing tenure and pay-progression governance, auditing the 2017–2019 hiring cohort, and enforcing single-source HR–Finance reconciliation) from **Unsupported Claims** (correlation is not causation, raw pay gaps do not automatically prove discrimination without job-grade data, and salary anomalies require operational verification). This disciplined framing protects leadership from premature policy overreach.

### Slide 14 — Business Recommendations & Phased Action Plan

![Slide 14 — Business Recommendations & Phased Action Plan](screenshots/Slide%2014.webp)

The roadmap organizes interventions into three execution horizons: **P0 (0–30 days)** owned by HR Analytics + Finance for KPI reconciliation, low-salary validation, and controlled pay-gap definitions; **P1 (31–60 days)** owned by Comp & Benefits for role band calibration and Top 20% cohort review; and **P2 (61–90 days)** owned by HRBP + Leadership for recurring governance and monitoring.

### Slide 15 — Conclusion & 30-Day Execution Sprint

![Slide 15 — Conclusion & 30-Day Execution Sprint](screenshots/Slide%2015.webp)

Synthesizing the strategic takeaway—that global scale need not mean uncontrolled compensation complexity—this closing slide maps the first 30 days into three 10-day milestones: **Days 1–10** (lock KPI definitions), **Days 11–20** (validate gender gaps and salary anomalies), and **Days 21–30** (confirm action owners and governance cadence).

### Slide 16 — Appendix: Technical & Metric Reconciliation Summary

![Slide 16 — Appendix: Technical & Metric Reconciliation Summary](screenshots/Slide%2016.webp)

The appendix table provides an audit-ready reconciliation matrix linking `Main Data` metrics (`1,802` employees, `\$316.84M` gross payroll, `7` countries, and right-skew-aware statistical modeling) to their corresponding `Pivot / DB` views (`DB Employee` and `DB Salary`). It notes explicitly that all $R^2$ values and test statistics trace directly to validated script outputs and documented workbook artifacts.

## Dashboard

The existing Excel dashboard suite inside [Global Workforce & HR Analytics Dataset.xlsx](dataset/Global%20Workforce%20%26%20HR%20Analytics%20Dataset.xlsx) separates workforce analytics (`DB Employee`) and compensation analytics (`DB Salary`) into two synchronized full-page views connected via navigation buttons and shared PivotTable slicers, preserved untouched and exported at 250 DPI (`4134 × 2924` px).

![Employee Analytics Full-Page Dashboard](dashboard/exports/dashboard_excel_employee_full-page.png)

![Salary Analytics Full-Page Dashboard](dashboard/exports/dashboard_excel_salary_full-page.png)

The `DB Employee` canvas places five executive KPI cards and a Bing-powered global filled map across the upper panel, paired with gender composition (`3D Pie`), country/department horizontal bar charts, a monthly recruitment timeline line chart, and a full-width 19-role column chart. The `DB Salary` canvas pairs six highest/lowest highlight callout cards with three dual-axis combo charts (`Salary by Department`, `Salary by Country`, and `Salary by Role`) displaying monthly net salary maxima, minima, and averages.

**Key Performance Indicators (KPIs):**
- **Total Headcount & Gender Split:** `1,802` employees (`1,303` Male / `72.31%` and `499` Female / `27.69%`), reconciled 100% across `Main Data` and `Pivot`.
- **Top Geography & Department:** `England` leads headcount (`282` employees, `15.65%`) and `Engineering and Data` leads departmental staffing (`562` employees, `31.19%`).
- **Average Age & Tenure:** `38.32 years` age and `10.38 years` tenure in `Main Data` (`2026-11-05`), reflected as `37.7` and `9.7` in the pre-refresh `PivotTable5` cache on `DB Employee`.
- **Monthly Gross & Net Payroll:** `\$316,839,614.00` monthly gross payroll (`Mean $175,826.64`, `Median $150,330.00`) and `\$274,145,126.25` monthly net payroll (`Mean $152,133.81`, `Median $131,155.18`) after a `13.48%` effective deduction rate.
- **Compensation Extremes (Net Monthly):** Highest single net salary by country appears in `Germany` (`\$871,360.20`), highest department average in `Sales and Marketing` (`\$160,580.91` in `Main Data` / `\$161,860` in `DB Salary` cache), and lowest in `Finance` (`\$137,935.51` / `\$138,806`).

**Interactive Features & Slicers:**
- **Cross-Dashboard Slicers:** Four synchronized slicers (`Department`, `Role`, `Country`, `Gender`) filter all underlying PivotTables and visual charts simultaneously.
- **Join Date Timeline:** Interactive year-level timeline slicer (`2004`–`2020`) isolating historical hiring cohorts.
- **Sheet Navigation Buttons:** Vector-styled `Employee` and `Salary` cards in the top-left header switch seamlessly between `DB Employee` and `DB Salary`.

**Deliverable & Access Links:**
- **Dashboard Source Workbook:** [Global Workforce & HR Analytics Dataset.xlsx](dataset/Global%20Workforce%20%26%20HR%20Analytics%20Dataset.xlsx)
- **Full-Page Employee Export:** [dashboard_excel_employee_full-page.png](dashboard/exports/dashboard_excel_employee_full-page.png)
- **Full-Page Salary Export:** [dashboard_excel_salary_full-page.png](dashboard/exports/dashboard_excel_salary_full-page.png)

## Key Findings & Insights

Evidence from the 1,802 employee records reveals a compensation structure driven primarily by age and seniority rather than geography or job title, alongside a persistent gender pay gap and extreme within-role salary dispersion.

- **Age and Tenure Dominate Compensation Variance:** `Age` ($\rho = +0.6802$) and `Tenure` ($\rho = +0.4218$) jointly explain **42.63%** of gross salary variance, whereas `Country`, `Department`, and `Role` differences are statistically non-significant.
- **Structural Gender Representation & Pay Gap:** Women represent **27.69%** of headcount and receive **22.14%** of gross payroll, with an unadjusted mean pay gap of **-25.76%** (\$48,772.10/month) and a residual gap of **-\$24,057.67/month** after controlling for age, tenure, department, and country (while the `<30` cohort is nearly equal at -2.68%).
- **2017–2019 Hiring Wave & Q3 Seasonality:** Over half of all active employees (**52.44%**, 945 hires) were recruited between 2017 and 2019, with **38.18%** of historical hiring concentrated in Q3 and peaking sharply in **July (327 hires, 18.15%)**.
- **Top-Heavy Payroll Concentration & Extreme Outliers:** The Top 20% earners absorb **38.13%** of gross payroll (Top 10% absorb **23.15%**), while 63 high-end IQR outliers (>\$396,513.88) and 6 low-end records (<\$10,000, minimum \$256) create extreme spread ratios inside identical roles.
- **Workbook Governance Risks:** `Employee ID` collides across 1,552 rows (only 250 unique cohort codes), `"Presales "` carries trailing whitespace in 90 rows, and `TODAY()` formulas shift `Main Data` metrics ahead of unrefreshed `Pivot` caches.

| Finding | Evidence / Metric | Interpretation |
| :--- | :--- | :--- |
| Seniority-Driven Pay Structure | `Age` $\rho = +0.6802$; `Tenure + Age` $R^2 = 42.63\%$; median rises from \$73,813 (`<30`) to \$404,523 (`50+`) | Compensation scales steeply with employee age and tenure across a globally uniform USD structure |
| Non-Significant Role & Country Effects | Kruskal-Wallis: `Country` $p = 0.7082$, `Department` $p = 0.2401$, `Role` $p = 0.2219$ | Absence of formal role-based salary bands produces wide overlap across regions and job titles |
| Persistent Gender Pay Disparity | Unadjusted mean gap `-25.76%`; Mann-Whitney $p = 1.03 \times 10^{-23}$; OLS residual `-$24,057.67/mo` | Pay gap warrants a grade-adjusted equity audit (note: missing `Job_Level` prevents causal claims) |
| Hiring Surge & Improving Diversity | `52.44%` hired in 2017–2019; female share grew from ~11%–15% (2006–2011) to `34.33%` (2019) | Recent hiring cohorts substantially improved gender diversity and reached near-parity below age 30 |
| Payroll Concentration & Anomalies | Top 20% = `38.13%` of payroll; `6` records <\$10,000 (`$256`–`$3,898`); `63` IQR outliers | Unverified low-salary records and extreme top spreads indicate missing pay caps and potential input errors |

## Reporting & Business Recommendations

Translating the quantitative findings into operational governance, HR and Finance leadership should prioritize master data integrity and anomaly verification before rolling out formal role-based salary bands and grade-adjusted pay equity reviews. Note that because `Job_Level` and `Performance_Rating` are absent from the dataset, pay-gap findings represent descriptive associations requiring enrichment before corrective adjustments.

1. **Audit Low-Salary Anomalies & Extreme Outliers (P0 — Weeks 1–2):** Verify the 6 records under \$10,000/month (\$256–\$3,898) and 63 high-end IQR outliers (>\$396,513.88) against payroll contracts to confirm whether low values reflect unit-entry errors, stipends, or part-time terms.
2. **Remediate HR Workbook Data Governance (P0 — Weeks 1–2):** Establish `Name_Id` as the official primary key, trim trailing whitespace on `"Presales "` in `Department!B16`, replace volatile `TODAY()` references with an explicit snapshot date cell, and enable automatic PivotCache refresh on open.
3. **Enrich Job Grades & Conduct Gender Pay Equity Audit (P1 — Months 1–2):** Add `Job_Level` and `Performance_Rating` fields to the HRIS schema and evaluate residual pay gaps within high-disparity units (`HR`, `Sales and Marketing`, and `Germany`).
4. **Establish Global Role-Based Salary Bands (P1 — Quarter 1):** Define formal Min–Mid–Max pay corridors across all 19 roles to curb extreme internal spreads (e.g., `Data Analyst` \$736–\$942,563) and manage aging-driven payroll escalation.
5. **Align Hiring & Retention Capacity for Q3 Peaks (P2 — Pre-Q2):** Plan recruitment budgets and onboarding capacity ahead of the seasonal Q3 hiring surge (July accounts for 18.15% of historical hires) while sustaining the $\ge 35\%$ female hiring momentum achieved in 2019–2020.

## Analysis Presentation

A 15-slide executive presentation deck summarizes the business problem, dataset scope, quality audit, statistical methodology, dashboard reconciliation, key findings, and phased 90-day action plan for HR, Finance, and executive leadership.

- **Deck Coverage:** Executive Summary, Business Context & Objectives, Workbook Scope & Data Cleaning, Robust Statistical Approach, Reconciled Dashboard Overview, Workforce & Compensation Findings I–III, Causal Boundaries, Phased P0–P2 Roadmap, and Technical Reconciliation Appendix.
- **PowerPoint Deliverable:** [Global_Workforce_and_Compensation_Analysis.pptx](presentation/Global_Workforce_and_Compensation_Analysis.pptx)
- **PDF Deliverable:** [Global_Workforce_and_Compensation_Analysis.pdf](presentation/Global_Workforce_and_Compensation_Analysis.pdf)

## Reproducibility & Execution

Both the Python analytical pipeline and the Microsoft Excel dashboard workbook can be inspected and reproduced locally without altering the source Excel file.

1. Clone the repository and navigate to the project directory:
   ```bash
   git clone https://github.com/weztcy/Global-Workforce-Compensation-Analysis.git
   cd "Global Workforce & Compensation Analysis"
   ```
2. Create a Python virtual environment and install the analytical dependencies:
   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   pip install pandas numpy scipy scikit-learn
   ```
3. Run the read-only profiling, cleaning/transformation, and statistical analysis scripts in sequence:
   ```bash
   python scripts/01_inspect_and_profile.py
   python scripts/02_clean_and_transform.py
   python scripts/03_eda_and_analysis.py
   ```
4. Open [Global Workforce & HR Analytics Dataset.xlsx](dataset/Global%20Workforce%20%26%20HR%20Analytics%20Dataset.xlsx) in Microsoft Excel to interact with the `DB Employee` and `DB Salary` slicers (`Department`, `Role`, `Country`, `Gender`) and the `Join_Date` timeline; run **Data → Refresh All** if evaluating live `TODAY()` formulas against current dates.

## Contributing

Contributions to extend the statistical modeling, automate workbook validation, or enhance documentation are welcome through the standard pull request workflow.

1. Fork the repository.
2. Create a feature branch for your change (`git checkout -b feature/your-enhancement`).
3. Make the required updates while preserving read-only integrity on the source Excel dataset.
4. Validate your changes by re-running the Python analysis scripts and verifying reconciliation totals.
5. Commit and push your branch to your fork.
6. Open a pull request with a clear explanation of your changes and test results.

## License

This project is licensed under the MIT License.
See the [LICENSE](LICENSE) file for details.

## Author & Contact

**Yohanes Dimas Pratama**

- GitHub: [github.com/weztcy](https://github.com/weztcy)
- Portfolio: [yohanesdimas.com](https://yohanesdimas.com)
- LinkedIn: [linkedin.com/in/yohanes-dimas](https://www.linkedin.com/in/yohanes-dimas)
