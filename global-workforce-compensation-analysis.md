# Portfolio Project Data — Global Workforce & Compensation Analysis

- **Category:** `data-analysis` (`Data Analytics`)
- **Accent Color:** `emerald`
- **Target Assets Folder:** `public/images/projects/global_workforce_compensation_analysis/`
- **Required Local Images:** `banner.webp`, `slide01.webp` .. `slide16.webp`

## TypeScript Data (`ProjectCaseStudy`)

```typescript
{
  "id": "global-workforce-compensation-analysis",
  "code": "PRO-62 // DA-02",
  "title": "Global Workforce & Compensation Analysis",
  "category": "data-analysis",
  "categoryLabel": "Data Analytics",
  "year": "2026",
  "status": "Completed",
  "accentColor": "emerald",
  "repoUrl": "https://github.com/weztcy/Global-Workforce-Compensation-Analysis",
  "license": "MIT License",
  "banner": "/images/projects/global_workforce_compensation_analysis/banner.webp",
  "summary": "Audits 1,802 global employee records across 7 countries, identifying age-tenure pay drivers, gender pay gaps, and data governance improvements.",
  "projectDescription": "End-to-end hybrid workforce and compensation analytics on 1,802 global employees across 7 countries, 6 departments, and 19 roles. Integrates interactive Excel dashboards with Python statistical testing, OLS modeling, and data quality audits to guide pay equity and salary banding.",
  "architectureSummary": "Read-Only Excel Workbook XML Extraction -> Python Cleaning & 19-Feature Engineering -> Non-Parametric Tests & OLS Regression -> Pivot Dashboard Reconciliation & Executive Deck",
  "techStack": [
    "Microsoft Excel",
    "Power Pivot",
    "Python",
    "Pandas",
    "NumPy",
    "SciPy",
    "Scikit-learn",
    "PyMuPDF"
  ],
  "telemetryMatrix": {
    "projectType": "Hybrid HR & Compensation Analytics",
    "targetPlatform": "Microsoft Excel & Python Analytics",
    "primaryDomain": "Global Workforce & Compensation",
    "architecturePipeline": "Excel Pivot Model & Python Validation",
    "testingAndAudit": "Verified",
    "projectStatus": "Completed",
    "projectYear": "2026"
  },
  "dataAnalyticsProjectInfo": {
    "projectType": "Excel Dashboard & Statistical Workforce Study",
    "developmentStatus": "Completed",
    "analysisYear": "2026",
    "dataDomain": "Global HR & Workforce Compensation",
    "projectCategory": "Data Analytics"
  },
  "dataAnalyticsBusinessContext": "Multinational operations spanning 7 countries require evidence-based visibility into workforce distribution, extreme compensation spreads ($256 to $1,024,965/month), a 25.76% unadjusted gender pay gap, progressive deduction impacts, and PivotCache reconciliation across existing Excel HR dashboards.",
  "dataAnalyticsAnalyticalObjectives": [
    {
      "title": "Global Workforce & Hiring Cohort Mapping",
      "description": "Quantify headcount distribution across 7 countries, 6 departments, 19 roles, gender ratios, and historical 2004-2020 recruitment waves.",
      "targetMetric": "1,802 Unique Employees"
    },
    {
      "title": "Payroll Reconciliation & Compensation Profiling",
      "description": "Measure gross salary, progressive 10%-25% tenure deductions, and net take-home pay floors, medians, and ceilings while reconciling Main Data against Excel PivotCache.",
      "targetMetric": "$316.84M Monthly Gross"
    },
    {
      "title": "Statistical Pay Driver Isolation",
      "description": "Evaluate whether salary variance is driven by geography, department, role, gender, age, or tenure using non-parametric tests and OLS regression.",
      "targetMetric": "44.23% Full Model R2"
    },
    {
      "title": "Gender Pay Equity & Anomaly Detection",
      "description": "Test gender salary disparities before and after demographic controls while flagging extreme low/high-end salary outliers and HRIS key governance risks.",
      "targetMetric": "69 Flagged Extremes"
    }
  ],
  "dataAnalyticsDatasetOverview": {
    "dataSource": "Global Workforce & HR Analytics Dataset.xlsx (8 sheets)",
    "dataPeriod": "2004-09-01 to 2020-01-13 (Snapshot 2026-11-05)",
    "recordsCount": "1,802 Employees",
    "variablesCount": "18 Core / 39 Transformed",
    "description": "Individual-level global HR dataset keyed by unique Name_Id across 7 countries, 6 departments, and 19 roles, capturing demographics, hiring dates, gross monthly USD salary, progressive tenure deductions, net salary, 10 Excel PivotTables, and two interactive dashboards."
  },
  "dataAnalyticsDataPreparation": [
    {
      "step": "01",
      "title": "Read-Only XML Snapshot Extraction",
      "description": "Extracted Main Data, Employee, and Department tables directly from the Excel XML archive into raw_main_data_snapshot.csv while keeping the original .xlsx SHA-256 checksum intact.",
      "badge": "Source Preserving"
    },
    {
      "step": "02",
      "title": "Whitespace & ISO Date Standardization",
      "description": "Applied string stripping across all 10 categorical fields to fix 90 trailing-space 'Presales ' records and converted Excel serial dates into ISO YYYY-MM-DD format.",
      "badge": "Hygiene Fix"
    },
    {
      "step": "03",
      "title": "Primary Key Enforcement & Outlier Flagging",
      "description": "Designated Name_Id as the true primary key after detecting 1,552 rows sharing 250 cohort Employee IDs, and retained 63 high-end IQR outliers and 6 low-end records (<$10,000) with boolean flags.",
      "badge": "Quality Flagging"
    },
    {
      "step": "04",
      "title": "19-Feature Engineering & Role Benchmarking",
      "description": "Derived Join_Year, Join_Month, Age_At_Join, annualized USD payroll columns, Age_Group, Tenure_Bracket, Salary_Quartile, and peer role compa-ratios in transformed_workforce_data.csv.",
      "badge": "Feature Layer"
    }
  ],
  "analyticalMethodology": {
    "summary": "Combines Excel PivotTable reconciliations with non-parametric and parametric hypothesis testing (Mann-Whitney U, Welch t-test, Kruskal-Wallis H, ANOVA), Spearman/Pearson correlations, and OLS regression on heavily right-skewed payroll distributions (skewness +2.442) to isolate salary drivers.",
    "methods": [
      {
        "name": "Robust Descriptive & Lorenz Profiling",
        "description": "Evaluated medians, interquartile ranges, percentiles (P01-P99), skewness (+2.442), kurtosis (+10.994), and top-earner payroll shares to prevent mean distortion.",
        "badge": "Distribution Audit"
      },
      {
        "name": "Two-Group & Multi-Group Hypothesis Testing",
        "description": "Applied Welch's t-test and Mann-Whitney U for gender pay gaps, alongside One-Way ANOVA and Kruskal-Wallis H across 7 countries, 6 departments, and 19 roles.",
        "badge": "Hypothesis Testing"
      },
      {
        "name": "Correlation & OLS Variance Decomposition",
        "description": "Computed Pearson r and Spearman rho matrices plus nested OLS linear and log-salary regression models to quantify marginal R-squared contributions per predictor.",
        "badge": "OLS Modeling"
      },
      {
        "name": "Excel PivotCache & Formula Reconciliation",
        "description": "Cross-verified all 10 PivotTables and DB Employee / DB Salary KPIs against Main Data to explain cache offsets caused by volatile YEARFRAC(..., TODAY()) formulas.",
        "badge": "BI Reconciliation"
      }
    ]
  },
  "analysisWorkflow": {
    "summary": "A structured 10-stage analytical pipeline progressing from business framing and workbook XML inspection through quality profiling, non-destructive cleaning, 19-feature engineering, statistical testing, dashboard export verification, and executive presentation.",
    "steps": [
      {
        "stepNumber": "01",
        "phase": "Framing",
        "title": "Business Understanding",
        "description": "Defined 4 objectives, 5 analytical questions, 10 baseline KPIs, and source-preservation constraints from the workbook Guide sheet."
      },
      {
        "stepNumber": "02",
        "phase": "Ingestion",
        "title": "Data Understanding & Inspection",
        "description": "Audited all 8 workbook sheets, 10 PivotTables, 4 slicers, 2 timelines, and lookup relationships via 01_inspect_and_profile.py."
      },
      {
        "stepNumber": "03",
        "phase": "Profiling",
        "title": "Data Profiling & Quality Assessment",
        "description": "Confirmed 100% completeness on Main Data while identifying Employee ID cohort duplication, trailing spaces, 69 salary extremes, and PivotCache lag."
      },
      {
        "stepNumber": "04",
        "phase": "Cleaning",
        "title": "Non-Destructive Data Cleaning",
        "description": "Trimmed 90 'Presales ' strings, converted serial dates to ISO format, and generated quality flags in cleaned_workforce_data.csv."
      },
      {
        "stepNumber": "05",
        "phase": "Preparation",
        "title": "Feature Engineering & Benchmarking",
        "description": "Engineered 19 temporal, annualized payroll, tenure bracket, and role compa-ratio variables into transformed_workforce_data.csv."
      },
      {
        "stepNumber": "06",
        "phase": "Exploration",
        "title": "Exploratory Data Analysis",
        "description": "Analyzed country balance, 2017-2019 hiring surges, July seasonality, multivariate gender-age slices, and Lorenz concentration."
      },
      {
        "stepNumber": "07",
        "phase": "Testing",
        "title": "Statistical Testing & OLS Modeling",
        "description": "Executed Welch, Mann-Whitney U, ANOVA, Kruskal-Wallis, and OLS regression via 03_eda_and_analysis.py to isolate age and tenure effects."
      },
      {
        "stepNumber": "08",
        "phase": "Visualization",
        "title": "Dashboard Preservation & Export",
        "description": "Exported full-page 4134x2924 px PNG renders of DB Employee and DB Salary from temporary workbook copies at 250 DPI."
      },
      {
        "stepNumber": "09",
        "phase": "Synthesis",
        "title": "Business Insights & Recommendations",
        "description": "Translated evidence into P0-P2 governance, pay equity, and salary-banding action plans while separating correlation from causation."
      },
      {
        "stepNumber": "10",
        "phase": "Delivery",
        "title": "Executive Presentation Deck",
        "description": "Compiled a 15-slide executive presentation exported to PPTX and PDF alongside visual slide documentation."
      }
    ]
  },
  "dataAnalyticsPresentationSlides": [
    {
      "slideNumber": 1,
      "title": "Salary Dashboard Interactive Overview (DB Salary)",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide01.webp"
    },
    {
      "slideNumber": 2,
      "title": "Cover Slide — Global Workforce & Compensation Analysis",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide02.webp"
    },
    {
      "slideNumber": 3,
      "title": "Executive Summary — Scale, Payroll & Core Drivers",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide03.webp"
    },
    {
      "slideNumber": 4,
      "title": "Business Context & Problem Statement",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide04.webp"
    },
    {
      "slideNumber": 5,
      "title": "Business Objectives & Analytical Questions",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide05.webp"
    },
    {
      "slideNumber": 6,
      "title": "Dataset Overview & Analytical Scope",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide06.webp"
    },
    {
      "slideNumber": 7,
      "title": "Data Quality & Preparation Pipeline",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide07.webp"
    },
    {
      "slideNumber": 8,
      "title": "Analytical Methodology & 10-Stage Approach",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide08.webp"
    },
    {
      "slideNumber": 9,
      "title": "Overall Performance Overview & Dashboard Reconciliation",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide09.webp"
    },
    {
      "slideNumber": 10,
      "title": "Key Findings I — Global Distribution & 2017-2019 Hiring Wave",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide10.webp"
    },
    {
      "slideNumber": 11,
      "title": "Key Findings II — Age & Tenure vs Country & Role Drivers",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide11.webp"
    },
    {
      "slideNumber": 12,
      "title": "Key Findings III — Gender Pay Gap, Top 20% Share & Anomalies",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide12.webp"
    },
    {
      "slideNumber": 13,
      "title": "Business Insights & Causal Caution Matrix",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide13.webp"
    },
    {
      "slideNumber": 14,
      "title": "Business Recommendations & P0-P2 Action Plan",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide14.webp"
    },
    {
      "slideNumber": 15,
      "title": "Conclusion & 30-Day Execution Roadmap",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide15.webp"
    },
    {
      "slideNumber": 16,
      "title": "Appendix — Technical Summary & Metric Reconciliation",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide16.webp"
    }
  ],
  "dataAnalyticsKeyFindings": [
    {
      "metricValue": "$316.8M",
      "metricLabel": "Monthly Gross Payroll",
      "title": "Multi-Billion Annual Payroll Across Balanced Global Hubs",
      "description": "1,802 employees across 7 balanced countries (12.99%-15.65% each) generate $316.84M/month gross ($3.80B/year) and $274.15M/month net after 13.48% effective progressive deductions.",
      "impactTag": "Payroll Scale"
    },
    {
      "metricValue": "42.6%",
      "metricLabel": "Age + Tenure R-Squared",
      "title": "Seniority & Age Dominate Compensation Over Country or Role",
      "description": "Kruskal-Wallis tests show non-significant salary differences across countries (p=0.7082), departments (p=0.2401), and roles (p=0.2219), while Age (rho=+0.6802) and Tenure (rho=+0.4218) drive 42.63% of variance.",
      "impactTag": "Pay Drivers"
    },
    {
      "metricValue": "-28.1%",
      "metricLabel": "Median Gender Pay Gap",
      "title": "Significant Gender Disparity in Representation & Compensation",
      "description": "Female employees (27.69% of workforce) earn a median $119,557 vs $166,308 for males (p=1.03e-23), with a -$24,057.67/month controlled OLS residual despite near-parity (-2.68%) under age 30.",
      "impactTag": "Pay Equity"
    },
    {
      "metricValue": "52.4%",
      "metricLabel": "2017-2019 Hiring Wave",
      "title": "Concentrated Mid-Tenure Cohort & Q3 Recruitment Peak",
      "description": "945 of 1,802 active employees joined during 2017-2019 with a sharp July seasonal peak (327 hires, 18.15%), while female hiring share climbed from ~11%-15% (2006-2011) to 34.33% in 2019.",
      "impactTag": "Workforce Growth"
    },
    {
      "metricValue": "38.1%",
      "metricLabel": "Top 20% Payroll Share",
      "title": "Heavy Top-End Concentration & Unbanded Role Dispersion",
      "description": "The highest-paid 20% absorb 38.13% of gross payroll (23.15% by top 10%), while 63 IQR outliers (>$396.5K, max $1,024,965) and 6 low-end records (<$10K, min $256) expose missing role salary bands.",
      "impactTag": "Cost Risk"
    }
  ],
  "recommendationsAndConclusion": {
    "recommendations": [
      {
        "title": "Audit 69 Extreme Salary Records & Lock HRIS Master Data",
        "action": "Validate the 6 sub-$10K records and 63 IQR outliers against contracts, enforce Name_Id as primary key, trim 'Presales ' whitespace, replace TODAY() with a fixed snapshot date, and enable PivotCache auto-refresh.",
        "priority": "HIGH"
      },
      {
        "title": "Capture Job Grade & Execute Pay Equity Remediation",
        "action": "Enrich HRIS records with Job_Level and Performance_Rating to audit residual gender pay gaps, prioritizing HR (-37.38% mean), Sales and Marketing, and Germany (-33.64% mean).",
        "priority": "HIGH"
      },
      {
        "title": "Establish Formal Global Salary Bands Across 19 Roles",
        "action": "Define Min-Mid-Max USD compensation corridors by role and grade to eliminate extreme intra-role spreads and govern progression across the $3.80B annual payroll budget.",
        "priority": "STRATEGIC"
      },
      {
        "title": "Sustain Inclusive Hiring & Pre-Plan Q3 Onboarding Capacity",
        "action": "Maintain >=35% female hiring share, track promotion parity into 40+ cohorts, and align Talent Acquisition and Finance budgets in Q2 ahead of peak July hiring surges.",
        "priority": "MEDIUM"
      }
    ],
    "conclusion": "Global headcount is balanced across 7 hubs while compensation is strongly driven by age and tenure (42.63% R-squared) rather than country or role. Immediate HRIS key governance, outlier validation, role-based salary bands, and grade-controlled pay equity audits will align $3.80B annual payroll."
  },
  "dataAnalyticsSupportingFiles": [
    {
      "name": "Global Workforce & HR Analytics Dataset.xlsx",
      "format": "XLSX"
    },
    {
      "name": "raw_main_data_snapshot.csv",
      "format": "CSV"
    },
    {
      "name": "cleaned_workforce_data.csv",
      "format": "CSV"
    },
    {
      "name": "transformed_workforce_data.csv",
      "format": "CSV"
    },
    {
      "name": "01_inspect_and_profile.py",
      "format": "PY"
    },
    {
      "name": "02_clean_and_transform.py",
      "format": "PY"
    },
    {
      "name": "03_eda_and_analysis.py",
      "format": "PY"
    },
    {
      "name": "dashboard_excel_employee_full-page.png",
      "format": "PNG"
    },
    {
      "name": "dashboard_excel_salary_full-page.png",
      "format": "PNG"
    },
    {
      "name": "Global_Workforce_and_Compensation_Analysis.pptx",
      "format": "PPTX"
    },
    {
      "name": "Global_Workforce_and_Compensation_Analysis.pdf",
      "format": "PDF"
    }
  ]
}
```
