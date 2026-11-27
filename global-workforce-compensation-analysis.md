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
  "summary": "Hybrid Excel and Python workforce analytics across 1,802 employees, uncovering age-tenure pay drivers, gender gaps, and payroll anomalies.",
  "projectDescription": "Analyzes 1,802 global employees across 7 countries, 6 departments, and 19 roles using an intact Excel PivotTable dashboard suite and a read-only Python pipeline to model compensation drivers, test pay equity, audit extreme salary anomalies, and reconcile metric caches.",
  "architectureSummary": "Read-Only XLSX XML Audit -> Snapshot Cleaning -> 39-Column Feature Layer -> Non-Parametric & OLS Statistical Modeling -> Reconciled Excel Dashboards",
  "techStack": [
    "Microsoft Excel",
    "Python",
    "Pandas",
    "NumPy",
    "SciPy",
    "Scikit-learn"
  ],
  "telemetryMatrix": {
    "projectType": "Hybrid Workforce & Compensation Analytics",
    "targetPlatform": "Microsoft Excel & Python Pipeline",
    "primaryDomain": "Global HR & Compensation Analytics",
    "architecturePipeline": "XLSX Audit -> Cleaning -> OLS & Pivot",
    "testingAndAudit": "Verified",
    "projectStatus": "Completed",
    "projectYear": "2026"
  },
  "dataAnalyticsProjectInfo": {
    "projectType": "Hybrid BI Dashboard & Statistical Study",
    "developmentStatus": "Completed",
    "analysisYear": "2026",
    "dataDomain": "Global Human Resources & Compensation",
    "projectCategory": "Data Analytics"
  },
  "dataAnalyticsBusinessContext": "Distributed multinational teams struggle to balance global payroll consistency with pay equity when compensation spans $256 to $1,024,965 monthly. Leadership required statistical proof of true salary drivers, verification of a -25.76% gender gap, and PivotCache reconciliation without modifying existing Excel dashboards.",
  "dataAnalyticsAnalyticalObjectives": [
    {
      "title": "Global Workforce & Hiring Cohort Mapping",
      "description": "Quantify headcount distribution across 7 countries, 6 departments, 19 roles, gender balance, and historical recruitment waves from 2004 to 2020.",
      "targetMetric": "100% Headcount Reconciliation (1,802 Employees)"
    },
    {
      "title": "Compensation Structure & Dispersion Audit",
      "description": "Evaluate gross salary, progressive tenure deductions (5%-25%), and net take-home pay ranges across countries, departments, and roles.",
      "targetMetric": "13.48% Effective Deduction & Role Spread Ratio"
    },
    {
      "title": "Statistical Pay Driver & Equity Testing",
      "description": "Isolate demographic, tenure, role, geographic, and gender effects on compensation using non-parametric hypothesis tests and OLS regression.",
      "targetMetric": "OLS R2 Variance Decomposition & Controlled Gap"
    },
    {
      "title": "Payroll Concentration & Data Governance",
      "description": "Identify top-earner payroll share, audit extreme low/high salary anomalies, and resolve workbook primary-key and PivotCache drift risks.",
      "targetMetric": "0 Unresolved Data Integrity Blind Spots"
    }
  ],
  "dataAnalyticsDatasetOverview": {
    "dataSource": "Global Workforce & HR Analytics Dataset.xlsx",
    "dataPeriod": "2004-09-01 to 2020-01-13 (Snapshot 2026-11-05)",
    "recordsCount": "1,802 Records",
    "variablesCount": "18 Core / 39 Transformed Variables",
    "description": "Eight-sheet HR analytics workbook containing semi-structured raw records, business rules, dynamic formula tables, employee/department lookups, 10 PivotTables, and two dashboards covering 1,802 unique Name_Id employees across 7 countries, 6 departments, and 19 roles."
  },
  "dataAnalyticsDataPreparation": [
    {
      "step": "01",
      "title": "Read-Only XML Snapshot Extraction",
      "description": "Parsed workbook XML structures and cached Main Data values into raw_main_data_snapshot.csv so the source Excel dashboards remain byte-identical.",
      "badge": "Source Preservation"
    },
    {
      "step": "02",
      "title": "Whitespace & ISO Date Standardization",
      "description": "Stripped leading and trailing whitespace across all 10 string columns (fixing 90 'Presales ' rows) and converted Excel serial dates to ISO YYYY-MM-DD.",
      "badge": "Data Cleaning"
    },
    {
      "step": "03",
      "title": "Primary Key & Outlier Quality Flagging",
      "description": "Enforced Name_Id (100% unique) over cohort-coded Employee ID (250 unique values) and flagged 63 high IQR outliers plus 6 low anomalies without deletion.",
      "badge": "Integrity Flags"
    },
    {
      "step": "04",
      "title": "Feature Engineering & Role Benchmarking",
      "description": "Derived 19 variables including annualized USD payroll, Age_At_Join, Guide-aligned Tenure_Bracket, Salary_Quartile, Country_Short, and role compa-ratios.",
      "badge": "Feature Engineering"
    }
  ],
  "analyticalMethodology": {
    "summary": "Because gross monthly salary is strongly right-skewed (+2.442 skewness) with heavy tails (+10.994 kurtosis), the study pairs robust median and IQR metrics with non-parametric rank tests, Welch's t-test, and OLS variance decomposition while honoring descriptive boundaries.",
    "methods": [
      {
        "name": "Welch's t-test & Mann-Whitney U",
        "description": "Evaluated two-group gender pay differences under unequal variances and right-skewed salary distributions.",
        "badge": "Two-Group Inference"
      },
      {
        "name": "One-Way ANOVA & Kruskal-Wallis H",
        "description": "Tested cross-country (7 groups), cross-department (6 groups), and cross-role (19 groups) compensation homogeneity.",
        "badge": "Multi-Group Testing"
      },
      {
        "name": "OLS Multiple Regression & Correlation",
        "description": "Measured Pearson r, Spearman rho, and partial R2 contributions of age, tenure, gender, role, department, and country.",
        "badge": "Variance Modeling"
      },
      {
        "name": "Lorenz Concentration & Cache Audit",
        "description": "Computed top-decile/quintile payroll shares and reconciled Main Data formulas against PivotTable caches.",
        "badge": "Payroll Diagnostics"
      }
    ]
  },
  "analysisWorkflow": {
    "summary": "Ten-stage Data Analytics workflow spanning business framing, read-only Excel XML profiling, CSV cleaning and feature transformation, statistical modeling, full-page dashboard export, and a 15-slide executive action plan.",
    "steps": [
      {
        "stepNumber": "01",
        "phase": "Business Understanding",
        "title": "Define Scope, KPIs & Constraints",
        "description": "Established 4 business objectives, 5 analytical questions, baseline payroll KPIs, and strict preservation of existing Excel dashboards."
      },
      {
        "stepNumber": "02",
        "phase": "Data Understanding",
        "title": "Audit 8-Sheet Workbook Schema",
        "description": "Mapped formulas, VLOOKUP/IFS dependencies, Name_Id granularity, and PivotTable structures across all 8 sheets."
      },
      {
        "stepNumber": "03",
        "phase": "Data Profiling",
        "title": "Assess Quality & Outliers",
        "description": "Verified 100% completeness, detected 1,552 cohort Employee ID collisions, 90 trailing spaces, 69 salary extremes, and TODAY() cache drift."
      },
      {
        "stepNumber": "04",
        "phase": "Data Cleaning",
        "title": "Standardize & Flag Snapshot",
        "description": "Converted Excel serial dates, trimmed string whitespace, and flagged non-unique cohort IDs and IQR outliers in cleaned_workforce_data.csv."
      },
      {
        "stepNumber": "05",
        "phase": "Data Transformation",
        "title": "Engineer 19 Analytical Features",
        "description": "Built annualized compensation, cohort time features, age/tenure segments, and role-level median benchmarks in transformed_workforce_data.csv."
      },
      {
        "stepNumber": "06",
        "phase": "Exploratory Analysis",
        "title": "Explore Trends & Segments",
        "description": "Profiled balanced 7-country staffing, 2017-2019 hiring expansion, July seasonality, and bivariate age/gender pay curves."
      },
      {
        "stepNumber": "07",
        "phase": "Statistical Analysis",
        "title": "Execute Hypothesis & OLS Tests",
        "description": "Ran Welch, Mann-Whitney, ANOVA, Kruskal-Wallis, and OLS models confirming age/tenure dominance and significant gender pay gaps."
      },
      {
        "stepNumber": "08",
        "phase": "Data Visualization",
        "title": "Export Full-Page Excel Dashboards",
        "description": "Rendered DB Employee and DB Salary worksheets via read-only Excel COM to 250 DPI full-page PNGs with zero clipping."
      },
      {
        "stepNumber": "09",
        "phase": "Insight Generation",
        "title": "Synthesize Risks & Roadmap",
        "description": "Separated causal boundaries from descriptive gaps and prioritized P0-P2 governance, anomaly audit, and salary-banding actions."
      },
      {
        "stepNumber": "10",
        "phase": "Reporting & Presentation",
        "title": "Deliver 15-Slide Executive Deck",
        "description": "Authored and exported the complete 15-slide presentation in PPTX and PDF formats with reconciled metric appendices."
      }
    ]
  },
  "dataAnalyticsPresentationSlides": [
    {
      "slideNumber": 1,
      "title": "Salary Analytics Dashboard Overview (DB Salary)",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide01.webp"
    },
    {
      "slideNumber": 2,
      "title": "Executive Cover & Project Scope",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide02.webp"
    },
    {
      "slideNumber": 3,
      "title": "Executive Summary & Core KPIs",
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
      "title": "Dataset Overview & Architecture Flow",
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
      "title": "Overall Performance & Dashboard Reconciliation",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide09.webp"
    },
    {
      "slideNumber": 10,
      "title": "Key Findings I — Workforce Distribution & Hiring Wave",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide10.webp"
    },
    {
      "slideNumber": 11,
      "title": "Key Findings II — Age & Tenure vs. Role & Country",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide11.webp"
    },
    {
      "slideNumber": 12,
      "title": "Key Findings III — Gender Pay Gap & Payroll Anomalies",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide12.webp"
    },
    {
      "slideNumber": 13,
      "title": "Business Insights & Causal Boundaries",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide13.webp"
    },
    {
      "slideNumber": 14,
      "title": "Business Recommendations & Phased Action Plan",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide14.webp"
    },
    {
      "slideNumber": 15,
      "title": "Conclusion & 30-Day Execution Sprint",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide15.webp"
    },
    {
      "slideNumber": 16,
      "title": "Appendix — Technical & Metric Reconciliation",
      "imageUrl": "/images/projects/global_workforce_compensation_analysis/slide16.webp"
    }
  ],
  "dataAnalyticsKeyFindings": [
    {
      "metricValue": "42.63%",
      "metricLabel": "Age + Tenure OLS R2",
      "title": "Seniority Drives Pay Over Role or Location",
      "description": "Age (Spearman rho +0.6802) and tenure (rho +0.4218) explain 42.63% of gross salary variance, whereas cross-country (p = 0.708), cross-department (p = 0.240), and cross-role (p = 0.222) differences are statistically non-significant.",
      "impactTag": "Compensation Drivers"
    },
    {
      "metricValue": "-25.76%",
      "metricLabel": "Unadjusted Gender Gap",
      "title": "Significant Gender Pay & Representation Disparity",
      "description": "Women represent 27.69% of headcount and earn 25.76% less on average (Mann-Whitney p = 1.03e-23), with a -$24,057.67/month OLS residual remaining after age, tenure, department, and country controls—despite near parity under age 30 (-2.68%).",
      "impactTag": "Pay Equity"
    },
    {
      "metricValue": "52.44%",
      "metricLabel": "2017-2019 Hiring Share",
      "title": "Concentrated Expansion & July Recruitment Peak",
      "description": "More than half of active employees (945 hires) joined during 2017-2019, with 38.18% of historical hires occurring in Q3 (July peak: 327 hires, 18.15%) and female hiring share rising to 34.33% in 2019.",
      "impactTag": "Workforce Dynamics"
    },
    {
      "metricValue": "38.13%",
      "metricLabel": "Top 20% Payroll Share",
      "title": "Top-Heavy Payroll & Extreme Role Spreads",
      "description": "The top 20% earners absorb 38.13% of the $316.84M monthly gross payroll, while 63 high IQR outliers (>$396,514) and 6 unverified low records (<$10,000, minimum $256) reveal missing role-based salary bands.",
      "impactTag": "Payroll Risk"
    }
  ],
  "recommendationsAndConclusion": {
    "recommendations": [
      {
        "title": "Audit Extreme Low-Salary & High-Outlier Records",
        "action": "Validate the 6 sub-$10,000/month records ($256-$3,898) and 63 IQR outliers against employment contracts to rule out unit-entry errors or special contractor terms.",
        "priority": "HIGH"
      },
      {
        "title": "Remediate HR Workbook Data Governance",
        "action": "Enforce Name_Id as primary key over cohort Employee IDs, trim trailing whitespace on 'Presales ', replace volatile TODAY() formulas with a fixed snapshot date, and auto-refresh PivotCaches.",
        "priority": "HIGH"
      },
      {
        "title": "Enrich Job Grades & Conduct Equity Audit",
        "action": "Add Job_Level and Performance_Rating variables to HRIS exports and audit grade-adjusted gender pay parity in HR, Sales and Marketing, and Germany.",
        "priority": "STRATEGIC"
      },
      {
        "title": "Implement Global Role-Based Salary Bands",
        "action": "Establish formal Min-Mid-Max pay ranges across all 19 roles to contain aging-driven payroll escalation and eliminate extreme within-role dispersion.",
        "priority": "MEDIUM"
      }
    ],
    "conclusion": "The organization operates a geographically balanced 1,802-person workforce across 7 countries, but lacks role-based salary bands and complete grade metadata. Securing master data integrity, validating 69 extreme salary records, and launching a grade-adjusted equity review will turn $3.80B in annual payroll into auditable, fair decisions."
  },
  "dataAnalyticsSupportingFiles": [
    {
      "name": "Global Workforce & HR Analytics Dataset.xlsx",
      "format": "XLSX"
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
