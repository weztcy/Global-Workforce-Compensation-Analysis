"""
03_eda_and_analysis.py
Comprehensive Exploratory Data Analysis (Stage 6) and Statistical Data Analysis (Stage 7)
on dataset/transformed_workforce_data.csv, plus reconciliation against Excel Pivot sheet.
"""

import zipfile
import xml.etree.ElementTree as ET
import json
import pandas as pd
import numpy as np
from scipy import stats

from sklearn.linear_model import LinearRegression
from sklearn.preprocessing import OneHotEncoder
from sklearn.compose import ColumnTransformer
from sklearn.pipeline import Pipeline

DATA_PATH = "dataset/transformed_workforce_data.csv"
XLSX_PATH = "dataset/Global Workforce & HR Analytics Dataset.xlsx"

def dump_pivot_sheet_values():
    ns = {"main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    with zipfile.ZipFile(XLSX_PATH, "r") as z:
        ss = []
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall("main:si", ns):
            ss.append("".join(t.text or "" for t in si.findall(".//main:t", ns)))
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}
        for s in wb_xml.findall(".//main:sheet", ns):
            if s.attrib["name"] == "Pivot":
                rid = s.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
                target = "xl/" + rel_map[rid].lstrip("/")
                s_xml = ET.fromstring(z.read(target))
                print("=== PIVOT SHEET CACHED CONTENTS ===")
                for r in s_xml.findall(".//main:sheetData/main:row", ns):
                    r_idx = r.attrib.get("r")
                    vals = []
                    for c in r.findall("main:c", ns):
                        ref = c.attrib.get("r")
                        t = c.attrib.get("t", "")
                        v_el = c.find("main:v", ns)
                        v = v_el.text if v_el is not None else ""
                        if t == "s" and v != "":
                            v = ss[int(v)]
                        if v != "":
                            vals.append(f"{ref}={v}")
                    if vals:
                        print(f"Row {r_idx}: " + " | ".join(vals))

def main():
    df = pd.read_csv(DATA_PATH)
    sal_col = "Gross Salary (US Dollar) per month"
    net_col = "Net Salary (US Dollar) per month"
    ded_col = "Total Deduction per month"

    print("=== 1. OVERALL KPIs ===")
    print(f"Total Headcount: {len(df)}")
    print(f"Countries: {df['Country'].nunique()}, Departments: {df['Department'].nunique()}, Roles: {df['Role'].nunique()}")
    print(f"Gender: {df['Gender'].value_counts().to_dict()}")
    print(f"Gender %: {(df['Gender'].value_counts(normalize=True)*100).round(2).to_dict()}")
    print(f"Age: mean={df['Age'].mean():.2f}, median={df['Age'].median():.2f}, std={df['Age'].std():.2f}, min={df['Age'].min():.2f}, max={df['Age'].max():.2f}")
    print(f"Tenure: mean={df['Tenure_in_org_in_year'].mean():.2f}, median={df['Tenure_in_org_in_year'].median():.2f}, std={df['Tenure_in_org_in_year'].std():.2f}, min={df['Tenure_in_org_in_year'].min():.2f}, max={df['Tenure_in_org_in_year'].max():.2f}")
    print(f"Gross Monthly Salary: sum=${df[sal_col].sum():,.2f}, mean=${df[sal_col].mean():,.2f}, median=${df[sal_col].median():,.2f}, std=${df[sal_col].std():,.2f}, min=${df[sal_col].min():,.2f}, max=${df[sal_col].max():,.2f}")
    print(f"Net Monthly Salary: sum=${df[net_col].sum():,.2f}, mean=${df[net_col].mean():,.2f}, median=${df[net_col].median():,.2f}")
    print(f"Total Monthly Deduction: sum=${df[ded_col].sum():,.2f}, mean=${df[ded_col].mean():,.2f}, effective_rate={(df[ded_col].sum()/df[sal_col].sum()*100):.2f}%")
    print(f"Annual Gross Payroll: ${df['Gross_Salary_Annual_USD'].sum():,.2f}")
    print(f"Annual Net Payroll: ${df['Net_Salary_Annual_USD'].sum():,.2f}")

    # Skewness & Kurtosis
    for col in ["Age", "Tenure_in_org_in_year", sal_col, net_col]:
        print(f"Dist [{col}]: skew={df[col].skew():.3f}, kurtosis={df[col].kurtosis():.3f}")

    print("\n=== 2. COUNTRY BREAKDOWN ===")
    ctry = df.groupby("Country").agg(
        Headcount=("Name_Id", "count"),
        Female_Count=("Gender", lambda x: (x == "Female").sum()),
        Avg_Age=("Age", "mean"),
        Avg_Tenure=("Tenure_in_org_in_year", "mean"),
        Gross_Sum=(sal_col, "sum"),
        Gross_Mean=(sal_col, "mean"),
        Gross_Median=(sal_col, "median"),
        Gross_Std=(sal_col, "std"),
        Gross_Min=(sal_col, "min"),
        Gross_Max=(sal_col, "max"),
        Net_Mean=(net_col, "mean"),
    ).sort_values("Headcount", ascending=False)
    ctry["Headcount_Pct"] = (ctry["Headcount"] / len(df) * 100).round(2)
    ctry["Payroll_Pct"] = (ctry["Gross_Sum"] / df[sal_col].sum() * 100).round(2)
    ctry["Female_Pct"] = (ctry["Female_Count"] / ctry["Headcount"] * 100).round(2)
    print(ctry.round(2).to_string())

    print("\n=== 3. DEPARTMENT BREAKDOWN ===")
    dept = df.groupby("Department").agg(
        Headcount=("Name_Id", "count"),
        Female_Count=("Gender", lambda x: (x == "Female").sum()),
        Avg_Age=("Age", "mean"),
        Min_Age=("Age", "min"),
        Max_Age=("Age", "max"),
        Avg_Tenure=("Tenure_in_org_in_year", "mean"),
        Gross_Sum=(sal_col, "sum"),
        Gross_Mean=(sal_col, "mean"),
        Gross_Median=(sal_col, "median"),
        Gross_Min=(sal_col, "min"),
        Gross_Max=(sal_col, "max"),
        Net_Mean=(net_col, "mean"),
    ).sort_values("Headcount", ascending=False)
    dept["Headcount_Pct"] = (dept["Headcount"] / len(df) * 100).round(2)
    dept["Payroll_Pct"] = (dept["Gross_Sum"] / df[sal_col].sum() * 100).round(2)
    dept["Female_Pct"] = (dept["Female_Count"] / dept["Headcount"] * 100).round(2)
    print(dept.round(2).to_string())

    print("\n=== 4. ROLE BREAKDOWN ===")
    role = df.groupby(["Department", "Role"]).agg(
        Headcount=("Name_Id", "count"),
        Female_Pct=("Gender", lambda x: (x == "Female").mean() * 100),
        Avg_Tenure=("Tenure_in_org_in_year", "mean"),
        Gross_Sum=(sal_col, "sum"),
        Gross_Mean=(sal_col, "mean"),
        Gross_Median=(sal_col, "median"),
        Gross_Min=(sal_col, "min"),
        Gross_Max=(sal_col, "max"),
        IQR=(sal_col, lambda x: x.quantile(0.75) - x.quantile(0.25)),
    ).sort_values("Gross_Mean", ascending=False)
    role["Headcount_Pct"] = (role["Headcount"] / len(df) * 100).round(2)
    role["Payroll_Pct"] = (role["Gross_Sum"] / df[sal_col].sum() * 100).round(2)
    role["Spread_Ratio"] = (role["Gross_Max"] / role["Gross_Min"]).round(2)
    print(role.round(2).to_string())

    print("\n=== 5. GENDER PAY & WORKFORCE ANALYSIS ===")
    gen = df.groupby("Gender").agg(
        Headcount=("Name_Id", "count"),
        Avg_Age=("Age", "mean"),
        Avg_Tenure=("Tenure_in_org_in_year", "mean"),
        Gross_Sum=(sal_col, "sum"),
        Gross_Mean=(sal_col, "mean"),
        Gross_Median=(sal_col, "median"),
        Gross_Std=(sal_col, "std"),
        Net_Mean=(net_col, "mean"),
        Net_Median=(net_col, "median"),
    )
    print(gen.round(2).to_string())

    print("\n=== 5b. GENDER PAY BY DEPARTMENT ===")
    g_dept = df.groupby(["Department", "Gender"])[sal_col].agg(["count", "mean", "median"]).unstack()
    print(g_dept.round(2).to_string())

    print("\n=== 5c. GENDER PAY BY COUNTRY ===")
    g_ctry = df.groupby(["Country", "Gender"])[sal_col].agg(["count", "mean", "median"]).unstack()
    print(g_ctry.round(2).to_string())

    print("\n=== 6. TENURE BRACKET & AGE GROUP BREAKDOWN ===")
    tb = df.groupby("Tenure_Bracket", observed=False).agg(
        Headcount=("Name_Id", "count"),
        Gross_Mean=(sal_col, "mean"),
        Gross_Median=(sal_col, "median"),
        Ded_Pct_Mean=("Deduction percentage per month", "mean"),
        Net_Mean=(net_col, "mean"),
    )
    tb["Headcount_Pct"] = (tb["Headcount"] / len(df) * 100).round(2)
    print(tb.round(2).to_string())

    ag = df.groupby("Age_Group", observed=False).agg(
        Headcount=("Name_Id", "count"),
        Gross_Mean=(sal_col, "mean"),
        Gross_Median=(sal_col, "median"),
        Avg_Tenure=("Tenure_in_org_in_year", "mean"),
    )
    ag["Headcount_Pct"] = (ag["Headcount"] / len(df) * 100).round(2)
    print(ag.round(2).to_string())

    print("\n=== 7. RECRUITMENT COHORT TIMELINE (JOIN YEAR) ===")
    yr = df.groupby("Join_Year").agg(
        Hires=("Name_Id", "count"),
        Female_Pct=("Gender", lambda x: (x == "Female").mean() * 100),
        Avg_Gross=(sal_col, "mean"),
        Median_Gross=(sal_col, "median"),
    )
    yr["Cum_Headcount"] = yr["Hires"].cumsum()
    print(yr.round(2).to_string())

    print("\n=== 8. CORRELATIONS & HYPOTHESIS TESTS ===")
    num_df = df[["Age", "Tenure_in_org_in_year", sal_col, "Deduction percentage per month", ded_col, net_col]]
    print("Pearson Correlation:\n", num_df.corr(method="pearson").round(4).to_string())
    print("\nSpearman Correlation:\n", num_df.corr(method="spearman").round(4).to_string())

    # Gender salary statistical tests
    m_sal = df.loc[df["Gender"] == "Male", sal_col]
    f_sal = df.loc[df["Gender"] == "Female", sal_col]
    t_stat, t_p = stats.ttest_ind(m_sal, f_sal, equal_var=False)
    u_stat, u_p = stats.mannwhitneyu(m_sal, f_sal, alternative="two-sided")
    print(f"\nGender Gross Salary Test: Welch t={t_stat:.4f} (p={t_p:.4g}), Mann-Whitney U={u_stat:.1f} (p={u_p:.4g})")

    # Country Kruskal & ANOVA
    ctry_groups = [g[sal_col].values for _, g in df.groupby("Country")]
    f_ctry, p_ctry = stats.f_oneway(*ctry_groups)
    kw_ctry, kw_p_ctry = stats.kruskal(*ctry_groups)
    print(f"Country Gross Salary Test: ANOVA F={f_ctry:.4f} (p={p_ctry:.4g}), Kruskal H={kw_ctry:.4f} (p={kw_p_ctry:.4g})")

    # Department Kruskal & ANOVA
    dept_groups = [g[sal_col].values for _, g in df.groupby("Department")]
    f_dept, p_dept = stats.f_oneway(*dept_groups)
    kw_dept, kw_p_dept = stats.kruskal(*dept_groups)
    print(f"Department Gross Salary Test: ANOVA F={f_dept:.4f} (p={p_dept:.4g}), Kruskal H={kw_dept:.4f} (p={kw_p_dept:.4g})")

    # Role Kruskal & ANOVA
    role_groups = [g[sal_col].values for _, g in df.groupby("Role")]
    f_role, p_role = stats.f_oneway(*role_groups)
    kw_role, kw_p_role = stats.kruskal(*role_groups)
    print(f"Role Gross Salary Test: ANOVA F={f_role:.4f} (p={p_role:.4g}), Kruskal H={kw_role:.4f} (p={kw_p_role:.4g})")

    # Regression variance explained (R^2)
    for feat_set_name, cat_cols, num_cols in [
        ("Role only", ["Role"], []),
        ("Country only", ["Country"], []),
        ("Department only", ["Department"], []),
        ("Gender only", ["Gender"], []),
        ("Tenure + Age", [], ["Tenure_in_org_in_year", "Age"]),
        ("Full Model (Role + Country + Gender + Tenure + Age)", ["Role", "Country", "Gender"], ["Tenure_in_org_in_year", "Age"]),
        ("Full Model Log(Salary)", ["Role", "Country", "Gender"], ["Tenure_in_org_in_year", "Age"]),
    ]:
        ct = ColumnTransformer(
            transformers=[
                ("cat", OneHotEncoder(drop="first"), cat_cols),
                ("num", "passthrough", num_cols),
            ]
        )
        pipe = Pipeline([("prep", ct), ("lr", LinearRegression())])
        y = np.log(df[sal_col]) if "Log" in feat_set_name else df[sal_col]
        pipe.fit(df[cat_cols + num_cols], y)
        r2 = pipe.score(df[cat_cols + num_cols], y)
        print(f"OLS R^2 [{feat_set_name}]: {r2:.4f} ({r2*100:.2f}%)")

    # Country x Department mean salary matrix
    print("\n=== 9. COUNTRY x DEPARTMENT MEAN GROSS SALARY ===")
    piv_cd = df.pivot_table(index="Country", columns="Department", values=sal_col, aggfunc="mean")
    print(piv_cd.round(0).to_string())

    print("\n=== 10. COUNTRY x DEPARTMENT HEADCOUNT ===")
    piv_cd_cnt = df.pivot_table(index="Country", columns="Department", values="Name_Id", aggfunc="count")
    print(piv_cd_cnt.to_string())

    print("\n=== 11. SALARY CONCENTRATION (LORENZ / TOP SHARE) ===")
    s_sorted = df[sal_col].sort_values(ascending=False).values
    tot = s_sorted.sum()
    n = len(s_sorted)
    print(f"Top 10% earners ({int(0.1*n)}) share of gross payroll: {s_sorted[:int(0.1*n)].sum()/tot*100:.2f}%")
    print(f"Top 20% earners ({int(0.2*n)}) share of gross payroll: {s_sorted[:int(0.2*n)].sum()/tot*100:.2f}%")
    print(f"Bottom 50% earners ({int(0.5*n)}) share of gross payroll: {s_sorted[int(0.5*n):].sum()/tot*100:.2f}%")

    print()
    dump_pivot_sheet_values()

if __name__ == "__main__":
    main()
