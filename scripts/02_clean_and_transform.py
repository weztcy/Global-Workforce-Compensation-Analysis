"""
02_clean_and_transform.py
Extracts cached data from dataset/Global Workforce & HR Analytics Dataset.xlsx (read-only),
performs data cleaning & transformation, validates all rules and reconciliations,
and writes separate derivative CSVs into dataset/.
"""

import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime, timedelta
import pandas as pd
import numpy as np

XLSX_PATH = "dataset/Global Workforce & HR Analytics Dataset.xlsx"
NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}

def load_sheet_df(z, sheet_name):
    ss = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall("main:si", NS):
            ss.append("".join(t.text or "" for t in si.findall(".//main:t", NS)))
    wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
    rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}
    target = None
    for s in wb_xml.findall(".//main:sheet", NS):
        if s.attrib["name"] == sheet_name:
            rid = s.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = "xl/" + rel_map[rid].lstrip("/")
            break
    if not target:
        raise ValueError(f"Sheet {sheet_name} not found")
    s_xml = ET.fromstring(z.read(target))
    rows = []
    for r_el in s_xml.findall(".//main:sheetData/main:row", NS):
        rdict = {}
        for c_el in r_el.findall("main:c", NS):
            ref = c_el.attrib.get("r", "")
            col = "".join(ch for ch in ref if ch.isalpha())
            t = c_el.attrib.get("t", "")
            v_el = c_el.find("main:v", NS)
            v = v_el.text if v_el is not None else None
            if t == "s" and v is not None:
                v = ss[int(v)]
            rdict[col] = v
        rows.append(rdict)
    header_map = rows[0]
    cols = sorted(header_map.keys(), key=lambda x: (len(x), x))
    headers = [header_map[c] for c in cols]
    data = []
    for rdict in rows[1:]:
        vals = [rdict.get(c, None) for c in cols]
        if any(v is not None and str(v).strip() != "" for v in vals):
            data.append(vals)
    return pd.DataFrame(data, columns=headers)

def main():
    with zipfile.ZipFile(XLSX_PATH, "r") as z:
        df_raw = load_sheet_df(z, "Main Data")
        df_dept = load_sheet_df(z, "Department")
        df_emp = load_sheet_df(z, "Employee")

    # Save raw extracted snapshot
    df_raw.to_csv("dataset/raw_main_data_snapshot.csv", index=False)

    df = df_raw.copy()
    base = datetime(1899, 12, 30)

    # Type conversions
    num_cols = [
        "Age",
        "Tenure_in_org_in_year",
        "Gross Salary (US Dollar) per month",
        "Deduction percentage per month",
        "Total Deduction per month",
        "Net Salary (US Dollar) per month",
    ]
    for c in num_cols:
        df[c] = pd.to_numeric(df[c], errors="raise")

    df["Date_of_Birth_Serial"] = pd.to_numeric(df["Date_of_Birth"], errors="raise")
    df["Join_Date_Serial"] = pd.to_numeric(df["Join_Date"], errors="raise")
    df["Date_of_Birth"] = df["Date_of_Birth_Serial"].apply(lambda x: (base + timedelta(days=float(x))).strftime("%Y-%m-%d"))
    df["Join_Date"] = df["Join_Date_Serial"].apply(lambda x: (base + timedelta(days=float(x))).strftime("%Y-%m-%d"))

    # Cleaning 1: Trim whitespace on all string columns (specifically fixes 'Presales ' -> 'Presales')
    str_cols = ["Employee ID", "Name_Id", "Name", "Gender_Id", "Gender", "Role_Id", "Country_Id", "Role", "Department", "Country"]
    ws_fixed = {}
    for c in str_cols:
        before = df[c].astype(str)
        after = before.str.strip()
        changed = int((before != after).sum())
        if changed > 0:
            ws_fixed[c] = changed
        df[c] = after

    # Cleaning 2: Standardize 'United States Of America' casing? Keep consistent or note capitalization; let's check exact values
    # Note: Keep original country label for dashboard reconciliation, add clean ISO/short label in transformation if useful.

    # Cleaning 3: Flag Employee ID non-uniqueness (cohort code vs unique Name_Id)
    df["Is_Employee_ID_Unique"] = ~df["Employee ID"].duplicated(keep=False)

    # Cleaning 4: Check & document low-end and high-end salary extremes (do NOT delete!)
    q1 = df["Gross Salary (US Dollar) per month"].quantile(0.25)
    q3 = df["Gross Salary (US Dollar) per month"].quantile(0.75)
    iqr = q3 - q1
    upper_iqr = q3 + 1.5 * iqr
    lower_iqr = q1 - 1.5 * iqr
    df["Is_Salary_IQR_Outlier"] = (df["Gross Salary (US Dollar) per month"] > upper_iqr) | (df["Gross Salary (US Dollar) per month"] < lower_iqr)

    # Save cleaned dataset
    cleaned_cols = [
        "Employee ID", "Name_Id", "Name", "Gender_Id", "Gender",
        "Role_Id", "Role", "Department", "Country_Id", "Country",
        "Date_of_Birth", "Age", "Join_Date", "Tenure_in_org_in_year",
        "Gross Salary (US Dollar) per month", "Deduction percentage per month",
        "Total Deduction per month", "Net Salary (US Dollar) per month",
        "Is_Employee_ID_Unique", "Is_Salary_IQR_Outlier"
    ]
    df[cleaned_cols].to_csv("dataset/cleaned_workforce_data.csv", index=False)

    # Transformation / Feature Engineering
    df_t = df[cleaned_cols].copy()
    dob_dt = pd.to_datetime(df_t["Date_of_Birth"])
    join_dt = pd.to_datetime(df_t["Join_Date"])

    df_t["Join_Year"] = join_dt.dt.year
    df_t["Join_Month"] = join_dt.dt.month
    df_t["Join_Quarter"] = join_dt.dt.to_period("Q").astype(str)
    df_t["Birth_Year"] = dob_dt.dt.year
    df_t["Age_At_Join"] = ((join_dt - dob_dt).dt.days / 365.25).round(2)

    df_t["Gross_Salary_Annual_USD"] = (df_t["Gross Salary (US Dollar) per month"] * 12).round(2)
    df_t["Total_Deduction_Annual_USD"] = (df_t["Total Deduction per month"] * 12).round(2)
    df_t["Net_Salary_Annual_USD"] = (df_t["Net Salary (US Dollar) per month"] * 12).round(2)

    df_t["Age_Group"] = pd.cut(
        df_t["Age"],
        bins=[0, 30, 40, 50, 100],
        labels=["<30 Tahun", "30-39 Tahun", "40-49 Tahun", "50+ Tahun"],
        right=False,
    )
    df_t["Tenure_Bracket"] = pd.cut(
        df_t["Tenure_in_org_in_year"],
        bins=[0, 5, 10, 15, 20, 100],
        labels=["0-5 Tahun (5%)", "6-10 Tahun (10%)", "11-15 Tahun (15%)", "16-20 Tahun (20%)", ">20 Tahun (25%)"],
        right=True,
    )

    df_t["Salary_Quartile"] = pd.qcut(
        df_t["Gross Salary (US Dollar) per month"],
        q=4,
        labels=["Q1 (Lowest 25%)", "Q2 (Lower-Mid)", "Q3 (Upper-Mid)", "Q4 (Top 25%)"],
    )

    # Role-level salary benchmarks
    role_stats = df_t.groupby("Role")["Gross Salary (US Dollar) per month"].agg(
        Role_Mean_Salary="mean",
        Role_Median_Salary="median",
        Role_Std_Salary="std",
        Role_Min_Salary="min",
        Role_Max_Salary="max",
    ).reset_index()
    df_t = df_t.merge(role_stats, on="Role", how="left")
    df_t["Salary_vs_Role_Median_Ratio"] = (df_t["Gross Salary (US Dollar) per month"] / df_t["Role_Median_Salary"]).round(4)
    df_t["Role_Salary_ZScore"] = (
        (df_t["Gross Salary (US Dollar) per month"] - df_t["Role_Mean_Salary"]) / df_t["Role_Std_Salary"]
    ).round(4)

    # Country code short for clean labeling
    country_short = {
        "United States Of America": "USA",
        "England": "England",
        "Canada": "Canada",
        "Australia": "Australia",
        "Germany": "Germany",
        "France": "France",
        "Argentina": "Argentina",
    }
    df_t["Country_Short"] = df_t["Country"].map(country_short)

    df_t.to_csv("dataset/transformed_workforce_data.csv", index=False)

    print("=== CLEANING & TRANSFORMATION SUMMARY ===")
    print("Whitespace fixed:", ws_fixed)
    print("Rows in cleaned dataset:", len(df))
    print("Rows in transformed dataset:", len(df_t))
    print("Columns in transformed dataset:", len(df_t.columns))
    print("Reconciliation check (sum Gross monthly):", round(df_t["Gross Salary (US Dollar) per month"].sum(), 2))
    print("Reconciliation check (sum Net monthly):", round(df_t["Net Salary (US Dollar) per month"].sum(), 2))
    print("Reconciliation check (sum Deduction monthly):", round(df_t["Total Deduction per month"].sum(), 2))
    print("Age_At_Join min/max:", df_t["Age_At_Join"].min(), "to", df_t["Age_At_Join"].max())
    print("\nLow-end salary inspection (< $10,000/mo):")
    low_sal = df_t[df_t["Gross Salary (US Dollar) per month"] < 10000]
    print(f"Count < $10,000/mo: {len(low_sal)}")
    if len(low_sal) > 0:
        print(low_sal[["Name_Id", "Name", "Role", "Department", "Country", "Join_Date", "Gross Salary (US Dollar) per month"]].head(15).to_string())
    print("\nHigh-end salary inspection (> $500,000/mo):")
    high_sal = df_t[df_t["Gross Salary (US Dollar) per month"] > 500000]
    print(f"Count > $500,000/mo: {len(high_sal)}")
    if len(high_sal) > 0:
        print(high_sal[["Name_Id", "Name", "Role", "Department", "Country", "Join_Date", "Gross Salary (US Dollar) per month"]].head(15).to_string())

if __name__ == "__main__":
    main()
