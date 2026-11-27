"""
01_inspect_and_profile.py
Read-only inspection and profiling of dataset/Global Workforce & HR Analytics Dataset.xlsx.
Extracts formulas, lookup structures, PivotTable definitions, dashboard components,
and computes comprehensive data profiling & quality metrics.
"""

import zipfile
import xml.etree.ElementTree as ET
import re
from datetime import datetime, timedelta
import pandas as pd
import numpy as np

XLSX_PATH = "dataset/Global Workforce & HR Analytics Dataset.xlsx"

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "cx": "http://schemas.microsoft.com/office/drawing/2014/chartex",
}

def load_shared_strings(z):
    ss = []
    if "xl/sharedStrings.xml" in z.namelist():
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        for si in root.findall("main:si", NS):
            ss.append("".join(t.text or "" for t in si.findall(".//main:t", NS)))
    return ss

def read_sheet(z, target, ss, include_formulas=False):
    s_xml = ET.fromstring(z.read(target))
    rows = []
    formulas = {}
    for r_el in s_xml.findall(".//main:sheetData/main:row", NS):
        r_idx = int(r_el.attrib.get("r", 0))
        row_dict = {}
        for c_el in r_el.findall("main:c", NS):
            ref = c_el.attrib.get("r", "")
            col = "".join(ch for ch in ref if ch.isalpha())
            t = c_el.attrib.get("t", "")
            f_el = c_el.find("main:f", NS)
            v_el = c_el.find("main:v", NS)
            v = v_el.text if v_el is not None else None
            if t == "s" and v is not None:
                v = ss[int(v)]
            elif t == "b" and v is not None:
                v = (v == "1")
            if include_formulas and f_el is not None and r_idx <= 5:
                formulas[ref] = f_el.text or "(shared/array)"
            row_dict[col] = v
        rows.append((r_idx, row_dict))
    return rows, formulas

def inspect_workbook():
    with zipfile.ZipFile(XLSX_PATH, "r") as z:
        ss = load_shared_strings(z)
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels_xml = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rel_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels_xml}

        print("=== 1. WORKBOOK SHEETS ===")
        sheet_targets = {}
        for s in wb_xml.findall(".//main:sheet", NS):
            name = s.attrib["name"]
            rid = s.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = "xl/" + rel_map[rid].lstrip("/")
            sheet_targets[name] = target
            print(f"  - {name}: {target} (state={s.attrib.get('state', 'visible')})")

        print("\n=== 2. FORMULAS SAMPLE (ROWS 1-5) ===")
        for sname in ["Original Main Data", "Main Data", "Employee", "Department"]:
            rows, formulas = read_sheet(z, sheet_targets[sname], ss, include_formulas=True)
            print(f"  [{sname}] total XML rows={len(rows)}, sample formulas={formulas}")

        print("\n=== 3. PIVOT TABLES ===")
        for name in sorted(z.namelist()):
            if name.startswith("xl/pivotTables/pivotTable") and name.endswith(".xml"):
                pt_xml = ET.fromstring(z.read(name))
                pt_name = pt_xml.attrib.get("name")
                loc = pt_xml.find("main:location", NS)
                loc_ref = loc.attrib.get("ref") if loc is not None else "N/A"
                row_fields = [rf.attrib.get("x") for rf in pt_xml.findall(".//main:rowFields/main:field", NS)]
                col_fields = [cf.attrib.get("x") for cf in pt_xml.findall(".//main:colFields/main:field", NS)]
                data_fields = [
                    (df.attrib.get("name"), df.attrib.get("fld"), df.attrib.get("subtotal", "sum"))
                    for df in pt_xml.findall(".//main:dataFields/main:dataField", NS)
                ]
                print(f"  {name}: name={pt_name}, ref={loc_ref}, rows={row_fields}, cols={col_fields}, data={data_fields}")

        print("\n=== 4. DASHBOARD SHEETS (DRAWINGS, CHARTS, SLICERS) ===")
        for sname in ["DB Employee", "DB Salary", "Pivot"]:
            st = sheet_targets[sname]
            rels_path = st.replace("xl/worksheets/", "xl/worksheets/_rels/") + ".rels"
            if rels_path in z.namelist():
                s_rels = ET.fromstring(z.read(rels_path))
                print(f"  [{sname}] rels:")
                for rel in s_rels:
                    rtype = rel.attrib["Type"].split("/")[-1]
                    rtarget = rel.attrib["Target"]
                    print(f"    - {rtype}: {rtarget}")
                    if rtype == "drawing":
                        dpath = "xl/" + rtarget.replace("../", "")
                        d_xml = ET.fromstring(z.read(dpath))
                        texts = [t.text.strip() for t in d_xml.findall(".//a:t", NS) if t.text and t.text.strip()]
                        drels_path = dpath.replace("xl/drawings/", "xl/drawings/_rels/") + ".rels"
                        dcharts = []
                        if drels_path in z.namelist():
                            d_rels = ET.fromstring(z.read(drels_path))
                            for dr in d_rels:
                                dcharts.append((dr.attrib["Type"].split("/")[-1], dr.attrib["Target"]))
                        print(f"      Drawing {dpath} texts ({len(texts)}): {texts[:40]}")
                        print(f"      Drawing {dpath} rels: {dcharts}")

        print("\n=== 5. CHART TITLES ===")
        for cname in sorted(z.namelist()):
            if re.match(r"xl/charts/chart(Ex)?\d+\.xml$", cname):
                c_xml = ET.fromstring(z.read(cname))
                ctexts = [t.text.strip() for t in c_xml.findall(".//a:t", NS) if t.text and t.text.strip()]
                cxtexts = [t.text.strip() for t in c_xml.findall(".//cx:t", NS) if t.text and t.text.strip()]
                print(f"  {cname}: texts={ctexts + cxtexts}")

        slicers = [n for n in z.namelist() if "slicer" in n.lower()]
        print("\n=== 6. SLICERS ===", slicers)
        for sl in slicers:
            if sl.endswith(".xml"):
                sl_xml = ET.fromstring(z.read(sl))
                print(f"  {sl}:", [el.attrib for el in sl_xml.iter() if "caption" in el.attrib or "sourceName" in el.attrib])

        def sheet_to_df(sname):
            rows, _ = read_sheet(z, sheet_targets[sname], ss)
            header_map = rows[0][1]
            cols = sorted(header_map.keys(), key=lambda x: (len(x), x))
            headers = [header_map[c] for c in cols]
            data = []
            for r_idx, rdict in rows[1:]:
                vals = [rdict.get(c, None) for c in cols]
                if any(v is not None and str(v).strip() != "" for v in vals):
                    data.append(vals)
            return pd.DataFrame(data, columns=headers)

        df_orig = sheet_to_df("Original Main Data")
        df_main = sheet_to_df("Main Data")
        df_emp = sheet_to_df("Employee")
        df_dept = sheet_to_df("Department")

        print("\n=== 7. DATAFRAMES SHAPE ===")
        print("  Original Main Data:", df_orig.shape)
        print("  Main Data         :", df_main.shape)
        print("  Employee          :", df_emp.shape)
        print("  Department        :", df_dept.shape)

        print("\n=== 8. ORIGINAL MAIN DATA MISSING & COLUMNS ===")
        for col in df_orig.columns:
            nulls = df_orig[col].isna().sum() + (df_orig[col].astype(str).str.strip() == "").sum()
            print(f"  {col}: non-null={len(df_orig)-nulls}, missing/blank={nulls}")

        print("\n=== 9. MAIN DATA PROFILING ===")
        for col in df_main.columns:
            nulls = df_main[col].isna().sum() + (df_main[col].astype(str).str.strip() == "").sum()
            nunique = df_main[col].nunique(dropna=True)
            print(f"  {col}: non-null={len(df_main)-nulls}, missing/blank={nulls}, nunique={nunique}")

        base = datetime(1899, 12, 30)
        for ncol in ["Age", "Tenure_in_org_in_year", "Gross Salary (US Dollar) per month",
                     "Deduction percentage per month", "Total Deduction per month", "Net Salary (US Dollar) per month"]:
            df_main[ncol] = pd.to_numeric(df_main[ncol], errors="coerce")

        df_main["DOB_dt"] = pd.to_numeric(df_main["Date_of_Birth"], errors="coerce").apply(
            lambda x: base + timedelta(days=float(x)) if pd.notna(x) else pd.NaT
        )
        df_main["Join_dt"] = pd.to_numeric(df_main["Join_Date"], errors="coerce").apply(
            lambda x: base + timedelta(days=float(x)) if pd.notna(x) else pd.NaT
        )

        print("\n=== 10. DATE & REFERENCE DATE CHECK ===")
        print("  DOB min/max:", df_main["DOB_dt"].min(), "to", df_main["DOB_dt"].max())
        print("  Join min/max:", df_main["Join_dt"].min(), "to", df_main["Join_dt"].max())
        ref_ten = df_main["Join_dt"] + pd.to_timedelta(df_main["Tenure_in_org_in_year"] * 360.0, unit="D")
        ref_ten_365 = df_main["Join_dt"] + pd.to_timedelta(df_main["Tenure_in_org_in_year"] * 365.25, unit="D")
        print("  Implied ref date (360d basis):", ref_ten.min(), "to", ref_ten.max())
        print("  Implied ref date (365.25d basis):", ref_ten_365.min(), "to", ref_ten_365.max())

        print("\n=== 11. DUPLICATE CHECKS ===")
        print("  Exact duplicate rows:", df_main.duplicated().sum())
        print("  Duplicate Employee ID:", df_main["Employee ID"].duplicated().sum())
        print("  Duplicate Name_Id:", df_main["Name_Id"].duplicated().sum())
        print("  Duplicate Name:", df_main["Name"].duplicated().sum())
        if df_main["Name"].duplicated().sum() > 0:
            dups = df_main[df_main["Name"].duplicated(keep=False)].sort_values("Name")
            print("  Duplicate Names:\n", dups[["Employee ID", "Name_Id", "Name", "Country", "Role", "Join_dt"]].to_string())

        print("\n=== 12. STRING / WHITESPACE / CONSISTENCY CHECKS ===")
        for scol in ["Employee ID", "Name_Id", "Name", "Gender_Id", "Gender", "Role_Id", "Country_Id", "Role", "Department", "Country"]:
            s = df_main[scol].dropna().astype(str)
            ws_issues = (s != s.str.strip()).sum()
            if ws_issues > 0:
                bad_vals = s[s != s.str.strip()].unique().tolist()
                print(f"  Leading/trailing whitespace in {scol}: {ws_issues} rows -> {bad_vals}")

        dept_code_map = {
            "Engineering and Data": "ENG",
            "Operation": "OPR",
            "Product Management": "PM",
            "Sales and Marketing": "SM",
            "HR": "HR",
            "Finance": "FN",
        }
        expected_id = (
            "EMP-"
            + df_main["Department"].map(dept_code_map).fillna("UNK")
            + "-"
            + df_main["Role_Id"].astype(str)
            + "-"
            + df_main["Join_dt"].dt.year.astype(str)
        )
        id_mismatch = (df_main["Employee ID"] != expected_id).sum()
        print("  Employee ID format mismatches vs Guide rule:", id_mismatch)
        if id_mismatch > 0:
            print(df_main.loc[df_main["Employee ID"] != expected_id, ["Employee ID", "Department", "Role_Id", "Join_dt"]].head(10))

        def expected_ded(t):
            if t <= 5: return 0.05
            elif t <= 10: return 0.10
            elif t <= 15: return 0.15
            elif t <= 20: return 0.20
            else: return 0.25
        exp_ded = df_main["Tenure_in_org_in_year"].apply(expected_ded)
        ded_mismatch = (np.abs(df_main["Deduction percentage per month"] - exp_ded) > 1e-6).sum()
        print("  Deduction % mismatches vs Guide rule:", ded_mismatch)
        if ded_mismatch > 0:
            m = np.abs(df_main["Deduction percentage per month"] - exp_ded) > 1e-6
            print("  Tenure range of mismatches:", df_main.loc[m, "Tenure_in_org_in_year"].min(), "to", df_main.loc[m, "Tenure_in_org_in_year"].max())
            print(df_main.loc[m, ["Employee ID", "Tenure_in_org_in_year", "Deduction percentage per month"]].head(10).to_string())

        calc_tot_ded = df_main["Gross Salary (US Dollar) per month"] * df_main["Deduction percentage per month"]
        calc_net = df_main["Gross Salary (US Dollar) per month"] - df_main["Total Deduction per month"]
        print("  Max abs diff Total Deduction:", np.max(np.abs(df_main["Total Deduction per month"] - calc_tot_ded)))
        print("  Max abs diff Net Salary:", np.max(np.abs(df_main["Net Salary (US Dollar) per month"] - calc_net)))

        print("\n=== 13. NUMERIC SUMMARY (MAIN DATA) ===")
        num_cols = ["Age", "Tenure_in_org_in_year", "Gross Salary (US Dollar) per month",
                    "Deduction percentage per month", "Total Deduction per month", "Net Salary (US Dollar) per month"]
        print(df_main[num_cols].describe().T[["count", "mean", "std", "min", "25%", "50%", "75%", "max"]].to_string())

        q1 = df_main["Gross Salary (US Dollar) per month"].quantile(0.25)
        q3 = df_main["Gross Salary (US Dollar) per month"].quantile(0.75)
        iqr = q3 - q1
        upper = q3 + 1.5 * iqr
        lower = q1 - 1.5 * iqr
        outliers = df_main[(df_main["Gross Salary (US Dollar) per month"] > upper) | (df_main["Gross Salary (US Dollar) per month"] < lower)]
        print(f"\n  Gross Salary IQR bounds: [{lower:.2f}, {upper:.2f}], outliers count: {len(outliers)} ({len(outliers)/len(df_main)*100:.2f}%)")

        print("\n=== 14. LOOKUP TABLES CHECK ===")
        print("  Employee columns:", df_emp.columns.tolist())
        print("  Employee missing:", df_emp.isna().sum().to_dict())
        print("  Department columns:", df_dept.columns.tolist())
        print("  Department missing:", df_dept.isna().sum().to_dict())
        dept_ws = (df_dept["Role"].astype(str) != df_dept["Role"].astype(str).str.strip()).sum()
        print("  Department Role whitespace issues:", dept_ws, df_dept.loc[df_dept["Role"].astype(str) != df_dept["Role"].astype(str).str.strip(), "Role"].tolist())

if __name__ == "__main__":
    inspect_workbook()
