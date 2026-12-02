"""Retention workbook: datacompy (input vs output) + ydata-profiling (output)."""
import sys
from pathlib import Path
import pandas as pd
import datacompy

ROOT = Path(__file__).resolve().parents[1]
INP = ROOT / "data/input/10. PLIP Oct'26_Retention Evaluator.xlsx"
OUT = ROOT / "data/output/PLIP Retention Oct'26.xlsx"
RES = ROOT / "analysis/retention"
RES.mkdir(parents=True, exist_ok=True)

# ---------- load ----------
def load_in(sheet):
    df = pd.read_excel(INP, sheet_name=sheet)
    df.columns = [str(c).strip() for c in df.columns]
    return df

def load_out(sheet):
    raw = pd.read_excel(OUT, sheet_name=sheet, header=None)
    hdr = raw.index[raw[2].astype(str).str.strip() == "Emp Id"][0]
    df = raw.iloc[hdr + 1:].copy()
    df.columns = [f"{i}:{str(v).strip()}" for i, v in enumerate(raw.iloc[hdr])]
    return df

for sheet_in, sheet_out in [("Associates", "Associates")]:
    a = load_in(sheet_in)
    o = load_out(sheet_out)
    o = o[pd.to_numeric(o["2:Emp Id"], errors="coerce").notna()].copy()
    o["Emp Id"] = o["2:Emp Id"].astype(int)
    a = a[pd.to_numeric(a["Emp Id"], errors="coerce").notna()].copy()
    a["Emp Id"] = a["Emp Id"].astype(int)
    print(f"[{sheet_in}] input rows={len(a)} (dups {a['Emp Id'].duplicated().sum()}), "
          f"output rows={len(o)} (dups {o['Emp Id'].duplicated().sum()})")

    left = a.rename(columns={
        "Actual Utilization %": "util", "Quality%": "quality",
        "Leaves availed (Associate)": "leaves", "INDIVIDUAL SLA/TAT": "tat"})[
        ["Emp Id", "util", "quality", "leaves", "tat"]]
    right = o.rename(columns={
        "5:Actual Utilization": "util", "8:Quality%": "quality",
        "15:Leaves availed": "leaves", "12:TAT %": "tat"})[
        ["Emp Id", "util", "quality", "leaves", "tat"]]
    for df in (left, right):
        for c in ("util", "quality", "leaves", "tat"):
            df[c] = pd.to_numeric(df[c], errors="coerce")
    left = left.drop_duplicates("Emp Id"); right = right.drop_duplicates("Emp Id")

    cmp = datacompy.PandasCompare(left, right, join_columns="Emp Id",
                            df1_name="INPUT", df2_name="OUTPUT",
                            abs_tol=1e-9, ignore_spaces=True)
    rep = cmp.report()
    (RES / f"datacompy_{sheet_in}.txt").write_text(rep, encoding="utf-8")
    print(rep)

# ---------- profile output ----------
o = load_out("Associates")
o = o[pd.to_numeric(o["2:Emp Id"], errors="coerce").notna()].copy()
keep = {"2:Emp Id": "emp_id", "1:Manager": "manager", "5:Actual Utilization": "utilization",
        "6:Score": "util_score", "8:Quality%": "quality", "9:Score": "quality_score",
        "12:TAT %": "tat", "13:Score": "tat_score", "15:Leaves availed": "leaves",
        "17:Score": "leave_score", "19:Score": "svc_credit_score",
        "20:INSTANCES" if "20:INSTANCES" in o.columns else "20:Instances": "unplanned_instances",
        "22:Total Score": "total_score", "23:Weightage": "weightage", "24:Payment Amt": "payment"}
keep = {k: v for k, v in keep.items() if k in o.columns}
p = o[list(keep)].rename(columns=keep)
for c in p.columns:
    if c != "manager":
        p[c] = pd.to_numeric(p[c], errors="coerce")
p.to_csv(RES / "output_associates_values.csv", index=False)
print("profiling columns:", list(p.columns), "rows", len(p))
try:
    from ydata_profiling import ProfileReport
    ProfileReport(p, title="PLIP Retention Oct'26 - Associates (output)",
                  minimal=False, progress_bar=False).to_file(RES / "profile_output_associates.html")
    print("profile written")
except Exception as e:  # noqa
    print("profiling failed:", repr(e))

