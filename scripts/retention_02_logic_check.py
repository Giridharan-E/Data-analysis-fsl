"""Re-implement the Retention scoring/payout logic in plain Python (read off the
Excel formulas) and compare with the values Excel cached in the Output workbook.
Then try pycel on a few real cells."""
from pathlib import Path
import sys
import openpyxl

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "data/output/PLIP Retention Oct'26.xlsx"
wbv = openpyxl.load_workbook(OUT, data_only=True)
ws = wbv["Associates"]

# parameters (rows 3-8 of the sheet)
E = {k: ws.cell(r, 5).value for k, r in dict(util=3, qual=4, tat=5, leave=6, svc=7, unpl=8).items()}
F = {k: ws.cell(r, 6).value for k, r in dict(util=3, qual=4, tat=5, leave=6, svc=7).items()}
C3, C6, G3 = ws["C3"].value or 0, ws["C6"].value or 0, ws["G3"].value
AB2, AB3 = ws["AB2"].value, ws["AB3"].value
print("thresholds", E, "\nmax weights", F, "\nvariance C3,C6", C3, C6, "\ngate G3", G3,
      "\nbudget AB2", AB2, "per-weight cap AB3", AB3)

# quality lookup table AM3:AO8  (low, high, score)
qtab = [(ws.cell(r, 39).value, ws.cell(r, 41).value) for r in range(3, 9)]
# payout slabs AD2:AK8 -> low, high, amount ...  read the cached table
slabs = [[ws.cell(r, c).value for c in range(30, 38)] for r in range(2, 9)]


def util_score(u):
    if u in (None, ""): return None
    if u < E["util"]: return 0
    return F["util"] if u >= 1 else u * F["util"] - C3

def qual_score(q):
    if q in (None, "") or not isinstance(q, (int, float)): return None
    if q < E["qual"]: return 0
    s = 0
    for lo, sc in qtab:
        if lo is not None and q >= lo: s = sc
    return s

def tat_score(t):
    if t in (None, ""): return None
    return F["tat"] if t >= E["tat"] else 0

def leave_score(leaves, wd):
    if leaves in (None, "") or not wd: return None
    if leaves > E["leave"]: return 0
    if leaves < 1: return F["leave"]
    return F["leave"] * (1 - leaves * C6)

def svc_score(s):
    if s in (None, ""): return None
    return F["svc"] if s <= E["svc"] else 0

rows = []
for r in range(14, ws.max_row + 1):
    if not isinstance(ws.cell(r, 3).value, (int, float)): continue
    g = lambda c: ws.cell(r, c).value
    rows.append(dict(r=r, emp=g(3), util=g(6), qual=g(9), tat=g(13), leaves=g(16), wd=g(15),
                     svc=g(19), unpl=g(21), xl_total=g(23), xl_wt=g(24), xl_pay=g(25)))

for d in rows:
    parts = [util_score(d["util"]), qual_score(d["qual"]), tat_score(d["tat"]),
             leave_score(d["leaves"], d["wd"]), svc_score(d["svc"])]
    elig = d["unpl"] is not None and d["unpl"] <= E["unpl"]
    tot = sum(p or 0 for p in parts)
    d["py_total"] = 0 if (not elig or tot < G3) else tot

bad = [d for d in rows if abs((d["py_total"] or 0) - (d["xl_total"] or 0)) > 1e-9]
print(f"\nassociate rows: {len(rows)}  | total-score mismatches vs Excel: {len(bad)}")
for d in bad[:8]:
    print("  emp", d["emp"], "python", round(d["py_total"], 4), "excel", d["xl_total"], d)

paid = [d for d in rows if (d["xl_pay"] or 0) > 0]
print(f"paid (Excel): {len(paid)}  sum payout {sum(d['xl_pay'] for d in paid):,.0f}  budget {AB2:,.0f}")
print("score distribution of payees:", sorted({round(d['xl_total'], 4) for d in paid}))

# ---- pycel on a few cells ----
try:
    from pycel import ExcelCompiler
    xl = ExcelCompiler(filename=str(OUT))
    for ref in ("Associates!G14", "Associates!J14", "Associates!W14", "Associates!X14"):
        print("pycel", ref, "=", xl.evaluate(ref))
except Exception as e:  # noqa
    print("pycel failed:", repr(e)[:300])
