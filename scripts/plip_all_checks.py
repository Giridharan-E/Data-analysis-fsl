"""Run datacompy + ydata-profiling + logic re-implementation on every PLIP process.

Usage:  python -I scripts/plip_all_checks.py [key ...]     (no key = all)
Outputs: analysis/<key>/{datacompy.txt, profile.html, logic.txt} and analysis/summary.csv
"""
import re
import sys
import warnings
from pathlib import Path

import numpy as np
import openpyxl
import pandas as pd

warnings.filterwarnings("ignore")
ROOT = Path(__file__).resolve().parents[1]
IN, OUT, RES = ROOT / "data/input", ROOT / "data/output", ROOT / "analysis"

# key -> (input file, output file)
PAIRS = {
    "retention": ("10. PLIP Oct'26_Retention Evaluator.xlsx", "PLIP Retention Oct'26.xlsx"),
    "bankruptcy": ("Bankruptcy.xlsx", "PLIP Bankruptcy Oct'26.xlsx"),
    "cqm_csr_ifr": ("CQM,IFR.xlsx", "PLIP CQM,CSR,IFR Oct'26.xlsx"),
    "final_uw": ("Final  Trial Underwriting PLIP Template October'26.xlsx", "PLIP Final UW,Trail UW(O&N) Oct'26.xlsx"),
    "figs": ("PLIP - Oct'26_Figures Timeline Docex.xlsx", "PLIP Figs,timeline,Doc ex Oct'26.xlsx"),
    "bids": ("PLIP - Oct'26_FLDD SLM HELOC BIDS.xlsx", "PLIP Bids,ALS,FLDD,SLM Oct'26.xlsx"),
    "c_and_r": ("PLIP C&R,Mod Ful,TPT Oct'26.xlsx", "PLIP C&R,Mod Ful,TPT Oct'26.xlsx"),
    "insu_modd": ("PLIP Data for INSU MODD  CR-Oct-26.xlsx", "PLIP Insu,Modd,Control reports Oct'26.xlsx"),
    "claims": ("PLIP- Oct'26 -Claims.xlsx", "PLIP Claims Oct'26.xlsx"),
    "qm": ("PLIP QM data Oct'26.xlsx", "PLIP QM Oct'26.xlsx"),
}

# ---------------------------------------------------------------- loaders
def num(s):
    return pd.to_numeric(s, errors="coerce")

def find_header(rows):
    """index of first row (within 20) that has an 'emp ... id/code' cell"""
    for i, r in enumerate(rows[:20]):
        for v in r:
            if isinstance(v, str) and re.search(r"^\s*emp(loyee)?\s*(id|code)\b", v, re.I):
                return i
    return None

def load_input(fname):
    wb = openpyxl.load_workbook(IN / fname, data_only=True, read_only=True)
    for ws in wb.worksheets:
        if re.search(r"tl", ws.title, re.I) and "associate" not in ws.title.lower():
            continue
        rows = [list(r) for r in ws.iter_rows(values_only=True, max_row=400)]
        h = find_header(rows)
        if h is None:
            continue
        hdr = [str(v).strip() if v is not None else "" for v in rows[h]]
        body = [r for r in rows[h + 1:] if any(v is not None for v in r)]
        df = pd.DataFrame(body, columns=[f"{c}" if c else f"_c{i}" for i, c in enumerate(hdr)])
        if len(df) < 5:
            continue
        # column picking
        def pick(pattern, avoid=None):
            for c in df.columns:
                if re.search(pattern, c, re.I) and not (avoid and re.search(avoid, c, re.I)):
                    return c
        idc = pick(r"^emp(loyee)?\s*(id|code)\b", r"tl|appraiser")
        out = pd.DataFrame({"Emp Id": num(df[idc])})
        out["util"] = num(df[pick(r"utili")])
        q = pick(r"quality")
        out["quality_raw"] = df[q]
        out["quality"] = num(df[q])
        lv = pick(r"total leaves")
        if lv:
            out["leaves"] = num(df[lv])
        else:
            pl, ul = pick(r"leaves availed\(planned\)"), pick(r"^leaves\(ul\)")
            if pl and ul:
                out["leaves"] = num(df[pl]).fillna(0) + num(df[ul]).fillna(0)
            else:
                lv = pick(r"leaves availed")
                out["leaves"] = num(df[lv]) if lv else np.nan
        tat = pick(r"sla|tat")
        out["tat"] = num(df[tat]) if tat else np.nan
        out = out[out["Emp Id"].notna()]
        out["Emp Id"] = out["Emp Id"].astype(int)
        return ws.title, out
    return None, None


def load_output_cached(fname):
    wb = openpyxl.load_workbook(OUT / fname, data_only=True)
    return wb


def parse_output(wb):
    ws = wb["Associates"]
    g = lambda ref: ws[ref].value
    P = dict(
        E_util=g("E3"), E_qual=g("E4"), E_tat=g("E5"), E_leave=g("E6"), E_svc=g("E7"), E_unpl=g("E8"),
        F_util=g("F3"), F_qual=g("F4"), F_tat=g("F5"), F_leave=g("F6"), F_svc=g("F7"),
        C3=g("C3") or 0, C6=g("C6") or 0, gate=g("G3"), budget=g("AB2"), cap=g("AB3"),
    )
    P["qtab"] = [(ws.cell(r, 39).value, ws.cell(r, 41).value) for r in range(3, 9)]
    P["slab"] = [[ws.cell(r, c).value for c in range(30, 38)] for r in range(2, 9)]  # AD..AK
    rows = []
    for r in range(14, ws.max_row + 1):
        if not isinstance(ws.cell(r, 3).value, (int, float)):
            continue
        v = lambda c: ws.cell(r, c).value
        rows.append(dict(
            row=r, manager=v(2), emp=int(v(3)), name=v(4), proc=v(5), util=v(6), util_sc=v(7),
            quality=v(9), qual_sc=v(10), tat=v(13), tat_sc=v(14), wd=v(15), leaves=v(16),
            att=v(17), leave_sc=v(18), svc=v(19), svc_sc=v(20), unpl=v(21), eligible=v(22),
            total=v(23), weight=v(24), pay=v(25)))
    return P, pd.DataFrame(rows)


# ---------------------------------------------------------------- logic
def is_num(x):
    return isinstance(x, (int, float)) and not isinstance(x, bool)

def py_scores(P, d):
    def util(u):
        if not is_num(u): return None
        if u < P["E_util"]: return 0
        return P["F_util"] if u >= 1 else u * P["F_util"] - P["C3"]
    def qual(q):
        if not is_num(q): return None
        if q < P["E_qual"]: return 0
        s = 0
        for lo, sc in P["qtab"]:
            if lo is not None and q >= lo: s = sc
        return s
    def tat(t):
        if not is_num(t): return None
        return P["F_tat"] if t >= P["E_tat"] else 0
    def leave(l, wd):
        if not is_num(l) or not wd: return None
        if l > P["E_leave"]: return 0
        if l < 1: return P["F_leave"]
        return P["F_leave"] * (1 - l * P["C6"])
    def svc(s):
        if not is_num(s): return None
        return P["F_svc"] if s <= P["E_svc"] else 0

    def total(r):
        parts = [util(r.util), qual(r.quality), tat(r.tat), leave(r.leaves, r.wd), svc(r.svc)]
        elig = is_num(r.unpl) and r.unpl <= P["E_unpl"]
        t = sum(p or 0 for p in parts)
        return 0 if (not elig or t < P["gate"]) else t
    return d.apply(total, axis=1)

def py_weight(P, w):
    """Re-implementation of the weightage VLOOKUP formula (column X)."""
    if w is None or not is_num(w) or w < P["gate"]:
        return 0.0
    S = P["slab"]  # rows: AD(low) AE(high) AF(amt) AG(%max) AH(min amt) AI(incr amt) AJ(min%) AK(inc%)
    for row in S:                                   # exact match on 'high' (AE) -> AG
        if is_num(row[1]) and abs(row[1] - w) < 1e-12 and is_num(row[3]):
            return row[3]
    lows = [(r[0], r) for r in S if is_num(r[0])]
    lows.sort(key=lambda t: t[0])
    cand = [r for lo, r in lows if lo <= w + 1e-12]
    if not cand: return 0.0
    r = cand[-1]
    return (r[6] or 0) + (r[7] or 0) * ((w - r[0]) * 100)

def py_pay(P, weights):
    tot = abs(sum(weights))
    out = []
    for w in weights:
        if tot == 0: out.append(0.0); continue
        a = (P["budget"] / tot) * w
        out.append(P["cap"] * w if a > P["cap"] * w else a)
    return out


# ---------------------------------------------------------------- run
def run(key):
    fin, fout = PAIRS[key]
    d = RES / key
    d.mkdir(parents=True, exist_ok=True)
    log = []
    wb = load_output_cached(fout)
    P, o = parse_output(wb)

    # ---- logic check
    o["py_total"] = py_scores(P, o)
    o["py_weight"] = [py_weight(P, t) for t in o["py_total"]]
    o["py_pay"] = py_pay(P, o["py_weight"])
    tot_bad = (o["py_total"] - num(o["total"]).fillna(0)).abs() > 1e-9
    w_bad = (o["py_weight"] - num(o["weight"]).fillna(0)).abs() > 1e-9
    p_bad = (o["py_pay"] - num(o["pay"]).fillna(0)).abs() > 0.01
    paid = o[num(o["pay"]).fillna(0) > 0]
    log.append(f"[{key}] output rows={len(o)}")
    log.append(f"parameters: thresholds util/qual/tat/leaves/svc/unpl = "
               f"{P['E_util']}/{P['E_qual']}/{P['E_tat']}/{P['E_leave']}/{P['E_svc']}/{P['E_unpl']}  "
               f"weights = {P['F_util']}/{P['F_qual']}/{P['F_tat']}/{P['F_leave']}/{P['F_svc']}  gate={P['gate']}")
    log.append(f"budget(AB2)={P['budget']:.2f}  cap per weight(AB3)={P['cap']}")
    log.append(f"python vs excel mismatches -> total score: {int(tot_bad.sum())}, weightage: {int(w_bad.sum())}, payment: {int(p_bad.sum())}")
    log.append(f"paid people={len(paid)}  paid sum={paid['pay'].sum():,.0f}  unspent={P['budget'] - paid['pay'].sum():,.0f}")
    log.append(f"score values among paid: {sorted({round(x,4) for x in paid['total']})}")
    # why-not-paid reasons
    def reason(r):
        if r["pay"] and r["pay"] > 0: return "PAID"
        if not is_num(r["quality"]): return "quality missing/TBD"
        if is_num(r["unpl"]) and r["unpl"] > P["E_unpl"]: return "unplanned leave"
        if is_num(r["util"]) and r["util"] < P["E_util"]: return "utilization < threshold"
        if is_num(r["quality"]) and r["quality"] < P["E_qual"]: return "quality < threshold"
        if is_num(r["leaves"]) and r["leaves"] > P["E_leave"]: return "leaves > limit"
        if is_num(r["svc"]) and r["svc"] > P["E_svc"]: return "service credit"
        if is_num(r["tat"]) and r["tat"] < P["E_tat"]: return "TAT < 100%"
        return "other / below gate"
    o["why"] = o.apply(reason, axis=1)
    log.append("why paid / not paid:\n" + o["why"].value_counts().to_string())
    for _, r in o[tot_bad | p_bad].head(5).iterrows():
        log.append(f"  MISMATCH emp {r.emp}: py_total={r.py_total:.4f} xl_total={r.total} py_pay={r.py_pay:.1f} xl_pay={r.pay}")
    o.to_csv(d / "output_rows_with_python_check.csv", index=False)

    # ---- datacompy input vs output
    sheet, inp = load_input(fin)
    summ = dict(key=key, out_rows=len(o), paid=len(paid), budget=round(P["budget"]), paid_sum=round(paid["pay"].sum()),
                score_mismatch=int(tot_bad.sum()), weight_mismatch=int(w_bad.sum()), pay_mismatch=int(p_bad.sum()))
    if inp is None:
        log.append("INPUT: no associate sheet detected")
    else:
        import datacompy
        dup = inp["Emp Id"].duplicated(keep=False).sum()
        raw_n = len(inp)
        agg_note = ""
        if dup:
            agg = inp.groupby("Emp Id").agg(util=("util", "sum"), quality=("quality", "mean"),
                                           leaves=("leaves", "max"), tat=("tat", "first")).reset_index()
            agg_note = f"input had {dup} rows sharing an Emp Id -> aggregated (util SUM, quality MEAN, leaves MAX)"
            inp = agg
        left = inp[["Emp Id", "util", "quality", "leaves"]].drop_duplicates("Emp Id")
        right = o.rename(columns={"emp": "Emp Id"})[["Emp Id", "util", "quality", "leaves"]].drop_duplicates("Emp Id")
        for df in (left, right):
            for c in ("util", "quality", "leaves"):
                df[c] = num(df[c])
        cmp = datacompy.PandasCompare(left.copy(), right.copy(), join_columns="Emp Id", df1_name="INPUT", df2_name="OUTPUT", abs_tol=1e-6)
        rep = cmp.report()
        (d / "datacompy.txt").write_text(f"input sheet: {sheet}; raw input rows {raw_n}. {agg_note}\n\n{rep}", encoding="utf-8")
        log.append(f"INPUT sheet '{sheet}': rows={raw_n} {agg_note}")
        mg = left.merge(right, on="Emp Id", how="outer", suffixes=("_in", "_out"), indicator=True)
        n_common = int((mg["_merge"] == "both").sum())
        n_in_only = int((mg["_merge"] == "left_only").sum()); n_out_only = int((mg["_merge"] == "right_only").sum())
        log.append(f"datacompy/merge: common={n_common} only-in-input={n_in_only} only-in-output={n_out_only}")
        both = mg[mg["_merge"] == "both"]
        for col in ("util", "quality", "leaves"):
            diff = ~np.isclose(both[f"{col}_in"].astype(float), both[f"{col}_out"].astype(float), atol=1e-6, equal_nan=True)
            log.append(f"  column {col}: unequal values = {int(diff.sum())}")
            summ[f"diff_{col}"] = int(diff.sum())
        cmp_df1 = type("o", (), {"__len__": lambda s: n_in_only})()
        summ.update(in_rows=raw_n, only_in_input=n_in_only, only_in_output=n_out_only)
        tbd = int((inp["quality"].isna()).sum())
        summ["quality_tbd_or_blank_in_input"] = tbd

    # ---- profile (fast)
    try:
        from ydata_profiling import ProfileReport
        p = o[["emp", "util", "quality", "tat", "leaves", "svc", "unpl", "total", "weight", "pay"]].copy()
        for c in p.columns:
            p[c] = num(p[c])
        ProfileReport(p, title=f"PLIP Oct'26 - {key} (output)", minimal=True, progress_bar=False).to_file(d / "profile.html")
        log.append("profile written")
    except Exception as e:  # noqa
        log.append(f"profile failed: {e!r}")

    (d / "logic.txt").write_text("\n".join(log), encoding="utf-8")
    print("\n".join(log), "\n")
    return summ


if __name__ == "__main__":
    keys = sys.argv[1:] or list(PAIRS)
    rows = []
    for k in keys:
        try:
            rows.append(run(k))
        except Exception as e:  # noqa
            import traceback; traceback.print_exc()
            rows.append(dict(key=k, error=repr(e)))
    pd.DataFrame(rows).to_csv(RES / "summary.csv", index=False)
    print(pd.DataFrame(rows).to_string())
