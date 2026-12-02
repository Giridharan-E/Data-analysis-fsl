# PLIP Oct'26 — learn it from zero

Goal: understand every term, formula and number with no prior experience.
Everything here was checked by re-running the logic in Python (`scripts/plip_all_checks.py`) against all 10 process workbooks. For the short glossary and findings from the earlier write-up see [PLIP-Oct26-explained-simply.md](PLIP-Oct26-explained-simply.md).

---

## Part 1 — the idea in one minute

A company has a fixed pot of bonus money per team. Each employee gets points for good behaviour. Not enough points → no bonus. Enough points → a slice of the pot.

```
raw numbers (Input) -> points per metric -> total score -> gate (>=0.95?) -> slab -> weightage -> share of pot -> INR
```

Everything below is just those arrows, one at a time.

---

## Part 2 — the Output workbook, sheet by sheet

All 10 process workbooks use the **same template**. Sheets you will see:

| Sheet | What it is |
|---|---|
| Summary | Revenue, pool, totals (typed in by hand) |
| **Associates** | The real work: one row per person, formulas compute everything |
| TLs | Same idea for Team Leads |
| Associates (2) | Old duplicate copy, safe to ignore |
| Definitions | Written rules (out of date: shows old weights) |
| Procedure / Instructions / Version control | Process notes |
| Team Leader | Team Lead scoring summary |

On the **Associates** sheet:

- **Rows 2–9 (top-left)** = the rulebook: threshold (`Eligibility`, column E) and max points (`Max Weightage`, column F) for each metric.
- **Right side (columns AB–AO)** = the budget and lookup tables (slabs, quality table).
- **Row 13** = column headers; **row 14 downward** = one employee per row.

---

## Part 3 — the formulas, one column at a time

Excel basics you need (nothing more):

| Function | Meaning | Example |
|---|---|---|
| `IF(test, a, b)` | if test is true give a, otherwise b | `IF(5>3,"yes","no")` → yes |
| `SUM(...)` | add up | |
| `ABS(x)` | remove minus sign | |
| `IFERROR(x, y)` | if x errors, give y instead | |
| `VLOOKUP(value, table, col, 1)` | find the **last row whose first column is ≤ value**, return column `col` | used for bands |
| `VLOOKUP(value, table, col, 0)` | find an **exact** match | |
| `$F$3` | a cell reference that doesn't move when copied down (locked) | |

Row 14 is the first employee. Here is what each column does (same formula copied down every row):

| Col | Name | Plain meaning |
|---|---|---|
| F | Actual Utilization | **Typed input** |
| G | Util score | below 0.98 → 0; at/above 1.00 → 0.15; in between → utilization × 0.15 |
| I | Quality % | **Typed input** |
| J | Quality score | below 0.98 → 0; 0.98 or more → 0.55 (looked up in a small table `AM3:AO8`) |
| M | TAT % | **Typed input** (blank in the input → output fills 1 = 100%) |
| N | TAT score | TAT ≥ 100% → 0.05, else 0 |
| O, P | Working days, Leaves | **Typed inputs** |
| Q | Attendance % | `1 − leaves ÷ working days` |
| R | Leave score | leaves > 2 → 0; under 1 → 0.10; else 0.10 × (1 − leaves × 0.15), so 1 leave = 0.085, 2 leaves = 0.07 |
| S, T | Service credits, score | 0 credits → 0.15, else 0 |
| U | Unplanned leave instances | **Typed input** |
| V | Eligible | `Yes` if U ≤ 0, else `No` |
| W | **Total score** | if not eligible → 0; else add G+J+N+R+T; if that is below 0.95 → 0 |
| X | **Weightage** | turns the total score into a slab share (see below) |
| Y | **Payment** | the rupees |

### Total score (column W), in words
`IF unplanned leave → 0. Otherwise add the five scores. If the sum is under 0.95 → 0, else keep the sum.`

### Weightage (column X)
- Score < 0.95 → 0.
- Score exactly on a slab top (0.9699, 0.9899, 0.9999, 1) → that slab's share of the max (33%, 58%, 92%, 100%).
- Anything in between → the slab's starting % plus an increment for each 0.01 above the slab start.

| Total score | Slab amount (INR) | Share of INR 6,000 |
|---|---|---|
| 0.95 – 0.9699 | 2,000 | 33.3% |
| 0.97 – 0.9899 | 3,500 | 58.3% |
| 0.99 – 0.9999 | 5,500 | 91.7% |
| 1.00 | 6,000 | 100% |

### Payment (column Y)
```
share  = pool / (sum of everybody's weightage) x my weightage
payment = the smaller of  (share)  and  (6,000 x my weightage)
```
- Pool (`AB2`) = this process's associate pool from the Summary sheet.
- `6,000` (`AB3`) = the cap per full weightage.
- If **many** people qualify, the share is smaller than the cap, so the whole pool is paid out.
- If **few** qualify, the cap applies, so money is left over (Final UW).

### A worked example (Retention, one person)
Abdul Javeed: utilization 1.3575 → 0.15, quality 0.981 → 0.55, TAT 100% → 0.05, leaves 0 → 0.10, service credits 0 → 0.15. That adds to 1.00, **but** column U (unplanned leave instances) is 1, so he is not eligible and his total becomes **0**. See Part 6 for why this looks odd.

---

## Part 4 — what the tools said, workbook by workbook

Checks run on every workbook: **(a)** input vs output on Emp Id (datacompy-style), **(b)** my Python re-implementation of the formulas vs Excel's cached values, **(c)** a data profile, **(d)** a formula-dependency count (graphedexcel).

**Python vs Excel: 0 mismatches in total score, weightage and payment, for every associate in all 10 workbooks.** So the formulas in Part 3 are the complete logic.

| Process | Associates | Paid | Pool INR | Paid INR | Unspent INR | Input vs Output differences |
|---|---|---|---|---|---|---|
| Retention | 94 | 29 | 97,896 | 97,896 | 0 | 2 leave counts changed; 2 Team Leads sit in the Associates input; 19 quality = TBD |
| Bankruptcy | 24 | 20 | 24,813 | 24,813 | 0 | none |
| CQM, CSR, IFR | 24 | 12 | 27,186 | 27,186 | 0 | 3 quality values: TBD in input, a number in output |
| Final UW | 34 | **4** | 33,062 | 17,755 | **15,307** | 9 leave counts changed |
| Figs | 36 | 15 | 43,198 | 43,198 | 0 | input has several rows per person (see below) |
| Bids | 25 | 7 | 29,432 | 29,432 | 0 | input has several rows per person (see below) |
| C&R | 30 | 17 | 32,515 | 32,515 | 0 | none (input is already the template) |
| Insu/Modd | 22 | 7 | 21,344 | 21,344 | 0 | none |
| Claims | 24 | 16 | 34,455 | 34,455 | 0 | none (input is already the template) |
| QM | 52 | 37 | 62,763 | 62,763 | 0 | none |

Why people are **not** paid (counted by the first rule they fail): utilization under 0.98 is the biggest reason in most processes (Insu/Modd 15 of 22, Final UW 21 of 34, Bids 14 of 25), then unplanned leave, then too many leaves, then quality under 0.98.

### Formula graph numbers (graphedexcel)
Each workbook: about **113,800 cells and 246,700 dependencies**, because every one of the ~3,000 rows on two sheets carries the same formulas. Most used functions: `IF` (≈137k), `SUM`, `VLOOKUP`, `ABS`, `IFERROR`. The most-depended-on cells are the rulebook cells (`G3` gate, `F3`, `AB2` pool, `AB3` cap): change one and thousands of cells recalculate. Raw output per workbook is in `analysis/graphs/`.

### Tool limits you should know
- **linexcel** could not open these workbooks (it timed out); graphedexcel's picture mode never finished, so only stats were produced.
- **pycel** works on this template (tested on Retention cells); my own Python replica is faster and fully matches, so I used that for all files.
- Package `ydata-profiling` is renamed `fg-data-profiling`; it still works.

---

## Part 5 — files and where things live

```
data/input/                 raw files (10)
data/output/                reports (11, incl. Consolidated)
analysis/<process>/         per-process results
    logic.txt               parameters + python-vs-excel result + why people weren't paid
    datacompy.txt           input vs output comparison
    profile.html            column profile (open in a browser)
    output_rows_with_python_check.csv   every person: Excel values + Python values + reason
analysis/summary.csv        one line per process
analysis/graphs/            formula-graph stats per workbook
scripts/plip_all_checks.py  the re-implementation (readable Python version of the Excel logic)
```

Run it again any time:
```powershell
.\.venv\Scripts\python -I scripts\plip_all_checks.py
```

---

## Part 6 — things that look wrong or need a human answer

1. **Retention: 17 people have "unplanned leave = 1" in the output but UPL = 0 in the input**, with no comment explaining it. Only 2 people have UPL > 0 in the input, yet 19 have it in the output. Many of these have utilization ~1.4+ and quality ≥ 0.98, so they would otherwise qualify. **Ask the process owner where that number comes from.** (My Python reproduces the payment exactly, so the arithmetic is right; the question is the input.)
2. **Bids and Figs, several rows per person:** the input has one *combined* row per person plus split rows per sub-process. The output takes the **combined (first) row** (0 utilization differences against it in both files). In Bids the split utilizations add up to the combined row; in Figs not always. In Bids, 16 of 25 combined rows have quality TBD but the output has a number from an unknown source.
3. **Leave counts edited by hand** from comments: Final UW 9 people, Retention 2 (and Bids/Figs have extra leave differences).
4. **Quality = TBD:** Retention 19 people (paid 0). CQM: 3 TBD in the input but numbers in the output. When Retention values arrive, everyone else's payment falls, because the pool is fixed.
5. **Few qualifiers → unspent money:** Final UW 4 paid, INR 15,307 unspent.
6. **Team Leads:** pool INR 71,765, paid INR 14,550, and Claims has no TL row at all.
7. **Hard-coded numbers:** revenue per process and INR 80/USD are typed into Summary; all metrics are pasted values.
8. **Old rules in the Definitions sheet** (weights 0.45 / 0.40) don't match the live 0.15 / 0.55.
9. **Duplicate `Associates (2)` sheet** in every file.

---

## Part 7 — self-test (answer without scrolling)

1. Someone has utilization 0.97 and everything else perfect. Paid? *(No: util scores 0, so the total is at most 0.85, under the 0.95 gate.)*
2. Perfect score but 1 unplanned leave. Paid? *(No: total forced to 0.)*
3. Quality 0.9794 vs 0.9800: difference? *(0.9794 loses 0.55, so no bonus; 0.98 keeps it.)*
4. Why is there unspent money in Final UW? *(Only 4 qualified, each capped at 6,000 × weightage.)*
5. If one more person qualifies in Retention, what happens to the others? *(Their share shrinks, because the pool is split among more people.)*

When you are ready, ask for the **what-if model**: change the gate, thresholds or the TBD qualities and see who gets paid.
