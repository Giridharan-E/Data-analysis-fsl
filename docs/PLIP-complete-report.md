# PLIP Oct'26 — complete report (for someone starting from zero)

**What this is.** A single document that explains: what the files are, every term and metric, how raw **Input** files become **Output** files, what every column means, what the numbers show, what is wrong or risky, and what a senior data engineer would do about it.

**How it was produced.** I read all 10 input workbooks, 11 output workbooks and the explanation sheets, then re-built the scoring/payout logic in Python (`scripts/plip_all_checks.py`) and compared it with the values stored in Excel. Results are in `analysis/`. Where something is *not* verified, I say so.

Companion docs: [PLIP-learning-guide.md](PLIP-learning-guide.md) (formula walkthrough), [PLIP-Oct26-explained-simply.md](PLIP-Oct26-explained-simply.md) (short glossary).

---

## Contents
1. [The 60-second story](#1-the-60-second-story)
2. [Terminology](#2-terminology)
3. [The metrics and the rules](#3-the-metrics-and-the-rules)
4. [Where the money comes from](#4-where-the-money-comes-from)
5. [Input → Output: the lineage](#5-input--output-the-lineage)
6. [Everything that is transformed (catalogue)](#6-everything-that-is-transformed-catalogue)
7. [Column dictionary](#7-column-dictionary)
8. [Results and patterns ("trends")](#8-results-and-patterns-trends)
9. [Data-quality audit](#9-data-quality-audit)
10. [What a senior data engineer would do](#10-what-a-senior-data-engineer-would-do)
11. [Limits of this analysis](#11-limits-of-this-analysis)

---

## 1. The 60-second story

- A company runs a monthly bonus scheme called **PLIP (Pay for Performance)** for 365 associates and 11 team leads across **10 processes** (teams).
- Each month, team owners send a spreadsheet of raw numbers per person: **utilization, quality, leaves** (the **Input** files).
- Someone pastes these into a big Excel template (the **Output** files). The template turns the numbers into **points**, a **total score**, a **slab**, and a **rupee amount**.
- A fixed pot of money per team (0.85% of its revenue) is shared among the people who qualify.
- The ten team files are stacked into one **Consolidated** file for payroll.

```
 Input file (raw numbers per team)
        │  manual copy/paste + small manual edits
        ▼
 Output file (Excel template with formulas)
   metric → points → total score → gate (≥0.95) → slab → weightage → share of pot → INR
        │  copy values
        ▼
 Consolidated PLIP (365 rows, values only, no formulas)
```

**Headline numbers (Oct'26):** revenue USD 703,572 → total pool INR 478,428 (associates INR 406,664; team leads INR 71,765, the 85/15 split) → **associates paid INR 391,357 (164 of 365 people, 45%)**, team leads paid INR 14,550, unspent ≈ INR 72,500.

---

## 2. Terminology

| Term | Plain meaning |
|---|---|
| **PLIP** | Pay for Performance: the monthly bonus plan |
| **Process / Sub process** | A team's line of work (Retention, Bankruptcy, Claims…) |
| **Associate** | Regular team member (gets scored on 5 metrics + 1 disqualifier) |
| **TL / Team Lead** | Supervisor, scored on *team* results (7 metrics, own pot) |
| **Emp Id** | Employee number: the key that links every file |
| **Utilization** | Share of working time spent on productive work. 1.00 = 100%. Can exceed 1 (e.g. 1.47 = 147%) |
| **Quality %** | Accuracy of audited work (0.98 = 98% correct) |
| **TBD** | "To be decided": quality score not available yet |
| **TAT** (turnaround time) / **SLA** | Was work finished within the agreed deadline? |
| **Leaves availed** | Days off taken (can be half days: 0.5, 2.5…) |
| **AL / UPL / PL** | Approved/Annual leave, Unplanned leave, Planned leave |
| **Unplanned leave** | Sudden leave. One instance wipes the bonus |
| **Service credit** | A penalty/compensation given to a client because of an error. Target = 0 |
| **Attrition %** | Share of the team that left (TL metric) |
| **Working days** | Days people were expected to work in the month (21 for everyone in Oct'26) |
| **Threshold / Eligibility** | Minimum value to earn points for a metric |
| **Weight / Max weightage (in the rules table)** | Maximum points a metric can give |
| **Score** | Points earned for one metric |
| **Total score** | Sum of points; 1.00 is perfect |
| **Gate / disqualifier** | Minimum total score (0.95) to earn anything |
| **Slab** | Score band mapped to a bonus size (2,000 / 3,500 / 5,500 / 6,000) |
| **Weightage (output column)** | The person's share after the slab (0–100% of the maximum) |
| **Pool / Budget** | Fixed money for the team (see §4) |
| **Cap** | Max INR 6,000 per full weightage (associates), 10,000 (TLs) |
| **Hard-coded** | A typed-in number that nothing updates |
| **Lineage** | Where a number came from and what was done to it |

---

## 3. The metrics and the rules

### 3.1 Associates (one row each)
Points add up to **1.00**. Thresholds and weights live in `Associates!E3:F8` of every output workbook, and are identical in all 10 files.

| Metric | Need to reach | Points | How points are given |
|---|---|---|---|
| Utilization | ≥ 0.98 | 0.15 | below 0.98 → 0; 1.00 or more → 0.15; between → utilization × 0.15 |
| Quality | ≥ 0.98 | **0.55** | below 0.98 → 0; 0.98 or more → 0.55 (via a lookup table) |
| TAT | = 1.00 | 0.05 | 100% on time → 0.05, else 0 |
| Leaves | ≤ 2 | 0.10 | 0 leaves 0.10; 1 → 0.085; 2 → 0.07; more than 2 → 0 |
| Service credits | 0 | 0.15 | 0 credits → 0.15, else 0 |
| Unplanned leaves | 0 | 0 | no points, but **≥1 instance → total score forced to 0** |

Then: **total < 0.95 → 0 (no pay).**

### 3.2 Team Leads (one row each, `TLs` sheet)
| Metric | Threshold | Points |
|---|---|---|
| Team utilization | ≥ 0.95 | 0.15 (same shape as associates, 0.0075 variance) |
| Team quality | ≥ 0.98 | 0.45 |
| Team attendance | ≥ 0.90 | 0.05 × attendance % |
| Leave count (self) | ≤ 2 | 0.10 (same scale as associates) |
| Unplanned leaves (self) | 0 | 0.10 |
| Service credits | 0 | 0.10 |
| Attrition | ≤ 4% | 0.05 × (1 − attrition) |

Gate 0.95 again; cap INR 10,000 per full weightage. (I read the TL formulas in the Retention workbook; I did not re-implement the TL logic in Python for every file.)

### 3.3 From score to slab
| Total score | Slab amount (INR) | Share of 6,000 |
|---|---|---|
| 0.95 – 0.9699 | 2,000 | 33.3% |
| 0.97 – 0.9899 | 3,500 | 58.3% |
| 0.99 – 0.9999 | 5,500 | 91.7% |
| 1.00 | 6,000 | 100% |

Between slab edges the share rises a little with each 0.01 (so 0.9775 pays slightly more than 0.97).

---

## 4. Where the money comes from

All of this is on the `Summary` sheet of each output workbook:

```
Revenue (USD)                         typed in by hand
x 80  (INR per USD)                   typed in by hand
= Revenue in INR
x 0.85%  (Incentive % allowed)        typed in by hand
= Max incentive total
   85%  -> Associates pool            (D10)
   15%  -> Team Leads pool            (D11)
```

Example (Retention): USD 169,371 × 80 × 0.0085 = INR 115,172; associates 85% = **INR 97,896**, team leads 15% = **INR 17,276**.

**Sharing the pool** (`Associates` column Y, per person):
```
share   = pool / (sum of everyone's weightage) x my weightage
payment = the smaller of  share  and  (6,000 x my weightage)
```
- Many qualifiers → shares are below the cap → the **whole pool is paid** (9 of 10 processes).
- Few qualifiers → cap binds → **money left over** (Final UW).

Per-process pools and payouts:

| Process | Revenue USD | Associate pool INR | Paid INR | TL pool INR | TL paid INR |
|---|---|---|---|---|---|
| Retention | 169,371 | 97,896 | 97,896 | 17,276 | 5,858 |
| QM | 108,586 | 62,763 | 62,763 | 11,076 | 8,692 |
| Figs/Timeline/Doc ex | 74,736 | 43,198 | 43,198 | 7,623 | 0 |
| Claims | 59,611 | 34,455 | 34,455 | 6,080 | 0 |
| Final UW/Trial UW | 57,200 | 33,062 | 17,755 | 5,834 | 0 |
| C&R/Mod Ful/TPT | 56,255 | 32,515 | 32,515 | 5,738 | 0 |
| Bids/ALS/FLDD/SLM | 50,921 | 29,432 | 29,432 | 5,194 | 0 |
| CQM/CSR/IFR | 47,035 | 27,186 | 27,186 | 4,798 | 0 |
| Bankruptcy | 42,929 | 24,813 | 24,813 | 4,379 | 0 |
| Insu/Modd/Control | 36,928 | 21,344 | 21,344 | 3,767 | 0 |
| **Total** | **703,572** | **406,664** | **391,357** | **71,765** | **14,550** |

(Revenue, pools and TL figures come from the Summary sheets / the explanation workbook; associate pool and paid amounts I re-verified from the output files.)

---

## 5. Input → Output: the lineage

### 5.1 File map
| Input file | Input sheet used | Output file |
|---|---|---|
| 10. PLIP Oct'26_Retention Evaluator | Associates (+ `TL"S`) | PLIP Retention Oct'26 |
| Bankruptcy | Associates (+ `TL's`) | PLIP Bankruptcy Oct'26 |
| CQM,IFR | Sheet1 | PLIP CQM,CSR,IFR Oct'26 |
| Final Trial Underwriting PLIP Template | Associates (+ `TL's`) | PLIP Final UW,Trail UW(O&N) Oct'26 |
| PLIP - Oct'26_Figures Timeline Docex | PLIP_Associate (+ TL sheet) | PLIP Figs,timeline,Doc ex Oct'26 |
| PLIP - Oct'26_FLDD SLM HELOC BIDS | PLIP_Associate (+ PLIP_TL) | PLIP Bids,ALS,FLDD,SLM Oct'26 |
| PLIP C&R,Mod Ful,TPT Oct'26 | already the full template | PLIP C&R,Mod Ful,TPT Oct'26 |
| PLIP Data for INSU MODD CR-Oct-26 | Associates (+ `TL"S`) | PLIP Insu,Modd,Control reports Oct'26 |
| PLIP- Oct'26 -Claims | already the full template | PLIP Claims Oct'26 |
| PLIP QM data Oct'26 | Associates (+ `TL's`) | PLIP QM Oct'26 |
| *(all ten outputs)* | | **Consolidated PLIP Oct'26** |

### 5.2 Column mapping, Input → Output `Associates` sheet
The input files do **not** share a format (different column names, different order). The output template is the same everywhere:

| Output column | Comes from input column(s) (varies by file) |
|---|---|
| Emp Id (C) | `Emp Id` / `Emp ID` / `EMP ID` / `Employee Code` |
| Employee name (D), Process/Sub Process (E) | same-named columns |
| Manager (B) | `TL` / `Supervisor` / `Team Lead` / `Appraiser Name` (varies); output stores one manager name |
| Actual Utilization (F) | `Actual Utilization` (with/without %) |
| Quality % (I) | `Quality%` / `Quality` |
| Leaves availed (P) | `Leaves availed(Associate)` / `Total Leaves` / planned + unplanned (Insu) / `AL` (Retention) |
| Unplanned instances (U) | `UPL` / `Unplanned Leaves` / `Leaves(UL)` / `Unplanned Leave` / free-text Comments (Final UW) |
| Working days (O) | `No of working Days` where present; otherwise typed 21 |
| TAT % (M) | Only Retention has `INDIVIDUAL SLA/TAT` (mostly blank); output = 1 (100%) for everyone |
| Service credits (S) | *No input column anywhere*: output = 0 for everyone |
| Everything else | **formulas** inside the output template |

Verified with Python: Emp Id match, utilization, quality and leaves between input and output for each file (see `analysis/<process>/datacompy.txt` and `logic.txt`).

---

## 6. Everything that is transformed (catalogue)

I group changes into: **A** = pure copy, **B** = manual edit of data, **C** = formula calculation, **D** = roll-up.

| # | Type | What happens | Evidence |
|---|---|---|---|
| T1 | A | Emp Id, name, process, utilization copied unchanged | datacompy: 0 utilization differences in 8 of 10 files; Figs and Bids differ only through T6 |
| T2 | A | Quality copied unchanged where it exists | 0 differences except CQM (3) and Bids (16) via T5 |
| T3 | B | **TAT = 100% and service credits = 0 for everyone.** Only the Retention input has a TAT column, and it is blank for 77 of 96 rows; the output fills those with 1. No input has service credits. So these two metrics (0.20 of the 1.00 total) are full marks for all 365 associates | Output: no TAT below 1 and no credit above 0 in any workbook |
| T4 | B | **Working days = 21** typed for everyone | 365 of 365 rows = 21 |
| T5 | B | **Quality "TBD" replaced or kept.** Retention: 19 stay TBD (paid 0). CQM: 3 TBD become numbers. Bids: first-row quality TBD in 16 of 25 people, output has a number whose source is not in the input | datacompy + `analysis/bids` |
| T6 | B | **Several input rows per person (Bids, Figs):** the file has one *combined* row ("Process A / Process B", with leaves) plus separate rows per sub-process. The output takes the **combined (first) row** for utilization and leaves. Where parts are given, utilization of parts adds up to the combined row in Bids (0.5432 + 0.0208 = 0.564) but **not** always in Figs (0.0858 + 0.7469 = 0.8327 vs 0.741) | 0 utilization differences against the first row in both files |
| T7 | B | **Leave counts reduced using free-text comments.** Final UW: 9 people (e.g. "1 is Unplanned out of 3": leaves 3 → 2 and unplanned = 1; "3 are Unplanned": leaves 3 → 0 and unplanned = 3). Retention: 2 people, no comment (1158377: 2 → 0, UPL 2; 1184876: 2 → 1, UPL 1) | Compared input vs output |
| T8 | B | **Retention: "unplanned instances = 1" for 17 people whose input UPL = 0** and who have no comment. Source unknown | `analysis/retention` |
| T9 | B | Rows dropped: 2 Retention input rows (1058250, 1100628) are *Team Leads* sitting in the associates sheet; they appear on the output TLs sheet | datacompy |
| T10 | C | Points for each metric, eligibility, total score, weightage, payment (formulas, see §3–4) | **Python replica = Excel for all 365 associates, 0 mismatches** |
| T11 | C | Summary sheet: pool = revenue × 80 × 0.85%, split 85/15 | formulas read in Retention |
| T12 | D | **Consolidated = values only** (0 formulas), the ten output sheets stacked: 365 associates, 11 TLs; the per-person weightage and payment are copied, **not** re-derived | Consolidated file |
| T13 | – | Not transformed at all: the rule table lives in the output; no input has any rule | – |

**How to read this:** T1–T2 are safe copies; T3, T4, T5–T9 are manual decisions with no audit trail; T10–T11 are deterministic and fully verified; T12 is a copy.

---

## 7. Column dictionary

### 7.1 Output `Associates` sheet (header on row 13, people from row 14)

| Col | Name | Type | Meaning | Where it comes from |
|---|---|---|---|---|
| A | BU | text | Business unit (mostly blank; "US BANK" in Claims) | typed |
| B | Manager | text | Who the person reports to | typed |
| C | Emp Id | number | Employee number (key) | input |
| D | Employee name | text | | input |
| E | Process/Sub Process | text | Team / work stream | input |
| F | Actual Utilization | number | Productive time share (1.00 = 100%) | input |
| G | Score | formula | Utilization points (0–0.15) | formula |
| H | Total Units Audited | number | Count audited for quality | always empty |
| I | Quality % | number | Audit accuracy | input (or TBD) |
| J | Score | formula | Quality points (0 or 0.55) | formula |
| K | Units Processed | number | Work volume | always empty |
| L | Units within SLA | number | On-time volume | always empty |
| M | TAT % | number | On-time share | typed = 1 |
| N | Score | formula | TAT points (0 or 0.05) | formula |
| O | Working days in the month | number | 21 | typed |
| P | Leaves availed | number | Days off (halves allowed) | input, sometimes edited |
| Q | Attendance % | formula | 1 − leaves ÷ working days | formula |
| R | Score | formula | Leave points (0–0.10) | formula |
| S | Service credits (#) | number | Penalties | typed = 0 |
| T | Score | formula | Credit points (0 or 0.15) | formula |
| U | Unplanned instances | number | Unplanned leave count | input / comments |
| V | Eligible | formula | "Yes" if U ≤ 0 else "No" | formula |
| W | Total Score | formula | Sum of points, 0 if not eligible or below 0.95 | formula |
| X | Weightage | formula | Slab share (0–1) | formula |
| Y | Payment Amt | formula | Rupees | formula |

Right-hand helper area (not people): `AB2` pool (= `Summary!D10`), `AB3` cap (6,000), `AD:AK` slab table, `AM:AO` quality table. Cells `E3:G8` are the rulebook.

### 7.2 Output `TLs` sheet
Same layout with TL metrics: Utilization (F/G), Quality (I/J), Attrition % (K/L), Team Attendance (M/N), # of days (O), Leaves (P), self attendance (Q/R), Unplanned instances (S/T/U), Service credit instances (V/W), Total (X), Weightage (Y), **Payout (Z)**; pool `AC2`, cap `AC3` = 10,000.

### 7.3 Other output sheets
| Sheet | Purpose |
|---|---|
| Summary | Revenue → pool → payout summary |
| Index | Old rating-based bonus table (ratings 1–5 → INR 0–7,500). Not referenced by the Associates formulas I read |
| Team Leader | A small manual TL scorecard (SLAs, attendance, QC%, trainings…): different from the `TLs` sheet |
| Definitions | Written rules, **out of date** (old weights) |
| Associates (2) | Old duplicate copy |
| Procedure / Instructions / Version control | Process notes |

### 7.4 Input column dictionaries
| Input | Columns |
|---|---|
| Retention Associates | Emp Id, Employee name, Process/Sub Process, TL, Actual Utilization %, Quality%, AL, UPL, Leaves availed (Associate), INDIVIDUAL SLA/TAT, Comments |
| Retention TLs | Manager, Emp Id (TL's), name, process, utilization, quality, Attrition %, leaves, Team Attendance (Leave %) |
| Bankruptcy | Emp ID, name, Supervisor, process, utilization, Quality %, Planned Leave, Unplanned Leaves, Total Leaves |
| CQM,IFR | Emp ID, name, Process, Actual Utilization, Quality (some TBD), Leaves availed, Unplanned Leaves, No. of Working days |
| Final UW | Emp Id, name, process, utilization, quality, Leaves availed, **Comments** |
| Bids / Figs | Appraiser Code/Name, Employee Code/Name, process, utilization, quality, leaves, UPL/MAT/ATTR, Comment |
| Insu/Modd | Emp Id, name, Supervisor, process, utilization, quality, No of working days, Leaves (planned), Leaves (UL) |
| QM | EMP ID, name, Team Lead, Sub Process, utilization, quality, leaves, Unplanned Leave, Employee Acknowledgment |
| TL sheets (all) | Manager, TL Emp Id, name, process, utilization, quality, Attrition %, Leaves availed |

---

## 8. Results and patterns ("trends")

There is **one month of data**, so there is no time trend. What follows is a cross-section: how people and processes compare in Oct'26. For a real trend you need previous months (see §10).

### 8.1 The funnel: why only 45% get paid (all 365 associates)
| Step | People still in |
|---|---|
| Everyone | 365 |
| Utilization ≥ 0.98 | 215 |
| + Quality ≥ 0.98 (or not TBD) | 199 |
| + Leaves ≤ 2 | 175 |
| + No unplanned leave | **164 = paid** |

First failing rule among the 201 not paid: utilization 115 · unplanned leave 39 · quality TBD/other 18 · too many leaves 16 · quality below 0.98 13.

### 8.2 By process
| Process | People | Median utilization | Share with util ≥ 0.98 | Share with quality ≥ 0.98 | Avg leaves | Paid |
|---|---|---|---|---|---|---|
| Retention | 94 | 1.47 | 60% | 68% (19 TBD) | 1.10 | 29 |
| Bankruptcy | 24 | 1.05 | 83% | 100% | 1.52 | 20 |
| CQM/CSR/IFR | 24 | 1.01 | 54% | 100% | 1.83 | 12 |
| Final UW | 34 | 0.45 | **12%** | 91% | 0.90 | **4** |
| Figs | 36 | 1.12 | 67% | 89% | 1.72 | 15 |
| Bids | 25 | 0.83 | 28% | 84% | 0.86 | 7 |
| C&R | 30 | 1.00 | 63% | 97% | 1.52 | 17 |
| Insu/Modd | 22 | 0.55 | 32% | 100% | 1.11 | 7 |
| Claims | 24 | 1.12 | 71% | 100% | 0.94 | 16 |
| QM | 52 | 1.15 | 92% | 92% | 1.89 | 37 |

### 8.3 Patterns a newbie should notice
1. **Utilization is the main gatekeeper.** 131 people (36%) are under 0.98. In Final UW the median is 0.45, which means that team's work probably isn't measured the same way as the others (or the team is under-loaded); look into this before anyone is blamed.
2. **TAT and service credits never separate anyone** (everyone has full marks, see T3), so they do not affect who is paid: 0.20 of the 1.00 score is a gift.
3. **Quality is almost flat** (median 1.00 in 8 of 10 processes). Because quality is 0.55 of the score and is pass/fail at 0.98, quality only matters for the few under 0.98.
4. **Leaves decide the slab.** Among paid people the scores cluster at three values: **0.97 (66 people) = 2 leaves, 0.985 (34 people) = 1 leave, 1.00 (55 people) = zero leaves**, because everything else is full marks. Utilization 0.98–1.0 and half-day leaves cause the few other values (0.9687, 0.9775, 0.9848, 0.9989, 0.9996).
5. **Payments are "stair steps", not smooth.** Min paid 894, median 1,984, max 6,000 (average ≈ 2,386); many people in one process get *exactly* the same rupees.
6. **Pay per head depends on how many qualify, not just on the person.** A person with a perfect 1.00 earns INR 2,145 in Bankruptcy (24 people, small pool) but INR 4,457 in Retention (94 people, bigger pool); only 4 qualify in Final UW so the cap (6,000) applies and money is left unspent.
7. **Team Leads receive about 20% of their pool.** Only 2 of the 11 TLs in the Consolidated file are paid (Retention and QM); the others fail the gate, typically on team utilization, attrition above 4%, or leaves.
8. **Half-day leaves occur** (21 people have x.5 leaves) and are handled correctly by the formulas.

### 8.4 Sensitivity (why one input matters so much)
- Adding 19 Retention quality scores that pass 0.98 would put up to 19 more people into the pool and **cut everyone else's pay in that file** (pool fixed).
- Removing the 17 unexplained Retention "unplanned = 1" flags would make many of those people eligible and again shrink everyone's slice.
- A "what-if" model (change the gate, thresholds, TBD values, flags) can quantify both; not built yet.

---

## 9. Data-quality audit

Severity: **High** = can change who is paid; **Medium** = can mislead or break later; **Low** = tidiness.

| # | Sev | Finding | Why it matters |
|---|---|---|---|
| 1 | High | Retention: 17 people have unplanned instances = 1 in the output with UPL = 0 and no comment in the input (19 vs 2) | Directly zeroes bonuses; no trail |
| 2 | High | Retention: 19 quality values are TBD → paid 0; when filled, all payouts in that file change | Payout is not final |
| 3 | High | TAT (0.05) and service credits (0.15) are full marks for everyone; no input supports them (only Retention has a TAT column, mostly blank) | 20% of the score isn't measured |
| 4 | High | Bids: 16 of 25 people have quality TBD in the input but a number in the output; source unknown. CQM: 3 more | Numbers appear from nowhere |
| 5 | High | Leave counts are rewritten from free text ("1 is Unplanned out of 3") in Final UW (9 people) | Unplanned = disqualifier; text parsing by hand |
| 6 | Medium | Revenue, the INR 80 rate and 0.85% are typed in on each Summary sheet | Nothing links the pool to finance data |
| 7 | Medium | Consolidated is pasted values, not formulas: it can silently disagree with the process files (it currently matches: 365 people, INR 391,357) | Needs a check each month |
| 8 | Medium | Claims has no TL row, so INR 6,080 TL pool is unallocated | Possible omission |
| 9 | Medium | 10 input files have 10 different layouts and column names | Manual mapping each month |
| 10 | Medium | Service credits have no source column and TAT has almost none; four columns (units audited, units processed, units within SLA, employee acknowledgment) are always empty | Dead structure |
| 11 | Medium | Weights/thresholds are repeated inside each workbook (could drift between files); today they are identical in all 10 | Silent inconsistency risk |
| 12 | Low | `Definitions` sheet shows old weights (0.45/0.40) vs live 0.15/0.55 | Misleads readers |
| 13 | Low | `Associates (2)` duplicate sheet, `Index` sheet appears unused, ~3,000 formula rows each on mostly empty rows (113,800 formula cells per workbook) | File bloat; slows tools (linexcel timed out) |
| 14 | Low | Input name inconsistencies ("Emp Id", "Emp ID", "Employee Code") and typos in output file names ("Trail UW") | Join errors |
| 15 | Low | 2 Retention input rows are Team Leads placed in the associates sheet | Row counts don't match 96 vs 94 |

**Passed checks (good news):** every output Emp Id exists in its input; no duplicate Emp Ids; formulas reproduce exactly; Consolidated equals the sum of the ten files; payout never exceeds the pool; payout ≈ 0.72% of revenue, well under the 2% review trigger.

---

## 10. What a senior data engineer would do

### 10.1 First, understand and freeze the truth
1. **Document the rules once** in a single versioned file (thresholds, weights, slabs, cap, gate, % of revenue, 85/15 split). Today they are copied into ten workbooks.
2. **Write the logic in code** (`scripts/plip_all_checks.py` is the first draft), and prove it equals the Excel for every row. (Done: 0 mismatches.)
3. **Treat Excel as a report**, not the system of record.

### 10.2 Build a small pipeline
```
raw inputs (as received, never edited)      -> data/input/YYYY-MM/
    │ parse + standardize column names, ids, types
    ▼
staging tables (one tidy table: month, process, emp_id, utilization, quality, leaves, unplanned, ...)
    │ validation checks (below)
    ▼
scored table (points, total, weightage, payout)
    │
    ├── payroll file (Consolidated)      generated, not pasted
    └── dashboards / reports
```
Data model (tidy, one row per person per month): `month, process, emp_id, name, manager, utilization, quality, quality_status, leaves, unplanned, working_days, tat, service_credits, source_file, source_row`. Keep **manual overrides in their own table** (`emp_id, month, field, old, new, reason, approved_by`) so every edited number (T3–T8) has a recorded reason.

### 10.3 Automated checks to run every month
| Check | Example |
|---|---|
| Keys | no duplicate Emp Id per month; every input person is in the output or listed as excluded |
| Ranges | utilization 0–2, quality 0–1, leaves ≥ 0 and ≤ working days |
| Completeness | no TBD / blank quality at payout time (or fail the run) |
| Consistency | `UPL ≤ leaves`; unplanned flag has an input source |
| Reconciliation | Σ payments ≤ pool; Consolidated total = Σ process totals; payout % of revenue ≤ 2% |
| Drift | rules (weights, thresholds) equal the approved version |
| Python = Excel | re-score and compare, as done here |

### 10.4 Trends and analysis once there are several months
- Month-on-month paid %, average payout, unspent money, per process.
- Utilization and quality distributions per team (box plots), to spot teams measured differently (e.g. Final UW).
- Cohort view: the same person's score across months; who is always 1 leave short of the gate.
- Sensitivity of payouts to the gate, leave rule and pool size (what-if).
- "Cliff" analysis: how many people sit just under a threshold (utilization 0.97, quality 0.979) to judge whether the rule is fair.

### 10.5 Controls
- Maker/checker approval for any manual override.
- Lock the workbook after approval; keep a hash of each approved file.
- Revenue and FX rate pulled from the finance source with a timestamp.
- A one-page summary generated from the pipeline instead of the Summary sheet.

### 10.6 Questions to take to the process owner (in order of impact)
1. Where does Retention's "unplanned = 1" for 17 people come from?
2. When will the 19 Retention quality values arrive; and where do Bids and CQM quality numbers come from when the input says TBD?
3. Is it intended that TAT and service credits are full marks for everyone?
4. Why is Final UW utilization so low (median 0.45), and is that comparable to other teams?
5. Why does Claims have no Team Lead row?
6. Which sheets (`Index`, `Associates (2)`, `Team Leader`, `Definitions`) can be deleted or updated?

---

## 11. Limits of this analysis
- One month only; no trends over time were possible.
- TL logic was read in the Retention workbook and TL payouts were taken from stored values; I did not re-implement TL scoring for all processes.
- Input vs output was compared on utilization, quality and leaves (and unplanned leaves for the five files with a clear column); TL sheets, names and managers were not compared.
- `Summary`, revenue and per-process revenue come from the workbooks and the explanation file you gave me, not from finance sources.
- linexcel could not open the workbooks and graphedexcel produced statistics only; the formula conclusions rest on reading the formulas directly and on the Python replica.
- The "trend" and "sensitivity" statements in §8 are descriptive; the what-if model that would quantify them is not built.
