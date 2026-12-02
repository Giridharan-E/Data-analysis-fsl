# PLIP Oct'26 — explained simply

Source: "PLIP Oct-26 explained terms, rules and results.xlsx" (Summary, Scoring rules, Payout slabs, Glossary, Findings sheets), rewritten in plain words.

---

## 1. The big picture

**PLIP = Pay for Performance**, a monthly bonus. Each employee gets a score out of 1.00. Score too low → no bonus. Score high enough → a share of a fixed pot of money.

```
Input files  ->  score each person  ->  check the gate (0.95)  ->  pick a slab  ->  share the pot  ->  Output files
(raw numbers)                                                                      (score + rupees per person)
```

- **Input files** = raw report cards (utilization, quality, leaves), one file per team.
- **Output files** = the same people after the rules are applied: a score and a rupee amount each.
- **Emp Id** (employee number) links an Input row to its Output row.

---

## 2. Where the money comes from (the pot)

- Each team's pot = **0.85% of the revenue** the team earned (revenue is in USD, converted at **INR 80 per USD**).
- The pot is split **85% for Associates, 15% for Team Leads**.

Example, Retention: revenue USD 169,371 → associate pot INR 97,896, Team Lead pot INR 17,276.

---

## 3. How a person's score is built (Associates)

You earn points per metric. A perfect person scores **1.00**.

| Metric | What it means | Need to reach | Max points | Plain rule |
|---|---|---|---|---|
| Utilization | share of working time spent on productive work | 0.98 | 0.15 | Below 0.98 = 0 points (and then the 0.95 gate can't be reached) |
| Quality | how accurate the checked work was | 0.98 | **0.55** | Below 0.98 = 0; 0.98 or more = 0.55 |
| TAT (turnaround) | work finished on time | 1.00 | 0.05 | Needs 100% on time |
| Leave count | days of leave taken | max 2 | 0.10 | 0 leaves = 0.10, 1 = 0.085, 2 = 0.07, 3+ = 0 |
| Service credits | penalties (e.g. compensating a customer) | 0 | 0.15 | Any credit = 0 points |
| Unplanned leaves | sudden leave | 0 | none | **Any unplanned leave sets the whole score to 0** |

Quality is more than half the score, so it matters most.

### The gate
You need a total of **at least 0.95**, otherwise you get **nothing**. Because points are all-or-nothing, one slip is usually fatal:
- 3 or more leaves, or
- one unplanned leave, or
- utilization under 0.98, or
- any service credit.

---

## 4. From score to rupees

Once past the gate, your score falls into a **slab** (a band). Higher band = bigger share of the INR 6,000 maximum.

| Total score | Slab amount (INR) | Share of the max |
|---|---|---|
| 0.95 – 0.9699 | 2,000 | 33% |
| 0.97 – 0.9899 | 3,500 | 58% |
| 0.99 – 0.9999 | 5,500 | 92% |
| exactly 1.00 | 6,000 | 100% |

Then the pot is **shared in proportion to each person's weightage** (their share after the slab), and nobody can get more than the INR 6,000 cap.

- Few qualifiers → everyone hits the cap → **money is left over** (Final UW: only 4 people qualified, INR 15,307 unspent).
- Many qualifiers → the pot is split thinner.

---

## 5. Results at a glance

| Process | Associates | Paid (>0) | Pool (INR) | Paid (INR) | Unspent (INR) |
|---|---|---|---|---|---|
| Retention | 94 | 29 | 97,896 | 97,896 | 0 |
| QM | 52 | 37 | 62,763 | 62,763 | 0 |
| Figs, timeline, Doc ex | 36 | 15 | 43,198 | 43,198 | 0 |
| Claims | 24 | n/a | 34,455 | 34,455 | 0 |
| Final UW, Trial UW | 34 | 4 | 33,062 | 17,755 | **15,307** |
| C&R, Mod Ful, TPT | 30 | n/a | 32,515 | 32,515 | 0 |
| Bids, ALS, FLDD, SLM | 25 | 7 | 29,432 | 29,432 | 0 |
| CQM, CSR, IFR | 24 | 12 | 27,186 | 27,186 | 0 |
| Bankruptcy | 24 | 20 | 24,813 | 24,813 | 0 |
| Insu, Modd, Control | 22 | 7 | 21,344 | 21,344 | 0 |
| **Total** | **365** | **131 (of the 8 files counted)** | **406,664** | **391,357** | **15,307** |

- Team Leads: pool **INR 71,765**, only **INR 14,550** paid; **INR 57,215** unspent.
- The **Consolidated** file (365 associates, INR 391,357) equals the sum of the ten process files, so the roll-up is consistent.
- "Paid (>0)" is only counted for 8 of the 10 files; Claims and C&R inputs are already full templates.

---

## 6. Glossary (one line each)

| Term | Meaning |
|---|---|
| Associate | A regular team member |
| TL (Team Lead) | A supervisor, scored on the team's results, shares a smaller part of the pot |
| Utilization | Share of working time spent productively (1.00 = 100%) |
| Quality % | Accuracy when checked (0.98 = 98% correct) |
| TAT | Turnaround time: was work done by the deadline (1.00 = all on time) |
| Service credits | Penalties; the target is zero |
| Planned / unplanned leave | Booked in advance vs sudden; any unplanned leave cancels the bonus |
| Pool / budget | Fixed bonus money for a team |
| Gate | Minimum score needed to get anything (0.95) |
| Slab | A score band that maps to a bonus amount |
| Weightage | Share earned after the slab; the pool is divided by it |
| Hard-coded | A typed-in number that never updates itself (revenue, INR 80 rate) |
| Formula | A spreadsheet cell that calculates from other cells |
| Consolidated PLIP | The Output file stacking all ten processes |

---

## 7. What to watch out for (findings)

**How inputs change on the way to outputs**
1. **Matching is clean:** every associate in an Input appears in its Output, no duplicates. (Two Retention Input rows are Team Leads, who are on the TLs sheet.)
2. **Metrics are copied, not recalculated** (checked in 8 files).
3. **Several rows per person (Bids, Figs):** utilization is *added*, quality is *averaged*. Example: utilization 0.4955 + 0.0208 = 0.5163; quality of 0.9655 and 1 gives 0.98275. This is a manual step that changes the numbers someone is scored on.
4. **Leaves edited from comments:** 9 of 34 Final UW and 2 Retention leave counts were lowered using free text like "1 out of 4 is unplanned". Because unplanned leave kills the bonus, this free-text step matters.
5. **Claims and C&R:** their Inputs are already the full template, not raw data, so there's nothing raw to check against. 37 cells differ in the first 60 rows compared, including Payment Amt (0 in the Input).

**Risks and oddities**
6. **19 of 94 Retention associates have quality "TBD"** → score 0, paid nothing. When their quality arrives, everyone else's share in that file **falls**, because the pot is fixed.
7. **Few people are paid:** 131 of 311 associates in the 8 files. Another 50 had utilization of 0.95+ and still got nothing. High utilization alone doesn't earn a bonus.
8. **Unspent money:** about INR 72,500 of the INR 478,428 total pool (mostly Team Lead money plus Final UW).
9. **Claims has no Team Lead row**, so its INR 6,080 TL pool is unallocated. Check whether a TL was left out.
10. **Stale documentation:** the Definitions sheet shows old weights (utilization 0.45, quality 0.40); the live sheets use 0.15 and 0.55. A duplicate sheet "Associates (2)" is in every file.
11. **Hard-coded values:** revenue per process and the INR 80 rate are typed in; all metrics are pasted values, so nothing traces back to transactions.
12. **The 2% rule:** the Procedure sheet asks for a reason if payout exceeds 2% of revenue. Actual payout is about 0.72% (0.39% in Final UW), so the rule is easily met.

---

## 8. Cheat sheet: "why didn't this person get paid?"

Check in order:
1. Any **unplanned leave**? → 0
2. **Utilization** under 0.98? → 0 for that part, so the total can't reach 0.95
3. **Quality** under 0.98 (or "TBD")? → loses 0.55, so no bonus
4. **3+ leaves**? → loses the leave points
5. Any **service credit**? → loses 0.15
6. **TAT** under 100%? → loses 0.05

With a gate of 0.95, losing even 0.05 leaves exactly 0.95, so there is almost no room for error.
