# REASONS.md — Why Route B is Recommended

Working notes supporting the **Results and Discussion** section of the report.
All figures refer to `Excel_Final_Product/OPTIMA_Decision_Model.xlsx`
(base weights: Resource efficiency 30% · Passenger demand 25% ·
Accessibility 25% · Operating cost 20%).

---

## 1. The question these notes answer

> *"Route A is the shortest and cheapest — why isn't it recommended?
> Route C is the balanced option — why not C?"*

This is the central question a reader of the model will ask, and it must be
answerable from the calculations alone.

---

## 2. Short answer

The Weighted Sum Model does not score informal properties such as "short" or
"balanced" — it scores only the four stated criteria. Route **B** is the best
alternative because it **wins three of the four criteria outright** (resource
efficiency, passenger demand, and accessibility) and sacrifices only
operating cost, which carries the smallest weight (20%).

---

## 3. The scorecard

Normalised scores from the `Scores` sheet and weighted totals from `Results`:

| Criterion (weight) | Route A | Route B | Route C |
|---|:---:|:---:|:---:|
| Resource efficiency (30%) | 71.3 | **100** | 0 |
| Passenger demand (25%) | 0 | **100** | 46.7 |
| Accessibility / coverage (25%) | 0 | **100** | 46.7 |
| Operating cost (20%) | **100** | 0 | 45.5 |
| **Weighted total** | **41.43** | **80.00** | **32.42** |
| **Rank** | 2 | **1 — recommended** | 3 |

Under min–max normalisation the best alternative on a criterion scores 100 and
the worst scores 0; scores are direction-adjusted so that 100 always means
"best" (cost criteria are inverted).

---

## 4. Why the shortest route (A) is not the most efficient

Resource efficiency is measured as **fuel consumed per passenger**, not total
fuel consumed:

| | Route A | Route B |
|---|:---:|:---:|
| Fuel per day | 35.35 L | 86.51 L |
| Daily passengers | 900 | 2,250 |
| **Fuel per passenger** | 0.0393 L | **0.0384 L** |

Route B burns more fuel in total but moves more passengers **per litre**.
Route A is short precisely because it serves very little: its fixed fuel use
is spread across fewer passengers, so its per-passenger efficiency is worse
than B's. This is the trade-off the assignment itself anticipates — *"a
shorter route might consume less fuel but serve fewer people."*

Route A's only outright win is operating cost (RM 304/day vs B's RM 599/day).
With cost weighted at 20% and the three "serve people" criteria at 80% total,
A's cheapness cannot compensate for scoring 0 on demand and accessibility —
the very gaps (first/last-mile coverage) the project exists to address.

---

## 5. Why the balanced route (C) loses

A Weighted Sum Model rewards **excellence on weighted criteria, not
moderation**. Route C is never the best alternative on any criterion:

- efficiency: 0 (worst — its stop-dense, mid-length profile yields the highest
  fuel per passenger, 0.0413 L);
- demand and accessibility: 46.7 (middle);
- cost: 45.5 (middle).

Three middling scores accumulate to 32.42 — less than Route A, which, despite
two zeros, wins cost outright (100) and places second on efficiency (71.3).
A "jack of all trades, master of none" can therefore lose to a specialist.

Note also that **"balance" is not a criterion in the model.** It is a
description, not a measurement. If the group wishes balance to influence the
decision, it must be operationalised as an explicit criterion (for example,
low variance between criterion scores) rather than assumed.

---

## 6. Limitations to state honestly in the report

1. **Demand and accessibility are correlated.** Both derive from the same
   driver (stops → catchment population → passengers), so coverage influence
   is counted twice. This favours Route B, which leads on both.
2. **"Balance" is not operationalised**, as noted above.
3. **Route characteristics are benchmark-anchored estimates** for proposed
   (non-existing) services, built from observed feeder routes — see the
   `Assumptions` sheet for types and sources.

---

## 7. Sensitivity — is the recommendation fragile?

From the `What_If` sheet, three weight profiles were tested against the same
normalised scores:

| Weight profile | First | Runner-up |
|---|:---:|:---:|
| Base (30/25/25/20) | **Route B** (80.00) | Route A (41.43) |
| Cost-priority (25/20/20/35) | **Route B** (65.00) | Route A (52.86) |
| Accessibility-priority (25/25/35/15) | **Route B** (85.00) | Route C (34.82) |

**Route B ranks first under every tested profile** — the recommendation is not
an artefact of the chosen weights. What *does* change is the runner-up: A and
C swap second place depending on priorities, which shows the ordering below
first place is genuinely weight-dependent.

---

## 8. One-sentence answers (for the presentation)

- **"Why not the shortest route?"** — Shortness enters the model only as
  operating cost (20% of the weight), and Route A's efficiency per passenger
  is worse than B's because it serves too few passengers to spread its fuel
  across.
- **"Why not the balanced route?"** — WSM scores criteria, not vibes: Route C
  is never best on any criterion, so three middle scores accumulate less than
  B's three wins.
