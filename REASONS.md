# REASONS.md — Excel Decision Model: Explanation, Results and Q&A

Working notes supporting the **Results and Discussion** section, the presentation
and the Q&A for the Excel decision model.

All figures refer to:

`2_ProjectRequirements/Excel_Final_Product/OPTIMA_Decision_Model.xlsx`

Base weights: **Resource efficiency 30% · Passenger demand 25% · Accessibility 25% · Operating cost 20%**.

---

## 1. What the model does

The workbook is a **Weighted Sum Model (WSM)** that compares three proposed
feeder-bus route alternatives (**A — Short**, **B — Long**, **C — Balanced**) for the
**Kwasa Damansara MRT interchange** (Kajang line KG04 / Putrajaya line PY01), which
has no MRT feeder route and no Rapid KL bus stop within 500 m (nearest stop 590 m).

The model:

1. Takes route characteristics and documented assumptions as editable inputs.
2. Derives route metrics with formulas (population served, daily passengers, fuel,
   operating cost, fuel per passenger, cost per passenger).
3. Normalises four criteria to **0–100 scores**, with scoring direction applied so
   that **100 always means "best"** (cost criteria are inverted).
4. Multiplies each score by its editable weight, sums to a total out of 100, ranks
   the three routes and recommends the highest-scoring route.
5. Re-runs the ranking under alternative weight profiles (**What_If**) and compares
   resource-efficiency indicators against an **existing-feeder baseline** (**SDG_12_2**).

The model is intentionally simple: live formulas only, no macros, no charts, classic
Excel functions (`IF`, `MAX`, `MIN`, `SUM`, `SUMPRODUCT`, `INDEX`, `MATCH`, `LARGE`,
`COUNTIF`, `ROUND`, `TEXT`). **Blue font = editable input; black font = formula
(do not overwrite).** Only blue cells should be edited.

---

## 2. Workbook map — what each sheet does

| Sheet | Purpose | Key content |
|---|---|---|
| `Overview` | Purpose, method, sheet guide, rubric coverage, provenance and limitations | Documentation only |
| `Inputs` | Study context and proposed route characteristics | Editable: distance, stops, trips/day for A/B/C |
| `Assumptions` | Every parameter with unit, data type and source | Editable: fuel efficiency, diesel price, catchment area, density, generation rate, driver/maintenance costs |
| `Route_Alternatives` | Template-aligned route metrics, all derived by formula | Population served, daily passengers, daily fuel, operating cost, fuel per passenger, cost per passenger |
| `Decision_Model_Template` | Four criteria, weights, scoring direction, measure, justification | Editable weights (30/25/25/20) with total = 100% check |
| `Scores` | Direction-aware min–max scores (0–100) plus raw measures | Resource efficiency, passenger demand, accessibility, operating cost |
| `Results` | Weighted contributions, total score, rank, recommendation and interpretation | Recommended route, score, runner-up, margin, written comparison |
| `What_If` | Three weight profiles tested on the same scores | Base, Cost-priority, Accessibility-priority; winner, runner-up, robustness check |
| `SDG_12_2` | Resource-efficiency indicators vs existing-feeder baseline | Fuel/passenger, vehicle-km per 1,000 people served, cost/passenger, coverage retained; trade-offs and limitations |
| `Data_Preparation` | Sources, processing steps, processed outputs and baseline derivation | Raw datasets, filters, row counts, median baseline method |

The builder script `build_excel.py` in the same folder regenerates the workbook
(requires Python with `openpyxl`).

---

## 3. Inputs, assumptions and data

### 3.1 Route alternatives (proposed services; synthetic profiles)

| Route | Description | Distance (km) | Bus stops | Trips/day | Design basis | Data type |
|---|---|:---:|:---:|:---:|---|---|
| **A (Short)** | Direct link from the nearest residential section to the station | 4.0 | 10 | 38 | Anchored to existing feeder T808 (3.93 km, 10 stops, 38 trips/day); rounded | Synthetic — benchmark-anchored |
| **B (Long)** | Extended route through additional township sections | 12.0 | 25 | 31 | Anchored to existing feeder T811 (11.82 km, 25 stops, 31 trips/day); rounded | Synthetic — benchmark-anchored |
| **C (Balanced)** | Serves core sections with a partial loop | 8.0 | 17 | 34 | Documented midpoint of A and B | Synthetic — design choice |

All three routes are **proposed (non-existing)** services. Their characteristics are
benchmark-anchored synthetic profiles, not measured performance of existing routes.

### 3.2 Model assumptions

| Parameter | Value | Unit | Type | Source / basis |
|---|---:|:---:|---|---|
| Fuel efficiency | 4.3 | km/L | Published benchmark | IRDA (2022), *Decarbonized Transportation in Malaysia* — Transit Link Johor Bahru fleet benchmark |
| Diesel price, 2026 mean | 4.477 | RM/litre | Collected data | data.gov.my `fuelprice.csv`; mean of 51 weekly `level` observations in 2026 |
| Catchment area per stop | 0.50 | km² | Documented assumption | 400 m walking radius: π × 0.4² ≈ 0.50 km² |
| Residential density in catchment | 4,000 | persons/km² | Documented assumption | Order-of-magnitude suburban township density |
| Population served per stop | 2,000 | persons | Derived | 0.50 km² × 4,000 persons/km² |
| Passenger generation rate | 4.5% | share of catchment/day | Documented assumption | Daily passengers as a share of catchment population |
| Driver cost | 100 | RM/vehicle-day | Documented assumption | Simplified daily cost per operating vehicle |
| Vehicles per route | 1 | vehicle | Documented assumption | Simplification: one vehicle per route |
| Maintenance cost | 0.30 | RM/vehicle-km | Documented assumption | Per-km maintenance allowance |

### 3.3 Why Kwasa Damansara and which data were used

- **Gap evidence (`station_gap.csv`)**: Kwasa Damansara has **0 feeder routes** and
  **0 Rapid KL bus stops within 500 m** (nearest stop 590 m) — one of **13 first/last-mile
  gap stations** among 147 MRT/LRT stations analysed.
- **Population context (`population_target.csv`)**: Petaling district 2026 population is
  **2,382.0 thousand** (DOSM). District-level data only; zone-level catchment
  demographics are not available in the datasets and were not fabricated.
- **Existing feeder benchmark (`feeder_benchmark.csv`)**: 91 existing MRT feeder routes
  (3.93–34.96 km, 7–85 stops, 18–70 trips/day). Route A is anchored to T808 and
  Route B to T811; the median of these 91 routes is the SDG baseline.
- **Fuel prices (`fuel_price_levels.csv`)**: 492 weekly diesel `level` observations
  (2017–2026); 2026 mean RM 4.477/L (n = 51).
- **Ridership (`ridership_summary.csv`)**: annual mean daily ridership for the MRT
  Kajang and Putrajaya lines (context; blank cells skipped, never treated as zero).

### 3.4 Worked example — Route A

| Step | Formula | Route A value |
|---|---|:---:|
| Population served | stops × 2,000 | 10 × 2,000 = **20,000** |
| Daily passengers | population × 0.045 | 20,000 × 0.045 = **900** |
| Vehicle-km/day | distance × trips/day | 4.0 × 38 = **152 km** |
| Daily fuel | vehicle-km ÷ 4.3 | 152 ÷ 4.3 = **35.35 L** |
| Fuel cost | fuel × RM 4.477 | RM **158.26** |
| Driver cost | 1 vehicle × RM 100 | RM **100.00** |
| Maintenance | 152 km × RM 0.30 | RM **45.60** |
| Operating cost | fuel + driver + maintenance | RM **303.86** |
| Fuel per passenger | fuel ÷ daily passengers | 35.35 ÷ 900 = **0.0393 L** |
| Cost per passenger | operating cost ÷ daily passengers | 303.86 ÷ 900 = **RM 0.338** |

Results for all three routes (from `Route_Alternatives`):

| Metric | Route A | Route B | Route C |
|---|:---:|:---:|:---:|
| Distance (km) | 4.0 | 12.0 | 8.0 |
| Bus stops | 10 | 25 | 17 |
| Trips/day | 38 | 31 | 34 |
| Population served | 20,000 | 50,000 | 34,000 |
| Estimated daily passengers | 900 | 2,250 | 1,530 |
| Daily fuel (L) | 35.35 | 86.51 | 63.26 |
| Operating cost (RM/day) | 303.86 | 598.91 | 464.80 |
| Fuel per passenger (L) | 0.0393 | **0.0384** | 0.0413 |
| Cost per passenger (RM) | 0.338 | **0.266** | 0.304 |

---

## 4. Scoring method (min–max, direction-aware)

Each criterion is min–max normalised across the three alternatives:

- **Higher is better:** `(x − min) ÷ (max − min) × 100`
- **Lower is better (cost criteria, inverted):** `(max − x) ÷ (max − min) × 100`
- If max = min, the score is 100 (guarded in the formula).
- **100 = best** on the criterion; **0 = worst**. Scores are relative to the three
  alternatives in the model.

| Criterion | Weight | Direction | Measure used |
|---|:---:|---|---|
| Resource efficiency | 30% | Lower is better | Fuel per passenger (L) |
| Passenger demand | 25% | Higher is better | Daily passengers |
| Accessibility / service coverage | 25% | Higher is better | Population served |
| Operating cost | 20% | Lower is better | Operating cost (RM/day) |

Weighted total = Σ (weight × normalised score), maximum 100.

---

## 5. The scorecard

Normalised scores from `Scores`, weighted totals from `Results`:

| Criterion (weight) | Route A | Route B | Route C |
|---|:---:|:---:|:---:|
| Resource efficiency (30%) | 71.4 | **100** | 0 |
| Passenger demand (25%) | 0 | **100** | 46.7 |
| Accessibility / coverage (25%) | 0 | **100** | 46.7 |
| Operating cost (20%) | **100** | 0 | 45.5 |
| **Weighted total** | **41.43** | **80.00** | **32.42** |
| **Rank** | 2 | **1 — recommended** | 3 |

- **Recommended route: Route B**, weighted score **80.00**.
- **Runner-up: Route A**, score **41.43**; margin **38.57 points**.
- **Route C**: 32.42 (rank 3).

---

## 6. Why Route B wins

The Weighted Sum Model scores only the four stated criteria. Route **B** is the best
alternative because it **wins three of the four criteria outright** — resource
efficiency (100), passenger demand (100) and accessibility (100) — and sacrifices
only operating cost, which carries the smallest weight (20%).

### Why the shortest route (A) is not the most efficient

Resource efficiency is measured as **fuel consumed per passenger**, not total fuel:

| | Route A | Route B |
|---|:---:|:---:|
| Fuel per day | 35.35 L | 86.51 L |
| Daily passengers | 900 | 2,250 |
| **Fuel per passenger** | 0.0393 L | **0.0384 L** |

Route B burns more fuel in total but moves more passengers **per litre**. Route A is
short precisely because it serves very little: its fuel use is spread across fewer
passengers, so its per-passenger efficiency is worse than B's. This is the trade-off
the assignment anticipates — *"a shorter route might consume less fuel but serve
fewer people."*

Route A's only outright win is operating cost (RM 303.86/day vs B's RM 598.91/day).
With cost weighted at 20% and the three "serve people" criteria at 80% total, A's
cheapness cannot compensate for scoring 0 on demand and accessibility — the very
first/last-mile gaps the project exists to address.

### Why the balanced route (C) loses

A Weighted Sum Model rewards **excellence on weighted criteria, not moderation**.
Route C is never the best alternative on any criterion:

- efficiency: 0 (worst — 0.0413 L per passenger);
- demand and accessibility: 46.7 (middle);
- cost: 45.5 (middle).

Three middling scores accumulate to 32.42 — less than Route A, which, despite two
zeros, wins cost outright (100) and places second on efficiency (71.4). A "jack of all
trades, master of none" can therefore lose to a specialist.

Note also that **"balance" is not a criterion in the model.** It is a description, not a
measurement. If the group wants balance to influence the decision, it must be
operationalised as an explicit criterion (for example, low variance between criterion
scores) rather than assumed.

---

## 7. Scenario / what-if analysis

From `What_If`, three weight profiles were tested against the same normalised scores:

| Weight profile (RE / PD / AC / OC) | Route A | Route B | Route C | Winner | Runner-up |
|---|:---:|:---:|:---:|:---:|:---:|
| Base (30/25/25/20) | 41.43 | **80.00** | 32.42 | **Route B** | Route A |
| Cost-priority (25/20/20/35) | 52.86 | **65.00** | 34.58 | **Route B** | Route A |
| Accessibility-priority (25/25/35/15) | 32.86 | **85.00** | 34.82 | **Route B** | Route C |

**Route B ranks first under every tested profile** — the recommendation is not an
artefact of the chosen weights. What *does* change is the runner-up: A and C swap
second place depending on priorities, showing that the ordering below first place is
genuinely weight-dependent.

The `What_If` sheet has a live weight total check (must be 100% per profile) and a
robustness statement that updates automatically. Scenario weights in rows 6–7 are
editable (blue). Changing the base weights on `Decision_Model_Template` recalculates
`Scores → Results → What_If`.

---

## 8. SDG 12.2 evaluation and resource-efficiency indicators

SDG Target 12.2: *"By 2030, achieve the sustainable management and efficient use of
natural resources."* The model supports this by comparing proposed routes against a
baseline of existing MRT feeder routes on four indicators:

| Indicator | Direction | Baseline (existing feeder median, n=91) | Route A | Route B | Route C |
|---|---|:---:|:---:|:---:|:---:|
| Fuel per passenger (L) | Lower is better | 0.0497 | 0.0393 (Improved, −21.0%) | **0.0384 (Improved, −22.6%)** | 0.0413 (Improved, −16.8%) |
| Vehicle-km per 1,000 people served | Lower is better | 9.61 | 7.60 (Improved, −21.0%) | **7.44 (Improved, −22.6%)** | 8.00 (Improved, −16.8%) |
| Operating cost per passenger (RM) | Lower is better | 0.338 | 0.338 (Improved, −0.1%) | **0.266 (Improved, −21.2%)** | 0.304 (Improved, −10.1%) |
| Coverage retained: population served per vehicle-km (persons/km) | Higher is better | 104.0 | 131.6 (Improved, +26.5%) | **134.4 (Improved, +29.2%)** | 125.0 (Improved, +20.2%) |

- **Baseline definition:** median of the **91 existing MRT feeder routes** in
  `feeder_benchmark.csv`, modelled with the same assumptions as the proposed routes
  (fuel efficiency 4.3 km/L; diesel RM 4.477/L; 2,000 persons per stop; 4.5% passenger
  generation; RM 100/vehicle-day; RM 0.30/km). It is a **model-based comparison point**,
  not observed route performance and not a policy target.
- **Route B has the best value on all four indicators.**
- **Trade-off:** Route B's advantage comes from higher utilisation (2,250 passengers
  and 50,000 population served), not from lower total resource use. It burns the most
  fuel in total (86.51 L/day vs 35.35 L for A and 63.26 L for C) and costs the most
  per day (RM 598.91); it wins on per-passenger efficiency because that total is
  spread over more passengers.
- **Route A** is the smallest and cheapest route and still beats the existing-feeder
  median on fuel per passenger and coverage retained, but its operating cost per
  passenger is essentially equal to the median and its coverage is lower than B's.
- **Route C** improves on the baseline on all four indicators but is the weakest of
  the three on coverage retained.
- **Contribution statement:** the model supports SDG 12.2 by estimating resource
  efficiency and coverage retained when comparing alternatives. It **does not claim
  that SDG 12.2 is achieved** and does not fabricate real-world impact.
- **Evidence needed for a real deployment:** automatic passenger counter counts,
  GPS/fuel logs per vehicle, household or travel surveys for catchment demand,
  validated walking catchment boundaries, and operating cost records including
  vehicle capital.

---

## 9. Limitations to state honestly

1. **Demand and accessibility are correlated.** Both derive from the same driver
   (stops → catchment population → passengers), so coverage influence is counted
   twice. This favours Route B, which leads on both.
2. **"Balance" is not operationalised**, as noted above.
3. **Route characteristics are synthetic benchmark-anchored estimates** for proposed
   (non-existing) services, built from observed feeder routes — see `Inputs` and the
   `Assumptions` sheet for types and sources.
4. **Relative min–max scoring exaggerates small differences.** Fuel per passenger for
   A (0.0393 L) and B (0.0384 L) differs by about 2%, yet min–max gives 71.4 vs 100.
5. **Passenger demand uses daily passengers as a proxy.** The brief notes that
   excessively low *and* high occupancy can both be a problem; load factor /
   overcrowding is not separately modelled. A trapezoid load-factor score would be
   the next refinement.
6. **Single fuel-efficiency benchmark (4.3 km/L)** applied to all routes; vehicle
   capital/lease costs excluded; one vehicle per route assumed.
7. **District-level population only.** Zone-level demographic data for the Kwasa
   Damansara catchment is unavailable; the course template's `Demographic_Data` zones
   are illustrative Johor sample data and were not reused as project data.
8. **SDG baseline is model-based**, assuming the same fuel, density and generation
   parameters as the proposed routes — useful for relative comparison, not proof of
   real-world savings.

---

## 10. Potential questions and short answers (Q&A / presentation)

**Q1. Why does Route B win when it uses the most fuel in total?**
Because the resource-efficiency criterion is **fuel per passenger**, not total fuel.
Route B serves 2,250 passengers and its 86.51 L/day works out at 0.0384 L per
passenger — lower than A (0.0393 L) and C (0.0413 L). Total fuel is higher; per-
passenger resource intensity is lower. That is the central SDG 12.2 trade-off.

**Q2. Why isn't the shortest and cheapest route (A) recommended?**
Route A wins only operating cost (20% weight). It scores 0 on passenger demand and
accessibility because it serves the fewest people (900 passengers; 20,000
population), and its fuel per passenger is slightly worse than B's. 20% cannot
outweigh three criteria worth 80%.

**Q3. Why not the "balanced" Route C?**
WSM rewards being best on weighted criteria, not being moderate. Route C is never
best on any criterion (efficiency 0; demand/accessibility 46.7; cost 45.5), so its
total (32.42) is even below A's (41.43). "Balanced" is a description, not a criterion.

**Q4. Why these criteria and weights (30/25/25/20)?**
They follow the assignment's illustrative set and match the project's SDG 12.2 focus:
resource efficiency receives the largest weight (30%); demand and accessibility get
25% each because the problem is first/last-mile access; operating cost is lowest
(20%) so cheapness alone cannot win. The weights are editable and justified on
`Decision_Model_Template`.

**Q5. What if the weights change — is the recommendation fragile?**
No, within the tested profiles. Route B stays first under Base (80.00), Cost-priority
(65.00) and Accessibility-priority (85.00). Only the runner-up changes (A, A, C).
The sheet and robustness statement update automatically when blue weights are edited.

**Q6. What if cost were the only priority?**
If operating cost were weighted 100%, Route A wins (cost score 100). The model is
responsive, not rigged: the recommendation reflects the stated priorities, which is
why the weights are justified and sensitivity-tested. Any extreme single-criterion
weighting would naturally favour the route best on that criterion.

**Q7. Where do the route characteristics come from — are they real?**
They are **synthetic benchmark-anchored profiles** for proposed routes: A is anchored
to observed feeder T808 (3.93 km, 10 stops, 38 trips/day), B to T811 (11.82 km, 25
stops, 31 trips/day), and C is the documented midpoint (8.0 km, 17 stops, 34 trips/day).
They are labelled Synthetic and are not measured performance of existing routes.

**Q8. Where does 2,000 persons served per stop come from?**
Catchment area per stop 0.50 km² (400 m walking radius: π × 0.4² ≈ 0.50 km², rounded)
× residential density 4,000 persons/km² = 2,000 persons per stop. Population served is
then stops × 2,000.

**Q9. Why RM 4.477/L diesel and 4.3 km/L fuel efficiency?**
RM 4.477 is the 2026 mean of 51 weekly diesel `level` observations from data.gov.my
(`fuel_price_levels.csv`). 4.3 km/L is the published IRDA (2022) fleet benchmark for
the Transit Link Johor Bahru fleet. Both are editable inputs on `Assumptions`.

**Q10. Why is passenger demand "higher is better" — what about overcrowding?**
Daily passengers is used as a demand/responsiveness proxy. The assignment notes that
excessively high occupancy can also be a problem; load factor and overcrowding are
not separately modelled here, and this is stated as a limitation (see §9.5). A
load-factor trapezoid score would be a sensible refinement if capacity data were
available.

**Q11. Why are demand and accessibility separate criteria if they are correlated?**
They capture different things — how many people travel (demand) vs how many residents
are within walking catchment (coverage) — but both rise with the number of stops, so
they are correlated and coverage is effectively counted twice. This is disclosed as a
limitation and favours Route B; a future version could merge them or use distinct
weights/sub-scores.

**Q12. What is the SDG 12.2 baseline, and is it legitimate?**
It is the median of 91 existing MRT feeder routes in `feeder_benchmark.csv`, modelled
with the same assumptions as the proposed routes. It gives a transparent relative
comparison point (the "do-existing-feeders" benchmark). It is a model-based estimate,
not observed fuel logs and not an official policy target — stated on `SDG_12_2`.

**Q13. Does this model prove SDG 12.2 is achieved?**
No. It estimates relative resource efficiency (fuel and vehicle-km per passenger / per
1,000 people served) and coverage retained under stated assumptions. It supports
SDG 12.2 analysis but does not claim real-world impact; evidence needed for deployment
is listed on `SDG_12_2` (APC counts, GPS/fuel logs, surveys, validated catchments, cost records).

**Q14. Why isn't the template's `Demographic_Data` sheet in the workbook?**
The template's zones are illustrative Johor sample data, not Kwasa Damansara. The
project datasets do not contain zone-level demographics for the Kwasa Damansara
catchment, so no zone data was fabricated. Petaling district population (2,382.0
thousand, 2026) is used as context on `Inputs`, and accessibility is measured by
population served from route stops. This is documented on `Data_Preparation`.

**Q15. How do we know the spreadsheet actually works?**
Every derived value is a live formula (no hard-coded results): Inputs → Assumptions →
`Route_Alternatives` → `Scores` → `Results` → `What_If` → `SDG_12_2`. The weights total
is checked (must be 100%), and editing blue inputs/weights recalculates all totals,
rank, recommendation, sensitivity and indicators. For example, setting the weights to
the Cost-priority profile moves the totals to A 52.86 / B 65.00 / C 34.58; setting
cost to 100% makes Route A rank first.

**Q16. Why does Route A's cost-per-passenger barely beat the baseline even though it
has the cheapest operating cost?**
Because it carries only 900 passengers: its RM 303.86/day spread over 900 passengers
is RM 0.338 per passenger, essentially the same as the existing-feeder median
(RM 0.338). Route B spreads a larger daily cost over 2,250 passengers → RM 0.266
(−21.2% vs baseline).

**Q17. What if fuel price, fuel efficiency or another assumption changes?**
They are editable blue inputs on `Assumptions` (and route characteristics on `Inputs`);
all derived metrics, scores, ranking and SDG indicators recalculate. The What_If sheet
tests weight profiles, not fuel-price scenarios — testing fuel-price scenarios would
be a useful extension.

**Q18. What is "coverage retained"?**
Population served per vehicle-km (persons/km). It shows how much accessibility is
delivered per unit of service operated; higher is better. Route B achieves 134.4
persons/km vs the 104.0 median (+29.2%).

**Q19. What are the main weaknesses of the model?**
Synthetic route profiles; relative min–max scoring amplifies small differences;
demand and accessibility are correlated; daily passengers does not model overcrowding;
single fuel-efficiency benchmark; vehicle capital costs excluded; model-based SDG
baseline. All are disclosed in the workbook (`Overview`, `Scores`, `SDG_12_2`,
`Data_Preparation`) and in §9.

**Q20. How do we reproduce or update the workbook?**
Edit only the blue cells in Excel/OnlyOffice/LibreOffice (or run
`python3 2_ProjectRequirements/Excel_Final_Product/build_excel.py` with Python and
`openpyxl` installed to rebuild from the processed CSVs). Do not overwrite black
formula cells.

---

## 11. One-sentence answers (for the presentation)

- **"Why not the shortest route?"** — Shortness enters the model mainly as operating
  cost (20% of the weight), and Route A's efficiency per passenger is worse than B's
  because it serves too few passengers to spread its fuel across.
- **"Why not the balanced route?"** — WSM scores criteria, not vibes: Route C is never
  best on any criterion, so three middle scores accumulate less than B's three wins.
- **"Is the result fragile?"** — No: Route B ranks first under all three weight
  profiles; only the runner-up swaps between A and C.
- **"What about SDG 12.2?"** — Route B gives the best resource efficiency per
  passenger and the highest coverage retained against the existing-feeder median, but
  the model is an estimate and does not claim SDG 12.2 attainment.
