#!/usr/bin/env python3
"""
OPTIMA — Simple rubric-focused Excel decision model builder
===========================================================

Builds OPTIMA_Decision_Model.xlsx: a Weighted Sum Model (WSM) comparing
three proposed feeder-bus routes (A/B/C) for the Kwasa Damansara MRT
first/last-mile gap. Numbers match the report notes in REASONS.md.

Sheets
------
    Overview                 purpose, method, sheet guide, rubric map
    Inputs                   study context + route characteristics (blue inputs)
    Assumptions              parameters, units, types, sources (blue inputs)
    Route_Alternatives       template-aligned route metrics (formulas)
    Decision_Model_Template  criteria, editable weights, direction, justification
    Scores                   direction-aware min-max scores 0-100 (formulas)
    Results                  weighted totals, rank, recommendation, interpretation
    What_If                  three weight profiles, winner, runner-up, robustness
    SDG_12_2                 resource-efficiency indicators vs feeder baseline
    Data_Preparation         sources, filters, processed outputs, baseline method

Conventions: blue font = editable input; black font = formula. Only classic
Excel functions are used (IF, MAX, MIN, SUM, SUMPRODUCT, INDEX, MATCH,
LARGE, COUNTIF, ROUND, TEXT).

Run with Python that has openpyxl installed:
    python3 build_excel.py
"""
from __future__ import annotations

import csv
import statistics
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# --------------------------------------------------------------------------
# Paths and processed data
# --------------------------------------------------------------------------
HERE = Path(__file__).resolve().parent
ROOT = next(p for p in [HERE, *HERE.parents] if (p / "1_DataSets").is_dir())
DATA_DIR = ROOT / "1_DataSets" / "5_ProcessedData" / "2_UsefulData"
OUTPUT = HERE / "OPTIMA_Decision_Model.xlsx"


def read_csv(name: str) -> list[dict]:
    with open(DATA_DIR / name, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


FUEL_ROWS = read_csv("fuel_price_levels.csv")
FEEDER_ROWS = read_csv("feeder_benchmark.csv")
GAP_ROWS = read_csv("station_gap.csv")
POP_ROWS = read_csv("population_target.csv")
RIDERSHIP_ROWS = read_csv("ridership_summary.csv")

FUEL_2026 = [float(r["diesel_rm_per_litre"]) for r in FUEL_ROWS if r["date"].startswith("2026")]
DIESEL = round(sum(FUEL_2026) / len(FUEL_2026), 3)
N_FUEL_2026 = len(FUEL_2026)

GAP_STATIONS = [r for r in GAP_ROWS if r["is_gap"] == "YES"]
KWASA = next(r for r in GAP_ROWS if r["station"].strip().upper() == "KWASA DAMANSARA")
PETALING_2026 = next(
    float(r["population_thousands"])
    for r in POP_ROWS
    if r["district"] == "Petaling" and r["date"] == "2026-01-01"
)

# --------------------------------------------------------------------------
# Model assumptions and proposed route profiles (synthetic, benchmark-anchored)
# --------------------------------------------------------------------------
FUEL_EFFICIENCY = 4.3      # km/L, IRDA (2022) benchmark
CATCHMENT_AREA = 0.5       # km2 per stop (400 m walking radius, rounded)
DENSITY = 4000             # persons per km2
POP_PER_STOP = CATCHMENT_AREA * DENSITY   # 2,000 persons per stop
GEN_RATE = 0.045           # daily passengers as share of catchment population
DRIVER_COST = 100          # RM per vehicle-day
VEHICLES = 1               # vehicles per route (documented simplification)
MAINT_COST = 0.30          # RM per vehicle-km

KEY = ["A", "B", "C"]
IN_ROW = {"A": 11, "B": 12, "C": 13}
AROW = {"A": 5, "B": 6, "C": 7}
SC_ROW = {"A": 5, "B": 6, "C": 7}

ROUTES = [
    ("A", "Short — direct link from the nearest residential section to the station",
     4.0, 10, 38,
     "Anchored to existing feeder T808 (3.93 km, 10 stops, 38 trips/day); distance rounded to 4.0 km",
     "Synthetic — benchmark-anchored"),
    ("B", "Long — extended route through additional township sections",
     12.0, 25, 31,
     "Anchored to existing feeder T811 (11.82 km, 25 stops, 31 trips/day); distance rounded to 12.0 km",
     "Synthetic — benchmark-anchored"),
    ("C", "Balanced — serves core sections with a partial loop",
     8.0, 17, 34,
     "Documented design choice — midpoint of A and B (distance, stops and trips)",
     "Synthetic — design choice"),
]
ROUTE_INPUT = {r[0]: r for r in ROUTES}

WEIGHTS = [0.30, 0.25, 0.25, 0.20]
CRITERIA = ["Resource efficiency", "Passenger demand", "Accessibility", "Operating cost"]
CRITERION_DIR = ["Lower is better", "Higher is better", "Higher is better", "Lower is better"]
CRITERION_MEASURE = ["Fuel per passenger (L)", "Daily passengers",
                     "Population served", "Operating cost (RM / day)"]
CRITERION_WHY = [
    "Largest weight (30%): resource efficiency is the focus of SDG 12.2. Measured per passenger, "
    "not total fuel, so a short route that carries few passengers is not automatically rewarded.",
    "The route should be responsive to demand. Daily passengers is the demand proxy; "
    "occupancy / overcrowding is not separately modelled (see report limitations).",
    "Covers the first/last-mile gap: population within the walking catchment of the route's stops.",
    "Lowest weight (20%) so cost savings alone cannot outweigh service coverage and demand.",
]

# --------------------------------------------------------------------------
# Independent Python calculation of every value (used for expected outputs
# and for cached values so non-calculating viewers still display numbers)
# --------------------------------------------------------------------------
def route_metrics(dist: float, stops: float, trips: float) -> dict:
    vkm = dist * trips
    pop = stops * POP_PER_STOP
    pax = pop * GEN_RATE
    fuel = vkm / FUEL_EFFICIENCY
    fuel_cost = fuel * DIESEL
    driver_cost = DRIVER_COST * VEHICLES
    maintenance = vkm * MAINT_COST
    op_cost = fuel_cost + driver_cost + maintenance
    return {
        "dist": dist, "stops": stops, "trips": trips, "pop": pop, "pax": pax,
        "vkm": vkm, "fuel": fuel, "fuel_cost": fuel_cost, "driver_cost": driver_cost,
        "maintenance": maintenance, "cost": op_cost,
        "fuel_pax": fuel / pax, "cost_pax": op_cost / pax,
    }


METRICS = {k: route_metrics(float(ROUTE_INPUT[k][2]), float(ROUTE_INPUT[k][3]), float(ROUTE_INPUT[k][4]))
           for k in KEY}


def minmax_score(values: dict, key: str, lower: bool) -> dict:
    lo, hi = min(values.values()), max(values.values())
    out = {}
    for k, v in values.items():
        if hi == lo:
            out[k] = 100.0
        elif lower:
            out[k] = (hi - v) / (hi - lo) * 100.0
        else:
            out[k] = (v - lo) / (hi - lo) * 100.0
    return out


RAW = {
    "eff": {k: METRICS[k]["fuel_pax"] for k in KEY},
    "demand": {k: METRICS[k]["pax"] for k in KEY},
    "access": {k: METRICS[k]["pop"] for k in KEY},
    "cost": {k: METRICS[k]["cost"] for k in KEY},
}
SCORES = {
    "eff": minmax_score(RAW["eff"], "eff", lower=True),
    "demand": minmax_score(RAW["demand"], "demand", lower=False),
    "access": minmax_score(RAW["access"], "access", lower=False),
    "cost": minmax_score(RAW["cost"], "cost", lower=True),
}
SCORE_COLS = [("eff", "B"), ("demand", "C"), ("access", "D"), ("cost", "E")]
TOTALS = {k: sum(WEIGHTS[j] * SCORES[c][k] for j, (c, _) in enumerate(SCORE_COLS)) for k in KEY}
RANKED = sorted(KEY, key=lambda k: TOTALS[k], reverse=True)
REC_ROUTE = RANKED[0]
RUNNER_UP = RANKED[1]
REC_SCORE = TOTALS[REC_ROUTE]
RUNNER_SCORE = TOTALS[RUNNER_UP]
MARGIN = REC_SCORE - RUNNER_SCORE

BASE_IND = {}
for k in KEY:
    m = METRICS[k]
    BASE_IND[k] = {
        "fuel_pax": m["fuel_pax"],
        "vkm_1000pop": m["vkm"] / m["pop"] * 1000.0,
        "cost_pax": m["cost_pax"],
        "pop_per_vkm": m["pop"] / m["vkm"],
    }

FEEDER_IND = {name: [] for name in ("fuel_pax", "vkm_1000pop", "cost_pax", "pop_per_vkm")}
for row in FEEDER_ROWS:
    mm = route_metrics(float(row["distance_km"]), float(row["num_stops"]), float(row["trips_per_day"]))
    FEEDER_IND["fuel_pax"].append(mm["fuel_pax"])
    FEEDER_IND["vkm_1000pop"].append(mm["vkm"] / mm["pop"] * 1000.0)
    FEEDER_IND["cost_pax"].append(mm["cost_pax"])
    FEEDER_IND["pop_per_vkm"].append(mm["pop"] / mm["vkm"])
BASELINE = {name: statistics.median(vals) for name, vals in FEEDER_IND.items()}

SCENARIOS = [
    ("Base (linked to Decision_Model_Template)", None),
    ("Cost-priority", (0.25, 0.20, 0.20, 0.35)),
    ("Accessibility-priority", (0.25, 0.25, 0.35, 0.15)),
]
SCEN_RESULTS = []
for name, w in SCENARIOS:
    ww = list(WEIGHTS) if w is None else list(w)
    tots = {k: sum(ww[j] * SCORES[c][k] for j, (c, _) in enumerate(SCORE_COLS)) for k in KEY}
    order = sorted(KEY, key=lambda k: tots[k], reverse=True)
    SCEN_RESULTS.append({
        "name": name, "weights": ww, "totals": tots,
        "winner": order[0], "runner": order[1], "sum": sum(ww),
    })

# --------------------------------------------------------------------------
# Styling helpers
# --------------------------------------------------------------------------
NAVY = "1F4E5F"
BLUE = "0070C0"
GREY = "595959"
F_TITLE = Font(bold=True, size=14, color=NAVY)
F_SUB = Font(italic=True, size=9, color=GREY)
F_SECTION = Font(bold=True, size=11, color=NAVY)
F_HEADER = Font(bold=True, size=10, color="FFFFFF")
F_BODY = Font(size=10)
F_INPUT = Font(size=10, color=BLUE)
F_BOLD = Font(bold=True, size=10)
F_NOTE = Font(italic=True, size=9, color=GREY)
F_REC = Font(bold=True, size=12, color=NAVY)
FILL_HEADER = PatternFill("solid", fgColor=NAVY)
FILL_SECTION = PatternFill("solid", fgColor="EEF2F3")
FILL_HIGHLIGHT = PatternFill("solid", fgColor="DDEBF7")
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_WRAP = Alignment(vertical="top", wrap_text=True)

CACHE: dict[tuple[str, str], object] = {}


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def sheet_title(ws, title, subtitle, ncols):
    ws["A1"] = title
    ws["A1"].font = F_TITLE
    ws["A2"] = subtitle
    ws["A2"].font = F_SUB
    ws["A2"].alignment = AL_WRAP
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncols)
    ws.row_dimensions[2].height = 26


def headers(ws, row, labels, height=30):
    for col, text in enumerate(labels, start=1):
        c = ws.cell(row=row, column=col, value=text)
        c.font = F_HEADER
        c.fill = FILL_HEADER
        c.alignment = AL_CENTER
        c.border = BORDER
    ws.row_dimensions[row].height = height


def section(ws, row, text, ncols):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    for col in range(1, ncols + 1):
        c = ws.cell(row=row, column=col)
        c.fill = FILL_SECTION
        c.border = BORDER
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_SECTION
    ws.row_dimensions[row].height = 20


def cell(ws, coord, value, *, font=F_BODY, fmt=None, align=None, border=True, fill=None):
    c = ws[coord]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = align
    if border:
        c.border = BORDER
    if fill:
        c.fill = fill
    return c


def putf(ws, coord, formula, cached, **kwargs):
    c = cell(ws, coord, formula, **kwargs)
    CACHE[(ws.title, coord)] = cached
    return c


def note(ws, row, text, ncols, height=None):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncols)
    c = ws.cell(row=row, column=1, value=text)
    c.font = F_NOTE
    c.alignment = AL_WRAP
    if height is None:
        width = sum((ws.column_dimensions[get_column_letter(i)].width or 10) for i in range(1, ncols + 1))
        lines = max(1, int(len(text) / max(width * 0.95, 30)) + 1)
        height = max(16, 13 * lines + 4)
    ws.row_dimensions[row].height = height


def inject_cached_values(path: Path):
    """Add cached <v> results to formula cells (Excel still recalculates on open)."""
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rid_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    with zipfile.ZipFile(path) as z:
        entries = {n: z.read(n) for n in z.namelist()}
    ET.register_namespace("", ns)
    wb_root = ET.fromstring(entries["xl/workbook.xml"])
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(entries["xl/_rels/workbook.xml.rels"])}
    sheet_files = []
    for s in wb_root.find(f"{{{ns}}}sheets"):
        target = rels[s.get(f"{{{rid_ns}}}id")].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        sheet_files.append((s.get("name"), target))
    for sheet_name, target in sheet_files:
        root = ET.fromstring(entries[target])
        for c in root.iter(f"{{{ns}}}c"):
            f = c.find(f"{{{ns}}}f")
            if f is None:
                continue
            coord = c.get("r")
            key = (sheet_name, coord)
            if key not in CACHE:
                raise SystemExit(f"Missing cached value for {sheet_name}!{coord}")
            val = CACHE[key]
            for old in c.findall(f"{{{ns}}}v"):
                c.remove(old)
            v = ET.SubElement(c, f"{{{ns}}}v")
            if isinstance(val, bool):
                c.set("t", "b")
                v.text = "1" if val else "0"
            elif isinstance(val, (int, float)):
                c.attrib.pop("t", None)
                v.text = f"{val:.15g}" if isinstance(val, float) else str(val)
            elif val is None:
                v.text = ""
            else:
                c.set("t", "str")
                v.text = str(val)
        entries[target] = ET.tostring(root, encoding="UTF-8", xml_declaration=True)
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in entries.items():
            z.writestr(name, data)
    tmp.replace(path)


wb = Workbook()
ws_over = wb.active
ws_over.title = "Overview"
ws_in = wb.create_sheet("Inputs")
ws_as = wb.create_sheet("Assumptions")
ws_ra = wb.create_sheet("Route_Alternatives")
ws_dm = wb.create_sheet("Decision_Model_Template")
ws_sc = wb.create_sheet("Scores")
ws_res = wb.create_sheet("Results")
ws_wi = wb.create_sheet("What_If")
ws_sdg = wb.create_sheet("SDG_12_2")
ws_dp = wb.create_sheet("Data_Preparation")

# ==========================================================================
# 1. Overview
# ==========================================================================
set_widths(ws_over, [34, 112])
sheet_title(
    ws_over,
    "OPTIMA — Public Transport Route Decision Support Model",
    "BIT30303 Decision Support System · SDG 12.2 · Kwasa Damansara MRT feeder routes · Excel Decision Model",
    2,
)
overview_sections = [
    ("purpose", "Purpose", [
        "Compares three proposed feeder-bus route alternatives (A, B, C) for the Kwasa Damansara MRT "
        "interchange using a Weighted Sum Model (WSM). The model derives route metrics, normalises four "
        "criteria to 0–100 scores, applies editable weights, ranks the alternatives and recommends a route, "
        "then tests how the recommendation responds to different weight priorities.",
    ]),
    ("method", "Method summary", [
        "1. Inputs records the proposed route characteristics (synthetic, benchmark-anchored); Assumptions records every parameter with unit, type and source.",
        "2. Route_Alternatives applies those inputs by formula to produce the template's route metrics (population served, passengers, fuel, operating cost, fuel per passenger, cost per passenger).",
        "3. Scores min–max normalises each criterion to 0–100 with scoring direction applied so that 100 always means the best result (cost criteria inverted).",
        "4. Decision_Model_Template holds the four editable criterion weights (30/25/25/20) with direction, measure, justification and a 100% total check.",
        "5. Results multiplies each score by its weight, totals, ranks and recommends. What_If re-weights the same scores under alternative profiles; SDG_12_2 compares resource-efficiency indicators with an existing-feeder baseline.",
    ]),
]
r = 4
for _, heading, lines in overview_sections:
    section(ws_over, r, heading, 2)
    r += 1
    for text in lines:
        note(ws_over, r, text, 2)
        r += 1
    r += 1

section(ws_over, r, "How to use", 2)
r += 1
note(ws_over, r,
     "Blue font = editable input; black font = formula. Edit only blue cells. Weights must total 100% "
     "(checked on Decision_Model_Template and What_If). Data type labels: Collected data, Published benchmark, "
     "Documented assumption, Derived, Synthetic.", 2)
r += 2

section(ws_over, r, "Sheet guide", 2)
r += 1
headers(ws_over, r, ["Sheet", "Contents"])
r += 1
sheet_guide = [
    ("Overview", "Purpose, method, sheet guide, rubric coverage and provenance."),
    ("Inputs", "Study context and the three proposed route characteristics (editable blue inputs)."),
    ("Assumptions", "Parameters, units, data types and sources (editable blue inputs)."),
    ("Route_Alternatives", "Template-aligned route metrics, every derived value a live formula."),
    ("Decision_Model_Template", "Criteria, editable weights, scoring direction, measure used and justification."),
    ("Scores", "Direction-aware min–max criterion scores (0–100) with raw measures shown."),
    ("Results", "Weighted contributions, total score, rank, recommendation and interpretation."),
    ("What_If", "Three weight profiles tested on the same scores, with winner, runner-up and robustness check."),
    ("SDG_12_2", "Resource-efficiency indicators against an existing-feeder baseline, trade-offs and limitations."),
    ("Data_Preparation", "Sources, processing steps, processed outputs and baseline derivation."),
]
for name, desc in sheet_guide:
    cell(ws_over, f"A{r}", name, font=F_BOLD)
    cell(ws_over, f"B{r}", desc, align=AL_WRAP)
    ws_over.row_dimensions[r].height = 16
    r += 1
r += 1

section(ws_over, r, "Rubric coverage — Prototype: Excel decision model (32 of 40 marks)", 2)
r += 1
headers(ws_over, r, ["Rubric item (marks)", "Where it is evidenced in this workbook"])
r += 1
rubric_map = [
    ("Decision model — spreadsheet formulas work (6)",
     "Live formula chain: Inputs → Assumptions → Route_Alternatives → Scores → Results → What_If → SDG_12_2. "
     "Every calculated cell is a formula; blue cells are the only editable inputs."),
    ("Weights, scoring (6)",
     "Decision_Model_Template (four criteria, editable weights, direction, measure, justification, 100% check); "
     "Scores (direction-aware min–max normalisation)."),
    ("Comparison and interpretation of alternatives (10)",
     "Results (weighted contributions per criterion, total, rank, recommendation, margin and written comparison "
     "of Routes A, B and C)."),
    ("SDG 12.2 evaluation and resource-efficiency indicators (6)",
     "SDG_12_2 (four indicators, existing-feeder baseline, direction of improvement, % change vs baseline, "
     "trade-offs, limitations and further evidence needed)."),
    ("Scenario / what-if analysis and recommendation (4)",
     "What_If (three weight profiles, winner and runner-up per scenario, weight checks, robustness statement); "
     "Results recommendation block."),
]
for item, ev in rubric_map:
    cell(ws_over, f"A{r}", item, font=F_BOLD, align=AL_WRAP)
    cell(ws_over, f"B{r}", ev, align=AL_WRAP)
    ws_over.row_dimensions[r].height = 32
    r += 1
r += 1

section(ws_over, r, "Provenance, data types and key limitations", 2)
r += 1
provenance = [
    f"Collected data: data.gov.my fuelprice.csv → 2026 mean diesel price RM {DIESEL:.3f}/L (n={N_FUEL_2026} weekly 'level' "
    "observations, fuel_price_levels.csv); DOSM population_district.csv → Petaling 2026 population "
    f"{PETALING_2026:,.1f} thousand (population_target.csv); Prasarana GTFS rail/feeder/bus feeds → station gap "
    "analysis (station_gap.csv); ridership_headline.csv → MRT line ridership summary.",
    f"Study context: Kwasa Damansara MRT interchange (Kajang KG04 / Putrajaya PY01) has {KWASA['feeder_routes']} feeder routes and "
    f"{KWASA['bus_stops_within_500m']} Rapid KL bus stops within 500 m (nearest stop {KWASA['nearest_bus_stop_m']} m) — "
    f"one of {len(GAP_STATIONS)} first/last-mile gap stations among {len(GAP_ROWS)} stations in station_gap.csv.",
    "Published benchmark: fuel efficiency 4.3 km/L — IRDA (2022), Decarbonized Transportation in Malaysia "
    "(Transit Link Johor Bahru fleet benchmark).",
    "Synthetic data: route characteristics for A, B and C are benchmark-anchored profiles for PROPOSED services "
    "(A ≈ existing feeder T808, B ≈ T811, C = documented midpoint). They are not measured performance of existing routes.",
    "Model-based estimates: single fuel-efficiency benchmark; vehicle capital/lease costs excluded; district-level "
    "population only; demand and accessibility are correlated; the SDG_12_2 baseline is model-based, not observed. "
    "The model estimates relative resource efficiency and does not claim SDG 12.2 attainment.",
]
for text in provenance:
    note(ws_over, r, text, 2)
    r += 1

# ==========================================================================
# 2. Inputs
# ==========================================================================
set_widths(ws_in, [9, 46, 13, 11, 13, 52, 26])
sheet_title(
    ws_in,
    "Route Alternative Inputs",
    "Study context and proposed route characteristics. Blue cells are editable inputs; every other sheet recalculates from them.",
    7,
)
section(ws_in, 4, "Study context", 7)
context_rows = [
    ("Study area", "Kwasa Damansara MRT interchange (Kajang line KG04 / Putrajaya line PY01), Petaling district, Selangor"),
    ("First/last-mile gap",
     f"{KWASA['feeder_routes']} feeder routes and {KWASA['bus_stops_within_500m']} Rapid KL bus stops within 500 m "
     f"(nearest stop {KWASA['nearest_bus_stop_m']} m) — flagged gap station ({len(GAP_STATIONS)} of {len(GAP_ROWS)} stations in station_gap.csv)"),
    ("District population (2026)",
     f"{PETALING_2026:,.1f} thousand persons — Petaling district, DOSM 2026 (population_target.csv)"),
]
for i, (label, value) in enumerate(context_rows, start=5):
    cell(ws_in, f"A{i}", label, font=F_BOLD)
    ws_in.merge_cells(start_row=i, start_column=2, end_row=i, end_column=7)
    cell(ws_in, f"B{i}", value, align=AL_WRAP)
    ws_in.row_dimensions[i].height = 24

section(ws_in, 9, "Route alternatives — characteristics (proposed services; synthetic profiles)", 7)
headers(ws_in, 10, ["Route", "Description", "Distance (km)", "Bus stops", "Trips per day",
                    "Design basis / anchor", "Data type"], height=28)
for key, desc, dist, stops, trips, basis, dtype in ROUTES:
    r = IN_ROW[key]
    cell(ws_in, f"A{r}", key, font=F_BOLD, align=AL_CENTER)
    cell(ws_in, f"B{r}", desc, align=AL_WRAP)
    cell(ws_in, f"C{r}", dist, font=F_INPUT, fmt="0.0")
    cell(ws_in, f"D{r}", stops, font=F_INPUT, fmt="0")
    cell(ws_in, f"E{r}", trips, font=F_INPUT, fmt="0")
    cell(ws_in, f"F{r}", basis, align=AL_WRAP)
    cell(ws_in, f"G{r}", dtype, align=AL_WRAP)
    ws_in.row_dimensions[r].height = 34

note(ws_in, 15,
     "All route characteristics are SYNTHETIC profiles for proposed (non-existing) services. Routes A and B are anchored "
     "to observed existing feeder routes T808 and T811 in feeder_benchmark.csv; Route C is the documented midpoint of A and B. "
     "Blue cells are editable inputs. No value is presented as measured performance of an existing route.", 7)

dv_dist = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=False,
                         showErrorMessage=True, errorTitle="Distance", error="Distance must be greater than 0 km.")
dv_int = DataValidation(type="whole", operator="greaterThan", formula1="0", allow_blank=False,
                        showErrorMessage=True, errorTitle="Count", error="Enter a positive whole number.")
ws_in.add_data_validation(dv_dist)
ws_in.add_data_validation(dv_int)
dv_dist.add("C11:C13")
dv_int.add("D11:E13")

# ==========================================================================
# 3. Assumptions
# ==========================================================================
set_widths(ws_as, [34, 12, 20, 24, 84])
sheet_title(
    ws_as,
    "Assumptions and Parameters",
    "Every parameter used by the model, with unit, data type and source. Blue cells are editable inputs; black cells are formulas.",
    5,
)
headers(ws_as, 3, ["Parameter", "Value", "Unit", "Type", "Source / basis"])
assumption_rows = [
    (4, "Fuel efficiency", FUEL_EFFICIENCY, "km / L", "Published benchmark",
     "IRDA (2022), Decarbonized Transportation in Malaysia — Transit Link Johor Bahru fleet benchmark (≈4.3 km/L)", "0.0", True),
    (5, "Diesel price, 2026 mean", DIESEL, "RM / litre", "Collected data",
     f"data.gov.my fuelprice.csv — mean of {N_FUEL_2026} weekly 'level' observations in 2026 (fuel_price_levels.csv)", "0.000", True),
    (6, "Catchment area per stop", CATCHMENT_AREA, "km²", "Documented assumption",
     "400 m walking radius around a stop: π × 0.4² ≈ 0.50 km² (rounded to 0.50).", "0.00", True),
    (7, "Residential density in catchment", DENSITY, "persons / km²", "Documented assumption",
     "Order-of-magnitude suburban township density; district averages are too coarse for a single stop.", "#,##0", True),
    (8, "Population served per stop", "=B6*B7", "persons", "Derived",
     "Catchment area × residential density.", "#,##0", False),
    (9, "Passenger generation rate", GEN_RATE, "share of catchment / day", "Documented assumption",
     "Daily passengers as a share of catchment population.", "0.0%", True),
    (10, "Driver cost", DRIVER_COST, "RM / vehicle-day", "Documented assumption",
     "Simplified daily driver cost per operating vehicle.", "0", True),
    (11, "Vehicles per route", VEHICLES, "vehicles", "Documented assumption",
     "Simplification: one vehicle per route; fleet sizing from cycle time / headway is out of scope.", "0", True),
    (12, "Maintenance cost", MAINT_COST, "RM / vehicle-km", "Documented assumption",
     "Per-km maintenance allowance.", "0.00", True),
]
for r, label, value, unit, kind, source, fmt, is_input in assumption_rows:
    cell(ws_as, f"A{r}", label, font=F_BOLD, align=AL_WRAP)
    if isinstance(value, str) and value.startswith("="):
        putf(ws_as, f"B{r}", value, POP_PER_STOP, fmt=fmt)
    else:
        cell(ws_as, f"B{r}", value, font=F_INPUT if is_input else F_BODY, fmt=fmt)
    cell(ws_as, f"C{r}", unit, align=AL_WRAP)
    cell(ws_as, f"D{r}", kind, align=AL_WRAP)
    cell(ws_as, f"E{r}", source, align=AL_WRAP)
    ws_as.row_dimensions[r].height = 26
note(ws_as, 14,
     "Type labels: Collected data = downloaded source file · Published benchmark = externally published figure · "
     "Documented assumption = stated simplification · Derived = calculated from other rows. Vehicle capital / lease "
     "costs are excluded.", 5)

# ==========================================================================
# 4. Route_Alternatives (template columns, formula-driven)
# ==========================================================================
set_widths(ws_ra, [8, 12, 10, 17, 25, 17, 19, 20, 21])
sheet_title(
    ws_ra,
    "Route Alternatives — Template Metrics",
    "Columns follow the course Excel template. Route characteristics come from Inputs; every derived column is a live formula.",
    9,
)
headers(ws_ra, 4, ["Route", "Distance_km", "Bus_Stops", "Population_Served", "Estimated_Daily_Passengers",
                   "Daily_Fuel_Liters", "Operating_Cost_RM", "Fuel_per_Passenger_L", "Cost_per_Passenger_RM"],
        height=34)
for key in KEY:
    r = AROW[key]
    ir = IN_ROW[key]
    m = METRICS[key]
    cell(ws_ra, f"A{r}", f"=Inputs!A{ir}", font=F_BOLD, align=AL_CENTER)
    CACHE[(ws_ra.title, f"A{r}")] = key
    putf(ws_ra, f"B{r}", f"=Inputs!C{ir}", m["dist"], fmt="0.0")
    putf(ws_ra, f"C{r}", f"=Inputs!D{ir}", m["stops"], fmt="0")
    putf(ws_ra, f"D{r}", f"=C{r}*Assumptions!$B$8", m["pop"], fmt="#,##0")
    putf(ws_ra, f"E{r}", f"=D{r}*Assumptions!$B$9", m["pax"], fmt="#,##0")
    putf(ws_ra, f"F{r}", f"=B{r}*Inputs!$E${ir}/Assumptions!$B$4", m["fuel"], fmt="0.00")
    putf(ws_ra, f"G{r}", f"=F{r}*Assumptions!$B$5+Assumptions!$B$10*Assumptions!$B$11"
                         f"+B{r}*Inputs!$E${ir}*Assumptions!$B$12", m["cost"], fmt="0.00")
    putf(ws_ra, f"H{r}", f"=F{r}/E{r}", m["fuel_pax"], fmt="0.0000")
    putf(ws_ra, f"I{r}", f"=G{r}/E{r}", m["cost_pax"], fmt="0.000")

section(ws_ra, 9, "Formula notes", 9)
formula_notes = [
    "Population_Served = Bus_Stops × population served per stop (Assumptions!B8).",
    "Estimated_Daily_Passengers = Population_Served × passenger generation rate (Assumptions!B9).",
    "Daily_Fuel_Liters = Distance_km × trips per day (Inputs!E) ÷ fuel efficiency (Assumptions!B4).",
    "Operating_Cost_RM = fuel cost (Daily_Fuel_Liters × diesel price) + driver cost (driver cost × vehicles) "
    "+ maintenance (vehicle-km × maintenance cost); vehicle-km = Distance_km × trips per day.",
    "Fuel_per_Passenger_L = Daily_Fuel_Liters ÷ Estimated_Daily_Passengers (template column H).",
    "Cost_per_Passenger_RM = Operating_Cost_RM ÷ Estimated_Daily_Passengers (template column I).",
    "Displayed values are rounded; formulas use full precision.",
]
for i, text in enumerate(formula_notes, start=10):
    note(ws_ra, i, text, 9, height=16)

# ==========================================================================
# 5. Decision_Model_Template (criteria and editable weights)
# ==========================================================================
set_widths(ws_dm, [30, 11, 24, 30, 80])
sheet_title(
    ws_dm,
    "Decision Criteria and Weights",
    "Template Criterion | Weight pair, extended with scoring direction, measure and justification. Blue weights are editable; total must equal 100%.",
    5,
)
headers(ws_dm, 3, ["Criterion", "Weight", "Scoring direction", "Measure used", "Justification"])
for i in range(4):
    r = 4 + i
    cell(ws_dm, f"A{r}", CRITERIA[i], font=F_BOLD, align=AL_WRAP)
    cell(ws_dm, f"B{r}", WEIGHTS[i], font=F_INPUT, fmt="0%", align=AL_CENTER)
    cell(ws_dm, f"C{r}", CRITERION_DIR[i], align=AL_WRAP)
    cell(ws_dm, f"D{r}", CRITERION_MEASURE[i], align=AL_WRAP)
    cell(ws_dm, f"E{r}", CRITERION_WHY[i], align=AL_WRAP)
    ws_dm.row_dimensions[r].height = 36
cell(ws_dm, "A8", "Total", font=F_BOLD)
putf(ws_dm, "B8", "=SUM(B4:B7)", sum(WEIGHTS), font=F_BOLD, fmt="0%", align=AL_CENTER)
putf(ws_dm, "E8", '=IF(ROUND(B8,4)=1,"OK — weights total 100%","ERROR — weights must total 100%")',
     "OK — weights total 100%", font=F_BOLD)
note(ws_dm, 10,
     "Why these weights: the assignment's illustrative 30/25/25/20 set is used. Resource efficiency carries the largest "
     "weight (SDG 12.2 focus); passenger demand and accessibility are equal at 25% (first/last-mile service); operating "
     "cost is lowest at 20% so cheapness alone cannot outweigh coverage and demand. What_If tests two alternative weight "
     "profiles. Changing any blue weight recalculates Scores → Results → What_If.", 5)

dv_w = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False,
                      showErrorMessage=True, errorTitle="Weight", error="Enter a weight between 0 and 1 (e.g. 0.30 = 30%).")
ws_dm.add_data_validation(dv_w)
dv_w.add("B4:B7")

# ==========================================================================
# 6. Scores (direction-aware min-max, 0-100)
# ==========================================================================
set_widths(ws_sc, [8, 21, 19, 19, 19])
sheet_title(
    ws_sc,
    "Normalised Criterion Scores (0–100)",
    "Min–max normalisation across the three alternatives, direction-aware. Higher-is-better score = (x − min) ÷ (max − min) × 100; "
    "lower-is-better score = (max − x) ÷ (max − min) × 100. Cost criteria are inverted so 100 always means the best result.",
    5,
)
headers(ws_sc, 4, ["Route", "Resource efficiency", "Passenger demand", "Accessibility", "Operating cost"])
score_specs = [
    ("B", "H", True, "eff"),     # fuel per passenger, lower is better
    ("C", "E", False, "demand"),  # daily passengers, higher is better
    ("D", "D", False, "access"),  # population served, higher is better
    ("E", "G", True, "cost"),     # operating cost RM/day, lower is better
]
for key in KEY:
    r = SC_ROW[key]
    rr = AROW[key]
    putf(ws_sc, f"A{r}", f"=Route_Alternatives!A{rr}", key, font=F_BOLD, align=AL_CENTER)
    for col, src, lower, crit in score_specs:
        rng = f"Route_Alternatives!${src}$5:${src}$7"
        x = f"Route_Alternatives!{src}{rr}"
        if lower:
            expr = f"(MAX({rng})-{x})/(MAX({rng})-MIN({rng}))*100"
        else:
            expr = f"({x}-MIN({rng}))/(MAX({rng})-MIN({rng}))*100"
        putf(ws_sc, f"{col}{r}", f"=IF(MAX({rng})=MIN({rng}),100,{expr})",
             SCORES[crit][key], fmt="0.0")

section(ws_sc, 9, "Raw criterion measures (linked from Route_Alternatives)", 5)
headers(ws_sc, 10, ["Route", "Fuel per passenger (L)", "Daily passengers", "Population served",
                    "Operating cost (RM / day)"], height=30)
for idx, key in enumerate(KEY):
    r = 11 + idx
    rr = AROW[key]
    m = METRICS[key]
    putf(ws_sc, f"A{r}", f"=Route_Alternatives!A{rr}", key, font=F_BOLD, align=AL_CENTER)
    putf(ws_sc, f"B{r}", f"=Route_Alternatives!H{rr}", m["fuel_pax"], fmt="0.0000")
    putf(ws_sc, f"C{r}", f"=Route_Alternatives!E{rr}", m["pax"], fmt="#,##0")
    putf(ws_sc, f"D{r}", f"=Route_Alternatives!D{rr}", m["pop"], fmt="#,##0")
    putf(ws_sc, f"E{r}", f"=Route_Alternatives!G{rr}", m["cost"], fmt="0.00")
note(ws_sc, 15,
     "Scores are relative to the three alternatives: the best route on each criterion scores 100 and the worst scores 0. "
     "Raw measures are shown above so every score can be traced back to the data.", 5)
note(ws_sc, 16,
     "Direction handling: resource efficiency and operating cost are lower-is-better (inverted); passenger demand and "
     "accessibility are higher-is-better. Passenger demand uses daily passengers as the measure — occupancy / overcrowding "
     "is not separately modelled (see report limitations).", 5)
note(ws_sc, 17,
     "Scores recalculate automatically when Inputs or Assumptions change.", 5, height=16)

# ==========================================================================
# 7. Results (weighted totals, rank, recommendation, interpretation)
# ==========================================================================
set_widths(ws_res, [9, 18, 16, 16, 16, 20, 8, 16])
sheet_title(
    ws_res,
    "WSM Results and Ranking",
    "Weighted contribution = weight (Decision_Model_Template) × score (Scores). Total weighted score = sum of contributions (maximum 100).",
    8,
)
headers(ws_res, 4, ["Route", "Resource efficiency", "Passenger demand", "Accessibility", "Operating cost",
                    "Total weighted score", "Rank", "Status"], height=34)
for key in KEY:
    r = SC_ROW[key]
    rr = AROW[key]
    putf(ws_res, f"A{r}", f"=Route_Alternatives!A{rr}", key, font=F_BOLD, align=AL_CENTER)
    for j, (crit, col) in enumerate(SCORE_COLS):
        putf(ws_res, f"{col}{r}", f"=Decision_Model_Template!$B${4 + j}*Scores!{col}{r}",
             WEIGHTS[j] * SCORES[crit][key], fmt="0.00")
    putf(ws_res, f"F{r}", f"=SUM(B{r}:E{r})", TOTALS[key], font=F_BOLD, fmt="0.00")
    rank_val = 1 + sum(1 for k2 in KEY if TOTALS[k2] > TOTALS[key])
    putf(ws_res, f"G{r}", f'=COUNTIF($F$5:$F$7,">"&F{r})+1', rank_val, font=F_BOLD, fmt="0", align=AL_CENTER)
    status_val = "RECOMMENDED" if key == REC_ROUTE else ""
    putf(ws_res, f"H{r}", f'=IF(F{r}=MAX($F$5:$F$7),"RECOMMENDED","")', status_val,
         font=F_BOLD, align=AL_CENTER)

section(ws_res, 9, "Recommendation", 8)
rec_rows = [
    (10, "Recommended route",
     "=INDEX($A$5:$A$7,MATCH(MAX($F$5:$F$7),$F$5:$F$7,0))", REC_ROUTE, None, F_REC),
    (11, "Weighted score", "=MAX($F$5:$F$7)", REC_SCORE, "0.00", F_BOLD),
    (12, "Runner-up", "=INDEX($A$5:$A$7,MATCH(LARGE($F$5:$F$7,2),$F$5:$F$7,0))", RUNNER_UP, None, F_BOLD),
    (13, "Runner-up score", "=LARGE($F$5:$F$7,2)", RUNNER_SCORE, "0.00", F_BOLD),
    (14, "Margin over runner-up", "=C11-C13", MARGIN, "0.00", F_BOLD),
]
for r, label, formula, cached, fmt, value_font in rec_rows:
    ws_res.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    cell(ws_res, f"A{r}", label, font=F_BOLD)
    putf(ws_res, f"C{r}", formula, cached, font=value_font, fmt=fmt, align=AL_CENTER if fmt is None else None)
ws_res.merge_cells("A15:B15")
cell(ws_res, "A15", "Summary", font=F_BOLD)
ws_res.merge_cells("C15:H15")
summary_formula = ('="Route "&C10&" is recommended with a weighted score of "&TEXT(C11,"0.00")&" out of 100 — "'
                   '&TEXT(C14,"0.00")&" points ahead of runner-up Route "&C12&"."')
summary_cached = (f"Route {REC_ROUTE} is recommended with a weighted score of {REC_SCORE:.2f} out of 100 — "
                  f"{MARGIN:.2f} points ahead of runner-up Route {RUNNER_UP}.")
putf(ws_res, "C15", summary_formula, summary_cached, font=F_BOLD, align=AL_WRAP)
ws_res.row_dimensions[15].height = 30

section(ws_res, 17, "Interpretation — base weights (30/25/25/20)", 8)
mA, mB, mC = METRICS["A"], METRICS["B"], METRICS["C"]
interpretation = [
    f"Route B ranks first because it is best on three of the four criteria: fuel per passenger {mB['fuel_pax']:.4f} L "
    f"(score {SCORES['eff']['B']:.1f}), daily passengers {mB['pax']:,.0f} (score {SCORES['demand']['B']:.1f}) and "
    f"population served {mB['pop']:,.0f} (score {SCORES['access']['B']:.1f}). It scores {SCORES['cost']['B']:.1f} only on "
    f"operating cost (RM {mB['cost']:,.2f}/day), the smallest weight (20%).",
    f"Route A is the cheapest (RM {mA['cost']:,.2f}/day, cost score {SCORES['cost']['A']:.1f}) but serves the fewest "
    f"passengers ({mA['pax']:,.0f}, score {SCORES['demand']['A']:.1f}) and the smallest population ({mA['pop']:,.0f}, "
    f"score {SCORES['access']['A']:.1f}). Its fuel per passenger ({mA['fuel_pax']:.4f} L) is slightly worse than Route B's "
    f"({mB['fuel_pax']:.4f} L), so even though it burns less fuel in total ({mA['fuel']:.2f} L vs {mB['fuel']:.2f} L), it "
    f"scores lower on resource efficiency ({SCORES['eff']['A']:.1f} vs {SCORES['eff']['B']:.1f}).",
    f"Route C is never the best alternative on any criterion: efficiency {SCORES['eff']['C']:.1f} "
    f"({mC['fuel_pax']:.4f} L per passenger), demand {SCORES['demand']['C']:.1f}, accessibility {SCORES['access']['C']:.1f} "
    f"and cost {SCORES['cost']['C']:.1f}. Three middle scores total {TOTALS['C']:.2f}, below Route A's {TOTALS['A']:.2f}.",
    "Why these weights: resource efficiency 30% (SDG 12.2 focus), passenger demand and accessibility 25% each (serving the "
    "first/last-mile gap), operating cost 20% (lowest, so cheapness alone cannot win). What_If shows Route B stays first "
    "under the two alternative weight profiles; only the runner-up changes between A and C.",
    "Limitations: demand and accessibility are correlated (both rise with catchment population and stops), so coverage is "
    "effectively counted twice; route profiles are synthetic estimates; SDG indicators are model-based (see SDG_12_2). "
    "The interpretation above describes the base weights.",
]
for i, text in enumerate(interpretation, start=18):
    note(ws_res, i, text, 8)

# ==========================================================================
# 8. What_If (three weight scenarios)
# ==========================================================================
set_widths(ws_wi, [32, 14, 14, 14, 14, 11, 11, 11, 14, 11, 12, 10])
sheet_title(
    ws_wi,
    "What-If Analysis — Weight Scenarios",
    "Each scenario re-weights the same normalised scores from Scores. The Base row is linked to Decision_Model_Template; "
    "scenario weights in blue are editable. Every profile must total 100%.",
    12,
)
headers(ws_wi, 4, ["Scenario", "Resource efficiency", "Passenger demand", "Accessibility", "Operating cost",
                   "Route A", "Route B", "Route C", "Highest-ranked", "Runner-up", "Weight total", "Check"],
        height=32)
for i, scen in enumerate(SCEN_RESULTS):
    r = 5 + i
    cell(ws_wi, f"A{r}", scen["name"], font=F_BOLD, align=AL_WRAP)
    for j, col in enumerate(["B", "C", "D", "E"]):
        if SCENARIOS[i][1] is None:
            putf(ws_wi, f"{col}{r}", f"=Decision_Model_Template!$B${4 + j}", scen["weights"][j], fmt="0%", align=AL_CENTER)
        else:
            cell(ws_wi, f"{col}{r}", scen["weights"][j], font=F_INPUT, fmt="0%", align=AL_CENTER)
    for j, (key, col) in enumerate(zip(KEY, ["F", "G", "H"])):
        putf(ws_wi, f"{col}{r}", f"=SUMPRODUCT($B{r}:$E{r},Scores!$B${5 + j}:$E${5 + j})",
             scen["totals"][key], fmt="0.00")
    putf(ws_wi, f"I{r}", f"=INDEX($F$4:$H$4,MATCH(MAX(F{r}:H{r}),F{r}:H{r},0))",
         f"Route {scen['winner']}", font=F_BOLD, align=AL_CENTER)
    putf(ws_wi, f"J{r}", f"=INDEX($F$4:$H$4,MATCH(LARGE(F{r}:H{r},2),F{r}:H{r},0))",
         f"Route {scen['runner']}", align=AL_CENTER)
    putf(ws_wi, f"K{r}", f"=SUM(B{r}:E{r})", scen["sum"], fmt="0%", align=AL_CENTER)
    putf(ws_wi, f"L{r}", f'=IF(ROUND(K{r},4)=1,"OK","CHECK")', "OK", align=AL_CENTER)
    ws_wi.row_dimensions[r].height = 20

ws_wi.merge_cells("A9:L9")
winners = [s["winner"] for s in SCEN_RESULTS]
if len(set(winners)) == 1:
    robust_cached = (f"Winner unchanged in all {len(winners)} scenarios: Route {winners[0]}. "
                     "The recommendation is robust to these weight changes.")
else:
    robust_cached = "Winner changes across scenarios — see rows with a different Highest-ranked."
robust_formula = ('=IF(AND(I5=I6,I5=I7),"Winner unchanged in all "&COUNTA(I5:I7)&" scenarios: "&I5'
                  '&". The recommendation is robust to these weight changes.",'
                  '"Winner changes across scenarios — see rows with a different Highest-ranked.")')
putf(ws_wi, "A9", robust_formula, robust_cached, font=F_BOLD, align=AL_WRAP)
ws_wi.row_dimensions[9].height = 24

section(ws_wi, 11, "Interpretation — scenario results", 12)
scen_notes = []
for s in SCEN_RESULTS:
    w = "/".join(str(int(round(x * 100))) for x in s["weights"])
    w_str = "" if s["name"].startswith("Base") else f" ({w})"
    scen_notes.append(
        f"{s['name'].split(' (')[0]}{w_str}: Route {s['winner']} {s['totals'][s['winner']]:.2f}; "
        f"runner-up Route {s['runner']} {s['totals'][s['runner']]:.2f}."
    )
scen_notes.append(
    "Sensitivity conclusion: Route B ranks first under all three weight profiles, so the recommendation is not an "
    "artefact of the chosen weights. The order of Routes A and C below first place is weight-dependent "
    "(Route A is runner-up under Base and Cost-priority; Route C is runner-up under Accessibility-priority)."
)
for i, text in enumerate(scen_notes, start=12):
    note(ws_wi, i, text, 12)

note(ws_wi, 17,
     "Scenario weights are illustrative tests of the recommendation, not new evidence. To test other priorities, edit the "
     "blue weights in rows 6–7; all totals recalculate from the same Scores sheet.", 12)

dv_wi = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False,
                       showErrorMessage=True, errorTitle="Weight", error="Enter a weight between 0 and 1.")
ws_wi.add_data_validation(dv_wi)
dv_wi.add("B6:E7")

# ==========================================================================
# 9. SDG_12_2 (resource-efficiency indicators vs existing-feeder baseline)
# ==========================================================================
set_widths(ws_sdg, [46, 22, 15, 20, 11, 11, 11, 22, 22, 22])
sheet_title(
    ws_sdg,
    "SDG 12.2 Evaluation — Resource-Efficiency Indicators",
    "SDG Target 12.2 (sustainable management and efficient use of natural resources): compares each proposed route with "
    "a baseline of existing MRT feeder routes on four resource-efficiency indicators.",
    10,
)
ws_sdg.merge_cells("A4:J4")
cell(ws_sdg, "A4",
     f"Baseline = median of the {len(FEEDER_ROWS)} existing MRT feeder routes in feeder_benchmark.csv, modelled with the "
     "same assumptions (fuel efficiency 4.3 km/L, diesel RM 4.477/L, 2,000 persons per stop, 4.5% passenger generation, "
     "RM 100/vehicle-day, RM 0.30/km). It is a model-based comparison point, not observed route performance or a policy target.",
     align=AL_WRAP)
ws_sdg.row_dimensions[4].height = 30

headers(ws_sdg, 6, ["Indicator", "Unit", "Direction", "Baseline (existing feeder median)",
                    "Route A", "Route B", "Route C", "Route A vs baseline", "Route B vs baseline",
                    "Route C vs baseline"], height=44)
sdg_defs = [
    ("Fuel per passenger", "L / passenger", "Lower is better", "fuel_pax", "0.0000", "0.0000",
     lambda k: METRICS[k]["fuel_pax"]),
    ("Vehicle-km per 1,000 people served", "km / 1,000 persons", "Lower is better", "vkm_1000pop", "0.00", "0.00",
     lambda k: BASE_IND[k]["vkm_1000pop"]),
    ("Operating cost per passenger", "RM / passenger", "Lower is better", "cost_pax", "0.000", "0.000",
     lambda k: METRICS[k]["cost_pax"]),
    ("Coverage retained: population served per vehicle-km", "persons / km", "Higher is better", "pop_per_vkm",
     "0.0", "0.0", lambda k: BASE_IND[k]["pop_per_vkm"]),
]
for i, (name, unit, direction, bkey, fmt, r_fmt, fn) in enumerate(sdg_defs):
    r = 7 + i
    cell(ws_sdg, f"A{r}", name, font=F_BOLD, align=AL_WRAP)
    cell(ws_sdg, f"B{r}", unit, align=AL_WRAP)
    cell(ws_sdg, f"C{r}", direction, align=AL_WRAP)
    cell(ws_sdg, f"D{r}", BASELINE[bkey], fmt=fmt, align=AL_CENTER)
    for j, key in enumerate(KEY):
        col = get_column_letter(5 + j)   # E, F, G
        ir = IN_ROW[key]
        rr = AROW[key]
        if bkey == "fuel_pax":
            form = f"=Route_Alternatives!H{rr}"
            val = METRICS[key]["fuel_pax"]
        elif bkey == "vkm_1000pop":
            form = f"=Inputs!C{ir}*Inputs!E{ir}/Route_Alternatives!D{rr}*1000"
            val = BASE_IND[key]["vkm_1000pop"]
        elif bkey == "cost_pax":
            form = f"=Route_Alternatives!I{rr}"
            val = METRICS[key]["cost_pax"]
        else:
            form = f"=Route_Alternatives!D{rr}/(Inputs!C{ir}*Inputs!E{ir})"
            val = BASE_IND[key]["pop_per_vkm"]
        putf(ws_sdg, f"{col}{r}", form, val, fmt=r_fmt, align=AL_CENTER)
        comp_col = get_column_letter(8 + j)   # H, I, J
        comp_formula = (f'=IF($C{r}="Lower is better",IF({col}{r}<$D{r},"Improved","Worse"),'
                        f'IF({col}{r}>$D{r},"Improved","Worse"))&" ("&TEXT({col}{r}/$D{r}-1,"0.0%")&")"')
        pct = val / BASELINE[bkey] - 1.0
        better = val < BASELINE[bkey] if direction == "Lower is better" else val > BASELINE[bkey]
        comp_cached = f"{'Improved' if better else 'Worse'} ({pct * 100:.1f}%)"
        putf(ws_sdg, f"{comp_col}{r}", comp_formula, comp_cached, align=AL_CENTER)

section(ws_sdg, 12, "Trade-offs and interpretation (base assumptions)", 10)
fuel_b = METRICS["B"]["fuel_pax"]
vkm_b = BASE_IND["B"]["vkm_1000pop"]
cost_b = METRICS["B"]["cost_pax"]
cov_b = BASE_IND["B"]["pop_per_vkm"]
sdg_tradeoffs = [
    f"Route B has the best value on all four indicators: lowest fuel per passenger ({fuel_b:.4f} L, "
    f"{fuel_b / BASELINE['fuel_pax'] * 100 - 100:.1f}% vs baseline), lowest vehicle-km per 1,000 people served "
    f"({vkm_b:.2f} vehicle-km per 1,000 persons), lowest operating cost per passenger (RM {cost_b:.3f}) and highest coverage retained "
    f"({cov_b:.1f} persons per vehicle-km, +{cov_b / BASELINE['pop_per_vkm'] * 100 - 100:.1f}% vs baseline).",
    f"Trade-off: Route B's advantage comes from higher utilisation (2,250 passengers and 50,000 population served), not "
    f"from lower total resource use. It burns the most fuel in total ({METRICS['B']['fuel']:.2f} L/day vs "
    f"{METRICS['A']['fuel']:.2f} L for A and {METRICS['C']['fuel']:.2f} L for C) and costs the most per day "
    f"(RM {METRICS['B']['cost']:.2f}); it wins on per-passenger efficiency because that total is spread over more passengers.",
    f"Route A is the smallest and cheapest route and still beats the existing-feeder median on fuel per passenger "
    f"({METRICS['A']['fuel_pax']:.4f} L, {METRICS['A']['fuel_pax'] / BASELINE['fuel_pax'] * 100 - 100:.1f}%) and coverage "
    f"retained ({BASE_IND['A']['pop_per_vkm']:.1f} persons/km), but its operating cost per passenger is essentially equal "
    f"to the median (RM {METRICS['A']['cost_pax']:.3f}) and its coverage is lower than Route B's. Route C improves on the "
    f"baseline on all four indicators but is the weakest of the three on coverage retained "
    f"({BASE_IND['C']['pop_per_vkm']:.1f} persons/km, +{BASE_IND['C']['pop_per_vkm'] / BASELINE['pop_per_vkm'] * 100 - 100:.1f}%).",
    "Baseline / comparison point: existing MRT feeder median (n=91), modelled under the same assumptions; direction of "
    "improvement: lower fuel per passenger, lower vehicle-km per 1,000 people served, lower cost per passenger and higher "
    "coverage retained. All values are model-based estimates, not measured fuel logs or passenger counts.",
]
for i, text in enumerate(sdg_tradeoffs, start=13):
    note(ws_sdg, i, text, 10)

section(ws_sdg, 19, "SDG 12.2 statement, limitations and further evidence", 10)
sdg_limits = [
    "Contribution to SDG 12.2: the model supports Target 12.2 by estimating resource efficiency (fuel and vehicle-km per "
    "passenger / per 1,000 persons served) and coverage retained when comparing route alternatives. It does not claim "
    "that SDG 12.2 is achieved.",
    "Limitations: synthetic benchmark-anchored route profiles; single fleet fuel-efficiency benchmark (4.3 km/L); vehicle "
    "capital / lease costs excluded; district-level population only; passenger generation and density are assumption-driven; "
    "the existing-feeder baseline uses the same assumptions and is not a policy target.",
    "Evidence needed for a real deployment: automatic passenger counter counts, GPS / fuel logs per vehicle, household or "
    "travel surveys for catchment demand, validated walking catchment boundaries, and operating cost records including "
    "vehicle capital.",
    "Scope note: the model compares proposed alternatives against a modelled existing-feeder baseline; it cannot by itself "
    "verify real-world SDG impact or actual fuel savings.",
]
for i, text in enumerate(sdg_limits, start=20):
    note(ws_sdg, i, text, 10)

# ==========================================================================
# 10. Data_Preparation (sources, filters, processed outputs, baseline method)
# ==========================================================================
set_widths(ws_dp, [30, 70, 46])
sheet_title(
    ws_dp,
    "Data Preparation and Provenance",
    "Summary of the raw datasets, processing steps and processed outputs used by this workbook. Raw datasets are never modified.",
    3,
)
section(ws_dp, 4, "Raw datasets", 3)
headers(ws_dp, 5, ["Dataset", "Description / date range", "Used for"])
raw_rows = [
    ("ridership_headline.csv", "Daily public transport ridership, 2019-01-01 to 2026-11-30",
     "MRT line ridership context (ridership_summary.csv)"),
    ("gtfs_rapid_bus_kl", "GTFS Rapid KL Bus, 2020-04-01 to 2027-03-31",
     "Nearest Rapid KL bus stops (500 m walking threshold)"),
    ("gtfs_rapid_bus_mrtfeeder", "GTFS MRT Feeder Bus, 2026-12-18 to 2027-01-15",
     "Existing feeder route benchmark; feeder counts per station"),
    ("gtfs_rapid_rail_kl", "GTFS Rapid KL Rail, 2019-01-01 to 2026-12-31",
     "MRT / LRT station list and coordinates for gap analysis"),
    ("population_district.csv", "DOSM population by district, 2020 to 2026",
     f"Petaling district population ({PETALING_2026:,.1f} thousand, 2026) as context"),
    ("fuelprice.csv", "Historical Malaysian fuel prices, 2017-03-30 to 2026-12-17",
     "2026 mean diesel price (weekly 'level' series)"),
]
for i, (name, desc, used) in enumerate(raw_rows, start=6):
    cell(ws_dp, f"A{i}", name, font=F_BOLD, align=AL_WRAP)
    cell(ws_dp, f"B{i}", desc, align=AL_WRAP)
    cell(ws_dp, f"C{i}", used, align=AL_WRAP)
    ws_dp.row_dimensions[i].height = 20

section(ws_dp, 13, "Processing steps — 1_DataSets/5_ProcessedData/1_Scripts/process_data.py", 3)
headers(ws_dp, 14, ["Processed output", "Rows", "Preparation and use"])
processed_rows = [
    ("fuel_price_levels.csv", len(FUEL_ROWS),
     f"Keep series_type = 'level' only (change_weekly rows are price changes, not prices); 2026 mean "
     f"RM {DIESEL:.3f}/L (n={N_FUEL_2026}) → Assumptions!B5."),
    ("population_target.csv", len(POP_ROWS),
     f"Target districts only; sex=both, age=overall, ethnicity=overall to avoid double counting; Petaling 2026 = "
     f"{PETALING_2026:,.1f} thousand → Inputs study context."),
    ("feeder_benchmark.csv", len(FEEDER_ROWS),
     "One row per existing MRT feeder route: trips/day (typical service pattern), distinct stops and mean shape-polyline "
     "distance (3.93–34.96 km, 7–85 stops, 18–70 trips/day). Anchors for Route A (T808) and Route B (T811); its median "
     "is the SDG_12_2 baseline."),
    ("station_gap.csv", len(GAP_ROWS),
     f"Every MRT/LRT station: feeder routes (from trip_headsign), bus stops within 500 m and nearest stop by haversine "
     f"distance; gap = no feeder AND no bus stop within 500 m. {len(GAP_STATIONS)} gaps; Kwasa Damansara has "
     f"{KWASA['feeder_routes']} feeder routes, {KWASA['bus_stops_within_500m']} stops within 500 m and nearest stop "
     f"{KWASA['nearest_bus_stop_m']} m → Inputs study context."),
    ("ridership_summary.csv", len(RIDERSHIP_ROWS),
     "Annual mean daily ridership for MRT Kajang and Putrajaya lines; blank cells skipped (line not yet operating), "
     "never treated as zero."),
]
for i, (name, rows_n, prep) in enumerate(processed_rows, start=15):
    cell(ws_dp, f"A{i}", name, font=F_BOLD, align=AL_WRAP)
    cell(ws_dp, f"B{i}", rows_n, fmt="0", align=AL_CENTER)
    cell(ws_dp, f"C{i}", prep, align=AL_WRAP)
    ws_dp.row_dimensions[i].height = 44

section(ws_dp, 21, "Baseline derivation — SDG_12_2 (existing feeder median)", 3)
ws_dp.merge_cells("A22:C22")
cell(ws_dp, "A22",
     "Each existing feeder route in feeder_benchmark.csv is modelled with the same assumptions as the proposed routes: "
     "vehicle-km = distance × trips/day; fuel = vehicle-km ÷ 4.3; population = stops × 2,000; passengers = population × 0.045; "
     "operating cost = fuel × diesel price + 100 + vehicle-km × 0.30. The baseline is the median across all 91 routes for "
     "each indicator.", align=AL_WRAP)
ws_dp.row_dimensions[22].height = 34
headers(ws_dp, 23, ["Indicator", "Definition", f"Existing feeder median (n={len(FEEDER_ROWS)})"])
baseline_rows = [
    ("Fuel per passenger", "fuel ÷ daily passengers", BASELINE["fuel_pax"], "0.0000"),
    ("Vehicle-km per 1,000 people served", "vehicle-km ÷ population × 1,000", BASELINE["vkm_1000pop"], "0.00"),
    ("Operating cost per passenger", "operating cost ÷ daily passengers", BASELINE["cost_pax"], "0.000"),
    ("Coverage retained: population served per vehicle-km", "population ÷ vehicle-km", BASELINE["pop_per_vkm"], "0.0"),
]
for i, (name, definition, val, fmt) in enumerate(baseline_rows, start=24):
    cell(ws_dp, f"A{i}", name, font=F_BOLD, align=AL_WRAP)
    cell(ws_dp, f"B{i}", definition, align=AL_WRAP)
    cell(ws_dp, f"C{i}", round(val, 6), fmt=fmt, align=AL_CENTER)

section(ws_dp, 29, "Template alignment, data limitations and synthetic data", 3)
dp_notes = [
    "Template alignment: the course template's four criteria / weights (30/25/25/20) and Route_Alternatives columns are "
    "retained. Scores and Results replace the template's hard-coded Illustrative_Scores with live formulas.",
    "Demographic_Data: the template's zones are illustrative Johor sample data, not Kwasa Damansara. Zone-level demographic "
    "data for the Kwasa Damansara catchment is not available in the project datasets, so no zone data was fabricated. "
    "District population (Petaling 2026) is used as context; accessibility is measured by population served from route stops.",
    "Synthetic route data: Routes A, B and C are proposed (non-existing) services. Their characteristics are "
    "benchmark-anchored synthetic profiles (A ≈ T808, B ≈ T811, C = documented midpoint), labelled Synthetic in Inputs. "
    "They do not represent measured performance of existing routes.",
    "Provenance: raw datasets are read-only and never modified. All processed outputs are generated by process_data.py into "
    "1_DataSets/5_ProcessedData/2_UsefulData/.",
]
for i, text in enumerate(dp_notes, start=30):
    note(ws_dp, i, text, 3)

# ==========================================================================
# Page setup, save, cached values
# ==========================================================================
for ws in wb.worksheets:
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_view.showGridLines = False

wb.calculation.fullCalcOnLoad = True
wb.save(OUTPUT)
inject_cached_values(OUTPUT)

print(f"Written: {OUTPUT}")
print(f"  sheets: {', '.join(wb.sheetnames)}")
print(f"  diesel 2026 mean used: RM {DIESEL:.3f}/L (n={N_FUEL_2026})")
print("  weighted totals: " + ", ".join(f"Route {k} {TOTALS[k]:.2f}" for k in KEY))
print(f"  recommendation: Route {REC_ROUTE} ({REC_SCORE:.2f}); runner-up Route {RUNNER_UP} ({RUNNER_SCORE:.2f}); margin {MARGIN:.2f}")
print("  what-if winners: " + ", ".join(f"{s['name'].split(' (')[0]} -> {s['winner']} ({s['totals'][s['winner']]:.2f})"
                                         for s in SCEN_RESULTS))
print("  SDG baseline medians: " + ", ".join(f"{k}={v:.4f}" for k, v in BASELINE.items()))
