#!/usr/bin/env python3
"""
OPTIMA — Excel Decision Model Builder
=====================================

Generates OPTIMA_Decision_Model.xlsx in this folder.

The workbook implements a Weighted Sum Model (WSM) comparing three
proposed feeder-bus route alternatives (A/B/C) serving the Kwasa Damansara
MRT interchange. Eight sheets:

    Overview            purpose, method, sheet guide, provenance, legend
    Inputs              route characteristics + study context
    Assumptions         every parameter, typed Collected / Benchmark /
                        Assumption, each with a source
    Derived_Metrics     vehicle-km, fuel, costs, coverage, demand
    Criteria_Weights    four criteria, weights, direction, justification
    Scores              min-max normalisation to 0-100, direction-aware
    Results             WSM totals, rank (RANK), recommendation (INDEX/MATCH)
    What_If             three weight profiles tested on the same scores

Conventions (stated on the Overview sheet):
    blue font  = editable input or assumption
    black font = formula — do not overwrite

Only classic Excel functions are used (IF, MAX, MIN, SUM, SUMPRODUCT,
RANK, INDEX, MATCH, LARGE) so the file opens and recalculates cleanly in
Excel, LibreOffice and Google Sheets.

Run:  python3 build_excel.py
"""

import csv
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------
# Paths
# --------------------------------------------------------------------------
HERE = Path(__file__).resolve().parent
PROJECT_ROOT = HERE.parent
FUEL_CSV = (
    PROJECT_ROOT / "1_DataSets" / "5_ProcessedData" / "2_UsefulData" / "fuel_price_levels.csv"
)
OUTPUT = HERE / "OPTIMA_Decision_Model.xlsx"

# --------------------------------------------------------------------------
# Style constants
# --------------------------------------------------------------------------
NAVY = "1F4E5F"
THIN = Side(style="thin", color="B7B7B7")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

F_TITLE = Font(bold=True, size=14, color=NAVY)
F_SECTION = Font(bold=True, size=11, color=NAVY)
F_HEADER = Font(bold=True, size=10, color="FFFFFF")
F_BODY = Font(size=10)
F_INPUT = Font(size=10, color="0070C0")      # blue = editable input
F_NOTE = Font(size=9, italic=True, color="595959")
F_BOLD = Font(bold=True, size=10)
F_BOLD_NAVY = Font(bold=True, size=11, color=NAVY)

FILL_HEADER = PatternFill("solid", fgColor=NAVY)
FILL_HIGHLIGHT = PatternFill("solid", fgColor="DDEBF7")
FILL_SECTION = PatternFill("solid", fgColor="F2F2F2")

AL_HEADER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_WRAP = Alignment(vertical="top", wrap_text=True)
AL_TOP = Alignment(vertical="top")


def title(ws, text, subtitle=None):
    """Sheet title (and optional italic subtitle) on rows 1-2."""
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = F_NOTE


def header_row(ws, row, headers, height=32):
    """Write a styled header row starting at column A."""
    for col, text in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=text)
        cell.font = F_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = AL_HEADER
        cell.border = BORDER
    ws.row_dimensions[row].height = height


def section(ws, row, text):
    """Bold section heading with a light background."""
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = F_BOLD_NAVY
    cell.fill = FILL_SECTION


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def style_cell(cell, *, input_value=False, fmt=None, border=True, wrap=False):
    """Apply the house style to a body cell."""
    cell.font = F_INPUT if input_value else F_BODY
    if border:
        cell.border = BORDER
    if fmt:
        cell.number_format = fmt
    if wrap:
        cell.alignment = AL_WRAP
    return cell


def landscape(ws):
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


# --------------------------------------------------------------------------
# Assumption values read from processed data
# --------------------------------------------------------------------------
def mean_diesel_2026():
    """Mean 2026 weekly diesel price (series_type=level) from our processed CSV."""
    prices = []
    with open(FUEL_CSV, newline="", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            if row["date"].startswith("2026"):
                prices.append(float(row["diesel_rm_per_litre"]))
    return round(sum(prices) / len(prices), 3), len(prices)


DIESEL_PRICE, DIESEL_N = mean_diesel_2026()

# Route data — anchored to observed feeder routes (feeder_benchmark.csv)
ROUTES = [
    # label, description, distance km, stops, trips/day, benchmark anchor
    ("A", "Short — direct link from the nearest residential section to the station",
     4.0, 10, 38, "Route T808 profile (3.93 km, 10 stops, 38 trips)"),
    ("B", "Long — extended route through additional township sections",
     12.0, 25, 31, "Route T811 profile (11.82 km, 25 stops, 31 trips)"),
    ("C", "Balanced — serves core sections with a partial loop",
     8.0, 17, 34, "Midpoint of A and B"),
]

wb = Workbook()

# ==========================================================================
# 1. Overview
# ==========================================================================
ws = wb.active
ws.title = "Overview"
set_widths(ws, [28, 104])
title(ws, "OPTIMA — Public Transport Route Decision Support System",
      "Excel Decision Model · Kwasa Damansara feeder-route study · BIT30303 Decision Support System")

rows = [
    ("Purpose", None),
    (None, "Compares three proposed feeder-bus route alternatives (A, B, C) serving the "
           "Kwasa Damansara MRT interchange using a Weighted Sum Model (WSM). The model "
           "normalises each criterion to a 0–100 score, applies user-defined weights, "
           "and produces a total score, a ranking and a recommendation, together with a "
           "weight-sensitivity (what-if) analysis."),
    ("Method summary", None),
    (None, "1. Route characteristics (Inputs) are combined with stated parameters "
           "(Assumptions) to derive operating and service metrics (Derived_Metrics). "
           "2. Each criterion is min–max normalised to 0–100 across the three "
           "alternatives, with scoring direction applied (cost criteria inverted) so that "
           "100 always means 'best'. "
           "3. Total score = Σ (weight × normalised score). "
           "4. The highest total is ranked first and flagged as recommended. "
           "5. What_If re-runs the calculation under alternative weight profiles."),
    ("How to use", None),
    (None, "• Edit cells shown in BLUE font only (Inputs, Assumptions, Criteria_Weights, "
           "What_If scenario weights).\n"
           "• BLACK cells are formulas — overwriting them breaks the model.\n"
           "• Changing any weight recalculates Scores → Results → What_If automatically.\n"
           "• Always read the What_If interpretation before quoting the recommendation."),
    ("Sheet guide", None),
    ("Inputs", "Study context and the three route alternatives (distance, stops, trips/day)."),
    ("Assumptions", "Every parameter with unit, data type and source."),
    ("Derived_Metrics", "Vehicle-km, fuel, operating cost, population served, demand."),
    ("Criteria_Weights", "Four criteria, weights, scoring direction, justification."),
    ("Scores", "Normalised 0–100 criterion scores (min–max, direction-aware)."),
    ("Results", "Weighted totals, ranking and the recommended route."),
    ("What_If", "Three weight profiles tested against the same scores."),
    ("Data provenance", None),
    (None, "Collected data — ridership_headline.csv, GTFS feeds (data.gov.my / Prasarana), "
           "population_district.csv (DOSM), fuelprice.csv (data.gov.my).\n"
           "Processed data — 1_DataSets/5_ProcessedData/2_UsefulData/, generated by "
           "process_data.py (raw data never modified).\n"
           "Published benchmark — bus fuel efficiency 4.3 km/L: IRDA, 'Decarbonized "
           "Transportation in Malaysia' (2022), Transit Link Johor Bahru 2019 fleet.\n"
           "Documented assumptions — catchment, density, passenger rate, driver and "
           "maintenance costs: see Assumptions sheet."),
    ("Legend", None),
    (None, "Blue font = editable input or assumption   ·   Black font = formula (calculated)"),
    ("Academic note", None),
    (None, "All values are labelled Collected data, Published benchmark or Documented "
           "assumption. Route characteristics are benchmark-anchored estimates for proposed "
           "(non-existing) services. No value in this workbook is presented as measured "
           "route-specific performance."),
]

r = 4
for left, right in rows:
    if left and right is None:                      # section heading
        section(ws, r, left)
        ws.cell(row=r, column=1).border = BORDER
        ws.cell(row=r, column=2).border = BORDER
    elif left is None:                              # body paragraph
        c = ws.cell(row=r, column=1, value=right)
        c.font = F_BODY
        c.alignment = AL_WRAP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        ws.row_dimensions[r].height = max(30, 14 * (right.count("\n") + 1 + len(right) // 115))
    else:                                           # sheet-guide entry
        c1 = ws.cell(row=r, column=1, value=left)
        c1.font = F_BOLD
        c1.border = BORDER
        c2 = ws.cell(row=r, column=2, value=right)
        c2.font = F_BODY
        c2.alignment = AL_WRAP
        c2.border = BORDER
    r += 1

c = ws.cell(row=r + 1, column=1,
            value="Group project · BIT30303 Decision Support System · "
                  "prepared for submission, 21 December 2026")
c.font = F_NOTE

# ==========================================================================
# 2. Inputs
# ==========================================================================
ws = wb.create_sheet("Inputs")
set_widths(ws, [9, 48, 13, 11, 12, 44, 27])
title(ws, "Route Alternative Inputs",
      "Blue cells are editable. All three routes are proposed services — "
      "they do not currently exist.")

section(ws, 4, "Study context")
context = [
    ("Study area", "Kwasa Damansara MRT interchange (KG04 / PY01) — Petaling district, Selangor"),
    ("First/last-mile gap", "0 feeder routes and 0 Rapid KL bus stops within 500 m "
                            "(nearest stop 590 m) — station_gap.csv, 1 of 13 flagged gap stations"),
    ("District population (2026)", "2,382 thousand persons — population_target.csv (DOSM)"),
]
for i, (k, v) in enumerate(context, start=5):
    style_cell(ws.cell(row=i, column=1, value=k)).font = F_BOLD
    c = ws.cell(row=i, column=2, value=v)
    c.font = F_BODY
    c.alignment = AL_WRAP
    ws.merge_cells(start_row=i, start_column=2, end_row=i, end_column=7)
    ws.row_dimensions[i].height = 26

section(ws, 9, "Route characteristics")
header_row(ws, 10, ["Route", "Description", "Distance (km)", "Bus stops",
                    "Trips per day", "Benchmark anchor", "Data type"])
for i, (label, desc, dist, stops, trips, anchor) in enumerate(ROUTES, start=11):
    style_cell(ws.cell(row=i, column=1, value=label)).font = F_BOLD
    style_cell(ws.cell(row=i, column=2, value=desc), wrap=True)
    style_cell(ws.cell(row=i, column=3, value=dist), input_value=True, fmt="0.0")
    style_cell(ws.cell(row=i, column=4, value=stops), input_value=True, fmt="0")
    style_cell(ws.cell(row=i, column=5, value=trips), input_value=True, fmt="0")
    style_cell(ws.cell(row=i, column=6, value=anchor), wrap=True)
    style_cell(ws.cell(row=i, column=7, value="Benchmark-anchored estimate"), wrap=True)
    ws.row_dimensions[i].height = 30

note = ws.cell(row=15, column=1,
               value="Characteristics are anchored to observed feeder routes in "
                     "feeder_benchmark.csv (91 routes: 3.9–35.0 km, 7–85 stops, "
                     "18–70 trips per day). Route A ≈ T808, Route B ≈ T811, "
                     "Route C is the midpoint.")
note.font = F_NOTE
note.alignment = AL_WRAP
ws.merge_cells(start_row=15, start_column=1, end_row=15, end_column=7)
ws.row_dimensions[15].height = 28

# ==========================================================================
# 3. Assumptions
# ==========================================================================
ws = wb.create_sheet("Assumptions")
set_widths(ws, [31, 13, 17, 23, 80])
title(ws, "Assumptions and Parameters",
      "Every parameter used by the model, with unit, data type and source. "
      "Blue cells are editable.")

header_row(ws, 3, ["Parameter", "Value", "Unit", "Type", "Source / justification"])
assumptions = [
    ("Fuel efficiency", 4.3, "km/L", "Published benchmark",
     "IRDA (2022) 'Decarbonized Transportation in Malaysia' — Transit Link "
     "Johor Bahru 2019: 5,015,634 km ÷ 1,181,448 L", "0.0", True),
    ("Diesel price, 2026 mean", DIESEL_PRICE, "RM / litre", "Collected data",
     f"data.gov.my fuelprice.csv — mean of weekly series_type=level prices in "
     f"2026 (n={DIESEL_N}); see fuel_price_levels.csv", "0.00", True),
    ("Catchment area per stop", 0.5, "km²", "Documented assumption",
     "400 m walking radius around a stop: π × 0.4² ≈ 0.50 km²", "0.00", True),
    ("Residential density in catchment", 4000, "persons / km²", "Documented assumption",
     "Order-of-magnitude suburban township density; DOSM district figures are "
     "district-wide averages and cannot be used directly", "#,##0", True),
    ("Population served per stop", "=B6*B7", "persons", "Derived",
     "Catchment area × residential density — recalculates if either changes",
     "#,##0", False),
    ("Passenger generation rate", 0.045, "share per day", "Documented assumption",
     "Daily passengers as a share of the catchment population; consistent with "
     "the demand ratios implied in the assignment template", "0.0%", True),
    ("Driver cost", 100, "RM / vehicle-day", "Documented assumption",
     "Simplified daily driver cost; single-vehicle operation assumed "
     "(see Vehicles per route)", "0", True),
    ("Maintenance cost", 0.30, "RM / vehicle-km", "Documented assumption",
     "Simplified per-km maintenance allowance", "0.00", True),
    ("Vehicles per route", 1, "vehicles", "Documented assumption",
     "Simplification — fleet sizing from cycle time and headway is out of "
     "scope for this model", "0", True),
]
for i, (param, value, unit, kind, source, fmt, is_input) in enumerate(assumptions, start=4):
    style_cell(ws.cell(row=i, column=1, value=param)).font = F_BOLD
    style_cell(ws.cell(row=i, column=2, value=value), input_value=is_input, fmt=fmt)
    style_cell(ws.cell(row=i, column=3, value=unit))
    style_cell(ws.cell(row=i, column=4, value=kind))
    style_cell(ws.cell(row=i, column=5, value=source), wrap=True)
    ws.row_dimensions[i].height = 30

legend = ws.cell(row=14, column=1,
                 value="Type labels: Collected data = downloaded source file · "
                       "Published benchmark = externally published figure · "
                       "Documented assumption = stated simplification · "
                       "Derived = calculated from other rows.")
legend.font = F_NOTE
legend.alignment = AL_WRAP
ws.merge_cells(start_row=14, start_column=1, end_row=14, end_column=5)
ws.row_dimensions[14].height = 28

# ==========================================================================
# 4. Derived_Metrics
# ==========================================================================
ws = wb.create_sheet("Derived_Metrics")
set_widths(ws, [9, 16, 13, 16, 17, 19, 19, 17, 16, 20, 20])
title(ws, "Derived Metrics",
      "Every value below is a formula — editing Inputs or Assumptions "
      "recalculates this sheet automatically.")

header_row(ws, 4, ["Route", "Vehicle-km / day", "Fuel (L / day)",
                   "Fuel cost (RM / day)", "Driver cost (RM / day)",
                   "Maintenance (RM / day)", "Operating cost (RM / day)",
                   "Population served", "Daily passengers",
                   "Fuel per passenger (L)", "Cost per passenger (RM)"])
for i in range(3):                       # rows 5-7 ← Inputs rows 11-13
    r = 5 + i
    src = 11 + i
    style_cell(ws.cell(row=r, column=1, value=f"=Inputs!A{src}")).font = F_BOLD
    formulas = [
        f"=Inputs!C{src}*Inputs!E{src}",                 # vehicle-km
        f"=B{r}/Assumptions!$B$4",                       # fuel litres
        f"=C{r}*Assumptions!$B$5",                       # fuel cost
        "=Assumptions!$B$10*Assumptions!$B$12",          # driver cost
        f"=B{r}*Assumptions!$B$11",                      # maintenance
        f"=D{r}+E{r}+F{r}",                              # operating cost
        f"=Inputs!D{src}*Assumptions!$B$8",              # population served
        f"=H{r}*Assumptions!$B$9",                       # daily passengers
        f"=C{r}/I{r}",                                   # fuel per passenger
        f"=G{r}/I{r}",                                   # cost per passenger
    ]
    fmts = ["#,##0", "0.00", "0.00", "0.00", "0.00", "0.00",
            "#,##0", "#,##0", "0.000", "0.00"]
    for col, (f, fmt) in enumerate(zip(formulas, fmts), start=2):
        style_cell(ws.cell(row=r, column=col, value=f), fmt=fmt)

# ==========================================================================
# 5. Criteria_Weights
# ==========================================================================
ws = wb.create_sheet("Criteria_Weights")
set_widths(ws, [31, 11, 17, 27, 74])
title(ws, "Decision Criteria and Weights",
      "Blue cells are editable — Scores, Results and What_If recalculate "
      "when weights change.")

header_row(ws, 3, ["Criterion", "Weight", "Scoring direction",
                   "Measure used", "Justification"])
criteria = [
    ("Resource efficiency", 0.30, "Lower is better", "Fuel per passenger (L)",
     "Largest weight: resource efficiency is the focus of the assignment's "
     "illustrative weighting and of SDG 12.2 (efficient use of natural resources)."),
    ("Passenger demand", 0.25, "Higher is better", "Daily passengers",
     "The route should respond to demand; persistently low ridership wastes "
     "capacity, while very high load may indicate overcrowding risk."),
    ("Accessibility / service coverage", 0.25, "Higher is better", "Population served",
     "Coverage of residential population supports first/last-mile access to the "
     "rail interchange — the core problem identified in the gap analysis."),
    ("Operating cost", 0.20, "Lower is better", "Operating cost (RM / day)",
     "Lower cost is preferable provided minimum service needs are met; held "
     "lowest so that coverage and demand are not sacrificed for cost alone."),
]
for i, (name, weight, direction, measure, why) in enumerate(criteria, start=4):
    style_cell(ws.cell(row=i, column=1, value=name)).font = F_BOLD
    style_cell(ws.cell(row=i, column=2, value=weight), input_value=True, fmt="0%")
    style_cell(ws.cell(row=i, column=3, value=direction))
    style_cell(ws.cell(row=i, column=4, value=measure), wrap=True)
    style_cell(ws.cell(row=i, column=5, value=why), wrap=True)
    ws.row_dimensions[i].height = 34

style_cell(ws.cell(row=8, column=1, value="Total")).font = F_BOLD
style_cell(ws.cell(row=8, column=2, value="=SUM(B4:B7)"), fmt="0%").font = F_BOLD
c = ws.cell(row=8, column=5, value='=IF(B8=1,"OK — weights total 100%",'
                                   '"ERROR — weights must total 100%")')
c.font = F_BOLD
c.border = BORDER

note = ws.cell(row=10, column=1,
               value="Weights follow the assignment's illustrative set "
                     "(30/25/25/20) and are justified above. The What_If sheet "
                     "tests two alternative profiles.")
note.font = F_NOTE
note.alignment = AL_WRAP
ws.merge_cells(start_row=10, start_column=1, end_row=10, end_column=5)

# ==========================================================================
# 6. Scores
# ==========================================================================
ws = wb.create_sheet("Scores")
set_widths(ws, [9, 21, 19, 17, 19])
title(ws, "Normalised Criterion Scores (0–100)",
      "Min–max normalisation across the three alternatives. Cost criteria "
      "are inverted so that 100 always means 'best': "
      "lower-is-better score = (max − x) / (max − min) × 100; "
      "higher-is-better score = (x − min) / (max − min) × 100.")

header_row(ws, 4, ["Route", "Resource efficiency", "Passenger demand",
                   "Accessibility", "Operating cost"])
# (source column on Derived_Metrics, cost_type?)
score_spec = [("J", True), ("I", False), ("H", False), ("G", True)]
for i in range(3):                       # rows 5-7
    r = 5 + i
    style_cell(ws.cell(row=r, column=1, value=f"=Inputs!A{11+i}")).font = F_BOLD
    for col, (src_col, cost_type) in enumerate(score_spec, start=2):
        rng = f"Derived_Metrics!${src_col}$5:${src_col}$7"
        x = f"Derived_Metrics!{src_col}{r}"
        mx, mn = f"MAX({rng})", f"MIN({rng})"
        if cost_type:
            expr = f"({mx}-{x})/({mx}-{mn})*100"
        else:
            expr = f"({x}-{mn})/({mx}-{mn})*100"
        formula = f"=IF({mx}={mn},100,{expr})"
        style_cell(ws.cell(row=r, column=col, value=formula), fmt="0.0")

# ==========================================================================
# 7. Results
# ==========================================================================
ws = wb.create_sheet("Results")
set_widths(ws, [9, 21, 17, 16, 17, 21, 8, 16])
title(ws, "WSM Results and Ranking",
      "Total score = Σ (weight × normalised score). Weights from "
      "Criteria_Weights, scores from Scores.")

header_row(ws, 4, ["Route", "Resource efficiency", "Passenger demand",
                   "Accessibility", "Operating cost", "Total weighted score",
                   "Rank", "Status"])
for i in range(3):                       # rows 5-7
    r = 5 + i
    sr = 5 + i                          # matching row on Scores
    style_cell(ws.cell(row=r, column=1, value=f"=Inputs!A{11+i}")).font = F_BOLD
    for col, wrow in zip(range(2, 6), range(4, 8)):
        style_cell(ws.cell(row=r, column=col,
                           value=f"=Criteria_Weights!$B${wrow}*Scores!{get_column_letter(col)}{sr}"),
                   fmt="0.00")
    style_cell(ws.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})"), fmt="0.00").font = F_BOLD
    # rank by COUNTIF (equivalent to RANK, and supported by every tool)
    style_cell(ws.cell(row=r, column=7,
                       value=f'=COUNTIF($F$5:$F$7,">"&F{r})+1'),
               fmt="0").font = F_BOLD
    c = ws.cell(row=r, column=8, value=f'=IF(F{r}=MAX($F$5:$F$7),"RECOMMENDED","")')
    c.font = F_BOLD
    c.border = BORDER
    c.alignment = Alignment(horizontal="center")

section(ws, 9, "Recommendation")
style_cell(ws.cell(row=10, column=1, value="Recommended route")).font = F_BOLD
rec = ws.cell(row=10, column=2, value="=INDEX($A$5:$A$7,MATCH(MAX($F$5:$F$7),$F$5:$F$7,0))")
rec.font = Font(bold=True, size=12, color=NAVY)
rec.fill = FILL_HIGHLIGHT
rec.border = BORDER
rec.alignment = Alignment(horizontal="center")
ws.merge_cells(start_row=10, start_column=2, end_row=10, end_column=3)
c = ws.cell(row=10, column=4,
            value="=INDEX($F$5:$F$7,MATCH(MAX($F$5:$F$7),$F$5:$F$7,0))")
style_cell(c, fmt="0.00").font = F_BOLD
c.fill = FILL_HIGHLIGHT
ws.cell(row=10, column=5, value="(total score)").font = F_NOTE

# ==========================================================================
# 8. What_If
# ==========================================================================
ws = wb.create_sheet("What_If")
set_widths(ws, [27, 19, 18, 16, 17, 14, 14, 14, 17, 14, 14])
title(ws, "What-If Analysis: Weight Scenarios",
      "Three weight profiles tested against the same normalised scores. "
      "Row 5 is linked to Criteria_Weights — edit those cells and row 5 "
      "updates. All profiles must total 100%.")

header_row(ws, 4, ["Scenario", "Resource efficiency", "Passenger demand",
                   "Accessibility", "Operating cost", "Route A",
                   "Route B", "Route C", "Highest-ranked",
                   "Runner-up", "Weight total"])
scenarios = [
    # name, weights (None = linked to Criteria_Weights), is_input
    ("Base (linked to Criteria_Weights)", None, False),
    ("Cost-priority", (0.25, 0.20, 0.20, 0.35), True),
    ("Accessibility-priority", (0.25, 0.25, 0.35, 0.15), True),
]
for i, (name, weights, is_input) in enumerate(scenarios, start=5):
    style_cell(ws.cell(row=i, column=1, value=name)).font = F_BOLD
    for j in range(4):                  # weights in columns B-E
        if weights is None:
            f = f"=Criteria_Weights!$B${4+j}"
            style_cell(ws.cell(row=i, column=2 + j, value=f), fmt="0%")
        else:
            style_cell(ws.cell(row=i, column=2 + j, value=weights[j]),
                       input_value=is_input, fmt="0%")
    # totals: SUMPRODUCT(scenario weights, each route's score row)
    for j in range(3):                  # columns F-H ← Scores rows 5-7
        col = 6 + j
        sr = 5 + j
        style_cell(ws.cell(row=i, column=col,
                           value=f"=SUMPRODUCT($B{i}:$E{i},Scores!$B${sr}:$E${sr})"),
                   fmt="0.00")
    style_cell(ws.cell(row=i, column=9,
                       value=f'=INDEX($F$4:$H$4,MATCH(MAX(F{i}:H{i}),F{i}:H{i},0))')
               ).font = F_BOLD
    style_cell(ws.cell(row=i, column=10,
                       value=f'=INDEX($F$4:$H$4,MATCH(LARGE(F{i}:H{i},2),F{i}:H{i},0))'))
    style_cell(ws.cell(row=i, column=11, value=f"=SUM(B{i}:E{i})"), fmt="0%")

section(ws, 9, "Interpretation")
interpretation = [
    "Route B ranks first under all three weight profiles — the recommendation "
    "is not an artefact of the chosen weights.",
    "The runner-up position is weight-dependent: Route A places second under the "
    "base and cost-priority profiles, while Route C places second under the "
    "accessibility-priority profile.",
    "Sensitivity conclusion: selecting Route B is robust to reasonable changes "
    "in priorities; the ordering of Routes A and C is not. Any change to "
    "Inputs or Assumptions re-runs this analysis automatically.",
]
for i, text in enumerate(interpretation, start=10):
    c = ws.cell(row=i, column=1, value=f"• {text}")
    c.font = F_BODY
    c.alignment = AL_WRAP
    ws.merge_cells(start_row=i, start_column=1, end_row=i, end_column=11)
    ws.row_dimensions[i].height = 30

for sheet in wb.worksheets:
    landscape(sheet)

wb.save(OUTPUT)
print(f"Written: {OUTPUT}")
print(f"  diesel price used: RM {DIESEL_PRICE}/L (2026 mean, n={DIESEL_N})")
print(f"  sheets: {', '.join(s.title for s in wb.worksheets)}")
