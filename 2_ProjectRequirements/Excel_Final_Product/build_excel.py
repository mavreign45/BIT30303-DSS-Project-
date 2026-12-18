#!/usr/bin/env python3
"""
OPTIMA — Excel Decision Model Builder (rubric-aligned rebuild)
==============================================================

Builds OPTIMA_Decision_Model.xlsx in this folder.

The workbook is the BIT30303 spreadsheet decision model: a Weighted Sum Model
(WSM) comparing three proposed feeder-bus route alternatives (A/B/C) for the
Kwasa Damansara MRT interchange.

Sheets
------
    Overview            purpose, Simon-model map, rubric map, sheet guide,
                        provenance, planner controls
    Dashboard           one-page DSS screen with cards and four charts
    Inputs              study context and route characteristics (synthetic)
    Assumptions         every parameter: value, unit, type, source
    Derived_Metrics     fleet, fuel, cost, coverage, load factor (formulas)
    Criteria_Weights    template Criterion | Weight pair + direction + why
    Scores              min-max or ratio-to-best scores; LF trapezoid;
                        composite accessibility; identical-column check
    Constraints         pass/fail per route; feasibility
    Results             weighted totals, rank, feasible flag, recommendation
    What_If             11-scenario engine, cost-weight sweep, robustness
    SDG_12_2            baselines, indicators, evidence strength
    Demographic_Data    course template's 12 Johor zones (method reference)
    Route_Alternatives  template headers, filled by formula from Derived_Metrics
    Data_Gap            station_gap.csv (147 rows) + COUNTIF checks
    Data_Feeders        feeder_benchmark.csv (91 rows) + baseline helper columns
    Data_Fuel           fuel_price_levels.csv (492 rows) + AVERAGEIFS 2026
    Data_Population     Petaling 2020-2026 + 2026 age profile
    Data_Ridership      annual MRT line ridership + plausibility check

Conventions
-----------
blue font  = editable input or assumption
black font = formula (do not overwrite)

Only classic functions supported by Excel, LibreOffice and Google Sheets are
used (IF, MAX, MIN, SUM, SUMPRODUCT, INDEX, MATCH, LARGE, COUNTIF, COUNTIFS,
AVERAGEIFS, MEDIAN, ROUNDUP, CHOOSE, PI, ABS, SUMIF, TEXT, YEAR).

Run from the repository root:
    python3 2_ProjectRequirements/Excel_Final_Product/build_excel.py
"""

from __future__ import annotations

import csv
import json
from collections import defaultdict
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

# --------------------------------------------------------------------------
# Paths — walk upward to the folder that contains 1_DataSets so the script
# works from the repository root or from its own folder.
# --------------------------------------------------------------------------
HERE = Path(__file__).resolve().parent
ROOT = next((p for p in [HERE, *HERE.parents] if (p / "1_DataSets").is_dir()), None)
if ROOT is None:
    raise SystemExit("ERROR: could not find the '1_DataSets' folder above this script.")
DATA_DIR = ROOT / "1_DataSets" / "5_ProcessedData" / "2_UsefulData"
RAW_DIR = ROOT / "1_DataSets"
OUTPUT = HERE / "OPTIMA_Decision_Model.xlsx"
SCREENS = HERE / "screens"

# --------------------------------------------------------------------------
# Data loaded once (read-only). Raw datasets are never modified.
# --------------------------------------------------------------------------
def load_csv(path: Path) -> list[dict]:
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def load_rows(name: str) -> list[dict]:
    return load_csv(DATA_DIR / name)


GAP_ROWS = load_rows("station_gap.csv")
FEEDER_ROWS = load_rows("feeder_benchmark.csv")
FUEL_ROWS = load_rows("fuel_price_levels.csv")
POP_ROWS = load_rows("population_target.csv")
RIDERSHIP_ROWS = load_rows("ridership_summary.csv")

FUEL_2026 = [float(r["diesel_rm_per_litre"]) for r in FUEL_ROWS if r["date"].startswith("2026")]

# Petaling population series and 2026 age profile (from processed + raw DOSM file)
PETALING_SERIES = sorted(
    [(r["date"][:4], float(r["population_thousands"])) for r in POP_ROWS if r["district"] == "Petaling"]
)
POP_RAW_PATH = RAW_DIR / "3_Population" / "population_district.csv"
PETALING_AGE_2026: list[tuple[str, float]] = []
if POP_RAW_PATH.exists():
    AGE_ORDER = [
        "0-4", "5-9", "10-14", "15-19", "20-24", "25-29", "30-34", "35-39",
        "40-44", "45-49", "50-54", "55-59", "60-64", "65-69", "70-74",
        "75-79", "80-84", "85+",
    ]
    age_map = {}
    for row in load_csv(POP_RAW_PATH):
        if (
            row["district"] == "Petaling"
            and row["date"] == "2026-01-01"
            and row["sex"] == "both"
            and row["ethnicity"] == "overall"
            and row["age"] in AGE_ORDER
        ):
            age_map[row["age"]] = float(row["population"])
    PETALING_AGE_2026 = [(a, age_map[a]) for a in AGE_ORDER if a in age_map]

# --------------------------------------------------------------------------
# Style constants
# --------------------------------------------------------------------------
NAVY = "1F4E5F"
TEAL = "0D9488"
ORANGE = "C55A11"
GREEN_BG = "E2EFDA"
RED_BG = "FFC7CE"
AMBER_BG = "FFEB9C"
GREY_BG = "F2F2F2"
BLUE_TEXT = "0070C0"
RED_TEXT = "9C0006"
GREEN_TEXT = "375623"

THIN = Side(style="thin", color="B7B7B7")
MED = Side(style="medium", color=NAVY)
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

F_TITLE = Font(bold=True, size=14, color=NAVY)
F_SUB = Font(italic=True, size=9, color="595959")
F_SECTION = Font(bold=True, size=11, color=NAVY)
F_HEADER = Font(bold=True, size=10, color="FFFFFF")
F_BODY = Font(size=10)
F_INPUT = Font(size=10, color=BLUE_TEXT)          # blue = editable input
F_INPUT_BOLD = Font(size=10, color=BLUE_TEXT, bold=True)
F_NOTE = Font(size=9, italic=True, color="595959")
F_BOLD = Font(bold=True, size=10)
F_BOLD_NAVY = Font(bold=True, size=11, color=NAVY)
F_BIG = Font(bold=True, size=24, color=NAVY)
F_MED = Font(bold=True, size=14, color=NAVY)
F_OK = Font(bold=True, size=10, color=GREEN_TEXT)
F_BAD = Font(bold=True, size=10, color=RED_TEXT)

FILL_HEADER = PatternFill("solid", fgColor=NAVY)
FILL_HIGHLIGHT = PatternFill("solid", fgColor="DDEBF7")
FILL_SECTION = PatternFill("solid", fgColor=GREY_BG)
FILL_CARD = PatternFill("solid", fgColor="EAF1F5")
FILL_OK = PatternFill("solid", fgColor=GREEN_BG)
FILL_BAD = PatternFill("solid", fgColor=RED_BG)
FILL_AMBER = PatternFill("solid", fgColor=AMBER_BG)
FILL_TEMPLATE = PatternFill("solid", fgColor="FCE4D6")

AL_HEADER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_WRAP = Alignment(vertical="top", wrap_text=True)
AL_TOP = Alignment(vertical="top")
AL_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
AL_RIGHT = Alignment(horizontal="right")


def title(ws, text, subtitle=None):
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = F_SUB
        ws["A2"].alignment = Alignment(vertical="top", wrap_text=False)


def header_row(ws, row, headers, height=32, start_col=1, fill=FILL_HEADER, font=F_HEADER):
    for col, text in enumerate(headers, start=start_col):
        cell = ws.cell(row=row, column=col, value=text)
        cell.font = font
        cell.fill = fill
        cell.alignment = AL_HEADER
        cell.border = BORDER
    if height:
        ws.row_dimensions[row].height = height


def section(ws, row, text, last_col=None, fill=FILL_SECTION):
    cell = ws.cell(row=row, column=1, value=text)
    cell.font = F_BOLD_NAVY
    cell.fill = fill
    if last_col:
        for c in range(1, last_col + 1):
            ws.cell(row=row, column=c).fill = fill
    return cell


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def style_cell(cell, *, input_value=False, fmt=None, border=True, wrap=False,
               bold=False, fill=None, align=None, font=None):
    if font is not None:
        cell.font = font
    elif input_value:
        cell.font = F_INPUT_BOLD if bold else F_INPUT
    elif bold:
        cell.font = F_BOLD
    else:
        cell.font = F_BODY
    if border:
        cell.border = BORDER
    if fill is not None:
        cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if align is not None:
        cell.alignment = align
    elif wrap:
        cell.alignment = AL_WRAP
    return cell


def landscape(ws, fit_width=1, fit_height=0, paper=None):
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = fit_width
    ws.page_setup.fitToHeight = fit_height
    if paper:
        ws.page_setup.paperSize = paper


def note(ws, row, text, *, last_col=8, height=None, bold=False, font=None):
    """Merged italic note across columns A..last_col."""
    c = ws.cell(row=row, column=1, value=text)
    c.font = font or (F_BOLD if bold else F_NOTE)
    c.alignment = AL_WRAP
    if last_col > 1:
        ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=last_col)
    if height:
        ws.row_dimensions[row].height = height
    return c


def provenance_block(ws, start_row, items, *, last_col=8, label_w=1, value_col=2):
    """Write a list of (label, value) provenance rows. Returns next free row."""
    r = start_row
    for label, value in items:
        a = ws.cell(row=r, column=label_w, value=label)
        a.font = F_BOLD
        a.alignment = AL_TOP
        b = ws.cell(row=r, column=value_col, value=value)
        b.font = F_BODY
        b.alignment = AL_WRAP
        if last_col > value_col:
            ws.merge_cells(start_row=r, start_column=value_col, end_row=r, end_column=last_col)
        ws.row_dimensions[r].height = max(16, 14 * (1 + len(str(value)) // 120))
        r += 1
    return r


def add_comment(ws, cell, text):
    """Small grey annotation cell (used for cell-level notes)."""
    c = ws[cell]
    c.font = F_NOTE
    c.alignment = AL_WRAP


# ==========================================================================
# Workbook and sheet creation (display order)
# ==========================================================================
wb = Workbook()
ws_over = wb.active
ws_over.title = "Overview"
ws_dash = wb.create_sheet("Dashboard")
ws_in = wb.create_sheet("Inputs")
ws_as = wb.create_sheet("Assumptions")
ws_dm = wb.create_sheet("Derived_Metrics")
ws_cw = wb.create_sheet("Criteria_Weights")
ws_sc = wb.create_sheet("Scores")
ws_co = wb.create_sheet("Constraints")
ws_re = wb.create_sheet("Results")
ws_wi = wb.create_sheet("What_If")
ws_sdg = wb.create_sheet("SDG_12_2")
ws_demo = wb.create_sheet("Demographic_Data")
ws_ra = wb.create_sheet("Route_Alternatives")
ws_dg = wb.create_sheet("Data_Gap")
ws_df = wb.create_sheet("Data_Feeders")
ws_du = wb.create_sheet("Data_Fuel")
ws_dp = wb.create_sheet("Data_Population")
ws_dr = wb.create_sheet("Data_Ridership")

for ws in (ws_dg, ws_df, ws_du, ws_dp, ws_dr):
    ws.sheet_properties.tabColor = TEAL
for ws in (ws_demo, ws_ra):
    ws.sheet_properties.tabColor = ORANGE
for ws in (ws_in, ws_as, ws_dm, ws_cw, ws_sc, ws_co, ws_re, ws_wi, ws_sdg):
    ws.sheet_properties.tabColor = NAVY
ws_dash.sheet_properties.tabColor = "2E75B6"
ws_over.sheet_properties.tabColor = "2E75B6"

# Layout constants shared by formulas
ROUTE_KEYS = ["A", "B", "C"]
IN_ROW = {"A": 12, "B": 13, "C": 14}          # Inputs route rows
DM_ROW = {"A": 5, "B": 6, "C": 7}             # Derived_Metrics / Scores / Results rows

# --------------------------------------------------------------------------
# Assumption definitions — rows are allocated now so helper columns on the
# data sheets can point at them before the Assumptions sheet is written.
# Each item: key, label, value (static or callable(row_map) -> formula),
# unit, type, source, number format, is_input.
# --------------------------------------------------------------------------
def _as_formula(ref_builder):
    return ref_builder


ASSUMPTION_SPECS = [
    ("fleet_km", "Fleet distance (benchmark input)", 5015634, "km", "Published benchmark",
     "IRDA (2022), 'Decarbonized Transportation in Malaysia' — Transit Link Johor Bahru (2019) "
     "fleet distance. Entered as an input so fuel efficiency is computed, not hard-coded.", "#,##0", True),
    ("fleet_L", "Fleet fuel consumed (benchmark input)", 1181448, "L", "Published benchmark",
     "IRDA (2022), 'Decarbonized Transportation in Malaysia' — Transit Link Johor Bahru (2019) "
     "fleet fuel consumed. Entered as an input so fuel efficiency is computed, not hard-coded.", "#,##0", True),
    ("fuel_economy", "Fuel efficiency", "formula", "km / L", "Derived",
     "Fleet distance ÷ fleet fuel consumed (about 4.25 km/L). Replaces the previous hard-coded 4.3 km/L.", "0.00", False),
    ("diesel_price", "Diesel price, 2026 mean", "diesel", "RM / litre", "Collected data",
     "data.gov.my fuelprice.csv, 2026 weekly 'level' observations — AVERAGEIFS on Data_Fuel (n = 51). "
     "Live link: Data_Fuel!G4.", "0.000", False),
    ("walk_radius", "Walking catchment radius", 0.4, "km", "Documented assumption",
     "400 m walking radius used as a proxy for walkable access to a stop; consistent with the project's "
     "500 m bus-stop gap threshold.", "0.0", True),
    ("catchment_area", "Catchment area per stop", "formula_pi", "km²", "Derived",
     "π × radius² ≈ 0.50 km².", "0.00", False),
    ("density", "Residential density in catchment", 4000, "persons / km²", "Documented assumption",
     "Order-of-magnitude suburban township density. DOSM district figures are district-wide averages and "
     "cannot be used directly; sub-district demographic data is unavailable (see Data_Population).", "#,##0", True),
    ("pop_per_stop", "Population served per stop", "formula_pop", "persons / stop", "Derived",
     "Catchment area × residential density.", "#,##0", False),
    ("gen_rate", "Passenger generation rate", 0.045, "share of catchment / day", "Documented assumption",
     "Daily passengers as a share of catchment population; consistent with the demand ratios implied by "
     "the assignment template (≈4.5%).", "0.0%", True),
    ("driver_cost", "Driver cost", 100, "RM / vehicle-day", "Documented assumption",
     "Simplified daily driver cost per operating vehicle; the same rate applies to every route "
     "(limitation: route-specific driver costs are not modelled).", "0", True),
    ("maint_cost", "Maintenance cost", 0.30, "RM / vehicle-km", "Documented assumption",
     "Simplified per-km maintenance allowance. Vehicle capital or lease cost is excluded (limitation).", "0.00", True),
    ("bus_capacity", "Bus capacity", 50, "passengers / trip", "Documented assumption",
     "Single-deck city-bus seated-plus-standing capacity proxy. No verified local fleet specification "
     "was available; treated as an adjustable assumption.", "0", True),
    ("max_vkm", "Max vehicle-km per vehicle-day", 200, "km / vehicle-day", "Documented assumption",
     "Assumed daily operating limit per vehicle; fleet size = ROUNDUP(vehicle-km ÷ this limit).", "0", True),
    ("auto_scale", "Auto-scale trips", "No", "Yes / No", "Documented assumption",
     "Control toggle (data-validation dropdown). No = benchmark trips/day from Inputs. Yes = "
     "MAX(benchmark trips, ROUNDUP(passengers ÷ (capacity × LF_full_high), 0)).", None, True),
    ("norm_method", "Normalisation method", "Min-Max", "Min-Max / Ratio-to-best", "Documented assumption",
     "Control toggle (data-validation dropdown). Min-Max: (x − min)/(max − min), inverted for lower-is-better. "
     "Ratio-to-best: x/max×100 or min/x×100. Demand/occupancy uses a fixed trapezoid and is not normalised.", None, True),
    ("lf_zero_low", "Load factor where demand score = 0 (low)", 0.20, "load factor", "Documented assumption",
     "Trapezoid: passenger demand score is 0 at or below this load factor (persistently very low service).", "0.00", True),
    ("lf_full_low", "Load factor where demand score reaches 100", 0.50, "load factor", "Documented assumption",
     "Demand score rises linearly from LF_zero_low to 100 at this load factor.", "0.00", True),
    ("lf_full_high", "Load factor where demand score leaves 100", 0.85, "load factor", "Documented assumption",
     "Demand score stays at 100 between LF_full_low and LF_full_high.", "0.00", True),
    ("lf_zero_high", "Load factor where demand score = 0 (high)", 1.30, "load factor", "Documented assumption",
     "Demand score falls linearly from 100 at LF_full_high to 0 at or above this load factor (overcrowding).", "0.00", True),
    ("subw_pop", "Accessibility sub-weight: population served", 0.50, "share of accessibility", "Documented assumption",
     "Sub-weight for the population-served sub-score. Sub-weights must total 100%.", "0%", True),
    ("subw_density", "Accessibility sub-weight: stop density", 0.50, "share of accessibility", "Documented assumption",
     "Sub-weight for the stop-density sub-score (stops per km, a proxy for access to stops). Sub-weights must total 100%.", "0%", True),
    ("subw_total", "Accessibility sub-weights total", "subw_sum", "share", "Derived",
     "Sum of the two accessibility sub-weights; must equal 100% (checked on the Assumptions sheet).", "0%", False),
    ("max_lf", "Constraint: max acceptable load factor", 1.00, "load factor", "Documented assumption",
     "Route is infeasible if its load factor exceeds this value (overcrowding). Used on Constraints.", "0.00", True),
    ("min_trips", "Constraint: minimum trips per day", 24, "trips / day", "Documented assumption",
     "Minimum acceptable daily service frequency. Used on Constraints.", "0", True),
    ("min_pop", "Constraint: minimum population served", 15000, "persons", "Documented assumption",
     "Minimum population a feeder must serve, tied to the first/last-mile gap the route is meant to close. "
     "Used on Constraints.", "#,##0", True),
]

AS: dict[str, int] = {}
_row = 4
for spec in ASSUMPTION_SPECS:
    AS[spec[0]] = _row
    _row += 1
AREF = {key: f"Assumptions!$B${row}" for key, row in AS.items()}
ALOCAL = {key: f"$B${row}" for key, row in AS.items()}

# ==========================================================================
# DATA PREPARATION GROUP
# ==========================================================================

# --------------------------------------------------------------------------
# Data_Fuel
# --------------------------------------------------------------------------
set_widths(ws_du, [20, 46, 12, 12, 18, 30, 16])
title(ws_du, "Data_Fuel — Weekly Diesel Price Levels (processed)",
      "Data preparation · source: data.gov.my fuelprice.csv · generated by process_data.py")
section(ws_du, 3, "Source & provenance", last_col=7)
prov = [
    ("Source file", "1_DataSets/4_OperationData/fuelprice.csv — rows with series_type = 'level' only "
                    "(weekly pump price levels; the raw file also contains 'change_weekly' rows, which "
                    "are price changes, not prices, and were filtered out)."),
    ("Produced by", "1_DataSets/5_ProcessedData/1_Scripts/process_data.py → "
                    "5_ProcessedData/2_UsefulData/fuel_price_levels.csv (raw data never modified)."),
    ("Rows (formula)", None),
    ("Columns", "date (real Excel date) · diesel_rm_per_litre (RM/L) · Year (helper = YEAR(date))."),
    ("Limitations", "Weekly national pump-price series, not a route-specific fuel cost. The 2026 mean is "
                    "the average of the weekly observations recorded for 2026 (n = 51; 1 Jan – 17 Dec 2026). "
                    "Prices vary by week and region; a single 2026 mean is a simplification."),
]
r = 4
for label, value in prov:
    a = ws_du.cell(row=r, column=1, value=label)
    a.font = F_BOLD
    a.alignment = AL_TOP
    if label == "Rows (formula)":
        b = ws_du.cell(row=r, column=2, value="=COUNTA(A11:A502)")
        b.font = F_BODY
    else:
        b = ws_du.cell(row=r, column=2, value=value)
        b.font = F_BODY
        b.alignment = AL_WRAP
        ws_du.merge_cells(start_row=r, start_column=2, end_row=r, end_column=4)
        ws_du.row_dimensions[r].height = max(18, 14 * (1 + len(value) // 60))
    r += 1

# Summary formulas (live) in F4:G6
ws_du["F3"] = "Summary (live formulas)"
ws_du["F3"].font = F_BOLD_NAVY
ws_du["F3"].fill = FILL_SECTION
ws_du["G3"].fill = FILL_SECTION
for col in ("F4", "F5", "F6"):
    ws_du[col].font = F_BOLD
    ws_du[col].alignment = AL_WRAP
ws_du["G4"] = "=AVERAGEIFS(B11:B502,C11:C502,2026)"
ws_du["G4"].number_format = "0.000"
ws_du["G5"] = "=COUNTIF(C11:C502,2026)"
ws_du["G6"] = "=COUNTA(A11:A502)"
for c in ("G4", "G5", "G6"):
    ws_du[c].border = BORDER
    ws_du[c].font = F_BOLD
    ws_du[c].alignment = Alignment(horizontal="center")
ws_du["F4"] = "2026 mean diesel price (RM/L)"
ws_du["F5"] = "Weekly observations in 2026"
ws_du["F6"] = "All observations"

header_row(ws_du, 10, ["Date", "Diesel (RM/L)", "Year (helper)"])
for i, row in enumerate(FUEL_ROWS):
    r = 11 + i
    d = datetime.strptime(row["date"], "%Y-%m-%d").date()
    c1 = ws_du.cell(row=r, column=1, value=d)
    c1.number_format = "yyyy-mm-dd"
    style_cell(c1)
    style_cell(ws_du.cell(row=r, column=2, value=float(row["diesel_rm_per_litre"])), fmt="0.00")
    style_cell(ws_du.cell(row=r, column=3, value=f"=YEAR(A{r})"), fmt="0")
ws_du.freeze_panes = "A11"
ws_du.auto_filter.ref = "A10:C502"

# --------------------------------------------------------------------------
# Data_Feeders
# --------------------------------------------------------------------------
FEED_H = 11
FEED0 = 12
FEEDN = FEED0 + len(FEEDER_ROWS) - 1          # 102
FEED_MED_H = FEEDN + 3                         # 105
FEED_MED0 = FEED_MED_H + 1                     # 106

set_widths(ws_df, [13, 13, 16, 12, 11, 12, 15, 13, 15, 14, 10, 16, 17, 17, 18, 19, 17, 20])
title(ws_df, "Data_Feeders — Existing MRT Feeder Route Benchmark (processed)",
      "Data preparation · source: GTFS Rapid Bus MRT Feeder feed · 91 existing routes · used as benchmark and SDG baseline")
section(ws_df, 3, "Source & provenance", last_col=6)
prov = [
    ("Source file", "1_DataSets/2_GTFS/gtfs_rapid_bus_mrtfeeder/ (routes, trips, stop_times, shapes) → "
                    "feeder_benchmark.csv via process_data.py."),
    ("Produced by", "1_DataSets/5_ProcessedData/1_Scripts/process_data.py — trips/day = largest service "
                    "pattern, num_stops = distinct stops, distance_km = mean shape-polyline length."),
    ("Rows (formula)", None),
    ("Columns", "route_id · route_label · served_station · trips_per_day · num_stops · distance_km; "
                "then helper columns G–R applying this model's assumptions to every existing route."),
    ("Limitations", "GTFS is a scheduled feed, not observed operations: trips/day and stops are schedule "
                    "counts, distance is a shape polyline. Passenger and fuel figures in helper columns are "
                    "model-based estimates using the same documented assumptions as the proposed routes, "
                    "not measured values."),
]
r = 4
for label, value in prov:
    a = ws_df.cell(row=r, column=1, value=label)
    a.font = F_BOLD
    a.alignment = AL_TOP
    if label == "Rows (formula)":
        b = ws_df.cell(row=r, column=2, value=f"=COUNTA(A{FEED0}:A{FEEDN})")
        b.font = F_BOLD
    else:
        b = ws_df.cell(row=r, column=2, value=value)
        b.font = F_BODY
        b.alignment = AL_WRAP
        ws_df.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        ws_df.row_dimensions[r].height = max(18, 14 * (1 + len(value) // 60))
    r += 1

feed_headers = [
    "route_id", "route_label", "served_station", "trips_per_day", "num_stops", "distance_km",
    "Vehicle-km/day (helper)", "Fuel L/day (helper)", "Population served (helper)",
    "Daily passengers (helper)", "Vehicles (helper)", "Operating cost RM/day (helper)",
    "Fuel per passenger L (helper)", "Vehicle-km per 1,000 people (helper)",
    "Cost per passenger RM (helper)", "Persons served per litre (helper)",
    "Passengers per vehicle-km (helper)", "Persons served per vehicle-km (helper)",
]
header_row(ws_df, FEED_H, feed_headers, height=44)
for i, row in enumerate(FEEDER_ROWS):
    r = FEED0 + i
    style_cell(ws_df.cell(row=r, column=1, value=row["route_id"]))
    style_cell(ws_df.cell(row=r, column=2, value=row["route_label"]))
    style_cell(ws_df.cell(row=r, column=3, value=row["served_station"]))
    style_cell(ws_df.cell(row=r, column=4, value=int(float(row["trips_per_day"]))), fmt="0")
    style_cell(ws_df.cell(row=r, column=5, value=int(float(row["num_stops"]))), fmt="0")
    style_cell(ws_df.cell(row=r, column=6, value=float(row["distance_km"])), fmt="0.00")
    # helper columns — reference Assumptions cells (filled later; addresses fixed)
    helpers = [
        f"=F{r}*D{r}",                                                             # G vkm
        f"=G{r}/{AREF['fuel_economy']}",                                            # H fuel
        f"=E{r}*{AREF['pop_per_stop']}",                                            # I population
        f"=I{r}*{AREF['gen_rate']}",                                                # J passengers
        f"=ROUNDUP(G{r}/{AREF['max_vkm']},0)",                                      # K vehicles
        f"=H{r}*{AREF['diesel_price']}+K{r}*{AREF['driver_cost']}+G{r}*{AREF['maint_cost']}",  # L cost
        f"=H{r}/J{r}",                                                              # M fuel/pax
        f"=G{r}/I{r}*1000",                                                         # N vkm/1000
        f"=L{r}/J{r}",                                                              # O cost/pax
        f"=I{r}/H{r}",                                                              # P pop/L
        f"=J{r}/G{r}",                                                              # Q pax/vkm
        f"=I{r}/G{r}",                                                              # R pop/vkm
    ]
    fmts = ["#,##0.0", "0.00", "#,##0", "#,##0", "0", "0.00", "0.0000",
            "#,##0.0", "0.00", "0.00", "0.00", "0.00"]
    for j, (f, fmt) in enumerate(zip(helpers, fmts), start=7):
        style_cell(ws_df.cell(row=r, column=j, value=f), fmt=fmt)
ws_df.freeze_panes = f"C{FEED0}"
ws_df.auto_filter.ref = f"A{FEED_H}:R{FEEDN}"

# Baseline median block
ws_df.cell(row=FEED_MED_H - 1, column=1, value="Existing-feeder baseline medians (model-based, not observed)").font = F_BOLD_NAVY
ws_df.cell(row=FEED_MED_H - 1, column=1).fill = FILL_SECTION
# Median block: merged columns so long indicator names fit the narrow data columns
med_header = [((1, 3), "Indicator"), ((4, 4), "Median"), ((5, 6), "Unit"), ((7, 8), "Direction")]
for (c0, c1), text in med_header:
    for cc in range(c0, c1 + 1):
        cell = ws_df.cell(row=FEED_MED_H, column=cc)
        cell.fill = FILL_HEADER
        cell.border = BORDER
    ws_df.cell(row=FEED_MED_H, column=c0, value=text).font = F_HEADER
    ws_df.cell(row=FEED_MED_H, column=c0).alignment = AL_HEADER
    if c1 > c0:
        ws_df.merge_cells(start_row=FEED_MED_H, start_column=c0, end_row=FEED_MED_H, end_column=c1)
ws_df.row_dimensions[FEED_MED_H].height = 24
median_defs = [
    ("Fuel per passenger", f"=MEDIAN(M{FEED0}:M{FEEDN})", "L / passenger", "Lower is better", "fuel_pax", "0.0000"),
    ("Vehicle-km per 1,000 people served", f"=MEDIAN(N{FEED0}:N{FEEDN})", "km / 1,000 persons", "Lower is better", "vkm_1000", "0.0"),
    ("Operating cost per passenger", f"=MEDIAN(O{FEED0}:O{FEEDN})", "RM / passenger", "Lower is better", "cost_pax", "0.00"),
    ("Population served per litre of fuel", f"=MEDIAN(P{FEED0}:P{FEEDN})", "persons / L", "Higher is better", "pop_l", "0.0"),
    ("Passengers served per vehicle-km", f"=MEDIAN(Q{FEED0}:Q{FEEDN})", "passengers / km", "Higher is better", "pax_vkm", "0.000"),
    ("Coverage retained: persons per vehicle-km", f"=MEDIAN(R{FEED0}:R{FEEDN})", "persons / km", "Higher is better", "pop_vkm", "0.00"),
]
FEED_MED = {}
for i, (label, formula, unit, direction, key, fmt) in enumerate(median_defs):
    r = FEED_MED0 + i
    for (c0, c1), value, b, f in [
        ((1, 3), label, True, None), ((4, 4), formula, True, fmt),
        ((5, 6), unit, False, None), ((7, 8), direction, False, None),
    ]:
        for cc in range(c0, c1 + 1):
            ws_df.cell(row=r, column=cc).border = BORDER
        cell = ws_df.cell(row=r, column=c0, value=value)
        style_cell(cell, bold=b, fmt=f, wrap=False)
        if c1 > c0:
            ws_df.merge_cells(start_row=r, start_column=c0, end_row=r, end_column=c1)
    FEED_MED[key] = f"Data_Feeders!$D${r}"
r_note = FEED_MED0 + len(median_defs) + 1
ws_df.cell(row=r_note, column=1,
           value="Baseline definition: each of the 91 existing feeder routes is run through the same "
                 "fuel-efficiency, density, generation and cost assumptions as the proposed routes; "
                 "the median across routes is the existing-feeder baseline. Modelled estimates, not observed.").font = F_NOTE
ws_df.merge_cells(start_row=r_note, start_column=1, end_row=r_note, end_column=10)
ws_df.cell(row=r_note, column=1).alignment = AL_WRAP
ws_df.row_dimensions[r_note].height = 26
ws_df.cell(row=r_note + 1, column=1,
           value="Routes in baseline median").font = F_BOLD
c = ws_df.cell(row=r_note + 1, column=2, value=f"=COUNT(M{FEED0}:M{FEEDN})")
c.font = F_BOLD
c.number_format = "0"

# --------------------------------------------------------------------------
# Data_Gap
# --------------------------------------------------------------------------
GAP_H = 17
GAP0 = 18
GAPN = GAP0 + len(GAP_ROWS) - 1               # 164

set_widths(ws_dg, [30, 12, 9, 13, 14, 14, 30, 8])
title(ws_dg, "Data_Gap — MRT/LRT Station First/Last-Mile Gap Analysis",
      "Data preparation · 147 rail stations · gap flag = no feeder route AND no Rapid KL bus stop within 500 m")
section(ws_dg, 3, "Source & provenance", last_col=8)
prov = [
    ("Source file", "1_DataSets/2_GTFS/gtfs_rapid_rail_kl/stops.txt (rail stations), "
                    "gtfs_rapid_bus_mrtfeeder (feeder routes matched from trip_headsign), "
                    "gtfs_rapid_bus_kl/stops.txt (nearest Rapid KL bus stop) → station_gap.csv via process_data.py."),
    ("Produced by", "1_DataSets/5_ProcessedData/1_Scripts/process_data.py — station names normalised; "
                    "interchange rows merged; straight-line (haversine) distance to nearest bus stop."),
    ("Rows (formula)", None),
    ("Columns", "station · category · line · feeder_routes · bus_stops_within_500m · nearest_bus_stop_m · "
                "nearest_bus_stop · is_gap."),
    ("Limitations", "Gap flag uses straight-line distance and the 500 m threshold, not walking networks or "
                    "actual service quality. Feeder routes are parsed from GTFS trip_headsign text, so feeders "
                    "not named in the headsign would be missed. count = 147 stations in the rail feed."),
]
r = 4
for label, value in prov:
    a = ws_dg.cell(row=r, column=1, value=label)
    a.font = F_BOLD
    a.alignment = AL_TOP
    if label == "Rows (formula)":
        b = ws_dg.cell(row=r, column=2, value=f"=COUNTA(A{GAP0}:A{GAPN})")
        b.font = F_BOLD
    else:
        b = ws_dg.cell(row=r, column=2, value=value)
        b.font = F_BODY
        b.alignment = AL_WRAP
        ws_dg.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        ws_dg.row_dimensions[r].height = max(18, 14 * (1 + len(value) // 85))
    r += 1

section(ws_dg, 10, "Checks (live formulas)", last_col=8)
check_rows = [
    ("Total stations", f"=COUNTA(A{GAP0}:A{GAPN})", "Expected 147 (all rows in station_gap.csv).", "0"),
    ("Stations flagged as first/last-mile gaps", f'=COUNTIF(H{GAP0}:H{GAPN},"YES")', "Expected 13 — stations with 0 feeders and 0 bus stops within 500 m.", "0"),
    ("Kwasa Damansara nearest Rapid KL bus stop (m)", f'=INDEX(F{GAP0}:F{GAPN},MATCH("KWASA DAMANSARA",A{GAP0}:A{GAPN},0))', "590 m — beyond the 500 m walk threshold.", "0"),
    ("Kwasa Damansara feeder routes", f'=INDEX(D{GAP0}:D{GAPN},MATCH("KWASA DAMANSARA",A{GAP0}:A{GAPN},0))', "0 feeder routes serve the station.", "0"),
    ("Kwasa Damansara bus stops within 500 m", f'=INDEX(E{GAP0}:E{GAPN},MATCH("KWASA DAMANSARA",A{GAP0}:A{GAPN},0))', "0 Rapid KL bus stops within 500 m.", "0"),
    ("Kwasa Damansara gap flag", f'=INDEX(H{GAP0}:H{GAPN},MATCH("KWASA DAMANSARA",A{GAP0}:A{GAPN},0))', "YES — the selected study area.", None),
]
r = 11
for label, formula, note_txt, fmt in check_rows:
    style_cell(ws_dg.cell(row=r, column=1, value=label), bold=True, wrap=True, align=Alignment(vertical="center", wrap_text=True))
    style_cell(ws_dg.cell(row=r, column=2, value=formula), fmt=fmt, bold=True)
    ws_dg.cell(row=r, column=2).alignment = Alignment(horizontal="center", vertical="center")
    c = ws_dg.cell(row=r, column=4, value=note_txt)
    c.font = F_NOTE
    c.alignment = AL_WRAP
    ws_dg.merge_cells(start_row=r, start_column=4, end_row=r, end_column=8)
    ws_dg.row_dimensions[r].height = 26
    r += 1

header_row(ws_dg, GAP_H, ["station", "category", "line", "feeder_routes", "bus_stops_within_500m",
                          "nearest_bus_stop_m", "nearest_bus_stop", "is_gap"], height=44)
kwasa_rows = []
for i, row in enumerate(GAP_ROWS):
    r = GAP0 + i
    style_cell(ws_dg.cell(row=r, column=1, value=row["station"]))
    style_cell(ws_dg.cell(row=r, column=2, value=row["category"]))
    style_cell(ws_dg.cell(row=r, column=3, value=row["line"]))
    style_cell(ws_dg.cell(row=r, column=4, value=int(row["feeder_routes"])), fmt="0")
    style_cell(ws_dg.cell(row=r, column=5, value=int(row["bus_stops_within_500m"])), fmt="0")
    style_cell(ws_dg.cell(row=r, column=6, value=int(row["nearest_bus_stop_m"])), fmt="0")
    style_cell(ws_dg.cell(row=r, column=7, value=row["nearest_bus_stop"]))
    style_cell(ws_dg.cell(row=r, column=8, value=row["is_gap"]))
    if row["station"].upper() == "KWASA DAMANSARA":
        kwasa_rows.append(r)
        for col in range(1, 9):
            ws_dg.cell(row=r, column=col).fill = FILL_HIGHLIGHT
            ws_dg.cell(row=r, column=col).font = F_BOLD
ws_dg.freeze_panes = f"A{GAP0}"
ws_dg.auto_filter.ref = f"A{GAP_H}:H{GAPN}"
# highlight flagged rows (conditional formatting so it survives edits)
ws_dg.conditional_formatting.add(
    f"H{GAP0}:H{GAPN}",
    FormulaRule(formula=[f'H{GAP0}="YES"'], fill=FILL_BAD, font=F_BAD),
)

# --------------------------------------------------------------------------
# Data_Population
# --------------------------------------------------------------------------
set_widths(ws_dp, [36, 22, 22, 18, 18, 18, 16])
title(ws_dp, "Data_Population — Petaling District Population and Age Profile",
      "Data preparation · DOSM population_district.csv via process_data.py · district-level only")
section(ws_dp, 3, "Source & provenance", last_col=7)
prov = [
    ("Source file", "1_DataSets/3_Population/population_district.csv (DOSM) → processed table "
                    "population_target.csv (sex=both, age=overall, ethnicity=overall) for the 2020–2026 series; "
                    "the 2026 age profile is read from the raw district file (sex=both, ethnicity=overall, age bands)."),
    ("Produced by", "1_DataSets/5_ProcessedData/1_Scripts/process_data.py for the population series; "
                    "age-band rows copied at build time from the raw DOSM file (no transformation)."),
    ("Rows", "7 annual Petaling observations (2020–2026) · 18 age bands for 2026."),
    ("Columns", "Year · Population (thousands) · Growth vs previous year; Age group · Population (thousands) · "
                "Share of district total."),
    ("Limitations", "District-level only. Sub-district or station-catchment demographics are not available in "
                    "the source, so the district age profile is context only and is not used in the route "
                    "scores. DOSM spells the district 'Petaling' in this file. Age values are in thousands."),
]
r = 4
for label, value in prov:
    a = ws_dp.cell(row=r, column=1, value=label)
    a.font = F_BOLD
    a.alignment = AL_TOP
    b = ws_dp.cell(row=r, column=2, value=value)
    b.font = F_BODY
    b.alignment = AL_WRAP
    ws_dp.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    ws_dp.row_dimensions[r].height = max(18, 14 * (1 + len(value) // 90))
    r += 1

# Petaling 2020-2026 series
POP_H = 11
POP0 = 12
POPN = POP0 + len(PETALING_SERIES) - 1          # 18
header_row(ws_dp, POP_H, ["Year", "Population (thousands)", "Growth vs previous year"], height=30)
for i, (year, pop) in enumerate(PETALING_SERIES):
    r = POP0 + i
    style_cell(ws_dp.cell(row=r, column=1, value=int(year)), fmt="0")
    style_cell(ws_dp.cell(row=r, column=2, value=pop), fmt="#,##0.0")
    if i == 0:
        style_cell(ws_dp.cell(row=r, column=3, value="—"), align=Alignment(horizontal="center"))
    else:
        style_cell(ws_dp.cell(row=r, column=3, value=f"=B{r}/B{r-1}-1"), fmt="0.0%")
style_cell(ws_dp.cell(row=POPN + 1, column=1, value="Change 2020 → 2026"), bold=True)
style_cell(ws_dp.cell(row=POPN + 1, column=3, value=f"=B{POPN}/B{POP0}-1"), fmt="0.0%", bold=True)
note(ws_dp, POPN + 2,
     "Source: DOSM population_district.csv via population_target.csv. 2026 Petaling population = 2,382.0 thousand "
     "(row 18). District-level only — no sub-district data is available in the source.", last_col=7, height=26)

# Age profile
AGE_SEC = POPN + 5
ws_dp.cell(row=AGE_SEC - 1, column=1,
           value="Petaling district age profile, 2026 — district-level only (transit-dependent age groups in bold)").font = F_BOLD_NAVY
ws_dp.cell(row=AGE_SEC - 1, column=1).fill = FILL_SECTION
AGE_H = AGE_SEC
AGE0 = AGE_H + 1
AGE_TOTAL_REF = f"$B${POPN}"                    # 2026 district population (thousands)
header_row(ws_dp, AGE_H, ["Age group", "Population (thousands)", "Share of district total"], height=26)
AGE_N = AGE0 + len(PETALING_AGE_2026) - 1
for i, (age, pop) in enumerate(PETALING_AGE_2026):
    r = AGE0 + i
    style_cell(ws_dp.cell(row=r, column=1, value=age))
    style_cell(ws_dp.cell(row=r, column=2, value=pop), fmt="#,##0.0")
    style_cell(ws_dp.cell(row=r, column=3, value=f"=B{r}/{AGE_TOTAL_REF}"), fmt="0.0%")

# Summary rows for age groups
SUM0 = AGE_N + 2
ws_dp.cell(row=SUM0 - 1, column=1, value="Group summary").font = F_BOLD
ws_dp.cell(row=SUM0 - 1, column=2, value="Population (thousands)").font = F_BOLD
ws_dp.cell(row=SUM0 - 1, column=3, value="Share of district total").font = F_BOLD
for cc in range(1, 4):
    ws_dp.cell(row=SUM0 - 1, column=cc).fill = FILL_SECTION
    ws_dp.cell(row=SUM0 - 1, column=cc).border = BORDER
age_summary = [
    ("Children 0–14 (transit-dependent group)", f"=SUM(B{AGE0}:B{AGE0 + 2})", "share_014", "0.0%"),
    ("Working-age 15–64", f"=SUM(B{AGE0 + 3}:B{AGE0 + 12})", "share_1564", "0.0%"),
    ("Older persons 65+ (transit-dependent group)", f"=SUM(B{AGE0 + 13}:B{AGE_N})", "share_65", "0.0%"),
    ("Total across age bands", f"=SUM(B{AGE0}:B{AGE_N})", "age_total", "0.0"),
    ("Difference vs 2026 district total (thousands)", f"=ROUND(SUM(B{AGE0}:B{AGE_N})-B{POPN},1)", "age_diff", "0.0"),
]
DP_CELLS = {}
for i, (label, formula, key, fmt) in enumerate(age_summary):
    r = SUM0 + i
    style_cell(ws_dp.cell(row=r, column=1, value=label), bold=("transit-dependent" in label or "Total" in label),
               wrap=True, align=Alignment(vertical="center", wrap_text=True))
    if len(label) > 30:
        ws_dp.row_dimensions[r].height = 30
    c = ws_dp.cell(row=r, column=2, value=formula)
    style_cell(c, fmt=fmt, bold=True)
    if key in ("share_014", "share_1564", "share_65"):
        # show share in column C as well (formula = B / district total row)
        style_cell(ws_dp.cell(row=r, column=3, value=f"=B{r}/{AGE_TOTAL_REF}"), fmt="0.0%", bold=True)
        DP_CELLS[key] = f"Data_Population!$C${r}"
    else:
        DP_CELLS[key] = f"Data_Population!$B${r}"
# Overwrite those rows: B holds the group population, C holds share; label it clearly
ws_dp.cell(row=SUM0, column=3).number_format = "0.0%"
ws_dp.cell(row=SUM0 + 1, column=3).number_format = "0.0%"
ws_dp.cell(row=SUM0 + 2, column=3).number_format = "0.0%"
DP_CELLS["pop_2026"] = f"Data_Population!$B${POPN}"
DP_CELLS["age_total"] = f"Data_Population!$B${SUM0 + 3}"
DP_CELLS["age_diff"] = f"Data_Population!$B${SUM0 + 4}"
DP_CELLS["share_014"] = f"Data_Population!$C${SUM0}"
DP_CELLS["share_65"] = f"Data_Population!$C${SUM0 + 2}"
note(ws_dp, SUM0 + 5,
     "Transit-dependent age groups are shown as district-level context only (children 0–14 and older persons 65+). "
     "The table is labelled district-level; no catchment-level demographic data was available. Check: the age bands sum to "
     "2,381.9 thousand against the published 2,382.0 thousand (a 0.1 thousand rounding difference in the DOSM age-band figures).",
     last_col=7, height=28)

# --------------------------------------------------------------------------
# Data_Ridership
# --------------------------------------------------------------------------
set_widths(ws_dr, [24, 28, 16, 22, 22, 24, 20])
title(ws_dr, "Data_Ridership — MRT Line Ridership and Plausibility Check",
      "Data preparation · daily ridership_headline.csv summarised to annual means by process_data.py")
section(ws_dr, 3, "Source & provenance", last_col=7)
prov = [
    ("Source file", "1_DataSets/1_RiderShip/ridership_headline.csv (daily headline ridership, "
                    "1 Jan 2019 – 30 Nov 2026) → ridership_summary.csv via process_data.py."),
    ("Produced by", "1_DataSets/5_ProcessedData/1_Scripts/process_data.py — annual mean daily ridership for "
                    "rail_mrt_kajang and rail_mrt_pjy, skipping blank cells (a blank is not a zero)."),
    ("Rows", "13 annual line-year observations (Kajang 2019–2026; Putrajaya 2022–2026)."),
    ("Columns", "year · line · days_with_data · mean_daily_ridership."),
    ("Limitations", "Headline system-level daily counts, not station-level boardings. Means include weekends and "
                    "holidays; 2026 covers 1 Jan – 30 Nov (334 days). Putrajaya line data begins mid-2022 when the "
                    "line opened. Used only as a plausibility denominator, not as a demand forecast."),
]
r = 4
for label, value in prov:
    a = ws_dr.cell(row=r, column=1, value=label)
    a.font = F_BOLD
    a.alignment = AL_TOP
    b = ws_dr.cell(row=r, column=2, value=value)
    b.font = F_BODY
    b.alignment = AL_WRAP
    ws_dr.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    ws_dr.row_dimensions[r].height = max(18, 14 * (1 + len(value) // 115))
    r += 1

RID_H = 11
RID0 = 12
RIDN = RID0 + len(RIDERSHIP_ROWS) - 1
header_row(ws_dr, RID_H, ["Year", "Line", "Days with data", "Mean daily ridership"], height=28)
RID_CELL = {}
for i, row in enumerate(RIDERSHIP_ROWS):
    r = RID0 + i
    style_cell(ws_dr.cell(row=r, column=1, value=int(row["year"])), fmt="0")
    style_cell(ws_dr.cell(row=r, column=2, value=row["line"]))
    style_cell(ws_dr.cell(row=r, column=3, value=int(row["days_with_data"])), fmt="0")
    style_cell(ws_dr.cell(row=r, column=4, value=float(row["mean_daily_ridership"])), fmt="#,##0.0")
    RID_CELL[(row["line"], row["year"])] = f"Data_Ridership!$D${r}"
ws_dr.freeze_panes = f"A{RID0}"

PLAUS_SEC = RIDN + 3
ws_dr.cell(row=PLAUS_SEC, column=1,
           value="Plausibility check — modelled feeder passengers vs 2026 MRT line daily ridership").font = F_BOLD_NAVY
ws_dr.cell(row=PLAUS_SEC, column=1).fill = FILL_SECTION
header_row(ws_dr, PLAUS_SEC + 1,
           ["Route", "Modelled daily passengers", "Kajang line 2026 mean daily",
            "Share of Kajang line (%)", "Putrajaya line 2026 mean daily",
            "Share of Putrajaya line (%)", "Largest share (%)"], height=48)
PL0 = PLAUS_SEC + 2
kajang26 = RID_CELL[("rail_mrt_kajang", "2026")]
pjy26 = RID_CELL[("rail_mrt_pjy", "2026")]
for i, key in enumerate(ROUTE_KEYS):
    r = PL0 + i
    style_cell(ws_dr.cell(row=r, column=1, value=key), bold=True)
    style_cell(ws_dr.cell(row=r, column=2, value=f"=Derived_Metrics!N{DM_ROW[key]}"), fmt="#,##0")
    style_cell(ws_dr.cell(row=r, column=3, value=f"={kajang26}"), fmt="#,##0")
    style_cell(ws_dr.cell(row=r, column=4, value=f"=B{r}/C{r}"), fmt="0.00%")
    style_cell(ws_dr.cell(row=r, column=5, value=f"={pjy26}"), fmt="#,##0")
    style_cell(ws_dr.cell(row=r, column=6, value=f"=B{r}/E{r}"), fmt="0.00%")
    style_cell(ws_dr.cell(row=r, column=7, value=f"=MAX(D{r},F{r})"), fmt="0.00%")
PL_N = PL0 + 2
ws_dr.cell(row=PL_N + 2, column=1,
           value=f'="Interpretation: the largest modelled feeder share is "&TEXT(MAX(G{PL0}:G{PL_N}),"0.00%")'
                 f'&" (Route "&INDEX(A{PL0}:A{PL_N},MATCH(MAX(G{PL0}:G{PL_N}),G{PL0}:G{PL_N},0))'
                 f'&" against its MRT line\'s 2026 mean daily ridership). A share of this order of magnitude (a few percent at most) is plausible '
                 f'for a single feeder route; this is a plausibility check on the demand assumption, not a forecast."').font = F_BODY
ws_dr.merge_cells(start_row=PL_N + 2, start_column=1, end_row=PL_N + 2, end_column=7)
ws_dr.cell(row=PL_N + 2, column=1).alignment = AL_WRAP
ws_dr.row_dimensions[PL_N + 2].height = 30

# ==========================================================================
# INPUTS
# ==========================================================================
set_widths(ws_in, [31, 46, 13, 11, 13, 52, 30])
title(ws_in, "Route Alternative Inputs",
      "Blue cells are editable. All three routes are proposed services — they do not currently exist.")
section(ws_in, 4, "Study context", last_col=7)
context = [
    ("Study area", "Kwasa Damansara MRT interchange (KG04 / PY01) — Petaling district, Selangor."),
    ("First/last-mile gap", "0 feeder routes and 0 Rapid KL bus stops within 500 m (nearest stop 590 m) — "
                            "station_gap.csv; 1 of 13 flagged gap stations (see Data_Gap)."),
    ("District population (2026)", None),
    ("MRT lines at the station", "Kajang line (KG04) and Putrajaya line (PY01) — 2026 mean daily ridership "
                                 "is on Data_Ridership."),
]
for i, (k, v) in enumerate(context, start=5):
    style_cell(ws_in.cell(row=i, column=1, value=k), bold=True)
    c = ws_in.cell(row=i, column=2)
    if v is None:
        c.value = f'=TEXT({DP_CELLS["pop_2026"]},"#,##0.0")&" thousand persons — Petaling district, DOSM 2026 (Data_Population)."'
    else:
        c.value = v
    c.font = F_BODY
    c.alignment = AL_WRAP
    ws_in.merge_cells(start_row=i, start_column=2, end_row=i, end_column=7)
    ws_in.row_dimensions[i].height = 26

section(ws_in, 10, "Route alternatives — characteristics (proposed services; synthetic designs)", last_col=7)
header_row(ws_in, 11, ["Route", "Description", "Distance (km)", "Bus stops", "Benchmark trips/day",
                       "Synthetic design basis (how it was created)", "Data type"])
ROUTE_DEFS = [
    ("A", "Short — direct link from the nearest residential section to the station",
     4.0, 10, 38,
     "Synthetic profile anchored to observed feeder route T808 (3.93 km, 10 stops, 38 trips/day in "
     "Data_Feeders); rounded to 4.0 km.",
     "Synthetic (benchmark-anchored)"),
    ("B", "Long — extended route through additional township sections",
     12.0, 25, 31,
     "Synthetic profile anchored to observed feeder route T811 (11.82 km, 25 stops, 31 trips/day in "
     "Data_Feeders); rounded to 12.0 km.",
     "Synthetic (benchmark-anchored)"),
    ("C", "Balanced — serves core sections with a partial loop",
     8.0, 17, 34,
     "Documented design choice: midpoint of A and B (distance 8.0 km, 17 stops, 34 trips/day). "
     "Not a measured or observed route profile.",
     "Synthetic (design choice)"),
]
for i, (label, desc, dist, stops, trips, basis, dtype) in enumerate(ROUTE_DEFS):
    r = IN_ROW[label]
    style_cell(ws_in.cell(row=r, column=1, value=label), bold=True)
    style_cell(ws_in.cell(row=r, column=2, value=desc), wrap=True)
    style_cell(ws_in.cell(row=r, column=3, value=dist), input_value=True, fmt="0.0")
    style_cell(ws_in.cell(row=r, column=4, value=stops), input_value=True, fmt="0")
    style_cell(ws_in.cell(row=r, column=5, value=trips), input_value=True, fmt="0")
    style_cell(ws_in.cell(row=r, column=6, value=basis), wrap=True)
    style_cell(ws_in.cell(row=r, column=7, value=dtype), wrap=True)
    ws_in.row_dimensions[r].height = 44

# input validation
dv_dist = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=False,
                         showErrorMessage=True, errorTitle="Distance", error="Distance must be greater than 0 km.")
dv_int = DataValidation(type="whole", operator="greaterThan", formula1="0", allow_blank=False,
                        showErrorMessage=True, errorTitle="Count", error="Enter a positive whole number.")
ws_in.add_data_validation(dv_dist)
ws_in.add_data_validation(dv_int)
dv_dist.add("C12:C14")
dv_int.add("D12:E14")

note(ws_in, 16,
     "All route characteristics are SYNTHETIC. Routes A and B are anchored to observed existing feeder routes "
     "in Data_Feeders (91 routes: 3.9–35.0 km, 7–85 stops, 18–70 trips/day); their distances are rounded to one "
     "decimal place. Route C is a documented design choice — the midpoint of A and B — not a measured profile. "
     "The values are editable blue inputs; every result recalculates.", last_col=7, height=44)

# ==========================================================================
# ASSUMPTIONS
# ==========================================================================
set_widths(ws_as, [40, 15, 22, 21, 95])
title(ws_as, "Assumptions and Parameters",
      "Every parameter used by the model, with unit, type and source. Blue cells are editable; black cells are formulas.")
header_row(ws_as, 3, ["Parameter", "Value", "Unit", "Type", "Source / justification"])
for spec in ASSUMPTION_SPECS:
    key, label, value, unit, kind, source, fmt, is_input = spec
    r = AS[key]
    style_cell(ws_as.cell(row=r, column=1, value=label), bold=True)
    c = ws_as.cell(row=r, column=2)
    if value == "formula":
        c.value = f"={ALOCAL['fleet_km']}/{ALOCAL['fleet_L']}"
    elif value == "diesel":
        c.value = "=Data_Fuel!$G$4"
    elif value == "formula_pi":
        c.value = f"=PI()*{ALOCAL['walk_radius']}^2"
    elif value == "formula_pop":
        c.value = f"={ALOCAL['catchment_area']}*{ALOCAL['density']}"
    elif value == "subw_sum":
        c.value = f"={ALOCAL['subw_pop']}+{ALOCAL['subw_density']}"
    else:
        c.value = value
    if key == "diesel_price":
        style_cell(c, fmt=fmt, bold=False, fill=FILL_HIGHLIGHT)
    else:
        style_cell(c, input_value=is_input, fmt=fmt, bold=False)
    if key in ("auto_scale", "norm_method"):
        c.alignment = Alignment(horizontal="center")
    style_cell(ws_as.cell(row=r, column=3, value=unit), wrap=True)
    style_cell(ws_as.cell(row=r, column=4, value=kind), wrap=True)
    style_cell(ws_as.cell(row=r, column=5, value=source), wrap=True)
    ws_as.row_dimensions[r].height = 32

# dropdowns
dv_auto = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False,
                         showErrorMessage=True, errorTitle="Auto-scale trips",
                         error="Choose Yes or No from the dropdown.")
dv_norm = DataValidation(type="list", formula1='"Min-Max,Ratio-to-best"', allow_blank=False,
                         showErrorMessage=True, errorTitle="Normalisation method",
                         error="Choose Min-Max or Ratio-to-best from the dropdown.")
ws_as.add_data_validation(dv_auto)
ws_as.add_data_validation(dv_norm)
dv_auto.add(f"B{AS['auto_scale']}")
dv_norm.add(f"B{AS['norm_method']}")
# basic numeric validation for thresholds and weights
dv_share = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False,
                          showErrorMessage=True, errorTitle="Share", error="Enter a share between 0 and 1 (e.g. 0.5 = 50%).")
ws_as.add_data_validation(dv_share)
dv_share.add(f"B{AS['subw_pop']}:B{AS['subw_density']}")

CHECK_ROW = max(AS.values()) + 2
style_cell(ws_as.cell(row=CHECK_ROW, column=1, value="Check: accessibility sub-weights total 100%"), bold=True)
c = ws_as.cell(row=CHECK_ROW, column=2,
               value=f'=IF(ROUND({ALOCAL["subw_total"]},6)=1,"OK — sub-weights total 100%",'
                     f'"ERROR — accessibility sub-weights must total 100%")')
c.font = F_BOLD
c.alignment = AL_WRAP
ws_as.merge_cells(start_row=CHECK_ROW, start_column=2, end_row=CHECK_ROW, end_column=5)
ws_as.conditional_formatting.add(
    f"B{CHECK_ROW}",
    FormulaRule(formula=[f"ROUND({ALOCAL['subw_total']},6)<>1"], fill=FILL_BAD, font=F_BAD),
)
note(ws_as, CHECK_ROW + 2,
     "Type labels: Collected data = downloaded source file · Published benchmark = externally published figure · "
     "Documented assumption = stated simplification (no verified source) · Derived = calculated from other rows · "
     "Synthetic = constructed route profile (see Inputs). Only the values labelled Collected data, Published benchmark "
     "or Derived from them are externally sourced; every other number is a documented assumption the group can change.",
     last_col=5, height=40)
note(ws_as, CHECK_ROW + 4,
     "Limitations stated here: driver cost is identical in RM per vehicle-day for every route (route-specific driver "
     "costs are not modelled); vehicle capital or lease cost is excluded; fuel efficiency is a single fleet benchmark "
     "applied to every route; no congestion, dwell-time or terrain effects are modelled. Changing a blue input "
     "recalculates Derived_Metrics → Scores → Constraints → Results → What_If → SDG_12_2 → Dashboard.",
     last_col=5, height=40)

# ==========================================================================
# DERIVED METRICS
# ==========================================================================
set_widths(ws_dm, [7, 10, 9, 11, 11, 12, 11, 11, 9, 11, 12, 13, 12, 11, 10, 11, 12, 11, 12])
title(ws_dm, "Derived Metrics",
      "Every value below is a formula — editing Inputs or Assumptions recalculates this sheet automatically.")
header_row(ws_dm, 4, ["Route", "Distance (km)", "Bus stops", "Benchmark trips/day", "Trips used/day",
                      "Vehicle-km/day", "Fuel (L/day)", "Fuel cost (RM/day)", "Vehicles", "Driver cost (RM/day)",
                      "Maintenance (RM/day)", "Operating cost (RM/day)", "Population served", "Daily passengers",
                      "Load factor", "Fuel per passenger (L)", "Cost per passenger (RM)", "Stop density (stops/km)",
                      "Trips source"], height=44)
dm_formulas = {
    "A": None, "B": None, "C": None,
}
for key in ROUTE_KEYS:
    r = DM_ROW[key]
    src = IN_ROW[key]
    style_cell(ws_dm.cell(row=r, column=1, value=f"=Inputs!A{src}"), bold=True, fmt="0")
    row_f = {
        2: f"=Inputs!C{src}",
        3: f"=Inputs!D{src}",
        4: f"=Inputs!E{src}",
        5: f'=IF({AREF["auto_scale"]}="Yes",MAX(D{r},ROUNDUP(N{r}/({AREF["bus_capacity"]}*{AREF["lf_full_high"]}),0)),D{r})',
        6: f"=B{r}*E{r}",
        7: f"=F{r}/{AREF['fuel_economy']}",
        8: f"=G{r}*{AREF['diesel_price']}",
        9: f"=ROUNDUP(F{r}/{AREF['max_vkm']},0)",
        10: f"=I{r}*{AREF['driver_cost']}",
        11: f"=F{r}*{AREF['maint_cost']}",
        12: f"=H{r}+J{r}+K{r}",
        13: f"=C{r}*{AREF['pop_per_stop']}",
        14: f"=M{r}*{AREF['gen_rate']}",
        15: f"=N{r}/(E{r}*{AREF['bus_capacity']})",
        16: f"=G{r}/N{r}",
        17: f"=L{r}/N{r}",
        18: f"=C{r}/B{r}",
        19: f'=IF(E{r}=D{r},"Benchmark","Auto-scaled")',
    }
    fmts = {2: "0.0", 3: "0", 4: "0", 5: "0", 6: "#,##0.0", 7: "0.00", 8: "0.00", 9: "0",
            10: "0.00", 11: "0.00", 12: "0.00", 13: "#,##0", 14: "#,##0", 15: "0.000",
            16: "0.0000", 17: "0.00", 18: "0.000", 19: None}
    for col, f in row_f.items():
        style_cell(ws_dm.cell(row=r, column=col, value=f), fmt=fmts[col])

note(ws_dm, 9,
     "Formulas in words: trips used = benchmark trips unless Auto-scale is Yes, in which case it is the larger of "
     "benchmark trips and the trips needed to carry passengers at capacity × LF_full_high. Vehicle-km = distance × "
     "trips used. Fuel = vehicle-km ÷ fuel efficiency. Vehicles = ROUNDUP(vehicle-km ÷ max vehicle-km per vehicle-day). "
     "Driver cost = vehicles × RM per vehicle-day. Operating cost = fuel cost + driver cost + maintenance. Population "
     "served = stops × catchment area × density. Daily passengers = population × generation rate. Load factor = daily "
     "passengers ÷ (trips used × bus capacity). Fuel per passenger and cost per passenger divide by daily passengers.",
     last_col=14, height=44)
note(ws_dm, 11,
     "Cost per passenger (column Q) is an information metric only; the Operating Cost criterion uses total operating "
     "cost (column L). Driver cost is the same rate for every route; vehicle capital/lease cost is excluded.",
     last_col=14, height=26)
ws_dm.freeze_panes = "B5"
# conditional formatting to flag auto-scaled rows
ws_dm.conditional_formatting.add(
    "S5:S7", FormulaRule(formula=['$S5="Auto-scaled"'], fill=FILL_AMBER, font=F_BOLD)
)

# ==========================================================================
# CRITERIA WEIGHTS
# ==========================================================================
set_widths(ws_cw, [24, 11, 25, 34, 86, 30])
title(ws_cw, "Decision Criteria and Weights",
      "Blue cells are editable. Template pair Criterion | Weight kept at A3:B7 (course Decision_Model_Template).")
header_row(ws_cw, 3, ["Criterion", "Weight", "Scoring direction", "Measure used", "Justification",
                      "What a higher score means"])
criteria_rows = [
    ("Resource Efficiency", 0.30, "Lower is better", "Fuel per passenger (L)",
     "Largest weight (30%): resource efficiency is the focus of SDG 12.2 and of the brief's illustrative weighting. "
     "Measured as fuel per passenger, not total fuel, so a short route is not rewarded merely for burning less fuel "
     "while carrying few people.", "Less fuel per passenger"),
    ("Passenger Demand", 0.25, "Trapezoid 0–100: both low and high load factors penalised",
     "Load factor = daily passengers ÷ (trips used × bus capacity)",
     "Implements the brief's instruction that persistently very low or overcrowded service both indicate a problem. "
     "The load factor is scored with a trapezoid: 0 at 0.20, rising to 100 at 0.50, flat at 100 until 0.85, falling "
     "to 0 at 1.30 (thresholds on Assumptions).", "Load factor closer to the 0.50–0.85 target band"),
    ("Accessibility", 0.25, "Higher is better", "Composite: population served (50%) + stop density (50%)",
     "Covers the first/last-mile gap. Composite of two sub-scores with blue sub-weights (default 50/50): population "
     "served (stops × catchment area × density) and stop density (stops per km), a proxy for access to stops. "
     "Sub-district demographic data was unavailable, so these two achievable measures are used; no zone-level "
     "demographics were fabricated.", "More people served and/or more stops per km"),
    ("Operating Cost", 0.20, "Lower is better", "Total operating cost (RM/day)",
     "Held lowest (20%) so that coverage and demand are not sacrificed for cost alone. Measured as total RM/day so that "
     "fleet size, fuel price and maintenance all flow through the model. Cost per passenger is shown as an information "
     "metric only (Derived_Metrics column Q).", "Lower operating cost per day"),
]
for i, (name, weight, direction, measure, why, higher) in enumerate(criteria_rows):
    r = 4 + i
    style_cell(ws_cw.cell(row=r, column=1, value=name), bold=True)
    style_cell(ws_cw.cell(row=r, column=2, value=weight), input_value=True, fmt="0%")
    style_cell(ws_cw.cell(row=r, column=3, value=direction), wrap=True)
    style_cell(ws_cw.cell(row=r, column=4, value=measure), wrap=True)
    style_cell(ws_cw.cell(row=r, column=5, value=why), wrap=True)
    style_cell(ws_cw.cell(row=r, column=6, value=higher), wrap=True)
    ws_cw.row_dimensions[r].height = 58
style_cell(ws_cw.cell(row=8, column=1, value="Total"), bold=True)
style_cell(ws_cw.cell(row=8, column=2, value="=SUM(B4:B7)"), fmt="0%", bold=True)
c = ws_cw.cell(row=8, column=5,
               value='=IF(ROUND(B8,6)=1,"OK — weights total 100%","ERROR — weights must total 100%")')
c.font = F_BOLD
c.border = BORDER
ws_cw.merge_cells(start_row=8, start_column=5, end_row=8, end_column=6)
# weight validation + red check
dv_w = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False,
                      showErrorMessage=True, errorTitle="Weight", error="Enter a weight between 0 and 1 (e.g. 0.30 = 30%).")
ws_cw.add_data_validation(dv_w)
dv_w.add("B4:B7")
ws_cw.conditional_formatting.add("B8", FormulaRule(formula=["ROUND($B$8,6)<>1"], fill=FILL_BAD, font=F_BAD))
ws_cw.conditional_formatting.add("E8", FormulaRule(formula=["ROUND($B$8,6)<>1"], fill=FILL_BAD, font=F_BAD))

CW_WHY_ROW = 10
ws_cw.cell(row=CW_WHY_ROW, column=1, value="Why these weights").font = F_BOLD_NAVY
ws_cw.merge_cells(start_row=CW_WHY_ROW, start_column=1, end_row=CW_WHY_ROW, end_column=6)
note(ws_cw, CW_WHY_ROW + 1,
     "The base weights are 30% Resource Efficiency, 25% Passenger Demand, 25% Accessibility and 20% Operating Cost. "
     "They match the course template's Decision_Model_Template pair and the assignment's illustrative set, so the "
     "group's choice is transparent rather than fitted to a preferred route. Resource efficiency carries the most "
     "weight because SDG 12.2 is the project's SDG focus; demand and accessibility are equal because both describe the "
     "first/last-mile gap the feeder is meant to close; cost is deliberately lowest so service quality is not traded "
     "away for a cheap route. The Weights cell on this sheet is the single source used by Results; the twelve scenarios "
     "on What_If test alternative weight profiles and other assumptions. Changing any weight here recalculates "
     "Results, What_If, SDG_12_2 and Dashboard automatically.", last_col=6, height=64)

CW_HOW_ROW = CW_WHY_ROW + 3
ws_cw.cell(row=CW_HOW_ROW, column=1, value="How a weight change affects the result").font = F_BOLD_NAVY
ws_cw.merge_cells(start_row=CW_HOW_ROW, start_column=1, end_row=CW_HOW_ROW, end_column=6)

# ==========================================================================
# SCORES
# ==========================================================================
SC_ROW = {"A": 5, "B": 6, "C": 7}
set_widths(ws_sc, [8, 22, 24, 22, 22, 24, 24])
title(ws_sc, "Normalised Criterion Scores (0–100)",
      "Scores are 0–100 where 100 always means best. Method is selected on Assumptions (Min-Max default, or Ratio-to-best).")
header_row(ws_sc, 4, ["Route", "Resource Efficiency", "Passenger Demand", "Accessibility", "Operating Cost"])


def norm_expr(x, rng, lower, method_ref):
    """Return an Excel expression (no leading '=') for direction-aware normalisation."""
    if lower:
        mm = f"IF(MAX({rng})=MIN({rng}),100,(MAX({rng})-{x})/(MAX({rng})-MIN({rng}))*100)"
        rt = f"IF({x}=0,100,MIN({rng})/{x}*100)"
    else:
        mm = f"IF(MAX({rng})=MIN({rng}),100,({x}-MIN({rng}))/(MAX({rng})-MIN({rng}))*100)"
        rt = f"IF(MAX({rng})=0,100,{x}/MAX({rng})*100)"
    return f'IF({method_ref}="Min-Max",{mm},{rt})'


def trapezoid_expr(lf_ref):
    zlo, flo, fhi, zhi = (AREF["lf_zero_low"], AREF["lf_full_low"], AREF["lf_full_high"], AREF["lf_zero_high"])
    return (f"IF({lf_ref}<={zlo},0,IF({lf_ref}<{flo},({lf_ref}-{zlo})/({flo}-{zlo})*100,"
            f"IF({lf_ref}<={fhi},100,IF({lf_ref}<{zhi},({zhi}-{lf_ref})/({zhi}-{fhi})*100,0))))")


NORM = AREF["norm_method"]
for key in ROUTE_KEYS:
    r = SC_ROW[key]
    dr = DM_ROW[key]
    style_cell(ws_sc.cell(row=r, column=1, value=f"=Inputs!A{IN_ROW[key]}"), bold=True, fmt="0")
    # Efficiency: fuel per passenger (lower is better)
    eff = norm_expr(f"Derived_Metrics!P{dr}", "Derived_Metrics!$P$5:$P$7", True, NORM)
    # Demand: load factor trapezoid (independent of normalisation method)
    dem = trapezoid_expr(f"Derived_Metrics!O{dr}")
    # Accessibility: composite of population-served and stop-density sub-scores
    pop_sub = norm_expr(f"Derived_Metrics!M{dr}", "Derived_Metrics!$M$5:$M$7", False, NORM)
    den_sub = norm_expr(f"Derived_Metrics!R{dr}", "Derived_Metrics!$R$5:$R$7", False, NORM)
    acc = f"{AREF['subw_pop']}*({pop_sub})+{AREF['subw_density']}*({den_sub})"
    # Operating cost: total RM/day (lower is better)
    cost = norm_expr(f"Derived_Metrics!L{dr}", "Derived_Metrics!$L$5:$L$7", True, NORM)
    for col, expr, fmt in [(2, eff, "0.0"), (3, dem, "0.0"), (4, acc, "0.0"), (5, cost, "0.0")]:
        style_cell(ws_sc.cell(row=r, column=col, value=f"={expr}"), fmt=fmt)

# identical-columns check
pair_cols = [("B", "C"), ("B", "D"), ("B", "E"), ("C", "D"), ("C", "E"), ("D", "E")]
pair_terms = ",".join(
    f"(({x}5={y}5)+({x}6={y}6)+({x}7={y}7))" for x, y in pair_cols
)
ws_sc.merge_cells("A9:E9")
c = ws_sc.cell(row=9, column=1,
               value=f'=IF(MAX({pair_terms})=3,"WARNING — two criterion score columns are identical; the criteria are double-counting.","OK — all four criterion score columns differ.")')
c.font = F_BOLD
c.alignment = AL_WRAP
c.fill = FILL_OK
ws_sc.conditional_formatting.add(
    "A9",
    FormulaRule(formula=[f"MAX({pair_terms})=3"], fill=FILL_BAD, font=F_BAD),
)

# Raw measures block
RAW_H = 11
header_row(ws_sc, RAW_H, ["Route", "Fuel per passenger (L)", "Load factor", "Population served (persons)",
                          "Stop density (stops/km)", "Operating cost (RM/day)"], height=36)
for key in ROUTE_KEYS:
    r = RAW_H + 1 + (0 if key == "A" else (1 if key == "B" else 2))
    dr = DM_ROW[key]
    style_cell(ws_sc.cell(row=r, column=1, value=f"=Inputs!A{IN_ROW[key]}"), bold=True, fmt="0")
    for col, src, fmt in [(2, "P", "0.0000"), (3, "O", "0.000"), (4, "M", "#,##0"),
                          (5, "R", "0.000"), (6, "L", "0.00")]:
        style_cell(ws_sc.cell(row=r, column=col, value=f"=Derived_Metrics!{src}{dr}"), fmt=fmt)
ws_sc.cell(row=RAW_H - 1, column=1, value="Raw criterion measures (fed from Derived_Metrics)").font = F_BOLD_NAVY

# Explanation block
EXP = RAW_H + 6
ws_sc.cell(row=EXP, column=1, value="How the scores are built").font = F_BOLD_NAVY
ws_sc.merge_cells(start_row=EXP, start_column=1, end_row=EXP, end_column=5)
notes_sc = [
    "Min-Max (default): higher-is-better score = (x − min) ÷ (max − min) × 100; lower-is-better score = "
    "(max − x) ÷ (max − min) × 100. Ratio-to-best: higher-is-better = x ÷ max × 100; lower-is-better = min ÷ x × 100. "
    "Equal values give 100 (guarded); a zero numerator/denominator is guarded with IF.",
    "Passenger Demand is NOT a plain higher-is-better measure. It uses a trapezoid on the load factor with the four "
    "blue thresholds on Assumptions: 0 at or below LF_zero_low (0.20), rising to 100 at LF_full_low (0.50), flat at "
    "100 until LF_full_high (0.85), then falling to 0 at LF_zero_high (1.30). Persistently low and overcrowded service "
    "are both penalised, as the brief asks. Because the trapezoid has absolute anchors it is not affected by the "
    "normalisation-method switch (it already lies on a 0–100 scale).",
    "Accessibility is a composite of two sub-scores with blue sub-weights on Assumptions (default 50/50): population "
    "served (stops × catchment area × density) and stop density (stops per km). Sub-district demographic data for the "
    "station catchment was unavailable, so no zone-level demographic measure was fabricated; these two achievable "
    "measures are used and documented.",
    "Operating Cost uses total operating cost (RM/day), not cost per passenger. Cost per passenger is information only "
    "on Derived_Metrics column Q. This choice keeps fleet size and fuel price visible in the cost criterion.",
]
for i, text in enumerate(notes_sc):
    note(ws_sc, EXP + 1 + i, text, last_col=5, height=44)

EXAG_ROW = EXP + 6
ws_sc.cell(row=EXAG_ROW, column=1, value="Min-Max exaggeration (documented limitation)").font = F_BOLD_NAVY
ws_sc.merge_cells(start_row=EXAG_ROW, start_column=1, end_row=EXAG_ROW, end_column=5)
ws_sc.merge_cells(start_row=EXAG_ROW + 1, start_column=1, end_row=EXAG_ROW + 1, end_column=5)
c = ws_sc.cell(row=EXAG_ROW + 1, column=1,
               value='="Min–max stretches small differences: the worst route on fuel per passenger is "'
                     '&TEXT(MAX(Derived_Metrics!$P$5:$P$7)/MIN(Derived_Metrics!$P$5:$P$7)-1,"0.0%")'
                     '&" above the best route, yet min–max gives it a score of 0 while ratio-to-best gives it "'
                     '&TEXT(MIN(Derived_Metrics!$P$5:$P$7)/MAX(Derived_Metrics!$P$5:$P$7)*100,"0.0")'
                     '&" out of 100. That is why What_If reports the winner under both methods (Base vs scenario 11)."')
c.font = F_BODY
c.alignment = AL_WRAP
ws_sc.row_dimensions[EXAG_ROW + 1].height = 32

# ==========================================================================
# CONSTRAINTS
# ==========================================================================
set_widths(ws_co, [8, 12, 11, 13, 12, 11, 12, 14, 13, 14, 16, 11, 34])
title(ws_co, "Constraints and Feasibility",
      "A route is feasible only if it passes all three constraints. Thresholds are blue inputs on Assumptions.")
ws_co.cell(row=4, column=1, value="Thresholds (live links to Assumptions — edit the blue cells there)").font = F_BOLD_NAVY
ws_co.merge_cells(start_row=4, start_column=1, end_row=4, end_column=7)
th_header = [((1, 2), "Constraint"), ((3, 3), "Threshold"), ((4, 4), "Unit"), ((5, 5), "Type"), ((6, 8), "Source / justification")]
for (c0, c1), text in th_header:
    for cc in range(c0, c1 + 1):
        cell = ws_co.cell(row=5, column=cc)
        cell.fill = FILL_HEADER
        cell.border = BORDER
    ws_co.cell(row=5, column=c0, value=text).font = F_HEADER
    ws_co.cell(row=5, column=c0).alignment = AL_HEADER
    if c1 > c0:
        ws_co.merge_cells(start_row=5, start_column=c0, end_row=5, end_column=c1)
ws_co.row_dimensions[5].height = 24
constraint_defs = [
    ("Load factor ≤ max acceptable", AREF["max_lf"], "load factor", "Documented assumption",
     "Overcrowding constraint: above this load factor the service is not acceptable."),
    ("Trips per day ≥ minimum", AREF["min_trips"], "trips / day", "Documented assumption",
     "Minimum acceptable daily service frequency."),
    ("Population served ≥ minimum", AREF["min_pop"], "persons", "Documented assumption",
     "Tied to the first/last-mile gap: a feeder should serve a meaningful catchment population. "
     "The threshold is stated by this model, not an external standard."),
]
for i, (label, ref, unit, kind, src) in enumerate(constraint_defs):
    r = 6 + i
    for (c0, c1) in ((1, 2), (3, 3), (4, 4), (5, 5), (6, 8)):
        for cc in range(c0, c1 + 1):
            ws_co.cell(row=r, column=cc).border = BORDER
    ws_co.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    style_cell(ws_co.cell(row=r, column=1, value=label), bold=True, wrap=True,
               align=Alignment(vertical="center", wrap_text=True))
    style_cell(ws_co.cell(row=r, column=3, value=f"={ref}"), fmt=("0.00" if i == 0 else ("0" if i == 1 else "#,##0")), bold=True)
    style_cell(ws_co.cell(row=r, column=4, value=unit), wrap=True)
    style_cell(ws_co.cell(row=r, column=5, value=kind), wrap=True)
    ws_co.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    style_cell(ws_co.cell(row=r, column=6, value=src), wrap=True)
    ws_co.row_dimensions[r].height = 34

ws_co.cell(row=10, column=1, value="Pass / fail per route").font = F_BOLD_NAVY
ws_co.merge_cells(start_row=10, start_column=1, end_row=10, end_column=13)
header_row(ws_co, 11, ["Route", "Load factor", "Max LF", "Load factor check", "Trips/day used", "Min trips",
                       "Trips check", "Population served", "Min population", "Population check",
                       "Constraints passed (of 3)", "Feasible?", "Reason(s) failed"], height=40)
CO_ROW = {"A": 12, "B": 13, "C": 14}
for key in ROUTE_KEYS:
    r = CO_ROW[key]
    dr = DM_ROW[key]
    style_cell(ws_co.cell(row=r, column=1, value=f"=Inputs!A{IN_ROW[key]}"), bold=True, fmt="0")
    style_cell(ws_co.cell(row=r, column=2, value=f"=Derived_Metrics!O{dr}"), fmt="0.000")
    style_cell(ws_co.cell(row=r, column=3, value=f"={AREF['max_lf']}"), fmt="0.00")
    style_cell(ws_co.cell(row=r, column=4, value=f'=IF(B{r}<=C{r},"Pass","Fail")'), align=AL_CENTER)
    style_cell(ws_co.cell(row=r, column=5, value=f"=Derived_Metrics!E{dr}"), fmt="0")
    style_cell(ws_co.cell(row=r, column=6, value=f"={AREF['min_trips']}"), fmt="0")
    style_cell(ws_co.cell(row=r, column=7, value=f'=IF(E{r}>=F{r},"Pass","Fail")'), align=AL_CENTER)
    style_cell(ws_co.cell(row=r, column=8, value=f"=Derived_Metrics!M{dr}"), fmt="#,##0")
    style_cell(ws_co.cell(row=r, column=9, value=f"={AREF['min_pop']}"), fmt="#,##0")
    style_cell(ws_co.cell(row=r, column=10, value=f'=IF(H{r}>=I{r},"Pass","Fail")'), align=AL_CENTER)
    style_cell(ws_co.cell(row=r, column=11, value=f'=(D{r}="Pass")+(G{r}="Pass")+(J{r}="Pass")'), fmt="0", align=AL_CENTER)
    style_cell(ws_co.cell(row=r, column=12, value=f'=IF(K{r}=3,"Yes","No")'), bold=True, align=AL_CENTER)
    style_cell(ws_co.cell(row=r, column=13, value=f'=IF(L{r}="Yes","—",TRIM(IF(B{r}>C{r},"Load factor above maximum. ","")'
                                                   f'&IF(E{r}<F{r},"Trips below minimum. ","")'
                                                   f'&IF(H{r}<I{r},"Population below minimum. ","")))'), wrap=True)
    ws_co.row_dimensions[r].height = 30

for rng in ("D12:D14", "G12:G14", "J12:J14"):
    ws_co.conditional_formatting.add(rng, FormulaRule(formula=[f'{rng[0:1]}{rng[1:3]}="Fail"'], fill=FILL_BAD, font=F_BAD))
ws_co.conditional_formatting.add("L12:L14", FormulaRule(formula=['L12="Yes"'], fill=FILL_OK, font=F_OK))
ws_co.conditional_formatting.add("L12:L14", FormulaRule(formula=['L12="No"'], fill=FILL_BAD, font=F_BAD))

ws_co.cell(row=16, column=1, value='="Feasible routes: "&COUNTIF(L12:L14,"Yes")&" of 3. Results recommends the highest-ranked feasible route."').font = F_BOLD
ws_co.merge_cells(start_row=16, start_column=1, end_row=16, end_column=13)
note(ws_co, 18,
     "How feasibility works: each route is tested against the three thresholds above. 'Feasible?' is Yes only when all "
     "three checks pass. The Results sheet uses this column so that RECOMMENDED can only go to a feasible route; if no "
     "route is feasible, Results shows 'No feasible route'. Constraint values are Documented assumptions and can be "
     "changed on Assumptions (blue cells).", last_col=13, height=30)

# ==========================================================================
# RESULTS
# ==========================================================================
set_widths(ws_re, [8, 13, 13, 13, 13, 15, 7, 10, 12, 14])
title(ws_re, "WSM Results and Ranking",
      "Total weighted score = Σ (criterion weight × normalised score). RECOMMENDED goes to the highest-ranked feasible route only.")
ws_re.merge_cells("A3:J3")
c = ws_re.cell(row=3, column=1,
               value='="MODEL REVISION — this rebuilt model replaces the earlier draft, which ranked Route B first '
                     '(score 80.00). After correcting load factor/overcrowding, fleet sizing and double-counted '
                     'demand/accessibility, the recommended route is Route "&$C$11&" (score "&TEXT($F$11,"0.00")&"). '
                     'See Overview → Model revision note."')
c.font = F_BOLD
c.fill = FILL_AMBER
c.alignment = AL_WRAP
ws_re.row_dimensions[3].height = 48

RE_H = 5
RE0 = 6
RE_ROW = {"A": 6, "B": 7, "C": 8}
header_row(ws_re, RE_H, ["Route", "Resource Efficiency", "Passenger Demand", "Accessibility", "Operating Cost",
                         "Total weighted score", "Rank", "Feasible?", "Feasible score (helper)", "Status"], height=40)
for key in ROUTE_KEYS:
    r = RE_ROW[key]
    sc = SC_ROW[key]
    style_cell(ws_re.cell(row=r, column=1, value=f"=Inputs!A{IN_ROW[key]}"), bold=True, fmt="0")
    for col, wrow in zip(range(2, 6), range(4, 8)):
        style_cell(ws_re.cell(row=r, column=col,
                              value=f"=Criteria_Weights!$B${wrow}*Scores!{get_column_letter(col)}{sc}"), fmt="0.00")
    style_cell(ws_re.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})"), fmt="0.00", bold=True)
    style_cell(ws_re.cell(row=r, column=7, value=f'=COUNTIF($F$6:$F$8,">"&F{r})+1'), fmt="0", bold=True, align=AL_CENTER)
    style_cell(ws_re.cell(row=r, column=8, value=f"=Constraints!$L${CO_ROW[key]}"), align=AL_CENTER)
    style_cell(ws_re.cell(row=r, column=9, value=f'=IF(H{r}="Yes",F{r},-1)'), fmt="0.00")
    style_cell(ws_re.cell(row=r, column=10, value=f'=IF(A{r}=$C$11,"RECOMMENDED",IF(H{r}="Yes","Feasible","Infeasible"))'),
               bold=True, align=AL_CENTER)
ws_re.conditional_formatting.add("H6:H8", FormulaRule(formula=['H6="Yes"'], fill=FILL_OK, font=F_OK))
ws_re.conditional_formatting.add("H6:H8", FormulaRule(formula=['H6="No"'], fill=FILL_BAD, font=F_BAD))
ws_re.conditional_formatting.add("J6:J8", FormulaRule(formula=['J6="RECOMMENDED"'], fill=FILL_OK, font=F_OK))
ws_re.conditional_formatting.add("J6:J8", FormulaRule(formula=['J6="Infeasible"'], fill=FILL_BAD, font=F_BAD))

# Recommendation block: labels merged A:B, values C:D, secondary score label E / value F
LBL_AL = Alignment(vertical="center", wrap_text=True)
ws_re.cell(row=10, column=1, value="Recommendation (feasible-aware)").font = F_BOLD_NAVY
ws_re.merge_cells(start_row=10, start_column=1, end_row=10, end_column=6)

ws_re.merge_cells("A11:B11")
rec_lbl = ws_re.cell(row=11, column=1, value="Recommended route")
style_cell(rec_lbl, bold=True, align=LBL_AL)
ws_re.merge_cells("C11:D11")
rec = ws_re.cell(row=11, column=3,
                 value='=IF(COUNTIF($H$6:$H$8,"Yes")=0,"No feasible route",INDEX($A$6:$A$8,MATCH(MAX($I$6:$I$8),$I$6:$I$8,0)))')
rec.font = F_BIG
rec.fill = FILL_HIGHLIGHT
rec.border = BORDER
rec.alignment = AL_CENTER
style_cell(ws_re.cell(row=11, column=5, value="Recommended score"), bold=True, wrap=True, align=LBL_AL)
sc_cell = ws_re.cell(row=11, column=6, value='=IF(COUNTIF($H$6:$H$8,"Yes")=0,"—",MAX($I$6:$I$8))')
sc_cell.font = F_MED
sc_cell.fill = FILL_HIGHLIGHT
sc_cell.border = BORDER
sc_cell.number_format = "0.00"
sc_cell.alignment = AL_CENTER

ws_re.merge_cells("A12:B12")
style_cell(ws_re.cell(row=12, column=1, value="Runner-up (next-best feasible)"), bold=True, align=LBL_AL)
ws_re.merge_cells("C12:D12")
style_cell(ws_re.cell(row=12, column=3,
                      value='=IF(COUNTIF($H$6:$H$8,"Yes")<2,"—",INDEX($A$6:$A$8,MATCH(LARGE($I$6:$I$8,2),$I$6:$I$8,0)))'),
            bold=True, align=AL_CENTER)
style_cell(ws_re.cell(row=12, column=5, value="Runner-up score"), bold=True, wrap=True, align=LBL_AL)
style_cell(ws_re.cell(row=12, column=6,
                      value='=IF(COUNTIF($H$6:$H$8,"Yes")<2,"—",LARGE($I$6:$I$8,2))'), fmt="0.00", bold=True, align=AL_CENTER)
ws_re.merge_cells("A13:B13")
style_cell(ws_re.cell(row=13, column=1, value="Margin (recommended − runner-up)"), bold=True, align=LBL_AL)
ws_re.merge_cells("C13:D13")
style_cell(ws_re.cell(row=13, column=3, value='=IF($C$12="—","—",$F$11-$F$12)'), fmt="0.00", bold=True, align=AL_CENTER)
ws_re.merge_cells("A14:B14")
style_cell(ws_re.cell(row=14, column=1, value="Feasible alternatives (of 3)"), bold=True, align=LBL_AL)
ws_re.merge_cells("C14:D14")
style_cell(ws_re.cell(row=14, column=3, value='=COUNTIF($H$6:$H$8,"Yes")'), fmt="0", bold=True, align=AL_CENTER)
ws_re.merge_cells("A15:B15")
style_cell(ws_re.cell(row=15, column=1, value="Status summary"), bold=True, align=LBL_AL)
ws_re.merge_cells("C15:J15")
c = ws_re.cell(row=15, column=3,
               value='=IF(COUNTIF($H$6:$H$8,"Yes")=0,"No feasible route — every alternative fails at least one constraint.",'
                     '"Route "&$C$11&" is the highest-ranked of "&$C$14&" feasible alternative(s), with a weighted score of "'
                     '&TEXT($F$11,"0.00")&" out of 100.")')
c.font = F_BOLD
c.alignment = AL_WRAP
for rr, hh in ((11, 36), (12, 28), (13, 28), (14, 22), (15, 24)):
    ws_re.row_dimensions[rr].height = hh

note(ws_re, 17,
     "How to read this sheet: each weighted contribution column is weight × normalised score (e.g. column B = "
     "Criteria_Weights!B4 × Scores!B5). Total weighted score is their sum. Rank uses COUNTIF over the total column "
     "(1 = highest). Feasible? comes from Constraints. The helper column gives a feasible route its real score and "
     "gives an infeasible route −1, so MAX and MATCH in the recommendation block can only select a feasible route. "
     "If no route is feasible the block shows 'No feasible route'.", last_col=10, height=44)
note(ws_re, 19,
     "The What_If sheet re-runs this calculation under eleven scenarios and a cost-weight sweep; check its robustness "
     "verdict before quoting the recommendation.", last_col=10, height=20)

# Result-cell references used by later sheets
RES = {
    "rec_route": "Results!$C$11",
    "rec_score": "Results!$F$11",
    "runner": "Results!$C$12",
    "runner_score": "Results!$F$12",
    "margin": "Results!$C$13",
    "feasible_count": "Results!$C$14",
    "status_summary": "Results!$C$15",
}

# ==========================================================================
# WHAT_IF
# ==========================================================================
WI_DEF_H = 6
WI_DEF0 = 7
WI_DEFN = WI_DEF0 + 10             # 17 (11 scenarios)
WI_LONG_H = 20
WI_LONG0 = 21
WI_LONGN = WI_LONG0 + 33 - 1       # 53 (11 x 3 rows)
WI_SUM_H = 56
WI_SUM0 = 57
WI_SUMN = WI_SUM0 + 10             # 67
WI_VERDICT_ROW = 68
WI_CHECK_ROW = 69
WI_SEC_D = 71
WI_SWEEP_H = 72
WI_SWEEP0 = 73
WI_SWEEPN = WI_SWEEP0 + 12         # 85 (0..60 by 5)
WI_TIP_ROW = 87
WI_TIP_PHRASE_ROW = 88
WI_SEC_E = 90
WI_INTERP0 = 91

set_widths(ws_wi, [5, 25, 34, 9, 9, 9, 9, 9, 10, 10, 10, 13, 9, 9])
title(ws_wi, "What-If Analysis: Scenario Engine",
      "Every scenario re-runs the full chain for all three routes; blue override cells are in the scenario table. "
      "All figures are live formulas.")

# ---- A. Scenario definitions -------------------------------------------
section(ws_wi, 4, "A. Scenario definitions — blue cells are editable overrides", last_col=14)
header_row(ws_wi, WI_DEF_H,
           ["#", "Scenario", "Description / purpose", "Resource Efficiency weight", "Passenger Demand weight",
            "Accessibility weight", "Operating Cost weight", "Fuel price multiplier", "Bus capacity",
            "Generation-rate multiplier", "Auto-scale trips", "Normalisation method",
            "Weight total", "Weights OK?"], height=42)
SCEN_DEFS = [
    (1, "Base (linked)", "Base weights from Criteria_Weights and base assumptions from Assumptions.", "base"),
    (2, "Cost-priority", "Operating Cost weight raised to 35%; other weights scaled down. Weight profile 25/20/20/35.", "weights:0.25,0.20,0.20,0.35"),
    (3, "Accessibility-priority", "Accessibility weight raised to 35%. Weight profile 25/25/35/15.", "weights:0.25,0.25,0.35,0.15"),
    (4, "Efficiency-priority (SDG-focused)", "Resource Efficiency weight raised to 45%. Weight profile 45/20/20/15.", "weights:0.45,0.20,0.20,0.15"),
    (5, "Equal weights", "All four criteria weighted 25%.", "weights:0.25,0.25,0.25,0.25"),
    (6, "Fuel price +30%", "Diesel price multiplied by 1.30; all else at base.", "fuel:1.30"),
    (7, "Bus capacity 40", "Bus capacity reduced to 40 passengers per trip; all else at base.", "capacity:40"),
    (8, "Bus capacity 80", "Bus capacity increased to 80 passengers per trip; all else at base.", "capacity:80"),
    (9, "Passenger generation rate −30%", "Passenger generation rate multiplied by 0.70; all else at base. Kept to show that "
        "multiplicative constants cancel under Min-Max (see interpretation).", "gen:0.70"),
    (10, "Auto-scale trips = Yes", "Trips used become service-adjusted: MAX(benchmark trips, trips needed for the load-"
        "factor band); all else at base.", "auto:Yes"),
    (11, "Ratio-to-best normalisation", "Normalisation method switched to Ratio-to-best; all else at base.", "norm:Ratio-to-best"),
]
for i, (num, name, desc, variant) in enumerate(SCEN_DEFS):
    r = WI_DEF0 + i
    style_cell(ws_wi.cell(row=r, column=1, value=num), bold=True, fmt="0", align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=2, value=name), bold=True, wrap=True)
    style_cell(ws_wi.cell(row=r, column=3, value=desc), wrap=True)
    if variant == "base":
        for j, cwcol in enumerate([4, 5, 6, 7]):
            style_cell(ws_wi.cell(row=r, column=4 + j, value=f"=Criteria_Weights!$B${4 + j}"), fmt="0%")
        style_cell(ws_wi.cell(row=r, column=8, value=1), input_value=True, fmt="0.00")
        style_cell(ws_wi.cell(row=r, column=9, value=f"={AREF['bus_capacity']}"), fmt="0")
        style_cell(ws_wi.cell(row=r, column=10, value=1), input_value=True, fmt="0.00")
        style_cell(ws_wi.cell(row=r, column=11, value=f"={AREF['auto_scale']}"), align=AL_CENTER)
        style_cell(ws_wi.cell(row=r, column=12, value=f"={AREF['norm_method']}"), align=AL_CENTER)
    else:
        kind, payload = variant.split(":", 1)
        # defaults link to the Base row (row WI_DEF0)
        for col in range(4, 13):
            colletter = get_column_letter(col)
            style_cell(ws_wi.cell(row=r, column=col, value=f"=${colletter}${WI_DEF0}"),
                       fmt={4: "0%", 5: "0%", 6: "0%", 7: "0%", 8: "0.00", 9: "0", 10: "0.00"}.get(col),
                       align=(AL_CENTER if col in (11, 12) else None))
        if kind == "weights":
            ws = [float(x) for x in payload.split(",")]
            for j, w in enumerate(ws):
                style_cell(ws_wi.cell(row=r, column=4 + j, value=w), input_value=True, fmt="0%")
        elif kind == "fuel":
            style_cell(ws_wi.cell(row=r, column=8, value=float(payload)), input_value=True, fmt="0.00")
        elif kind == "capacity":
            style_cell(ws_wi.cell(row=r, column=9, value=int(payload)), input_value=True, fmt="0")
        elif kind == "gen":
            style_cell(ws_wi.cell(row=r, column=10, value=float(payload)), input_value=True, fmt="0.00")
        elif kind == "auto":
            style_cell(ws_wi.cell(row=r, column=11, value=payload), input_value=True, align=AL_CENTER)
        elif kind == "norm":
            style_cell(ws_wi.cell(row=r, column=12, value=payload), input_value=True, align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=13, value=f"=SUM(D{r}:G{r})"), fmt="0%", bold=True, align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=14, value=f'=IF(ROUND(M{r},6)=1,"OK","CHECK")'), align=AL_CENTER)
    ws_wi.row_dimensions[r].height = 30
ws_wi.conditional_formatting.add(f"N{WI_DEF0}:N{WI_DEFN}",
                                FormulaRule(formula=[f'NOT(ROUND($M{WI_DEF0},6)=1)'], fill=FILL_BAD, font=F_BAD))

# Data validation for the override cells
dv_wi_w = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False,
                         showErrorMessage=True, errorTitle="Weight", error="Weights must be between 0 and 1.")
dv_wi_mult = DataValidation(type="decimal", operator="between", formula1="0", formula2="10", allow_blank=False,
                            showErrorMessage=True, errorTitle="Multiplier", error="Enter a positive multiplier (e.g. 1.30).")
dv_wi_cap = DataValidation(type="whole", operator="between", formula1="1", formula2="500", allow_blank=False,
                           showErrorMessage=True, errorTitle="Bus capacity", error="Enter a whole number of passengers (1-500).")
dv_wi_gen = DataValidation(type="decimal", operator="between", formula1="0", formula2="5", allow_blank=False,
                           showErrorMessage=True, errorTitle="Generation multiplier", error="Enter a multiplier between 0 and 5.")
dv_wi_auto = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False, showErrorMessage=True,
                            errorTitle="Auto-scale trips", error="Choose Yes or No from the dropdown.")
dv_wi_norm = DataValidation(type="list", formula1='"Min-Max,Ratio-to-best"', allow_blank=False, showErrorMessage=True,
                            errorTitle="Normalisation method", error="Choose Min-Max or Ratio-to-best from the dropdown.")
for dv in (dv_wi_w, dv_wi_mult, dv_wi_cap, dv_wi_gen, dv_wi_auto, dv_wi_norm):
    ws_wi.add_data_validation(dv)
dv_wi_w.add(f"D{WI_DEF0}:G{WI_DEFN}")
dv_wi_mult.add(f"H{WI_DEF0}:H{WI_DEFN}")
dv_wi_cap.add(f"I{WI_DEF0}:I{WI_DEFN}")
dv_wi_gen.add(f"J{WI_DEF0}:J{WI_DEFN}")
dv_wi_auto.add(f"K{WI_DEF0}:K{WI_DEFN}")
dv_wi_norm.add(f"L{WI_DEF0}:L{WI_DEFN}")

# ---- B. Long-format scenario engine ------------------------------------
section(ws_wi, 18, "B. Scenario engine — one row per scenario × route (full chain of formulas)", last_col=37)
long_headers = [
    "Scenario #", "Scenario", "Route", "Distance_km", "Bus stops", "Benchmark trips/day",
    "Resource Efficiency weight", "Passenger Demand weight", "Accessibility weight", "Operating Cost weight",
    "Fuel price multiplier", "Bus capacity", "Generation-rate multiplier", "Auto-scale trips",
    "Normalisation method", "Population served", "Daily passengers", "Trips used/day", "Vehicle-km/day",
    "Fuel (L/day)", "Fuel cost (RM/day)", "Vehicles", "Driver cost (RM/day)", "Maintenance (RM/day)",
    "Operating cost (RM/day)", "Load factor", "Fuel per passenger (L)", "Stop density (stops/km)",
    "Efficiency score", "Demand score", "Accessibility score", "Operating cost score", "Weighted total",
    "Rank", "Feasible?", "Feasible score (helper)", "Status",
]
header_row(ws_wi, WI_LONG_H, long_headers, height=52)
for i in range(11):
    def_row = WI_DEF0 + i
    r0 = WI_LONG0 + 3 * i
    r2 = r0 + 2
    for j, key in enumerate(ROUTE_KEYS):
        r = r0 + j
        dr = DM_ROW[key]
        style_cell(ws_wi.cell(row=r, column=1, value=i + 1), fmt="0", align=AL_CENTER)
        style_cell(ws_wi.cell(row=r, column=2, value=f"=$B${def_row}"), wrap=True)
        style_cell(ws_wi.cell(row=r, column=3, value=f"=Inputs!$A${IN_ROW[key]}"), bold=True, fmt="0")
        style_cell(ws_wi.cell(row=r, column=4, value=f"=Inputs!$C${IN_ROW[key]}"), fmt="0.0")
        style_cell(ws_wi.cell(row=r, column=5, value=f"=Inputs!$D${IN_ROW[key]}"), fmt="0")
        style_cell(ws_wi.cell(row=r, column=6, value=f"=Inputs!$E${IN_ROW[key]}"), fmt="0")
        for col, defcol in zip(range(7, 16), ["D", "E", "F", "G", "H", "I", "J", "K", "L"]):
            style_cell(ws_wi.cell(row=r, column=col, value=f"=${defcol}${def_row}"),
                       fmt={7: "0%", 8: "0%", 9: "0%", 10: "0%", 11: "0.00", 12: "0", 13: "0.00"}.get(col),
                       align=(AL_CENTER if col in (14, 15) else None))
        # full chain
        chain = {
            16: f"=E{r}*{AREF['pop_per_stop']}",
            17: f"=P{r}*{AREF['gen_rate']}*M{r}",
            18: f'=IF(N{r}="Yes",MAX(F{r},ROUNDUP(Q{r}/(L{r}*{AREF["lf_full_high"]}),0)),F{r})',
            19: f"=D{r}*R{r}",
            20: f"=S{r}/{AREF['fuel_economy']}",
            21: f"=T{r}*{AREF['diesel_price']}*K{r}",
            22: f"=ROUNDUP(S{r}/{AREF['max_vkm']},0)",
            23: f"=V{r}*{AREF['driver_cost']}",
            24: f"=S{r}*{AREF['maint_cost']}",
            25: f"=U{r}+W{r}+X{r}",
            26: f"=Q{r}/(R{r}*L{r})",
            27: f"=T{r}/Q{r}",
            28: f"=E{r}/D{r}",
        }
        # normalisation expressions within this scenario's 3-route block
        eff = norm_expr(f"AA{r}", f"$AA${r0}:$AA${r2}", True, f"$O{r}")
        dem = trapezoid_expr(f"Z{r}")
        pop_sub = norm_expr(f"P{r}", f"$P${r0}:$P${r2}", False, f"$O{r}")
        den_sub = norm_expr(f"AB{r}", f"$AB${r0}:$AB${r2}", False, f"$O{r}")
        acc = f"{AREF['subw_pop']}*({pop_sub})+{AREF['subw_density']}*({den_sub})"
        cost = norm_expr(f"Y{r}", f"$Y${r0}:$Y${r2}", True, f"$O{r}")
        chain.update({
            29: f"={eff}", 30: f"={dem}", 31: f"={acc}", 32: f"={cost}",
            33: f"=SUMPRODUCT(G{r}:J{r},AC{r}:AF{r})",
            34: f'=COUNTIF($AG${r0}:$AG${r2},">"&AG{r})+1',
            35: f'=IF(AND(Z{r}<={AREF["max_lf"]},R{r}>={AREF["min_trips"]},P{r}>={AREF["min_pop"]}),"Yes","No")',
            36: f'=IF(AI{r}="Yes",AG{r},-1)',
            37: f'=IF(AJ{r}=MAX($AJ${r0}:$AJ${r2}),"BEST FEASIBLE",IF(AI{r}="Yes","Feasible","Infeasible"))',
        })
        fmts = {16: "#,##0", 17: "#,##0", 18: "0", 19: "#,##0.0", 20: "0.00", 21: "0.00", 22: "0",
                23: "0.00", 24: "0.00", 25: "0.00", 26: "0.000", 27: "0.0000", 28: "0.000",
                29: "0.0", 30: "0.0", 31: "0.0", 32: "0.0", 33: "0.00", 34: "0", 36: "0.00"}
        for col, expr in chain.items():
            style_cell(ws_wi.cell(row=r, column=col, value=expr), fmt=fmts.get(col),
                       align=(AL_CENTER if col in (34, 35, 37) else None),
                       bold=(col == 33))
ws_wi.conditional_formatting.add(f"AI{WI_LONG0}:AI{WI_LONGN}",
                                FormulaRule(formula=[f'AI{WI_LONG0}="Yes"'], fill=FILL_OK, font=F_OK))
ws_wi.conditional_formatting.add(f"AI{WI_LONG0}:AI{WI_LONGN}",
                                FormulaRule(formula=[f'AI{WI_LONG0}="No"'], fill=FILL_BAD, font=F_BAD))

# ---- C. Summary table --------------------------------------------------
section(ws_wi, 54, "C. Scenario summary — winner, runner-up, margin and change vs base", last_col=9)
header_row(ws_wi, WI_SUM_H,
           ["#", "Scenario", "Winner (highest-ranked feasible)", "Winner score", "Runner-up", "Runner-up score",
            "Margin", "Recommendation changed vs base?", "What drives the result"], height=40)
for cc in range(10, 15):
    cell = ws_wi.cell(row=WI_SUM_H, column=cc)
    cell.fill = FILL_HEADER
    cell.border = BORDER
ws_wi.merge_cells(start_row=WI_SUM_H, start_column=9, end_row=WI_SUM_H, end_column=14)
sum_notes = [
    "Base model (30/25/25/20).",
    "Cost weight raised to 35%; other weights scaled down.",
    "Accessibility weight raised to 35%.",
    "Efficiency weight raised to 45% (SDG focus).",
    "Equal weights 25% each.",
    "Diesel price × 1.30; everything else at base.",
    "Bus capacity 40; everything else at base.",
    "Bus capacity 80; everything else at base.",
    "Generation rate × 0.70; demonstrates constant cancellation under Min-Max.",
    "Auto-scale trips = Yes: trips adjusted to carry passengers inside the load-factor band.",
    "Ratio-to-best normalisation instead of Min-Max.",
]
for i in range(11):
    r = WI_SUM0 + i
    r0 = WI_LONG0 + 3 * i
    r2 = r0 + 2
    style_cell(ws_wi.cell(row=r, column=1, value=i + 1), fmt="0", align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=2, value=f"=$B${WI_DEF0 + i}"), bold=True, wrap=True)
    style_cell(ws_wi.cell(row=r, column=3,
                          value=f'=IF(MAX($AJ${r0}:$AJ${r2})<0,"No feasible route",'
                                f'INDEX($C${r0}:$C${r2},MATCH(MAX($AJ${r0}:$AJ${r2}),$AJ${r0}:$AJ${r2},0)))'),
               bold=True, align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=4, value=f'=IF(MAX($AJ${r0}:$AJ${r2})<0,"—",MAX($AJ${r0}:$AJ${r2}))'), fmt="0.00", align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=5,
                          value=f'=IF(COUNTIF($AI${r0}:$AI${r2},"Yes")<2,"—",'
                                f'INDEX($C${r0}:$C${r2},MATCH(LARGE($AJ${r0}:$AJ${r2},2),$AJ${r0}:$AJ${r2},0)))'),
               align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=6, value=f'=IF(COUNTIF($AI${r0}:$AI${r2},"Yes")<2,"—",LARGE($AJ${r0}:$AJ${r2},2))'),
               fmt="0.00", align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=7, value=f'=IF(E{r}="—","—",D{r}-F{r})'), fmt="0.00", align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=8, value=f'=IF(C{r}=$C${WI_SUM0},"No","Yes")'), align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=9, value=sum_notes[i]), wrap=True)
    for cc in range(10, 15):
        ws_wi.cell(row=r, column=cc).border = BORDER
    ws_wi.merge_cells(start_row=r, start_column=9, end_row=r, end_column=14)
    ws_wi.row_dimensions[r].height = 24
ws_wi.conditional_formatting.add(f"H{WI_SUM0}:H{WI_SUMN}",
                                FormulaRule(formula=[f'H{WI_SUM0}="No"'], fill=FILL_OK, font=F_OK))
ws_wi.conditional_formatting.add(f"H{WI_SUM0}:H{WI_SUMN}",
                                FormulaRule(formula=[f'H{WI_SUM0}="Yes"'], fill=FILL_AMBER, font=F_BOLD))
# verdict + base check
style_cell(ws_wi.cell(row=WI_VERDICT_ROW, column=1, value="Robustness verdict"), bold=True)
ws_wi.cell(row=WI_VERDICT_ROW, column=1).font = F_BOLD_NAVY
ws_wi.merge_cells(start_row=WI_VERDICT_ROW, start_column=2, end_row=WI_VERDICT_ROW, end_column=9)
c = ws_wi.cell(row=WI_VERDICT_ROW, column=2,
               value=f'="Winner is unchanged in "&COUNTIF($H${WI_SUM0}:$H${WI_SUMN},"No")&" of "'
                     f'&COUNTA($H${WI_SUM0}:$H${WI_SUMN})&" scenarios (base winner: Route "&$C${WI_SUM0}'
                     f'&"; "&COUNTIF($H${WI_SUM0}:$H${WI_SUMN},"Yes")&" scenario(s) changed the winner)."')
c.font = F_BOLD
c.fill = FILL_HIGHLIGHT
c.alignment = AL_WRAP
ws_wi.row_dimensions[WI_VERDICT_ROW].height = 22
ws_wi.merge_cells(start_row=WI_CHECK_ROW, start_column=1, end_row=WI_CHECK_ROW, end_column=9)
c = ws_wi.cell(row=WI_CHECK_ROW, column=1,
               value=f'=IF($C${WI_SUM0}=Results!$C$11,"OK — Base scenario matches the Results recommendation.",'
                     f'"CHECK — Base scenario differs from Results (check weights, capacity and normalisation links).")')
c.font = F_NOTE

# ---- D. Cost-weight sweep ----------------------------------------------
section(ws_wi, 70, "D. Cost-weight sweep — Operating Cost weight 0% to 60% in 5-point steps, other weights scaled proportionally",
        last_col=13)
header_row(ws_wi, WI_SWEEP_H,
           ["Operating Cost weight", "Efficiency weight", "Demand weight", "Accessibility weight", "Weight total",
            "Route A score", "Route B score", "Route C score", "Feasible score A", "Feasible score B",
            "Feasible score C", "Winner (feasible only)", "Differs from base?"], height=42)
for k in range(13):
    r = WI_SWEEP0 + k
    if k == 0:
        ws_wi.cell(row=r, column=1, value=0)
    else:
        ws_wi.cell(row=r, column=1, value=f"=A{r-1}+0.05")
    ws_wi.cell(row=r, column=1).number_format = "0%"
    style_cell(ws_wi.cell(row=r, column=1), fmt="0%", bold=True, align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=2, value=f"=(1-$A{r})*Criteria_Weights!$B$4/(1-Criteria_Weights!$B$7)"), fmt="0.0%")
    style_cell(ws_wi.cell(row=r, column=3, value=f"=(1-$A{r})*Criteria_Weights!$B$5/(1-Criteria_Weights!$B$7)"), fmt="0.0%")
    style_cell(ws_wi.cell(row=r, column=4, value=f"=(1-$A{r})*Criteria_Weights!$B$6/(1-Criteria_Weights!$B$7)"), fmt="0.0%")
    style_cell(ws_wi.cell(row=r, column=5, value=f"=SUM($A{r}:$D{r})"), fmt="0.0%")
    style_cell(ws_wi.cell(row=r, column=6, value=f"=SUMPRODUCT($B{r}:$D{r},Scores!$B$5:$D$5)+$A{r}*Scores!$E$5"), fmt="0.00")
    style_cell(ws_wi.cell(row=r, column=7, value=f"=SUMPRODUCT($B{r}:$D{r},Scores!$B$6:$D$6)+$A{r}*Scores!$E$6"), fmt="0.00")
    style_cell(ws_wi.cell(row=r, column=8, value=f"=SUMPRODUCT($B{r}:$D{r},Scores!$B$7:$D$7)+$A{r}*Scores!$E$7"), fmt="0.00")
    style_cell(ws_wi.cell(row=r, column=9, value=f'=IF(Constraints!$L$12="Yes",F{r},-1)'), fmt="0.00")
    style_cell(ws_wi.cell(row=r, column=10, value=f'=IF(Constraints!$L$13="Yes",G{r},-1)'), fmt="0.00")
    style_cell(ws_wi.cell(row=r, column=11, value=f'=IF(Constraints!$L$14="Yes",H{r},-1)'), fmt="0.00")
    style_cell(ws_wi.cell(row=r, column=12,
                          value=f'=IF(MAX(I{r}:K{r})<0,"No feasible route",CHOOSE(MATCH(MAX(I{r}:K{r}),I{r}:K{r},0),"Route A","Route B","Route C"))'),
               bold=True, align=AL_CENTER)
    style_cell(ws_wi.cell(row=r, column=13, value=f'=IF(L{r}="Route "&Results!$C$11,"No","Yes")'), align=AL_CENTER)
ws_wi.conditional_formatting.add(f"M{WI_SWEEP0}:M{WI_SWEEPN}",
                                FormulaRule(formula=[f'M{WI_SWEEP0}="Yes"'], fill=FILL_AMBER, font=F_BOLD))

style_cell(ws_wi.cell(row=WI_TIP_ROW, column=1, value="Cost-weight tipping point (first step where the feasible winner differs from Results)"), bold=True)
ws_wi.merge_cells(start_row=WI_TIP_ROW, start_column=1, end_row=WI_TIP_ROW, end_column=4)
tip = ws_wi.cell(row=WI_TIP_ROW, column=5,
                 value=f'=IF(COUNTIF($M${WI_SWEEP0}:$M${WI_SWEEPN},"Yes")=0,"No change in range",'
                       f'INDEX($A${WI_SWEEP0}:$A${WI_SWEEPN},MATCH("Yes",$M${WI_SWEEP0}:$M${WI_SWEEPN},0)))')
tip.font = F_BOLD
tip.border = BORDER
tip.fill = FILL_HIGHLIGHT
tip.number_format = "0%"
tip.alignment = AL_CENTER
ws_wi.merge_cells(start_row=WI_TIP_PHRASE_ROW, start_column=1, end_row=WI_TIP_PHRASE_ROW, end_column=13)
c = ws_wi.cell(row=WI_TIP_PHRASE_ROW, column=1,
               value=f'="Cost-weight tipping point: "&IF(ISNUMBER($E${WI_TIP_ROW}),"winner changes at a cost weight of "'
                     f'&TEXT($E${WI_TIP_ROW},"0%")&" (first step where the feasible winner differs from Results).",'
                     f'"no change in range (Operating Cost weight 0%–60%).")&" Base Operating Cost weight = "'
                     f'&TEXT(Criteria_Weights!$B$7,"0%")&"; the other three weights are scaled proportionally so the weights '
                     f'total 100%."')
c.font = F_BOLD
c.alignment = AL_WRAP
ws_wi.row_dimensions[WI_TIP_PHRASE_ROW].height = 28

# ---- E. Interpretation -------------------------------------------------
section(ws_wi, WI_SEC_E, "E. Interpretation — formula-driven sentences using live cells", last_col=13)
interp = [
    f'="Normalisation method: under Min-Max the base winner is Route "&Results!$C$11&" (score "&TEXT(Results!$F$11,"0.00")'
    f'&"). Under Ratio-to-best (scenario 11) the winner is Route "&$C${WI_SUM0 + 10}&" (score "&TEXT($D${WI_SUM0 + 10},"0.00")'
    f'&"). The winner "&IF($C${WI_SUM0 + 10}=Results!$C$11,"does not change","changes")&" between the two normalisation methods."',
    f'="Robustness: the verdict above reads — "&$B${WI_VERDICT_ROW}',
    f'="Bus capacity is the most influential non-weight assumption: at capacity 80 (scenario 8) the winner is Route "'
    f'&$C${WI_SUM0 + 7}&" with score "&TEXT($D${WI_SUM0 + 7},"0.00")&"; at capacity 40 (scenario 7) it is Route "'
    f'&$C${WI_SUM0 + 6}&". The base bus capacity is "&Assumptions!$B${AS["bus_capacity"]}&" passengers per trip."',
    "Constant cancellation (stated explicitly): under Min–Max a common scaling of residential density or passenger "
    "generation rate multiplies every route's population, passenger and fuel-per-passenger measures by the same "
    "constant, so the normalised efficiency and accessibility scores are unchanged — the constant cancels. Only the "
    "load-factor trapezoid in Passenger Demand has absolute anchors and can respond. Scenario 9 (generation rate −30%) "
    "is kept only to show this; density and generation rate are not presented as meaningful sensitivities of the ranking.",
    f'="Cost-weight sweep: over Operating Cost weights from 0% to 60% (other weights scaled proportionally), "'
    f'&IF(COUNTIF($M${WI_SWEEP0}:$M${WI_SWEEPN},"Yes")=0,"the feasible winner does not change from Route "&Results!$C$11'
    f'&".","the feasible winner first changes at "&TEXT($E${WI_TIP_ROW},"0%")&".")'
    f'&" The sweep is plotted on the Dashboard."',
    "How the engine works: each scenario row in the long table carries its own full chain — population → passengers → "
    "trips used → vehicle-km → fuel → fleet → driver/maintenance/fuel cost → load factor → scores → weighted total → "
    "rank → feasibility. A scenario never borrows a stale result from the base model. Non-overridden cells link to the "
    "Base row, which links to Criteria_Weights and Assumptions. The summary's Changed-vs-base column is measured "
    "against the Base scenario's winner. Static prose on this sheet was generated at build time from computed values "
    "and verified against the recalculated workbook; the formula-driven sentences recalculate live.",
]
for i, text in enumerate(interp):
    r = WI_INTERP0 + i
    ws_wi.merge_cells(start_row=r, start_column=1, end_row=r, end_column=13)
    c = ws_wi.cell(row=r, column=1, value=text)
    c.font = F_BODY
    c.alignment = AL_WRAP
    ws_wi.row_dimensions[r].height = 34 if len(str(text)) < 320 else 56

# store references used by other sheets/docs
WI = {
    "def0": f"What_If!$D${WI_DEF0}:$L${WI_DEFN}",
    "long0": WI_LONG0,
    "sum0": WI_SUM0,
    "sumn": WI_SUMN,
    "verdict": f"What_If!$B${WI_VERDICT_ROW}",
    "base_check": f"What_If!$A${WI_CHECK_ROW}",
    "tip": f"What_If!$E${WI_TIP_ROW}",
    "tip_phrase": f"What_If!$A${WI_TIP_PHRASE_ROW}",
    "sweep0": WI_SWEEP0,
    "sweepn": WI_SWEEPN,
    "scen_name": lambda i: f"What_If!$B${WI_DEF0 + i}",          # i = 0..10
    "sum_winner": lambda i: f"What_If!$C${WI_SUM0 + i}",
    "sum_wscore": lambda i: f"What_If!$D${WI_SUM0 + i}",
    "sum_runner": lambda i: f"What_If!$E${WI_SUM0 + i}",
    "sum_rscore": lambda i: f"What_If!$F${WI_SUM0 + i}",
    "sum_margin": lambda i: f"What_If!$G${WI_SUM0 + i}",
    "sum_changed": lambda i: f"What_If!$H${WI_SUM0 + i}",
}

# Criteria_Weights: how a weight change affects the result (live references now exist)
ws_cw.merge_cells(start_row=CW_HOW_ROW + 1, start_column=1, end_row=CW_HOW_ROW + 1, end_column=6)
c = ws_cw.cell(row=CW_HOW_ROW + 1, column=1,
               value=f'="Live check (from What_If): "&What_If!$A${WI_TIP_PHRASE_ROW}'
                     f'&" What_If also re-runs the model under 11 scenarios; its verdict is: "&{WI["verdict"]}')
c.font = F_BODY
c.alignment = AL_WRAP
ws_cw.row_dimensions[CW_HOW_ROW + 1].height = 44

# ==========================================================================
# SDG 12.2 EVALUATION
# ==========================================================================
set_widths(ws_sdg, [8, 38, 18, 15, 15, 15, 13, 12, 13, 25, 52])
title(ws_sdg, "SDG 12.2 Evaluation — Resource-Efficiency Indicators and Baselines",
      "Target 12.2: sustainable management and efficient use of natural resources. All baselines are model-based estimates, "
      "not observed performance.")
ws_sdg.merge_cells("A3:K3")
c = ws_sdg.cell(row=3, column=1,
                value="This sheet does not claim that the project achieves SDG 12.2. It compares modelled resource-efficiency "
                      "indicators against stated baselines, names the direction of improvement, and states the evidence "
                      "strength and real-world evidence a deployment would still need.")
c.font = F_BOLD
c.fill = FILL_AMBER
c.alignment = AL_WRAP
ws_sdg.row_dimensions[3].height = 28

# ---- 1. Baselines -------------------------------------------------------
section(ws_sdg, 4, "1. Baselines (model-based, not observed)", last_col=11)
base_rows = [
    ("(i) Existing-feeder baseline",
     "Median across the 91 existing MRT feeder routes in Data_Feeders, each run through the same fuel-efficiency, density, "
     "generation and cost assumptions (helper columns G–R; medians in Data_Feeders rows 106–111). Model-based estimate — "
     "not observed ridership or fuel use."),
    ("(ii) Do-nothing baseline",
     "No feeder service for the gap station: 0 vehicles, 0 fuel, 0 operating cost and 0 population served. Ratio indicators "
     "are undefined at zero service (0 ÷ 0). Kept as the counterfactual that leaves the first/last-mile gap unserved."),
    ("(iii) Next-best alternative",
     None),
    ("Recommended route", None),
]
for i, (label, text) in enumerate(base_rows):
    r = 5 + i
    ws_sdg.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws_sdg.merge_cells(start_row=r, start_column=3, end_row=r, end_column=11)
    for cc in range(1, 12):
        ws_sdg.cell(row=r, column=cc).border = BORDER
    style_cell(ws_sdg.cell(row=r, column=1, value=label), bold=True, wrap=True,
               align=Alignment(vertical="center", wrap_text=True))
    c = ws_sdg.cell(row=r, column=3)
    if text is None and label == "(iii) Next-best alternative":
        c.value = '="Runner-up in Results: Route "&Results!$C$12&" (weighted score "&TEXT(Results!$F$12,"0.00")&"). ' \
                  'Used as the next-best comparison baseline."'
    elif text is None:
        c.value = '="Results recommendation: Route "&Results!$C$11&" (weighted score "&TEXT(Results!$F$11,"0.00")&")."'
    else:
        c.value = text
    c.font = F_BODY
    c.alignment = AL_WRAP
    ws_sdg.row_dimensions[r].height = 30 if text is None else 34
note(ws_sdg, 9,
     "All baselines are model-based estimates. The existing-feeder median is a summary of modelled existing routes, not a "
     "measurement of any one route; the do-nothing baseline is a counterfactual; the next-best alternative is the "
     "runner-up from Results.", last_col=11, height=24)

# ---- 2. Indicator table ------------------------------------------------
INDICATORS = [
    dict(name="Fuel per passenger", unit="L / passenger", direction="Lower is better", key="fuel_pax",
         fmt="0.0000", dfmt="0.0000", pct="0.0%",
         how="Fuel L/day ÷ daily passengers (Derived_Metrics column P). Lower means less fuel per person carried."),
    dict(name="Vehicle-km per 1,000 people served", unit="km / 1,000 persons", direction="Lower is better", key="vkm_1000",
         fmt="0.0", dfmt="0.0", pct="0.0%",
         how="Vehicle-km/day ÷ population served × 1,000 (Derived_Metrics F ÷ M × 1,000)."),
    dict(name="Operating cost per passenger", unit="RM / passenger", direction="Lower is better", key="cost_pax",
         fmt="0.00", dfmt="0.00", pct="0.0%",
         how="Operating cost RM/day ÷ daily passengers (Derived_Metrics Q; information metric, not the cost criterion)."),
    dict(name="Population served per litre of fuel", unit="persons / L", direction="Higher is better", key="pop_l",
         fmt="0.0", dfmt="0.0", pct="0.0%",
         how="Population served ÷ fuel L/day (Derived_Metrics M ÷ G)."),
    dict(name="Passengers served per vehicle-km", unit="passengers / km", direction="Higher is better", key="pax_vkm",
         fmt="0.000", dfmt="0.000", pct="0.0%",
         how="Daily passengers ÷ vehicle-km/day (Derived_Metrics N ÷ F)."),
    dict(name="Coverage retained: population served per vehicle-km", unit="persons / km", direction="Higher is better",
         key="pop_vkm", fmt="0.00", dfmt="0.00", pct="0.0%",
         how="Population served ÷ vehicle-km/day (Derived_Metrics M ÷ F). Coverage retained while resources are consumed."),
]


def sdg_value_expr(key: str, dr: int) -> str:
    return {
        "fuel_pax": f"Derived_Metrics!P{dr}",
        "vkm_1000": f"Derived_Metrics!F{dr}/Derived_Metrics!M{dr}*1000",
        "cost_pax": f"Derived_Metrics!Q{dr}",
        "pop_l": f"Derived_Metrics!M{dr}/Derived_Metrics!G{dr}",
        "pax_vkm": f"Derived_Metrics!N{dr}/Derived_Metrics!F{dr}",
        "pop_vkm": f"Derived_Metrics!M{dr}/Derived_Metrics!F{dr}",
    }[key]


section(ws_sdg, 11, "2. Indicators — each route compared with the existing-feeder baseline", last_col=11)
SDG_H = 12
SDG0 = 13
header_row(ws_sdg, SDG_H, ["Route", "Indicator", "Unit", "Direction of improvement",
                           "Baseline value (existing-feeder median)", "Route value",
                           "Absolute change (route − baseline)", "% change", "Improvement?",
                           "Evidence strength", "Calculation / note"], height=44)
SDG_ROW = {}          # (route, key) -> row
r = SDG0
for key in ROUTE_KEYS:
    dr = DM_ROW[key]
    for ind in INDICATORS:
        sdg_row = r
        SDG_ROW[(key, ind["key"])] = sdg_row
        style_cell(ws_sdg.cell(row=r, column=1, value=f"=Inputs!$A${IN_ROW[key]}"), bold=True, fmt="0")
        style_cell(ws_sdg.cell(row=r, column=2, value=ind["name"]), bold=True, wrap=True)
        style_cell(ws_sdg.cell(row=r, column=3, value=ind["unit"]), wrap=True)
        style_cell(ws_sdg.cell(row=r, column=4, value=ind["direction"]), wrap=True)
        style_cell(ws_sdg.cell(row=r, column=5, value=f"={FEED_MED[ind['key']]}"), fmt=ind["fmt"])
        style_cell(ws_sdg.cell(row=r, column=6, value=f"={sdg_value_expr(ind['key'], dr)}"), fmt=ind["fmt"], bold=True)
        style_cell(ws_sdg.cell(row=r, column=7, value=f"=F{r}-E{r}"), fmt=ind["dfmt"])
        style_cell(ws_sdg.cell(row=r, column=8, value=f'=IF(E{r}=0,"—",G{r}/E{r})'), fmt=ind["pct"])
        style_cell(ws_sdg.cell(row=r, column=9,
                               value=f'=IF(ABS(G{r})<0.000000001,"No change",IF(D{r}="Lower is better",'
                                     f'IF(G{r}<0,"Improved","Worse"),IF(G{r}>0,"Improved","Worse")))'),
                   align=AL_CENTER, bold=True)
        style_cell(ws_sdg.cell(row=r, column=10, value="Weak — model-based estimate"), wrap=True)
        style_cell(ws_sdg.cell(row=r, column=11, value=ind["how"]), wrap=True)
        ws_sdg.row_dimensions[r].height = 28
        r += 1
SDGN = r - 1
ws_sdg.conditional_formatting.add(f"I{SDG0}:I{SDGN}",
                                  FormulaRule(formula=[f'I{SDG0}="Improved"'], fill=FILL_OK, font=F_OK))
ws_sdg.conditional_formatting.add(f"I{SDG0}:I{SDGN}",
                                  FormulaRule(formula=[f'I{SDG0}="Worse"'], fill=FILL_BAD, font=F_BAD))
ws_sdg.conditional_formatting.add(f"J{SDG0}:J{SDGN}",
                                  FormulaRule(formula=[f'J{SDG0}="Weak — model-based estimate"'], fill=FILL_AMBER))

# ---- 3. Next-best comparison -------------------------------------------
NB_SEC = SDGN + 2                     # 32
section(ws_sdg, NB_SEC, "3. Recommended route vs next-best alternative (the runner-up from Results)", last_col=11)
NB_H = NB_SEC + 1
# merged header: A:B Indicator, C Direction, D Next-best, E Recommended, F abs diff, G % diff, H Which better, I:J evidence
_nb_heads = [((1, 2), "Indicator"), ((3, 3), "Direction of improvement"), ((4, 4), "Next-best value"),
             ((5, 5), "Recommended value"), ((6, 6), "Absolute difference (recommended − next-best)"),
             ((7, 7), "% difference"), ((8, 8), "Which is better?"), ((9, 10), "Evidence strength")]
for (c0, c1), text in _nb_heads:
    for cc in range(c0, c1 + 1):
        cell = ws_sdg.cell(row=NB_H, column=cc)
        cell.fill = FILL_HEADER
        cell.border = BORDER
    ws_sdg.cell(row=NB_H, column=c0, value=text).font = F_HEADER
    ws_sdg.cell(row=NB_H, column=c0).alignment = AL_HEADER
    if c1 > c0:
        ws_sdg.merge_cells(start_row=NB_H, start_column=c0, end_row=NB_H, end_column=c1)
ws_sdg.row_dimensions[NB_H].height = 44
NB0 = NB_H + 1
for i, ind in enumerate(INDICATORS):
    r = NB0 + i
    for cc in range(1, 11):
        ws_sdg.cell(row=r, column=cc).border = BORDER
    ws_sdg.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws_sdg.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
    style_cell(ws_sdg.cell(row=r, column=1, value=ind["name"]), bold=True, wrap=True,
               align=Alignment(vertical="center", wrap_text=True))
    style_cell(ws_sdg.cell(row=r, column=3, value=ind["direction"]), wrap=True)
    style_cell(ws_sdg.cell(row=r, column=4,
                           value=f'=IF({RES["runner"]}="—","—",SUMPRODUCT(($A${SDG0}:$A${SDGN}={RES["runner"]})'
                                 f'*($B${SDG0}:$B${SDGN}=$A{r})*$F${SDG0}:$F${SDGN}))'), fmt=ind["fmt"])
    style_cell(ws_sdg.cell(row=r, column=5,
                           value=f'=IF({RES["rec_route"]}="No feasible route","—",SUMPRODUCT(($A${SDG0}:$A${SDGN}={RES["rec_route"]})'
                                 f'*($B${SDG0}:$B${SDGN}=$A{r})*$F${SDG0}:$F${SDGN}))'), fmt=ind["fmt"], bold=True)
    style_cell(ws_sdg.cell(row=r, column=6, value=f'=IF(OR(D{r}="—",E{r}="—"),"—",E{r}-D{r})'), fmt=ind["dfmt"])
    style_cell(ws_sdg.cell(row=r, column=7, value=f'=IF(OR(D{r}="—",E{r}="—",D{r}=0),"—",F{r}/D{r})'), fmt=ind["pct"])
    style_cell(ws_sdg.cell(row=r, column=8,
                           value=f'=IF(OR(D{r}="—",E{r}="—"),"—",IF(C{r}="Lower is better",'
                                 f'IF(F{r}<0,"Recommended better",IF(F{r}>0,"Next-best better","Equal")),'
                                 f'IF(F{r}>0,"Recommended better",IF(F{r}<0,"Next-best better","Equal"))))'),
               align=AL_CENTER, bold=True)
    style_cell(ws_sdg.cell(row=r, column=9, value="Weak — model-based estimate"), wrap=True)
    ws_sdg.row_dimensions[r].height = 30
NBN = NB0 + len(INDICATORS) - 1
ws_sdg.conditional_formatting.add(f"H{NB0}:H{NBN}",
                                  FormulaRule(formula=[f'H{NB0}="Recommended better"'], fill=FILL_OK, font=F_OK))
ws_sdg.conditional_formatting.add(f"H{NB0}:H{NBN}",
                                  FormulaRule(formula=[f'H{NB0}="Next-best better"'], fill=FILL_BAD, font=F_BAD))

# ---- 4. Do-nothing baseline --------------------------------------------
DN_SEC = NBN + 2
section(ws_sdg, DN_SEC, "4. Do-nothing baseline — zero service at the gap station", last_col=11)
DN_H = DN_SEC + 1
header_row(ws_sdg, DN_H, ["Route", "Population served", "Daily passengers", "Fuel (L/day)", "Operating cost (RM/day)",
                          "Coverage gained vs do-nothing (persons)", "Fuel added vs do-nothing (L)"], height=40)
for cc in (8, 9, 10):
    cell = ws_sdg.cell(row=DN_H, column=cc)
    cell.fill = FILL_HEADER
    cell.border = BORDER
ws_sdg.cell(row=DN_H, column=8, value="Ratio indicators at zero service").font = F_HEADER
ws_sdg.cell(row=DN_H, column=8).alignment = AL_HEADER
ws_sdg.merge_cells(start_row=DN_H, start_column=8, end_row=DN_H, end_column=10)
DN0 = DN_H + 1
for i, key in enumerate(ROUTE_KEYS):
    r = DN0 + i
    dr = DM_ROW[key]
    style_cell(ws_sdg.cell(row=r, column=1, value=f"=Inputs!$A${IN_ROW[key]}"), bold=True, fmt="0")
    style_cell(ws_sdg.cell(row=r, column=2, value=f"=Derived_Metrics!M{dr}"), fmt="#,##0")
    style_cell(ws_sdg.cell(row=r, column=3, value=f"=Derived_Metrics!N{dr}"), fmt="#,##0")
    style_cell(ws_sdg.cell(row=r, column=4, value=f"=Derived_Metrics!G{dr}"), fmt="0.00")
    style_cell(ws_sdg.cell(row=r, column=5, value=f"=Derived_Metrics!L{dr}"), fmt="0.00")
    style_cell(ws_sdg.cell(row=r, column=6, value=f"=B{r}-0"), fmt="#,##0")
    style_cell(ws_sdg.cell(row=r, column=7, value=f"=D{r}-0"), fmt="0.00")
    style_cell(ws_sdg.cell(row=r, column=8, value="Undefined (0 ÷ 0)"), wrap=True,
               align=Alignment(horizontal="left", indent=1, wrap_text=True))
    ws_sdg.merge_cells(start_row=r, start_column=8, end_row=r, end_column=10)
note(ws_sdg, DN0 + 3,
     "The do-nothing baseline is a counterfactual, not a free option: it leaves the first/last-mile gap unserved (0 population "
     "served, 0 passengers). Because every ratio indicator divides by passengers, fuel or vehicle-km, the ratios are "
     "undefined at zero service; the table therefore shows the absolute coverage gained and fuel added by each route.", last_col=11, height=28)

# ---- 5. Chart data: ratio to baseline ----------------------------------
CH_SEC = DN0 + 5
section(ws_sdg, CH_SEC, "5. Chart data — indicator relative to the existing-feeder median (1.00 = median)", last_col=11)
CH_H = CH_SEC + 1
_ch_heads = [((1, 2), "Indicator"), ((3, 3), "Existing-feeder baseline"), ((4, 4), "Route A"), ((5, 5), "Route B"),
             ((6, 6), "Route C"), ((7, 7), "Short label (chart axis)")]
for (c0, c1), text in _ch_heads:
    for cc in range(c0, c1 + 1):
        cell = ws_sdg.cell(row=CH_H, column=cc)
        cell.fill = FILL_HEADER
        cell.border = BORDER
    ws_sdg.cell(row=CH_H, column=c0, value=text).font = F_HEADER
    ws_sdg.cell(row=CH_H, column=c0).alignment = AL_HEADER
    if c1 > c0:
        ws_sdg.merge_cells(start_row=CH_H, start_column=c0, end_row=CH_H, end_column=c1)
ws_sdg.row_dimensions[CH_H].height = 30
CH0 = CH_H + 1
SHORT_LABELS = ["Fuel / passenger", "Veh-km / 1k people", "Cost / passenger", "People per litre",
                "Pax per veh-km", "Coverage / veh-km"]
for i, ind in enumerate(INDICATORS):
    r = CH0 + i
    ws_sdg.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    style_cell(ws_sdg.cell(row=r, column=1, value=ind["name"]), wrap=True,
               align=Alignment(vertical="center", wrap_text=True))
    style_cell(ws_sdg.cell(row=r, column=3, value=1), fmt="0.00")
    for j, key in enumerate(ROUTE_KEYS):
        sr = SDG_ROW[(key, ind["key"])]
        style_cell(ws_sdg.cell(row=r, column=4 + j, value=f'=IF($E${sr}=0,"",$F${sr}/$E${sr})'), fmt="0.00")
    style_cell(ws_sdg.cell(row=r, column=7, value=SHORT_LABELS[i]), wrap=True)
CHN = CH0 + len(INDICATORS) - 1
note(ws_sdg, CHN + 1,
     "Chart data for the Dashboard bar chart. A value of 1.00 equals the existing-feeder median; values below 1 are lower than "
     "the median and values above 1 are higher. Direction differs by indicator — check the Direction column in table 2 before "
     "interpreting a bar as better or worse.", last_col=11, height=26)

# ---- 6. Text blocks ----------------------------------------------------
TXT0 = CHN + 4
ws_sdg.cell(row=TXT0, column=1, value="6. Trade-offs (live numbers from the model)").font = F_BOLD_NAVY
ws_sdg.merge_cells(start_row=TXT0, start_column=1, end_row=TXT0, end_column=11)
ws_sdg.merge_cells(start_row=TXT0 + 1, start_column=1, end_row=TXT0 + 1, end_column=11)
tradeoff_formula = (
    '="Trade-offs: the recommended Route "&Results!$C$11&" serves "'
    '&TEXT(INDEX(Derived_Metrics!$M$5:$M$7,MATCH(Results!$C$11,Derived_Metrics!$A$5:$A$7,0)),"#,##0")'
    '&" people with "&TEXT(INDEX(Derived_Metrics!$N$5:$N$7,MATCH(Results!$C$11,Derived_Metrics!$A$5:$A$7,0)),"#,##0")'
    '&" modelled passengers/day at RM "&TEXT(INDEX(Derived_Metrics!$L$5:$L$7,MATCH(Results!$C$11,Derived_Metrics!$A$5:$A$7,0)),"0.00")'
    '&"/day (load factor "&TEXT(INDEX(Derived_Metrics!$O$5:$O$7,MATCH(Results!$C$11,Derived_Metrics!$A$5:$A$7,0)),"0.000")&"). "'
    '&"The route serving the most people is Route "&INDEX(Derived_Metrics!$A$5:$A$7,MATCH(MAX(Derived_Metrics!$M$5:$M$7),Derived_Metrics!$M$5:$M$7,0))'
    '&" ("&TEXT(MAX(Derived_Metrics!$M$5:$M$7),"#,##0")&" people), with load factor "'
    '&TEXT(INDEX(Derived_Metrics!$O$5:$O$7,MATCH(MAX(Derived_Metrics!$M$5:$M$7),Derived_Metrics!$M$5:$M$7,0)),"0.00")'
    '&" and operating cost RM "&TEXT(INDEX(Derived_Metrics!$L$5:$L$7,MATCH(MAX(Derived_Metrics!$M$5:$M$7),Derived_Metrics!$M$5:$M$7,0)),"0.00")'
    '&"/day. The largest-coverage route carries the most people but exceeds the load-factor constraint and has the highest '
    'operating cost, while the recommended route serves fewer people at lower cost. Coverage and demand are therefore in tension '
    'with operating cost and with the load-factor constraint."'
)
c = ws_sdg.cell(row=TXT0 + 1, column=1, value=tradeoff_formula)
c.font = F_BODY
c.alignment = AL_WRAP
ws_sdg.row_dimensions[TXT0 + 1].height = 56

TXT_LIM = TXT0 + 3
ws_sdg.cell(row=TXT_LIM, column=1, value="7. Limitations and assumptions").font = F_BOLD_NAVY
ws_sdg.merge_cells(start_row=TXT_LIM, start_column=1, end_row=TXT_LIM, end_column=11)
limitations = [
    "Evidence strength is Weak across the indicator table: passenger counts are assumption-driven (stops × catchment area × "
    "density × generation rate) and fuel use is vehicle-km ÷ a single fleet-efficiency benchmark. Efficiency differences are "
    "model-based estimates, not measurements of actual routes.",
    "The existing-feeder baseline applies the same assumptions to 91 existing routes; its median is a modelled comparison "
    "point, not observed ridership or fuel consumption. The next-best alternative and the recommended route are both modelled "
    "on synthetic route characteristics anchored to two observed feeder profiles (T808, T811).",
    "Costs exclude vehicle capital or lease cost; driver cost is a flat RM/vehicle-day rate for every route; no congestion, "
    "dwell time, terrain or fare revenue is modelled. The 2026 diesel price is a national weekly mean, not a route contract price.",
    "District-level demographic data cannot be mapped to the station catchment; no sub-district age or income data was "
    "available, so accessibility uses population served and stop density only. Catchment is a 400 m circle per stop, which "
    "ignores walking barriers and overlapping catchments.",
]
for i, text in enumerate(limitations):
    note(ws_sdg, TXT_LIM + 1 + i, "• " + text, last_col=11, height=32)

TXT_EV = TXT_LIM + 6
ws_sdg.cell(row=TXT_EV, column=1, value="8. What real-world evidence a deployment would need").font = F_BOLD_NAVY
ws_sdg.merge_cells(start_row=TXT_EV, start_column=1, end_row=TXT_EV, end_column=11)
evidence = [
    "Automatic passenger counters (APC) per trip and stop, or validated boarding/alighting counts, to replace assumed passenger "
    "generation and to measure the actual load factor.",
    "GPS / vehicle telematics and fuel or energy logs to measure vehicle-km, fuel consumption and fuel efficiency per route "
    "instead of applying a fleet benchmark.",
    "Household or travel surveys, or mobile-network/land-use data, to validate catchment boundaries, population served and "
    "willingness to use a feeder to the MRT station.",
    "Observed operating cost data (driver, maintenance, vehicle lease/capital) and fare revenue; before-and-after monitoring "
    "with a control corridor to check whether the feeder changes mode share or total vehicle-km.",
]
for i, text in enumerate(evidence):
    note(ws_sdg, TXT_EV + 1 + i, "• " + text, last_col=11, height=30)

TXT_ST = TXT_EV + 6
ws_sdg.merge_cells(start_row=TXT_ST, start_column=1, end_row=TXT_ST, end_column=11)
c = ws_sdg.cell(row=TXT_ST, column=1,
                value="SDG 12.2 statement: this model does not demonstrate attainment of SDG 12.2. It estimates relative "
                      "resource efficiency under stated assumptions and identifies which indicators would need measured "
                      "operational data before any real-world SDG 12.2 contribution could be claimed.")
c.font = F_BOLD
c.fill = FILL_AMBER
c.alignment = AL_WRAP
ws_sdg.row_dimensions[TXT_ST].height = 32

# Convenience refs for docs / dashboard
SDG = {
    "h0": SDG0,
    "n": SDGN,
    "row": lambda key, ind: SDG_ROW[(key, ind)],
    "chart0": CH0,
    "chartn": CHN,
    "next0": NB0,
    "nextn": NBN,
    "do0": DN0,
}

# ==========================================================================
# COURSE TEMPLATE SHEETS
# ==========================================================================
TEMPLATE_PATH = ROOT / "2_ProjectRequirements" / "Excel_Template" / "1_Excel_SDG_Template.xlsx"
DEMO_HEADERS = ["Zone", "Population", "Peak_Hour_Passengers", "Median_Age", "Schools",
                "Health_Facilities", "Passenger_Demand_Index"]
DEMO_FALLBACK = [
    ("Taman Universiti", 18000, 7200, 28, 12, 6, 51.4),
    ("Skudai", 25000, 9800, 30, 15, 8, 70),
    ("Larkin", 22000, 8600, 27, 10, 12, 61.4),
    ("Tampoi", 20000, 7900, 29, 11, 9, 56.4),
    ("Tebrau", 30000, 12000, 32, 18, 10, 85.7),
    ("Pasir Gudang", 35000, 14000, 31, 20, 15, 100),
    ("Permas Jaya", 21000, 8300, 34, 12, 7, 59.3),
    ("Kempas", 17000, 6800, 26, 9, 6, 48.6),
    ("Bukit Indah", 24000, 9500, 33, 13, 8, 67.9),
    ("Johor Jaya", 26000, 10200, 30, 14, 9, 72.9),
    ("Bandar Baru UDA", 19000, 7500, 35, 11, 6, 53.6),
    ("Iskandar Puteri", 28000, 11200, 29, 16, 10, 80),
]
demo_rows = [list(x) for x in DEMO_FALLBACK]
template_headers = None
route_template_headers = None
if TEMPLATE_PATH.exists():
    try:
        from openpyxl import load_workbook as _load_wb
        _tpl = _load_wb(TEMPLATE_PATH, data_only=True, read_only=True)
        _ws_demo = _tpl["Demographic_Data"]
        template_headers = [c.value for c in next(_ws_demo.iter_rows(min_row=1, max_row=1, max_col=7))]
        demo_rows = [[c.value for c in row] for row in _ws_demo.iter_rows(min_row=2, max_row=13, max_col=7)]
        _ws_ra = _tpl["Route_Alternatives"]
        route_template_headers = [c.value for c in next(_ws_ra.iter_rows(min_row=1, max_row=1, max_col=9))]
        _tpl.close()
    except Exception as exc:  # pragma: no cover - template read is best effort
        print(f"WARNING: could not read template ({exc}); using built-in template values.")

# ---- Demographic_Data ---------------------------------------------------
set_widths(ws_demo, [22, 12, 22, 12, 10, 16, 24, 4, 24, 24, 18, 18, 12])
title(ws_demo, "Demographic_Data — Course Template Zones (illustrative, not the study area)",
      "Template sheet retained for method reference. These are the course template's 12 Johor zones, verbatim.")
ws_demo.merge_cells("A3:G3")
c = ws_demo.cell(row=3, column=1,
                 value="COURSE-SUPPLIED ILLUSTRATIVE DATA — NOT THE STUDY AREA. Copied verbatim from the course template's "
                       "Demographic_Data sheet and shown for method reference only. The real Petaling district data used "
                       "by this project is on Data_Population.")
c.font = F_BOLD
c.fill = FILL_AMBER
c.alignment = AL_WRAP
ws_demo.row_dimensions[3].height = 32
header_row(ws_demo, 5, DEMO_HEADERS, height=32)
for i, row in enumerate(demo_rows):
    r = 6 + i
    zone, pop, pax, age, schools, health, tpl_g = row[:7]
    style_cell(ws_demo.cell(row=r, column=1, value=zone))
    style_cell(ws_demo.cell(row=r, column=2, value=pop), fmt="#,##0")
    style_cell(ws_demo.cell(row=r, column=3, value=pax), fmt="#,##0")
    style_cell(ws_demo.cell(row=r, column=4, value=age), fmt="0")
    style_cell(ws_demo.cell(row=r, column=5, value=schools), fmt="0")
    style_cell(ws_demo.cell(row=r, column=6, value=health), fmt="0")
    style_cell(ws_demo.cell(row=r, column=7, value=f"=C{r}/MAX($C$6:$C$17)*100"), fmt="0.0", bold=True)
    # verify the formula reproduces template column G at 1 d.p.
    computed = round(pax / max(x[2] for x in demo_rows) * 100, 1)
    assert abs(computed - round(float(tpl_g), 1)) < 1e-9, f"Template G mismatch for {zone}: {computed} vs {tpl_g}"
note(ws_demo, 19,
     "Passenger_Demand_Index is a live formula: Peak_Hour_Passengers ÷ MAX(Peak_Hour_Passengers) × 100. It reproduces the "
     "template's column G (51.4, 70.0, 100.0, …). Column G values match the template at 1 decimal place (builder check; "
     "verification block below). Not used in the OPTIMA model — the study area is Kwasa Damansara, Petaling.", last_col=7, height=32)

# template verification block
VER_H = 23
ws_demo.cell(row=VER_H - 2, column=1, value="Template verification (read-only reference)").font = F_BOLD_NAVY
header_row(ws_demo, VER_H, ["Zone", "Template column G (as supplied)", "This sheet, rounded to 1 d.p.",
                            "Difference"], height=30)
for i, row in enumerate(demo_rows):
    r = VER_H + 1 + i
    zone = row[0]
    tpl_g = float(row[6])
    style_cell(ws_demo.cell(row=r, column=1, value=zone))
    style_cell(ws_demo.cell(row=r, column=2, value=tpl_g), fmt="0.0")
    style_cell(ws_demo.cell(row=r, column=3, value=f"=ROUND(G{6 + i},1)"), fmt="0.0")
    style_cell(ws_demo.cell(row=r, column=4, value=f"=ROUND(C{r}-B{r},6)"), fmt="0.0")
VER_N = VER_H + len(demo_rows)
style_cell(ws_demo.cell(row=VER_N + 1, column=1, value="Zones matching at 1 d.p."), bold=True)
style_cell(ws_demo.cell(row=VER_N + 1, column=2, value=f"=COUNTIF(D{VER_H + 1}:D{VER_N},0)"), fmt="0", bold=True)
style_cell(ws_demo.cell(row=VER_N + 2, column=1, value="Sum of absolute differences (should be 0.0)"), bold=True)
style_cell(ws_demo.cell(row=VER_N + 2, column=2, value=f"=SUMPRODUCT(ABS(D{VER_H + 1}:D{VER_N}))"), fmt="0.0", bold=True)

# ---- Route_Alternatives -------------------------------------------------
set_widths(ws_ra, [9, 12, 11, 17, 21, 16, 18, 19, 21])
title(ws_ra, "Route_Alternatives — Template Headers Filled by Formula",
      "Template column headers and order kept exactly; every value is a live formula from Derived_Metrics.")
RA_HEADERS = ["Route", "Distance_km", "Bus_Stops", "Population_Served", "Estimated_Daily_Passengers",
              "Daily_Fuel_Liters", "Operating_Cost_RM", "Fuel_per_Passenger_L", "Cost_per_Passenger_RM"]
if route_template_headers and route_template_headers[:9] == RA_HEADERS:
    RA_HEADERS_USE = route_template_headers[:9]
else:
    RA_HEADERS_USE = RA_HEADERS
header_row(ws_ra, 4, RA_HEADERS_USE, height=36)
ra_map = [
    ("A", 5), ("B", 6), ("C", 7),
]
for i, key in enumerate(ROUTE_KEYS):
    r = 5 + i
    dr = DM_ROW[key]
    style_cell(ws_ra.cell(row=r, column=1, value=f"=Derived_Metrics!A{dr}"), bold=True, fmt="0")
    style_cell(ws_ra.cell(row=r, column=2, value=f"=Derived_Metrics!B{dr}"), fmt="0.0")
    style_cell(ws_ra.cell(row=r, column=3, value=f"=Derived_Metrics!C{dr}"), fmt="0")
    style_cell(ws_ra.cell(row=r, column=4, value=f"=Derived_Metrics!M{dr}"), fmt="#,##0")
    style_cell(ws_ra.cell(row=r, column=5, value=f"=Derived_Metrics!N{dr}"), fmt="#,##0")
    style_cell(ws_ra.cell(row=r, column=6, value=f"=Derived_Metrics!G{dr}"), fmt="0.00")
    style_cell(ws_ra.cell(row=r, column=7, value=f"=Derived_Metrics!L{dr}"), fmt="0.00")
    style_cell(ws_ra.cell(row=r, column=8, value=f"=Derived_Metrics!P{dr}"), fmt="0.0000")
    style_cell(ws_ra.cell(row=r, column=9, value=f"=Derived_Metrics!Q{dr}"), fmt="0.00")
note(ws_ra, 9,
     "Template adherence: the column headers above are exactly the course template's Route_Alternatives headers in the same "
     "order. Values are the Kwasa Damansara study values calculated by formula from Derived_Metrics — not the template's "
     "illustrative Johor placeholder numbers.", last_col=9, height=30)
note(ws_ra, 11,
     "Definitions: Population_Served = stops × catchment area × density; Estimated_Daily_Passengers = population served × "
     "generation rate; Daily_Fuel_Liters = vehicle-km ÷ fuel efficiency; Operating_Cost_RM = fuel + driver + maintenance; "
     "Fuel_per_Passenger_L = fuel ÷ passengers; Cost_per_Passenger_RM = operating cost ÷ passengers.", last_col=9, height=30)

# ==========================================================================
# OVERVIEW
# ==========================================================================
def ov_section(ws, r, text):
    section(ws, r, text, last_col=2)
    ws.cell(row=r, column=1).border = BORDER
    ws.cell(row=r, column=2).border = BORDER
    ws.row_dimensions[r].height = 20
    return r + 1


def ov_paragraph(ws, r, value, *, height=None, font=None, fill=None):
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    c = ws.cell(row=r, column=1, value=value)
    c.font = font or F_BODY
    c.alignment = AL_WRAP
    if fill is not None:
        c.fill = fill
    if height is None:
        height = max(18, 14 * (1 + len(str(value)) // 130))
    ws.row_dimensions[r].height = height
    return r + 1


def ov_kv(ws, r, left, right, *, right_font=None, fill=None):
    c1 = ws.cell(row=r, column=1, value=left)
    c1.font = F_BOLD
    c1.border = BORDER
    c1.alignment = AL_WRAP
    c2 = ws.cell(row=r, column=2, value=right)
    c2.font = right_font or F_BODY
    c2.border = BORDER
    c2.alignment = AL_WRAP
    if fill is not None:
        c1.fill = fill
        c2.fill = fill
    ws.row_dimensions[r].height = max(18, 14 * (1 + len(str(right)) // 125))
    return r + 1


set_widths(ws_over, [30, 118])
title(ws_over, "OPTIMA — Public Transport Route Decision Support System",
      "Excel Decision Model · Kwasa Damansara feeder-route study · BIT30303 Decision Support System · rubric-aligned rebuild")
ws_over.sheet_view.showGridLines = False
r = 4
r = ov_section(ws_over, r, "Purpose")
r = ov_paragraph(ws_over, r,
    "OPTIMA compares three proposed feeder-bus route alternatives (A short, B long, C balanced) that would connect the "
    "Kwasa Damansara MRT interchange (KG04 / PY01) to surrounding residential areas in Petaling district, Selangor. "
    "The workbook is a Weighted Sum Model (WSM): each criterion is scored 0–100, weighted, summed, ranked, tested against "
    "constraints, and compared with baselines. It also contains the data preparation, the derivation of every number, a "
    "scenario engine, and an SDG 12.2 resource-efficiency evaluation. Intended users: city/transport planners "
    "(the planner controls and Dashboard), and the course assessor (every formula is visible and traceable to blue inputs).")
r = ov_section(ws_over, r, "Model revision note — the recommendation changed")
rev = ws_over.cell(row=r, column=1,
                   value='="MODEL REVISION — the earlier draft of this workbook recommended Route B (score 80.00). It did not '
                         'model load factor or bus capacity, assumed one vehicle per route, and scored Passenger Demand and '
                         'Accessibility from the same stops × constant formula. With those issues corrected (load-factor '
                         'trapezoid, composite accessibility, fleet sizing, feasibility constraints), the recommended route is '
                         'now Route "&Results!$C$11&" with a weighted score of "&TEXT(Results!$F$11,"0.00")&". At the base '
                         'capacity, Route B has a load factor of "&TEXT(Derived_Metrics!O6,"0.00")&" against a maximum of '
                         '"&TEXT(Assumptions!$B$26,"0.00")&" and is "&IF(Constraints!$L$13="Yes","feasible","infeasible")&". '
                         'The earlier recommendation does not survive the corrected model."')
ws_over.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
rev.font = F_BOLD
rev.fill = FILL_AMBER
rev.alignment = AL_WRAP
ws_over.row_dimensions[r].height = 64
r += 2
r = ov_section(ws_over, r, "Method summary")
r = ov_paragraph(ws_over, r,
    "1. Data preparation (Data_* sheets): station gap screen, existing-feeder benchmark, 2026 diesel price by AVERAGEIFS, "
    "Petaling population and age profile, and MRT line ridership with a plausibility check.\n"
    "2. Route characteristics (Inputs, synthetic designs) combine with stated parameters (Assumptions) to derive "
    "vehicle-km, fuel, fleet size, costs, population served, passengers and load factor (Derived_Metrics).\n"
    "3. Scores (Scores): Resource Efficiency = normalised fuel per passenger (lower is better); Passenger Demand = "
    "trapezoid score on load factor (low and high occupancy penalised); Accessibility = composite of population served "
    "and stop density (blue sub-weights); Operating Cost = normalised total RM/day (lower is better). Min-Max or "
    "Ratio-to-best can be selected on Assumptions.\n"
    "4. Constraints (Constraints): load factor ≤ max, trips/day ≥ min, population served ≥ min; a route is feasible only "
    "if all three pass.\n"
    "5. Results: weighted total = Σ (weight × score); rank by COUNTIF; RECOMMENDED goes to the highest-ranked feasible "
    "route; if none is feasible the sheet shows 'No feasible route'.\n"
    "6. What_If: eleven full-chain scenarios (weights, fuel price, capacity, generation rate, auto-scaling, normalisation "
    "method), a cost-weight sweep 0–60% and a robustness verdict. SDG_12_2 compares six indicators with three baselines.")
r = ov_section(ws_over, r, "Planner controls (live values — the dropdowns are on Assumptions)")
r = ov_kv(ws_over, r, "Normalisation method", "=Assumptions!$B$18", fill=FILL_HIGHLIGHT)
r = ov_kv(ws_over, r, "Auto-scale trips", "=Assumptions!$B$17", fill=FILL_HIGHLIGHT)
r = ov_kv(ws_over, r, "Bus capacity (passengers/trip)", "=Assumptions!$B$15", fill=FILL_HIGHLIGHT)
r = ov_kv(ws_over, r, "Diesel price, 2026 mean (RM/L)", "=Assumptions!$B$7", fill=FILL_HIGHLIGHT)
r = ov_kv(ws_over, r, "Weights total check", "=Criteria_Weights!$E$8", fill=FILL_HIGHLIGHT)
r = ov_paragraph(ws_over, r,
    "The two planner dropdowns (Normalisation method and Auto-scale trips) are data-validated blue cells on Assumptions "
    "(rows " + str(AS["auto_scale"]) + " and " + str(AS["norm_method"]) + "). The values shown here are live links. "
    "Weights are blue, validated cells on Criteria_Weights (0–1 each); the check cell turns red if they do not total 100%.",
    font=F_NOTE, height=30)
r += 1
r = ov_section(ws_over, r, "How to use")
r = ov_paragraph(ws_over, r,
    "• Edit cells shown in BLUE font only (Inputs, Assumptions, Criteria_Weights, What_If scenario overrides).\n"
    "• BLACK cells are formulas — overwriting them breaks the model.\n"
    "• Changing any input recalculates Derived_Metrics → Scores → Constraints → Results → What_If → SDG_12_2 → Dashboard "
    "automatically when the file recalculates (Excel recalculates on open; press F9 if needed).\n"
    "• Always read the What_If robustness verdict and the SDG_12_2 evidence-strength column before quoting the recommendation.")
r += 1
r = ov_section(ws_over, r, "Simon model mapping (decision-making phases)")
header_row(ws_over, r, ["Simon phase", "What this workbook does in that phase (sheets / cells)"], height=22)
r += 1
simon = [
    ("Intelligence",
     "Data preparation and problem diagnosis: 147 rail stations screened, 13 flagged as first/last-mile gaps, Kwasa "
     "Damansara nearest bus stop 590 m (Data_Gap checks rows 11–16); 91 existing feeder routes benchmarked (Data_Feeders); "
     "492 weekly diesel prices with 2026 mean by AVERAGEIFS (Data_Fuel!G4); Petaling population 2020–2026 and 2026 age "
     "profile (Data_Population); MRT line annual ridership and the feeder-share plausibility check (Data_Ridership). "
     "Study context on Inputs!A5:B8."),
    ("Design",
     "Alternatives and model design: synthetic A/B/C route profiles with their design basis (Inputs rows 12–14); "
     "criteria, weights, scoring direction and justification (Criteria_Weights); every assumption typed and sourced "
     "(Assumptions); formula chain (Derived_Metrics); scoring rules — min–max/ratio-to-best, LF trapezoid and "
     "accessibility composite (Scores); constraints and feasibility (Constraints); scenario definitions (What_If rows 7–17)."),
    ("Choice",
     "Scores, feasibility, ranking and recommendation: weighted totals, rank and feasible-aware recommendation "
     "(Results!A5:J8, B11:E15); constraints pass/fail (Constraints!L12:L14); eleven-scenario robustness and cost-weight "
     "tipping point (What_If!C57:H67, E87, A88); recommendation card (Dashboard!A4:E9)."),
    ("Implementation",
     "Planner use and monitoring: one-page dashboard with charts (Dashboard); resource-efficiency indicators vs three "
     "baselines, evidence strength and real-world evidence needed (SDG_12_2); reusable mock-up screens "
     "(screens/Screen_1_Dashboard.png, Screen_2_Results.png, Screen_3_SDG_12_2.png); controls on Assumptions."),
]
for phase, text in simon:
    r = ov_kv(ws_over, r, phase, text)
r += 1
r = ov_section(ws_over, r, "Rubric map — prototype development (40 marks)")
header_row(ws_over, r, ["Rubric item", "Where evidenced in this workbook"], height=22)
r += 1
rubric = [
    ("Interface mock-ups and usability (8 marks)",
     "Dashboard (one-page DSS screen: recommendation card, controls, weights, ranking, four charts); Overview planner "
     "controls block; data-validated dropdowns on Assumptions and What_If; blue-input/black-formula convention; exported "
     "screens in screens/ (Screen_1_Dashboard.png, Screen_2_Results.png, Screen_3_SDG_12_2.png)."),
    ("Decision model — spreadsheet formulas work (6 marks)",
     "Derived_Metrics (every cell a live formula), Scores, Constraints, Results, What_If long-format engine (33 rows × full "
     "chain), Data_Feeders helper columns, Data_Fuel AVERAGEIFS. No result is hard-coded; all trace to blue inputs. "
     "Verification: rebuilt independently in Python and compared cell-by-cell after LibreOffice recalculation."),
    ("Weights and scoring (6 marks)",
     "Criteria_Weights (template Criterion | Weight pair at A3:B7, direction, measure, justification, 'why these weights', "
     "live weight-change paragraph); Scores (two selectable normalisation methods, direction-aware, LF trapezoid, "
     "accessibility composite sub-weights, identical-column check); Assumptions (all blue parameters and thresholds)."),
    ("Comparison and interpretation of alternatives (10 marks)",
     "Results (weighted contributions, totals, rank, feasibility, recommendation); What_If (scenario summary, margins, "
     "robustness verdict, formula-driven interpretation); SDG_12_2 (indicator table, recommended vs next-best table, "
     "trade-offs text); Dashboard ranking table and charts; REASONS.md and REPORT_NOTES.md for report wording."),
    ("SDG 12.2 evaluation and resource-efficiency indicators (6 marks)",
     "SDG_12_2: three baselines (91-feeder median via Data_Feeders helper columns; do-nothing; next-best), six indicators "
     "with baseline, route value, absolute and % change, direction, Improvement? flag, evidence strength; trade-offs, "
     "limitations, evidence needed; explicit statement that the model does not demonstrate attainment of SDG 12.2."),
    ("Scenario / what-if analysis and recommendation (4 marks)",
     "What_If: 11 scenarios with their own full calculation chain, summary table, robustness verdict cell, cost-weight "
     "sweep 0–60% with tipping point by formula, interpretation; Results feasible-aware recommendation; Dashboard "
     "robustness card; Chart 3 on Dashboard plots the sweep."),
]
for item, text in rubric:
    r = ov_kv(ws_over, r, item, text)
r += 1
r = ov_section(ws_over, r, "Sheet guide")
header_row(ws_over, r, ["Sheet", "What it contains"], height=22)
r += 1
guide = [
    ("Overview", "This page: purpose, model revision note, method summary, planner controls, Simon-model map, rubric map, "
                 "sheet guide, study-area switch, provenance, legend."),
    ("Dashboard", "One-page DSS screen: recommendation card, planner controls, robustness card, weights table, ranking "
                  "table, key figures, four charts."),
    ("Inputs", "Study context and the three synthetic route alternatives (distance, stops, benchmark trips, design basis)."),
    ("Assumptions", "Every parameter: value, unit, type (Collected data / Published benchmark / Documented assumption / "
                    "Derived / Synthetic), source; dropdowns for normalisation method and auto-scale trips."),
    ("Derived_Metrics", "Vehicle-km, fuel, fuel cost, fleet size, driver/maintenance/operating cost, population served, "
                        "daily passengers, load factor, fuel and cost per passenger, stop density."),
    ("Criteria_Weights", "Course-template Criterion | Weight pair at A3:B7; scoring direction, measure, justification; "
                         "weights total check; why these weights; how a weight change affects the result."),
    ("Scores", "Normalised criterion scores 0–100 (Min-Max or Ratio-to-best), load-factor trapezoid, accessibility "
               "composite, raw measures, identical-column check, min–max exaggeration note."),
    ("Constraints", "Three constraints with pass/fail per route, constraints passed count, feasibility, reasons failed."),
    ("Results", "Weighted contributions, total score, rank, feasibility, feasible-aware recommendation, runner-up and "
                "margin; model revision note."),
    ("What_If", "Scenario definitions (blue overrides), long-format scenario engine (33 rows, full chain), scenario "
                "summary, robustness verdict, cost-weight sweep and tipping point, formula-driven interpretation."),
    ("SDG_12_2", "Baselines (existing-feeder median, do-nothing, next-best), six indicators with changes and direction, "
                 "next-best comparison, do-nothing table, chart data, trade-offs, limitations, evidence needed, SDG statement."),
    ("Demographic_Data", "Course template's 12 Johor zones verbatim (illustrative, not the study area), with "
                         "Passenger_Demand_Index formula and template verification block."),
    ("Route_Alternatives", "Course template's column headers in its order, filled by formula from Derived_Metrics for A/B/C."),
    ("Data_Gap", "station_gap.csv (147 stations); COUNTIF gap count (13); Kwasa Damansara checks (590 m, flagged)."),
    ("Data_Feeders", "feeder_benchmark.csv (91 routes) plus helper columns modelling each existing route for the SDG "
                     "baseline; median block."),
    ("Data_Fuel", "fuel_price_levels.csv (492 weekly dates); Year helper; 2026 mean by AVERAGEIFS (≈4.477, n=51)."),
    ("Data_Population", "Petaling 2020–2026 population with growth %; 2026 district age profile and shares of 0–14 / 65+."),
    ("Data_Ridership", "Annual mean daily ridership for rail_mrt_kajang and rail_mrt_pjy; feeder-share plausibility check."),
]
for sheet, text in guide:
    r = ov_kv(ws_over, r, sheet, text)
r += 1
r = ov_section(ws_over, r, "Study-area switch — why this departs from the course template")
r = ov_paragraph(ws_over, r,
    "The course template uses illustrative Johor zones (Demographic_Data) and placeholder route numbers (Route_Alternatives) "
    "to demonstrate method. The brief allows real data from credible sources, so this project uses real data for its chosen "
    "study area: Kwasa Damansara MRT interchange, Petaling district. The template structure is retained explicitly: "
    "Demographic_Data holds the 12 Johor zones verbatim and is labelled 'illustrative, not the study area'; the same headers "
    "are used for the Johor method reference, while the real Petaling population and age profile live on Data_Population; "
    "Route_Alternatives uses the template's exact headers in order, filled with the study's own formula values; and "
    "Criteria_Weights keeps the template's Criterion | Weight pair (30/25/25/20) at A3:B7.")
r += 1
r = ov_section(ws_over, r, "Data provenance")
r = ov_paragraph(ws_over, r,
    "COLLECTED DATA — ridership_headline.csv (data.gov.my, 1 Jan 2019 – 30 Nov 2026, via process_data.py); GTFS feeds "
    "gtfs_rapid_bus_mrtfeeder, gtfs_rapid_bus_kl and gtfs_rapid_rail_kl (data.gov.my / Prasarana); population_district.csv "
    "(DOSM, 2020–2026); fuelprice.csv (data.gov.my, 2017-03-30 – 2026-12-17). Raw datasets are never modified.\n"
    "PROCESSED DATA — 1_DataSets/5_ProcessedData/2_UsefulData/: station_gap.csv (147), feeder_benchmark.csv (91), "
    "fuel_price_levels.csv (492), population_target.csv (35 rows, Petaling series 7), ridership_summary.csv (13), all "
    "generated by process_data.py.\n"
    "PUBLISHED BENCHMARK — IRDA (2022), 'Decarbonized Transportation in Malaysia' — Transit Link Johor Bahru (2019) fleet "
    "distance 5,015,634 km and fuel 1,181,448 L, entered as two input cells on Assumptions; fuel efficiency is computed "
    "by formula (≈4.25 km/L).\n"
    "SYNTHETIC — route characteristics A/B/C (Inputs) are constructed profiles anchored to observed feeders T808 and T811; "
    "Route C is a documented design choice (midpoint), not a measured profile.\n"
    "DOCUMENTED ASSUMPTIONS — catchment radius, density, generation rate, driver and maintenance cost, bus capacity, "
    "vehicle-km limit, load-factor trapezoid thresholds, accessibility sub-weights and constraint thresholds: see Assumptions.")
r += 1
r = ov_section(ws_over, r, "Type labels and legend")
r = ov_paragraph(ws_over, r,
    "Collected data = downloaded source file · Published benchmark = externally published figure · Documented assumption = "
    "stated simplification (no verified external source) · Derived = calculated from other rows · Synthetic = constructed "
    "route profile.\n"
    "Blue font = editable input or assumption  ·  Black font = formula (calculated)  ·  Amber fill = revision / caution "
    "note  ·  Green fill = pass / improved  ·  Red fill = fail / worse.")
r += 1
r = ov_section(ws_over, r, "Academic note")
r = ov_paragraph(ws_over, r,
    "All values are labelled by type. Route characteristics are synthetic benchmark-anchored estimates for proposed "
    "(non-existing) services; no value is presented as measured route-specific performance. Passenger counts are "
    "assumption-driven; the SDG evaluation is model-based and does not demonstrate attainment of SDG 12.2. The companion "
    "documents REASONS.md and REPORT_NOTES.md give report-ready wording and evidence references generated from the "
    "recalculated workbook.")
c = ws_over.cell(row=r + 1, column=1,
                 value="Group project · BIT30303 Decision Support System · submission 21 December 2026 · "
                       "branch fix/rubric-alignment")
c.font = F_NOTE

# ==========================================================================
# DASHBOARD
# ==========================================================================
set_widths(ws_dash, [24, 13, 13, 13, 13, 13, 13, 13, 13, 16, 13, 13, 13, 13])
ws_dash.sheet_view.showGridLines = False
title(ws_dash, "OPTIMA Dashboard — Kwasa Damansara MRT Feeder Route Decision",
      "One-page DSS screen. All numbers are live formulas; blue inputs and dropdowns are on Assumptions, Criteria_Weights and What_If.")


def fill_range(ws, rng, fill):
    for row in ws[rng]:
        for cell in row:
            cell.fill = fill
            cell.border = BORDER


def card(ws, rng, value=None, *, font=None, fill=None, align=None, fmt=None):
    cells = [c for row in ws[rng] for c in row] if ":" in rng else [ws[rng]]
    if fill is not None:
        for c in cells:
            c.fill = fill
            c.border = BORDER
    first = ws[rng.split(":")[0]]
    if value is not None:
        first.value = value
    if font is not None:
        first.font = font
    if align is not None:
        first.alignment = align
    if fmt is not None:
        first.number_format = fmt
    if ":" in rng and rng.split(":")[0] != rng.split(":")[1]:
        ws.merge_cells(rng)
    first.border = BORDER
    return first


# Card background blocks
for rng in ("A4:E4", "F4:I4", "J4:N4"):
    card(ws_dash, rng, fill=FILL_HEADER)
for rng in ("A5:E9", "F5:I9", "J5:N9"):
    fill_range(ws_dash, rng, FILL_CARD)

card(ws_dash, "A4:E4", "RECOMMENDATION", font=F_HEADER, align=AL_HEADER)
card(ws_dash, "F4:I4", "PLANNER CONTROLS (edit on Assumptions)", font=F_HEADER, align=AL_HEADER)
card(ws_dash, "J4:N4", "ROBUSTNESS", font=F_HEADER, align=AL_HEADER)

# Recommendation card
ws_dash["A5"] = "Recommended route"
style_cell(ws_dash["A5"], bold=True, border=True, fill=FILL_CARD)
card(ws_dash, "B5:D5", "=Results!$C$11", font=F_BIG, align=AL_CENTER)
card(ws_dash, "E5:E5", None, font=F_BOLD, align=AL_CENTER)
ws_dash["A6"] = "Weighted score"
style_cell(ws_dash["A6"], bold=True, border=True, fill=FILL_CARD)
card(ws_dash, "B6:B6", "=Results!$F$11", font=F_MED, align=AL_CENTER, fmt="0.00")
ws_dash["C6"] = "out of 100"
style_cell(ws_dash["C6"], border=True, fill=FILL_CARD)
ws_dash["D6"] = "Runner-up"
style_cell(ws_dash["D6"], bold=True, border=True, fill=FILL_CARD)
card(ws_dash, "E6:E6", "=Results!$C$12", font=F_BOLD, align=AL_CENTER)
ws_dash["A7"] = "Runner-up score"
style_cell(ws_dash["A7"], bold=True, border=True, fill=FILL_CARD)
card(ws_dash, "B7:B7", "=Results!$F$12", font=F_BOLD, align=AL_CENTER, fmt="0.00")
ws_dash["C7"] = "Margin"
style_cell(ws_dash["C7"], bold=True, border=True, fill=FILL_CARD)
card(ws_dash, "D7:E7", "=Results!$C$13", font=F_BOLD, align=AL_CENTER, fmt="0.00")
ws_dash["A8"] = "Feasibility"
style_cell(ws_dash["A8"], bold=True, border=True, fill=FILL_CARD)
card(ws_dash, "B8:E8", "=Results!$C$15", font=F_BOLD, align=AL_WRAP)
card(ws_dash, "A9:E9",
     "Corrected model: the earlier draft recommended Route B (80.00); B now fails the load-factor constraint. See Overview.",
     font=F_NOTE, align=AL_WRAP)
ws_dash.row_dimensions[5].height = 32
ws_dash.row_dimensions[8].height = 30
ws_dash.row_dimensions[9].height = 26

# Controls card
ctrl_rows = [
    ("Normalisation method", "=Assumptions!$B$18"),
    ("Auto-scale trips", "=Assumptions!$B$17"),
    ("Bus capacity (per trip)", "=Assumptions!$B$15"),
    ("Diesel price 2026 (RM/L)", "=Assumptions!$B$7"),
]
for i, (label, formula) in enumerate(ctrl_rows):
    rr = 5 + i
    ws_dash.cell(row=rr, column=6, value=label).font = F_BOLD
    ws_dash.cell(row=rr, column=6).border = BORDER
    ws_dash.cell(row=rr, column=6).fill = FILL_CARD
    ws_dash.cell(row=rr, column=6).alignment = AL_WRAP
    card(ws_dash, f"G{rr}:I{rr}", formula, font=F_BOLD, align=AL_CENTER,
         fmt=("0.000" if "Diesel" in label else None))
card(ws_dash, "F9:I9", "Dropdowns are data-validated blue cells on Assumptions (rows 17–18); edit them there.",
     font=F_NOTE, align=AL_WRAP)
ws_dash.row_dimensions[9].height = 26

# Robustness card
card(ws_dash, "J5:N5", f"={WI['verdict']}", font=F_BOLD, align=AL_WRAP)
card(ws_dash, "J6:N6", f"={WI['tip_phrase']}", font=F_BODY, align=AL_WRAP)
card(ws_dash, "J7:N7", '="Weights check: "&Criteria_Weights!$E$8&" · Feasible routes: "&Results!$C$14&" of 3."',
     font=F_BODY, align=AL_WRAP)
card(ws_dash, "J8:N8", f"={WI['base_check']}", font=F_BODY, align=AL_WRAP)
card(ws_dash, "J9:N9", '="Normalisation check: Min-Max winner Route "&Results!$C$11&" vs Ratio-to-best winner Route "'
                       f'&What_If!$C${WI_SUM0 + 10}&"."', font=F_BODY, align=AL_WRAP)
ws_dash.row_dimensions[5].height = 34
ws_dash.row_dimensions[6].height = 34

# ---- Tables -------------------------------------------------------------
card(ws_dash, "A11:B11", "DECISION WEIGHTS", font=F_HEADER, align=AL_HEADER)
ws_dash["A12"] = "Criterion"
ws_dash["B12"] = "Weight"
for cc in ("A12", "B12"):
    style_cell(ws_dash[cc], bold=True, fill=FILL_SECTION, align=AL_HEADER)
for i in range(4):
    rr = 13 + i
    style_cell(ws_dash.cell(row=rr, column=1, value=f"=Criteria_Weights!A{4 + i}"))
    style_cell(ws_dash.cell(row=rr, column=2, value=f"=Criteria_Weights!B{4 + i}"), fmt="0%", align=AL_CENTER)
style_cell(ws_dash.cell(row=17, column=1, value="Total"), bold=True, fill=FILL_SECTION)
style_cell(ws_dash.cell(row=17, column=2, value="=Criteria_Weights!B8"), fmt="0%", bold=True, align=AL_CENTER)
card(ws_dash, "C13:E17", '="Weights check: "&Criteria_Weights!E8', font=F_BOLD, align=AL_WRAP, fill=None)

card(ws_dash, "F11:J11", "RANKING (Results)", font=F_HEADER, align=AL_HEADER)
rank_hdr = ["Route", "Total", "Rank", "Feasible?", "Status"]
for j, h in enumerate(rank_hdr):
    c = ws_dash.cell(row=12, column=6 + j, value=h)
    style_cell(c, bold=True, fill=FILL_SECTION, align=AL_HEADER)
for i in range(3):
    rr = 13 + i
    src = RE0 + i
    style_cell(ws_dash.cell(row=rr, column=6, value=f"=Results!A{src}"), bold=True, align=AL_CENTER)
    style_cell(ws_dash.cell(row=rr, column=7, value=f"=Results!F{src}"), fmt="0.00", align=AL_CENTER)
    style_cell(ws_dash.cell(row=rr, column=8, value=f"=Results!G{src}"), fmt="0", align=AL_CENTER)
    style_cell(ws_dash.cell(row=rr, column=9, value=f"=Results!H{src}"), align=AL_CENTER)
    style_cell(ws_dash.cell(row=rr, column=10, value=f"=Results!J{src}"), bold=True, align=AL_CENTER)
ws_dash.conditional_formatting.add("J13:J15", FormulaRule(formula=['J13="RECOMMENDED"'], fill=FILL_OK, font=F_OK))
ws_dash.conditional_formatting.add("J13:J15", FormulaRule(formula=['J13="Infeasible"'], fill=FILL_BAD, font=F_BAD))

card(ws_dash, "K11:N11", "KEY FIGURES (from the data sheets)", font=F_HEADER, align=AL_HEADER)
key_figs = [
    ("Stations screened", "=Data_Gap!B6", "Gap stations", "=Data_Gap!B12"),
    ("Feeder routes", "=Data_Feeders!B6", "Diesel weeks 2026", "=Data_Fuel!G5"),
    ("Diesel mean (RM/L)", "=Data_Fuel!G4", "Petaling 2026 (k)", "=Data_Population!B18"),
    ("Kajang 2026 daily", "=Data_Ridership!D19", "Putrajaya 2026 daily", "=Data_Ridership!D24"),
]
for i, (l1, f1, l2, f2) in enumerate(key_figs):
    rr = 12 + i
    c = ws_dash.cell(row=rr, column=11, value=l1)
    c.font = F_BOLD
    c.alignment = AL_WRAP
    c.border = BORDER
    c = ws_dash.cell(row=rr, column=12, value=f1)
    c.font = F_BOLD
    c.alignment = AL_CENTER
    c.border = BORDER
    c = ws_dash.cell(row=rr, column=13, value=l2)
    c.font = F_BOLD
    c.alignment = AL_WRAP
    c.border = BORDER
    c = ws_dash.cell(row=rr, column=14, value=f2)
    c.font = F_BOLD
    c.alignment = AL_CENTER
    c.border = BORDER
    for label, col in ((l1, 12), (l2, 14)):
        if label == "Diesel mean (RM/L)":
            ws_dash.cell(row=rr, column=col).number_format = "0.000"
        elif "Petaling" in label:
            ws_dash.cell(row=rr, column=col).number_format = "#,##0.0"
        else:
            ws_dash.cell(row=rr, column=col).number_format = "#,##0"
    ws_dash.row_dimensions[rr].height = 26

# ---- Charts -------------------------------------------------------------
chart_fill_hex = ["1F4E5F", "2E75B6", "8FAADC", "F4B183"]

# Chart 1 — stacked weighted contributions (Results)
ch1 = BarChart()
ch1.type = "col"
ch1.grouping = "stacked"
ch1.overlap = 100
data_ref = Reference(ws_re, min_col=2, min_row=RE_H, max_col=5, max_row=RE0 + 2)
cats_ref = Reference(ws_re, min_col=1, min_row=RE0, max_row=RE0 + 2)
ch1.add_data(data_ref, titles_from_data=True)
ch1.set_categories(cats_ref)
ch1.title = "Weighted contribution by criterion (Results)"
ch1.y_axis.title = "Weighted score contribution"
ch1.x_axis.title = "Route"
ch1.height = 9.0
ch1.width = 17.0
ch1.legend.position = "b"
for s, col in zip(ch1.series, chart_fill_hex):
    s.graphicalProperties.solidFill = col
    s.graphicalProperties.line.solidFill = col
ws_dash.add_chart(ch1, "A19")

# Chart 2 — clustered normalised scores (Scores)
ch2 = BarChart()
ch2.type = "col"
ch2.grouping = "clustered"
data_ref = Reference(ws_sc, min_col=2, min_row=4, max_col=5, max_row=7)
cats_ref = Reference(ws_sc, min_col=1, min_row=5, max_row=7)
ch2.add_data(data_ref, titles_from_data=True)
ch2.set_categories(cats_ref)
ch2.title = "Normalised criterion scores (0–100)"
ch2.y_axis.title = "Score (100 = best)"
ch2.x_axis.title = "Route"
ch2.height = 9.0
ch2.width = 17.0
ch2.legend.position = "b"
for s, col in zip(ch2.series, chart_fill_hex):
    s.graphicalProperties.solidFill = col
    s.graphicalProperties.line.solidFill = col
ws_dash.add_chart(ch2, "H19")

# Chart 3 — cost-weight sweep line chart (What_If)
ch3 = LineChart()
data_ref = Reference(ws_wi, min_col=6, min_row=WI_SWEEP_H, max_col=8, max_row=WI_SWEEPN)
cats_ref = Reference(ws_wi, min_col=1, min_row=WI_SWEEP0, max_row=WI_SWEEPN)
ch3.add_data(data_ref, titles_from_data=True)
ch3.set_categories(cats_ref)
ch3.title = "Cost-weight sweep: route score vs Operating Cost weight"
ch3.y_axis.title = "Weighted score"
ch3.x_axis.title = "Operating Cost weight"
ch3.height = 9.0
ch3.width = 17.0
ch3.legend.position = "b"
for i, s in enumerate(ch3.series):
    s.smooth = False
    s.graphicalProperties.line.solidFill = chart_fill_hex[i]
    s.graphicalProperties.line.width = 28000
    s.marker.symbol = "circle"
    s.marker.size = 5
ws_dash.add_chart(ch3, "A38")

# Chart 4 — SDG indicators relative to existing-feeder median (SDG_12_2)
ch4 = BarChart()
ch4.type = "col"
ch4.grouping = "clustered"
data_ref = Reference(ws_sdg, min_col=3, min_row=CH_H, max_col=6, max_row=CHN)
cats_ref = Reference(ws_sdg, min_col=7, min_row=CH0, max_row=CHN)
ch4.add_data(data_ref, titles_from_data=True)
ch4.set_categories(cats_ref)
ch4.title = "SDG indicators relative to existing-feeder median (1.00 = median)"
ch4.y_axis.title = "Ratio to existing-feeder median"
ch4.x_axis.title = "Indicator"
ch4.height = 9.0
ch4.width = 17.0
ch4.legend.position = "b"
for s, col in zip(ch4.series, ["7F7F7F", "1F4E5F", "2E75B6", "8FAADC"]):
    s.graphicalProperties.solidFill = col
    s.graphicalProperties.line.solidFill = col
ws_dash.add_chart(ch4, "H38")

note(ws_dash, 56,
     "Reading the charts: Chart 1 splits each route's total weighted score into the four criterion contributions (Results columns "
     "B–E). Chart 2 shows the normalised 0–100 scores (Scores sheet). Chart 3 is the cost-weight sweep: the Operating Cost "
     "weight runs 0%–60% while the other three weights are scaled proportionally (What_If section D); feasible-only scores "
     "determine the winner. Chart 4 shows each SDG indicator as a ratio of the existing-feeder median (1.00 = median; direction "
     "of improvement differs by indicator — see SDG_12_2 section 2).", last_col=14, height=44)

landscape(ws_dash, fit_width=1, fit_height=1, paper=8)   # A3 landscape, one page
ws_dash.print_area = "A1:N56"
ws_dash.page_margins.left = 0.25
ws_dash.page_margins.right = 0.25
ws_dash.page_margins.top = 0.3
ws_dash.page_margins.bottom = 0.3

# --------------------------------------------------------------------------
# Landscape / print settings for all other sheets
# --------------------------------------------------------------------------
for ws in wb.worksheets:
    if ws is not ws_dash:
        landscape(ws, fit_width=1, fit_height=0)
    ws.sheet_view.zoomScale = 90 if ws is ws_wi else 100

# --------------------------------------------------------------------------
# Save
# --------------------------------------------------------------------------
wb.calculation.fullCalcOnLoad = True
wb.active = 0
wb.save(OUTPUT)

print(f"Written: {OUTPUT}")
print(f"  sheets ({len(wb.worksheets)}): {', '.join(s.title for s in wb.worksheets)}")
print(f"  fuel rows: {len(FUEL_ROWS)} | 2026 n={len(FUEL_2026)} mean={sum(FUEL_2026)/len(FUEL_2026):.4f}")
print(f"  gap rows: {len(GAP_ROWS)} | feeder rows: {len(FEEDER_ROWS)} | population rows: {len(PETALING_SERIES)} | "
      f"ridership rows: {len(RIDERSHIP_ROWS)} | age bands: {len(PETALING_AGE_2026)}")
