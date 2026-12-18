#!/usr/bin/env python3
"""
Build the compact template + rubric version of the OPTIMA decision model.

Starts from the course template's four sheets (same names, order and headers)
and adds only the sheets needed to evidence the rubric:
    Assumptions   route inputs + parameters (blue inputs)
    Results       weighted totals, rank, feasibility, recommendation, brief interpretation
    What_If       weight-scenario sensitivity table
    SDG_12_2      resource-efficiency indicators against an existing-feeder baseline

All scores, totals, feasibility checks, recommendation text, what-if results and
SDG indicator values are live Excel formulas.

Run: python3 build_template_version.py
"""
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).resolve().parent
ROOT = next((p for p in [HERE, *HERE.parents] if (p / "1_DataSets").is_dir()), HERE)
TEMPLATE = ROOT / "2_ProjectRequirements" / "Excel_Template" / "1_Excel_SDG_Template.xlsx"
OUTPUT = HERE / "OPTIMA_Decision_Model_Template.xlsx"

BOLD = Font(bold=True)
INPUT = Font(color="0070C0")
NOTE = Font(italic=True, size=9, color="595959")
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

wb = load_workbook(TEMPLATE)
assert wb.sheetnames == ["Demographic_Data", "Route_Alternatives", "Decision_Model_Template", "Illustrative_Scores"]

for extra in ("Assumptions", "Results", "What_If", "SDG_12_2"):
    if extra in wb.sheetnames:
        del wb[extra]
ws_demo = wb["Demographic_Data"]
ws_ra = wb["Route_Alternatives"]
ws_w = wb["Decision_Model_Template"]
ws_sc = wb["Illustrative_Scores"]
ws_as = wb.create_sheet("Assumptions")
ws_res = wb.create_sheet("Results")
ws_wi = wb.create_sheet("What_If")
ws_sdg = wb.create_sheet("SDG_12_2")


def bold_header(ws, row, ncols, height=None):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = BOLD
        cell.alignment = CENTER
    if height:
        ws.row_dimensions[row].height = height


def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w


# ==========================================================================
# Assumptions — route inputs and parameters (single source for the formulas)
# ==========================================================================
ws_as["A1"] = "Route inputs"
ws_as["A1"].font = BOLD
ws_as["A2"], ws_as["B2"], ws_as["C2"], ws_as["D2"] = "Route", "Distance_km", "Bus_Stops", "Trips_per_day"
bold_header(ws_as, 2, 4)
route_rows = {"A": 3, "B": 4, "C": 5}
for i, (r, (dist, stops, trips)) in enumerate([("A", (4.0, 10, 38)), ("B", (12.0, 25, 31)), ("C", (8.0, 17, 34))]):
    rr = 3 + i
    ws_as.cell(row=rr, column=1, value=r).font = BOLD
    for col, val, fmt in [(2, dist, "0.0"), (3, stops, "0"), (4, trips, "0")]:
        c = ws_as.cell(row=rr, column=col, value=val)
        c.font = INPUT
        c.number_format = fmt

# Parameter rows start at row 8; row numbers allocated from the list order.
PARAM_KEYS = ["fleet_km", "fleet_L", "fuel_economy", "diesel_price", "walk_radius", "catchment_area",
              "density", "pop_per_stop", "gen_rate", "bus_capacity", "max_vkm", "driver_cost", "maint_cost",
              "lf_zero_low", "lf_full_low", "lf_full_high", "lf_zero_high", "subw_pop", "subw_density",
              "max_lf", "min_trips", "min_pop"]
P = {k: 8 + i for i, k in enumerate(PARAM_KEYS)}
AREF = {k: f"Assumptions!$B${P[k]}" for k in P}

PARAM_SPECS = {
    "fleet_km": ("Fleet distance (benchmark input)", 5015634, "km", "Published benchmark",
                 "IRDA (2022), Decarbonized Transportation in Malaysia — Transit Link Johor Bahru (2019) fleet.", "#,##0", True),
    "fleet_L": ("Fleet fuel consumed (benchmark input)", 1181448, "L", "Published benchmark",
                "IRDA (2022), Decarbonized Transportation in Malaysia — Transit Link Johor Bahru (2019) fleet.", "#,##0", True),
    "fuel_economy": ("Fuel efficiency", None, "km / L", "Derived",
                     "Fleet distance ÷ fleet fuel consumed (≈4.25 km/L).", "0.00", False),
    "diesel_price": ("Diesel price, 2026 mean", 4.477, "RM / litre", "Collected data",
                     "data.gov.my fuelprice.csv, 2026 weekly mean (n = 51).", "0.000", True),
    "walk_radius": ("Walking catchment radius", 0.4, "km", "Documented assumption",
                    "400 m walking radius.", "0.0", True),
    "catchment_area": ("Catchment area per stop", None, "km²", "Derived",
                       "π × radius² ≈ 0.50 km².", "0.00", False),
    "density": ("Residential density in catchment", 4000, "persons / km²", "Documented assumption",
                "Order-of-magnitude suburban township density.", "#,##0", True),
    "pop_per_stop": ("Population served per stop", None, "persons / stop", "Derived",
                     "Catchment area × density.", "#,##0", False),
    "gen_rate": ("Passenger generation rate", 0.045, "share of catchment / day", "Documented assumption",
                 "Daily passengers as a share of catchment population.", "0.0%", True),
    "bus_capacity": ("Bus capacity", 50, "passengers / trip", "Documented assumption",
                     "Single-deck city-bus capacity proxy.", "0", True),
    "max_vkm": ("Max vehicle-km per vehicle-day", 200, "km / vehicle-day", "Documented assumption",
                "Daily operating limit per vehicle.", "0", True),
    "driver_cost": ("Driver cost", 100, "RM / vehicle-day", "Documented assumption",
                    "Driver cost per operating vehicle.", "0", True),
    "maint_cost": ("Maintenance cost", 0.30, "RM / vehicle-km", "Documented assumption",
                   "Maintenance allowance; vehicle capital/lease cost excluded.", "0.00", True),
    "lf_zero_low": ("Demand score 0 at or below load factor", 0.20, "load factor", "Documented assumption",
                    "Trapezoid: low-occupancy threshold.", "0.00", True),
    "lf_full_low": ("Demand score reaches 100 at load factor", 0.50, "load factor", "Documented assumption",
                    "Trapezoid: full-score lower bound.", "0.00", True),
    "lf_full_high": ("Demand score stays 100 until load factor", 0.85, "load factor", "Documented assumption",
                     "Trapezoid: full-score upper bound.", "0.00", True),
    "lf_zero_high": ("Demand score 0 at or above load factor", 1.30, "load factor", "Documented assumption",
                     "Trapezoid: overcrowding threshold.", "0.00", True),
    "subw_pop": ("Accessibility sub-weight: population served", 0.50, "share", "Documented assumption",
                 "Sub-weight for population served; sub-weights total 100%.", "0%", True),
    "subw_density": ("Accessibility sub-weight: stop density", 0.50, "share", "Documented assumption",
                     "Sub-weight for stops per km; sub-weights total 100%.", "0%", True),
    "max_lf": ("Constraint: max acceptable load factor", 1.00, "load factor", "Documented assumption",
               "Route infeasible above this load factor.", "0.00", True),
    "min_trips": ("Constraint: minimum trips per day", 24, "trips / day", "Documented assumption",
                  "Minimum acceptable daily service frequency.", "0", True),
    "min_pop": ("Constraint: minimum population served", 15000, "persons", "Documented assumption",
                "Minimum population served (first/last-mile gap).", "#,##0", True),
}

ws_as["A7"], ws_as["B7"], ws_as["C7"], ws_as["D7"], ws_as["E7"] = ("Parameter", "Value", "Unit", "Type", "Source / basis")
bold_header(ws_as, 7, 5)
for key in PARAM_KEYS:
    r = P[key]
    label, value, unit, kind, source, fmt, is_input = PARAM_SPECS[key]
    ws_as.cell(row=r, column=1, value=label)
    c = ws_as.cell(row=r, column=2)
    if key == "fuel_economy":
        c.value = f"=B{P['fleet_km']}/B{P['fleet_L']}"
    elif key == "catchment_area":
        c.value = f"=PI()*B{P['walk_radius']}^2"
    elif key == "pop_per_stop":
        c.value = f"=B{P['catchment_area']}*B{P['density']}"
    else:
        c.value = value
    c.font = INPUT if is_input else Font()
    c.number_format = fmt
    ws_as.cell(row=r, column=3, value=unit)
    ws_as.cell(row=r, column=4, value=kind)
    ws_as.cell(row=r, column=5, value=source)
    ws_as.row_dimensions[r].height = 20

A_NOTE = max(P.values()) + 2
ws_as.cell(row=A_NOTE, column=1,
            value="Blue font = editable input; black font = formula. Route inputs (rows 2–5) feed "
                  "Route_Alternatives; parameter values feed all scoring and feasibility formulas.")
ws_as.cell(row=A_NOTE, column=1).font = NOTE
ws_as.merge_cells(start_row=A_NOTE, start_column=1, end_row=A_NOTE, end_column=5)
ws_as.cell(row=A_NOTE, column=1).alignment = Alignment(wrap_text=True, vertical="top")
ws_as.row_dimensions[A_NOTE].height = 26
set_widths(ws_as, [42, 14, 24, 22, 72])

# ==========================================================================
# Demographic_Data — template zones, Passenger_Demand_Index by formula
# ==========================================================================
for r in range(2, 14):
    c = ws_demo.cell(row=r, column=7, value=f"=C{r}/MAX($C$2:$C$13)*100")
    c.number_format = "0.0"
for r in (12, 13):
    ws_demo.cell(row=r, column=2).number_format = "#,##0"
    ws_demo.cell(row=r, column=3).number_format = "#,##0"
for r in range(2, 14):
    ws_demo.cell(row=r, column=2).number_format = "#,##0"
    ws_demo.cell(row=r, column=3).number_format = "#,##0"
bold_header(ws_demo, 1, 7)
note_row = 15
ws_demo.cell(row=note_row, column=1,
             value="Zones are the course template's illustrative data, not the Kwasa Damansara study area.")
ws_demo.cell(row=note_row, column=1).font = NOTE
set_widths(ws_demo, [20, 12, 22, 11, 9, 17, 24])

# ==========================================================================
# Route_Alternatives — exact template headers/order, formulas from Assumptions
# ==========================================================================
for i, key in enumerate(["A", "B", "C"]):
    r = 2 + i
    ar = route_rows[key]
    style = {
        1: f"=Assumptions!A{ar}",
        2: f"=Assumptions!B{ar}",
        3: f"=Assumptions!C{ar}",
        4: f"=C{r}*{AREF['catchment_area']}*{AREF['density']}",
        5: f"=D{r}*{AREF['gen_rate']}",
        6: f"=B{r}*Assumptions!$D${ar}/{AREF['fuel_economy']}",
        7: f"=F{r}*{AREF['diesel_price']}+ROUNDUP(B{r}*Assumptions!$D${ar}/{AREF['max_vkm']},0)*{AREF['driver_cost']}"
           f"+B{r}*Assumptions!$D${ar}*{AREF['maint_cost']}",
        8: f"=F{r}/E{r}",
        9: f"=G{r}/E{r}",
    }
    for col, formula in style.items():
        ws_ra.cell(row=r, column=col, value=formula)
    fmts = {2: "0.0", 3: "0", 4: "#,##0", 5: "#,##0", 6: "0.00", 7: "0.00", 8: "0.0000", 9: "0.00"}
    for col, fmt in fmts.items():
        ws_ra.cell(row=r, column=col).number_format = fmt
    ws_ra.cell(row=r, column=1).font = BOLD
bold_header(ws_ra, 1, 9, height=30)
set_widths(ws_ra, [8, 12, 10, 17, 25, 17, 19, 20, 21])

# ==========================================================================
# Decision_Model_Template — template Criterion | Weight + direction + measure
# ==========================================================================
ws_w["A1"], ws_w["B1"], ws_w["C1"], ws_w["D1"] = "Criterion", "Weight", "Scoring direction", "Measure used"
bold_header(ws_w, 1, 4, height=22)
criteria = [
    ("Resource Efficiency", 0.30, "Lower is better", "Fuel per passenger (L)"),
    ("Passenger Demand", 0.25, "Trapezoid: low and high load factors score lower", "Load factor = daily passengers ÷ (trips × bus capacity)"),
    ("Accessibility", 0.25, "Higher is better", "Population served"),
    ("Operating Cost", 0.20, "Lower is better", "Operating cost (RM/day)"),
]
for i, (name, weight, direction, measure) in enumerate(criteria):
    r = 2 + i
    ws_w.cell(row=r, column=1, value=name).font = BOLD
    c = ws_w.cell(row=r, column=2, value=weight)
    c.font = INPUT
    c.number_format = "0%"
    ws_w.cell(row=r, column=3, value=direction).alignment = WRAP
    ws_w.cell(row=r, column=4, value=measure).alignment = WRAP
    ws_w.row_dimensions[r].height = 28
ws_w["A6"] = "Total"
ws_w["A6"].font = BOLD
ws_w["B6"] = "=SUM(B2:B5)"
ws_w["B6"].number_format = "0%"
ws_w["B6"].font = BOLD
ws_w["C6"] = '=IF(ROUND(B6,4)=1,"Weights total 100%","CHECK WEIGHTS")'
ws_w["C6"].font = BOLD
ws_w.conditional_formatting.add("C6", FormulaRule(formula=["ROUND($B$6,4)<>1"], font=Font(color="9C0006", bold=True)))
dv_w = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False,
                      showErrorMessage=True, errorTitle="Weight", error="Enter a weight between 0 and 1.")
ws_w.add_data_validation(dv_w)
dv_w.add("B2:B5")
ws_w["A8"] = ("Weights follow the brief's illustrative 30/25/25/20 set. Resource Efficiency carries the largest weight "
              "as the SDG 12.2 focus; Operating Cost is lowest so service quality is not traded away for cost alone.")
ws_w["A8"].font = NOTE
ws_w["A8"].alignment = Alignment(wrap_text=True, vertical="top")
ws_w.merge_cells("A8:D8")
ws_w.row_dimensions[8].height = 28
set_widths(ws_w, [22, 10, 44, 47])

# ==========================================================================
# Illustrative_Scores — template scores computed by formula from route data
# ==========================================================================
ws_sc["A1"], ws_sc["B1"], ws_sc["C1"], ws_sc["D1"] = "Criterion", "Route A", "Route B", "Route C"
bold_header(ws_sc, 1, 4, height=22)
for i in range(4):
    ws_sc.cell(row=2 + i, column=1, value=criteria[i][0]).font = BOLD


def minmax_expr(x, rng, lower=True):
    if lower:
        return f"IF(MAX({rng})=MIN({rng}),100,(MAX({rng})-{x})/(MAX({rng})-MIN({rng}))*100)"
    return f"IF(MAX({rng})=MIN({rng}),100,({x}-MIN({rng}))/(MAX({rng})-MIN({rng}))*100)"


# Helper row 7: load factor per route
ws_sc["A7"] = "Load factor (helper)"
for j, key in enumerate(["A", "B", "C"]):
    col = 2 + j
    rr = 2 + j
    ar = route_rows[key]
    ws_sc.cell(row=7, column=col, value=f"=Route_Alternatives!E{rr}/(Assumptions!$D${ar}*{AREF['bus_capacity']})")
    ws_sc.cell(row=7, column=col).number_format = "0.000"
    # Resource Efficiency: fuel per passenger, lower is better
    ws_sc.cell(row=2, column=col, value=f"={minmax_expr(f'Route_Alternatives!H{rr}', 'Route_Alternatives!$H$2:$H$4', True)}")
    # Demand: trapezoid on load factor
    lf = f"{chr(64 + col)}7"
    zlo, flo, fhi, zhi = AREF["lf_zero_low"], AREF["lf_full_low"], AREF["lf_full_high"], AREF["lf_zero_high"]
    trap = (f"IF({lf}<={zlo},0,IF({lf}<{flo},({lf}-{zlo})/({flo}-{zlo})*100,"
            f"IF({lf}<={fhi},100,IF({lf}<{zhi},({zhi}-{lf})/({zhi}-{fhi})*100,0))))")
    ws_sc.cell(row=3, column=col, value=f"={trap}")
    # Stop density helper (row 8) — stops per km
    ws_sc.cell(row=8, column=col, value=f"=Route_Alternatives!C{rr}/Route_Alternatives!B{rr}").number_format = "0.000"
    # Accessibility: 50/50 composite of population served and stop density sub-scores (higher is better)
    pop_sub = minmax_expr(f"Route_Alternatives!D{rr}", "Route_Alternatives!$D$2:$D$4", False)
    den_sub = minmax_expr(f"{chr(64 + col)}8", "$B$8:$D$8", False)
    ws_sc.cell(row=4, column=col, value=f"={AREF['subw_pop']}*({pop_sub})+{AREF['subw_density']}*({den_sub})")
    # Operating Cost: total operating cost, lower is better
    ws_sc.cell(row=5, column=col, value=f"={minmax_expr(f'Route_Alternatives!G{rr}', 'Route_Alternatives!$G$2:$G$4', True)}")
    for r in range(2, 6):
        ws_sc.cell(row=r, column=col).number_format = "0.0"

ws_sc["A8"] = "Stop density (helper, stops/km)"
ws_sc["A10"] = ("Scores are 0–100 with 100 = best on the criterion. Cost criteria are inverted. Passenger Demand is a "
                "trapezoid on load factor (low and high occupancy both score lower). Accessibility is a 50/50 composite "
                "of population served and stop density.")
ws_sc["A10"].font = NOTE
ws_sc["A10"].alignment = Alignment(wrap_text=True, vertical="top")
ws_sc.merge_cells("A10:D10")
ws_sc.row_dimensions[10].height = 32
set_widths(ws_sc, [26, 13, 13, 13])

# ==========================================================================
# Results — weighted totals, rank, feasibility, recommendation, interpretation
# ==========================================================================
headers = ["Route", "Resource Efficiency", "Passenger Demand", "Accessibility", "Operating Cost",
           "Weighted total", "Rank", "Feasible?", "Status", "Feasible score (helper)"]
for j, h in enumerate(headers, start=1):
    ws_res.cell(row=1, column=j, value=h)
bold_header(ws_res, 1, len(headers), height=32)

for i, key in enumerate(["A", "B", "C"]):
    r = 2 + i
    ar = route_rows[key]
    ws_res.cell(row=r, column=1, value=f"=Route_Alternatives!A{r}").font = BOLD
    for j in range(4):
        col = 2 + j
        ws_res.cell(row=r, column=col,
                    value=f"=Decision_Model_Template!$B${2 + j}*Illustrative_Scores!{chr(66 + i)}{2 + j}").number_format = "0.00"
    ws_res.cell(row=r, column=6, value=f"=SUM(B{r}:E{r})").number_format = "0.00"
    ws_res.cell(row=r, column=6).font = BOLD
    ws_res.cell(row=r, column=7, value=f'=COUNTIF($F$2:$F$4,">"&F{r})+1').number_format = "0"
    feas = (f'=IF(AND(Illustrative_Scores!{chr(66 + i)}$7<={AREF["max_lf"]},'
            f'Assumptions!$D${ar}>={AREF["min_trips"]},Route_Alternatives!$D${r}>={AREF["min_pop"]}),"Yes","No")')
    ws_res.cell(row=r, column=8, value=feas)
    ws_res.cell(row=r, column=9,
                value=f'=IF(A{r}=$C$6,"RECOMMENDED",IF(H{r}="Yes","Feasible","Infeasible"))').font = BOLD
    ws_res.cell(row=r, column=10, value=f'=IF(H{r}="Yes",F{r},-1)').number_format = "0.00"

# Recommendation block
block = [
    (6, "Recommended route",
     '=IF(COUNTIF($H$2:$H$4,"Yes")=0,"No feasible route",INDEX($A$2:$A$4,MATCH(MAX($J$2:$J$4),$J$2:$J$4,0)))'),
    (7, "Recommended score", '=IF(COUNTIF($H$2:$H$4,"Yes")=0,"—",MAX($J$2:$J$4))'),
    (8, "Runner-up (feasible)",
     '=IF(COUNTIF($H$2:$H$4,"Yes")<2,"—",INDEX($A$2:$A$4,MATCH(LARGE($J$2:$J$4,2),$J$2:$J$4,0)))'),
    (9, "Feasible alternatives", '=COUNTIF($H$2:$H$4,"Yes")'),
]
for r, label, formula in block:
    ws_res.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws_res.cell(row=r, column=1, value=label).font = BOLD
    c = ws_res.cell(row=r, column=3, value=formula)
    if label == "Recommended route":
        c.font = Font(bold=True, size=14)
    elif label == "Recommended score":
        c.number_format = "0.00"
        c.font = BOLD
    elif label == "Feasible alternatives":
        c.number_format = "0"

lines = [
    (11, "Recommendation",
     '="Route "&C6&" is recommended with a weighted score of "&TEXT(C7,"0.00")&" out of 100 — the highest-ranked feasible alternative."'),
    (12, "Why not Route B",
     f'=IF(Illustrative_Scores!C7<={AREF["max_lf"]},"Route B is within the load-factor limit.",'
     f'"Route B has the best resource-efficiency score but is infeasible: its load factor is "'
     f'&TEXT(Illustrative_Scores!C7,"0.00")&", above the "&TEXT({AREF["max_lf"]},"0.00")&" maximum.")'),
    (13, "Margin",
     '=IF(COUNTIF($H$2:$H$4,"Yes")<2,"No runner-up feasible alternative.",'
     '"The recommended route leads the next-best feasible route by "&TEXT($C$7-LARGE($J$2:$J$4,2),"0.00")&" points.")'),
]
for r, label, formula in lines:
    ws_res.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws_res.cell(row=r, column=1, value=label).font = BOLD
    ws_res.merge_cells(start_row=r, start_column=3, end_row=r, end_column=10)
    c = ws_res.cell(row=r, column=3, value=formula)
    c.alignment = Alignment(wrap_text=True, vertical="top")

set_widths(ws_res, [10, 14, 14, 14, 14, 14, 7, 10, 15, 14])

# ==========================================================================
# What_If — weight scenarios, feasible-aware winners, unchanged verdict
# ==========================================================================
ws_wi.merge_cells("A1:O1")
ws_wi["A1"] = "What-If Analysis — Weight Scenarios"
ws_wi["A1"].font = Font(bold=True, size=12)
wi_headers = ["Scenario", "Resource Efficiency", "Passenger Demand", "Accessibility", "Operating Cost",
              "Route A", "Route B", "Route C", "Winner", "Runner-up", "Changed vs Base?", "Weight total",
              "Feasible A (helper)", "Feasible B (helper)", "Feasible C (helper)"]
for j, h in enumerate(wi_headers, start=1):
    ws_wi.cell(row=2, column=j, value=h)
bold_header(ws_wi, 2, len(wi_headers), height=36)

scenarios = [
    ("Base", None),
    ("Cost-priority", (0.25, 0.20, 0.20, 0.35)),
    ("Accessibility-priority", (0.25, 0.25, 0.35, 0.15)),
    ("Efficiency-priority", (0.45, 0.20, 0.20, 0.15)),
    ("Equal weights", (0.25, 0.25, 0.25, 0.25)),
]
for i, (name, weights) in enumerate(scenarios):
    r = 3 + i
    ws_wi.cell(row=r, column=1, value=name).font = BOLD
    for j in range(4):
        cell = ws_wi.cell(row=r, column=2 + j)
        if weights is None:
            cell.value = f"=Decision_Model_Template!$B${2 + j}"
        else:
            cell.value = weights[j]
            cell.font = INPUT
        cell.number_format = "0%"
    # weighted totals from Illustrative_Scores (columns B/C/D = routes A/B/C, rows 2-5)
    for j, sc_col in enumerate(["B", "C", "D"]):
        col = 6 + j
        ws_wi.cell(row=r, column=col,
                   value=f"=$B{r}*Illustrative_Scores!{sc_col}$2+$C{r}*Illustrative_Scores!{sc_col}$3"
                         f"+$D{r}*Illustrative_Scores!{sc_col}$4+$E{r}*Illustrative_Scores!{sc_col}$5").number_format = "0.00"
    # feasible-score helper columns M-O
    for j in range(3):
        ws_wi.cell(row=r, column=13 + j,
                   value=f'=IF(Results!$H${2 + j}="Yes",{chr(70 + j)}{r},-1)').number_format = "0.00"
    ws_wi.cell(row=r, column=9,
               value=f'=IF(MAX(M{r}:O{r})<0,"No feasible route",CHOOSE(MATCH(MAX(M{r}:O{r}),M{r}:O{r},0),"A","B","C"))').font = BOLD
    ws_wi.cell(row=r, column=10,
               value=f'=IF(COUNTIF(Results!$H$2:$H$4,"Yes")<2,"—",CHOOSE(MATCH(LARGE(M{r}:O{r},2),M{r}:O{r},0),"A","B","C"))')
    ws_wi.cell(row=r, column=11, value=f'=IF(I{r}=$I$3,"No","Yes")')
    ws_wi.cell(row=r, column=12, value=f"=SUM(B{r}:E{r})").number_format = "0%"

ws_wi.merge_cells("A9:L9")
ws_wi["A9"] = ('=IF(COUNTIF($K$3:$K$7,"No")=COUNTA($K$3:$K$7),'
               '"Winner unchanged in all "&COUNTA($K$3:$K$7)&" weight scenarios: Route "&$I$3&".",'
               '"Winner changes in "&COUNTIF($K$3:$K$7,"Yes")&" of "&COUNTA($K$3:$K$7)&" weight scenarios — see rows marked Yes.")')
ws_wi["A9"].font = BOLD
ws_wi["A9"].alignment = Alignment(wrap_text=True, vertical="center")
ws_wi.row_dimensions[9].height = 22
ws_wi.merge_cells("A10:L10")
ws_wi["A10"] = ("Each scenario re-weights the same normalised scores from Illustrative_Scores. Base weights are linked "
                "to Decision_Model_Template; scenario weights are editable blue inputs. Feasibility comes from Results.")
ws_wi["A10"].font = NOTE
ws_wi["A10"].alignment = Alignment(wrap_text=True, vertical="top")
ws_wi.row_dimensions[10].height = 28
dv_wi = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=False,
                       showErrorMessage=True, errorTitle="Weight", error="Enter a weight between 0 and 1.")
ws_wi.add_data_validation(dv_wi)
dv_wi.add("B4:E7")
set_widths(ws_wi, [22, 13, 13, 12, 12, 10, 10, 10, 9, 9, 12, 11, 11, 11, 11])

# ==========================================================================
# SDG_12_2 — resource-efficiency indicators vs existing-feeder baseline
# ==========================================================================
ws_sdg.merge_cells("A1:J1")
ws_sdg["A1"] = "SDG 12.2 Evaluation — Resource-Efficiency Indicators"
ws_sdg["A1"].font = Font(bold=True, size=12)
sdg_headers = ["Indicator", "Unit", "Direction", "Baseline (existing-feeder median)",
               "Route A", "Route B", "Route C", "Route A vs baseline", "Route B vs baseline", "Route C vs baseline"]
for j, h in enumerate(sdg_headers, start=1):
    ws_sdg.cell(row=3, column=j, value=h)
bold_header(ws_sdg, 3, 10, height=44)

# Baseline values: model-based medians across 91 existing MRT feeder routes (same assumptions)
baseline = [0.0500598334000687, 9.56341803414743, 0.419878149122922, 104.565124773315]
ind_defs = [
    ("Fuel per passenger", "L / passenger", "Lower is better", "0.0000", "fuel_pax"),
    ("Vehicle-km per 1,000 people served", "km / 1,000 persons", "Lower is better", "0.0", "vkm_1000"),
    ("Operating cost per passenger", "RM / passenger", "Lower is better", "0.00", "cost_pax"),
    ("Coverage retained: population served per vehicle-km", "persons / km", "Higher is better", "0.00", "coverage"),
]
for i, (name, unit, direction, fmt, key) in enumerate(ind_defs):
    r = 4 + i
    ws_sdg.cell(row=r, column=1, value=name).font = BOLD
    ws_sdg.cell(row=r, column=2, value=unit)
    ws_sdg.cell(row=r, column=3, value=direction)
    d = ws_sdg.cell(row=r, column=4, value=baseline[i])
    d.number_format = fmt
    for j in range(3):                     # Route A/B/C in columns E/F/G
        col = 5 + j
        ra_row = 2 + j
        ar = route_rows[["A", "B", "C"][j]]
        if key == "fuel_pax":
            val = f"=Route_Alternatives!H{ra_row}"
        elif key == "vkm_1000":
            val = f"=Route_Alternatives!B{ra_row}*Assumptions!$D${ar}/Route_Alternatives!D{ra_row}*1000"
        elif key == "cost_pax":
            val = f"=Route_Alternatives!I{ra_row}"
        else:  # coverage retained
            val = f"=Route_Alternatives!D{ra_row}/(Route_Alternatives!B{ra_row}*Assumptions!$D${ar})"
        c = ws_sdg.cell(row=r, column=col, value=val)
        c.number_format = fmt
        c.font = BOLD
        # comparison column H/I/J
        cmp_col = 8 + j
        vcol = chr(64 + col)
        ws_sdg.cell(row=r, column=cmp_col,
                    value=f'=IF(C{r}="Lower is better",IF({vcol}{r}<D{r},"Improved","Worse"),'
                          f'IF({vcol}{r}>D{r},"Improved","Worse"))&" ("&TEXT({vcol}{r}/D{r}-1,"0.0%")&")"')

ws_sdg["A9"] = "Baseline: median of 91 existing MRT feeder routes modelled with the same assumptions (model-based estimate, not observed)."
ws_sdg["A10"] = "Limitations: synthetic route profiles; assumption-driven passenger counts; single fuel-efficiency benchmark; vehicle capital/lease cost excluded."
ws_sdg.merge_cells("A11:J11")
ws_sdg["A11"] = ('="Trade-off: Route B serves the most people ("&TEXT(Route_Alternatives!D3,"#,##0")&") and has the lowest '
                 'fuel per passenger ("&TEXT(Route_Alternatives!H3,"0.0000")&" L), but its load factor is "'
                 '&TEXT(Illustrative_Scores!C7,"0.00")&", above the "&TEXT(Assumptions!$B$' + str(P["max_lf"]) + ',"0.00")'
                 '&" limit, so it is infeasible at the base bus capacity."')
ws_sdg["A12"] = "Evidence needed for deployment: automatic passenger counters, GPS/fuel logs, household or travel surveys, validated catchment boundaries."
ws_sdg["A13"] = "This model does not demonstrate attainment of SDG 12.2; it estimates relative resource efficiency against model-based baselines."
for r in range(9, 14):
    c = ws_sdg.cell(row=r, column=1)
    c.font = BOLD if r in (11, 13) else NOTE
    c.alignment = Alignment(wrap_text=True, vertical="top")
    if r != 11:
        ws_sdg.merge_cells(start_row=r, start_column=1, end_row=r, end_column=10)
    ws_sdg.row_dimensions[r].height = 30 if r == 11 else 20
set_widths(ws_sdg, [42, 18, 14, 20, 11, 11, 11, 20, 20, 20])

# plain printing setup
for ws in wb.worksheets:
    ws.page_setup.orientation = "landscape"
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

wb.calculation.fullCalcOnLoad = True
wb.save(OUTPUT)
print(f"Written: {OUTPUT}")
print(f"  sheets: {', '.join(wb.sheetnames)}")
