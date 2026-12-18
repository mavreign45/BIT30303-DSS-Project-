#!/usr/bin/env python3
"""
OPTIMA — Independent verification of OPTIMA_Decision_Model.xlsx
================================================================

Re-implements the whole calculation pipeline in plain Python from the processed
CSVs and the blue assumption inputs, then compares it cell-by-cell with a
recalculated copy of the workbook (values read with openpyxl data_only=True).

Checks
------
1.  Zero Excel error values anywhere in the recalculated workbook.
2.  Assumption inputs and derived assumptions (fuel efficiency, diesel mean,
    catchment area, population per stop) match the CSVs / formulas.
3.  Derived_Metrics base chain (vehicle-km, fuel, fleet, costs, coverage,
    passengers, load factor, per-passenger ratios, stop density).
4.  Scores (direction-aware normalisation, load-factor trapezoid, composite
    accessibility) and the identical-column check; Demand != Accessibility.
5.  Constraints, feasibility, weighted totals, ranks, recommendation,
    runner-up and margin (feasible-aware).
6.  Every What_If scenario (11 x 3 rows), summary winners, margins, changes.
7.  Cost-weight sweep (13 steps) and the tipping point.
8.  SDG_12_2: existing-feeder medians computed from feeder_benchmark.csv,
    route indicators, next-best comparison, do-nothing table and chart data.
9.  Data sheets: row counts, COUNTIF checks, 2026 fuel AVERAGEIFS, Petaling
    series/age profile, ridership summary and plausibility shares.
10. Template adherence: Demographic_Data reproduces the template's column G
    and zone values; Route_Alternatives headers and formulas match the template.
11. Optional (--soffice): flip dropdowns/inputs in a copy, recalculate via
    LibreOffice headless and confirm the model responds coherently.

Usage (from the repository root):
    python3 -I 2_ProjectRequirements/Excel_Final_Product/verify_model.py \
        --workbook /tmp/recalc/OPTIMA_Decision_Model.xlsx
    # add --soffice /path/to/soffice to run the flip tests
"""

from __future__ import annotations

import argparse
import csv
import math
import shutil
import statistics
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
ROOT = next((p for p in [HERE, *HERE.parents] if (p / "1_DataSets").is_dir()), HERE)
DATA_DIR = ROOT / "1_DataSets" / "5_ProcessedData" / "2_UsefulData"
RAW_DIR = ROOT / "1_DataSets"
TEMPLATE = ROOT / "2_ProjectRequirements" / "Excel_Template" / "1_Excel_SDG_Template.xlsx"

FAILS: list[str] = []
CHECKS = 0


def check(cond: bool, msg: str):
    global CHECKS
    CHECKS += 1
    if not cond:
        FAILS.append(msg)


def close(a, b, tol=1e-6) -> bool:
    if isinstance(a, (int, float)) and isinstance(b, (int, float)):
        return abs(a - b) <= tol * max(1.0, abs(b))
    return False


def expect_num(ws, sheet: str, cell: str, expected, tol=1e-6, label: str = ""):
    got = ws[sheet][cell].value
    ok = close(got, expected, tol)
    check(ok, f"{sheet}!{cell} {label}: got {got!r}, expected {expected!r}")
    return got


def expect_str(ws, sheet: str, cell: str, expected, label: str = ""):
    got = ws[sheet][cell].value
    check(got == expected, f"{sheet}!{cell} {label}: got {got!r}, expected {expected!r}")
    return got


def read_csv(name_or_path):
    p = Path(name_or_path)
    if not p.is_absolute():
        p = DATA_DIR / name_or_path
    with open(p, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def roundup(x: float) -> int:
    """Excel ROUNDUP for positive numbers (guards floating-point near-integers)."""
    return int(math.ceil(x - 1e-9))


# --------------------------------------------------------------------------
# Independent Python model
# --------------------------------------------------------------------------
def load_inputs(ws):
    wb = ws
    cells = {
        "fleet_km": "B4", "fleet_L": "B5", "walk_radius": "B8", "density": "B10",
        "gen_rate": "B12", "driver_cost": "B13", "maint_cost": "B14", "bus_capacity": "B15",
        "max_vkm": "B16", "auto_scale": "B17", "norm_method": "B18", "lf_zero_low": "B19",
        "lf_full_low": "B20", "lf_full_high": "B21", "lf_zero_high": "B22",
        "subw_pop": "B23", "subw_density": "B24", "max_lf": "B26", "min_trips": "B27",
        "min_pop": "B28",
    }
    ass = {k: wb["Assumptions"][c].value for k, c in cells.items()}
    # default checks (the brief's required defaults)
    check(ass["fleet_km"] == 5015634 and ass["fleet_L"] == 1181448, "IRDA fleet inputs changed from brief values")
    check(abs(ass["walk_radius"] - 0.4) < 1e-12, "walk radius default not 0.4")
    check(ass["density"] == 4000, "density default not 4000")
    check(abs(ass["gen_rate"] - 0.045) < 1e-12, "generation rate default not 0.045")
    check(ass["driver_cost"] == 100 and abs(ass["maint_cost"] - 0.30) < 1e-12, "driver/maintenance defaults")
    check(ass["bus_capacity"] == 50, "bus capacity default not 50")
    check(ass["max_vkm"] == 200, "max vehicle-km default not 200")
    check(ass["auto_scale"] in ("Yes", "No") and ass["auto_scale"] == "No", "auto-scale default not No")
    check(ass["norm_method"] in ("Min-Max", "Ratio-to-best") and ass["norm_method"] == "Min-Max",
          "normalisation default not Min-Max")
    check(abs(ass["lf_zero_low"] - 0.20) < 1e-12 and abs(ass["lf_full_low"] - 0.50) < 1e-12
          and abs(ass["lf_full_high"] - 0.85) < 1e-12 and abs(ass["lf_zero_high"] - 1.30) < 1e-12,
          "LF trapezoid defaults not 0.20/0.50/0.85/1.30")
    check(abs(ass["subw_pop"] - 0.5) < 1e-12 and abs(ass["subw_density"] - 0.5) < 1e-12,
          "accessibility sub-weight defaults not 50/50")
    check(abs(ass["max_lf"] - 1.0) < 1e-12 and ass["min_trips"] == 24 and ass["min_pop"] == 15000,
          "constraint defaults not 1.0 / 24 / 15,000")

    # derived assumptions recomputed from the raw CSVs
    fuel = read_csv("fuel_price_levels.csv")
    fuel26 = [float(r["diesel_rm_per_litre"]) for r in fuel if r["date"].startswith("2026")]
    ass["diesel_price"] = sum(fuel26) / len(fuel26)
    ass["fuel_economy"] = ass["fleet_km"] / ass["fleet_L"]
    ass["catchment_area"] = math.pi * ass["walk_radius"] ** 2
    ass["pop_per_stop"] = ass["catchment_area"] * ass["density"]
    expect_num(wb, "Assumptions", "B6", ass["fuel_economy"], 1e-9, "fuel efficiency formula")
    expect_num(wb, "Assumptions", "B7", ass["diesel_price"], 1e-9, "AVERAGEIFS diesel 2026")
    expect_num(wb, "Assumptions", "B9", ass["catchment_area"], 1e-9, "catchment area formula")
    expect_num(wb, "Assumptions", "B11", ass["pop_per_stop"], 1e-9, "population per stop formula")
    expect_num(wb, "Assumptions", "B25", 1.0, 1e-12, "sub-weights total")
    expect_str(wb, "Assumptions", "B30", "OK — sub-weights total 100%", "sub-weight check")
    check(len(fuel26) == 51, f"fuel 2026 observations: got {len(fuel26)}, expected 51")

    # Route inputs (distance, stops, benchmark trips)
    routes = {}
    for i, key in enumerate(["A", "B", "C"]):
        r = 12 + i
        routes[key] = (float(wb["Inputs"].cell(row=r, column=3).value),
                       int(wb["Inputs"].cell(row=r, column=4).value),
                       int(wb["Inputs"].cell(row=r, column=5).value))
    return ass, routes


def trap(lf: float, a: dict) -> float:
    if lf <= a["lf_zero_low"]:
        return 0.0
    if lf < a["lf_full_low"]:
        return (lf - a["lf_zero_low"]) / (a["lf_full_low"] - a["lf_zero_low"]) * 100.0
    if lf <= a["lf_full_high"]:
        return 100.0
    if lf < a["lf_zero_high"]:
        return (a["lf_zero_high"] - lf) / (a["lf_zero_high"] - a["lf_full_high"]) * 100.0
    return 0.0


def norm(vals: dict, x: float, lower: bool, method: str) -> float:
    lo, hi = min(vals.values()), max(vals.values())
    if method == "Min-Max":
        if hi == lo:
            return 100.0
        return ((hi - x) if lower else (x - lo)) / (hi - lo) * 100.0
    # Ratio-to-best
    if lower:
        return 100.0 if x == 0 else lo / x * 100.0
    return 100.0 if hi == 0 else x / hi * 100.0


def evaluate(a: dict, routes: dict, weights: tuple, *, fuel_mult=1.0, capacity=None,
             gen_mult=1.0, auto=None, method=None):
    """Run the full model chain for three routes. Returns (data, summary)."""
    cap = a["bus_capacity"] if capacity is None else capacity
    auto = a["auto_scale"] if auto is None else auto
    method = a["norm_method"] if method is None else method
    data = {}
    for k, (dist, stops, btrips) in routes.items():
        pop = stops * a["pop_per_stop"]
        pax = pop * a["gen_rate"] * gen_mult
        if auto == "Yes":
            trips = max(btrips, roundup(pax / (cap * a["lf_full_high"])))
        else:
            trips = btrips
        vkm = dist * trips
        fuel = vkm / a["fuel_economy"]
        fuel_cost = fuel * a["diesel_price"] * fuel_mult
        vehicles = roundup(vkm / a["max_vkm"])
        driver = vehicles * a["driver_cost"]
        maint = vkm * a["maint_cost"]
        op = fuel_cost + driver + maint
        lf = pax / (trips * cap)
        data[k] = dict(dist=dist, stops=stops, bench_trips=btrips, trips=trips, vkm=vkm, fuel=fuel,
                       fuel_cost=fuel_cost, vehicles=vehicles, driver=driver, maint=maint, op=op,
                       pop=pop, pax=pax, lf=lf, fuel_pax=fuel / pax, cost_pax=op / pax,
                       stop_density=stops / dist)
    fp = {k: data[k]["fuel_pax"] for k in data}
    pop = {k: data[k]["pop"] for k in data}
    sd = {k: data[k]["stop_density"] for k in data}
    opv = {k: data[k]["op"] for k in data}
    for k in data:
        d = data[k]
        d["eff_score"] = norm(fp, d["fuel_pax"], True, method)
        d["dem_score"] = trap(d["lf"], a)
        d["acc_score"] = (a["subw_pop"] * norm(pop, d["pop"], False, method)
                          + a["subw_density"] * norm(sd, d["stop_density"], False, method))
        d["cost_score"] = norm(opv, d["op"], True, method)
        d["total"] = sum(w * s for w, s in zip(weights, [d["eff_score"], d["dem_score"], d["acc_score"], d["cost_score"]]))
        d["feasible"] = (d["lf"] <= a["max_lf"] + 1e-12 and d["trips"] >= a["min_trips"]
                         and d["pop"] >= a["min_pop"])
    ordered = sorted(data, key=lambda k: -data[k]["total"])
    for pos, k in enumerate(ordered, start=1):
        data[k]["rank"] = pos
    feas = [k for k in ordered if data[k]["feasible"]]
    rec = feas[0] if feas else None
    runner = feas[1] if len(feas) > 1 else None
    summary = dict(
        rec=rec, rec_score=data[rec]["total"] if rec else None,
        runner=runner, runner_score=data[runner]["total"] if runner else None,
        margin=(data[rec]["total"] - data[runner]["total"]) if runner else None,
        feasible_count=len(feas),
    )
    return data, summary


def base_inputs(wb):
    a, routes = load_inputs(wb)
    weights = tuple(float(wb["Criteria_Weights"].cell(row=4 + i, column=2).value) for i in range(4))
    return a, routes, weights


# --------------------------------------------------------------------------
# Verification blocks
# --------------------------------------------------------------------------
def verify_no_errors(wb):
    errs = []
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, str) and v.startswith("#") and len(v) > 1:
                    errs.append(f"{ws.title}!{c.coordinate}={v}")
                if isinstance(v, str) and v in ("#DIV/0!", "#NAME?", "#REF!", "#VALUE!", "#N/A", "#NUM!"):
                    errs.append(f"{ws.title}!{c.coordinate}={v}")
    check(not errs, "Excel errors found: " + "; ".join(errs[:20]))
    print(f"1. Error scan: {len(errs)} error cells across {len(wb.worksheets)} sheets")


def verify_base(wb):
    a, routes, weights = base_inputs(wb)
    check(all(close(w, exp) for w, exp in zip(weights, (0.30, 0.25, 0.25, 0.20))),
          f"base weights changed: {weights}")
    expect_num(wb, "Criteria_Weights", "B8", 1.0, 1e-12, "weights total")
    expect_str(wb, "Criteria_Weights", "E8", "OK — weights total 100%")

    data, summ = evaluate(a, routes, weights)
    # Derived_Metrics rows 5-7, columns B..S
    colmap = {2: "dist", 3: "stops", 4: "bench_trips", 5: "trips", 6: "vkm", 7: "fuel", 8: "fuel_cost",
              9: "vehicles", 10: "driver", 11: "maint", 12: "op", 13: "pop", 14: "pax", 15: "lf",
              16: "fuel_pax", 17: "cost_pax", 18: "stop_density"}
    for i, k in enumerate(["A", "B", "C"]):
        r = 5 + i
        d = data[k]
        for col, key in colmap.items():
            expect_num(wb, "Derived_Metrics", f"{openpyxl_col(col)}{r}", d[key], 1e-6, f"Derived {k}.{key}")
        expect_str(wb, "Derived_Metrics", f"A{r}", k)
        expect_str(wb, "Derived_Metrics", f"S{r}", "Benchmark")
    # Scores rows 5-7
    for i, k in enumerate(["A", "B", "C"]):
        r = 5 + i
        d = data[k]
        for col, key in zip("BCDE", ["eff_score", "dem_score", "acc_score", "cost_score"]):
            expect_num(wb, "Scores", f"{col}{r}", d[key], 1e-6, f"Score {k}.{key}")
    # Demand and accessibility columns must NOT be identical
    dem = [wb["Scores"][f"C{r}"].value for r in (5, 6, 7)]
    acc = [wb["Scores"][f"D{r}"].value for r in (5, 6, 7)]
    check(any(not close(x, y, 1e-9) for x, y in zip(dem, acc)), "Demand and Accessibility score columns are identical")
    check("OK" in str(wb["Scores"]["A9"].value), f"Scores identical-column check: {wb['Scores']['A9'].value}")
    # Constraints rows 12-14
    for i, k in enumerate(["A", "B", "C"]):
        r = 12 + i
        d = data[k]
        expect_str(wb, "Constraints", f"L{r}", "Yes" if d["feasible"] else "No", f"Feasible {k}")
        expect_num(wb, "Constraints", f"B{r}", d["lf"], 1e-6, f"Constraint LF {k}")
        expect_num(wb, "Constraints", f"E{r}", d["trips"], 0, f"Constraint trips {k}")
        expect_num(wb, "Constraints", f"H{r}", d["pop"], 1e-6, f"Constraint pop {k}")
    # Results rows 6-8
    for i, k in enumerate(["A", "B", "C"]):
        r = 6 + i
        d = data[k]
        for col, key in zip("BCDE", ["eff_score", "dem_score", "acc_score", "cost_score"]):
            pass
        for col, sc_key, w in zip("BCDE", ["eff_score", "dem_score", "acc_score", "cost_score"], weights):
            expect_num(wb, "Results", f"{col}{r}", w * d[sc_key], 1e-6, f"Result contribution {k}.{col}")
        expect_num(wb, "Results", f"F{r}", d["total"], 1e-6, f"Result total {k}")
        expect_num(wb, "Results", f"G{r}", d["rank"], 0, f"Result rank {k}")
        expect_str(wb, "Results", f"H{r}", "Yes" if d["feasible"] else "No", f"Result feasible {k}")
        status = "RECOMMENDED" if k == summ["rec"] else ("Feasible" if d["feasible"] else "Infeasible")
        expect_str(wb, "Results", f"J{r}", status, f"Result status {k}")
    expect_str(wb, "Results", "C11", summ["rec"] or "No feasible route", "recommended route")
    if summ["rec"]:
        expect_num(wb, "Results", "F11", summ["rec_score"], 1e-6, "recommended score")
    expect_str(wb, "Results", "C12", summ["runner"] or "—", "runner-up")
    if summ["runner"]:
        expect_num(wb, "Results", "F12", summ["runner_score"], 1e-6, "runner-up score")
        expect_num(wb, "Results", "C13", summ["margin"], 1e-6, "margin")
    expect_num(wb, "Results", "C14", summ["feasible_count"], 0, "feasible count")
    expected_summary = (f"Route {summ['rec']} is the highest-ranked of {summ['feasible_count']} feasible alternative(s), "
                        f"with a weighted score of {summ['rec_score']:.2f} out of 100.")
    expect_str(wb, "Results", "C15", expected_summary, "status summary")
    print(f"2. Base model: recommended Route {summ['rec']} ({summ['rec_score']:.4f}); "
          f"runner-up {summ['runner']} ({summ['runner_score']:.4f}); feasible {summ['feasible_count']}/3")
    for k in ("A", "B", "C"):
        d = data[k]
        print(f"     {k}: total={d['total']:.3f}  eff={d['eff_score']:.2f}  demand={d['dem_score']:.2f}  "
              f"acc={d['acc_score']:.2f}  cost={d['cost_score']:.2f}  LF={d['lf']:.3f}  feasible={d['feasible']}")
    return a, routes, weights, data, summ


def openpyxl_col(n: int) -> str:
    s = ""
    while n:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def verify_whatif(wb, a, routes, weights):
    # scenario definitions from the workbook (as computed)
    scen = []
    for i in range(11):
        r = 7 + i
        w = tuple(float(wb["What_If"].cell(row=r, column=c).value) for c in (4, 5, 6, 7))
        fuel = float(wb["What_If"].cell(row=r, column=8).value)
        cap = float(wb["What_If"].cell(row=r, column=9).value)
        gen = float(wb["What_If"].cell(row=r, column=10).value)
        auto = wb["What_If"].cell(row=r, column=11).value
        method = wb["What_If"].cell(row=r, column=12).value
        check(abs(sum(w) - 1.0) < 1e-9, f"Scenario {i + 1} weights sum {sum(w)}")
        scen.append(dict(weights=w, fuel=fuel, cap=cap, gen=gen, auto=auto, method=method))
    base_data, base_sum = evaluate(a, routes, weights)
    expected = []
    headers = {
        16: "pop", 17: "pax", 18: "trips", 19: "vkm", 20: "fuel", 21: "fuel_cost", 22: "vehicles",
        23: "driver", 24: "maint", 25: "op", 26: "lf", 27: "fuel_pax", 28: "stop_density",
        29: "eff_score", 30: "dem_score", 31: "acc_score", 32: "cost_score", 33: "total",
        34: "rank", 36: "feasible_score",
    }
    for i, s in enumerate(scen):
        d, sm = evaluate(a, routes, s["weights"], fuel_mult=s["fuel"], capacity=s["cap"],
                         gen_mult=s["gen"], auto=s["auto"], method=s["method"])
        expected.append((d, sm))
        for j, k in enumerate(["A", "B", "C"]):
            r = 21 + 3 * i + j
            dk = d[k]
            for col, key in headers.items():
                val = dk.get(key)
                if key == "feasible_score":
                    val = dk["total"] if dk["feasible"] else -1
                expect_num(wb, "What_If", f"{openpyxl_col(col)}{r}", val, 1e-6, f"WhatIf sc{i + 1} {k}.{key}")
            expect_str(wb, "What_If", f"C{r}", k)
            expect_str(wb, "What_If", f"AI{r}", "Yes" if dk["feasible"] else "No")
            status = ("BEST FEASIBLE" if k == sm["rec"] else ("Feasible" if dk["feasible"] else "Infeasible"))
            expect_str(wb, "What_If", f"AK{r}", status)
        # summary rows
        sr = 57 + i
        expect_str(wb, "What_If", f"C{sr}", sm["rec"] or "No feasible route")
        if sm["rec"]:
            expect_num(wb, "What_If", f"D{sr}", sm["rec_score"], 1e-6)
        if sm["runner"]:
            expect_str(wb, "What_If", f"E{sr}", sm["runner"])
            expect_num(wb, "What_If", f"F{sr}", sm["runner_score"], 1e-6)
            expect_num(wb, "What_If", f"G{sr}", sm["margin"], 1e-6)
        else:
            expect_str(wb, "What_If", f"E{sr}", "—")
        changed = "Yes" if (sm["rec"] != base_sum["rec"]) else "No"
        expect_str(wb, "What_If", f"H{sr}", changed, f"scenario {i + 1} changed")
    n_unchanged = sum(1 for i in range(11) if expected[i][1]["rec"] == base_sum["rec"])
    expected_verdict = (f"Winner is unchanged in {n_unchanged} of 11 scenarios (base winner: Route {base_sum['rec']}; "
                        f"{11 - n_unchanged} scenario(s) changed the winner).")
    expect_str(wb, "What_If", "B68", expected_verdict, "robustness verdict")
    expect_str(wb, "What_If", "A69", "OK — Base scenario matches the Results recommendation.", "base check")
    print(f"3. What_If: {len(scen)} scenarios checked; {expected_verdict}")

    # ---- cost-weight sweep ---------------------------------------------
    base_scores = base_data
    def sweep_winner(cost_w):
        factor = (1 - cost_w) / (1 - weights[3])
        ws_ = (weights[0] * factor, weights[1] * factor, weights[2] * factor, cost_w)
        totals = {k: sum(w * s for w, s in zip(ws_, [base_scores[k]["eff_score"], base_scores[k]["dem_score"],
                                                     base_scores[k]["acc_score"], base_scores[k]["cost_score"]]))
                  for k in "ABC"}
        feas = [k for k in sorted(totals, key=lambda k: -totals[k]) if base_scores[k]["feasible"]]
        return totals, (feas[0] if feas else None)

    tip_expected = "No change in range"
    for k in range(13):
        cw = k * 0.05
        totals, winner = sweep_winner(cw)
        r = 73 + k
        expect_num(wb, "What_If", f"A{r}", cw, 1e-9)
        for col, key in zip("FGH", "ABC"):
            expect_num(wb, "What_If", f"{col}{r}", totals[key], 1e-6)
        expect_str(wb, "What_If", f"L{r}", f"Route {winner}" if winner else "No feasible route")
        diff = "Yes" if winner != base_sum["rec"] else "No"
        expect_str(wb, "What_If", f"M{r}", diff)
        if diff == "Yes" and tip_expected == "No change in range":
            tip_expected = cw
    got_tip = wb["What_If"]["E87"].value
    if tip_expected == "No change in range":
        check(got_tip == "No change in range", f"tipping point: got {got_tip!r}, expected 'No change in range'")
    else:
        check(close(got_tip, tip_expected, 1e-9), f"tipping point: got {got_tip!r}, expected {tip_expected}")
    print(f"4. Cost-weight sweep: 13 steps checked; tipping point = {got_tip}")
    return scen, expected


def verify_sdg(wb, a, routes, weights, data, summ):
    # existing-feeder baseline medians from the CSV
    feeders = read_csv("feeder_benchmark.csv")
    vals = {k: [] for k in ["fuel_pax", "vkm_1000", "cost_pax", "pop_l", "pax_vkm", "pop_vkm"]}
    helper_rows = []
    for i, row in enumerate(feeders):
        trips = float(row["trips_per_day"])
        stops = float(row["num_stops"])
        dist = float(row["distance_km"])
        vkm = dist * trips
        fuel = vkm / a["fuel_economy"]
        pop = stops * a["pop_per_stop"]
        pax = pop * a["gen_rate"]
        vehicles = roundup(vkm / a["max_vkm"])
        op = fuel * a["diesel_price"] + vehicles * a["driver_cost"] + vkm * a["maint_cost"]
        rec = dict(vkm=vkm, fuel=fuel, pop=pop, pax=pax, vehicles=vehicles, op=op,
                   fuel_pax=fuel / pax, vkm_1000=vkm / pop * 1000, cost_pax=op / pax,
                   pop_l=pop / fuel, pax_vkm=pax / vkm, pop_vkm=pop / vkm)
        helper_rows.append(rec)
        for k in vals:
            vals[k].append(rec[k])
    medians = {k: statistics.median(v) for k, v in vals.items()}

    # Data_Feeders helper columns G..R for every row (cols 7..18)
    keys = ["vkm", "fuel", "pop", "pax", "vehicles", "op", "fuel_pax", "vkm_1000", "cost_pax",
            "pop_l", "pax_vkm", "pop_vkm"]
    for i, rec in enumerate(helper_rows):
        r = 12 + i
        for j, key in enumerate(keys):
            col = 7 + j
            expect_num(wb, "Data_Feeders", f"{openpyxl_col(col)}{r}", rec[key], 1e-6, f"Feeder {i + 1}.{key}")
    # median block rows 106-111
    med_keys = ["fuel_pax", "vkm_1000", "cost_pax", "pop_l", "pax_vkm", "pop_vkm"]
    for i, key in enumerate(med_keys):
        expect_num(wb, "Data_Feeders", f"D{106 + i}", medians[key], 1e-6, f"Feeder median {key}")
    expect_num(wb, "Data_Feeders", "B114", len(feeders), 0, "baseline route count")

    # SDG main table rows 13-30
    ind_keys = ["fuel_pax", "vkm_1000", "cost_pax", "pop_l", "pax_vkm", "pop_vkm"]
    for ri, rk in enumerate(["A", "B", "C"]):
        d = data[rk]
        rv = {
            "fuel_pax": d["fuel_pax"],
            "vkm_1000": d["vkm"] / d["pop"] * 1000,
            "cost_pax": d["cost_pax"],
            "pop_l": d["pop"] / d["fuel"],
            "pax_vkm": d["pax"] / d["vkm"],
            "pop_vkm": d["pop"] / d["vkm"],
        }
        for j, key in enumerate(ind_keys):
            r = 13 + ri * 6 + j
            expect_num(wb, "SDG_12_2", f"E{r}", medians[key], 1e-6, f"SDG baseline {rk}.{key}")
            expect_num(wb, "SDG_12_2", f"F{r}", rv[key], 1e-6, f"SDG route value {rk}.{key}")
            expect_num(wb, "SDG_12_2", f"G{r}", rv[key] - medians[key], 1e-6)
            expect_num(wb, "SDG_12_2", f"H{r}", (rv[key] - medians[key]) / medians[key], 1e-6)
            direction = wb["SDG_12_2"][f"D{r}"].value
            delta = rv[key] - medians[key]
            if abs(delta) < 1e-9:
                exp_flag = "No change"
            elif direction == "Lower is better":
                exp_flag = "Improved" if delta < 0 else "Worse"
            else:
                exp_flag = "Improved" if delta > 0 else "Worse"
            expect_str(wb, "SDG_12_2", f"I{r}", exp_flag)
            expect_str(wb, "SDG_12_2", f"J{r}", "Weak — model-based estimate")

    # next-best table rows 34-39
    rec, runner = summ["rec"], summ["runner"]
    rv_by_route = {}
    for rk in "ABC":
        d = data[rk]
        rv_by_route[rk] = {"fuel_pax": d["fuel_pax"], "vkm_1000": d["vkm"] / d["pop"] * 1000,
                           "cost_pax": d["cost_pax"], "pop_l": d["pop"] / d["fuel"],
                           "pax_vkm": d["pax"] / d["vkm"], "pop_vkm": d["pop"] / d["vkm"]}
    for j, key in enumerate(ind_keys):
        r = 34 + j
        nb = rv_by_route[runner][key]
        rc = rv_by_route[rec][key]
        expect_num(wb, "SDG_12_2", f"D{r}", nb, 1e-6, f"Next-best value {key}")
        expect_num(wb, "SDG_12_2", f"E{r}", rc, 1e-6, f"Recommended value {key}")
        expect_num(wb, "SDG_12_2", f"F{r}", rc - nb, 1e-6)
        expect_num(wb, "SDG_12_2", f"G{r}", (rc - nb) / nb, 1e-6)
    # do-nothing table rows 43-45
    for i, rk in enumerate("ABC"):
        r = 43 + i
        d = data[rk]
        expect_num(wb, "SDG_12_2", f"B{r}", d["pop"], 1e-6)
        expect_num(wb, "SDG_12_2", f"C{r}", d["pax"], 1e-6)
        expect_num(wb, "SDG_12_2", f"D{r}", d["fuel"], 1e-6)
        expect_num(wb, "SDG_12_2", f"E{r}", d["op"], 1e-6)
        expect_num(wb, "SDG_12_2", f"F{r}", d["pop"], 1e-6)
        expect_num(wb, "SDG_12_2", f"G{r}", d["fuel"], 1e-6)
    # chart data rows 50-55
    for j, key in enumerate(ind_keys):
        r = 50 + j
        expect_num(wb, "SDG_12_2", f"C{r}", 1.0, 1e-9)
        for i, rk in enumerate("ABC"):
            expect_num(wb, "SDG_12_2", f"{openpyxl_col(4 + i)}{r}", rv_by_route[rk][key] / medians[key], 1e-6)
        check(bool(wb["SDG_12_2"][f"G{r}"].value), f"SDG chart short label missing at G{r}")
    print(f"5. SDG_12_2: medians from {len(feeders)} feeder routes and all 18 indicator rows match; "
          f"next-best ({runner}) and do-nothing tables match")
    return medians


def verify_data(wb):
    # Data_Gap
    gap = read_csv("station_gap.csv")
    df_gap = sum(1 for r in gap if r["is_gap"] == "YES")
    expect_num(wb, "Data_Gap", "B6", len(gap), 0, "station rows")
    expect_num(wb, "Data_Gap", "B11", len(gap), 0, "COUNT total")
    expect_num(wb, "Data_Gap", "B12", df_gap, 0, "COUNTIF gaps")
    expect_num(wb, "Data_Gap", "B13", 590, 0, "Kwasa nearest stop")
    expect_num(wb, "Data_Gap", "B14", 0, 0, "Kwasa feeders")
    expect_str(wb, "Data_Gap", "B16", "YES", "Kwasa gap flag")
    check(len(gap) == 147 and df_gap == 13, f"gap counts {len(gap)} / {df_gap}")
    kw = next(r for r in gap if r["station"].upper() == "KWASA DAMANSARA")
    kw_row = 18 + gap.index(kw)
    expect_num(wb, "Data_Gap", f"F{kw_row}", 590, 0)
    expect_str(wb, "Data_Gap", f"H{kw_row}", "YES")
    # Data_Feeders count
    expect_num(wb, "Data_Feeders", "B6", 91, 0, "feeder rows")
    expect_num(wb, "Data_Feeders", "B6", 91, 0)
    # Data_Fuel
    fuel = read_csv("fuel_price_levels.csv")
    f26 = [float(r["diesel_rm_per_litre"]) for r in fuel if r["date"].startswith("2026")]
    expect_num(wb, "Data_Fuel", "B6", len(fuel), 0, "fuel rows")
    expect_num(wb, "Data_Fuel", "G4", sum(f26) / len(f26), 1e-9, "2026 mean AVERAGEIFS")
    expect_num(wb, "Data_Fuel", "G5", len(f26), 0, "2026 n")
    expect_num(wb, "Data_Fuel", "G6", len(fuel), 0, "all n")
    check(len(fuel) == 492, f"fuel rows {len(fuel)}")
    # Data_Population
    pop = read_csv("population_target.csv")
    pet = [(r["date"][:4], float(r["population_thousands"])) for r in pop if r["district"] == "Petaling"]
    for i, (yr, val) in enumerate(sorted(pet)):
        expect_num(wb, "Data_Population", f"B{12 + i}", val, 1e-9)
    expect_num(wb, "Data_Population", "B18", 2382.0, 1e-9, "Petaling 2026")
    expect_num(wb, "Data_Population", "B46", 2381.9, 1e-9, "age total")
    expect_num(wb, "Data_Population", "B43", 443.4, 1e-9, "0-14 total")
    expect_num(wb, "Data_Population", "B45", 222.7, 1e-9, "65+ total")
    expect_num(wb, "Data_Population", "C43", 443.4 / 2382.0, 1e-9, "0-14 share")
    expect_num(wb, "Data_Population", "C45", 222.7 / 2382.0, 1e-9, "65+ share")
    # Data_Ridership
    rid = read_csv("ridership_summary.csv")
    expect_num(wb, "Data_Ridership", "D19", 264913.6, 1e-6, "Kajang 2026 mean")
    expect_num(wb, "Data_Ridership", "D24", 163557.6, 1e-6, "Putrajaya 2026 mean")
    a, routes, weights = base_inputs(wb)
    data, _ = evaluate(a, routes, weights)
    for i, k in enumerate("ABC"):
        r = 29 + i
        d = data[k]
        expect_num(wb, "Data_Ridership", f"B{r}", d["pax"], 1e-6, f"Ridership plausibility pax {k}")
        expect_num(wb, "Data_Ridership", f"D{r}", d["pax"] / 264913.6, 1e-9)
        expect_num(wb, "Data_Ridership", f"F{r}", d["pax"] / 163557.6, 1e-9)
        expect_num(wb, "Data_Ridership", f"G{r}", max(d["pax"] / 264913.6, d["pax"] / 163557.6), 1e-9)
    print(f"6. Data sheets: gap {len(gap)}/{df_gap}; feeders 91; fuel {len(fuel)} (2026 mean {sum(f26)/len(f26):.4f}, n={len(f26)}); "
          f"Petaling 7 years; ridership {len(rid)} rows")


def verify_template(wb):
    tpl = load_workbook(TEMPLATE, data_only=True)
    td = tpl["Demographic_Data"]
    tpl_rows = [[c.value for c in row] for row in td.iter_rows(min_row=1, max_row=13, max_col=7)]
    headers = [c.value for c in wb["Demographic_Data"][5]]
    check(headers == tpl_rows[0], f"Demographic_Data headers differ: {headers} vs {tpl_rows[0]}")
    max_pax = max(r[2] for r in tpl_rows[1:])
    for i, row in enumerate(tpl_rows[1:]):
        rr = 6 + i
        for j in range(6):
            got = wb["Demographic_Data"].cell(row=rr, column=1 + j).value
            check(got == row[j], f"Demographic_Data {rr},{1 + j}: {got!r} vs template {row[j]!r}")
        got_g = wb["Demographic_Data"].cell(row=rr, column=7).value
        exp_g = round(row[2] / max_pax * 100, 1)
        check(abs(got_g - row[2] / max_pax * 100) < 1e-9, f"Passenger_Demand_Index {rr}: {got_g} vs {exp_g}")
        check(round(got_g, 1) == exp_g, f"Template G mismatch at {rr}: {round(got_g,1)} vs {exp_g}")
    # verification block
    expect_num(wb, "Demographic_Data", "B36", 12, 0, "zones matching")
    expect_num(wb, "Demographic_Data", "B37", 0.0, 1e-9, "sum abs diff")
    # Route_Alternatives
    tpl_ra = [[c.value for c in row] for row in tpl["Route_Alternatives"].iter_rows(min_row=1, max_row=1, max_col=9)]
    ra_headers = [wb["Route_Alternatives"].cell(row=4, column=1 + i).value for i in range(9)]
    check(ra_headers == tpl_ra[0], f"Route_Alternatives headers differ: {ra_headers} vs {tpl_ra[0]}")
    a, routes, weights = base_inputs(wb)
    data, _ = evaluate(a, routes, weights)
    for i, k in enumerate("ABC"):
        rr = 5 + i
        d = data[k]
        expected = [k, d["dist"], d["stops"], d["pop"], d["pax"], d["fuel"], d["op"], d["fuel_pax"], d["cost_pax"]]
        for j, exp in enumerate(expected):
            got = wb["Route_Alternatives"].cell(row=rr, column=1 + j).value
            if isinstance(exp, str):
                check(got == exp, f"Route_Alternatives {rr},{1+j}: {got!r} vs {exp!r}")
            else:
                check(close(got, exp, 1e-6), f"Route_Alternatives {rr},{1+j}: {got!r} vs {exp!r}")
    print("7. Template: Demographic_Data 12 zones + column G reproduce the template; Route_Alternatives headers/cells match")


import os


def recalc(soffice: str, src: Path, outdir: Path) -> Path:
    outdir.mkdir(parents=True, exist_ok=True)
    target = outdir / src.name
    if target.exists():
        target.unlink()
    # Reuse a persistent LibreOffice profile when provided (new profiles can
    # fail first-run initialisation in some headless AppImage builds).
    profile = os.environ.get("OPTIMA_LO_PROFILE", "/tmp/opencode/lo_profile")
    cmd = [soffice, f"-env:UserInstallation=file://{profile}", "--headless", "--norestore",
           "--convert-to", "xlsx", "--outdir", str(outdir), str(src)]
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
    if not target.exists():
        raise RuntimeError(f"LibreOffice did not produce {target}: {res.stdout}\n{res.stderr}")
    return target


def verify_flips(workbook: Path, soffice: str, base_wb):
    """Flip dropdowns/inputs in copies, recalculate and check the model responds."""
    with tempfile.TemporaryDirectory(prefix="optima_flips_") as td:
        td = Path(td)
        base_a, base_routes, base_weights = base_inputs(base_wb)
        base_data, base_sum = evaluate(base_a, base_routes, base_weights)

        def run_variant(name, mutate):
            wb = load_workbook(workbook, data_only=False)
            mutate(wb)
            src = td / f"{name}.xlsx"
            wb.save(src)
            outdir = td / name
            rec = recalc(soffice, src, outdir)
            return load_workbook(rec, data_only=True)

        # (a) Ratio-to-best
        wb1 = run_variant("ratio", lambda w: w["Assumptions"].__setitem__("B18", "Ratio-to-best"))
        d1, s1 = evaluate(base_a, base_routes, base_weights, method="Ratio-to-best")
        check(s1["rec"] == wb1["Results"]["C11"].value, "flip Ratio-to-best: recommended route mismatch")
        check(close(wb1["Results"]["F11"].value, s1["rec_score"], 1e-6), "flip Ratio-to-best: score mismatch")
        check(any(not close(wb1["Scores"][f"B{r}"].value, base_data["A"]["eff_score"], 1e-9) for r in (5, 6, 7)),
              "flip Ratio-to-best: efficiency scores did not change")
        check(not close(wb1["Results"]["F11"].value, base_sum["rec_score"], 1e-6),
              "flip Ratio-to-best: recommended score did not change from base")
        print(f"   flip a) Ratio-to-best → recommendation Route {wb1['Results']['C11'].value} "
              f"({wb1['Results']['F11'].value:.2f}); scores changed: OK")

        # (b) Auto-scale trips = Yes
        wb2 = run_variant("autoscale", lambda w: w["Assumptions"].__setitem__("B17", "Yes"))
        d2, s2 = evaluate(base_a, base_routes, base_weights, auto="Yes")
        check(s2["rec"] == wb2["Results"]["C11"].value, "flip auto-scale: recommended route mismatch")
        check(close(wb2["Results"]["F11"].value, s2["rec_score"], 1e-6), "flip auto-scale: score mismatch")
        check(wb2["Derived_Metrics"]["E6"].value == d2["B"]["trips"], f"flip auto-scale trips B: {wb2['Derived_Metrics']['E6'].value} vs {d2['B']['trips']}")
        check(wb2["Derived_Metrics"]["S6"].value == "Auto-scaled", "flip auto-scale: trips source label not updated")
        check(wb2["Constraints"]["L13"].value == "Yes", "flip auto-scale: B feasibility should be Yes")
        print(f"   flip b) Auto-scale=Yes → B trips={wb2['Derived_Metrics']['E6'].value}, "
              f"recommended Route {wb2['Results']['C11'].value} ({wb2['Results']['F11'].value:.2f}); OK")

        # (c) Bus capacity = 80
        wb3 = run_variant("cap80", lambda w: w["Assumptions"].__setitem__("B15", 80))
        d3, s3 = evaluate(base_a, base_routes, base_weights, capacity=80)
        check(s3["rec"] == "B" and wb3["Results"]["C11"].value == "B", f"flip capacity 80: expected B, got {wb3['Results']['C11'].value}")
        check(close(wb3["Results"]["F11"].value, s3["rec_score"], 1e-6), "flip capacity 80: score mismatch")
        check(wb3["Constraints"]["L13"].value == "Yes", "flip capacity 80: B should become feasible")
        check(wb3["What_If"]["C64"].value == "B", "flip capacity 80: scenario 8 should match Results")
        print(f"   flip c) Bus capacity=80 → recommendation Route {wb3['Results']['C11'].value} "
              f"({wb3['Results']['F11'].value:.2f}); B feasible; matches scenario 8; OK")

        # (d) Weights total != 100% → check turns to ERROR
        def mutate_weights(w):
            w["Criteria_Weights"]["B4"] = 0.40
        wb4 = run_variant("badweights", mutate_weights)
        check("ERROR" in str(wb4["Criteria_Weights"]["E8"].value), f"bad weights check: {wb4['Criteria_Weights']['E8'].value}")
        check(close(wb4["Criteria_Weights"]["B8"].value, 1.10, 1e-9), "bad weights total should be 1.10")
        # conditional formatting rule on the check exists in the source file
        wbs = load_workbook(workbook, data_only=False)
        cf = wbs["Criteria_Weights"].conditional_formatting
        cf_text = str([(str(rng.sqref), [r.formula for r in rules]) for rng, rules in cf._cf_rules.items()])
        check("B8" in cf_text and "ROUND($B$8,6)<>1" in cf_text, "CF red rule on weights check missing")
        # independent expectation with the modified weights
        d4, s4 = evaluate(base_a, base_routes, (0.40, 0.25, 0.25, 0.20))
        check(wb4["Results"]["C11"].value == (s4["rec"] or "No feasible route"),
              f"bad weights: recommendation {wb4['Results']['C11'].value} vs {s4['rec']}")
        print(f"   flip d) Weights total 110% → check='{wb4['Criteria_Weights']['E8'].value}', total={wb4['Criteria_Weights']['B8'].value:.2f}, "
              f"CF red rule present; OK")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--workbook", required=True, help="recalculated workbook with cached values")
    ap.add_argument("--soffice", default=None, help="path to soffice/AppRun for flip tests")
    args = ap.parse_args()
    path = Path(args.workbook)
    wb = load_workbook(path, data_only=True)

    verify_no_errors(wb)
    a, routes, weights, data, summ = verify_base(wb)
    scen, expected = verify_whatif(wb, a, routes, weights)
    verify_sdg(wb, a, routes, weights, data, summ)
    verify_data(wb)
    verify_template(wb)

    if args.soffice:
        orig = HERE / "OPTIMA_Decision_Model.xlsx"
        print("8. Flip tests via LibreOffice headless")
        verify_flips(orig, args.soffice, wb)
    else:
        print("8. Flip tests skipped (pass --soffice to run)")

    print()
    print(f"Checks run: {CHECKS}")
    if FAILS:
        print(f"FAILED — {len(FAILS)} problem(s):")
        for f in FAILS[:60]:
            print("  •", f)
        sys.exit(1)
    print("ALL CHECKS PASSED — independent Python recomputation matches the recalculated workbook.")


if __name__ == "__main__":
    main()
