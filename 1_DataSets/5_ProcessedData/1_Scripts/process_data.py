#!/usr/bin/env python3
"""
OPTIMA — Data Processing Script
===============================

Turns raw datasets in 1_DataSets/ into analysis-ready CSV files in
5_ProcessedData/, ready to be consumed by the Excel decision model.

Outputs (written to 5_ProcessedData/2_UsefulData/):
  1. fuel_price_levels.csv  — weekly diesel prices, 'level' rows only
                              (the raw file also contains 'change_weekly'
                              rows which are PRICE CHANGES, not prices —
                              they must be filtered out or averages break)
  2. population_target.csv  — population for the project's target
                              districts, total figures only
                              (sex=both, age=overall, ethnicity=overall,
                              otherwise every district is double-counted)
  3. feeder_benchmark.csv   — one row per existing MRT feeder route:
                              trips per day, stop count, route distance.
                              Used to benchmark the proposed A/B/C routes.
  4. station_gap.csv        — every MRT/LRT station with its feeder count,
                              nearest Rapid KL bus stop, and a gap flag.
                              Documents WHY Kwasa Damansara was chosen.
  5. ridership_summary.csv  — annual mean daily ridership for the two MRT
                              lines that serve Kwasa Damansara
                              (rail_mrt_kajang, rail_mrt_pjy). Blank daily
                              cells are skipped, never treated as zero.

Usage:
    python3 process_data.py
    (paths are resolved from this file's location, so it can be run
     from any working directory)

Standard library only — no pandas required.
"""

import csv
import math
import re
from collections import Counter, defaultdict
from pathlib import Path

# --------------------------------------------------------------------------
# Paths — resolved by searching UPWARD from this script, so the script
# keeps working no matter how deep it is nested (or if it gets moved).
# --------------------------------------------------------------------------
HERE = Path(__file__).resolve().parent

# Project root = nearest ancestor folder containing "1_DataSets/"
BASE = HERE
while BASE.name != "1_DataSets" and BASE != BASE.parent:
    BASE = BASE.parent
if BASE.name != "1_DataSets":
    raise SystemExit("ERROR: '1_DataSets' folder not found above this script.")
BASE = BASE.parent                                  # one level above 1_DataSets

DATASETS = BASE / "1_DataSets"
GTFS_BUS = DATASETS / "2_GTFS" / "gtfs_rapid_bus_kl"
GTFS_FEEDER = DATASETS / "2_GTFS" / "gtfs_rapid_bus_mrtfeeder"
GTFS_RAIL = DATASETS / "2_GTFS" / "gtfs_rapid_rail_kl"

# Output folder = "2_UsefulData" inside the nearest ancestor named
# "5_ProcessedData". Created automatically if it does not exist yet.
PROCESSED_ROOT = next(
    (p for p in [HERE, *HERE.parents] if p.name == "5_ProcessedData"),
    HERE,
)
OUT_DIR = PROCESSED_ROOT / "2_UsefulData"
OUT_DIR.mkdir(parents=True, exist_ok=True)   # make the folder if missing

# Districts relevant to the Greater KL study area.
# NOTE: DOSM spells it "Ulu Langat", not "Hulu Langat" — match DOSM's
# spelling or these rows silently disappear.
TARGET_DISTRICTS = {
    "Petaling",
    "Gombak",
    "Klang",
    "Ulu Langat",
    "W.P. Kuala Lumpur",
}

# Feeder headsigns sometimes use a nickname for a station; map the
# nickname to the rail stop's official name (after normalisation).
STATION_ALIASES = {
    "TTDI": "TAMANTUNDRISMAIL",   # headsigns say "TTDI", rail stop says "TAMAN TUN DR ISMAIL"
}

WALK_THRESHOLD_M = 500   # "walkable distance" to a bus stop


# --------------------------------------------------------------------------
# Small helpers
# --------------------------------------------------------------------------
def haversine_m(lat1, lon1, lat2, lon2):
    """Distance in metres between two GPS coordinates."""
    r = 6_371_000
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dphi = math.radians(lat2 - lat1)
    dlam = math.radians(lon2 - lon1)
    a = math.sin(dphi / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dlam / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def normalize(name):
    """'Taman Tun Dr Ismail' -> 'TAMANTUNDRISMAIL' for fuzzy matching."""
    return re.sub(r"[^A-Z0-9]", "", name.upper())


def read_csv(path):
    """Read a GTFS/CSV file into a list of dicts."""
    with open(path, newline="", encoding="utf-8-sig") as f:
        return list(csv.DictReader(f))


def write_csv(path, header, rows):
    """Write a list of rows to CSV and return the row count."""
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(header)
        writer.writerows(rows)
    return len(rows)


def extract_station(headsign):
    """
    Pull the station name out of a feeder trip_headsign.
    Handles both orders:  'MRT SURIAN - SEK 11 KOTA DAMANSARA'
                          'DESA SRI HARTAMAS - MRT SEMANTAN'
    Returns a normalised key, or None if no station found.
    """
    m = re.search(r"\b(?:MRT|LRT)\s+([A-Z0-9 .'/&]+?)(?:\s+PINTU [AB])?(?:\s+-|$)", headsign)
    if not m:
        m = re.search(r"-\s+(?:MRT|LRT)\s+([A-Z0-9 .'/&]+)$", headsign)
    if not m:
        return None
    key = normalize(m.group(1))
    return STATION_ALIASES.get(key, key)


# --------------------------------------------------------------------------
# Output 1 — fuel price levels only
# --------------------------------------------------------------------------
def build_fuel_prices():
    """Filter fuelprice.csv down to actual price levels (not weekly changes)."""
    rows = []
    for row in read_csv(DATASETS / "4_OperationData" / "fuelprice.csv"):
        if row["series_type"] == "level" and row.get("diesel"):
            rows.append([row["date"], row["diesel"]])
    rows.sort(key=lambda r: r[0])
    return write_csv(OUT_DIR / "fuel_price_levels.csv", ["date", "diesel_rm_per_litre"], rows)


# --------------------------------------------------------------------------
# Output 2 — population totals for target districts
# --------------------------------------------------------------------------
def build_population():
    """
    Filter population_district.csv to one row per district per year:
    sex=both, age=overall, ethnicity=overall (avoids double counting),
    target districts only.
    """
    rows = []
    for row in read_csv(DATASETS / "3_Population" / "population_district.csv"):
        if (
            row["district"] in TARGET_DISTRICTS
            and row["sex"] == "both"
            and row["age"] == "overall"
            and row["ethnicity"] == "overall"
        ):
            rows.append([row["state"], row["district"], row["date"], row["population"]])
    rows.sort(key=lambda r: (r[1], r[2]))
    return write_csv(
        OUT_DIR / "population_target.csv",
        ["state", "district", "date", "population_thousands"],
        rows,
    )


# --------------------------------------------------------------------------
# Output 3 — existing-feeder benchmark
# --------------------------------------------------------------------------
def polyline_length_m(points):
    """Total length in metres of an ordered list of (lat, lon) points."""
    total = 0.0
    for (lat1, lon1), (lat2, lon2) in zip(points, points[1:]):
        total += haversine_m(lat1, lon1, lat2, lon2)
    return total


def build_feeder_benchmark():
    """
    Summarise every existing MRT feeder route:
      - station it serves (parsed from trip_headsign)
      - trips per day      (largest trip count among its service patterns
                            — i.e. a typical operating day)
      - number of stops    (distinct stops used by any trip)
      - distance km        (mean length of its shape polylines)
    """
    routes = {r["route_id"]: r for r in read_csv(GTFS_FEEDER / "routes.txt")}
    trips = read_csv(GTFS_FEEDER / "trips.txt")

    # trip_id -> ordered stop ids
    stops_by_trip = defaultdict(list)
    for row in read_csv(GTFS_FEEDER / "stop_times.txt"):
        stops_by_trip[row["trip_id"]].append(row["stop_id"])

    # shape_id -> ordered (lat, lon) points
    shapes = defaultdict(list)
    for row in read_csv(GTFS_FEEDER / "shapes.txt"):
        try:
            shapes[row["shape_id"]].append(
                (int(row["shape_pt_sequence"]), float(row["shape_pt_lat"]), float(row["shape_pt_lon"]))
            )
        except (KeyError, ValueError):
            continue
    shapes = {
        sid: [(lat, lon) for _, lat, lon in sorted(pts)] for sid, pts in shapes.items()
    }

    # ---- group per route -------------------------------------------------
    trips_per_service = defaultdict(Counter)     # route_id -> service_id -> trip count
    stops_per_route = defaultdict(set)           # route_id -> {stop_id}
    shapes_per_route = defaultdict(set)          # route_id -> {shape_id}
    stations_per_route = defaultdict(Counter)    # route_id -> station key -> count

    for t in trips:
        rid = t["route_id"]
        trips_per_service[rid][t["service_id"]] += 1
        stops_per_route[rid].update(stops_by_trip.get(t["trip_id"], []))
        if t.get("shape_id"):
            shapes_per_route[rid].add(t["shape_id"])
        station = extract_station(t.get("trip_headsign", ""))
        if station:
            stations_per_route[rid][station] += 1

    rows = []
    for rid in sorted(routes):
        # typical-day trip count = the service pattern with the most trips
        trips_day = max(trips_per_service[rid].values()) if trips_per_service[rid] else 0

        # mean distance over this route's shape polylines
        lengths = [polyline_length_m(shapes[s]) for s in shapes_per_route[rid] if s in shapes]
        distance_km = round(sum(lengths) / len(lengths) / 1000, 2) if lengths else ""

        station = stations_per_route[rid].most_common(1)[0][0] if stations_per_route[rid] else ""

        rows.append([
            rid,
            routes[rid].get("route_long_name", ""),
            station,
            trips_day,
            len(stops_per_route[rid]),
            distance_km,
        ])

    return write_csv(
        OUT_DIR / "feeder_benchmark.csv",
        ["route_id", "route_label", "served_station", "trips_per_day", "num_stops", "distance_km"],
        rows,
    )


# --------------------------------------------------------------------------
# Output 4 — station gap analysis
# --------------------------------------------------------------------------
def build_station_gap():
    """
    For every MRT/LRT station:
      - how many feeder routes serve it (matched from headsigns)
      - nearest Rapid KL bus stop + distance
      - how many bus stops are within the walking threshold
      - gap flag: no feeder AND no bus stop within walking distance

    Sorted so gap stations appear first.
    """
    # ---- rail stations (merge duplicate rows for interchanges) ----------
    rail = {}
    for row in read_csv(GTFS_RAIL / "stops.txt"):
        if row.get("category") not in ("MRT", "LRT"):
            continue
        key = normalize(row["stop_name"])
        if key not in rail:
            rail[key] = {
                "name": row["stop_name"].strip(),
                "category": row["category"],
                "lines": set(),
                "lat": float(row["stop_lat"]),
                "lon": float(row["stop_lon"]),
            }
        rail[key]["lines"].add(row.get("route_id", ""))

    # ---- feeder routes per station (from trip headsigns) ---------------
    feeder_routes_by_station = defaultdict(set)
    for row in read_csv(GTFS_FEEDER / "trips.txt"):
        station = extract_station(row.get("trip_headsign", ""))
        if station:
            feeder_routes_by_station[station].add(row["route_id"])

    # ---- regular Rapid KL bus stops (for proximity) --------------------
    bus_stops = []
    for row in read_csv(GTFS_BUS / "stops.txt"):
        try:
            bus_stops.append((float(row["stop_lat"]), float(row["stop_lon"]), row["stop_name"]))
        except (KeyError, ValueError, TypeError):
            continue

    # ---- evaluate each rail station ------------------------------------
    rows = []
    for key, info in rail.items():
        # feeder count: exact or substring match either direction
        feeders = set()
        for fkey, route_ids in feeder_routes_by_station.items():
            if key == fkey or key in fkey or fkey in key:
                feeders.update(route_ids)

        # nearest bus stop
        dists = [
            (haversine_m(info["lat"], info["lon"], blat, blon), bname)
            for blat, blon, bname in bus_stops
        ]
        within = [(d, n) for d, n in dists if d <= WALK_THRESHOLD_M]
        nearest_m, nearest_name = min(dists) if dists else ("", "")

        is_gap = len(feeders) == 0 and len(within) == 0

        rows.append([
            info["name"],
            info["category"],
            "/".join(sorted(info["lines"])),
            len(feeders),
            len(within),
            round(nearest_m) if nearest_m != "" else "",
            nearest_name,
            "YES" if is_gap else "no",
        ])

    # gaps first, then fewest feeders, then alphabetical
    rows.sort(key=lambda r: (r[7] != "YES", r[3], r[0]))

    return write_csv(
        OUT_DIR / "station_gap.csv",
        [
            "station",
            "category",
            "line",
            "feeder_routes",
            "bus_stops_within_500m",
            "nearest_bus_stop_m",
            "nearest_bus_stop",
            "is_gap",
        ],
        rows,
    )


# --------------------------------------------------------------------------
# Output 5 — MRT line ridership summary
# --------------------------------------------------------------------------
RIDERSHIP_LINES = ["rail_mrt_kajang", "rail_mrt_pjy"]


def build_ridership_summary():
    """
    Annual mean daily ridership for the two MRT lines serving Kwasa Damansara.

    ridership_headline.csv is one row per calendar day; many early cells are
    blank (a line did not exist yet) and must be skipped rather than counted
    as zero. This uses the Python standard library only.
    """
    by_line_year = defaultdict(lambda: defaultdict(list))
    for row in read_csv(DATASETS / "1_RiderShip" / "ridership_headline.csv"):
        year = row["date"][:4]
        for line in RIDERSHIP_LINES:
            value = (row.get(line) or "").strip()
            if not value:
                continue                      # blank = not operating / no data
            try:
                by_line_year[line][year].append(float(value))
            except ValueError:
                continue
    rows = []
    for line in RIDERSHIP_LINES:
        for year in sorted(by_line_year[line]):
            values = by_line_year[line][year]
            rows.append([year, line, len(values), round(sum(values) / len(values), 1)])
    return write_csv(
        OUT_DIR / "ridership_summary.csv",
        ["year", "line", "days_with_data", "mean_daily_ridership"],
        rows,
    )


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------
def main():
    print("OPTIMA data processing — reading raw datasets...\n")
    outputs = [
        ("fuel_price_levels.csv", build_fuel_prices),
        ("population_target.csv", build_population),
        ("feeder_benchmark.csv", build_feeder_benchmark),
        ("station_gap.csv", build_station_gap),
        ("ridership_summary.csv", build_ridership_summary),
    ]
    for filename, func in outputs:
        count = func()
        print(f"  [OK] {filename:<24} {count:>5} rows")

    print(f"\nDone. Outputs written to: {OUT_DIR}")
    print("Next step: review the files, then feed them into the Excel model.")


if __name__ == "__main__":
    main()
