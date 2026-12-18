#!/usr/bin/env python3
"""
Build a plain template-only version of the OPTIMA workbook.

Copies the course template (four sheets, same order and headers) and fills
Route_Alternatives and Illustrative_Scores with the current model's values.
No extra sheets, notes or explanatory text.

Run: python3 build_template_version.py
"""
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
ROOT = next((p for p in [HERE, *HERE.parents] if (p / "1_DataSets").is_dir()), HERE)
TEMPLATE = ROOT / "2_ProjectRequirements" / "Excel_Template" / "1_Excel_SDG_Template.xlsx"
MODEL = HERE / "OPTIMA_Decision_Model.xlsx"
OUTPUT = HERE / "OPTIMA_Decision_Model_Template.xlsx"

# Read current results from the shipped model (cached values)
model = load_workbook(MODEL, data_only=True)
dm = model["Derived_Metrics"]
sc = model["Scores"]

# Route_Alternatives rows: Route, Distance_km, Bus_Stops, Population_Served,
# Estimated_Daily_Passengers, Daily_Fuel_Liters, Operating_Cost_RM,
# Fuel_per_Passenger_L, Cost_per_Passenger_RM
route_rows = []
for r in (5, 6, 7):
    route_rows.append([
        dm.cell(row=r, column=1).value,
        round(float(dm.cell(row=r, column=2).value), 1),
        int(round(float(dm.cell(row=r, column=3).value))),
        int(round(float(dm.cell(row=r, column=13).value))),
        int(round(float(dm.cell(row=r, column=14).value))),
        round(float(dm.cell(row=r, column=7).value), 2),
        round(float(dm.cell(row=r, column=12).value), 2),
        round(float(dm.cell(row=r, column=16).value), 4),
        round(float(dm.cell(row=r, column=17).value), 2),
    ])

# Illustrative_Scores rows: Criterion | Route A | Route B | Route C
# Scores sheet layout: rows 5-7 = routes A-C, columns 2-5 = the four criteria.
score_rows = []
for j in range(4):
    score_rows.append([
        2 + j,                                   # criterion row in Decision_Model_Template
        round(float(sc.cell(row=5, column=2 + j).value), 1),
        round(float(sc.cell(row=6, column=2 + j).value), 1),
        round(float(sc.cell(row=7, column=2 + j).value), 1),
    ])

wb = load_workbook(TEMPLATE)

# Route_Alternatives — replace the template's placeholder rows
ws = wb["Route_Alternatives"]
for i, vals in enumerate(route_rows):
    for j, val in enumerate(vals, start=1):
        ws.cell(row=2 + i, column=j, value=val)
formats = {2: "0.0", 3: "0", 4: "#,##0", 5: "#,##0", 6: "0.00", 7: "0.00", 8: "0.0000", 9: "0.00"}
for r in (2, 3, 4):
    for c, fmt in formats.items():
        ws.cell(row=r, column=c).number_format = fmt

# Illustrative_Scores — replace placeholder scores with the model's normalised scores
ws = wb["Illustrative_Scores"]
for i, row in enumerate(score_rows):
    r = 2 + i
    ws.cell(row=r, column=1).value = wb["Decision_Model_Template"].cell(row=row[0], column=1).value
    for j, val in enumerate(row[1:], start=2):
        cell = ws.cell(row=r, column=j, value=val)
        cell.number_format = "0.0"

# Tidy but plain: bold header row and sensible column widths only.
for ws in wb.worksheets:
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for col_idx in range(1, ws.max_column + 1):
        width = 0
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx):
            v = row[0].value
            if v is not None:
                width = max(width, len(str(v)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width + 3, 10), 32)

wb.save(OUTPUT)
print(f"Written: {OUTPUT}")
print(f"  sheets: {', '.join(wb.sheetnames)}")
