"""Print every formula result in submission/neon_blitz.xlsx (LibreOffice-recalculated values)
and check the key figures against the expected values from the assignment.

Also checks that no result cell is a hardcoded number: typed numbers are allowed only on
the Inputs tab and on the yellow tuned cell of Layer3_Tuned.
"""
import os
import sys

import openpyxl

HERE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(HERE, "submission", "neon_blitz.xlsx")

vals = openpyxl.load_workbook(XLSX, data_only=True)
forms = openpyxl.load_workbook(XLSX, data_only=False)

print("=== All formula results (sheet!cell = value  <- formula) ===")
n_formulas = 0
errors = []
for ws in forms.worksheets:
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                n_formulas += 1
                v = vals[ws.title][c.coordinate].value
                shown = v if not isinstance(v, str) or len(v) < 60 else v[:57] + "..."
                print(f"{ws.title}!{c.coordinate} = {shown}   <- {c.value[:70]}")
                if v is None or (isinstance(v, str) and (v.startswith("#") or "Err:" in v)):
                    errors.append(f"{ws.title}!{c.coordinate}: {v!r}")
print(f"\nformula cells: {n_formulas}; error/empty results: {len(errors)}")
for e in errors:
    print("  ERROR", e)

hard = []
for ws in forms.worksheets:
    if ws.title == "Inputs":
        continue
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, (int, float)) and not isinstance(c.value, bool):
                if ws.title == "Layer3_Tuned" and (c.fill.fgColor.rgb or "").endswith("FFFF00"):
                    continue
                hard.append(f"{ws.title}!{c.coordinate}={c.value}")
print("hardcoded numbers outside Inputs / tuned cell:", hard or "none")

L1, L2, L3 = vals["Layer1"], vals["Layer2"], vals["Layer3_Tuned"]
checks = [
    ("Layer1 winning combinations = 850", L1["G9"].value, 850, 0),
    ("Layer1 line hit frequency = 10.625%", L1["J11"].value, 0.10625, 1e-9),
    ("Layer1 base RTP = 45.25%", L1["J12"].value, 0.4525, 1e-9),
    ("Layer2 E[M] = 2.6", L2["B12"].value, 2.6, 1e-9),
    ("Layer2 total RTP = 85.49%", L2["B14"].value, 0.8549, 5e-5),
    ("Layer2 extra RTP = 40.24 points", L2["B15"].value, 40.24, 5e-3),
    ("Layer3 total RTP within 95%-96% (centre 95.5%, tol 0.5pt)", L3["B40"].value, 0.955, 0.005),
]
print("\n=== Expected-value checks ===")
ok = True
for name, got, exp, tol in checks:
    good = got is not None and abs(got - exp) <= tol
    ok &= good
    print(f"{'PASS' if good else 'FAIL'}  {name}: got {got}")
print("Layer3 sheet pass flag:", L3["B42"].value)
ok &= L3["B42"].value == "PASS"
sys.exit(0 if ok and not errors else 1)
