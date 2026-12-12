"""Compare xlvba output (randN.rs.xlsx) with real-Excel output (randN.excel.xlsx) made by tests/excel_com.ps1.
usage: python tests/excel_compare.py <fixture dir> [N]   (values of Demand/Production/Reconciliation Report; fills of Demand)"""
import sys
from pathlib import Path
from openpyxl import load_workbook

def snap(p):
    wb = load_workbook(p); out = {}
    for ws in wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if isinstance(v, float) and v == int(v): v = int(v)
                if v not in (None, ""): out[(ws.title, c.coordinate)] = (v, c.fill.fgColor.rgb if c.fill.fill_type else None)
    return out

d, n = Path(sys.argv[1]), int(sys.argv[2]) if len(sys.argv) > 2 else 60
same = diff = skip = 0
for i in range(n):
    x, r = d / f"rand{i}.excel.xlsx", d / f"rand{i}.rs.xlsx"
    if not x.exists() or not r.exists(): skip += 1; continue
    a, b = snap(x), snap(r)
    # cell values only (header bold/widths differ in representation); fills compared on Demand rows
    va = {k: v[0] for k, v in a.items()}; vb = {k: v[0] for k, v in b.items()}
    fa = {k: v[1] for k, v in a.items() if k[0] == "Demand" and v[1]}; fb = {k: v[1] for k, v in b.items() if k[0] == "Demand" and v[1]}
    if va == vb and {k for k in fa} == {k for k in fb}: same += 1
    else:
        diff += 1; print(f"rand{i}: DIFF", {k: (va.get(k), vb.get(k)) for k in set(va) | set(vb) if va.get(k) != vb.get(k)}, set(fa) ^ set(fb))
print(f"excel-vs-xlvba: identical {same}, different {diff}, skipped (no excel or rust output) {skip}")
sys.exit(1 if diff else 0)
