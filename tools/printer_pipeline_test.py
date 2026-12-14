# -*- coding: utf-8 -*-
"""Full GUI-pipeline test incl. printers (still no window)."""
import os
import shutil
import sys
import tempfile
import warnings

APP = r"D:\SCAD\ISLA\جرد\inventory_program\app"
sys.path.insert(0, APP)

import gui
import collector
import openpyxl

XLSX = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
copy = os.path.join(tempfile.gettempdir(), "islad_prn_pipeline.xlsx")
shutil.copy2(XLSX, copy)

app = gui.App()
app._use_xlsx(copy)
raw = collector.collect()
data = collector.normalize(raw)
app.scan_data = data

print("computers:", data["computer"].get("Type"), "monitors:", len(data["monitors"]),
      "printers:", len(data["printers"]))

res = app.save_item_full(None, "Printers", data["printers"][0], False)
print("printer save1:", res["result"], "|", res.get("message"))

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(copy)
ws = wb["Printers"]
rows = [r for r in range(2, ws.max_row + 1) if ws.cell(row=r, column=1).value]
last = max(rows) if rows else 1
print("last printer row:", [ws.cell(row=last, column=c).value for c in range(1, 20)])

# Computers flow still fine
comp = data["computer"]
sheet = "Laptop" if comp["Type"] == "Laptop" else "Desktop"
cvals = {k: v for k, v in comp.items() if not k.startswith("_")}
cvals["Name"] = "PIPE-TEST"
cvals["E Code"] = "1111"
rc = app.save_item_full(None, sheet, cvals, False)
print("computer save:", rc["result"], "|", rc.get("message"))

wn = wb["Networks"]
for r in range(1, wn.max_row + 1):
    v = [wn.cell(row=r, column=c).value for c in range(1, 9)]
    if v[3] or isinstance(v[0], str) and v[0].startswith("2026"):
        print("Networks:", v)
app.destroy()
