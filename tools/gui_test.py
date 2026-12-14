# -*- coding: utf-8 -*-
"""Full GUI-pipeline test (no window): Device Name flow + duplicate spec."""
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
copy = os.path.join(tempfile.gettempdir(), "islad_gui_test2.xlsx")
shutil.copy2(XLSX, copy)

app = gui.App()
app._use_xlsx(copy)
raw = collector.collect()
data = collector.normalize(raw)
app.scan_data = data

comp = data["computer"]
sheet = "Laptop" if comp["Type"] == "Laptop" else "Desktop"
values = {k: v for k, v in comp.items() if not k.startswith("_")}
values["Device Name"] = comp.get("_hostname") or ""   # auto
values["Name"] = "TEST-PERSON"                        # user-typed
values["E Code"] = "TEST-100"

res = app.save_item_full(None, sheet, values, red=False)
print("save1:", res["result"], "|", res.get("message"))
print("   diffs:", res.get("diffs"))

res2 = app.save_item_full(None, sheet, dict(values), red=False)
print("save2:", res2["result"], "|", res2.get("message"))

values2 = dict(values)
values2["Ram"] = "64 GB"
res3 = app.save_item_full(None, sheet, values2, red=False)
print("save3 (changed):", res3["result"], "|", res3.get("message"))

if data["monitors"]:
    m = dict(data["monitors"][0])
    m["Name"] = "MON-GUITEST"; m["E Code"] = 8888
    rm = app.save_item_full(None, "Monitors", m, red=False)
    print("monitor:", rm["result"], "|", rm.get("message"))

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(copy)
ws = wb["Laptop"]
hdrs = [c.name for c in list(ws.tables.values())[0].tableColumns]
print("Laptop headers:", hdrs[:5], "...")
# find the saved device row (No. max)
rows = {}
for r in range(2, ws.max_row + 1):
    rows[ws.cell(row=r, column=1).value] = r
last = max([r for r in rows.values()])
for r in (last, last - 1):
    vals = [ws.cell(row=r, column=c).value for c in range(1, 8)]
    print(f"Laptop row {r}:", vals)
wn = wb["Networks"]
for r in range(1, wn.max_row + 1):
    v = [wn.cell(row=r, column=c).value for c in range(1, 9)]
    if any(v):
        print("Networks:", v)
print("Networks sheet max_row (history rows):", wn.max_row)
app.destroy()
