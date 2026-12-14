# -*- coding: utf-8 -*-
"""Smoke test: scan this PC + full save pipeline on a COPY of the workbook."""
import os
import shutil
import sys
import tempfile

APP_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), os.pardir, "app")
sys.path.insert(0, APP_DIR)

import collector
from sheetxml import SheetEditor
from inventory import Inventory
import openpyxl, warnings

XLSX = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
copy = os.path.join(tempfile.gettempdir(), "islad_test_copy.xlsx")
shutil.copy2(XLSX, copy)

print("== scanning this PC ==")
raw = collector.collect()
data = collector.normalize(raw)
comp = data["computer"]
for k, v in comp.items():
    print(f"  {k}: {v}")
print("monitors:", len(data["monitors"]))
for m in data["monitors"]:
    print("  ", m)
print("printers:", data["printers"])

print("\n== append computer to Desktop sheet on the COPY ==")
inv = Inventory(copy)
state = inv.analyze("Desktop", {k: v for k, v in comp.items() if not k.startswith("_")})
print("analyze:", state["status"], "diffs:", state["diffs"])

values = {k: v for k, v in comp.items() if not k.startswith("_")}
values["No."] = inv.next_no("Desktop")
values["Name"] = comp.get("_hostname")
values["Network Name"] = comp.get("_net_name")
values["IP"] = comp.get("_net_ip")
values["MAC"] = comp.get("_net_mac")
ed = SheetEditor(copy)
written = ed.append_rows("Desktop", [values])
ed.save(copy)
print("written row(s):", written)

print("\n== append monitor ==")
if data["monitors"]:
    m = data["monitors"][0]
    inv2 = Inventory(copy)
    st = inv2.analyze("Monitors", m)
    print("monitor analyze:", st["status"], st["diffs"])
    m2 = dict(m); m2["No."] = inv2.next_no("Monitors"); m2["Name"] = "TEST-MON"; m2["E Code"] = 9999
    ed = SheetEditor(copy)
    w2 = ed.append_rows("Monitors", [m2])
    ed.save(copy)
    print("monitor written row:", w2)

print("\n== write network history ==")
inv3 = Inventory(copy)
inv3.write_network("Desktop", comp.get("Serial"), comp.get("_hostname"), "TEST-EC",
                   comp.get("_net_name"), comp.get("_net_ip"), comp.get("_net_mac"))
inv3.write_network("Desktop", comp.get("Serial"), comp.get("_hostname"), "TEST-EC",
                   comp.get("_net_name"), comp.get("_net_ip"), comp.get("_net_mac"))
print("network written (idempotent 2nd call)")

print("\n== verify COPY opens with openpyxl ==")
with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(copy)
    ws = wb["Desktop"]
    row = written[0]
    vals = [ws.cell(row=row, column=c).value for c in range(1, ws.max_column + 1)]
    print("Desktop row", row, ":", vals)
    wsL = wb["Laptop"]
    print("Laptop table:", [t.ref for t in wsL.tables.values()][0])
    print("Networks rows:", wb["Networks"].max_row)
    print("sheets:", wb.sheetnames)
