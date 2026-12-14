# -*- coding: utf-8 -*-
"""Verify the Device Name change: headers, x14 validations, laptop names,
shifted Lookup formula, and clean open in real Excel."""
import re
import warnings
import zipfile

import openpyxl

MASTER = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(MASTER)
print("sheets:", wb.sheetnames)
for name in ("Devices", "Printers", "Monitors", "Desktop", "Laptop"):
    ws = wb[name]
    t = list(ws.tables.values())[0]
    print(f"{name}: ref={t.ref}")

ws = wb["Laptop"]
print("Laptop row2:", [ws.cell(row=2, column=c).value for c in range(1, 5)])
wsD = wb["Desktop"]
print("Desktop row2 Lookup (col Q now):", str(wsD.cell(row=2, column=17).value)[:80])

# x14 validations per sheet
z = zipfile.ZipFile(MASTER)
wbx = z.read("xl/workbook.xml").decode("utf-8")
rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
rel_map = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
sheets = dict(re.findall(r'<sheet\b[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbx))
NAMES = {"Devices", "Printers", "Monitors", "Desktop", "Laptop"}
for nm, rid in sheets.items():
    if nm not in NAMES:
        continue
    part = rel_map[rid]
    part = part if part.startswith("xl/") else "xl/" + part
    x = z.read(part).decode("utf-8")
    print(f"{nm}: x14={len(re.findall(r'x14:dataValidation\\b', x))}")

# clean open in Excel
import pythoncom
import win32com.client

pythoncom.CoInitialize()
excel = win32com.client.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
try:
    wb2 = excel.Workbooks.Open(MASTER)
    try:
        print("Excel opened OK")
        for nm in NAMES:
            t = wb2.Worksheets(nm).ListObjects(1)
            print(f"  {nm}: cols={t.ListColumns.Count} rows={t.ListRows.Count}")
        # does the Lookup still calculate?
        v = wb2.Worksheets("Desktop").Cells(2, 17).Value2
        print("Desktop Lookup @row2 recalculated:", repr(v))
    finally:
        wb2.Close(False)
finally:
    excel.Quit()
    pythoncom.CoUninitialize()
