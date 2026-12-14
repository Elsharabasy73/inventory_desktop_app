# -*- coding: utf-8 -*-
"""Cleanup: remove the duplicate 'Device Name' column inserted by the 2nd
restructure run, moving its values into 'Name'."""
import pythoncom
import win32com.client

SRC = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
SHEETS = ["Devices", "Printers", "Monitors", "Desktop", "Laptop"]

pythoncom.CoInitialize()
excel = win32com.client.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
try:
    wb = excel.Workbooks.Open(SRC)
    try:
        for name in SHEETS:
            ws = wb.Worksheets(name)
            tbl = ws.ListObjects(1)
            headers = [c.Name for c in tbl.ListColumns]
            if "Device Name" not in headers:
                print(f"{name}: no Device Name column (ok)")
                continue
            dn = tbl.ListColumns("Device Name")
            data = dn.DataBodyRange
            vals = {}
            if data is not None:
                v = data.Value
                if not isinstance(v, tuple):
                    v = ((v,),)
                for i, rowvals in enumerate(v):
                    x = rowvals[0] if isinstance(rowvals, tuple) else rowvals
                    if x not in (None, ""):
                        vals[2 + i] = x
            nm = tbl.ListColumns("Name")
            start_row = nm.DataBodyRange.Row
            for row, val in vals.items():
                ws.Cells(row, nm.Range.Column).Value = val
            # wipe Device Name cells, then drop the column
            dn.DataBodyRange.ClearContents() if hasattr(dn.DataBodyRange, "ClearContents") else None
            dn.Delete()
            print(f"{name}: moved {len(vals)} values, removed 'Device Name'. "
                  f"headers now: {[c.Name for c in tbl.ListColumns][:6]}...")
        wb.Save()
        print("saved. order:", [s.Name for s in wb.Worksheets])
        print("laptop names check:")
        for r in (2, 4, 5, 6, 7, 8):
            print("  row", r, wb.Worksheets("Laptop").Cells(r, 2).Value)
    finally:
        wb.Close(False)
finally:
    excel.Quit()
    pythoncom.CoUninitialize()
