# -*- coding: utf-8 -*-
"""Insert a 'Device Name' column right after 'Name' in the 5 device sheets.
Tables, dropdown validations (x14) and Lookup formulas are preserved (COM).
Backs up the workbook first. Idempotent."""
import os
import shutil
import time

import pythoncom
import win32com.client

SRC = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
BACKUP_DIR = r"D:\SCAD\ISLA\جرد\inventory_program\backup"
SHEETS = ["Devices", "Printers", "Monitors", "Desktop", "Laptop"]


def main():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = time.strftime("%Y-%m-%d_%H%M%S")
    backup = os.path.join(BACKUP_DIR, f"inventory_before_devicename_{ts}.xlsx")
    shutil.copy2(SRC, backup)
    print("backup:", backup)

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
                headers = [c.Index for c in tbl.ListColumns]
                names = [c.Name for c in tbl.ListColumns]
                if "Device Name" in names:
                    print(f"{name}: already has Device Name (skip)")
                    continue
                pos = names.index("Name") + 2  # insert right after 'Name'
                tbl.ListColumns.Add(pos).Name = "Device Name"
                new_names = [c.Name for c in tbl.ListColumns]
                print(f"{name}: +Device Name at position {pos}: {new_names[:6]}...")
            wb.Save()
            print("saved")
        finally:
            wb.Close(False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
