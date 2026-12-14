# -*- coding: utf-8 -*-
"""Move the Networks sheet after Laptop (cosmetic) in the REAL workbook."""
import pythoncom
import win32com.client

SRC = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
pythoncom.CoInitialize()
excel = win32com.client.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
try:
    wb = excel.Workbooks.Open(SRC)
    try:
        names = [s.Name for s in wb.Worksheets]
        idx = names.index("Networks") + 1
        laptop_idx = names.index("Laptop") + 1
        if idx != laptop_idx + 1:
            wb.Worksheets("Networks").Move(After=wb.Worksheets("Laptop"))
            wb.Save()
        print("order:", [s.Name for s in wb.Worksheets(wb.Sheets).Name] if False else
              [s.Name for s in wb.Worksheets])
    finally:
        wb.Close(False)
finally:
    excel.Quit()
    pythoncom.CoUninitialize()
