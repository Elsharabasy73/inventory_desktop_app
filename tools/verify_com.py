# -*- coding: utf-8 -*-
"""Open the modified test copy in real Excel (COM) and verify integrity:
validations intact, tables grown, formulas recalculated without repair."""
import pythoncom
import win32com.client

COPY = r"C:\Users\SCAD\AppData\Local\Temp\islad_test_copy.xlsx"

pythoncom.CoInitialize()
excel = win32com.client.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False
try:
    try:
        wb = excel.Workbooks.Open(COPY, CorruptLoad=0)
    except Exception as e:
        print("OPEN FAILED:", e)
        raise SystemExit(1)
    try:
        print("opened OK, sheets:", [s.Name for s in wb.Worksheets])
        for name in ("Desktop", "Laptop", "Monitors", "Networks", "Devices"):
            ws = wb.Worksheets(name)
            t = ws.ListObjects(1)
            print(f"{name}: table={t.Name} ref={t.Range.Address} rows={t.ListRows.Count} cols={t.ListColumns.Count}")
        ws = wb.Worksheets("Desktop")
        # dropdown validations survived?
        n = 0
        try:
            n = ws.Range("D2:D81").Validation.Type  # Brand col has dropdown
        except Exception:
            pass
        print("Desktop Brand cell validation present:", bool(n))
        # check appended Desktop row 81 formula cell recalculated value
        v = ws.Cells(81, 16).Value2  # Lookup col
        print("Desktop row81 Lookup cached:", repr(v))
        # Networks data
        wn = wb.Worksheets("Networks")
        t = wn.ListObjects(1)
        print("Networks ref:", t.Range.Address)
        for r in range(2, t.ListRows.Count + 2):
            print("  nets row:", [wn.Cells(r, c).Text for c in range(1, 9)])
    finally:
        wb.Close(False)
        print("closed cleanly")
finally:
    excel.Quit()
    pythoncom.CoUninitialize()
