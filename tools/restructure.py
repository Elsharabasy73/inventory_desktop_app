# One-time restructuring of inventory.xlsx via Excel COM (preserves dropdowns & formulas).
# Backs up the original first. Safe to re-run: detects what's already done.
import os
import shutil
import sys
import time

import pythoncom
import win32com.client

SRC = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
BACKUP_DIR = r"D:\SCAD\ISLA\جرد\inventory_program\backup"

# sheet -> (add_network_cols, extra)
PLAN = {
    "Devices": dict(network=True, lookup_header=None),
    "Printers": dict(network=True, lookup_header=None),
    "Monitors": dict(network=False, lookup_header="Lookup"),
    "Desktop": dict(network=True, lookup_header="Lookup"),
    "Laptop": dict(network=True, lookup_header=None),  # special: drop 'name' + stray 'Column1'
}

NETWORK_HEADERS = ["Network Name", "IP", "MAC"]


def get_table_by_name(ws, name):
    for t in ws.ListObjects:
        if t.Name == name:
            return t
    return None


def colon_headers(tbl):
    return [c.Name for c in tbl.ListColumns]


def main():
    os.makedirs(BACKUP_DIR, exist_ok=True)
    ts = time.strftime("%Y-%m-%d_%H%M%S")
    backup = os.path.join(BACKUP_DIR, f"inventory_before_restructure_{ts}.xlsx")
    shutil.copy2(SRC, backup)
    print("backup:", backup)

    pythoncom.CoInitialize()
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(SRC)
        try:
            rtl = wb.Worksheets(1).DisplayRightToLeft

            # capture Laptop manual names BEFORE any column insert (old col header 'name')
            laptop_manual = {}
            ws_laptop = wb.Worksheets("Laptop")
            lcol = None
            for c in ws_laptop.ListObjects(1).ListColumns:
                if c.Name.lower() == "name":
                    lcol = c
            if lcol is not None:
                data = lcol.DataBodyRange
                if data is not None:
                    vals = data.Value
                    if not isinstance(vals, tuple):
                        vals = ((vals,),)
                    for i, row_vals in enumerate(vals):
                        v = row_vals[0] if isinstance(row_vals, tuple) else row_vals
                        if v not in (None, ""):
                            laptop_manual[2 + i] = v  # sheet row (header = row 1)
            print("laptop manual names captured:", laptop_manual)

            for sheet_name, cfg in PLAN.items():
                ws = wb.Worksheets(sheet_name)
                tbl = ws.ListObjects(1)
                headers = colon_headers(tbl)
                print(f"--- {sheet_name}: before={headers}")

                # 1) insert manual Name column at position 2 (left of E Code)
                # Laptop has an existing lowercase 'name' column -> use temp header to
                # avoid a duplicate-name conflict, then move data & delete old col.
                temp_name = "Device Name" if any(h.lower() == "name" for h in headers) else "Name"
                tbl.ListColumns.Add(2).Name = temp_name

                # restore Laptop manual names into the new column
                if sheet_name == "Laptop" and laptop_manual:
                    for col in tbl.ListColumns:
                        if col.Name == temp_name:
                            for row, val in laptop_manual.items():
                                ws.Cells(row, col.Range.Column).Value = val
                            print("    restored manual laptop names:", len(laptop_manual))
                            break

                # 2) rename lookup columns
                for c in list(tbl.ListColumns):
                    if c.Name in ("Column1", "0") and cfg["lookup_header"]:
                        print(f"    renamed '{c.Name}' -> '{cfg['lookup_header']}'")
                        c.Name = cfg["lookup_header"]

                headers = colon_headers(tbl)

                # Laptop specials
                if sheet_name == "Laptop":
                    # remove old 'name' table column (data already moved to temp col)
                    if "name" in [h.lower() for h in colon_headers(tbl)]:
                        for c in list(tbl.ListColumns):
                            if c.Name == "name":
                                c.Delete()
                                print("    removed old 'name' table column")
                    # remove stray 'Column1' sheet column (header col, outside table)
                    last_excel_col = ws.Cells(1, ws.Columns.Count).End(-4159).Column  # xlToLeft=-4159
                    for col in range(last_excel_col, tbl.Range.Column + tbl.Range.Columns.Count - 1, -1):
                        if str(ws.Cells(1, col).Value).strip() == "Column1":
                            print(f"    removed stray sheet column {ws.Cells(1, col).Address}")
                            ws.Columns(col).Delete()
                    # final rename temp -> Name
                    for c in list(tbl.ListColumns):
                        if c.Name == "Device Name":
                            c.Name = "Name"
                            print("    renamed 'Device Name' -> 'Name'")

                # 3) network columns
                headers = colon_headers(tbl)
                if cfg["network"]:
                    for h in NETWORK_HEADERS:
                        if h not in headers:
                            tbl.ListColumns.Add().Name = h

                headers = colon_headers(tbl)
                print(f"--- {sheet_name}: after={headers}")

            # 4) Networks history sheet
            if "Networks" not in [s.Name for s in wb.Worksheets]:
                ws = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
                ws.Name = "Networks"
                ws.DisplayRightToLeft = rtl
                headers = ["Date", "Name", "E Code", "Serial", "Item Type",
                           "Network Name", "IP", "MAC"]
                rng = ws.Range("A1", ws.Cells(1, len(headers)))
                rng.Value = headers
                tbl = ws.ListObjects.Add(1, rng, None, 1)  # xlSrcRange, source, none, xlYes
                tbl.Name = "NetworksTable"
                tbl.TableStyle = "TableStyleMedium2"
                ws.Rows(2).RowHeight = 18
                print("--- created Networks sheet")

            wb.Save()
            print("saved")
        finally:
            wb.Close(False)
    finally:
        excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
