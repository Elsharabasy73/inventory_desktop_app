# -*- coding: utf-8 -*-
"""Test: blue bg for program rows, red on changed cells, List dropdown extension."""
import os
import re
import shutil
import sys
import tempfile
import warnings
import zipfile

APP = r"D:\SCAD\ISLA\جرد\inventory_program\app"
sys.path.insert(0, APP)

import openpyxl
from inventory import Inventory
from sheetxml import SheetEditor

SRC = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
copy = os.path.join(tempfile.gettempdir(), "islad_blue_test.xlsx")
shutil.copy2(SRC, copy)

vals = {"Name": "BLUE-TEST", "E Code": "9900", "Brand": "Dell",
        "Model": "Precision", "Part": "9930", "Serial": "BLUETEST42",
        "Size": 15.6, "CPU": "Rayzen 7", "CPU Gen": "Gen 12",
        "Ram": "48 GB", "Ram Gen": "DDR 6", "Vga": "8 GB", "Vga Brand": "AMD",
        "CD": "None"}

inv = Inventory(copy)
res = inv.save_item("Laptop", vals, "BLUE-TEST", "9900")
print("save1:", res["result"], "|", res["message"])
assert res["result"] == "saved"
row = res["row"]

def cell_styles(path, sheet_name, rownum, xl_part):
    z = zipfile.ZipFile(path)
    sheet_xml = z.read(xl_part).decode()
    m = re.search(r'<row\b[^>]*r="%d"[^>]*>(.*?)</row>' % rownum, sheet_xml, re.DOTALL)
    sx = z.read("xl/styles.xml").decode()
    fills_sec = re.search(r"<fills\b[^>]*>(.*?)</fills>", sx, re.DOTALL).group(1)
    styles_out = {}
    for cm in re.finditer(r'<c\b([^>]*?)(?:/>|>(.*?)</c>)', m.group(1)):
        ref = re.search(r'r="([A-Z]+)(\d+)"', cm.group(1))
        sm = re.search(r' s="(\d+)"', cm.group(1))
        styles_out[ref.group(1)] = None
        if sm:
            styles_out[ref.group(1)] = int(sm.group(1))
    return styles_out, sx

def cell_fill_rgb(path, sx_string, xf_i):
    """rgb hex of the fill used by xf index xf_i, or None."""
    xfs_list = re.split(r"<xf\b", re.search(
        r"<cellXfs\b[^>]*>(.*?)</cellXfs>", sx_string, re.DOTALL).group(1))[1:]
    if xf_i is None or xf_i >= len(xfs_list):
        return None
    fm = re.search(r'fillId="(\d+)"', "<xf" + xfs_list[xf_i])
    if not fm:
        return None
    fills = re.findall(r"<fill>.*?</fill>",
                       re.search(r"<fills\b[^>]*>(.*?)</fills>", sx_string, re.DOTALL).group(1),
                       re.DOTALL)
    fid = int(fm.group(1))
    if fid >= len(fills):
        return None
    rgbm = re.search(r'rgb="([0-9A-F]{8})"', fills[fid])
    return rgbm.group(1) if rgbm else None

filled = {}
for letter, xf_i in cell_styles(copy, "Laptop", row, "xl/worksheets/sheet6.xml")[0].items():
    filled[letter] = cell_fill_rgb(copy, cell_styles(copy, "Laptop", row, "xl/worksheets/sheet6.xml")[1], xf_i)
blues = [l for l, rgb in filled.items() if rgb == "FFDDEBF7"]
st = filled
print("blue cells:", len(blues), "of", len(st))
assert len(blues) >= len(st) - 2, filled

# List extension check: col C has 'Rayzen 7'; col E '48 GB'; col D 'Gen 12'; col F 'DDR 6'
with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(copy)
wsL = wb["List"]
lc = {wsL.cell(row=r, column=3).value for r in range(2, wsL.max_row + 1)}
le = {wsL.cell(row=r, column=5).value for r in range(2, wsL.max_row + 1)}
ld = {wsL.cell(row=r, column=4).value for r in range(2, wsL.max_row + 1)}
lf = {wsL.cell(row=r, column=6).value for r in range(2, wsL.max_row + 1)}
assert "Rayzen 7" in lc, lc
assert "48 GB" in le
assert "Gen 12" in ld
assert "DDR 6" in lf
print("List extension OK (CPU/Ram/Gen/RamGen)")

# rescan identical -> unchanged (no new rows)
res2 = inv.save_item("Laptop", dict(vals), "BLUE-TEST", "9900")
print("save2:", res2["result"])
assert res2["result"] == "unchanged"

# changed field -> red only on diff + No., rest blue
vals2 = dict(vals)
vals2["Ram"] = "64 GB"
res3 = inv.save_item("Laptop", vals2, "BLUE-TEST", "9900")
print("save3:", res3["result"], "|", res3["message"])
assert res3["result"] == "changed_red"
r3 = res3["row"]
res3_st, sx_now = None, None
st3, _ = cell_styles(copy, "Laptop", r3, "xl/worksheets/sheet6.xml")
cells_red, cells_blue = set(), set()
for letter, xf_i in st3.items():
    rgb = cell_fill_rgb(copy, cell_styles(copy, "Laptop", r3, "xl/worksheets/sheet6.xml")[1], xf_i)
    if rgb == "FFFFC7CE":
        cells_red.add(letter)
    elif rgb == "FFDDEBF7":
        cells_blue.add(letter)
hdr_by_letter = dict(zip("ABCDEFGHIJKLMNOPQRST", "ABCDEFGHIJKLMNOPQRST"))
# header letters of Laptop: col A=No. B=Name C=Device Name D=E Code E=Brand F=Model G=Part H=Serial I=Size J=CPU K=CPU Gen L=Ram M=Ram Gen N=Vga O=Vga Brand P=CD Q=Lookup R=Network Name S=IP T=MAC
print("red letters:", sorted(cells_red), "blue letters:", len(cells_blue))
assert cells_red == {"A", "L"}, sorted(cells_red)  # No. + Ram
assert "B" in cells_blue

# manual red button -> whole row red only
vals3 = dict(vals)
vals3["Ram"] = "8 GB"
res4 = inv.save_item("Laptop", vals3, "BLUE-TEST", "9900", red=True)
st4, _ = cell_styles(copy, "Laptop", res4["row"], "xl/worksheets/sheet6.xml")
n_red = sum(1 for xf_i in st4.values()
            if cell_fill_rgb(copy, cell_styles(copy, "Laptop", res4["row"], "xl/worksheets/sheet6.xml")[1], xf_i) == "FFFFC7CE")
print("manual red cells:", n_red, "of", len(st4))
assert n_red >= len(st4) - 2
print("ALL TESTS OK")
