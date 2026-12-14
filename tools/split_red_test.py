# -*- coding: utf-8 -*-
"""Test: Model->Part split + per-cell red (only diff fields and No.)."""
import os
import re
import shutil
import sys
import tempfile
import warnings
import zipfile

APP = r"D:\SCAD\ISLA\جرد\inventory_program\app"
sys.path.insert(0, APP)

import collector
import openpyxl
from inventory import Inventory

SRC = r"D:\SCAD\ISLA\جرد\inventory_program\inventory.xlsx"
copy = os.path.join(tempfile.gettempdir(), "islad_split_test.xlsx")
shutil.copy2(SRC, copy)

# 1) normalizer unit test
d = collector.split_model_part({"Model": "Precision 3530", "Part": None})
assert d["Model"] == "Precision" and d["Part"] == "3530", d
d2 = collector.split_model_part({"Model": "Precision 3530", "Part": "PN-9"})
assert d2["Model"] == "Precision 3530" and d2["Part"] == "PN-9", d2
d3 = collector.split_model_part({"Model": "3530", "Part": None})
assert d3["Model"] == "3530" and not d3.get("Part"), d3
print("split unit tests OK")

# 2) real scan split flows into GUI values
raw = collector.collect()
data = collector.normalize(raw)
comp = data["computer"]
print("scan model/part:", repr(comp.get("Model")), repr(comp.get("Part")))

# 3) old-style row ("Precision 3530", no part) vs split scan -> unchanged
inv = Inventory(copy)
ed = collector.__dict__  # noqa (keep namespace warm)
from sheetxml import SheetEditor
se = SheetEditor(copy)
rows, letters, hl, info = se.read_table_rows("Laptop")
# find the ABD-ELRAHMAN old-style row manually from master? Instead inject a
# synthetic old-style row into an empty spot for the test.
values = {k: v for k, v in comp.items() if not k.startswith("_")}
values.pop("No.", None)
values["Serial"] = "TESTSPLIT01"
values["Name"] = "SPLIT-TEST"
values["E Code"] = "7777"
values["Model"] = "Precision 3530"  # old convention stored row
values["Part"] = None
no = inv.next_no("Laptop")
se2 = SheetEditor(copy)
se2.append_rows("Laptop", [dict(values, **{"No.": no})])
se2.save()
res = inv.save_item("Laptop", values, "SPLIT-TEST", "7777")
print("re-scan old-style row:", res["result"], "|", res["message"])
assert res["result"] == "unchanged", res["message"]

# 4) a real change -> new row, only diff fields + No. red
values2 = dict(values)
values2["Ram"] = "8 GB"
inv2 = Inventory(copy)
res2 = inv.save_item("Laptop", values2, "SPLIT-TEST", "7777", red=False)
print("changed save:", res2["result"], "|", res2["message"])
assert res2["result"] == "changed_red"
red_row = res2["row"]

# inspect the written XML: which cells in red_row have red fill
with zipfile.ZipFile(copy) as z:
    wbxml = z.read("xl/workbook.xml").decode()
    rels = z.read("xl/_rels/workbook.xml.rels").decode()
    rel_map = dict(re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"', rels))
    sheets = dict(re.findall(r'<sheet\b[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbxml))
    part = rel_map[sheets["Laptop"]]
    part = part if part.startswith("xl/") else "xl/" + part
    sx = z.read("xl/styles.xml").decode()
# red styles contain FFC7CE fill refs -> find xf indexes with that fill
fill_ids = [m.start() for m in re.finditer(r"FFC7CE", sx)]
fills_sec = re.search(r"<fills\b[^>]*>(.*?)</fills>", sx, re.DOTALL).group(1)
red_fill_id = len(re.findall(r"<fill\b", fills_sec)) - 1
red_xfs = set()
for m in re.finditer(r"<xf\b[^>]*/?>", re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", sx, re.DOTALL).group(1)):
    if re.search(r'fillId="%d"' % red_fill_id, m.group(0)):
        idx_match = re.findall(r"<xf\b", re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", sx, re.DOTALL).group(1)[:m.start()])
        red_xfs.add(len(idx_match))
with zipfile.ZipFile(copy) as z2:
    sheet_x = z2.read(part).decode()
m = re.search(r'<row[^>]*r="%d"[^>]*>(.*?)</row>' % red_row, sheet_x, re.DOTALL)
red_cols, plain_cols = [], []
for cm in re.finditer(r'<c\b([^>]*?)(?:/>|>(.*?)</c>)', m.group(1)):
    ref = re.search(r'r="([A-Z]+)\d+"', cm.group(1)).group(1)
    sm = re.search(r' s="(\d+)"', cm.group(1))
    if sm and int(sm.group(1)) in red_xfs:
        red_cols.append(ref)
    else:
        plain_cols.append(ref)
red_headers = sorted(h for l, h in hl.items() if l in red_cols)
print("RED columns in row", red_row, ":", red_headers)
expect = {"No.", "Model", "Part", "Ram"}
# Part wasn't stored in old row (empty); compare shows fill-gap? compare_items
# skips empty old vs new, so red should be: No. + Ram (+ Model/Part if diffred)
print("expected exactly No. & Ram red; red set:", set(red_headers))
assert set(red_headers) == {"No.", "Ram"}, red_headers
whole_row = len(red_cols) >= len(letters) - 2
print("whole-row red?", whole_row)
assert not whole_row, "should NOT be whole-row red"

# 5) manual red button -> whole row (values must actually differ)
values3 = dict(values)
values3["Ram"] = "32 GB"
res3 = inv.save_item("Laptop", values3, "SPLIT-TEST", "7777", red=True)

# helper: recompute red xf set from the CURRENT styles.xml
def red_xfs_now():
    z2 = zipfile.ZipFile(copy)
    sx2 = z2.read("xl/styles.xml").decode()
    fills_sec = re.search(r"<fills\b[^>]*>(.*?)</fills>", sx2, re.DOTALL).group(1)
    red_fill_id = len(re.findall(r"<fill\b", fills_sec)) - 1
    xfs_sec = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", sx2, re.DOTALL).group(1)
    out = set()
    xfs_list = re.findall(r"<xf\b[^>]*/?>", xfs_sec)
    for i, xf in enumerate(xfs_list):
        if re.search(r'fillId="%d"' % red_fill_id, xf):
            out.add(i)
    return out

red_xfs = red_xfs_now()
with zipfile.ZipFile(copy) as z3:
    sheet_x = z3.read(part).decode()

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    import openpyxl as _op
    _wb = _op.load_workbook(copy)
    _ws = _wb["Laptop"]
    for rr in (21, 22, 23):
        print(f"vals row{rr}:", [_ws.cell(row=rr, column=c).value for c in range(1, 8)])
print("res3 row:", res3["row"], "result:", res3["result"])
m = re.search(r'<row[^>]*r="%d"[^>]*>(.*?)</row>' % res3["row"], sheet_x, re.DOTALL)
cnt = sum(1 for cm in re.finditer(r" s=\"(\d+)\"", m.group(1)) if int(cm.group(1)) in red_xfs)
print("manual red row cells painted:", cnt, "of", len(letters), "| row", res3["row"])
r23 = re.search(r'<row[^>]*r="23"[^>]*>(.*?)</row>', sheet_x, re.DOTALL)
if r23:
    print("row23 sample:", r23.group(1)[:400])
else:
    print("no row23 element")
assert cnt >= len(letters) - 3

with warnings.catch_warnings():
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(copy)
    ws = wb["Laptop"]
    print("rows written:", [ws.cell(row=red_row, column=c).value for c in range(1, 8)])
print("ALL TESTS OK")
