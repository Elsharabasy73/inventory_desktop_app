# -*- coding: utf-8 -*-
"""Unit test: scanned values are matched to the workbook's List-sheet options
(built-in graphics -> 'Built-In', Xeon model -> Gen, 'Ryzen 5' -> 'Rayzen 5',
laptop panel sizes, no near-duplicate options added). Runs on a COPY."""
import glob
import os
import shutil
import sys
import tempfile

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), os.pardir)
sys.path.insert(0, os.path.join(ROOT, "app"))

import collector  # noqa: E402
from inventory import Inventory, snap_to_options, snap_value  # noqa: E402

fails = []


def check(label, got, want):
    ok = got == want
    print(("PASS " if ok else "FAIL ") + f"{label}: {got!r}" + ("" if ok else f" (want {want!r})"))
    if not ok:
        fails.append(label)


# --- graphics -------------------------------------------------------------
G = 1024 ** 3
check("Intel UHD only", collector._norm_vga([{"name": "Intel(R) UHD Graphics 620", "ram": G}]),
      ("Built-In", "Intel"))
check("Intel Iris Xe", collector._norm_vga([{"name": "Intel(R) Iris(R) Xe Graphics", "ram": 2 * G}]),
      ("Built-In", "Intel"))
check("AMD APU", collector._norm_vga([{"name": "AMD Radeon(TM) Graphics", "ram": 512 * 1024 ** 2}]),
      ("Built-In", "AMD"))
check("AMD Vega 8", collector._norm_vga([{"name": "AMD Radeon Vega 8 Graphics", "ram": G}]),
      ("Built-In", "AMD"))
check("Intel + Nvidia laptop",
      collector._norm_vga([{"name": "Intel(R) UHD Graphics 630", "ram": G},
                           {"name": "NVIDIA Quadro P600", "ram": 2 * G}]),
      ("2 GB", "Nvidia"))
check("AMD discrete RX 580", collector._norm_vga([{"name": "Radeon RX 580 Series", "ram": 4 * G}]),
      ("4 GB", "AMD"))
check("Intel Arc A770 discrete", collector.is_builtin_gpu("Intel(R) Arc(TM) A770 Graphics"), False)
check("Intel Arc iGPU", collector.is_builtin_gpu("Intel(R) Arc(TM) Graphics"), True)
check("ignores RDP adapter",
      collector._norm_vga([{"name": "Microsoft Remote Display Adapter", "ram": 0},
                           {"name": "Intel(R) HD Graphics 530", "ram": G}]),
      ("Built-In", "Intel"))

# --- CPU ------------------------------------------------------------------
check("i7-8850H", collector._norm_cpu("Intel(R) Core(TM) i7-8850H CPU @ 2.60GHz"), ("Ci7", "Gen 8"))
check("i5-1135G7", collector._norm_cpu("11th Gen Intel(R) Core(TM) i5-1135G7 @ 2.40GHz"), ("Ci5", "Gen 11"))
check("Xeon E5-2680 v4", collector._norm_cpu("Intel(R) Xeon(R) CPU E5-2680 v4 @ 2.40GHz"),
      ("Xenon", "E5-2680"))
check("Xeon E5-1650", collector._norm_cpu("Intel(R) Xeon(R) CPU E5-1650 v3 @ 3.50GHz"),
      ("Xenon", "E5-1650"))
check("Ryzen 5", collector._norm_cpu("AMD Ryzen 5 5600G with Radeon Graphics"), ("Ryzen 5", None))

# --- laptop panel size ----------------------------------------------------
check("15.6 panel (34x19 cm)", collector.laptop_panel_size(34, 19), 15.6)
check("15.4 panel (33x21 cm)", collector.laptop_panel_size(33, 21), 15.4)
check("14 panel (31x17 cm)", collector.laptop_panel_size(31, 17), 14)
check("13.3 panel (29x17 cm)", collector.laptop_panel_size(29, 17), 13.3)

# --- matching against the real List sheet (on a copy) --------------------
src = next((p for p in glob.glob(os.path.join(ROOT, "*.xlsx"))
            if not os.path.basename(p).startswith("~$")), None)
assert src, "workbook not found next to the program"
tmpdir = tempfile.mkdtemp(prefix="islad_list_match_")
copy = os.path.join(tmpdir, "test.xlsx")
shutil.copy2(src, copy)
inv = Inventory(copy)
opts = inv.list_options("Laptop")
print("List options read:", {k: len(v) for k, v in opts.items()})
check("List has Built-In", "Built-In" in opts["Vga"], True)

snapped, missing = snap_to_options(
    {"Brand": "dell", "CPU": "Ryzen 5", "Ram": "16GB", "Ram Gen": "DDR4", "Vga": "built in",
     "Vga Brand": "INTEL", "CD": "none", "Size": "15.60", "Model": "Precision"}, opts)
check("brand case", snapped["Brand"], "Dell")
check("Ryzen -> List spelling", snapped["CPU"], "Rayzen 5")
check("16GB", snapped["Ram"], "16 GB")
check("DDR4", snapped["Ram Gen"], "DDR 4")
check("built in", snapped["Vga"], "Built-In")
check("INTEL", snapped["Vga Brand"], "Intel")
check("none", snapped["CD"], "None")
check("15.60", snapped["Size"], "15.6")
check("nothing missing", missing, [])
check("15.4 stays 15.4", snap_value("Size", "15.4", opts["Size"]), "15.4")
check("unknown RAM not snapped", snap_value("Ram", "24 GB", opts["Ram"]), None)

# saving a value that matches after snapping must NOT add a List duplicate
before = inv.list_options("Laptop")
added = inv.extend_list_choices({"Vga": "Built-In", "CPU": "Rayzen 5", "Ram Gen": "DDR 4"}, "Laptop")
check("no duplicate options added", added, [])
check("List unchanged", inv.list_options("Laptop"), before)
shutil.rmtree(tmpdir, ignore_errors=True)

print("\n" + ("ALL PASS" if not fails else f"{len(fails)} FAILED: {fails}"))
sys.exit(1 if fails else 0)
