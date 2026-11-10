# -*- coding: utf-8 -*-
"""Entry point for the packaged ISLA Inventory collector.

Runtime mode (default): opens the GUI. The workbook (any *.xlsx) is
expected in the same folder as the exe.
Self-test mode (--selftest): runs a scan + a save against a temp COPY of the
workbook next to the exe, writes results to selftest_result.txt, exits.
"""
import os
import sys

RUN_DIR = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) \
    else os.path.dirname(os.path.abspath(__file__))
APP_DIR = RUN_DIR if getattr(sys, "frozen", False) \
    else os.path.join(os.path.dirname(os.path.abspath(__file__)), "app")
for p in (APP_DIR, RUN_DIR):
    if p not in sys.path:
        sys.path.insert(0, p)

# static imports so PyInstaller bundles everything
import collector        # noqa: E402
import gui              # noqa: E402
import inventory as _inv  # noqa: E402
import sheetxml         # noqa: E402
import traceback        # noqa: E402


def selftest():
    import tempfile
    import shutil
    import glob

    lines = []
    try:
        xlsx = next((p for p in glob.glob(os.path.join(RUN_DIR, "*.xlsx"))
                     if not os.path.basename(p).startswith("~$")), None)
        lines.append(f"workbook found: {os.path.basename(xlsx) if xlsx else None}")
        assert xlsx, "no workbook found next to exe"
        copy = os.path.join(tempfile.gettempdir(), "islad_selftest.xlsx")
        shutil.copy2(xlsx, copy)
        iv = _inv.Inventory(copy)
        raw = collector.collect()
        data = collector.normalize(raw)
        comp = data["computer"]
        lines.append(f"scan: {comp.get('Type')} {comp.get('Brand')} {comp.get('Model')} "
                     f"{comp.get('CPU')}/{comp.get('CPU Gen')} {comp.get('Ram')}"
                     f" net={comp.get('_net_name')}/{comp.get('_net_ip')} "
                     f"monitors={len(data['monitors'])}")
        sheet = "Laptop" if comp["Type"] == "Laptop" else "Desktop"
        values = {k: v for k, v in comp.items() if not k.startswith("_")}
        values["Name"] = "SELFTEST-" + str(comp.get("_hostname"))
        values["E Code"] = "SELFTEST"
        res = iv.save_item(sheet, values, "SELFTEST", "SELFTEST")
        lines.append(f"save: {res['result']} row {res.get('row')}")
        for f, o, n in (res.get("diffs") or [])[:6]:
            lines.append(f"diff: {f}: {o} -> {n}")
        lines.append("SELFTEST OK")
    except Exception as e:
        lines.append("SELFTEST FAILED: " + str(e))
        lines.append(traceback.format_exc())
    out = os.path.join(RUN_DIR, "selftest_result.txt")
    with open(out, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines))


def main():
    if "--selftest" in sys.argv:
        selftest()
        return
    gui.main()


if __name__ == "__main__":
    main()
