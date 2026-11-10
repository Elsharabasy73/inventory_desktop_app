# -*- coding: utf-8 -*-
"""High-level inventory operations on top of sheetxml.SheetEditor."""
import os
import re
import shutil
import time

from sheetxml import SheetEditor
from collector import split_model_part

DEVICE_SHEETS = ("Laptop", "Desktop", "Monitors", "Printers", "Devices")
AUTO_SHEET_BY_TYPE = {"Laptop": "Laptop", "Desktop": "Desktop"}

# fields we auto-collect & compare for "change detection" (per sheet)
COMPARE_FIELDS = {
    "Laptop": ["Brand", "Model", "Part", "Serial", "Size", "CPU", "CPU Gen",
               "Ram", "Ram Gen", "Vga", "Vga Brand", "CD"],
    "Desktop": ["Brand", "Model", "Part", "Serial", "Type", "CPU", "CPU Gen",
                "Ram", "Ram Gen", "Vga", "Vga Brand", "CD"],
    "Monitors": ["Brand", "Model", "Part", "Serial", "Size"],
    "Printers": ["Brand", "Model", "Part", "Serial", "Type", "Output"],
    "Devices": ["Brand", "Model", "Part", "Serial", "Type"],
}
NETWORK_COLS = ["Network Name", "IP", "MAC"]

# header -> List-sheet column used as a dropdown source (extendable)
LIST_COL_BY_HEADER = {
    "Brand": "A", "Model": "B", "CPU": "C", "CPU Gen": "D", "Ram": "E",
    "Ram Gen": "F", "Vga": "G", "Vga Brand": "H", "CD": "I", "Output": "M",
}
# "Type" maps to a different List column per sheet
TYPE_LIST_COL = {"Desktop": "K", "Printers": "L", "Devices": "N"}
# sheets whose "Size" comes from List col J (monitor sizes)
SIZE_LIST_SHEETS = ("Laptop", "Monitors")
# sizes this close (inches) count as equal ('15.60' == '15.6'); kept small so
# 15.4 and 15.6 stay distinct — rounding of measured panels is done in collector
SIZE_TOLERANCE = 0.05
# spellings used in the management List that differ from what Windows reports
_KEY_ALIASES = {"rayzen": "ryzen", "xenon": "xeon", "aser": "acer",
                "integrated": "builtin", "onboard": "builtin"}


def list_colmap(sheet):
    """{header: List-sheet column letter} for the dropdown-backed fields of a sheet."""
    colmap = dict(LIST_COL_BY_HEADER)
    tcol = TYPE_LIST_COL.get(sheet)
    if tcol:
        colmap["Type"] = tcol
    if sheet in SIZE_LIST_SHEETS:
        colmap["Size"] = "J"
    return colmap


def _key(v):
    """Comparison key: case, spaces, hyphens and dots ignored, List typos aliased.
    'Built-In' == 'built in', 'Rayzen 5' == 'Ryzen 5', 'DDR 4' == 'DDR4'."""
    k = re.sub(r"[\s\-_./()]+", "", str(v).strip().lower())
    for wrong, right in _KEY_ALIASES.items():
        if k.startswith(wrong):
            k = right + k[len(wrong):]
    return k


def _as_float(v):
    try:
        return float(str(v).strip().replace('"', ""))
    except (TypeError, ValueError):
        return None


def snap_value(header, value, options):
    """Return the List option that `value` means, or None when nothing fits.
    Text: same _key(). Size: nearest List size within SIZE_TOLERANCE inches."""
    if value in (None, "") or not options:
        return None
    k = _key(value)
    for opt in options:
        if _key(opt) == k:
            return opt
    if header == "Size":
        f = _as_float(value)
        if f is not None:
            nums = [(abs(_as_float(o) - f), o) for o in options if _as_float(o) is not None]
            if nums:
                d, best = min(nums, key=lambda t: t[0])
                if d <= SIZE_TOLERANCE:
                    return best
    return None


def snap_to_options(values, options):
    """Rewrite values to the List spelling wherever an option fits.
    Returns (new_values, not_in_list) where not_in_list = [(header, value)]
    for filled fields that have options but no fitting one."""
    out = dict(values)
    missing = []
    for header, opts in options.items():
        v = out.get(header)
        if v in (None, ""):
            continue
        hit = snap_value(header, v, opts)
        if hit is not None:
            out[header] = hit
        else:
            missing.append((header, v))
    return out, missing


def backup(path):
    backup_dir = os.path.join(os.path.dirname(path), "backup")
    os.makedirs(backup_dir, exist_ok=True)
    ts = time.strftime("%Y-%m-%d_%H%M%S")
    stem = os.path.splitext(os.path.basename(path))[0]
    dst = os.path.join(backup_dir, f"{stem}_{ts}.xlsx")
    shutil.copy2(path, dst)
    return dst


def _norm(v):
    if v is None:
        return ""
    return str(v).strip().lower()


def compare_items(old, new, fields):
    """Return list of (field, old, new) where both old & new are non-empty
    and differ (fill-in-empty-value gaps are NOT treated as changes)."""
    diffs = []
    for f in fields:
        ov, nv = _norm(old.get(f)), _norm(new.get(f))
        if ov and nv and ov != nv:
            diffs.append((f, old.get(f), new.get(f)))
    return diffs


def row_matches_serial(rowdict, serial):
    s = _norm(rowdict.get("Serial"))
    return bool(serial) and s == _norm(serial)


class Inventory:
    """Facade for the GUI. Creates a fresh SheetEditor per file operation."""

    def __init__(self, path):
        self.path = path

    # -------------- helpers --------------
    def next_no(self, sheet):
        ed = SheetEditor(self.path)
        rows, letters, hl, info = ed.read_table_rows(sheet)
        no_header = info["headers"][0]  # "No."
        mx = 0
        for rd in rows:
            v = rd["values"].get(no_header)
            try:
                mx = max(mx, int(float(v)))
            except (TypeError, ValueError):
                pass
        return (mx or 0) + 1

    def find_serial(self, serial, sheets=DEVICE_SHEETS):
        matches = []
        for sheet in sheets:
            ed = SheetEditor(self.path)
            rows, letters, hl, info = ed.read_table_rows(sheet)
            for rd in rows:
                if rd["empty"]:
                    continue
                if row_matches_serial(rd["values"], serial):
                    matches.append((sheet, rd["row"], rd["values"]))
        return matches

    def networks_find(self, serial, network_name):
        try:
            ed = SheetEditor(self.path)
            rows, letters, hl, info = ed.read_table_rows("Networks")
        except (KeyError, ValueError):
            return None
        for rd in rows:
            if rd["empty"]:
                continue
            v = rd["values"]
            if _norm(v.get("Serial")) == _norm(serial) and \
                    _norm(v.get("Network Name")) == _norm(network_name):
                v = dict(v)
                v["row"] = rd["row"]
                return v
        return None

    # -------------- duplicate analysis --------------
    def analyze(self, sheet, item):
        """Check if item already exists. Returns:
        status: 'new' | 'unchanged' | 'changed' | 'exists_other'
        match: (sheet,row,oldvals) or None ; diffs: [(field, old, new)]
        Among several rows with the same serial, the one with the fewest
        differences is reported (so re-scanning a just-added device is not
        falsely flagged as changed)."""
        serial = item.get("Serial")
        item_n = split_model_part(item)
        if serial:
            matches = self.find_serial(serial)
            own = [m for m in matches if m[0] == sheet]
            other = [m for m in matches if m[0] != sheet]
            if own:
                scored = []
                for sheet_name, row, oldvals in own:
                    # old workbook rows may predate the Model/Part split;
                    # normalize both sides so they don't show as false changes
                    diff = compare_items(split_model_part(dict(oldvals)), item_n,
                                         COMPARE_FIELDS.get(sheet, []))
                    scored.append((len(diff), sheet_name, row, oldvals, diff))
                scored.sort(key=lambda t: (t[0], t[2]))
                _, sheet_name, row, oldvals, diff = scored[0]
                status = "changed" if diff else "unchanged"
                return dict(status=status, match=(sheet_name, row, oldvals), diffs=diff)
            if other:
                return dict(status="exists_other", match=other[0], diffs=[])
        else:
            # no serial: match on Brand + Model
            ed = SheetEditor(self.path)
            rows, letters, hl, info = ed.read_table_rows(sheet)
            scored = []
            for rd in rows:
                if rd["empty"]:
                    continue
                vals = split_model_part(dict(rd["values"]))
                if _norm(vals.get("Brand")) == _norm(item_n.get("Brand")) and \
                        _norm(vals.get("Model")) == _norm(item_n.get("Model")):
                    diff = compare_items(vals, item_n, COMPARE_FIELDS.get(sheet, []))
                    scored.append((len(diff), rd["row"], vals, diff))
            if scored:
                scored.sort(key=lambda t: (t[0], t[1]))
                _, row, vals, diff = scored[0]
                return dict(status="changed" if diff else "unchanged",
                            match=(sheet, row, vals), diffs=diff)
        return dict(status="new", match=None, diffs=[])

    # -------------- dropdown list (List sheet) --------------
    @staticmethod
    def _read_list_columns(ed):
        """{column letter: [cell values in row order]} of the List sheet (header skipped)."""
        from xml.sax.saxutils import unescape
        part = ed.sheet_map["List"]["xml"]
        lx = ed.parts[part].decode("utf-8")
        sst = []
        if "xl/sharedStrings.xml" in ed.parts:
            sst_x = ed.parts["xl/sharedStrings.xml"].decode("utf-8")
            for m in re.finditer(r"<si\b[^>]*>(.*?)</si>", sst_x, re.DOTALL):
                texts = re.findall(r"<t(?:\b[^>]*)?>(.*?)</t>", m.group(1), re.DOTALL)
                sst.append(unescape("".join(texts)) if texts else "")
        cols = {}
        for cm in re.finditer(r'<c\b([^>]*?)(?:/>|>(.*?)</c>)', lx, re.DOTALL):
            ref = re.search(r'r="([A-Z]+)(\d+)"', cm.group(1))
            if not ref or ref.group(2) == "1":
                continue  # no ref / header row
            vm = re.search(r"<v>(\d+)</v>", cm.group(2) or "")
            if 't="s"' in cm.group(1) and vm:
                v = sst[int(vm.group(1))]
            else:
                texts = re.findall(r"<t(?:\b[^>]*)?>(.*?)</t>", cm.group(2) or "", re.DOTALL)
                vm2 = re.search(r"<v>([^<]*)</v>", cm.group(2) or "")
                v = unescape("".join(texts)) if texts else (vm2.group(1) if vm2 else "")
                f = _as_float(v)
                if f is not None and not texts:
                    v = str(int(f)) if f == int(f) else str(f)  # 23.0 -> '23'
            if str(v).strip():
                cols.setdefault(ref.group(1), []).append(str(v).strip())
        return cols

    def list_options(self, sheet):
        """{header: [List options]} for the dropdown-backed fields of `sheet`."""
        try:
            cols = self._read_list_columns(SheetEditor(self.path))
        except (KeyError, ValueError):
            return {}
        return {h: cols.get(c, []) for h, c in list_colmap(sheet).items()}

    def extend_list_choices(self, values, sheet):
        """Append a value to its List-sheet dropdown column only when no
        existing option fits (values are snapped to List spelling first, so
        'built in' or 'Ryzen 5' never create near-duplicates).
        Returns list of (header, col, value) actually added."""
        colmap = list_colmap(sheet)
        ed = SheetEditor(self.path)
        cols = self._read_list_columns(ed)
        existing = {c: {_key(v) for v in vs} for c, vs in cols.items()}

        added = []
        for header, col in colmap.items():
            val = values.get(header)
            if val in (None, ""):
                continue
            if header == "Model":
                val = split_model_part({"Model": val})["Model"]
            if _key(val) in existing.get(col, set()):
                continue
            if header == "Size" and snap_value("Size", val, cols.get(col, [])):
                continue
            ed.append_list_cell(col, val)
            existing.setdefault(col, set()).add(_key(val))
            added.append((header, col, val))
        if added:
            ed.save(self.path)
        return added

    # -------------- network history --------------
    def write_network(self, item_type, serial, name, ecode, net_name, net_ip, net_mac):
        if not (net_name or net_ip):
            return
        now = time.strftime("%Y-%m-%d %H:%M")
        existing = self.networks_find(serial, net_name)
        ed = SheetEditor(self.path)
        if existing:
            if _norm(existing.get("IP")) != _norm(net_ip):
                ed.update_cells("Networks", existing["row"], {"Date": now, "IP": net_ip})
        else:
            ed = SheetEditor(self.path)
            ed.append_rows("Networks", [{
                "Date": now, "Name": name, "E Code": ecode, "Serial": serial,
                "Item Type": item_type, "Network Name": net_name,
                "IP": net_ip, "MAC": net_mac,
            }], blue_row_indexes=(0,))
        ed.save(self.path)

    def update_row_network(self, sheet, row, net_name, net_ip, net_mac):
        ed = SheetEditor(self.path)
        ed.update_cells(sheet, row, dict(zip(NETWORK_COLS, (net_name, net_ip, net_mac))))
        ed.save(self.path)

    # -------------- saving items --------------
    def save_item(self, sheet, item, name, ecode, red=False, force=False):
        """Append item to its sheet.
        Returns dict(result=..., row=..., diffs=..., message=...)."""
        # write the List's own spelling ('built in' -> 'Built-In', 15.3 -> 15.6)
        item, _missing = snap_to_options(item, self.list_options(sheet))
        res = self.analyze(sheet, item)
        status = res["status"]
        if status == "unchanged" and not force:
            return dict(result="unchanged", row=res["match"][1],
                        diffs=[], match=res["match"],
                        message=f"Already inventoried: row {res['match'][1]} in {res['match'][0]} (no change).")
        values = dict(item)
        values["No."] = self.next_no(sheet)
        backup(self.path)  # safety copy before writing, as promised in README
        if name:
            values["Name"] = name
        if ecode not in (None, ""):
            values["E Code"] = ecode
        for k, v in list(values.items()):
            if v is None:
                del values[k]
        ed = SheetEditor(self.path)
        red_indexes = (0,) if (red or status == "changed") else ()
        # auto-change path: paint ONLY the differing fields (+ the No. number);
        # manual red=True paints the whole row
        red_cells = None
        if red_indexes and not red:
            red_cells = {0: {f for f, _o, _n in res["diffs"]} | {"No."}}
        # program-added rows get a light blue background (red wins where applied)
        blue_indexes = (0,) if not red else ()
        written = ed.append_rows(sheet, [values], red_row_indexes=red_indexes,
                                 red_headers_by_index=red_cells,
                                 blue_row_indexes=blue_indexes)
        ed.save(self.path)
        self.extend_list_choices(values, sheet)
        result = "changed_red" if red_indexes else "saved"
        msgs = {
            "saved": f"Saved to {sheet} row {written[0]}.",
            "changed_red": f"CHANGED device: saved as NEW row {written[0]} in {sheet} (highlighted red). "
                           "Manual update of the old row is up to you.",
        }
        # cross-sheet warning
        if status == "exists_other":
            msgs["saved"] += f"  Warning: same serial already exists in {res['match'][0]} row {res['match'][1]}."
        return dict(result=result, row=written[0], diffs=res["diffs"],
                    match=res["match"], message=msgs[result])
