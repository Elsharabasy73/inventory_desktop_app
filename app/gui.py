# -*- coding: utf-8 -*-
"""Tkinter GUI for the USB inventory collector."""
import os
import sys
import threading
import traceback
import webbrowser
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

import collector
from inventory import Inventory, backup, snap_to_options, snap_value

APP_TITLE = "ISLA Inventory Collector"
WORKBOOK_NAME = "inventory.xlsx"  # loaded automatically from the program's folder
FIELD_LABELS = [
    ("Brand", "Brand"), ("Model", "Model"), ("Part", "Part"), ("Serial", "Serial"),
    ("Type", "Type"), ("Size", "Size"), ("CPU", "CPU"), ("CPU Gen", "CPU Gen"),
    ("Ram", "Ram"), ("Ram Gen", "Ram Gen"), ("Vga", "Vga"), ("Vga Brand", "Vga Brand"),
    ("CD", "CD"), ("Type2", "Type"),
]


def is_admin():
    try:
        import ctypes
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def app_dir():
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


class ScrollableFrame(ttk.Frame):
    """A frame with a vertical scrollbar: put children in `.inner`.
    The mouse wheel scrolls whichever ScrollableFrame the pointer is over."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0)
        self.vbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vbar.set)
        self.vbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)
        self.inner = ttk.Frame(self.canvas)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>", self._on_inner)
        self.canvas.bind("<Configure>", self._on_canvas)
        self.canvas.bind("<Enter>", lambda _e: self.bind_all("<MouseWheel>", self._on_wheel))
        self.canvas.bind("<Leave>", lambda _e: self.unbind_all("<MouseWheel>"))

    def _on_inner(self, _e=None):
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _on_canvas(self, e):
        self.canvas.itemconfigure(self._win, width=e.width)  # children follow window width

    def _on_wheel(self, e):
        if self.inner.winfo_reqheight() > self.canvas.winfo_height():
            self.canvas.yview_scroll(int(-e.delta / 120) or (-1 if e.delta > 0 else 1), "units")

    def scroll_top(self):
        self.canvas.yview_moveto(0)


class ItemEditor(ttk.LabelFrame):
    """Editable grid of fields for one scanned item (computer / monitor / printer)."""

    KEY_FIELDS = ["Name", "Device Name", "E Code", "Brand", "Model", "Part",
                  "Serial", "Type", "Size", "CPU", "CPU Gen", "Ram", "Ram Gen",
                  "Vga", "Vga Brand", "CD", "Output", "Remarks"]
    NEW_OPTION_COLOR = "#B35900"  # label colour for a value that is not a List option

    def __init__(self, master, title, values, sheet, inv, log, cols=3):
        super().__init__(master, text=f" {title} ", padding=8)
        self.sheet = sheet
        self.inv = inv
        self.log = log
        self.entries = {}
        self.labels = {}
        self.red = False
        self.status_label = None
        self.section = title
        try:
            self.options = inv.list_options(sheet) if inv else {}
        except Exception:
            self.options = {}

        grid = self.entries_grid = ttk.Frame(self)
        grid.pack(fill="both", expand=True)
        editable_manual = ["Name", "E Code", "Device Name"]
        keys = [k for k in self.KEY_FIELDS if k in values
                or k in ("Name", "E Code", "Device Name")]
        # order: Name, Device Name, E Code first
        keys = ["Name", "Device Name", "E Code"] + \
            [k for k in keys if k not in ("Name", "Device Name", "E Code")]
        for i, key in enumerate(keys):
            r, c = divmod(i, cols)
            lbl = ttk.Label(grid, text=key if key != "Type2" else "Type")
            lbl.grid(row=r, column=c * 2, sticky="e", padx=(10, 3), pady=2)
            var = tk.StringVar(value="" if values.get(key) is None else str(values.get(key)))
            opts = self.options.get(key)
            if opts:
                # drop-down of the management List; typing a new value is still allowed
                ent = ttk.Combobox(grid, textvariable=var, values=opts, width=18)
                # Tk's combobox changes its value on mouse-wheel; scroll the page instead
                ent.bind("<MouseWheel>", self._wheel_to_page)
                var.trace_add("write", lambda *_a, k=key: self._mark_new_option(k))
            else:
                ent = ttk.Entry(grid, textvariable=var, width=20)
            ent.grid(row=r, column=c * 2 + 1, sticky="we", padx=(0, 8), pady=2)
            if key in editable_manual:
                ent.configure(font=("Segoe UI", 9, "bold"))
            self.entries[key] = var
            self.labels[key] = lbl
        for c in range(cols):
            grid.columnconfigure(c * 2 + 1, weight=1)
        self.new_opt_label = ttk.Label(self, text="", foreground=self.NEW_OPTION_COLOR)
        self.new_opt_label.pack(fill="x", anchor="w")
        for key in self.entries:
            self._mark_new_option(key)
        bottom = ttk.Frame(self)
        bottom.pack(fill="x", pady=(6, 0))
        self.status_label = ttk.Label(bottom, text="", foreground="#555")
        self.status_label.pack(side="left", fill="x", expand=True)
        self.save_btn = ttk.Button(bottom, text="Save to sheet", command=self.save)
        self.save_btn.pack(side="right", padx=4)
        ttk.Button(bottom, text="Mark as changed (red row)", command=self.save_red).pack(side="right")

    def _wheel_to_page(self, e):
        w = self.master
        while w is not None and not isinstance(w, ScrollableFrame):
            w = getattr(w, "master", None)
        if w is not None:
            w._on_wheel(e)
        return "break"  # never let the wheel change the selected value

    def _mark_new_option(self, key):
        """Colour the label of a field whose value is not one of the List
        options, and list those fields under the grid (they become new options)."""
        opts = self.options.get(key)
        if not opts or key not in self.labels:
            return
        v = self.entries[key].get().strip()
        is_new = bool(v) and snap_value(key, v, opts) is None
        self.labels[key].configure(foreground=self.NEW_OPTION_COLOR if is_new else "")
        self.labels[key].configure(text=(key + " *") if is_new else key)
        new = [k for k in self.labels
               if self.labels[k].cget("text").endswith(" *")]
        self.new_opt_label.configure(
            text=("* Not in the List sheet — pick an option from the drop-down, or save "
                  "to add it as a new option: " + ", ".join(new)) if new else "")

    def collect_values(self):
        out = {}
        for k, var in self.entries.items():
            v = var.get().strip()
            if v != "":
                out[k] = v
        return out

    def _finalize_network(self, res, valid_row_area=True):
        pass  # handled by App

    def apply_result(self, res):
        msg = res.get("message", "")
        self.status_label.config(text=msg)
        if res.get("result") == "changed_red":
            self.save_btn.config(text="Saved (red row) ✓")
        elif res.get("result") == "saved":
            self.save_btn.config(text="Saved ✓")
        elif res.get("result") == "unchanged":
            self.save_btn.config(text="Already inventoried")

    def save(self):
        self._do_save(red=False)

    def save_red(self):
        self._do_save(red=True)

    def _do_save(self, red):
        values = self.collect_values()
        try:
            app = self._ancestor_app()
            res = app.save_item_full(self, self.sheet, values, red)
            self.apply_result(res)
            self.log(self.section + ": " + res.get("message", "saved"))
        except PermissionError:
            messagebox.showerror(APP_TITLE, "Excel file is locked.\nClose it in Excel and try again.")
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Save failed: {e}")
            self.log("ERROR: " + str(e) + "\n" + traceback.format_exc())

    def _ancestor_app(self):
        w = self
        while w is not None and not isinstance(w, App):
            w = getattr(w, "master", None)
        if w is None:
            raise RuntimeError("App not found")
        return w

    def app_callback_network(self, res):
        pass


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1050x760")
        self.minsize(900, 600)
        self.inv = None
        self.xlsx_path = None
        self.scan_data = None

        self._build_ui()
        self._auto_find_xlsx()

    # ---------- UI ----------
    def _build_ui(self):
        top = ttk.Frame(self, padding=8)
        top.pack(fill="x")
        self.path_var = tk.StringVar(value="(no workbook loaded)")
        pathrow = ttk.Frame(top)
        pathrow.pack(fill="x")
        ttk.Label(pathrow, text="Excel file: ").pack(side="left")
        ttk.Label(pathrow, textvariable=self.path_var, foreground="#036").pack(side="left",
                                                                              fill="x", expand=True)
        ttk.Button(pathrow, text="Browse…", command=self.pick_file).pack(side="right")

        actions = ttk.Frame(top)
        actions.pack(fill="x", pady=(6, 0))
        self.scan_btn = ttk.Button(actions, text="🔍  Scan this PC", command=self.do_scan)
        self.scan_btn.pack(side="left")
        ttk.Button(actions, text="📂  Open Excel", command=self.open_excel).pack(side="left", padx=6)
        ttk.Button(actions, text="🌐  Network info", command=self.show_network).pack(side="left")
        self.admin_btn = ttk.Button(actions, text="⬆  Run as Administrator",
                                    command=self.run_admin)
        if not is_admin():  # the exe requests admin at start-up; button is a fallback
            self.admin_btn.pack(side="right")

        self.pbar = ttk.Progressbar(self, mode="indeterminate", length=200)

        self.nb = ttk.Notebook(self)
        self.nb.pack(fill="both", expand=True, padx=8, pady=6)
        self.tab_items = ttk.Frame(self.nb)
        self.tab_manual = ttk.Frame(self.nb)
        self.tab_log = ttk.Frame(self.nb)
        self.nb.add(self.tab_items, text=" Scanned items ")
        self.nb.add(self.tab_manual, text=" Manual entry ")
        self.nb.add(self.tab_log, text=" Log ")

        ttk.Label(self.tab_items, text="Press “Scan this PC”, fill in Name and E Code for each "
                                       "item, then save.").pack(anchor="w", padx=6, pady=6)
        self.items_scroll = ScrollableFrame(self.tab_items)
        self.items_scroll.pack(fill="both", expand=True)
        self.items_holder = self.items_scroll.inner

        self._build_manual_tab()
        self._build_log_tab()

        self.statusbar = ttk.Label(self, text="Ready.", relief="sunken", anchor="w", padding=4)
        self.statusbar.pack(fill="x", side="bottom")

    def _build_manual_tab(self):
        f = self.tab_manual
        ttk.Label(f, text="Add an item that was NOT auto-detected "
                          "(router, UPS, scanner, add-on printer…).",
                  padding=8).pack(anchor="w")
        top = ttk.Frame(f)
        top.pack(fill="x", padx=8)
        ttk.Label(top, text="Sheet:").pack(side="left")
        self.manual_sheet = ttk.Combobox(top, values=["Devices", "Printers", "Monitors",
                                                      "Desktop", "Laptop", "Networks"],
                                         state="readonly", width=12)
        self.manual_sheet.set("Devices")
        self.manual_sheet.pack(side="left", padx=6)
        ttk.Button(top, text="New entry form", command=self.new_manual).pack(side="left", padx=6)
        self.manual_scroll = ScrollableFrame(f)
        self.manual_scroll.pack(fill="both", expand=True)
        self.manual_holder = self.manual_scroll.inner
        self.manual_editor = None

    def new_manual(self):
        if not self._ensure_workbook():
            return
        empty = dict.fromkeys(ItemEditor.KEY_FIELDS, "")
        if self.manual_editor:
            self.manual_editor.destroy()
        self.manual_editor = ItemEditor(self.manual_holder,
                                        f"Manual entry → {self.manual_sheet.get()}",
                                        empty, self.manual_sheet.get(),
                                        self.inv, self._log)
        self.manual_editor.pack(fill="x", padx=8, pady=6)
        self.manual_editor.app_callback_network = self._network_after_save
        self.manual_scroll.scroll_top()

    def _build_log_tab(self):
        frame = ttk.Frame(self.tab_log)
        frame.pack(fill="both", expand=True, padx=6, pady=6)
        self.log_text = tk.Text(frame, height=10, state="disabled", wrap="word")
        bar = ttk.Scrollbar(frame, orient="vertical", command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=bar.set)
        bar.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

    def _log(self, msg):
        def do():
            self.log_text.configure(state="normal")
            self.log_text.insert("end", msg + "\n")
            self.log_text.see("end")
            self.log_text.configure(state="disabled")
        self.after(0, do)

    def _status(self, msg):
        def do():
            self.statusbar.config(text=msg)
        self.after(0, do)

    # ---------- workbook ----------
    def _auto_find_xlsx(self):
        # skip Excel's '~$name.xlsx' lock file (exists while the workbook is open)
        cands = [p for p in os.listdir(app_dir())
                 if p.lower().endswith(".xlsx") and not p.startswith("~$")]
        # prefer the standard workbook name when several .xlsx files are present
        cands.sort(key=lambda p: p.lower() != WORKBOOK_NAME.lower())
        if cands:
            self._use_xlsx(os.path.join(app_dir(), cands[0]))
        else:
            self._status("No .xlsx found next to the program — use Browse…")

    def pick_file(self):
        path = filedialog.askopenfilename(title="Select inventory workbook",
                                          filetypes=[("Excel", "*.xlsx")])
        if path:
            self._use_xlsx(path)

    def _use_xlsx(self, path):
        try:
            self.inv = Inventory(path)
            self.xlsx_path = path
            self.path_var.set(path)
            self._log("Workbook loaded: " + path)
            next_no = None
            try:
                next_no = self.inv.next_no("Desktop")
                self._status(f"Workbook OK. Next No. on Desktop sheet = {next_no}")
            except Exception as e:
                self._status(f"Workbook loaded (check structure): {e}")
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Cannot use file: {e}")

    def _ensure_workbook(self):
        if not self.inv:
            messagebox.showinfo(APP_TITLE, "Select the inventory .xlsx first (Browse…).")
            return False
        return True

    def open_excel(self):
        if self.xlsx_path:
            os.startfile(self.xlsx_path)

    def run_admin(self):
        import ctypes
        try:
            params = " ".join(f'"{a}"' for a in sys.argv[1:])
            exe = sys.executable
            ctypes.windll.shell32.ShellExecuteW(None, "runas", exe, params, None, 1)
            self._log("Restarting with administrator rights…")
        except Exception as e:
            messagebox.showerror(APP_TITLE, f"Could not elevate: {e}")

    # ---------- scanning ----------
    def do_scan(self):
        if not self._ensure_workbook():
            return
        self.scan_btn.config(state="disabled")
        for w in self.items_holder.winfo_children():
            w.destroy()
        self.pbar.pack(fill="x", before=self.nb, padx=8)
        self.pbar.start(12)
        self._status("Scanning this PC… (a few seconds)")
        thread = threading.Thread(target=self._scan_thread, daemon=True)
        thread.start()

    def _scan_thread(self):
        try:
            raw = collector.collect()
            data = collector.normalize(raw)
            self.after(0, lambda: self._scan_done(data))
        except Exception as e:
            self.after(0, lambda: self._scan_error(e))

    def _scan_error(self, e):
        self.pbar.stop()
        self.pbar.pack_forget()
        self.scan_btn.config(state="normal")
        self._status("Scan failed.")
        messagebox.showerror(APP_TITLE, f"Scan failed: {e}\n\nTry 'Run as Administrator'.")
        self._log("Scan error: " + str(e))

    def _scan_done(self, data):
        self.pbar.stop()
        self.pbar.pack_forget()
        self.scan_btn.config(state="normal")
        self.scan_data = data
        comp = data["computer"]
        self._log(f"Scan complete: {comp['Type']} '{comp.get('Brand')} {comp.get('Model')}' "
                  f"serial={comp.get('Serial')}; monitors={len(data['monitors'])}; "
                  f"printers={len(data['printers'])}.")

        sheet = "Laptop" if comp["Type"] == "Laptop" else "Desktop"
        # computer section
        comp_vals = {k: v for k, v in comp.items() if not k.startswith("_")}
        comp_vals = self._snap(sheet, comp_vals)
        comp_vals["Device Name"] = comp.get("_hostname") or ""
        self.computer_editor = ItemEditor(self.items_holder,
                                          f"Computer → {sheet} sheet",
                                          comp_vals, sheet, self.inv, self._log)
        self.computer_editor.pack(fill="x", padx=6, pady=8)
        self.computer_editor.app_callback_network = self._network_after_save
        state = self.inv.analyze(sheet, comp_vals)
        if state["status"] in ("unchanged", "changed", "exists_other"):
            self.computer_editor.apply_result(
                dict(result={"unchanged": "unchanged", "changed": "exists",
                             "exists_other": "exists_other"}[state["status"]]),
                )
            self.computer_editor.status_label.config(
                text=self._describe_state(state))
            if state["diffs"]:
                self._show_diffs(self.computer_editor, state["diffs"])

        if data["monitors"]:
            for i, m in enumerate(data["monitors"], 1):
                vals = self._snap("Monitors", dict(m))
                editor = ItemEditor(self.items_holder,
                                    f"Monitor {i} → Monitors sheet", vals,
                                    "Monitors", self.inv, self._log, cols=4)
                editor.pack(fill="x", padx=6, pady=4)
                editor.app_callback_network = self._network_after_save
                st = self.inv.analyze("Monitors", vals)
                if st["status"] == "unchanged":
                    editor.apply_result(dict(result="unchanged", message=
                    f"Already inventoried (row {st['match'][1]}). "
                    "IP/network not applicable."))
                elif st["status"] == "changed":
                    editor.apply_result(dict(result="changed", message=
                    "Existing monitor data differs — save once and it becomes a red row."))
                    self._show_diffs(editor, st["diffs"])

        if data["printers"]:
            for i, p in enumerate(data["printers"], 1):
                vals = dict(p)
                vals.pop("_raw", None)
                vals.pop("_pnet_name", None)
                vals.pop("_pnet_ip", None)
                vals.pop("_pnet_mac", None)
                vals = self._snap("Printers", vals)
                # Windows can't tell a copier from an inkjet: leave Type/Output
                # empty so they are picked from the List drop-downs
                if vals.get("Type") == "Printer":
                    vals["Type"] = None
                vals.setdefault("Output", None)
                has_serial = bool(vals.get("Serial"))
                title = (f"Printer {i} → Printers sheet"
                         + ("" if has_serial else
                            " (serial not reported — SNMP blocked or"
                            " offline; type it manually)"))
                editor = ItemEditor(self.items_holder, title, vals,
                                    "Printers", self.inv, self._log, cols=4)
                editor.pack(fill="x", padx=6, pady=4)
                editor.app_callback_network = self._network_after_save

        self.items_scroll.scroll_top()
        self.nb.select(self.tab_items)
        self._status("Scan done — review items and save.")

    def _snap(self, sheet, values):
        """Rewrite scanned values to the workbook List spelling where one fits."""
        try:
            out, _missing = snap_to_options(values, self.inv.list_options(sheet))
            return out
        except Exception as e:
            self._log(f"List matching skipped for {sheet}: {e}")
            return values

    def _describe_state(self, state):
        if state["status"] == "unchanged":
            return (f"Already inventoried: row {state['match'][1]} in {state['match'][0]} — no change. "
                    "Saving again will only refresh its IP/network columns.")
        if state["status"] == "changed":
            lines = ["⚠ CHANGED vs row %d in %s — saving adds a NEW red row:" %
                     (state["match"][1], state["match"][0])]
            for f, old, new in state["diffs"]:
                lines.append(f"   • {f}: {old}  →  {new}")
            return "\n".join(lines)
        if state["status"] == "exists_other":
            s, r, _ = state["match"]
            return f"⚠ Same serial already in {s} (row {r}) — saving adds a row here anyway."
        return ""

    def _show_diffs(self, editor, diffs):
        """Highlight changed fields in the editor so the user sees old → new."""
        for f, old, new in diffs:
            if f in editor.entries:
                widgets = [w for w in editor.entries_grid.grid_slaves()
                           if isinstance(w, ttk.Entry)
                           and w.cget("textvariable") == str(editor.entries[f])]
                for w in widgets:
                    w.configure(foreground="#9C0006")

    # ---------- networking ----------
    def show_network(self):
        try:
            data = self.scan_data or collector.normalize(collector.collect())
            net = data["computer"]
            msg = (f"Network: {net.get('_net_name')}\nIP: {net.get('_net_ip')}\n"
                   f"MAC: {net.get('_net_mac')}")
            messagebox.showinfo(APP_TITLE, msg)
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def _network_after_save(self, res):
        """Called after an item is saved: history + refresh IP on its own row."""
        if not self.scan_data:
            return
        comp = self.scan_data["computer"]
        net_name, net_ip, net_mac = comp.get("_net_name"), comp.get("_net_ip"), comp.get("_net_mac")
        if not (net_name or net_ip):
            return
        try:
            if res.get("result") in ("saved", "changed_red"):
                # row already contains network columns because item dict included them
                pass
            elif res.get("result") == "unchanged":
                pass
            listener = getattr(self, "_last_saved", None)
        except Exception:
            pass

    # ---------- item saving with network ----------
    def save_item_full(self, editor, sheet, values, red):
        """Save item + write network history; for new rows, network columns are
        stored inline; for existing rows, refresh IP columns."""
        data = self.scan_data or {}
        comp = data.get("computer", {})
        net_name, net_ip, net_mac = comp.get("_net_name"), comp.get("_net_ip"), comp.get("_net_mac")
        # printers report their OWN network identity, not the PC's
        if sheet == "Printers":
            pnet = [p for p in data.get("printers") or [] if p.get("_pnet_ip")]
            net_name, net_ip, net_mac = None, None, None
            if pnet:
                pr = pnet[0]
                net_name = pr.get("_pnet_name")
                net_ip = pr.get("_pnet_ip")
                net_mac = pr.get("_pnet_mac")
        item_type = {"Laptop": "Laptop", "Desktop": "Desktop", "Monitors": "Monitor",
                     "Printers": "Printer", "Devices": "Device"}.get(sheet, sheet)
        serial = values.get("Serial")
        # inline network columns for new/changed rows (computer + networked devices)
        if sheet in ("Laptop", "Desktop", "Devices", "Printers"):
            values.setdefault("Network Name", net_name)
            values.setdefault("IP", net_ip)
            values.setdefault("MAC", net_mac)
        res = self.inv.save_item(sheet, values, values.get("Name"), values.get("E Code"), red=red)
        # history "Name" prefers the manual name, falls back to Device Name
        hist_name = values.get("Name") or values.get("Device Name") or ""
        if res.get("result") in ("saved", "changed_red"):
            self.inv.write_network(item_type, serial,
                                   hist_name, values.get("E Code"),
                                   net_name, net_ip, net_mac)
        elif res.get("result") == "unchanged" and res.get("match"):
            m_sheet, m_row, _old = res["match"]
            if m_sheet == sheet and sheet in ("Laptop", "Desktop", "Devices", "Printers"):
                self.inv.update_row_network(sheet, m_row, net_name, net_ip, net_mac)
                res["message"] = (f"Already inventoried (row {m_row}) — "
                                  "IP/network columns refreshed; no device row added.")
        return res


def main():
    App().mainloop()


if __name__ == "__main__":
    main()
