"""
OpenARCH-R Pro Pricer
ROM Build + Labor planning with wrap rates.

Package with:
    pyinstaller --onefile --windowed --name OpenARCH-R_BOM bom_desktop.py
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from datetime import datetime, date
from dateutil.relativedelta import relativedelta
from openpyxl import load_workbook, Workbook
import os
import sys
import json
import webbrowser
import threading
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs
import requests
import base64
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import calendar
from datetime import timedelta

# ---------------------------------------------------------------------------
CLIENT_ID = os.environ.get("QBO_CLIENT_ID", "")
CLIENT_SECRET = os.environ.get("QBO_CLIENT_SECRET", "")
REDIRECT_URI = "https://developer.intuit.com/v2/OAuth2Playground/RedirectUrl"
SCOPE = "com.intuit.quickbooks.accounting"
AUTH_URL = "https://appcenter.intuit.com/connect/oauth2"
TOKEN_URL = "https://oauth.platform.intuit.com/oauth2/v1/tokens/bearer"
API_BASE = "https://quickbooks.api.intuit.com"
TOKEN_FILE = os.path.join(os.path.expanduser("~"), ".openarch_qbo_tokens.json")
# ---------------------------------------------------------------------------

class OAuthHandler(BaseHTTPRequestHandler):
    code = None
    realm_id = None
    def do_GET(self):
        parsed = urlparse(self.path)
        if parsed.path == "/callback":
            qs = parse_qs(parsed.query)
            OAuthHandler.code = qs.get("code", [None])[0]
            OAuthHandler.realm_id = qs.get("realmId", [None])[0]
            self.send_response(200)
            self.send_header("Content-type", "text/html")
            self.end_headers()
            self.wfile.write(b"<h2>Authorization successful. You can close this window.</h2>")
        else:
            self.send_response(404)
            self.end_headers()
    def log_message(self, format, *args):
        return

class ProPricerApp:
    def __init__(self, root):
        self.root = root
        self.root.title("OpenARCH-R Pro Pricer")
        self.root.geometry("1500x900")

        self.price_history = []
        self.bom_lines = []
        self.access_token = None
        self.refresh_token = None
        self.realm_id = None
        self._load_tokens()

        # ROM parameters
        self.params = {
            "baseline_days": tk.DoubleVar(value=100),
            "stale_days": tk.DoubleVar(value=30),
            "target_margin": tk.DoubleVar(value=0.0),
            "risk_buffer": tk.DoubleVar(value=0.0),
            "surcharge_15": tk.DoubleVar(value=0.25),
            "surcharge_30": tk.DoubleVar(value=0.15),
            "surcharge_60": tk.DoubleVar(value=0.05),
            "surcharge_90": tk.DoubleVar(value=0.0),
            "customer_need_by": tk.StringVar(value=""),
        }

        # Labor rates (from the provided table)
        self.labor_rates = {
            "Fringe": tk.DoubleVar(value=0.4063),
            "OH": tk.DoubleVar(value=1.1699),
            "G&A": tk.DoubleVar(value=0.5486),
            "SubK/Handling": tk.DoubleVar(value=0.0269),
            "Profit": tk.DoubleVar(value=0.10),
            "OHCOM": tk.DoubleVar(value=0.0),
            "GACOM": tk.DoubleVar(value=0.0),
        }

        self.lcats = []          # list of dicts: name, base_rate, allocations
        self.pop_start = tk.StringVar(value="")
        self.pop_end = tk.StringVar(value="")
        self.period_type = tk.StringVar(value="Quarterly")
        self.authenticated = False

        self._build_ui()
        self._prompt_password()

    def _build_ui(self):
        toolbar = ttk.Frame(self.root)
        toolbar.pack(fill="x", padx=6, pady=2)
        ttk.Button(toolbar, text="Save Project", command=self.save_project).pack(side="left", padx=4)
        ttk.Button(toolbar, text="Open Project", command=self.open_project).pack(side="left", padx=4)
        self.project_label = ttk.Label(toolbar, text="No project loaded")
        self.project_label.pack(side="left", padx=10)

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=6, pady=6)

        self.dash_frame = ttk.Frame(self.notebook)
        self.rom_frame = ttk.Frame(self.notebook)
        self.labor_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.dash_frame, text="  Dashboard  ")
        self.notebook.add(self.rom_frame, text="  ROM Build  ")
        self.notebook.add(self.labor_frame, text="  Labor  ")
        self.phase_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.phase_frame, text="  Time Phase  ")

        self._build_dashboard_tab()
        self._build_rom_tab()
        self._build_labor_tab()
        self._build_phase_tab()

    def save_project(self):
        path = filedialog.asksaveasfilename(
            defaultextension=".json",
            filetypes=[("Pro Pricer Project", "*.json"), ("All files", "*.*")],
            title="Save Project"
        )
        if not path:
            return
        bom_serial = []
        for line in self.bom_lines:
            d = dict(line)
            if d.get("latest_date"):
                d["latest_date"] = d["latest_date"].strftime("%Y-%m-%d")
            bom_serial.append(d)
        data = {
            "version": 1,
            "params": {k: v.get() for k, v in self.params.items()},
            "profit": self.labor_rates["Profit"].get(),
            "pop_start": self.pop_start.get(),
            "pop_end": self.pop_end.get(),
            "period_type": self.period_type.get(),
            "lcats": self.lcats,
            "bom_lines": bom_serial,
            "periods": getattr(self, "periods", []),
            "phases": getattr(self, "phases", []),
            "contract_value": self.contract_value.get() if hasattr(self, "contract_value") else 0,
            "dash": {
                "boxes": self.dash_boxes.get() if hasattr(self, "dash_boxes") else 1,
                "mats_risk": self.dash_mats_risk.get() if hasattr(self, "dash_mats_risk") else 0.1,
                "mats_margin": self.dash_mats_margin.get() if hasattr(self, "dash_mats_margin") else 0.3,
                "hrs_buffer": self.dash_labor_hours_buffer.get() if hasattr(self, "dash_labor_hours_buffer") else 0.1,
                "labor_markup": self.dash_labor_markup.get() if hasattr(self, "dash_labor_markup") else 0.3,
                "rom_risk": self.dash_rom_risk.get() if hasattr(self, "dash_rom_risk") else 0.0,
                "vol_threshold": self.dash_vol_threshold.get() if hasattr(self, "dash_vol_threshold") else 5,
                "vol_discount": self.dash_vol_discount.get() if hasattr(self, "dash_vol_discount") else 0.0,
                "additional_mats": self.additional_mats if hasattr(self, "additional_mats") else [],
            },
        }
        try:
            with open(path, "w") as f:
                json.dump(data, f, indent=2)
            self.project_label.config(text=f"Saved: {os.path.basename(path)}")
            messagebox.showinfo("Saved", f"Project saved to\n{path}")
        except Exception as e:
            messagebox.showerror("Save failed", str(e))

    def open_project(self):
        path = filedialog.askopenfilename(
            filetypes=[("Pro Pricer Project", "*.json"), ("All files", "*.*")],
            title="Open Project"
        )
        if not path:
            return
        try:
            with open(path) as f:
                data = json.load(f)
            for k, v in data.get("params", {}).items():
                if k in self.params:
                    self.params[k].set(v)
            if "profit" in data:
                self.labor_rates["Profit"].set(data["profit"])
            self.pop_start.set(data.get("pop_start", ""))
            self.pop_end.set(data.get("pop_end", ""))
            self.period_type.set(data.get("period_type", "Quarterly"))
            self.lcats = data.get("lcats", [])
            self.bom_lines = []
            for d in data.get("bom_lines", []):
                if d.get("latest_date"):
                    try:
                        d["latest_date"] = datetime.strptime(d["latest_date"], "%Y-%m-%d").date()
                    except Exception:
                        d["latest_date"] = None
                self.bom_lines.append(d)
            self.periods = data.get("periods", [])
            self.phases = data.get("phases", [])
            if hasattr(self, "contract_value"):
                self.contract_value.set(data.get("contract_value", 0))
            self._refresh_phase_tree()
            dash = data.get("dash", {})
            if hasattr(self, "dash_boxes"):
                self.dash_boxes.set(dash.get("boxes", 1))
                self.dash_mats_risk.set(dash.get("mats_risk", 0.1))
                self.dash_mats_margin.set(dash.get("mats_margin", 0.3))
                self.dash_labor_hours_buffer.set(dash.get("hrs_buffer", 0.1))
                self.dash_labor_markup.set(dash.get("labor_markup", 0.3))
                self.dash_rom_risk.set(dash.get("rom_risk", 0.0))
                if hasattr(self, "dash_vol_threshold"):
                    self.dash_vol_threshold.set(dash.get("vol_threshold", 5))
                    self.dash_vol_discount.set(dash.get("vol_discount", 0.0))
                self.additional_mats = dash.get("additional_mats", [])
                self._refresh_additional_tree()
            if self.periods:
                cols = ["LCAT", "Base Rate", "Cost Rate", "Billable Rate"] + self.periods + ["Total Hours", "Total Cost", "Total Bill", "Profit"]
                self.labor_tree["columns"] = cols
                for c in cols:
                    self.labor_tree.heading(c, text=c)
                    self.labor_tree.column(c, width=110 if c != "LCAT" else 140, anchor="w")
            self._refresh_tree()
            self._refresh_labor_tree()
            if hasattr(self, "refresh_dashboard"):
                self.refresh_dashboard()
            self.project_label.config(text=f"Opened: {os.path.basename(path)}")
            messagebox.showinfo("Opened", f"Loaded project\n{os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Open failed", str(e))

    def _prompt_password(self):
        pwd = simpledialog.askstring("Password", "Enter password to edit knobs (Cancel = view only):", show="*")
        if pwd == "IYAOYAS":
            self.authenticated = True
            messagebox.showinfo("Access", "Knobs unlocked.")
        else:
            self.authenticated = False
            messagebox.showinfo("Access", "View only mode. Knobs are locked.")
            self._lock_knobs()

    def _lock_knobs(self):
        if hasattr(self, "knob_entries"):
            for e in self.knob_entries:
                e.config(state="disabled")

    def _mask_rates(self):
        pass  # no longer used

    # ====================================================================== ROM TAB
    def _build_rom_tab(self):
        top = ttk.Frame(self.rom_frame)
        top.pack(fill="x", padx=8, pady=4)
        ttk.Button(top, text="Load Historical_Purchases.xlsx", command=self.load_history).pack(side="left")
        ttk.Button(top, text="Import BOM from Excel", command=self.import_bom).pack(side="left", padx=6)
        ttk.Button(top, text="Refresh from QuickBooks", command=self.refresh_from_qbo).pack(side="left", padx=6)
        self.file_label = ttk.Label(top, text="No file loaded")
        self.file_label.pack(side="left", padx=10)
        ttk.Button(top, text="Export ROM", command=self.export_rom).pack(side="right", padx=6)
        ttk.Button(top, text="Export BOM to Excel", command=self.export_bom).pack(side="right")
        ttk.Button(top, text="Export Summary", command=self.export_summary).pack(side="right", padx=6)

        param_frame = ttk.LabelFrame(self.rom_frame, text="Parameters")
        param_frame.pack(fill="x", padx=8, pady=4)
        labels = [
            ("Baseline Lead Time (days)", "baseline_days"),
            ("Stale Threshold (days)", "stale_days"),
            ("Target Margin %", "target_margin"),
            ("Default Risk Buffer %", "risk_buffer"),
            ("Surcharge ≤15 days %", "surcharge_15"),
            ("Surcharge ≤30 days %", "surcharge_30"),
            ("Surcharge ≤60 days %", "surcharge_60"),
            ("Surcharge ≤90 days %", "surcharge_90"),
            ("Customer Need By (YYYY-MM-DD)", "customer_need_by"),
        ]
        for i, (lbl, key) in enumerate(labels):
            ttk.Label(param_frame, text=lbl).grid(row=i//3, column=(i%3)*2, sticky="w", padx=4, pady=2)
            ttk.Entry(param_frame, textvariable=self.params[key], width=14 if key == "customer_need_by" else 8).grid(
                row=i//3, column=(i%3)*2+1, padx=4)

        self.summary_var = tk.StringVar(value="Raw: $0  |  Extended: $0  |  Suggested Sell: $0  |  Lines: 0")
        ttk.Label(self.rom_frame, textvariable=self.summary_var, font=("Segoe UI", 10, "bold")).pack(fill="x", padx=8, pady=2)

        entry = ttk.LabelFrame(self.rom_frame, text="Add / Edit Line")
        entry.pack(fill="x", padx=8, pady=4)
        self.ent_vendor_pn = ttk.Entry(entry, width=20)
        self.ent_desc = ttk.Entry(entry, width=40)
        self.ent_qty = ttk.Entry(entry, width=8)
        self.ent_override = ttk.Entry(entry, width=12)
        ttk.Label(entry, text="Vendor PN").grid(row=0, column=0, padx=4)
        self.ent_vendor_pn.grid(row=0, column=1, padx=4)
        ttk.Label(entry, text="Description (if no PN)").grid(row=0, column=2, padx=4)
        self.ent_desc.grid(row=0, column=3, padx=4)
        ttk.Label(entry, text="Qty").grid(row=0, column=4, padx=4)
        self.ent_qty.grid(row=0, column=5, padx=4)
        ttk.Label(entry, text="Override Price").grid(row=0, column=6, padx=4)
        self.ent_override.grid(row=0, column=7, padx=4)
        ttk.Button(entry, text="Add Line", command=self.add_line).grid(row=0, column=8, padx=8)
        ttk.Button(entry, text="Refresh All Prices", command=self.refresh_all).grid(row=0, column=9, padx=4)
        ttk.Button(entry, text="Edit Selected", command=self.edit_selected).grid(row=0, column=10, padx=4)
        ttk.Button(entry, text="Delete Selected", command=self.delete_selected).grid(row=0, column=11, padx=4)

        cols = ("Include", "Vendor", "Vendor PN", "Description", "Qty", "Latest Price", "Latest Date", "Source", "Override", "Risk %", "Effective", "Extended")
        self.tree = ttk.Treeview(self.rom_frame, columns=cols, show="headings", height=12)
        for c in cols:
            self.tree.heading(c, text=c)
            self.tree.column(c, width=100 if c != "Description" else 220, anchor="w")
        self.tree.pack(fill="both", expand=True, padx=8, pady=4)
        self.tree.bind("<Double-1>", self.on_double_click)

        hist_frame = ttk.LabelFrame(self.rom_frame, text="Price History (double-click a BOM line)")
        hist_frame.pack(fill="both", expand=True, padx=8, pady=4)
        hcols = ("Date", "PO", "Vendor", "Vendor PN", "Description", "Qty", "Unit Price")
        self.hist_tree = ttk.Treeview(hist_frame, columns=hcols, show="headings", height=5)
        for c in hcols:
            self.hist_tree.heading(c, text=c)
            self.hist_tree.column(c, width=120, anchor="w")
        self.hist_tree.pack(fill="both", expand=True)

        self.fig = Figure(figsize=(8, 2.2), dpi=100)
        self.ax = self.fig.add_subplot(111)
        self.canvas = FigureCanvasTkAgg(self.fig, master=hist_frame)
        self.canvas.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)
        self.ax.set_title("Price over time")
        self.fig.tight_layout()
        self.canvas.draw()

    # ====================================================================== LABOR TAB
    def _build_labor_tab(self):
        # Only Profit is visible — moved to Dashboard
        # (Labor tab no longer shows rate controls)

        # POP + controls
        ctrl = ttk.Frame(self.labor_frame)
        ctrl.pack(fill="x", padx=8, pady=4)
        ttk.Label(ctrl, text="POP Start (YYYY-MM-DD)").pack(side="left")
        ttk.Entry(ctrl, textvariable=self.pop_start, width=12).pack(side="left", padx=4)
        ttk.Label(ctrl, text="POP End").pack(side="left", padx=(12,0))
        ttk.Entry(ctrl, textvariable=self.pop_end, width=12).pack(side="left", padx=4)
        ttk.Label(ctrl, text="Period").pack(side="left", padx=(12,0))
        ttk.Combobox(ctrl, textvariable=self.period_type, values=["Monthly", "Quarterly"], width=10, state="readonly").pack(side="left", padx=4)
        ttk.Button(ctrl, text="Generate Periods", command=self.generate_periods).pack(side="left", padx=8)
        ttk.Button(ctrl, text="Rename LCAT", command=self.rename_lcat).pack(side="left", padx=4)
        ttk.Button(ctrl, text="Delete LCAT", command=self.delete_lcat).pack(side="left", padx=4)
        ttk.Button(ctrl, text="Calculate", command=self.calculate_labor).pack(side="left", padx=8)
        ttk.Button(ctrl, text="Edit Allocation", command=self.edit_allocation).pack(side="left", padx=4)
        ttk.Button(ctrl, text="Set Total Hours", command=self.set_total_hours).pack(side="left", padx=4)
        ttk.Label(ctrl, text="Labor Hours Buffer %").pack(side="left", padx=(12,0))
        ttk.Entry(ctrl, textvariable=self.dash_labor_hours_buffer, width=6).pack(side="left", padx=4)

        # LCAT entry
        addf = ttk.Frame(self.labor_frame)
        addf.pack(fill="x", padx=8, pady=2)
        ttk.Label(addf, text="New LCAT Name").pack(side="left")
        self.new_lcat_name = ttk.Entry(addf, width=20)
        self.new_lcat_name.pack(side="left", padx=4)
        ttk.Label(addf, text="Base Hourly $").pack(side="left", padx=(12,0))
        self.new_lcat_rate = ttk.Entry(addf, width=10)
        self.new_lcat_rate.pack(side="left", padx=4)
        ttk.Label(addf, text="or Annual Salary $").pack(side="left", padx=(12,0))
        self.new_lcat_salary = ttk.Entry(addf, width=12)
        self.new_lcat_salary.pack(side="left", padx=4)
        ttk.Label(addf, text="or Bill Rate $").pack(side="left", padx=(12,0))
        self.new_lcat_bill = ttk.Entry(addf, width=10)
        self.new_lcat_bill.pack(side="left", padx=4)
        ttk.Label(addf, text="Total Hours (optional)").pack(side="left", padx=(12,4))
        self.new_lcat_hours = ttk.Entry(addf, width=10)
        self.new_lcat_hours.pack(side="left", padx=4)
        ttk.Button(addf, text="Add LCAT", command=self.add_lcat).pack(side="left", padx=6)

        # Labor tree
        self.labor_tree = ttk.Treeview(self.labor_frame, show="headings", height=14)
        self.labor_tree.pack(fill="both", expand=True, padx=8, pady=4)

        self.labor_summary = tk.StringVar(value="Total Labor Cost: $0")
        ttk.Label(self.labor_frame, textvariable=self.labor_summary, font=("Segoe UI", 10, "bold")).pack(fill="x", padx=8, pady=2)

        # Labor chart
        self.labor_fig = Figure(figsize=(8, 2.8), dpi=100)
        self.labor_ax = self.labor_fig.add_subplot(111)
        self.labor_canvas = FigureCanvasTkAgg(self.labor_fig, master=self.labor_frame)
        self.labor_canvas.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=4)
        self.labor_ax.set_title("Labor Hours & Cost over POP")
        self.labor_fig.tight_layout()
        self.labor_canvas.draw()

    def _build_phase_tab(self):
        self.phases = []  # list of dicts

        ctrl = ttk.Frame(self.phase_frame)
        ctrl.pack(fill="x", padx=8, pady=4)
        ttk.Button(ctrl, text="Add Phase", command=self.add_phase).pack(side="left", padx=4)
        ttk.Button(ctrl, text="Delete Phase", command=self.delete_phase).pack(side="left", padx=4)
        ttk.Button(ctrl, text="Edit Phase", command=self.edit_phase).pack(side="left", padx=4)
        ttk.Button(ctrl, text="Recalculate", command=self.calculate_phases).pack(side="left", padx=8)
        ttk.Label(ctrl, text="Total Contract Value $").pack(side="left", padx=(16,4))
        self.contract_value = tk.DoubleVar(value=0)
        ttk.Entry(ctrl, textvariable=self.contract_value, width=14).pack(side="left", padx=4)
        ttk.Label(ctrl, text="(leave 0 to derive from margins)").pack(side="left", padx=4)

        self.phase_tree = ttk.Treeview(
            self.phase_frame,
            columns=("Name", "Boxes", "Start", "Months", "Method", "Notes"),
            show="headings", height=6
        )
        for c, w in [("Name", 130), ("Boxes", 60), ("Start", 100), ("Months", 60), ("Method", 90), ("Notes", 280)]:
            self.phase_tree.heading(c, text=c)
            self.phase_tree.column(c, width=w)
        self.phase_tree.pack(fill="x", padx=8, pady=4)
        self.phase_tree.bind("<Double-1>", lambda e: self.edit_phase())

        self.phase_fig = Figure(figsize=(8, 3.4), dpi=100)
        self.phase_ax = self.phase_fig.add_subplot(111)
        self.phase_canvas = FigureCanvasTkAgg(self.phase_fig, master=self.phase_frame)
        self.phase_canvas.get_tk_widget().pack(fill="both", expand=True, padx=8, pady=4)
        self.phase_ax.set_title("Cumulative Materials, Labor, Revenue & Profit")
        self.phase_fig.tight_layout()
        self.phase_canvas.draw()

        self.phase_summary = tk.StringVar(value="")
        ttk.Label(self.phase_frame, textvariable=self.phase_summary, font=("Segoe UI", 10)).pack(fill="x", padx=8, pady=4)

    def add_phase(self):
        win = tk.Toplevel(self.root)
        win.title("Add Phase")
        win.geometry("380x260")
        win.transient(self.root)
        win.grab_set()
        win.lift()
        win.focus_force()

        ttk.Label(win, text="Phase name").grid(row=0, column=0, padx=8, pady=6, sticky="e")
        name_e = ttk.Entry(win, width=24)
        name_e.grid(row=0, column=1, padx=8, pady=6)
        name_e.insert(0, "Wave 1")

        ttk.Label(win, text="Number of boxes").grid(row=1, column=0, padx=8, pady=6, sticky="e")
        boxes_e = ttk.Entry(win, width=10)
        boxes_e.grid(row=1, column=1, padx=8, pady=6, sticky="w")
        boxes_e.insert(0, "1")

        ttk.Label(win, text="Start (YYYY-MM-DD)").grid(row=2, column=0, padx=8, pady=6, sticky="e")
        start_e = ttk.Entry(win, width=14)
        start_e.grid(row=2, column=1, padx=8, pady=6, sticky="w")
        start_e.insert(0, self.pop_start.get() or "")

        ttk.Label(win, text="Duration (months)").grid(row=3, column=0, padx=8, pady=6, sticky="e")
        months_e = ttk.Entry(win, width=8)
        months_e.grid(row=3, column=1, padx=8, pady=6, sticky="w")
        months_e.insert(0, "3")

        ttk.Label(win, text="Recognition").grid(row=4, column=0, padx=8, pady=6, sticky="e")
        method_var = tk.StringVar(value="POC")
        ttk.Combobox(win, textvariable=method_var, values=["POC", "Milestone"], width=12, state="readonly").grid(row=4, column=1, padx=8, pady=6, sticky="w")

        def save():
            name = name_e.get().strip()
            if not name:
                messagebox.showwarning("Phase", "Enter a name.", parent=win)
                return
            try:
                boxes = int(boxes_e.get() or 1)
                months = int(months_e.get() or 3)
            except ValueError:
                messagebox.showerror("Phase", "Boxes and months must be numbers.", parent=win)
                return
            self.phases.append({
                "name": name,
                "boxes": boxes,
                "start": start_e.get().strip() or self.pop_start.get(),
                "months": months,
                "method": method_var.get(),
                "lcat_pct": {},
                "milestones": [],
            })
            win.destroy()
            self._refresh_phase_tree()
            self.calculate_phases()

        ttk.Button(win, text="Add Phase", command=save).grid(row=5, column=1, padx=8, pady=12, sticky="w")
        name_e.focus_set()

    def delete_phase(self):
        sel = self.phase_tree.selection()
        if not sel:
            return
        idx = self.phase_tree.index(sel[0])
        if 0 <= idx < len(self.phases):
            self.phases.pop(idx)
            self._refresh_phase_tree()
            self.calculate_phases()

    def edit_phase(self):
        sel = self.phase_tree.selection()
        if not sel:
            return
        idx = self.phase_tree.index(sel[0])
        phase = self.phases[idx]
        win = tk.Toplevel(self.root)
        win.title(f"Edit {phase['name']}")
        win.geometry("500x520")
        win.transient(self.root)
        win.grab_set()
        win.lift()
        win.focus_force()

        r = 0
        ttk.Label(win, text="Name").grid(row=r, column=0, padx=10, pady=4, sticky="e")
        name_e = ttk.Entry(win, width=24)
        name_e.insert(0, phase.get("name", ""))
        name_e.grid(row=r, column=1, padx=10, pady=4, sticky="w")

        r += 1
        ttk.Label(win, text="Boxes").grid(row=r, column=0, padx=10, pady=4, sticky="e")
        boxes_e = ttk.Entry(win, width=10)
        boxes_e.insert(0, str(phase.get("boxes", 1)))
        boxes_e.grid(row=r, column=1, padx=10, pady=4, sticky="w")

        r += 1
        ttk.Label(win, text="Start (YYYY-MM-DD)").grid(row=r, column=0, padx=10, pady=4, sticky="e")
        start_e = ttk.Entry(win, width=14)
        start_e.insert(0, phase.get("start", ""))
        start_e.grid(row=r, column=1, padx=10, pady=4, sticky="w")

        r += 1
        ttk.Label(win, text="Months").grid(row=r, column=0, padx=10, pady=4, sticky="e")
        months_e = ttk.Entry(win, width=8)
        months_e.insert(0, str(phase.get("months", 3)))
        months_e.grid(row=r, column=1, padx=10, pady=4, sticky="w")

        r += 1
        ttk.Label(win, text="Recognition Method").grid(row=r, column=0, padx=10, pady=4, sticky="e")
        method_var = tk.StringVar(value=phase.get("method", "POC"))
        ttk.Combobox(win, textvariable=method_var, values=["POC", "Milestone"], width=12, state="readonly").grid(row=r, column=1, padx=10, pady=4, sticky="w")

        r += 1
        ttk.Label(win, text="LCAT fraction of total hours (0.0–1.0):").grid(row=r, column=0, columnspan=2, padx=10, pady=(10,2), sticky="w")
        entries = {}
        for lcat in self.lcats:
            r += 1
            ttk.Label(win, text=lcat["name"]).grid(row=r, column=0, padx=10, pady=1, sticky="e")
            e = ttk.Entry(win, width=8)
            e.insert(0, str(phase["lcat_pct"].get(lcat["name"], 0.0)))
            e.grid(row=r, column=1, padx=10, pady=1, sticky="w")
            entries[lcat["name"]] = e

        r += 1
        ttk.Label(win, text="Milestones (name, % of phase value, month offset):").grid(row=r, column=0, columnspan=2, padx=10, pady=(10,2), sticky="w")
        r += 1
        ms_text = tk.Text(win, height=4, width=46)
        ms_text.grid(row=r, column=0, columnspan=2, padx=10, pady=2)
        for m in phase.get("milestones", []):
            ms_text.insert("end", f"{m.get('name','')},{m.get('pct',0)},{m.get('month_offset',0)}\n")

        def save():
            phase["name"] = name_e.get().strip() or phase["name"]
            try:
                phase["boxes"] = int(boxes_e.get() or 1)
            except ValueError:
                phase["boxes"] = 1
            phase["start"] = start_e.get().strip()
            try:
                phase["months"] = int(months_e.get() or 1)
            except ValueError:
                phase["months"] = 1
            phase["method"] = method_var.get()
            for name, e in entries.items():
                try:
                    phase["lcat_pct"][name] = float(e.get() or 0)
                except Exception:
                    phase["lcat_pct"][name] = 0.0
            phase["milestones"] = []
            for line in ms_text.get("1.0", "end").strip().splitlines():
                parts = [p.strip() for p in line.split(",")]
                if len(parts) >= 2:
                    try:
                        phase["milestones"].append({
                            "name": parts[0],
                            "pct": float(parts[1]),
                            "month_offset": int(parts[2]) if len(parts) > 2 else 0,
                        })
                    except Exception:
                        pass
            win.destroy()
            self._refresh_phase_tree()
            self.calculate_phases()

        r += 1
        ttk.Button(win, text="Save", command=save).grid(row=r, column=1, pady=10, sticky="w")

    def _refresh_phase_tree(self):
        for i in self.phase_tree.get_children():
            self.phase_tree.delete(i)
        for p in self.phases:
            notes = ", ".join(f"{k}:{v:.0%}" for k, v in p["lcat_pct"].items() if v > 0) or "—"
            if p.get("method") == "Milestone" and p.get("milestones"):
                notes = "; ".join(f"{m['name']}@{m['pct']:.0%}" for m in p["milestones"])
            self.phase_tree.insert("", "end", values=(
                p["name"], p["boxes"], p["start"], p["months"], p.get("method", "POC"), notes
            ))

    def calculate_phases(self):
        if not self.phases:
            self.phase_ax.clear()
            self.phase_ax.set_title("Add phases first")
            self.phase_canvas.draw()
            return

        # Materials and labor using the same formulas as the Dashboard
        raw_mats = 0.0
        if hasattr(self, "bom_lines") and self.bom_lines:
            for line in self.bom_lines:
                qty = line.get("qty", 1) or 1
                price = line.get("override") or line.get("override_price") or line.get("latest_price") or 0
                risk = self.params["risk_buffer"].get() if hasattr(self, "params") else 0.0
                raw_mats += price * (1 + risk) * qty
        add_per_box = 0.0
        one_time_add = 0.0
        if hasattr(self, "additional_mats") and self.additional_mats:
            add_per_box = sum(m["qty"] * m["unit"] for m in self.additional_mats if m.get("applies", "Per Box") == "Per Box")
            one_time_add = sum(m["qty"] * m["unit"] for m in self.additional_mats if m.get("applies") == "One-Time")
        mats_risk = self.dash_mats_risk.get() if hasattr(self, "dash_mats_risk") else 0.0
        mats_per_box = (raw_mats + add_per_box) * (1 + mats_risk)

        total_labor_cost = 0.0
        if hasattr(self, "periods") and self.periods and self.lcats:
            try:
                pop_start = datetime.strptime(self.pop_start.get(), "%Y-%m-%d").date()
                pop_end = datetime.strptime(self.pop_end.get(), "%Y-%m-%d").date()
                for lcat in self.lcats:
                    rate = self._cost_rate(lcat["base_rate"])
                    for p in self.periods:
                        pct = lcat["allocations"].get(p, 0)
                        days = self._workdays_in_period(p, pop_start, pop_end)
                        total_labor_cost += days * 8 * pct * rate
                hrs_buffer = self.dash_labor_hours_buffer.get() if hasattr(self, "dash_labor_hours_buffer") else 0.0
                total_labor_cost *= (1 + hrs_buffer)
            except Exception:
                pass

        total_boxes = sum(p.get("boxes", 1) for p in self.phases) or 1
        # Same cost formula as Dashboard
        total_estimated_cost = (mats_per_box * total_boxes) + one_time_add + (total_labor_cost * total_boxes)

        # Derived sell price (same as Dashboard Fully Burdened when contract value is 0)
        mats_margin = self.dash_mats_margin.get() if hasattr(self, "dash_mats_margin") else 0.3
        labor_markup = self.dash_labor_markup.get() if hasattr(self, "dash_labor_markup") else 0.3
        rom_risk = self.dash_rom_risk.get() if hasattr(self, "dash_rom_risk") else 0.0
        mats_suggested = mats_per_box / (1 - mats_margin) if mats_margin < 1 else mats_per_box
        labor_marked = total_labor_cost * (1 + labor_markup)
        derived_value = ((mats_suggested * total_boxes) + one_time_add + (labor_marked * total_boxes)) * (1 + rom_risk)

        # Build monthly buckets
        try:
            pop_start = datetime.strptime(self.pop_start.get(), "%Y-%m-%d").date()
        except Exception:
            pop_start = date.today()
        months = []
        cur = pop_start.replace(day=1)
        for _ in range(24):  # up to 2 years
            months.append(cur)
            # advance month
            if cur.month == 12:
                cur = cur.replace(year=cur.year + 1, month=1)
            else:
                cur = cur.replace(month=cur.month + 1)

        month_mats = [0.0] * len(months)
        month_labor = [0.0] * len(months)
        month_cost = [0.0] * len(months)
        month_rev = [0.0] * len(months)

        total_estimated_cost = (mats_per_box * total_boxes) + one_time_add + (total_labor_cost * total_boxes)
        derived_value = ((mats_suggested * total_boxes) + one_time_add + (labor_marked * total_boxes)) * (1 + rom_risk)

        # Distribute the Dashboard-matched totals across phases for the chart
        for phase in self.phases:
            try:
                ph_start = datetime.strptime(phase["start"], "%Y-%m-%d").date()
            except Exception:
                ph_start = pop_start
            mats = mats_per_box * phase["boxes"]
            if phase is self.phases[0]:
                mats += one_time_add
            labor = total_labor_cost * phase["boxes"]
            phase_cost = mats + labor
            # phase_sell is only used for distribution; total derived_value is already set
            phase_sell = phase_cost * (derived_value / total_estimated_cost) if total_estimated_cost else phase_cost

            ph_months = max(1, int(phase.get("months") or 1))
            monthly_mats = mats / ph_months
            monthly_labor = labor / ph_months
            for i, m in enumerate(months):
                offset = (m.year - ph_start.year) * 12 + (m.month - ph_start.month)
                if 0 <= offset < ph_months:
                    month_mats[i] += monthly_mats
                    month_labor[i] += monthly_labor
                    month_cost[i] += monthly_mats + monthly_labor

            if phase.get("method") == "Milestone" and phase.get("milestones"):
                for ms in phase["milestones"]:
                    offset = int(ms.get("month_offset") or 0)
                    target_year = ph_start.year + (ph_start.month - 1 + offset) // 12
                    target_month = (ph_start.month - 1 + offset) % 12 + 1
                    for i, m in enumerate(months):
                        if m.year == target_year and m.month == target_month:
                            month_rev[i] += (self.contract_value.get() or derived_value) * float(ms.get("pct") or 0)
                            break

        # Use entered contract value if provided, else derived
        total_contract_value = self.contract_value.get() or derived_value

        # POC recognition: incremental percent complete × contract value
        if total_estimated_cost > 0 and total_contract_value > 0:
            cum = 0.0
            prev_pct = 0.0
            for i in range(len(months)):
                cum += month_cost[i]
                pct = min(1.0, cum / total_estimated_cost)
                incr = (pct - prev_pct) * total_contract_value
                # Only add POC revenue for months that have cost and no milestone override already dominating
                if month_cost[i] > 0 and month_rev[i] == 0:
                    month_rev[i] += incr
                prev_pct = pct

        # Cumulative series
        cum_mats = []
        cum_labor = []
        cum_cost = []
        cum_rev = []
        cm = cl = c = r = 0.0
        for i in range(len(months)):
            cm += month_mats[i]
            cl += month_labor[i]
            c += month_cost[i]
            r += month_rev[i]
            cum_mats.append(cm)
            cum_labor.append(cl)
            cum_cost.append(c)
            cum_rev.append(r)
        cum_profit = [rv - cs for rv, cs in zip(cum_rev, cum_cost)]

        self.phase_fig.clear()
        ax = self.phase_fig.add_subplot(111)
        n = len(months)
        labels = [m.strftime("%b %y") for m in months]
        x = list(range(n))
        ax.fill_between(x, 0, cum_mats, color="#2C3E50", alpha=0.7, label="Cumulative Materials")
        ax.fill_between(x, cum_mats, [a+b for a,b in zip(cum_mats, cum_labor)], color="#1ABC9C", alpha=0.7, label="Cumulative Labor")
        ax.plot(x, cum_rev, color="#16A085", linewidth=2, marker="o", markersize=4, label="Recognized Revenue")
        ax.plot(x, cum_profit, color="#95A5A6", linewidth=2, linestyle="--", marker="o", markersize=4, label="Cumulative Profit")

        if n > 0:
            ax.annotate(f"${cum_mats[n-1]:,.0f}", (x[-1], cum_mats[n-1]), textcoords="offset points", xytext=(6, -10), fontsize=8, color="#2C3E50")
            ax.annotate(f"${cum_labor[n-1]:,.0f}", (x[-1], cum_mats[n-1]+cum_labor[n-1]), textcoords="offset points", xytext=(6, 4), fontsize=8, color="#1ABC9C")
            ax.annotate(f"${cum_rev[n-1]:,.0f}", (x[-1], cum_rev[n-1]), textcoords="offset points", xytext=(6, 10), fontsize=8, color="#16A085")
            ax.annotate(f"${cum_profit[n-1]:,.0f}", (x[-1], cum_profit[n-1]), textcoords="offset points", xytext=(6, -12), fontsize=8, color="#95A5A6")

        # Hover tooltip on revenue dots
        annot = ax.annotate("", xy=(0,0), xytext=(12, -60), textcoords="offset points",
                            bbox=dict(boxstyle="round", fc="white", ec="#555", alpha=0.95),
                            fontsize=8, zorder=10, va="top")
        annot.set_visible(False)

        def on_motion(event):
            if event.inaxes != ax or event.xdata is None:
                annot.set_visible(False)
                self.phase_canvas.draw_idle()
                return
            idx = int(round(event.xdata))
            if 0 <= idx < n and abs(event.xdata - idx) < 0.4:
                txt = (f"{labels[idx]}\n"
                       f"Materials:  ${cum_mats[idx]:,.0f}\n"
                       f"Labor:      ${cum_labor[idx]:,.0f}\n"
                       f"Revenue:    ${cum_rev[idx]:,.0f}\n"
                       f"Profit:     ${cum_profit[idx]:,.0f}")
                # Shift left if near the right edge so it stays visible
                xoff = -90 if idx >= n - 2 else 12
                annot.xy = (idx, cum_rev[idx])
                annot.xytext = (xoff, -60)
                annot.set_text(txt)
                annot.set_visible(True)
            else:
                annot.set_visible(False)
            self.phase_canvas.draw_idle()

        if hasattr(self, "_phase_hover_cid"):
            self.phase_canvas.mpl_disconnect(self._phase_hover_cid)
        self._phase_hover_cid = self.phase_canvas.mpl_connect("motion_notify_event", on_motion)

        ax.set_xticks(x)
        ax.set_xticklabels(labels, rotation=45, ha="right", fontsize=9)
        ax.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f"${v:,.0f}"))
        ax.set_ylabel("Dollars", fontsize=10)
        ax.set_title("Cumulative Materials, Labor, Revenue & Profit", fontsize=11, pad=8)
        ax.legend(frameon=False, fontsize=8, loc="upper left")
        ax.grid(True, axis="y", linestyle=":", alpha=0.4)
        self.phase_fig.tight_layout()
        self.phase_fig.subplots_adjust(right=0.88)
        self.phase_canvas.draw()
        self.phase_ax = ax

        final_profit = cum_profit[-1] if cum_profit else 0
        total_add = (add_per_box * total_boxes) + one_time_add
        self.phase_summary.set(
            f"Phases: {len(self.phases)}   Materials (w/ risk): ${(mats_per_box * total_boxes):,.0f}   "
            f"Additional: ${total_add:,.0f}   "
            f"Labor: ${(total_labor_cost * total_boxes):,.0f}   "
            f"Total cost: ${total_estimated_cost:,.0f}   "
            f"Contract value: ${total_contract_value:,.0f}   "
            f"Est. profit: ${final_profit:,.0f}"
        )

    def _build_dashboard_tab(self):
        # Top row: Knobs (left) + Additional Materials (right)
        top_row = ttk.Frame(self.dash_frame)
        top_row.pack(fill="x", padx=8, pady=6)

        knobs = ttk.LabelFrame(top_row, text="Knobs")
        knobs.pack(side="left", fill="both", expand=True, padx=(0, 6))

        self.dash_boxes = tk.DoubleVar(value=1)
        self.dash_mats_risk = tk.DoubleVar(value=0.10)
        self.dash_mats_margin = tk.DoubleVar(value=0.30)
        self.dash_labor_hours_buffer = tk.DoubleVar(value=0.10)
        self.dash_labor_markup = tk.DoubleVar(value=0.30)
        self.dash_rom_risk = tk.DoubleVar(value=0.0)
        self.dash_vol_threshold = tk.DoubleVar(value=5)
        self.dash_vol_discount = tk.DoubleVar(value=0.0)
        self.labor_rates["Profit"] = tk.DoubleVar(value=0.10)
        self.additional_mats = []  # list of dicts: desc, qty, unit

        ttk.Label(knobs, text="Number of Boxes").grid(row=0, column=0, padx=6, pady=4, sticky="e")
        self.ent_boxes = ttk.Entry(knobs, textvariable=self.dash_boxes, width=8)
        self.ent_boxes.grid(row=0, column=1, padx=4)
        ttk.Label(knobs, text="Mats Risk Buffer %").grid(row=0, column=2, padx=6, pady=4, sticky="e")
        self.ent_mats_risk = ttk.Entry(knobs, textvariable=self.dash_mats_risk, width=8)
        self.ent_mats_risk.grid(row=0, column=3, padx=4)
        ttk.Label(knobs, text="Mats Margin %").grid(row=0, column=4, padx=6, pady=4, sticky="e")
        self.ent_mats_margin = ttk.Entry(knobs, textvariable=self.dash_mats_margin, width=8)
        self.ent_mats_margin.grid(row=0, column=5, padx=4)

        ttk.Label(knobs, text="Labor Hours Buffer %").grid(row=1, column=0, padx=6, pady=4, sticky="e")
        self.ent_hrs_buffer = ttk.Entry(knobs, textvariable=self.dash_labor_hours_buffer, width=8)
        self.ent_hrs_buffer.grid(row=1, column=1, padx=4)
        ttk.Label(knobs, text="Labor Markup %").grid(row=1, column=2, padx=6, pady=4, sticky="e")
        self.ent_labor_markup = ttk.Entry(knobs, textvariable=self.dash_labor_markup, width=8)
        self.ent_labor_markup.grid(row=1, column=3, padx=4)
        ttk.Label(knobs, text="Profit %").grid(row=1, column=4, padx=6, pady=4, sticky="e")
        self.ent_profit = ttk.Entry(knobs, textvariable=self.labor_rates["Profit"], width=8)
        self.ent_profit.grid(row=1, column=5, padx=4)

        ttk.Label(knobs, text="ROM Risk % (on top)").grid(row=2, column=0, padx=6, pady=4, sticky="e")
        self.ent_rom_risk = ttk.Entry(knobs, textvariable=self.dash_rom_risk, width=8)
        self.ent_rom_risk.grid(row=2, column=1, padx=4)
        ttk.Label(knobs, text="Vol Disc Threshold").grid(row=2, column=2, padx=6, pady=4, sticky="e")
        self.ent_vol_thresh = ttk.Entry(knobs, textvariable=self.dash_vol_threshold, width=6)
        self.ent_vol_thresh.grid(row=2, column=3, padx=4)
        ttk.Label(knobs, text="Vol Disc %").grid(row=2, column=4, padx=6, pady=4, sticky="e")
        self.ent_vol_disc = ttk.Entry(knobs, textvariable=self.dash_vol_discount, width=6)
        self.ent_vol_disc.grid(row=2, column=5, padx=4)
        ttk.Button(knobs, text="Refresh Dashboard", command=self.refresh_dashboard).grid(row=3, column=5, padx=8, pady=4)

        self.knob_entries = [
            self.ent_boxes, self.ent_mats_risk, self.ent_mats_margin,
            self.ent_hrs_buffer, self.ent_labor_markup, self.ent_profit, self.ent_rom_risk,
            self.ent_vol_thresh, self.ent_vol_disc,
        ]

        # Additional Materials on the right
        add_frame = ttk.LabelFrame(top_row, text="Additional Materials")
        add_frame.pack(side="right", fill="both", expand=True, padx=(6, 0))
        ttk.Label(add_frame, text="Description").grid(row=0, column=0, padx=4, pady=2)
        self.ent_add_desc = ttk.Entry(add_frame, width=28)
        self.ent_add_desc.grid(row=0, column=1, padx=4, pady=2)
        ttk.Label(add_frame, text="Qty").grid(row=0, column=2, padx=4, pady=2)
        self.ent_add_qty = ttk.Entry(add_frame, width=6)
        self.ent_add_qty.grid(row=0, column=3, padx=4, pady=2)
        ttk.Label(add_frame, text="Unit $").grid(row=0, column=4, padx=4, pady=2)
        self.ent_add_unit = ttk.Entry(add_frame, width=8)
        self.ent_add_unit.grid(row=0, column=5, padx=4, pady=2)
        ttk.Label(add_frame, text="Applies").grid(row=0, column=6, padx=4, pady=2)
        self.add_applies = tk.StringVar(value="Per Box")
        ttk.Combobox(add_frame, textvariable=self.add_applies, values=["Per Box", "One-Time"], width=10, state="readonly").grid(row=0, column=7, padx=4, pady=2)
        ttk.Button(add_frame, text="Add", command=self.add_additional_mat).grid(row=0, column=8, padx=4, pady=2)
        ttk.Button(add_frame, text="Delete Selected", command=self.delete_additional_mat).grid(row=0, column=9, padx=4, pady=2)

        self.add_tree = ttk.Treeview(add_frame, columns=("Desc", "Qty", "Unit", "Applies", "Ext"), show="headings", height=4)
        for c in ("Desc", "Qty", "Unit", "Applies", "Ext"):
            self.add_tree.heading(c, text=c)
            self.add_tree.column(c, width=140 if c == "Desc" else 80)
        self.add_tree.grid(row=1, column=0, columnspan=10, sticky="nsew", padx=4, pady=4)
        add_frame.grid_rowconfigure(1, weight=1)
        add_frame.grid_columnconfigure(1, weight=1)

        # Summaries side by side
        top = ttk.Frame(self.dash_frame)
        top.pack(fill="x", padx=8, pady=4)

        left = ttk.LabelFrame(top, text="1 Box")
        left.pack(side="left", fill="both", expand=True, padx=(0, 4))
        self.dash_text_1 = tk.Text(left, height=16, width=48, font=("Consolas", 10), wrap="none")
        self.dash_text_1.pack(fill="both", expand=True, padx=4, pady=4)

        right = ttk.LabelFrame(top, text="Adjusted Boxes")
        right.pack(side="right", fill="both", expand=True, padx=(4, 0))
        self.dash_text_n = tk.Text(right, height=16, width=48, font=("Consolas", 10), wrap="none")
        self.dash_text_n.pack(fill="both", expand=True, padx=4, pady=4)

        # Bottom half: POP labor chart
        bottom = ttk.LabelFrame(self.dash_frame, text="Cost & Profit Comparison")
        bottom.pack(fill="both", expand=True, padx=8, pady=4)
        self.dash_fig = Figure(figsize=(10, 3.2), dpi=100)
        self.dash_ax = self.dash_fig.add_subplot(111)
        self.dash_canvas = FigureCanvasTkAgg(self.dash_fig, master=bottom)
        self.dash_canvas.get_tk_widget().pack(fill="both", expand=True)
        self.dash_fig.tight_layout()

        self.refresh_dashboard()

    def add_additional_mat(self):
        desc = self.ent_add_desc.get().strip()
        if not desc:
            return
        try:
            qty = float(self.ent_add_qty.get() or 0)
            unit = float(self.ent_add_unit.get() or 0)
        except ValueError:
            messagebox.showwarning("Input", "Qty and Unit must be numbers.")
            return
        self.additional_mats.append({"desc": desc, "qty": qty, "unit": unit, "applies": self.add_applies.get()})
        self.ent_add_desc.delete(0, "end")
        self.ent_add_qty.delete(0, "end")
        self.ent_add_unit.delete(0, "end")
        self._refresh_additional_tree()
        self.refresh_dashboard()

    def delete_additional_mat(self):
        sel = self.add_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.additional_mats):
            del self.additional_mats[idx]
        self._refresh_additional_tree()
        self.refresh_dashboard()

    def _refresh_additional_tree(self):
        for i in self.add_tree.get_children():
            self.add_tree.delete(i)
        for i, m in enumerate(self.additional_mats):
            applies = m.get("applies", "Per Box")
            ext = m["qty"] * m["unit"]
            self.add_tree.insert("", "end", iid=str(i), values=(m["desc"], f"{m['qty']:.1f}", f"${m['unit']:,.2f}", applies, f"${ext:,.2f}"))

    def refresh_dashboard(self):
        boxes = self.dash_boxes.get() or 1
        mats_risk = self.dash_mats_risk.get()
        mats_margin = self.dash_mats_margin.get()
        hrs_buffer = self.dash_labor_hours_buffer.get()
        labor_markup = self.dash_labor_markup.get()

        # Materials from ROM + additional
        raw_mats = 0.0
        for line in self.bom_lines:
            price = line.get("override") or line.get("latest_price") or 0
            risk = self.params["risk_buffer"].get()
            eff = price * (1 + risk)
            raw_mats += eff * line.get("qty", 1)
        add_per_box = sum(m["qty"] * m["unit"] for m in self.additional_mats if m.get("applies", "Per Box") == "Per Box")
        add_one_time = sum(m["qty"] * m["unit"] for m in self.additional_mats if m.get("applies") == "One-Time")
        mats_per_box = raw_mats + add_per_box
        rom_risk = self.dash_rom_risk.get()
        vol_thresh = self.dash_vol_threshold.get() or 5
        vol_disc = self.dash_vol_discount.get() or 0.0

        def build_summary(n_boxes):
            mats_with_risk = mats_per_box * (1 + mats_risk)
            mats_suggested = mats_with_risk / (1 - mats_margin) if mats_margin < 1 else mats_with_risk
            # Volume discount applies only to customer materials price after all fees
            disc_applied = vol_disc if n_boxes >= vol_thresh else 0.0
            mats_customer = mats_suggested * (1 - disc_applied)
            total_mats = mats_customer * n_boxes + add_one_time

            total_base_hours = 0.0
            total_labor_cost = 0.0
            try:
                pop_start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
                pop_end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
            except Exception:
                pop_start = pop_end = None

            for lcat in self.lcats:
                cost_rate = self._cost_rate(lcat["base_rate"])
                for p in getattr(self, "periods", []):
                    pct = lcat["allocations"].get(p, 0)
                    if pop_start and pop_end:
                        workdays = self._workdays_in_period(p, pop_start, pop_end)
                        base_hrs = workdays * 8 * pct
                    else:
                        base_hrs = 0
                    total_base_hours += base_hrs
                    total_labor_cost += base_hrs * cost_rate

            hours_with_buffer = total_base_hours * (1 + hrs_buffer)
            labor_cost_buffered = total_labor_cost * (1 + hrs_buffer)
            labor_marked_up = labor_cost_buffered * (1 + labor_markup)
            total_labor = labor_marked_up * n_boxes
            grand_cost = (mats_per_box * (1 + mats_risk) * n_boxes) + add_one_time + (labor_cost_buffered * n_boxes)
            grand_burdened = (total_mats + total_labor) * (1 + rom_risk)
            profit_dollars = grand_burdened - grand_cost

            txt = f"""Boxes: {n_boxes:.0f}

MATERIALS
  ROM Mats:              ${raw_mats:>10,.0f}
  Additional (per box):  ${add_per_box:>10,.0f}
  Additional (one-time): ${add_one_time:>10,.0f}
  Raw Total / Box:       ${mats_per_box:>10,.0f}
  Suggested Per Box:     ${mats_suggested:>10,.0f}
  Vol Disc Applied:      {disc_applied:>9.1%}
  Customer Price / Box:  ${mats_customer:>10,.0f}
  Total Mats:            ${total_mats:>10,.0f}

LABOR
  Base Hours:            {total_base_hours:>10,.0f}
  Hours w/ Buffer:       {hours_with_buffer:>10,.0f}
  Labor Cost:            ${labor_cost_buffered:>10,.0f}
  Marked Up Labor:       ${labor_marked_up:>10,.0f}
  Total Labor:           ${total_labor:>10,.0f}

TOTAL
  Cost:                  ${grand_cost:>10,.0f}
  Fully Burdened:        ${grand_burdened:>10,.0f}
  ROM Risk:              {rom_risk:>9.1%}
  Profit:                ${profit_dollars:>10,.0f}
"""
            return txt

        self.dash_text_1.delete("1.0", "end")
        self.dash_text_1.insert("1.0", build_summary(1))
        self.dash_text_n.delete("1.0", "end")
        self.dash_text_n.insert("1.0", build_summary(boxes))

        # Dashboard chart: 1 vs N boxes + price breakdown
        self._update_dash_chart(boxes, mats_per_box, mats_risk, mats_margin, vol_thresh, vol_disc, rom_risk,
                                raw_mats, add_per_box + add_one_time)

    def _update_dash_chart(self, boxes, mats_per_box, mats_risk, mats_margin, vol_thresh, vol_disc, rom_risk, raw_mats, add_mats):
        self.dash_fig.clear()
        ax1 = self.dash_fig.add_subplot(121)
        ax2 = self.dash_fig.add_subplot(122)

        def calc(n):
            mats_with_risk = mats_per_box * (1 + mats_risk)
            mats_suggested = mats_with_risk / (1 - mats_margin) if mats_margin < 1 else mats_with_risk
            disc = vol_disc if n >= vol_thresh else 0.0
            mats_customer = mats_suggested * (1 - disc)
            # Labor approximation for chart (reuse same logic if available)
            total_labor_cost = 0.0
            try:
                pop_start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
                pop_end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
                for lcat in self.lcats:
                    cost_rate = self._cost_rate(lcat["base_rate"])
                    for p in getattr(self, "periods", []):
                        pct = lcat["allocations"].get(p, 0)
                        workdays = self._workdays_in_period(p, pop_start, pop_end)
                        total_labor_cost += workdays * 8 * pct * cost_rate
            except Exception:
                pass
            hrs_buffer = self.dash_labor_hours_buffer.get()
            labor_markup = self.dash_labor_markup.get()
            labor_cost_buffered = total_labor_cost * (1 + hrs_buffer)
            labor_marked = labor_cost_buffered * (1 + labor_markup)
            total_labor = labor_marked * n
            total_mats = mats_customer * n
            grand_cost = (mats_per_box * (1 + mats_risk) + labor_cost_buffered) * n
            grand_burdened = (total_mats + total_labor) * (1 + rom_risk)
            profit = grand_burdened - grand_cost
            return total_mats, total_labor, profit, mats_suggested, mats_customer, disc

        m1, l1, p1, sug1, cust1, d1 = calc(1)
        mn, ln, pn, sugn, custn, dn = calc(boxes)

        # Left: stacked comparison
        labels = ["1 Box", f"{boxes:.0f} Boxes"]
        x = [0, 1]
        bars_m = ax1.bar(x, [m1, mn], color="#2C3E50", label="Materials")
        bars_l = ax1.bar(x, [l1, ln], bottom=[m1, mn], color="#1ABC9C", label="Labor")
        bars_p = ax1.bar(x, [max(0, p1), max(0, pn)], bottom=[m1+l1, mn+ln], color="#95A5A6", label="Profit")
        ax1.set_xticks(x)
        ax1.set_xticklabels(labels)
        ax1.yaxis.set_major_formatter(plt.FuncFormatter(lambda v, _: f"${v:,.0f}"))
        ax1.set_title("1 Box vs Adjusted Boxes")
        ax1.legend(frameon=False, fontsize=8)
        ax1.set_ylabel("Dollars")

        # Right: KPI panel
        ax2.axis("off")
        ax2.set_title("KPIs  (Adjusted Boxes)", fontsize=11, pad=8)

        # Compute KPIs for adjusted boxes using same logic as Dashboard summary
        n = boxes or 1
        mats_with_risk = mats_per_box * (1 + mats_risk)
        mats_suggested = mats_with_risk / (1 - mats_margin) if mats_margin < 1 else mats_with_risk
        disc = vol_disc if n >= vol_thresh else 0.0
        mats_customer = mats_suggested * (1 - disc)
        add_one_time = sum(m["qty"] * m["unit"] for m in getattr(self, "additional_mats", []) if m.get("applies") == "One-Time")
        total_mats = mats_customer * n + add_one_time

        total_labor_cost = 0.0
        try:
            pop_start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
            pop_end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
            for lcat in self.lcats:
                cost_rate = self._cost_rate(lcat["base_rate"])
                for p in getattr(self, "periods", []):
                    pct = lcat["allocations"].get(p, 0)
                    workdays = self._workdays_in_period(p, pop_start, pop_end)
                    total_labor_cost += workdays * 8 * pct * cost_rate
        except Exception:
            pass
        hrs_buffer = self.dash_labor_hours_buffer.get()
        labor_markup = self.dash_labor_markup.get()
        labor_cost_buffered = total_labor_cost * (1 + hrs_buffer)
        labor_marked = labor_cost_buffered * (1 + labor_markup)
        total_labor = labor_marked * n
        grand_cost = (mats_per_box * (1 + mats_risk) * n) + add_one_time + (labor_cost_buffered * n)
        grand_burdened = (total_mats + total_labor) * (1 + rom_risk)
        profit = grand_burdened - grand_cost

        gm = (profit / grand_burdened) if grand_burdened else 0
        roi = (profit / grand_cost) if grand_cost else 0
        price_per = grand_burdened / n if n else 0
        cost_per = grand_cost / n if n else 0
        mats_cost = (mats_per_box * (1 + mats_risk) * n) + add_one_time
        labor_cost = labor_cost_buffered * n
        mats_pct = (mats_cost / grand_cost) if grand_cost else 0
        labor_pct = (labor_cost / grand_cost) if grand_cost else 0
        add_pct = (add_one_time / grand_cost) if grand_cost else 0

        # Break-even boxes: one-time costs ÷ contribution per box
        # Contribution per box = (profit + one-time) / boxes
        # This stays consistent with the displayed profit.
        contrib_per = ((profit + add_one_time) / n) if n else 0
        be = (add_one_time / contrib_per) if contrib_per > 0 else 0

        kpis = [
            ("Gross Margin", f"{gm:.1%}"),
            ("ROI", f"{roi:.1%}"),
            ("Price / Box", f"${price_per:,.0f}"),
            ("Cost / Box", f"${cost_per:,.0f}"),
            ("Break-even Boxes", f"{be:.1f}" if be else "—"),
            ("Materials % of Cost", f"{mats_pct:.1%}"),
            ("Labor % of Cost", f"{labor_pct:.1%}"),
            ("Additional % of Cost", f"{add_pct:.1%}"),
            ("Profit", f"${profit:,.0f}"),
        ]

        y = 0.92
        for label, val in kpis:
            ax2.text(0.05, y, label, fontsize=9, color="#555", transform=ax2.transAxes, va="top")
            ax2.text(0.95, y, val, fontsize=10, fontweight="bold", color="#2C3E50",
                     transform=ax2.transAxes, va="top", ha="right")
            y -= 0.10

        # Hover tooltips for left chart only
        annot1 = ax1.annotate("", xy=(0,0), xytext=(8,8), textcoords="offset points",
                              bbox=dict(boxstyle="round", fc="white", ec="#555", alpha=0.95),
                              fontsize=9, zorder=10)
        annot1.set_visible(False)

        hover_items = []
        for bar, val in zip(bars_m, [m1, mn]):
            hover_items.append((bar, f"Materials\n${val:,.0f}", ax1, annot1))
        for bar, val in zip(bars_l, [l1, ln]):
            hover_items.append((bar, f"Labor\n${val:,.0f}", ax1, annot1))
        for bar, val in zip(bars_p, [max(0, p1), max(0, pn)]):
            hover_items.append((bar, f"Profit\n${val:,.0f}", ax1, annot1))

        def on_motion(event):
            annot1.set_visible(False)
            for bar, text, ax, annot in hover_items:
                if event.inaxes == ax and bar.contains(event)[0]:
                    annot.xy = (event.xdata, event.ydata)
                    annot.set_text(text)
                    annot.set_visible(True)
                    break
            self.dash_canvas.draw_idle()

        if hasattr(self, "_dash_hover_cid"):
            self.dash_canvas.mpl_disconnect(self._dash_hover_cid)
        self._dash_hover_cid = self.dash_canvas.mpl_connect("motion_notify_event", on_motion)

        self.dash_fig.tight_layout()
        self.dash_canvas.draw()
        self.dash_ax = ax1

    def _update_dash_pop_chart(self):
        # kept for compatibility; no longer used
        pass

    def generate_periods(self):
        try:
            start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
            end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
        except Exception:
            messagebox.showerror("Dates", "Enter valid POP Start and End dates (YYYY-MM-DD).")
            return
        if end < start:
            messagebox.showerror("Dates", "End date must be after start date.")
            return

        periods = []
        if self.period_type.get() == "Monthly":
            cur = date(start.year, start.month, 1)
            while cur <= end:
                periods.append(cur.strftime("%Y-%m"))
                cur = (cur + relativedelta(months=1))
        else:  # Quarterly
            cur = date(start.year, ((start.month-1)//3)*3 + 1, 1)
            while cur <= end:
                q = (cur.month-1)//3 + 1
                periods.append(f"{cur.year}-Q{q}")
                cur = cur + relativedelta(months=3)

        self.periods = periods
        cols = ["LCAT", "Base Rate", "Cost Rate", "Billable Rate"] + periods + ["Total Hours", "Total Cost", "Total Bill", "Profit"]
        self.labor_tree["columns"] = cols
        for c in cols:
            self.labor_tree.heading(c, text=c)
            self.labor_tree.column(c, width=110 if c != "LCAT" else 140, anchor="w")
        self._refresh_labor_tree()
        messagebox.showinfo("Periods", f"Generated {len(periods)} {self.period_type.get().lower()} periods.")

    def add_lcat(self):
        try:
            name = self.new_lcat_name.get().strip()
            if not name:
                messagebox.showinfo("LCAT", "Enter a name for the LCAT.")
                return
            base = 0.0
            salary_txt = ""
            rate_txt = ""
            bill_txt = ""
            if hasattr(self, "new_lcat_salary"):
                salary_txt = self.new_lcat_salary.get().strip()
            if hasattr(self, "new_lcat_rate"):
                rate_txt = self.new_lcat_rate.get().strip()
            if hasattr(self, "new_lcat_bill"):
                bill_txt = self.new_lcat_bill.get().strip()
            if bill_txt:
                billable = float(bill_txt.replace(",", "").replace("$", ""))
                base = self._base_from_billable(billable)
            elif salary_txt:
                base = float(salary_txt.replace(",", "").replace("$", "")) / 2080.0
            elif rate_txt:
                base = float(rate_txt.replace(",", "").replace("$", ""))

            hours_txt = self.new_lcat_hours.get().strip() if hasattr(self, "new_lcat_hours") else ""
            total_hours = float(hours_txt) if hours_txt else 0.0

            lcat = {"name": name, "base_rate": base, "allocations": {}, "total_hours": total_hours}
            # If total hours given and periods exist, spread evenly
            if total_hours > 0 and getattr(self, "periods", []):
                try:
                    pop_start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
                    pop_end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
                    workdays = [self._workdays_in_period(p, pop_start, pop_end) for p in self.periods]
                    total_wd = sum(workdays) or 1
                    for p, wd in zip(self.periods, workdays):
                        # convert hours to fraction of available workdays
                        lcat["allocations"][p] = (total_hours * (wd / total_wd)) / (wd * 8) if wd else 0
                except Exception:
                    pass
            self.lcats.append(lcat)
            self.new_lcat_name.delete(0, "end")
            if hasattr(self, "new_lcat_rate"):
                self.new_lcat_rate.delete(0, "end")
            if hasattr(self, "new_lcat_salary"):
                self.new_lcat_salary.delete(0, "end")
            if hasattr(self, "new_lcat_bill"):
                self.new_lcat_bill.delete(0, "end")
            if hasattr(self, "new_lcat_hours"):
                self.new_lcat_hours.delete(0, "end")

            if not hasattr(self, "periods") or not self.periods:
                self.periods = ["—"]
                cols = ["LCAT", "Base Rate", "Cost Rate", "Billable Rate", "—", "Total Hours", "Total Cost", "Total Bill", "Profit"]
                self.labor_tree["columns"] = cols
                for c in cols:
                    self.labor_tree.heading(c, text=c)
                    self.labor_tree.column(c, width=120, anchor="w")

            self._refresh_labor_tree()
            messagebox.showinfo("Added", f"{name} added at ${base:.2f}/hr")
        except Exception as e:
            messagebox.showerror("Add LCAT failed", str(e))

    def rename_lcat(self):
        sel = self.labor_tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Select an LCAT to rename.")
            return
        idx = int(sel[0])
        new_name = simpledialog.askstring("Rename", "New name:", initialvalue=self.lcats[idx]["name"])
        if new_name:
            self.lcats[idx]["name"] = new_name.strip()
            self._refresh_labor_tree()

    def delete_lcat(self):
        sel = self.labor_tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if messagebox.askyesno("Delete", f"Delete {self.lcats[idx]['name']}?"):
            del self.lcats[idx]
            self._refresh_labor_tree()

    def calculate_labor(self):
        if not hasattr(self, "periods") or not self.periods:
            messagebox.showwarning("Periods", "Generate periods first.")
            return
        self._refresh_labor_tree(calc=True)

    def set_total_hours(self):
        sel = self.labor_tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Select an LCAT first.")
            return
        if not getattr(self, "periods", []):
            messagebox.showwarning("Periods", "Generate periods first.")
            return
        idx = int(sel[0])
        lcat = self.lcats[idx]
        hrs = simpledialog.askfloat("Total Hours", f"Total hours for {lcat['name']} across the full POP:", parent=self.root)
        if not hrs or hrs <= 0:
            return
        try:
            pop_start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
            pop_end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
            workdays = [self._workdays_in_period(p, pop_start, pop_end) for p in self.periods]
            total_wd = sum(workdays) or 1
            for p, wd in zip(self.periods, workdays):
                lcat["allocations"][p] = (hrs * (wd / total_wd)) / (wd * 8) if wd else 0
            lcat["total_hours"] = hrs
            self._refresh_labor_tree(calc=True)
        except Exception as e:
            messagebox.showerror("Hours", str(e))

    def edit_allocation(self):
        sel = self.labor_tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Select an LCAT first.")
            return
        if not hasattr(self, "periods") or not self.periods:
            messagebox.showwarning("Periods", "Generate periods first.")
            return
        idx = int(sel[0])
        lcat = self.lcats[idx]

        win = tk.Toplevel(self.root)
        win.title(f"Allocations — {lcat['name']}")
        win.geometry("320x400")

        ttk.Label(win, text="Enter percent of available work days (e.g. 25 for 25%)").pack(pady=6)
        entries = {}
        frame = ttk.Frame(win)
        frame.pack(fill="both", expand=True, padx=10)
        for i, p in enumerate(self.periods):
            ttk.Label(frame, text=p, width=12).grid(row=i, column=0, sticky="w", pady=2)
            e = ttk.Entry(frame, width=8)
            current = lcat["allocations"].get(p, 0) * 100
            e.insert(0, f"{current:.1f}" if current else "")
            e.grid(row=i, column=1, padx=6, pady=2)
            entries[p] = e
            ttk.Label(frame, text="%").grid(row=i, column=2, sticky="w")

        def save():
            for p, e in entries.items():
                val = e.get().strip()
                if val:
                    try:
                        lcat["allocations"][p] = float(val) / 100.0
                    except ValueError:
                        lcat["allocations"][p] = 0
                else:
                    lcat["allocations"][p] = 0
            self._refresh_labor_tree(calc=True)
            win.destroy()

        ttk.Button(win, text="Save", command=save).pack(pady=10)

    def _cost_rate(self, base):
        """Rate after Fringe, OH, G&A, SubK — before Profit."""
        r = self.labor_rates
        after_fringe = base * (1 + r["Fringe"].get())
        after_oh = after_fringe * (1 + r["OH"].get())
        after_ga = after_oh * (1 + r["G&A"].get())
        return after_ga * (1 + r["SubK/Handling"].get())

    def _billable_rate(self, base):
        """Cost rate plus Profit."""
        return self._cost_rate(base) * (1 + self.labor_rates["Profit"].get())

    def _base_from_billable(self, billable):
        """Reverse the wrap rates to get base cost rate from a bill rate."""
        r = self.labor_rates
        factor = (1 + r["Fringe"].get()) * (1 + r["OH"].get()) * (1 + r["G&A"].get()) * (1 + r["SubK/Handling"].get()) * (1 + r["Profit"].get())
        return billable / factor if factor else billable

    def _workdays_in_period(self, period_label, pop_start, pop_end):
        """Return number of weekdays (Mon-Fri) in the period that fall inside the POP."""
        if self.period_type.get() == "Monthly":
            year, month = map(int, period_label.split("-"))
            first = date(year, month, 1)
            last = date(year, month, calendar.monthrange(year, month)[1])
        else:  # Quarterly  e.g. 2027-Q1
            year = int(period_label[:4])
            q = int(period_label[-1])
            first = date(year, (q-1)*3 + 1, 1)
            last_month = (q-1)*3 + 3
            last = date(year, last_month, calendar.monthrange(year, last_month)[1])

        # Clip to POP
        start = max(first, pop_start)
        end = min(last, pop_end)
        if start > end:
            return 0

        days = 0
        cur = start
        while cur <= end:
            if cur.weekday() < 5:  # Mon-Fri
                days += 1
            cur += timedelta(days=1)
        return days

    def _refresh_labor_tree(self, calc=False):
        for item in self.labor_tree.get_children():
            self.labor_tree.delete(item)
        if not hasattr(self, "periods"):
            return

        try:
            pop_start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
            pop_end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
        except Exception:
            pop_start = pop_end = None

        total_cost = 0
        total_bill = 0
        hrs_buffer = self.dash_labor_hours_buffer.get() if hasattr(self, "dash_labor_hours_buffer") else 0.0
        for i, lcat in enumerate(self.lcats):
            cost_rate = self._cost_rate(lcat["base_rate"])
            billable = self._billable_rate(lcat["base_rate"])
            row = [lcat["name"], f"{lcat['base_rate']:.2f}", f"{cost_rate:.2f}", f"{billable:.2f}"]
            hours_total = 0
            cost_total = 0
            bill_total = 0
            for p in self.periods:
                pct = lcat["allocations"].get(p, 0)
                if pop_start and pop_end:
                    workdays = self._workdays_in_period(p, pop_start, pop_end)
                    base_hrs = workdays * 8
                else:
                    base_hrs = 160 if self.period_type.get() == "Monthly" else 480
                hrs = base_hrs * pct * (1 + hrs_buffer)
                cost = hrs * cost_rate
                bill = hrs * billable
                hours_total += hrs
                cost_total += cost
                bill_total += bill
                if pct:
                    row.append(f"{hrs:.0f} hrs ({pct:.0%})")
                else:
                    row.append("")
            profit = bill_total - cost_total
            row.append(f"{hours_total:.0f}")
            row.append(f"${cost_total:,.0f}")
            row.append(f"${bill_total:,.0f}")
            row.append(f"${profit:,.0f}")
            total_cost += cost_total
            total_bill += bill_total
            self.labor_tree.insert("", "end", iid=str(i), values=row)
        total_profit = total_bill - total_cost
        self.labor_summary.set(
            f"Total Cost: ${total_cost:,.0f}   |   Total Bill: ${total_bill:,.0f}   |   Profit: ${total_profit:,.0f}   |   Hours Buffer: {hrs_buffer:.0%}"
        )
        self._update_labor_chart()

    def _update_labor_chart(self):
        if not hasattr(self, "periods") or not self.periods:
            return
        try:
            pop_start = datetime.strptime(self.pop_start.get().strip(), "%Y-%m-%d").date()
            pop_end = datetime.strptime(self.pop_end.get().strip(), "%Y-%m-%d").date()
        except Exception:
            return

        period_hours = {p: 0.0 for p in self.periods}
        period_cost = {p: 0.0 for p in self.periods}
        for lcat in self.lcats:
            billable = self._billable_rate(lcat["base_rate"])
            for p in self.periods:
                pct = lcat["allocations"].get(p, 0)
                workdays = self._workdays_in_period(p, pop_start, pop_end)
                hrs = workdays * 8 * pct
                period_hours[p] += hrs
                period_cost[p] += hrs * billable

        self.labor_fig.clear()
        ax1 = self.labor_fig.add_subplot(111)
        ax2 = ax1.twinx()

        x = list(range(len(self.periods)))
        hours = [period_hours[p] for p in self.periods]
        costs = [period_cost[p] for p in self.periods]

        bars = ax1.bar(x, hours, color="#4C78A8", alpha=0.75, width=0.6, label="Hours")
        line = ax2.plot(x, costs, color="#E4572E", marker="o", linewidth=2.5, markersize=6, label="Cost")

        ax1.set_xticks(x)
        ax1.set_xticklabels(self.periods, rotation=45, ha="right", fontsize=9)
        ax1.set_ylabel("Hours", color="#4C78A8")
        ax2.set_ylabel("Cost ($)", color="#E4572E")
        ax1.set_title("Labor Hours & Cost over POP", fontsize=11, pad=10)

        # Clean y-limits
        if max(hours) > 0:
            ax1.set_ylim(0, max(hours) * 1.25)
        if max(costs) > 0:
            ax2.set_ylim(0, max(costs) * 1.25)

        # Combined legend
        lines1, labels1 = ax1.get_legend_handles_labels()
        lines2, labels2 = ax2.get_legend_handles_labels()
        ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False)

        self.labor_fig.tight_layout()
        self.labor_canvas.draw()

    def refresh_from_qbo(self):
        if not self.access_token or not self.realm_id:
            messagebox.showwarning("Not connected", "Paste tokens first.")
            return
        if not self._pull_purchase_orders():
            if self._refresh_access_token():
                if not self._pull_purchase_orders():
                    messagebox.showerror("API", "Still failed after token refresh.")
            else:
                messagebox.showwarning("Auth", "Token refresh failed. Get new tokens from the playground and paste them again.")

    def _pull_purchase_orders(self):
        url = f"{API_BASE}/v3/company/{self.realm_id}/query"
        headers = {
            "Authorization": f"Bearer {self.access_token}",
            "Accept": "application/json",
        }
        query = "SELECT * FROM PurchaseOrder MAXRESULTS 1000"
        try:
            r = requests.get(url, headers=headers, params={"query": query, "minorversion": "65"}, timeout=60)
            if r.status_code == 401:
                return False
            r.raise_for_status()
            data = r.json()
        except Exception as e:
            messagebox.showerror("API error", str(e))
            return False

        pos = data.get("QueryResponse", {}).get("PurchaseOrder", [])
        raw_po_count = len(pos)
        self.price_history = []
        skipped = 0
        for po in pos:
            txn_date = po.get("TxnDate")
            try:
                dt = datetime.strptime(txn_date, "%Y-%m-%d").date() if txn_date else None
            except Exception:
                dt = None
            doc = po.get("DocNumber", "")
            vendor = po.get("VendorRef", {}).get("name", "")
            for line in po.get("Line", []):
                detail = line.get("ItemBasedExpenseLineDetail") or line.get("AccountBasedExpenseLineDetail") or {}
                item = detail.get("ItemRef", {}).get("name", "") or detail.get("AccountRef", {}).get("name", "")
                desc = line.get("Description", "") or item
                qty = detail.get("Qty", 1) or 1
                rate = detail.get("UnitPrice") or detail.get("Amount") or 0
                try:
                    qty = float(qty)
                    rate = float(rate)
                except Exception:
                    skipped += 1
                    continue
                if rate > 0 and (item or desc):
                    self.price_history.append({
                        "date": dt,
                        "po": doc,
                        "vendor": vendor,
                        "pn": item,
                        "desc": desc,
                        "qty": qty,
                        "unit_price": rate,
                    })
                else:
                    skipped += 1

        msg = (f"API returned {raw_po_count} PurchaseOrders.\n"
               f"Kept {len(self.price_history)} priced lines.\n"
               f"Skipped {skipped} lines.")
        self.file_label.config(text=f"Loaded {len(self.price_history)} lines from live QuickBooks")
        messagebox.showinfo("QuickBooks", msg)
        self.refresh_all()
        return True

    # ------------------------------------------------------------------ Existing methods (unchanged logic)
    def connect_qbo(self):
        auth_url = (
            f"{AUTH_URL}?client_id={CLIENT_ID}&response_type=code"
            f"&scope={SCOPE}&redirect_uri={REDIRECT_URI}&state=bom"
        )
        webbrowser.open(auth_url)
        messagebox.showinfo(
            "Connect",
            "Browser opened.\n\n"
            "1. Log in to your live QuickBooks company and approve access.\n"
            "2. You will land on the Intuit OAuth2 Playground page.\n"
            "3. Copy the Authorization Code and the Realm ID shown there.\n"
            "4. Click OK, then paste them when prompted."
        )
        code = simpledialog.askstring("Authorization Code", "Paste the Authorization Code:")
        if not code:
            return
        realm = simpledialog.askstring("Realm ID", "Paste the Realm ID (Company ID):")
        if not realm:
            return
        self._exchange_code(code.strip(), realm.strip())

    def paste_tokens(self):
        access = simpledialog.askstring("Access Token", "Paste the access_token from the OAuth Playground:")
        if not access:
            return
        refresh = simpledialog.askstring("Refresh Token", "Paste the refresh_token:")
        if not refresh:
            return
        realm = simpledialog.askstring("Realm ID", "Paste the Realm ID (Company ID):")
        if not realm:
            return
        self.access_token = access.strip()
        self.refresh_token = refresh.strip()
        self.realm_id = realm.strip()
        self._save_tokens()
        messagebox.showinfo("Saved", "Tokens saved. You can now click 'Refresh from QuickBooks'.\n"
                            "Regular users will not need to do this again.")

    def import_bom(self):
        path = filedialog.askopenfilename(
            title="Select Excel file with Vendor PN and Quantity",
            filetypes=[("Excel files", "*.xlsx *.xls")]
        )
        if not path:
            return
        if not self.price_history:
            messagebox.showwarning("No prices", "Load prices first (Excel or QuickBooks) so descriptions and prices can be matched.")
            return
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            imported = 0
            headers = [str(c.value or "").strip().lower() for c in next(ws.iter_rows(min_row=1, max_row=1))]
            pn_col = None
            qty_col = None
            for i, h in enumerate(headers):
                if any(x in h for x in ("vendor pn", "part number", "pn", "part #", "item")):
                    pn_col = i
                if any(x in h for x in ("qty", "quantity", "qnty")):
                    qty_col = i
            if pn_col is None:
                messagebox.showerror("Import", "Could not find a Vendor PN / Part Number column.")
                wb.close()
                return
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or pn_col >= len(row):
                    continue
                pn = str(row[pn_col] or "").strip()
                if not pn:
                    continue
                qty = 1
                if qty_col is not None and qty_col < len(row) and row[qty_col] not in (None, ""):
                    try:
                        qty = float(row[qty_col])
                    except (TypeError, ValueError):
                        qty = 1
                match = self.find_best_match(pn, "")
                line = {
                    "include": True,
                    "vendor": match["vendor"] if match else "",
                    "vendor_pn": pn,
                    "description": match["desc"] if match else "",
                    "qty": qty,
                    "latest_price": match["unit_price"] if match else 0,
                    "latest_date": match["date"] if match else None,
                    "source": match.get("match_type", "") if match else "",
                    "override": None,
                    "risk": self.params["risk_buffer"].get(),
                }
                self.bom_lines.append(line)
                imported += 1
            wb.close()
            self._refresh_tree()
            messagebox.showinfo("Imported", f"Imported {imported} lines. Descriptions and prices filled where matched.")
        except Exception as e:
            messagebox.showerror("Import error", str(e))

    def load_history(self):
        path = filedialog.askopenfilename(title="Select Historical_Purchases.xlsx", filetypes=[("Excel files", "*.xlsx")])
        if not path:
            return
        try:
            wb = load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            self.price_history = []
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or len(row) < 11:
                    continue
                dt = row[0]
                po = str(row[1] or "")
                vendor = str(row[2] or "")
                pn = str(row[5] or "").strip()
                item_desc = str(row[7] or "").strip()
                purch_desc = str(row[8] or "").strip()
                desc = item_desc or purch_desc
                try:
                    qty = float(row[9]) if row[9] not in (None, "") else 0
                    rate = float(row[10]) if row[10] not in (None, "") else 0
                except (TypeError, ValueError):
                    continue
                if rate <= 0 or (not pn and not desc):
                    continue
                if isinstance(dt, datetime):
                    dt = dt.date()
                elif isinstance(dt, str):
                    try:
                        dt = datetime.strptime(dt, "%m/%d/%Y").date()
                    except Exception:
                        continue
                self.price_history.append({
                    "date": dt, "po": po, "vendor": vendor, "pn": pn,
                    "desc": desc, "qty": qty, "unit_price": rate,
                })
            wb.close()
            self.hist_file = path
            self.file_label.config(text=f"Loaded {len(self.price_history)} lines from {os.path.basename(path)}")
            messagebox.showinfo("Loaded", f"{len(self.price_history)} price records loaded.")
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _clean(self, s):
        return (s or "").upper().replace(" ", "").replace("\u200e", "")

    def find_best_match(self, vendor_pn, description, qty=1):
        """Find best historical price, preferring quantity breaks when available."""
        clean_pn = self._clean(vendor_pn)
        clean_desc = self._clean(description)
        candidates = []
        for rec in self.price_history:
            score = 0
            match_type = ""
            cpn = self._clean(rec["pn"])
            cdesc = self._clean(rec["desc"])
            if clean_pn:
                if clean_pn == cpn:
                    score, match_type = 100, "Certified"
                elif clean_pn in cpn or cpn in clean_pn:
                    score, match_type = 60, "Certified"
                elif self._keyword_match(clean_pn, cpn):
                    score, match_type = 30, "Estimated"
            elif clean_desc:
                if clean_desc == cdesc:
                    score, match_type = 80, "Certified"
                elif clean_desc in cdesc or cdesc in clean_desc:
                    score, match_type = 50, "Estimated"
                elif self._keyword_match(clean_desc, cdesc):
                    score, match_type = 25, "Estimated"
            if score > 0:
                candidates.append((score, rec, match_type))
        if not candidates:
            return None
        # Keep only the highest score tier
        max_score = max(c[0] for c in candidates)
        top = [(r, mt) for s, r, mt in candidates if s == max_score]
        # Prefer quantity break you actually qualify for.
        # 1) If any historical qty <= requested qty, take the largest such qty
        #    (best discount you qualify for).
        # 2) If your qty is smaller than every historical order, take the
        #    smallest historical qty (least discount / small-order price).
        # Tie-break on most recent date.
        eligible = [r for r, mt in top if (r.get("qty") or 1) <= qty]
        if eligible:
            best = max(eligible, key=lambda r: (r.get("qty") or 1, r.get("date") or date.min))
        else:
            best = min(top, key=lambda t: ((t[0].get("qty") or 1), -(t[0].get("date") or date.min).toordinal() if t[0].get("date") else 0))[0]
        result = dict(best)
        result["match_type"] = top[0][1] if top else "Certified"
        return result

    def _keyword_match(self, a, b):
        if len(a) < 5 or len(b) < 5:
            return False
        for i in range(len(a) - 4):
            if a[i:i+5] in b:
                return True
        return False

    def add_line(self):
        pn = self.ent_vendor_pn.get().strip()
        desc = self.ent_desc.get().strip()
        try:
            qty = float(self.ent_qty.get() or 1)
        except ValueError:
            qty = 1
        override = self.ent_override.get().strip()
        override_price = float(override) if override else None
        match = self.find_best_match(pn, desc, qty)
        line = {
            "include": True,
            "vendor": match["vendor"] if match else "",
            "vendor_pn": pn or (match["pn"] if match else ""),
            "description": desc or (match["desc"] if match else ""),
            "qty": qty,
            "latest_price": match["unit_price"] if match else 0,
            "latest_date": match["date"] if match else None,
            "source": match.get("match_type", "") if match else "",
            "override": override_price,
            "risk": self.params["risk_buffer"].get(),
        }
        self.bom_lines.append(line)
        self._refresh_tree()
        self.ent_vendor_pn.delete(0, "end")
        self.ent_desc.delete(0, "end")
        self.ent_qty.delete(0, "end")
        self.ent_override.delete(0, "end")

    def delete_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Select a line to delete.")
            return
        idx = int(sel[0])
        if messagebox.askyesno("Delete", f"Delete line {idx + 1}?"):
            del self.bom_lines[idx]
            self._refresh_tree()

    def edit_selected(self):
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo("Select", "Select a line to edit.")
            return
        idx = int(sel[0])
        line = self.bom_lines[idx]

        win = tk.Toplevel(self.root)
        win.title("Edit Line")
        win.geometry("400x250")

        ttk.Label(win, text="Vendor PN").grid(row=0, column=0, padx=8, pady=4, sticky="w")
        e_pn = ttk.Entry(win, width=30)
        e_pn.insert(0, line["vendor_pn"])
        e_pn.grid(row=0, column=1, padx=8, pady=4)

        ttk.Label(win, text="Description").grid(row=1, column=0, padx=8, pady=4, sticky="w")
        e_desc = ttk.Entry(win, width=30)
        e_desc.insert(0, line["description"])
        e_desc.grid(row=1, column=1, padx=8, pady=4)

        ttk.Label(win, text="Qty").grid(row=2, column=0, padx=8, pady=4, sticky="w")
        e_qty = ttk.Entry(win, width=10)
        e_qty.insert(0, str(line["qty"]))
        e_qty.grid(row=2, column=1, padx=8, pady=4, sticky="w")

        ttk.Label(win, text="Override Price").grid(row=3, column=0, padx=8, pady=4, sticky="w")
        e_over = ttk.Entry(win, width=12)
        e_over.insert(0, str(line["override"]) if line["override"] else "")
        e_over.grid(row=3, column=1, padx=8, pady=4, sticky="w")

        def save():
            line["vendor_pn"] = e_pn.get().strip()
            line["description"] = e_desc.get().strip()
            try:
                line["qty"] = float(e_qty.get() or 1)
            except ValueError:
                line["qty"] = 1
            ov = e_over.get().strip()
            line["override"] = float(ov) if ov else None
            # Re-match price if not overridden
            if not line["override"]:
                match = self.find_best_match(line["vendor_pn"], line["description"], line.get("qty", 1))
                if match:
                    line["latest_price"] = match["unit_price"]
                    line["latest_date"] = match["date"]
                    line["source"] = match.get("match_type", "")
                    line["vendor"] = match["vendor"]
            self._refresh_tree()
            win.destroy()

        ttk.Button(win, text="Save", command=save).grid(row=4, column=0, columnspan=2, pady=12)

    def refresh_all(self):
        for line in self.bom_lines:
            if line.get("override"):
                continue
            match = self.find_best_match(line["vendor_pn"], line["description"], line.get("qty", 1))
            if match:
                line["latest_price"] = match["unit_price"]
                line["latest_date"] = match["date"]
                line["source"] = match.get("match_type", "")
                if not line["vendor"]:
                    line["vendor"] = match["vendor"]
                if not line["description"]:
                    line["description"] = match["desc"]
        self._refresh_tree()

    def _refresh_tree(self):
        for item in self.tree.get_children():
            self.tree.delete(item)
        raw = 0
        extended = 0
        today = date.today()
        stale = self.params["stale_days"].get()
        risk = self.params["risk_buffer"].get()
        for i, line in enumerate(self.bom_lines):
            price = line["override"] if line["override"] else line["latest_price"]
            eff = price * (1 + risk)
            ext = eff * line["qty"]
            raw += price * line["qty"]
            extended += ext
            date_str = line["latest_date"].strftime("%Y-%m-%d") if line["latest_date"] else ""
            tags = ("stale",) if line["latest_date"] and (today - line["latest_date"]).days >= stale else ()
            self.tree.insert("", "end", iid=str(i), values=(
                "Yes", line["vendor"], line["vendor_pn"], line["description"], line["qty"],
                f"{price:.2f}", date_str, line["source"], line["override"] or "",
                f"{risk:.0%}", f"{eff:.2f}", f"{ext:.2f}",
            ), tags=tags)
        self.tree.tag_configure("stale", background="#ffff99")
        margin = self.params["target_margin"].get()
        surcharge = self._calc_surcharge()
        suggested = extended / (1 - margin) * (1 + surcharge) if margin < 1 else extended
        self.summary_var.set(
            f"Raw: ${raw:,.2f}  |  Extended: ${extended:,.2f}  |  Suggested Sell: ${suggested:,.2f}  |  Lines: {len(self.bom_lines)}"
        )

    def _calc_surcharge(self):
        need = self.params["customer_need_by"].get().strip()
        if not need:
            return 0
        try:
            need_date = datetime.strptime(need, "%Y-%m-%d").date()
            days = (need_date - date.today()).days
        except Exception:
            return 0
        if days <= 15: return self.params["surcharge_15"].get()
        if days <= 30: return self.params["surcharge_30"].get()
        if days <= 60: return self.params["surcharge_60"].get()
        if days <= 90: return self.params["surcharge_90"].get()
        return 0

    def on_double_click(self, event):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        line = self.bom_lines[idx]
        self._show_history(line["vendor_pn"] or line["description"])

    def _show_history(self, key):
        for item in self.hist_tree.get_children():
            self.hist_tree.delete(item)
        clean_key = self._clean(key)
        matches = [r for r in self.price_history if self._clean(r["pn"]) == clean_key or self._clean(r["desc"]) == clean_key]
        matches.sort(key=lambda x: x["date"] or date.min, reverse=True)
        for r in matches[:200]:
            self.hist_tree.insert("", "end", values=(
                r["date"].strftime("%Y-%m-%d") if r["date"] else "",
                r["po"], r["vendor"], r["pn"], r["desc"], r["qty"], f"{r['unit_price']:.2f}",
            ))

        # Update chart
        self.ax.clear()
        if matches:
            dates = [r["date"] for r in matches if r["date"]]
            prices = [r["unit_price"] for r in matches if r["date"]]
            if dates:
                # Sort by date for the line
                paired = sorted(zip(dates, prices), key=lambda x: x[0])
                dates, prices = zip(*paired)
                self.ax.plot(dates, prices, marker="o", linestyle="-", color="#1f77b4")
                self.ax.set_title(f"Price over time — {key}")
                self.ax.set_xlabel("Date")
                self.ax.set_ylabel("Unit Price ($)")
                self.ax.xaxis.set_major_formatter(mdates.DateFormatter("%Y-%m"))
                self.fig.autofmt_xdate()
        else:
            self.ax.set_title("Price over time — no data")
        self.fig.tight_layout()
        self.canvas.draw()

    def export_bom(self):
        if not self.bom_lines:
            messagebox.showwarning("Empty", "No BOM lines to export.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "BOM"
        ws.append(["Include", "Vendor", "Vendor PN", "Description", "Qty", "Latest Price", "Latest Date", "Source", "Override", "Risk %", "Effective", "Extended"])
        for line in self.bom_lines:
            price = line["override"] if line["override"] else line["latest_price"]
            risk = self.params["risk_buffer"].get()
            eff = price * (1 + risk)
            ext = eff * line["qty"]
            ws.append([
                "Yes", line["vendor"], line["vendor_pn"], line["description"], line["qty"],
                price, line["latest_date"].strftime("%Y-%m-%d") if line["latest_date"] else "",
                line["source"], line["override"] or "", risk, eff, ext,
            ])
        wb.save(path)
        messagebox.showinfo("Exported", f"Saved to {path}")

    def export_rom(self):
        """Professional ROM export suitable for government contracting."""
        path = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx")],
            title="Export ROM"
        )
        if not path:
            return
        try:
            from openpyxl.styles import Font, Alignment, Border, Side, PatternFill, NamedStyle
            from openpyxl.utils import get_column_letter

            if hasattr(self, "refresh_dashboard"):
                self.refresh_dashboard()

            wb = Workbook()

            # Styles
            title_font = Font(name="Calibri", size=18, bold=True, color="1F4E79")
            header_font = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
            section_font = Font(name="Calibri", size=13, bold=True, color="1F4E79")
            label_font = Font(name="Calibri", size=11, bold=True)
            normal_font = Font(name="Calibri", size=11)
            money_font = Font(name="Calibri", size=11)
            header_fill = PatternFill("solid", fgColor="1F4E79")
            light_fill = PatternFill("solid", fgColor="D6E3F0")
            thin = Border(
                left=Side(style="thin", color="BFBFBF"),
                right=Side(style="thin", color="BFBFBF"),
                top=Side(style="thin", color="BFBFBF"),
                bottom=Side(style="thin", color="BFBFBF"),
            )

            # === Cover / Summary ===
            ws = wb.active
            ws.title = "ROM Summary"
            ws.page_setup.orientation = "landscape"
            ws.page_setup.fitToPage = True
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 1
            ws.sheet_properties.pageSetUpPr.fitToPage = True

            ws.merge_cells("A1:F1")
            ws["A1"] = "ROUGH ORDER OF MAGNITUDE (ROM)"
            ws["A1"].font = title_font
            ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
            ws.row_dimensions[1].height = 28

            ws.merge_cells("A2:F2")
            ws["A2"] = f"Prepared: {date.today().strftime('%B %d, %Y')}"
            ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="666666")

            # Knobs / assumptions
            ws["A4"] = "PRICING ASSUMPTIONS"
            ws["A4"].font = section_font
            assumptions = [
                ("Number of Boxes", self.dash_boxes.get() if hasattr(self, "dash_boxes") else 1),
                ("Materials Risk Buffer", self.dash_mats_risk.get() if hasattr(self, "dash_mats_risk") else 0),
                ("Materials Margin", self.dash_mats_margin.get() if hasattr(self, "dash_mats_margin") else 0),
                ("Labor Hours Buffer", self.dash_labor_hours_buffer.get() if hasattr(self, "dash_labor_hours_buffer") else 0),
                ("Labor Markup", self.dash_labor_markup.get() if hasattr(self, "dash_labor_markup") else 0),
                ("Profit", self.labor_rates["Profit"].get()),
                ("ROM Risk (on top)", self.dash_rom_risk.get() if hasattr(self, "dash_rom_risk") else 0),
            ]
            for i, (lab, val) in enumerate(assumptions):
                ws.cell(row=5+i, column=1, value=lab).font = label_font
                cell = ws.cell(row=5+i, column=2, value=val)
                cell.font = normal_font
                if isinstance(val, float) and val <= 1:
                    cell.number_format = "0.0%"

            # Summary numbers from dashboard text
            ws["A14"] = "PRICE SUMMARY"
            ws["A14"].font = section_font
            if hasattr(self, "dash_text_n"):
                row = 15
                for line in self.dash_text_n.get("1.0", "end").strip().splitlines():
                    if line.strip():
                        ws.cell(row=row, column=1, value=line.strip()).font = normal_font
                        row += 1

            # Disclaimer
            ws["A28"] = "This ROM is an estimate based on historical pricing and stated assumptions. It is not a firm fixed price quote."
            ws["A28"].font = Font(name="Calibri", size=9, italic=True, color="666666")
            ws.merge_cells("A28:F28")

            for col in range(1, 7):
                ws.column_dimensions[get_column_letter(col)].width = 22

            # === Materials ===
            ws2 = wb.create_sheet("Materials")
            headers = ["Vendor", "Vendor PN", "Description", "Qty", "Unit Price", "Extended"]
            for c, h in enumerate(headers, 1):
                cell = ws2.cell(row=1, column=c, value=h)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center")
            risk = self.params["risk_buffer"].get() if hasattr(self, "params") else 0
            r = 2
            total_ext = 0
            for line in getattr(self, "bom_lines", []):
                price = line.get("override") or line.get("latest_price") or 0
                eff = price * (1 + risk)
                ext = eff * line.get("qty", 1)
                total_ext += ext
                vals = [line.get("vendor",""), line.get("vendor_pn",""), line.get("description",""),
                        line.get("qty",1), eff, ext]
                for c, v in enumerate(vals, 1):
                    cell = ws2.cell(row=r, column=c, value=v)
                    cell.font = normal_font
                    cell.border = thin
                    if c in (5, 6):
                        cell.number_format = '"$"#,##0.00'
                r += 1
            # Additional materials
            if getattr(self, "additional_mats", None):
                ws2.cell(row=r, column=1, value="ADDITIONAL MATERIALS").font = section_font
                r += 1
                for m in self.additional_mats:
                    ext = m["qty"] * m["unit"]
                    total_ext += ext
                    vals = [m.get("applies","Per Box"), "", m["desc"], m["qty"], m["unit"], ext]
                    for c, v in enumerate(vals, 1):
                        cell = ws2.cell(row=r, column=c, value=v)
                        cell.font = normal_font
                        cell.border = thin
                        if c in (5, 6):
                            cell.number_format = '"$"#,##0.00'
                    r += 1
            ws2.cell(row=r+1, column=5, value="Total").font = label_font
            cell = ws2.cell(row=r+1, column=6, value=total_ext)
            cell.font = Font(name="Calibri", size=11, bold=True)
            cell.number_format = '"$"#,##0.00'
            for col in range(1, 7):
                ws2.column_dimensions[get_column_letter(col)].width = 20

            # === Labor ===
            ws3 = wb.create_sheet("Labor")
            headers = ["LCAT", "Base Rate", "Cost Rate", "Billable Rate", "Total Hours", "Total Cost", "Total Bill"]
            for c, h in enumerate(headers, 1):
                cell = ws3.cell(row=1, column=c, value=h)
                cell.font = header_font
                cell.fill = header_fill
            r = 2
            for lcat in getattr(self, "lcats", []):
                cost_rate = self._cost_rate(lcat["base_rate"])
                billable = self._billable_rate(lcat["base_rate"])
                # Approximate hours from allocations
                hrs = 0
                if hasattr(self, "periods") and self.periods:
                    try:
                        pop_start = datetime.strptime(self.pop_start.get(), "%Y-%m-%d").date()
                        pop_end = datetime.strptime(self.pop_end.get(), "%Y-%m-%d").date()
                        for p in self.periods:
                            pct = lcat["allocations"].get(p, 0)
                            hrs += self._workdays_in_period(p, pop_start, pop_end) * 8 * pct
                    except Exception:
                        pass
                vals = [lcat["name"], lcat["base_rate"], cost_rate, billable, hrs,
                        hrs * cost_rate, hrs * billable]
                for c, v in enumerate(vals, 1):
                    cell = ws3.cell(row=r, column=c, value=v)
                    cell.font = normal_font
                    cell.border = thin
                    if c in (2, 3, 4, 6, 7):
                        cell.number_format = '"$"#,##0.00'
                r += 1
            for col in range(1, 8):
                ws3.column_dimensions[get_column_letter(col)].width = 16

            wb.save(path)
            messagebox.showinfo("Exported", f"ROM saved to\n{path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e))
        if not self.bom_lines:
            messagebox.showwarning("Empty", "No BOM lines to export.")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")])
        if not path:
            return
        wb = Workbook()
        ws = wb.active
        ws.title = "BOM"
        ws.append(["Include", "Vendor", "Vendor PN", "Description", "Qty", "Latest Price", "Latest Date", "Source", "Override", "Risk %", "Effective", "Extended"])
        for line in self.bom_lines:
            price = line["override"] if line["override"] else line["latest_price"]
            risk = self.params["risk_buffer"].get()
            eff = price * (1 + risk)
            ext = eff * line["qty"]
            ws.append([
                "Yes", line["vendor"], line["vendor_pn"], line["description"], line["qty"],
                price, line["latest_date"].strftime("%Y-%m-%d") if line["latest_date"] else "",
                line["source"], line["override"] or "", risk, eff, ext,
            ])
        wb.save(path)
        messagebox.showinfo("Exported", f"Saved to {path}")

    def export_summary(self):
        path = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx")], title="Export Summary")
        if not path:
            return
        try:
            # Refresh to ensure numbers are current
            if hasattr(self, "refresh_dashboard"):
                self.refresh_dashboard()
            if hasattr(self, "calculate_phases"):
                self.calculate_phases()

            wb = Workbook()
            # Dashboard sheet
            ws = wb.active
            ws.title = "Dashboard"
            ws.append(["OpenARCH-R Pro Pricer Summary"])
            ws.append([])
            ws.append(["Knobs"])
            ws.append(["Number of Boxes", self.dash_boxes.get() if hasattr(self, "dash_boxes") else 1])
            ws.append(["Mats Risk Buffer %", self.dash_mats_risk.get() if hasattr(self, "dash_mats_risk") else 0])
            ws.append(["Mats Margin %", self.dash_mats_margin.get() if hasattr(self, "dash_mats_margin") else 0])
            ws.append(["Labor Hours Buffer %", self.dash_labor_hours_buffer.get() if hasattr(self, "dash_labor_hours_buffer") else 0])
            ws.append(["Labor Markup %", self.dash_labor_markup.get() if hasattr(self, "dash_labor_markup") else 0])
            ws.append(["Profit %", self.labor_rates["Profit"].get()])
            ws.append(["ROM Risk %", self.dash_rom_risk.get() if hasattr(self, "dash_rom_risk") else 0])
            ws.append(["Vol Disc Threshold", self.dash_vol_threshold.get() if hasattr(self, "dash_vol_threshold") else 5])
            ws.append(["Vol Disc %", self.dash_vol_discount.get() if hasattr(self, "dash_vol_discount") else 0])
            ws.append([])
            ws.append(["1 Box Summary"])
            if hasattr(self, "dash_text_1"):
                for line in self.dash_text_1.get("1.0", "end").strip().splitlines():
                    ws.append([line])
            ws.append([])
            ws.append(["Adjusted Boxes Summary"])
            if hasattr(self, "dash_text_n"):
                for line in self.dash_text_n.get("1.0", "end").strip().splitlines():
                    ws.append([line])

            # Time Phase sheet
            ws2 = wb.create_sheet("Time Phase")
            ws2.append(["Time Phase Summary"])
            ws2.append([])
            ws2.append(["Total Contract Value", self.contract_value.get() if hasattr(self, "contract_value") else 0])
            ws2.append([])
            ws2.append(["Phase", "Boxes", "Start", "Months", "Method", "Notes"])
            for p in getattr(self, "phases", []):
                notes = ", ".join(f"{k}:{v:.0%}" for k, v in p.get("lcat_pct", {}).items() if v > 0) or "—"
                if p.get("method") == "Milestone" and p.get("milestones"):
                    notes = "; ".join(f"{m['name']}@{m['pct']:.0%}" for m in p["milestones"])
                ws2.append([p.get("name"), p.get("boxes"), p.get("start"), p.get("months"), p.get("method"), notes])
            ws2.append([])
            if hasattr(self, "phase_summary"):
                ws2.append([self.phase_summary.get()])

            wb.save(path)
            messagebox.showinfo("Exported", f"Summary saved to\n{path}")
        except Exception as e:
            messagebox.showerror("Export failed", str(e))

    def _load_tokens(self):
        if os.path.exists(TOKEN_FILE):
            try:
                with open(TOKEN_FILE) as f:
                    data = json.load(f)
                self.access_token = data.get("access_token")
                self.refresh_token = data.get("refresh_token")
                self.realm_id = data.get("realm_id")
            except Exception:
                pass

    def _save_tokens(self):
        with open(TOKEN_FILE, "w") as f:
            json.dump({
                "access_token": self.access_token,
                "refresh_token": self.refresh_token,
                "realm_id": self.realm_id,
            }, f)

    def _exchange_code(self, code, realm_id):
        auth = base64.b64encode(f"{CLIENT_ID}:{CLIENT_SECRET}".encode()).decode()
        headers = {
            "Authorization": f"Basic {auth}",
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
        }
        data = {
            "grant_type": "authorization_code",
            "code": code,
            "redirect_uri": REDIRECT_URI,
        }
        try:
            r = requests.post(TOKEN_URL, headers=headers, data=data, timeout=30)
            r.raise_for_status()
            tok = r.json()
            self.access_token = tok["access_token"]
            self.refresh_token = tok["refresh_token"]
            self.realm_id = realm_id
            self._save_tokens()
            messagebox.showinfo("Connected", f"Connected to live QuickBooks (realm {realm_id}).")
        except Exception as e:
            messagebox.showerror("Token error", str(e))

    def _refresh_access_token(self):
        if not self.refresh_token:
            return False
        auth = base64.b64encode(f"{CLIENT_ID}:{CLIENT_SECRET}".encode()).decode()
        headers = {
            "Authorization": f"Basic {auth}",
            "Content-Type": "application/x-www-form-urlencoded",
            "Accept": "application/json",
        }
        data = {"grant_type": "refresh_token", "refresh_token": self.refresh_token}
        try:
            r = requests.post(TOKEN_URL, headers=headers, data=data, timeout=30)
            r.raise_for_status()
            tok = r.json()
            self.access_token = tok["access_token"]
            self.refresh_token = tok.get("refresh_token", self.refresh_token)
            self._save_tokens()
            return True
        except Exception:
            return False

if __name__ == "__main__":
    root = tk.Tk()
    app = ProPricerApp(root)
    root.mainloop()
