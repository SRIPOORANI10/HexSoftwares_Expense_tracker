"""
Hospital Expense & Biomedical Equipment Management System
=========================================================
Requirements: pip install customtkinter matplotlib pandas reportlab openpyxl pillow

Run: python hospital_management.py
"""

import tkinter as tk
import tkinter.ttk as ttk
from tkinter import messagebox, filedialog
import sqlite3
import hashlib
import os
import datetime
from pathlib import Path

try:
    import customtkinter as ctk
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")
    USE_CTK = True
except ImportError:
    USE_CTK = False
    print("customtkinter not found; falling back to tkinter. Install it: pip install customtkinter")

try:
    import matplotlib
    matplotlib.use("TkAgg")
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    HAS_MPL = True
except ImportError:
    HAS_MPL = False

try:
    import pandas as pd
    HAS_PANDAS = True
except ImportError:
    HAS_PANDAS = False

try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib import colors as rl_colors
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
    from reportlab.lib.styles import getSampleStyleSheet
    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False

try:
    import openpyxl
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# ─────────────────────────────────────────────────────────────────────────────
# THEME CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
C = {
    "bg":        "#F0F4F8",
    "sidebar":   "#1A3C5E",
    "sidebar_h": "#2A5C8E",
    "accent":    "#1A6FA8",
    "accent2":   "#27AE60",
    "card":      "#FFFFFF",
    "danger":    "#E74C3C",
    "warning":   "#F39C12",
    "text":      "#2C3E50",
    "muted":     "#7F8C8D",
    "border":    "#D5E3EE",
    "header_bg": "#366083",
    "header_fg": "#0C0101",
    "row_even":  "#B6D2E6",
    "row_odd":   "#FFFFFF",
}
FONT_TITLE  = ("Segoe UI", 20, "bold")
FONT_HEADER = ("Segoe UI", 13, "bold")
FONT_BODY   = ("Segoe UI", 11)
FONT_SMALL  = ("Segoe UI", 9)
FONT_MONO   = ("Courier New", 10)

DEPARTMENTS = [
    "ICU", "Operation Theatre", "Radiology", "Laboratory",
    "Emergency Department", "Cardiology", "Orthopedics",
    "Pharmacy", "General Ward", "Administration"
]
EXPENSE_CATEGORIES = [
    "Biomedical Equipment Purchase", "Equipment Maintenance",
    "Equipment Calibration", "Medicines", "Laboratory Supplies",
    "ICU Expenses", "Surgical Expenses", "Utilities",
    "Staff Salary", "Ambulance Expenses", "Pharmacy Stock", "Miscellaneous"
]
PAYMENT_METHODS = ["Cash", "Bank Transfer", "Cheque", "UPI", "Credit Card"]
EQUIPMENT_STATUS = ["Active", "Under Maintenance", "Out of Service", "Calibration Due", "Decommissioned"]
MAINTENANCE_TYPES = ["Preventive", "Breakdown", "Calibration", "Annual Service", "Emergency Repair"]

DB_PATH = Path.home() / "hospital_mgmt.db"

# ─────────────────────────────────────────────────────────────────────────────
# DATABASE LAYER
# ─────────────────────────────────────────────────────────────────────────────
class Database:
    def __init__(self):
        self.conn = sqlite3.connect(str(DB_PATH))
        self.conn.row_factory = sqlite3.Row
        self._create_tables()
        self._seed_users()
       

    def _create_tables(self):
        c = self.conn.cursor()
        c.executescript("""
        CREATE TABLE IF NOT EXISTS users (
            user_id   INTEGER PRIMARY KEY AUTOINCREMENT,
            name      TEXT NOT NULL,
            role      TEXT NOT NULL,
            username  TEXT UNIQUE NOT NULL,
            password  TEXT NOT NULL
        );
        CREATE TABLE IF NOT EXISTS expenses (
            expense_id     INTEGER PRIMARY KEY AUTOINCREMENT,
            date           TEXT NOT NULL,
            department     TEXT NOT NULL,
            category       TEXT NOT NULL,
            description    TEXT,
            amount         REAL NOT NULL,
            payment_method TEXT,
            created_by     TEXT
        );
        CREATE TABLE IF NOT EXISTS equipment (
            equipment_id   INTEGER PRIMARY KEY AUTOINCREMENT,
            name           TEXT NOT NULL,
            manufacturer   TEXT,
            model          TEXT,
            serial_number  TEXT,
            department     TEXT,
            purchase_date  TEXT,
            purchase_cost  REAL,
            vendor         TEXT,
            warranty_expiry TEXT,
            status         TEXT DEFAULT 'Active',
            notes          TEXT
        );
        CREATE TABLE IF NOT EXISTS maintenance (
            maintenance_id  INTEGER PRIMARY KEY AUTOINCREMENT,
            equipment_id    INTEGER,
            service_date    TEXT,
            engineer_name   TEXT,
            maintenance_type TEXT,
            description     TEXT,
            cost            REAL,
            next_service_date TEXT,
            FOREIGN KEY (equipment_id) REFERENCES equipment(equipment_id)
        );
        """)
        self.conn.commit()

    def _seed_users(self):
        c = self.conn.cursor()
        c.execute("SELECT COUNT(*) FROM users")
        if c.fetchone()[0] == 0:
            users = [
                ("Admin User",        "Administrator",        "admin",    self._hash("admin123")),
                ("Bio Engineer",      "Biomedical Engineer",  "bioengg",  self._hash("bio123")),
                ("Finance Officer",   "Finance Staff",        "finance",  self._hash("fin123")),
            ]
            c.executemany("INSERT INTO users (name, role, username, password) VALUES (?,?,?,?)", users)
            self.conn.commit()

    @staticmethod
    def _hash(pw): return hashlib.sha256(pw.encode()).hexdigest()

    def authenticate(self, username, password):
        c = self.conn.cursor()
        c.execute("SELECT * FROM users WHERE username=? AND password=?",
                  (username, self._hash(password)))
        return c.fetchone()

    # ── Expenses ──────────────────────────────────────────────────────────────
    def add_expense(self, date, dept, cat, desc, amount, payment, user):
        c = self.conn.cursor()
        c.execute("INSERT INTO expenses (date,department,category,description,amount,payment_method,created_by) VALUES (?,?,?,?,?,?,?)",
                  (date, dept, cat, desc, amount, payment, user))
        self.conn.commit()

    def get_expenses(self, dept=None, cat=None, start=None, end=None, search=None):
        q = "SELECT * FROM expenses WHERE 1=1"
        p = []
        if dept:   q += " AND department=?";  p.append(dept)
        if cat:    q += " AND category=?";    p.append(cat)
        if start:  q += " AND date>=?";       p.append(start)
        if end:    q += " AND date<=?";       p.append(end)
        if search: q += " AND (description LIKE ? OR category LIKE ?)"; p += [f"%{search}%"]*2
        q += " ORDER BY date DESC"
        return self.conn.cursor().execute(q, p).fetchall()

    def update_expense(self, eid, date, dept, cat, desc, amount, payment):
        self.conn.cursor().execute(
            "UPDATE expenses SET date=?,department=?,category=?,description=?,amount=?,payment_method=? WHERE expense_id=?",
            (date, dept, cat, desc, amount, payment, eid))
        self.conn.commit()

    def delete_expense(self, eid):
        self.conn.cursor().execute("DELETE FROM expenses WHERE expense_id=?", (eid,))
        self.conn.commit()

    def expense_summary(self):
        rows = self.conn.cursor().execute(
            "SELECT department, SUM(amount) as total FROM expenses GROUP BY department ORDER BY total DESC"
        ).fetchall()
        return rows

    def monthly_expenses(self, year=None):
        year = year or datetime.date.today().year
        rows = self.conn.cursor().execute(
            "SELECT strftime('%m',date) as m, SUM(amount) as total FROM expenses WHERE strftime('%Y',date)=? GROUP BY m ORDER BY m",
            (str(year),)
        ).fetchall()
        return rows

    def category_expenses(self):
        return self.conn.cursor().execute(
            "SELECT category, SUM(amount) as total FROM expenses GROUP BY category ORDER BY total DESC"
        ).fetchall()

    # ── Equipment ──────────────────────────────────────────────────────────────
    def add_equipment(self, name, mfr, model, serial, dept, pdate, pcost, vendor, warranty, status, notes):
        c = self.conn.cursor()
        c.execute("INSERT INTO equipment (name,manufacturer,model,serial_number,department,purchase_date,purchase_cost,vendor,warranty_expiry,status,notes) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                  (name, mfr, model, serial, dept, pdate, pcost, vendor, warranty, status, notes))
        self.conn.commit()

    def get_equipment(self, dept=None, status=None, search=None):
        q = "SELECT * FROM equipment WHERE 1=1"
        p = []
        if dept:   q += " AND department=?"; p.append(dept)
        if status: q += " AND status=?";     p.append(status)
        if search: q += " AND (name LIKE ? OR manufacturer LIKE ? OR serial_number LIKE ?)"; p += [f"%{search}%"]*3
        q += " ORDER BY name"
        return self.conn.cursor().execute(q, p).fetchall()

    def update_equipment(self, eid, name, mfr, model, serial, dept, pdate, pcost, vendor, warranty, status, notes):
        self.conn.cursor().execute(
            "UPDATE equipment SET name=?,manufacturer=?,model=?,serial_number=?,department=?,purchase_date=?,purchase_cost=?,vendor=?,warranty_expiry=?,status=?,notes=? WHERE equipment_id=?",
            (name, mfr, model, serial, dept, pdate, pcost, vendor, warranty, status, notes, eid))
        self.conn.commit()

    def delete_equipment(self, eid):
        self.conn.cursor().execute("DELETE FROM equipment WHERE equipment_id=?", (eid,))
        self.conn.commit()

    def get_equipment_by_id(self, eid):
        return self.conn.cursor().execute("SELECT * FROM equipment WHERE equipment_id=?", (eid,)).fetchone()

    # ── Maintenance ────────────────────────────────────────────────────────────
    def add_maintenance(self, equip_id, sdate, engineer, mtype, desc, cost, next_date):
        self.conn.cursor().execute(
            "INSERT INTO maintenance (equipment_id,service_date,engineer_name,maintenance_type,description,cost,next_service_date) VALUES (?,?,?,?,?,?,?)",
            (equip_id, sdate, engineer, mtype, desc, cost, next_date))
        self.conn.commit()

    def get_maintenance(self, equip_id=None):
        q = """SELECT m.*, e.name as equip_name FROM maintenance m
               LEFT JOIN equipment e ON m.equipment_id=e.equipment_id WHERE 1=1"""
        p = []
        if equip_id: q += " AND m.equipment_id=?"; p.append(equip_id)
        q += " ORDER BY m.service_date DESC"
        return self.conn.cursor().execute(q, p).fetchall()

    def delete_maintenance(self, mid):
        self.conn.cursor().execute("DELETE FROM maintenance WHERE maintenance_id=?", (mid,))
        self.conn.commit()

    # ── Dashboard stats ────────────────────────────────────────────────────────
    def dashboard_stats(self):
        c = self.conn.cursor()
        today = datetime.date.today()
        month_start = today.replace(day=1).isoformat()
        total   = c.execute("SELECT COALESCE(SUM(amount),0) FROM expenses").fetchone()[0]
        monthly = c.execute("SELECT COALESCE(SUM(amount),0) FROM expenses WHERE date>=?", (month_start,)).fetchone()[0]
        equip   = c.execute("SELECT COUNT(*) FROM equipment").fetchone()[0]
        under_maint = c.execute("SELECT COUNT(*) FROM equipment WHERE status='Under Maintenance'").fetchone()[0]
        recent  = c.execute("SELECT * FROM expenses ORDER BY date DESC LIMIT 5").fetchall()
        return total, monthly, equip, under_maint, recent

# ─────────────────────────────────────────────────────────────────────────────
# HELPER WIDGETS
# ─────────────────────────────────────────────────────────────────────────────
def card(parent, **kw):
    f = tk.Frame(parent, bg=C["card"], relief="flat",
                 highlightbackground=C["border"], highlightthickness=1, **kw)
    return f

def label(parent, text, font=FONT_BODY, fg=None, bg=None, **kw):
    return tk.Label(parent, text=text, font=font,
                    fg=fg or C["text"], bg=bg or C["card"], **kw)

def btn(parent, text, command, color=None, fg="#fff", **kw):
    color = color or C["accent"]
    b = tk.Button(parent, text=text, command=command,
                  bg=color, fg=fg, font=FONT_BODY,
                  relief="flat", cursor="hand2",
                  activebackground=C["sidebar_h"], activeforeground="#fff",
                  padx=12, pady=6, **kw)
    return b

def entry(parent, width=20, **kw):
    return tk.Entry(parent, width=width, font=FONT_BODY,
                    bg="#fff", fg=C["text"],
                    relief="solid", bd=1, **kw)

def combo(parent, values, width=18, **kw):
    cb = ttk.Combobox(parent, values=values, width=width,
                      font=FONT_BODY, state="readonly", **kw)
    if values: cb.set(values[0])
    return cb

def make_table(parent, columns, show="headings"):
    style = ttk.Style()
    style.configure("Custom.Treeview",
                    background=C["row_odd"], fieldbackground=C["row_odd"],
                    foreground=C["text"], rowheight=26, font=FONT_BODY)
    style.configure("Custom.Treeview.Heading",
                    background=C["header_bg"], foreground=C["header_fg"],
                    font=FONT_HEADER, relief="flat")
    style.map("Custom.Treeview", background=[("selected", C["accent"])])
    tv = ttk.Treeview(parent, columns=columns, show=show, style="Custom.Treeview")
    for col in columns:
        tv.heading(col, text=col)
        tv.column(col, anchor="center", width=100)
    sb = ttk.Scrollbar(parent, orient="vertical", command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    return tv, sb

# ─────────────────────────────────────────────────────────────────────────────
# LOGIN WINDOW
# ─────────────────────────────────────────────────────────────────────────────
class LoginWindow:
    def __init__(self, root, db, on_success):
        self.root = root
        self.db = db
        self.on_success = on_success
        root.title("Hospital Management System — Login")
        root.geometry("520x560")
        root.resizable(False, False)
        root.configure(bg=C["sidebar"])
        self._build()

    def _build(self):
        r = self.root
        # Header
        tk.Label(r, text="🏥", font=("Segoe UI", 48), bg=C["sidebar"], fg="#fff").pack(pady=(40,4))
        tk.Label(r, text="Hospital Management System",
                 font=("Segoe UI", 16, "bold"), bg=C["sidebar"], fg="#fff").pack()
        tk.Label(r, text="Expense & Biomedical Equipment",
                 font=FONT_SMALL, bg=C["sidebar"], fg="#A8C8E8").pack(pady=(2,30))

        # Card
        cf = tk.Frame(r, bg=C["card"], padx=36, pady=32)
        cf.pack(padx=60, fill="x")

        label(cf, "Sign In", FONT_TITLE, bg=C["card"]).pack(anchor="w")
        label(cf, "Enter your credentials to continue", FONT_SMALL, fg=C["muted"], bg=C["card"]).pack(anchor="w", pady=(2,20))

        # Username
        label(cf, "Username", FONT_BODY, bg=C["card"]).pack(anchor="w")
        self.u_var = tk.StringVar()
        ue = entry(cf, width=30, textvariable=self.u_var)
        ue.pack(fill="x", pady=(2,12))
        ue.focus_set()

        # Password
        label(cf, "Password", FONT_BODY, bg=C["card"]).pack(anchor="w")
        self.p_var = tk.StringVar()
        pe = entry(cf, width=30, textvariable=self.p_var, show="●")
        pe.pack(fill="x", pady=(2,4))
        pe.bind("<Return>", lambda e: self._login())

        # Hint
        hint = "Demo — admin/admin123 · bioengg/bio123 · finance/fin123"
        label(cf, hint, FONT_SMALL, fg=C["muted"], bg=C["card"]).pack(pady=(4,20))

        btn(cf, "Sign In →", self._login, C["accent"]).pack(fill="x", ipady=4)

    def _login(self):
        user = self.db.authenticate(self.u_var.get().strip(), self.p_var.get().strip())
        if user:
            self.on_success(dict(user))
        else:
            messagebox.showerror("Login Failed", "Invalid username or password.", parent=self.root)

# ─────────────────────────────────────────────────────────────────────────────
# MAIN APPLICATION
# ─────────────────────────────────────────────────────────────────────────────
class HospitalApp:
    def __init__(self, root, db, user):
        self.root = root
        self.db = db
        self.user = user
        root.title(f"Hospital Management System — {user['name']} ({user['role']})")
        root.geometry("1280x760")
        root.minsize(1100, 680)
        root.configure(bg=C["bg"])
        self._build_shell()
        self.show_dashboard()

    # ── Shell layout ──────────────────────────────────────────────────────────
    def _build_shell(self):
        # Top bar
        tb = tk.Frame(self.root, bg=C["header_bg"], height=52)
        tb.pack(fill="x")
        tk.Label(tb, text="🏥  Hospital Expense & Biomedical Equipment Management",
                 font=("Segoe UI", 13, "bold"), bg=C["header_bg"], fg="#fff").pack(side="left", padx=16, pady=12)
        tk.Label(tb, text=f"👤 {self.user['name']}  |  {self.user['role']}",
                 font=FONT_SMALL, bg=C["header_bg"], fg="#A8C8E8").pack(side="right", padx=16)
        tk.Button(tb, text="Logout", font=FONT_SMALL, bg=C["danger"], fg="#fff",
                  relief="flat", cursor="hand2", command=self._logout,
                  padx=10).pack(side="right", padx=4, pady=10)

        # Sidebar + content
        body = tk.Frame(self.root, bg=C["bg"])
        body.pack(fill="both", expand=True)

        self.sidebar = tk.Frame(body, bg=C["sidebar"], width=200)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        self.content = tk.Frame(body, bg=C["bg"])
        self.content.pack(side="left", fill="both", expand=True)

        self._build_sidebar()

    def _build_sidebar(self):
        sb = self.sidebar
        tk.Label(sb, text="NAVIGATION", font=("Segoe UI", 8, "bold"),
                 bg=C["sidebar"], fg="#668BA4").pack(pady=(20,4), padx=16, anchor="w")

        nav_items = [
            ("🏠", "Dashboard",   self.show_dashboard),
            ("💰", "Expenses",    self.show_expenses),
            ("🔬", "Equipment",   self.show_equipment),
            ("🔧", "Maintenance", self.show_maintenance),
            ("📊", "Analytics",   self.show_analytics),
            ("📋", "Reports",     self.show_reports),
            ("👥", "Departments", self.show_departments),
        ]
        self._nav_btns = []
        for icon, text, cmd in nav_items:
            b = tk.Button(sb, text=f"  {icon}  {text}", font=FONT_BODY,
                          bg=C["sidebar"], fg="#D0E8F5", relief="flat",
                          anchor="w", cursor="hand2", padx=8, pady=10,
                          activebackground=C["sidebar_h"], activeforeground="#fff",
                          command=lambda c=cmd, b2=None: self._nav(c, b2))
            b.pack(fill="x", padx=6, pady=1)
            self._nav_btns.append((b, cmd))
        # fix references
        for i, (b, cmd) in enumerate(self._nav_btns):
            b.configure(command=lambda c=cmd, b2=b: self._nav(c, b2))

    def _nav(self, cmd, btn_widget):
        for b, _ in self._nav_btns:
            b.configure(bg=C["sidebar"], fg="#D0E8F5")
        if btn_widget:
            btn_widget.configure(bg=C["sidebar_h"], fg="#fff")
        cmd()

    def _clear_content(self):
        for w in self.content.winfo_children():
            w.destroy()

    def _logout(self):
        self.root.destroy()

    # ─────────────────────────────────────────────────────────────────────────
    # DASHBOARD
    # ─────────────────────────────────────────────────────────────────────────
    def show_dashboard(self):
        self._clear_content()
        total, monthly, equip, under_maint, recent = self.db.dashboard_stats()

        # Title
        hf = tk.Frame(self.content, bg=C["bg"], pady=10)
        hf.pack(fill="x", padx=20)
        tk.Label(hf, text="Dashboard", font=FONT_TITLE, bg=C["bg"], fg=C["text"]).pack(side="left")
        tk.Label(hf, text=datetime.date.today().strftime("%A, %d %B %Y"),
                 font=FONT_SMALL, bg=C["bg"], fg=C["muted"]).pack(side="right", pady=10)

        # Stat cards
        cards_f = tk.Frame(self.content, bg=C["bg"])
        cards_f.pack(fill="x", padx=20, pady=(0,14))
        stats = [
            ("Total Expenses",          f"₹{total:,.2f}",      C["accent"],  "💸"),
            ("This Month",              f"₹{monthly:,.2f}",    C["accent2"], "📅"),
            ("Total Equipment",         str(equip),             "#8E44AD",   "🔬"),
            ("Under Maintenance",       str(under_maint),       C["warning"], "🔧"),
        ]
        for i, (title, val, color, icon) in enumerate(stats):
            c2 = card(cards_f, padx=16, pady=14)
            c2.grid(row=0, column=i, padx=6, sticky="nsew")
            cards_f.columnconfigure(i, weight=1)
            tk.Label(c2, text=icon, font=("Segoe UI", 22), bg=C["card"]).pack(anchor="w")
            tk.Label(c2, text=val, font=("Segoe UI", 18, "bold"),
                     bg=C["card"], fg=color).pack(anchor="w")
            tk.Label(c2, text=title, font=FONT_SMALL, bg=C["card"], fg=C["muted"]).pack(anchor="w")

        # Lower: recent + dept summary
        lower = tk.Frame(self.content, bg=C["bg"])
        lower.pack(fill="both", expand=True, padx=20, pady=4)
        lower.columnconfigure(0, weight=3)
        lower.columnconfigure(1, weight=2)

        # Recent transactions
        rt = card(lower, padx=14, pady=12)
        rt.grid(row=0, column=0, sticky="nsew", padx=(0,8))
        tk.Label(rt, text="Recent Transactions", font=FONT_HEADER,
                 bg=C["card"], fg=C["text"]).pack(anchor="w", pady=(0,8))
        cols = ("Date", "Department", "Category", "Amount")
        tv, sb2 = make_table(rt, cols)
        tv.pack(side="left", fill="both", expand=True)
        sb2.pack(side="right", fill="y")
        for r2 in recent:
            tv.insert("", "end", values=(r2["date"], r2["department"],
                                         r2["category"], f"₹{r2['amount']:,.2f}"))

        # Dept summary
        ds = card(lower, padx=14, pady=12)
        ds.grid(row=0, column=1, sticky="nsew")
        tk.Label(ds, text="Department Summary", font=FONT_HEADER,
                 bg=C["card"], fg=C["text"]).pack(anchor="w", pady=(0,8))
        dcols = ("Department", "Total (₹)")
        dtv, dsb = make_table(ds, dcols)
        dtv.pack(side="left", fill="both", expand=True)
        dsb.pack(side="right", fill="y")
        for row in self.db.expense_summary():
            dtv.insert("", "end", values=(row["department"], f"{row['total']:,.2f}"))

    # ─────────────────────────────────────────────────────────────────────────
    # EXPENSES
    # ─────────────────────────────────────────────────────────────────────────
    def show_expenses(self):
        self._clear_content()
        frame = tk.Frame(self.content, bg=C["bg"])
        frame.pack(fill="both", expand=True, padx=20, pady=10)

        # Header row
        hr = tk.Frame(frame, bg=C["bg"])
        hr.pack(fill="x", pady=(0,10))
        tk.Label(hr, text="Expense Management", font=FONT_TITLE, bg=C["bg"], fg=C["text"]).pack(side="left")
        btn(hr, "+ Add Expense", lambda: self._expense_form(), C["accent"]).pack(side="right")

        # Filters
        ff = card(frame, padx=12, pady=10)
        ff.pack(fill="x", pady=(0,10))
        tk.Label(ff, text="Search:", font=FONT_BODY, bg=C["card"]).grid(row=0, column=0, padx=(0,4))
        self._exp_search = tk.StringVar()
        entry(ff, width=22, textvariable=self._exp_search).grid(row=0, column=1, padx=4)
        tk.Label(ff, text="Department:", font=FONT_BODY, bg=C["card"]).grid(row=0, column=2, padx=(8,4))
        self._exp_dept = tk.StringVar(value="All")
        combo(ff, ["All"] + DEPARTMENTS, width=16,
              textvariable=self._exp_dept).grid(row=0, column=3, padx=4)
        tk.Label(ff, text="Category:", font=FONT_BODY, bg=C["card"]).grid(row=0, column=4, padx=(8,4))
        self._exp_cat = tk.StringVar(value="All")
        combo(ff, ["All"] + EXPENSE_CATEGORIES, width=20,
              textvariable=self._exp_cat).grid(row=0, column=5, padx=4)
        btn(ff, "🔍 Filter", self._load_expenses, C["accent"]).grid(row=0, column=6, padx=8)
        btn(ff, "Clear", self._clear_exp_filters, C["muted"]).grid(row=0, column=7, padx=4)

        # Date range
        df = tk.Frame(ff, bg=C["card"])
        df.grid(row=1, column=0, columnspan=8, sticky="w", pady=(6,0))
        tk.Label(df, text="From:", font=FONT_BODY, bg=C["card"]).pack(side="left")
        self._exp_from = entry(df, width=12)
        self._exp_from.pack(side="left", padx=4)
        self._exp_from.insert(0, str(datetime.date.today().replace(day=1)))
        tk.Label(df, text="To:", font=FONT_BODY, bg=C["card"]).pack(side="left", padx=(8,0))
        self._exp_to = entry(df, width=12)
        self._exp_to.pack(side="left", padx=4)
        self._exp_to.insert(0, str(datetime.date.today()))

        # Table
        tc = card(frame, padx=10, pady=10)
        tc.pack(fill="both", expand=True)
        cols = ("ID", "Date", "Department", "Category", "Description", "Amount", "Payment", "Added By")
        self._exp_tv, sb3 = make_table(tc, cols)
        col_widths = [40, 90, 120, 160, 180, 90, 100, 100]
        for col, w in zip(cols, col_widths):
            self._exp_tv.column(col, width=w, anchor="center")
        self._exp_tv.pack(side="left", fill="both", expand=True)
        sb3.pack(side="right", fill="y")

        # Action buttons
        ab = tk.Frame(tc, bg=C["card"])
        ab.pack(fill="x", pady=(8,0))
        btn(ab, "✏️ Edit", self._edit_expense, C["accent2"]).pack(side="left", padx=4)
        btn(ab, "🗑️ Delete", self._delete_expense, C["danger"]).pack(side="left", padx=4)
        self._exp_total_lbl = tk.Label(ab, text="", font=FONT_BODY, bg=C["card"], fg=C["accent"])
        self._exp_total_lbl.pack(side="right", padx=10)

        self._load_expenses()

    def _clear_exp_filters(self):
        self._exp_search.set("")
        self._exp_dept.set("All")
        self._exp_cat.set("All")
        self._exp_from.delete(0, "end")
        self._exp_from.insert(0, str(datetime.date.today().replace(day=1)))
        self._exp_to.delete(0, "end")
        self._exp_to.insert(0, str(datetime.date.today()))
        self._load_expenses()

    def _load_expenses(self):
        dept = self._exp_dept.get()
        cat  = self._exp_cat.get()
        dept = None if dept == "All" else dept
        cat  = None if cat  == "All" else cat
        start = self._exp_from.get().strip() or None
        end   = self._exp_to.get().strip() or None
        search = self._exp_search.get().strip() or None
        rows = self.db.get_expenses(dept, cat, start, end, search)
        self._exp_tv.delete(*self._exp_tv.get_children())
        total = 0
        for r in rows:
            self._exp_tv.insert("", "end", iid=str(r["expense_id"]),
                values=(r["expense_id"], r["date"], r["department"],
                        r["category"], r["description"] or "",
                        f"₹{r['amount']:,.2f}", r["payment_method"] or "",
                        r["created_by"] or ""))
            total += r["amount"]
        self._exp_total_lbl.config(text=f"Total: ₹{total:,.2f}")

    def _expense_form(self, row=None):
        win = tk.Toplevel(self.root)
        win.title("Edit Expense" if row else "Add Expense")
        win.geometry("520x480")
        win.configure(bg=C["card"])
        win.grab_set()

        fields = {}
        form_data = [
            ("Date (YYYY-MM-DD)", "date"),
            ("Department",        "dept"),
            ("Category",          "cat"),
            ("Description",       "desc"),
            ("Amount (₹)",        "amount"),
            ("Payment Method",    "payment"),
        ]
        for i, (lbl_text, key) in enumerate(form_data):
            tk.Label(win, text=lbl_text, font=FONT_BODY, bg=C["card"]).grid(
                row=i, column=0, padx=20, pady=8, sticky="w")
            if key == "dept":
                w = combo(win, DEPARTMENTS, width=25)
            elif key == "cat":
                w = combo(win, EXPENSE_CATEGORIES, width=25)
            elif key == "payment":
                w = combo(win, PAYMENT_METHODS, width=25)
            else:
                w = entry(win, width=28)
            w.grid(row=i, column=1, padx=20, pady=8, sticky="ew")
            fields[key] = w

        if row is None:
            fields["date"].insert(0, str(datetime.date.today()))

        if row:
            fields["date"].insert(0, row["date"])
            fields["dept"].set(row["department"])
            fields["cat"].set(row["category"])
            fields["desc"].insert(0, row["description"] or "")
            fields["amount"].insert(0, str(row["amount"]))
            fields["payment"].set(row["payment_method"] or PAYMENT_METHODS[0])

        def save():
            try:
                d = fields["date"].get()
                dp = fields["dept"].get()
                ct = fields["cat"].get()
                ds = fields["desc"].get() if hasattr(fields["desc"], "get") else ""
                am = float(fields["amount"].get())
                pm = fields["payment"].get()
                if row:
                    self.db.update_expense(row["expense_id"], d, dp, ct, ds, am, pm)
                else:
                    self.db.add_expense(d, dp, ct, ds, am, pm, self.user["username"])
                win.destroy()
                self._load_expenses()
            except ValueError:
                messagebox.showerror("Error", "Amount must be a valid number.", parent=win)

        bf = tk.Frame(win, bg=C["card"])
        bf.grid(row=len(form_data), column=0, columnspan=2, pady=16)
        btn(bf, "Save", save, C["accent"]).pack(side="left", padx=8)
        btn(bf, "Cancel", win.destroy, C["muted"]).pack(side="left")

    def _edit_expense(self):
        sel = self._exp_tv.selection()
        if not sel:
            messagebox.showinfo("Select Row", "Please select an expense to edit.")
            return
        eid = int(sel[0])
        rows = self.db.get_expenses()
        row = next((r for r in rows if r["expense_id"] == eid), None)
        if row: self._expense_form(row)

    def _delete_expense(self):
        sel = self._exp_tv.selection()
        if not sel:
            messagebox.showinfo("Select Row", "Please select an expense to delete.")
            return
        if messagebox.askyesno("Confirm", "Delete this expense?"):
            self.db.delete_expense(int(sel[0]))
            self._load_expenses()

    # ─────────────────────────────────────────────────────────────────────────
    # EQUIPMENT
    # ─────────────────────────────────────────────────────────────────────────
    def show_equipment(self):
        self._clear_content()
        frame = tk.Frame(self.content, bg=C["bg"])
        frame.pack(fill="both", expand=True, padx=20, pady=10)

        hr = tk.Frame(frame, bg=C["bg"])
        hr.pack(fill="x", pady=(0,10))
        tk.Label(hr, text="Biomedical Equipment", font=FONT_TITLE, bg=C["bg"], fg=C["text"]).pack(side="left")
        btn(hr, "+ Register Equipment", lambda: self._equipment_form(), C["accent"]).pack(side="right")

        # Filters
        ff = card(frame, padx=12, pady=8)
        ff.pack(fill="x", pady=(0,10))
        tk.Label(ff, text="Search:", font=FONT_BODY, bg=C["card"]).grid(row=0, column=0, padx=(0,4))
        self._eq_search = tk.StringVar()
        entry(ff, width=22, textvariable=self._eq_search).grid(row=0, column=1, padx=4)
        tk.Label(ff, text="Department:", font=FONT_BODY, bg=C["card"]).grid(row=0, column=2, padx=(8,4))
        self._eq_dept = tk.StringVar(value="All")
        combo(ff, ["All"] + DEPARTMENTS, width=16, textvariable=self._eq_dept).grid(row=0, column=3, padx=4)
        tk.Label(ff, text="Status:", font=FONT_BODY, bg=C["card"]).grid(row=0, column=4, padx=(8,4))
        self._eq_status = tk.StringVar(value="All")
        combo(ff, ["All"] + EQUIPMENT_STATUS, width=16, textvariable=self._eq_status).grid(row=0, column=5, padx=4)
        btn(ff, "🔍 Filter", self._load_equipment, C["accent"]).grid(row=0, column=6, padx=8)

        # Table
        tc = card(frame, padx=10, pady=10)
        tc.pack(fill="both", expand=True)
        cols = ("ID", "Name", "Manufacturer", "Model", "Department", "Purchase Date", "Cost", "Status")
        self._eq_tv, sb = make_table(tc, cols)
        col_widths = [40, 150, 130, 100, 120, 100, 90, 110]
        for col, w in zip(cols, col_widths):
            self._eq_tv.column(col, width=w, anchor="center")
        self._eq_tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        ab = tk.Frame(tc, bg=C["card"])
        ab.pack(fill="x", pady=(8,0))
        btn(ab, "✏️ Edit",        self._edit_equipment,   C["accent2"]).pack(side="left", padx=4)
        btn(ab, "🗑️ Delete",      self._delete_equipment, C["danger"]).pack(side="left", padx=4)
        btn(ab, "📋 Maintenance History", self._view_maint_history, C["accent"]).pack(side="left", padx=4)

        self._load_equipment()

    def _load_equipment(self):
        dept   = self._eq_dept.get(); dept = None if dept == "All" else dept
        status = self._eq_status.get(); status = None if status == "All" else status
        search = self._eq_search.get().strip() or None
        rows = self.db.get_equipment(dept, status, search)
        self._eq_tv.delete(*self._eq_tv.get_children())
        for r in rows:
            self._eq_tv.insert("", "end", iid=str(r["equipment_id"]),
                values=(r["equipment_id"], r["name"], r["manufacturer"] or "",
                        r["model"] or "", r["department"] or "",
                        r["purchase_date"] or "", f"₹{r['purchase_cost']:,.2f}" if r["purchase_cost"] else "",
                        r["status"]))

    def _equipment_form(self, row=None):
        win = tk.Toplevel(self.root)
        win.title("Edit Equipment" if row else "Register Equipment")
        win.geometry("560x560")
        win.configure(bg=C["card"])
        win.grab_set()

        fields = {}
        form_rows = [
            ("Equipment Name",        "name",     "entry"),
            ("Manufacturer",          "mfr",      "entry"),
            ("Model",                 "model",    "entry"),
            ("Serial Number",         "serial",   "entry"),
            ("Department",            "dept",     "dept_combo"),
            ("Purchase Date",         "pdate",    "entry"),
            ("Purchase Cost (₹)",     "pcost",    "entry"),
            ("Vendor",                "vendor",   "entry"),
            ("Warranty Expiry Date",  "warranty", "entry"),
            ("Status",                "status",   "status_combo"),
            ("Notes",                 "notes",    "entry"),
        ]
        for i, (lbl_text, key, wtype) in enumerate(form_rows):
            tk.Label(win, text=lbl_text, font=FONT_BODY, bg=C["card"]).grid(
                row=i, column=0, padx=20, pady=5, sticky="w")
            if wtype == "dept_combo":
                w = combo(win, DEPARTMENTS, width=25)
            elif wtype == "status_combo":
                w = combo(win, EQUIPMENT_STATUS, width=25)
            else:
                w = entry(win, width=28)
            w.grid(row=i, column=1, padx=20, pady=5, sticky="ew")
            fields[key] = w

        if row:
            fields["name"].insert(0,    row["name"])
            fields["mfr"].insert(0,     row["manufacturer"] or "")
            fields["model"].insert(0,   row["model"] or "")
            fields["serial"].insert(0,  row["serial_number"] or "")
            fields["dept"].set(row["department"] or DEPARTMENTS[0])
            fields["pdate"].insert(0,   row["purchase_date"] or "")
            fields["pcost"].insert(0,   str(row["purchase_cost"]) if row["purchase_cost"] else "")
            fields["vendor"].insert(0,  row["vendor"] or "")
            fields["warranty"].insert(0,row["warranty_expiry"] or "")
            fields["status"].set(row["status"])
            fields["notes"].insert(0,   row["notes"] or "")
        else:
            fields["pdate"].insert(0, str(datetime.date.today()))
            fields["status"].set("Active")

        def save():
            try:
                pcost = float(fields["pcost"].get()) if fields["pcost"].get() else 0.0
                args = (fields["name"].get(), fields["mfr"].get(), fields["model"].get(),
                        fields["serial"].get(), fields["dept"].get(), fields["pdate"].get(),
                        pcost, fields["vendor"].get(), fields["warranty"].get(),
                        fields["status"].get(), fields["notes"].get())
                if row:
                    self.db.update_equipment(row["equipment_id"], *args)
                else:
                    self.db.add_equipment(*args)
                win.destroy()
                self._load_equipment()
            except Exception as ex:
                messagebox.showerror("Error", str(ex), parent=win)

        bf = tk.Frame(win, bg=C["card"])
        bf.grid(row=len(form_rows), column=0, columnspan=2, pady=14)
        btn(bf, "Save", save, C["accent"]).pack(side="left", padx=8)
        btn(bf, "Cancel", win.destroy, C["muted"]).pack(side="left")

    def _edit_equipment(self):
        sel = self._eq_tv.selection()
        if not sel:
            messagebox.showinfo("Select Row", "Please select equipment to edit.")
            return
        row = self.db.get_equipment_by_id(int(sel[0]))
        if row: self._equipment_form(row)

    def _delete_equipment(self):
        sel = self._eq_tv.selection()
        if not sel:
            messagebox.showinfo("Select Row", "Please select equipment to delete.")
            return
        if messagebox.askyesno("Confirm", "Delete this equipment record?"):
            self.db.delete_equipment(int(sel[0]))
            self._load_equipment()

    def _view_maint_history(self):
        sel = self._eq_tv.selection()
        if not sel:
            messagebox.showinfo("Select Row", "Please select equipment first.")
            return
        eid = int(sel[0])
        eq = self.db.get_equipment_by_id(eid)
        win = tk.Toplevel(self.root)
        win.title(f"Maintenance History — {eq['name']}")
        win.geometry("780x420")
        win.configure(bg=C["card"])
        cols = ("ID", "Service Date", "Engineer", "Type", "Description", "Cost", "Next Service")
        tv, sb = make_table(win, cols)
        col_widths = [40, 100, 120, 110, 180, 80, 110]
        for c2, w in zip(cols, col_widths):
            tv.column(c2, width=w)
        tv.pack(side="left", fill="both", expand=True, padx=10, pady=10)
        sb.pack(side="right", fill="y", pady=10)
        for r in self.db.get_maintenance(eid):
            tv.insert("", "end", values=(r["maintenance_id"], r["service_date"],
                r["engineer_name"] or "", r["maintenance_type"] or "",
                r["description"] or "", f"₹{r['cost']:,.2f}" if r["cost"] else "",
                r["next_service_date"] or ""))

    # ─────────────────────────────────────────────────────────────────────────
    # MAINTENANCE
    # ─────────────────────────────────────────────────────────────────────────
    def show_maintenance(self):
        self._clear_content()
        frame = tk.Frame(self.content, bg=C["bg"])
        frame.pack(fill="both", expand=True, padx=20, pady=10)

        hr = tk.Frame(frame, bg=C["bg"])
        hr.pack(fill="x", pady=(0,10))
        tk.Label(hr, text="Maintenance Records", font=FONT_TITLE, bg=C["bg"], fg=C["text"]).pack(side="left")
        btn(hr, "+ Log Maintenance", self._maint_form, C["accent"]).pack(side="right")

        tc = card(frame, padx=10, pady=10)
        tc.pack(fill="both", expand=True)
        cols = ("ID", "Equipment", "Service Date", "Engineer", "Type", "Description", "Cost", "Next Service")
        self._maint_tv, sb = make_table(tc, cols)
        col_widths = [40, 150, 100, 120, 110, 160, 80, 110]
        for c2, w in zip(cols, col_widths):
            self._maint_tv.column(c2, width=w)
        self._maint_tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        ab = tk.Frame(tc, bg=C["card"])
        ab.pack(fill="x", pady=(8,0))
        btn(ab, "🗑️ Delete", self._delete_maint, C["danger"]).pack(side="left", padx=4)

        self._load_maintenance()

    def _load_maintenance(self):
        self._maint_tv.delete(*self._maint_tv.get_children())
        for r in self.db.get_maintenance():
            self._maint_tv.insert("", "end", iid=str(r["maintenance_id"]),
                values=(r["maintenance_id"], r["equip_name"] or f"ID:{r['equipment_id']}",
                        r["service_date"] or "", r["engineer_name"] or "",
                        r["maintenance_type"] or "", r["description"] or "",
                        f"₹{r['cost']:,.2f}" if r["cost"] else "",
                        r["next_service_date"] or ""))

    def _maint_form(self):
        equip_rows = self.db.get_equipment()
        if not equip_rows:
            messagebox.showinfo("No Equipment", "Please register equipment first.")
            return
        equip_map = {f"{r['name']} (ID:{r['equipment_id']})": r["equipment_id"] for r in equip_rows}

        win = tk.Toplevel(self.root)
        win.title("Log Maintenance")
        win.geometry("520x440")
        win.configure(bg=C["card"])
        win.grab_set()

        fields = {}
        form_rows = [
            ("Equipment",         "equip",    "equip_combo"),
            ("Service Date",      "sdate",    "entry"),
            ("Engineer Name",     "engineer", "entry"),
            ("Maintenance Type",  "mtype",    "mtype_combo"),
            ("Description",       "desc",     "entry"),
            ("Cost (₹)",          "cost",     "entry"),
            ("Next Service Date", "next",     "entry"),
        ]
        for i, (lbl_text, key, wtype) in enumerate(form_rows):
            tk.Label(win, text=lbl_text, font=FONT_BODY, bg=C["card"]).grid(
                row=i, column=0, padx=20, pady=7, sticky="w")
            if wtype == "equip_combo":
                w = combo(win, list(equip_map.keys()), width=30)
            elif wtype == "mtype_combo":
                w = combo(win, MAINTENANCE_TYPES, width=30)
            else:
                w = entry(win, width=33)
            w.grid(row=i, column=1, padx=20, pady=7, sticky="ew")
            fields[key] = w
        fields["sdate"].insert(0, str(datetime.date.today()))

        def save():
            try:
                equip_label = fields["equip"].get()
                eid = equip_map[equip_label]
                cost = float(fields["cost"].get()) if fields["cost"].get() else 0.0
                self.db.add_maintenance(eid, fields["sdate"].get(),
                    fields["engineer"].get(), fields["mtype"].get(),
                    fields["desc"].get(), cost, fields["next"].get())
                win.destroy()
                self._load_maintenance()
            except Exception as ex:
                messagebox.showerror("Error", str(ex), parent=win)

        bf = tk.Frame(win, bg=C["card"])
        bf.grid(row=len(form_rows), column=0, columnspan=2, pady=14)
        btn(bf, "Save", save, C["accent"]).pack(side="left", padx=8)
        btn(bf, "Cancel", win.destroy, C["muted"]).pack(side="left")

    def _delete_maint(self):
        sel = self._maint_tv.selection()
        if not sel:
            messagebox.showinfo("Select Row", "Please select a maintenance record.")
            return
        if messagebox.askyesno("Confirm", "Delete this maintenance record?"):
            self.db.delete_maintenance(int(sel[0]))
            self._load_maintenance()

    # ─────────────────────────────────────────────────────────────────────────
    # ANALYTICS
    # ─────────────────────────────────────────────────────────────────────────
    def show_analytics(self):
        self._clear_content()
        if not HAS_MPL:
            tk.Label(self.content, text="matplotlib not installed.\nRun: pip install matplotlib",
                     font=FONT_HEADER, bg=C["bg"], fg=C["danger"]).pack(expand=True)
            return

        frame = tk.Frame(self.content, bg=C["bg"])
        frame.pack(fill="both", expand=True, padx=20, pady=10)
        tk.Label(frame, text="Analytics Dashboard", font=FONT_TITLE, bg=C["bg"], fg=C["text"]).pack(anchor="w")

        fig, axes = plt.subplots(2, 2, figsize=(12, 7))
        fig.patch.set_facecolor(C["bg"])
        BLUE = C["accent"]

        # 1. Monthly expenses bar chart
        monthly = self.db.monthly_expenses()
        months = [f"M{r['m']}" for r in monthly]
        amounts = [r["total"] for r in monthly]
        ax = axes[0, 0]
        ax.bar(months or ["No data"], amounts or [0], color=BLUE, alpha=0.8)
        ax.set_title("Monthly Expenses", fontsize=11, fontweight="bold")
        ax.set_ylabel("Amount (₹)")
        ax.tick_params(axis="x", rotation=45)
        ax.set_facecolor("#F7FAFC")

        # 2. Department expense pie
        dept_data = self.db.expense_summary()
        if dept_data:
            depts   = [r["department"] for r in dept_data[:8]]
            dtotals = [r["total"] for r in dept_data[:8]]
            axes[0, 1].pie(dtotals, labels=depts, autopct="%1.1f%%", startangle=140)
        axes[0, 1].set_title("Department-wise Expenses", fontsize=11, fontweight="bold")

        # 3. Category bar chart
        cat_data = self.db.category_expenses()
        cats   = [r["category"][:18] for r in cat_data[:8]]
        ctotals = [r["total"] for r in cat_data[:8]]
        ax3 = axes[1, 0]
        ax3.barh(cats or ["No data"], ctotals or [0], color=C["accent2"], alpha=0.8)
        ax3.set_title("Expense by Category", fontsize=11, fontweight="bold")
        ax3.set_xlabel("Amount (₹)")
        ax3.set_facecolor("#F7FAFC")

        # 4. Equipment status donut
        equip_rows = self.db.get_equipment()
        if equip_rows:
            from collections import Counter
            status_counts = Counter(r["status"] for r in equip_rows)
            ax4 = axes[1, 1]
            wedges, _ = ax4.pie(list(status_counts.values()),
                                labels=list(status_counts.keys()),
                                startangle=90,
                                wedgeprops=dict(width=0.5))
        axes[1, 1].set_title("Equipment Status", fontsize=11, fontweight="bold")

        plt.tight_layout(pad=2.0)
        canvas = FigureCanvasTkAgg(fig, master=frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    # ─────────────────────────────────────────────────────────────────────────
    # REPORTS
    # ─────────────────────────────────────────────────────────────────────────
    def show_reports(self):
        self._clear_content()
        frame = tk.Frame(self.content, bg=C["bg"])
        frame.pack(fill="both", expand=True, padx=20, pady=10)
        tk.Label(frame, text="Reports & Exports", font=FONT_TITLE, bg=C["bg"], fg=C["text"]).pack(anchor="w", pady=(0,16))

        cf = card(frame, padx=20, pady=20)
        cf.pack(fill="x")
        tk.Label(cf, text="Export Options", font=FONT_HEADER, bg=C["card"]).pack(anchor="w", pady=(0,12))

        btn_row = tk.Frame(cf, bg=C["card"])
        btn_row.pack(fill="x")
        btn(btn_row, "📄 Export Expenses to Excel",    self._export_expenses_excel, C["accent2"]).pack(side="left", padx=6, pady=4)
        btn(btn_row, "📄 Export Equipment to Excel",   self._export_equipment_excel, C["accent"]).pack(side="left", padx=6, pady=4)
        btn(btn_row, "📑 Expense Report (PDF)",        self._export_expenses_pdf,   C["danger"]).pack(side="left", padx=6, pady=4)

        # Preview table
        tc = card(frame, padx=10, pady=10)
        tc.pack(fill="both", expand=True, pady=12)
        tk.Label(tc, text="Expense Summary by Department", font=FONT_HEADER, bg=C["card"]).pack(anchor="w", pady=(0,8))
        cols = ("Department", "Total Expenses (₹)")
        tv, sb = make_table(tc, cols)
        tv.column("Department", width=300)
        tv.column("Total Expenses (₹)", width=200)
        tv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        for r in self.db.expense_summary():
            tv.insert("", "end", values=(r["department"], f"₹{r['total']:,.2f}"))

    def _export_expenses_excel(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("Missing", "openpyxl not installed. Run: pip install openpyxl")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")], title="Save Expense Report")
        if not path: return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Expenses"
        headers = ["ID", "Date", "Department", "Category", "Description", "Amount", "Payment", "Created By"]
        ws.append(headers)
        for r in self.db.get_expenses():
            ws.append([r["expense_id"], r["date"], r["department"], r["category"],
                       r["description"], r["amount"], r["payment_method"], r["created_by"]])
        wb.save(path)
        messagebox.showinfo("Exported", f"Expenses exported to:\n{path}")

    def _export_equipment_excel(self):
        if not HAS_OPENPYXL:
            messagebox.showerror("Missing", "openpyxl not installed. Run: pip install openpyxl")
            return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")], title="Save Equipment Report")
        if not path: return
        import openpyxl
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Equipment"
        headers = ["ID", "Name", "Manufacturer", "Model", "Serial", "Department",
                   "Purchase Date", "Cost", "Vendor", "Warranty", "Status"]
        ws.append(headers)
        for r in self.db.get_equipment():
            ws.append([r["equipment_id"], r["name"], r["manufacturer"], r["model"],
                       r["serial_number"], r["department"], r["purchase_date"],
                       r["purchase_cost"], r["vendor"], r["warranty_expiry"], r["status"]])
        wb.save(path)
        messagebox.showinfo("Exported", f"Equipment report saved to:\n{path}")

    def _export_expenses_pdf(self):
        if not HAS_REPORTLAB:
            messagebox.showerror("Missing", "reportlab not installed. Run: pip install reportlab")
            return
        path = filedialog.asksaveasfilename(defaultextension=".pdf",
                filetypes=[("PDF", "*.pdf")], title="Save PDF Report")
        if not path: return
        doc = SimpleDocTemplate(path, pagesize=A4)
        styles = getSampleStyleSheet()
        elements = [
            Paragraph("Hospital Expense Report", styles["Title"]),
            Paragraph(f"Generated: {datetime.date.today()}", styles["Normal"]),
            Spacer(1, 20),
        ]
        data = [["Date", "Department", "Category", "Amount"]]
        for r in self.db.get_expenses():
            data.append([r["date"], r["department"], r["category"], f"₹{r['amount']:,.2f}"])
        t = Table(data, colWidths=[80, 130, 160, 80])
        t.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), rl_colors.HexColor("#1A3C5E")),
            ("TEXTCOLOR",  (0,0), (-1,0), rl_colors.white),
            ("FONTNAME",   (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTSIZE",   (0,0), (-1,-1), 9),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [rl_colors.whitesmoke, rl_colors.white]),
            ("GRID", (0,0), (-1,-1), 0.4, rl_colors.grey),
        ]))
        elements.append(t)
        doc.build(elements)
        messagebox.showinfo("Exported", f"PDF report saved to:\n{path}")

    # ─────────────────────────────────────────────────────────────────────────
    # DEPARTMENTS
    # ─────────────────────────────────────────────────────────────────────────
    def show_departments(self):
        self._clear_content()
        frame = tk.Frame(self.content, bg=C["bg"])
        frame.pack(fill="both", expand=True, padx=20, pady=10)
        tk.Label(frame, text="Department Overview", font=FONT_TITLE, bg=C["bg"], fg=C["text"]).pack(anchor="w", pady=(0,12))

        summary = {r["department"]: r["total"] for r in self.db.expense_summary()}
        equip_rows = self.db.get_equipment()
        equip_by_dept = {}
        for r in equip_rows:
            equip_by_dept.setdefault(r["department"], []).append(r)

        grid = tk.Frame(frame, bg=C["bg"])
        grid.pack(fill="both", expand=True)
        for i, dept in enumerate(DEPARTMENTS):
            c2 = card(grid, padx=14, pady=12)
            c2.grid(row=i//3, column=i%3, padx=8, pady=8, sticky="nsew")
            grid.columnconfigure(i%3, weight=1)
            tk.Label(c2, text=dept, font=FONT_HEADER, bg=C["card"], fg=C["accent"]).pack(anchor="w")
            total = summary.get(dept, 0)
            eq_count = len(equip_by_dept.get(dept, []))
            tk.Label(c2, text=f"Total Expenses:  ₹{total:,.2f}", font=FONT_BODY, bg=C["card"]).pack(anchor="w", pady=2)
            tk.Label(c2, text=f"Equipment Count: {eq_count}", font=FONT_BODY, bg=C["card"]).pack(anchor="w")

# ─────────────────────────────────────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────
def main():
    db = Database()
    root = tk.Tk()
    root.withdraw()

    def on_login(user):
        root.deiconify()
        for w in root.winfo_children():
            w.destroy()
        HospitalApp(root, db, user)

    login_win = tk.Toplevel(root)
    login_win.protocol("WM_DELETE_WINDOW", root.destroy)
    LoginWindow(login_win, db, lambda u: (login_win.destroy(), on_login(u)))

    root.mainloop()

if __name__ == "__main__":
    main()