# ============================================================
#  FS-01: Bank Performance Profiling System
#  Desktop GUI Application — Tkinter
#  Ardhi University — Financial Sector Supervision Project
#
#  IMPROVEMENTS IN THIS VERSION:
#  1. Per-cell colour coding in Analysis table:
#       - RED   → ratio value did NOT meet BOT threshold
#       - BLUE  → ratio value meets/exceeds BOT threshold
#  2. Five-tier Performance Status (replaces binary PASS/FAIL):
#       - Excellent  → 0 failed ratios
#       - Very Good  → 1 failed ratio
#       - Good       → 2 failed ratios
#       - Bad        → 3 failed ratios
#       - Very Bad   → 4-5 failed ratios
#  3. Multi-format data upload: CSV, Excel, PDF, Word
#  4. FIX: PDF output folder now sits next to app.py
#  5. FIX: PDF Reports shows ALL years when "All Years" selected
# ============================================================

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from fpdf import FPDF
import os
import threading

try:
    import pdfplumber
    PDFPLUMBER_AVAILABLE = True
except ImportError:
    PDFPLUMBER_AVAILABLE = False

try:
    from docx import Document as DocxDocument
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

# ============================================================
# BOT REGULATORY THRESHOLDS
# ============================================================

BOT_THRESHOLDS = {
    "capital_adequacy_pct": {"min": 12.0, "max": None,  "label": "Capital Adequacy Ratio (CAR)"},
    "npl_ratio_pct":        {"min": None, "max": 10.0,  "label": "Non-Performing Loans (NPL)"},
    "roa_pct":              {"min": 1.0,  "max": None,  "label": "Return on Assets (ROA)"},
    "liquidity_ratio_pct":  {"min": 20.0, "max": None,  "label": "Liquidity Ratio"},
    "roe_pct":              {"min": 8.0,  "max": None,  "label": "Return on Equity (ROE)"},
}

REQUIRED_COLUMNS = [
    "bank_name", "year", "total_assets_bn_tzs", "net_profit_bn_tzs",
    "equity_bn_tzs", "capital_bn_tzs", "risk_weighted_assets_bn_tzs",
    "npl_bn_tzs", "total_loans_bn_tzs", "liquid_assets_bn_tzs",
    "short_term_liabilities_bn_tzs",
]

NUMERIC_COLS = [
    "total_assets_bn_tzs", "net_profit_bn_tzs", "equity_bn_tzs",
    "capital_bn_tzs", "risk_weighted_assets_bn_tzs", "npl_bn_tzs",
    "total_loans_bn_tzs", "liquid_assets_bn_tzs", "short_term_liabilities_bn_tzs",
]

OUTLIER_LIMITS = {
    "capital_adequacy_pct": 100.0, "npl_ratio_pct": 100.0,
    "roa_pct": 50.0, "liquidity_ratio_pct": 100.0,
    "roe_pct": 100.0, "total_assets_bn_tzs": 999999.0,
}

# ============================================================
# FIVE-TIER PERFORMANCE STATUS
# ============================================================

def get_performance_tier(failed_count, car_failed=False):
    if car_failed:
        return "Very Bad", "verybad"
    if failed_count == 0:
        return "Excellent",  "excellent"
    elif failed_count == 1:
        return "Very Good",  "verygood"
    elif failed_count == 2:
        return "Good",       "good"
    elif failed_count == 3:
        return "Bad",        "bad"
    else:
        return "Very Bad",   "verybad"

# ============================================================
# THEMES
# ============================================================

THEMES = {
    "🌙 Dark": {
        "bg": "#0D1117", "sidebar": "#0A0F14", "card": "#161B22",
        "card2": "#1C2330", "topbar": "#161B22", "border": "#30363D",
        "text": "#E6EDF3", "muted": "#8B949E", "dim": "#6E7681",
        "accent": "#F0A500", "accent2": "#E08C00",
        "pass_c": "#2E86AB", "fail_c": "#E84855",
        "tier_excellent": "#00C851", "tier_verygood": "#2E86AB",
        "tier_good": "#F0A500", "tier_bad": "#FF8C00", "tier_verybad": "#E84855",
        "chart_bg": "#161B22", "chart_gr": "#21262D",
        "nav_sel": "#1E3A5F", "btn_fg": "#0D1117",
    },
    "🟢 BOT Green": {
        "bg": "#0A1A0F", "sidebar": "#061209", "card": "#0F2318",
        "card2": "#163020", "topbar": "#0F2318", "border": "#1E4A2A",
        "text": "#D8F0DC", "muted": "#7EAF87", "dim": "#4A7A54",
        "accent": "#2ECC71", "accent2": "#27AE60",
        "pass_c": "#00E676", "fail_c": "#FF5252",
        "tier_excellent": "#00E676", "tier_verygood": "#1DE9B6",
        "tier_good": "#FFEB3B", "tier_bad": "#FF9800", "tier_verybad": "#FF5252",
        "chart_bg": "#0F2318", "chart_gr": "#163020",
        "nav_sel": "#1A4A28", "btn_fg": "#061209",
    },
    "🔵 Blue Pro": {
        "bg": "#0B1727", "sidebar": "#081120", "card": "#112033",
        "card2": "#18304A", "topbar": "#112033", "border": "#1E3A58",
        "text": "#E8F4FD", "muted": "#8BAABF", "dim": "#5A7A94",
        "accent": "#00B4D8", "accent2": "#0096C7",
        "pass_c": "#00B4D8", "fail_c": "#FF6B6B",
        "tier_excellent": "#00E5FF", "tier_verygood": "#00B4D8",
        "tier_good": "#FFD600", "tier_bad": "#FF9800", "tier_verybad": "#FF6B6B",
        "chart_bg": "#112033", "chart_gr": "#18304A",
        "nav_sel": "#1A3A5C", "btn_fg": "#081120",
    },
    "⚫ Midnight Black": {
        "bg": "#050505", "sidebar": "#020202", "card": "#0E0E0E",
        "card2": "#181818", "topbar": "#0E0E0E", "border": "#2A2A2A",
        "text": "#F0F0F0", "muted": "#888888", "dim": "#555555",
        "accent": "#BB86FC", "accent2": "#9A67EA",
        "pass_c": "#03DAC6", "fail_c": "#CF6679",
        "tier_excellent": "#03DAC6", "tier_verygood": "#BB86FC",
        "tier_good": "#FFD740", "tier_bad": "#FF9800", "tier_verybad": "#CF6679",
        "chart_bg": "#0E0E0E", "chart_gr": "#1A1A1A",
        "nav_sel": "#1E1E3A", "btn_fg": "#050505",
    },
}

T = THEMES["🌙 Dark"]

# ── FIX 1: pdf_downloads sits right next to app.py ──────────
DEFAULT_PDF_OUTPUT_DIR = os.path.join(
    os.path.dirname(os.path.abspath(__file__)), "pdf_downloads"
)

TREND_PALETTE = [
    "#58A4B0", "#F0A500", "#A663CC", "#E84855",
    "#4CAF82", "#FF9F43", "#48CAE4", "#F368E0",
]

FONT_TITLE = ("Helvetica", 20, "bold")
FONT_SUB   = ("Helvetica", 11)
FONT_LABEL = ("Helvetica", 10)
FONT_BOLD  = ("Helvetica", 10, "bold")
FONT_SMALL = ("Helvetica", 9)
FONT_MONO  = ("Courier", 9)
FONT_LARGE = ("Helvetica", 13, "bold")

# ============================================================
# DATA CLEANING
# ============================================================

def clean_data(df, report=False):
    df = df.copy()
    issues = []

    orig_names = df["bank_name"].astype(str).tolist()
    df["bank_name"] = df["bank_name"].astype(str).str.strip().str.title()
    changed = sum(1 for a, b in zip(orig_names, df["bank_name"].tolist()) if a != b)
    if changed:
        issues.append(f"  [FIXED]  Bank names: cleaned {changed} name(s)")

    pct_fixed = comma_fixed = 0
    for col in NUMERIC_COLS:
        if col in df.columns:
            s = df[col].astype(str)
            pct_fixed   += int(s.str.contains("%", regex=False).sum())
            comma_fixed += int(s.str.contains(",", regex=False).sum())
            df[col] = (s.str.replace("%", "", regex=False)
                        .str.replace(",", "", regex=False).str.strip())
    if pct_fixed:
        issues.append(f"  [FIXED]  Removed % sign from {pct_fixed} cell(s)")
    if comma_fixed:
        issues.append(f"  [FIXED]  Removed commas from {comma_fixed} cell(s)")

    for col in NUMERIC_COLS:
        if col in df.columns:
            before_nulls = int(df[col].isna().sum())
            df[col] = pd.to_numeric(df[col], errors="coerce")
            new_nulls = int(df[col].isna().sum()) - before_nulls
            if new_nulls > 0:
                issues.append(f"  [FIXED]  {new_nulls} unreadable value(s) in {col}")

    before_len = len(df)
    df = df.dropna(subset=["bank_name", "year"])
    removed = before_len - len(df)
    if removed:
        issues.append(f"  [FIXED]  Removed {removed} row(s) with missing bank name or year")

    before_len = len(df)
    df = df.drop_duplicates()
    removed = before_len - len(df)
    if removed:
        issues.append(f"  [FIXED]  Removed {removed} duplicate row(s)")

    ratio_cols = [c for c in NUMERIC_COLS if c != "total_assets_bn_tzs"]
    for col in ratio_cols:
        if col in df.columns:
            neg = int((df[col] < 0).sum())
            if neg:
                df[col] = df[col].abs()
                issues.append(f"  [FIXED]  Flipped {neg} negative value(s) in {col}")

    for col, limit in OUTLIER_LIMITS.items():
        if col in df.columns:
            bad = int((df[col] > limit).sum())
            if bad:
                df.loc[df[col] > limit, col] = float("nan")
                issues.append(f"  [FIXED]  Removed {bad} outlier(s) in {col} (>{limit})")

    still_missing = []
    for col in NUMERIC_COLS:
        if col in df.columns and df[col].isna().any():
            null_count = int(df[col].isna().sum())
            df[col] = df.groupby("bank_name")[col].transform(
                lambda x: x.fillna(x.mean()))
            df[col] = df[col].fillna(df[col].mean())
            issues.append(f"  [FIXED]  Filled {null_count} missing value(s) in {col}")
            if df[col].isna().any():
                still_missing.append(col)

    if still_missing:
        issues.append(f"  [WARNING]  Could not fill: {', '.join(still_missing)}")

    if not issues:
        issues.append("  No problems found — data is already clean!")

    if report:
        return df, issues
    return df

# ============================================================
# RATIO CALCULATION
# ============================================================

def calculate_ratios(df):
    df = df.copy()
    required_inputs = [
        "net_profit_bn_tzs", "total_assets_bn_tzs", "equity_bn_tzs",
        "capital_bn_tzs", "risk_weighted_assets_bn_tzs", "npl_bn_tzs",
        "total_loans_bn_tzs", "liquid_assets_bn_tzs", "short_term_liabilities_bn_tzs",
    ]
    missing = [col for col in required_inputs if col not in df.columns]
    if missing:
        raise KeyError(f"Missing ratio input columns: {', '.join(missing)}")

    def safe_pct(numerator, denominator):
        return numerator.div(denominator.where(denominator != 0)) * 100

    df["roa_pct"]              = safe_pct(df["net_profit_bn_tzs"],    df["total_assets_bn_tzs"])
    df["roe_pct"]              = safe_pct(df["net_profit_bn_tzs"],    df["equity_bn_tzs"])
    df["capital_adequacy_pct"] = safe_pct(df["capital_bn_tzs"],       df["risk_weighted_assets_bn_tzs"])
    df["npl_ratio_pct"]        = safe_pct(df["npl_bn_tzs"],           df["total_loans_bn_tzs"])
    df["liquidity_ratio_pct"]  = safe_pct(df["liquid_assets_bn_tzs"], df["short_term_liabilities_bn_tzs"])
    return df

# ============================================================
# COMPLIANCE CHECK
# ============================================================

def check_compliance(df):
    df = df.copy()
    compliance_cols = []
    for ratio, info in BOT_THRESHOLDS.items():
        col = f"{ratio}_pass"
        compliance_cols.append(col)
        if info["min"] is not None:
            df[col] = df[ratio] >= info["min"]
        else:
            df[col] = df[ratio] <= info["max"]

    df["failed_count"] = df[compliance_cols].apply(
        lambda row: sum(1 for c in compliance_cols if not row[c]), axis=1
    )

    def assign_tier(row):
        car_failed = not row["capital_adequacy_pct_pass"]
        return get_performance_tier(int(row["failed_count"]), car_failed=car_failed)[0]

    df["performance"] = df.apply(assign_tier, axis=1)
    df["compliant"]   = df[compliance_cols].all(axis=1)
    return df

# ============================================================
# FILE READERS
# ============================================================

def read_pdf_table(path):
    if not PDFPLUMBER_AVAILABLE:
        raise RuntimeError(
            "PDF support requires pdfplumber.\n"
            "Install it with:  pip install pdfplumber")
    headers = None
    rows = []
    with pdfplumber.open(path) as pdf:
        for page in pdf.pages:
            for table in page.extract_tables():
                if not table:
                    continue
                this_header = [str(c).strip() if c else "" for c in table[0]]
                body = table[1:]
                if headers is None:
                    headers = this_header
                    rows.extend(body)
                elif this_header == headers:
                    rows.extend(body)
                else:
                    rows.extend(table)
    if headers is None or not rows:
        raise ValueError("No data table found in this PDF.")
    clean_rows = [
        [("" if c is None else str(c).replace("\n", " ").strip()) for c in row]
        for row in rows
    ]
    return pd.DataFrame(clean_rows, columns=headers)

def read_word_table(path):
    if not DOCX_AVAILABLE:
        raise RuntimeError(
            "Word support requires python-docx.\n"
            "Install it with:  pip install python-docx")
    doc = DocxDocument(path)
    if not doc.tables:
        raise ValueError("No table found in this Word document.")
    table = doc.tables[0]
    grid  = [[cell.text.strip() for cell in row.cells] for row in table.rows]
    if len(grid) < 2:
        raise ValueError("The table in this Word document has no data rows.")
    return pd.DataFrame(grid[1:], columns=grid[0])

# ============================================================
# PDF SCORECARD GENERATION
# ============================================================

def generate_pdf_scorecard(bank_name, bank_df, output_folder, year=None):
    pdf  = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=15)
    rows = bank_df if year is None else bank_df[bank_df["year"] == int(year)]
    if len(rows) == 0:
        raise ValueError(f"No data for {bank_name} in year {year}")

    for _, row in rows.iterrows():
        pdf.add_page()

        # Header
        pdf.set_fill_color(13, 17, 23)
        pdf.rect(0, 0, 210, 30, style="F")
        pdf.set_fill_color(240, 165, 0)
        pdf.rect(0, 28, 210, 3, style="F")
        pdf.set_text_color(240, 165, 0)
        pdf.set_font("Helvetica", "B", 17)
        pdf.set_xy(10, 7)
        pdf.cell(0, 10, "Bank Performance Scorecard", ln=True)
        pdf.set_font("Helvetica", "", 10)
        pdf.set_text_color(180, 180, 180)
        pdf.set_xy(10, 18)
        pdf.cell(0, 6, "Bank of Tanzania | Supervision Report | FS-01 System", ln=True)

        # Bank info band
        pdf.set_fill_color(22, 27, 34)
        pdf.rect(10, 36, 190, 22, style="F")
        pdf.set_text_color(240, 165, 0)
        pdf.set_font("Helvetica", "B", 13)
        pdf.set_xy(14, 38)
        pdf.cell(0, 7, str(bank_name), ln=True)
        pdf.set_font("Helvetica", "", 10)
        pdf.set_text_color(200, 200, 200)
        pdf.set_xy(14, 46)
        pdf.cell(90, 5, f"Financial Year: {int(row['year'])}")
        pdf.cell(0, 5, f"Total Assets: TZS {row['total_assets_bn_tzs']:,.1f} Billion", ln=True)

        # Table header
        pdf.set_xy(10, 64)
        pdf.set_fill_color(28, 35, 48)
        pdf.set_text_color(240, 165, 0)
        pdf.set_font("Helvetica", "B", 10)
        pdf.cell(82, 9, "  Ratio",       border=0, fill=True)
        pdf.cell(28, 9, "Value",         border=0, fill=True, align="C")
        pdf.cell(36, 9, "BOT Threshold", border=0, fill=True, align="C")
        pdf.cell(34, 9, "Status",        border=0, fill=True, align="C")
        pdf.ln()

        # Ratio rows
        pdf.set_font("Helvetica", "", 10)
        for idx, (ratio, info) in enumerate(BOT_THRESHOLDS.items()):
            value  = row[ratio]
            passed = row[f"{ratio}_pass"]
            thresh = f">= {info['min']}%" if info["min"] else f"<= {info['max']}%"
            bg = (22, 27, 34) if idx % 2 == 0 else (18, 22, 30)
            pdf.set_fill_color(*bg)
            pdf.set_text_color(220, 220, 220)
            pdf.cell(82, 9, f"  {info['label']}", border=0, fill=True)
            pdf.set_text_color(46, 134, 171) if passed else pdf.set_text_color(232, 72, 85)
            pdf.cell(28, 9, f"{value:.1f}%", border=0, fill=True, align="C")
            pdf.set_text_color(150, 150, 150)
            pdf.cell(36, 9, thresh, border=0, fill=True, align="C")
            pdf.set_text_color(46, 134, 171) if passed else pdf.set_text_color(232, 72, 85)
            pdf.cell(34, 9, "  PASS" if passed else "  FAIL", border=0, fill=True)
            pdf.ln()

        # Verdict banner
        pdf.set_xy(10, pdf.get_y() + 10)
        tier_label = row["performance"]
        failed_n   = int(row["failed_count"])
        car_failed = not row["capital_adequacy_pct_pass"]
        tier_colours = {
            "Excellent": (0, 200, 81),   "Very Good": (46, 134, 171),
            "Good":      (240, 165, 0),  "Bad":       (255, 140, 0),
            "Very Bad":  (232, 72, 85),
        }
        pdf.set_fill_color(*tier_colours.get(tier_label, (100, 100, 100)))
        pdf.set_text_color(255, 255, 255)
        pdf.set_font("Helvetica", "B", 12)
        if car_failed:
            verdict = "PERFORMANCE: VERY BAD  — CAR failure (capital adequacy breach)"
        else:
            verdict = f"PERFORMANCE: {tier_label.upper()}  ({failed_n} ratio{'s' if failed_n != 1 else ''} failed)"
        pdf.cell(0, 13, verdict, fill=True, align="C", ln=True)

        # Footer
        pdf.set_fill_color(13, 17, 23)
        pdf.rect(0, 273, 210, 24, style="F")
        pdf.set_xy(10, 278)
        pdf.set_font("Helvetica", "I", 8)
        pdf.set_text_color(110, 110, 110)
        pdf.cell(0, 5,
                 "Generated by FS-01 Bank Performance Profiling System - Ardhi University",
                 align="C")

    safe     = bank_name.replace(" ", "_").replace("/", "-")
    year_tag = f"_{int(year)}" if year is not None else "_all_years"
    path     = os.path.join(output_folder, f"{safe}_scorecard{year_tag}.pdf")
    pdf.output(path)
    return path

# ============================================================
# MAIN APPLICATION CLASS
# ============================================================

class BankProfilingApp(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("FS-01  ·  Bank Performance Profiling System  —  Ardhi University")
        self.geometry("1280x800")
        self.minsize(1050, 680)
        self.df             = None
        self.raw_df         = None
        self._current_fig   = None
        self._current_theme = "🌙 Dark"
        self.output_folder  = DEFAULT_PDF_OUTPUT_DIR
        os.makedirs(self.output_folder, exist_ok=True)
        self._apply_ttk_style()
        self._build_ui()
        self._apply_theme()

    # ── TTK STYLE ─────────────────────────────────────────────

    def _apply_ttk_style(self):
        style = ttk.Style()
        style.theme_use("clam")
        t = THEMES[self._current_theme]
        style.configure("App.Treeview",
                        background=t["card"], foreground=t["text"],
                        fieldbackground=t["card"], rowheight=30,
                        font=FONT_SMALL, borderwidth=0)
        style.configure("App.Treeview.Heading",
                        background=t["card2"], foreground=t["accent"],
                        font=FONT_BOLD, relief="flat", borderwidth=0)
        style.map("App.Treeview",
                  background=[("selected", t["nav_sel"])],
                  foreground=[("selected", t["text"])])
        style.configure("App.TCombobox",
                        fieldbackground=t["card2"], background=t["card2"],
                        foreground=t["text"], arrowcolor=t["accent"],
                        bordercolor=t["border"],
                        lightcolor=t["card2"], darkcolor=t["card2"])
        style.map("App.TCombobox",
                  fieldbackground=[("readonly", t["card2"])],
                  foreground=[("readonly", t["text"])],
                  selectbackground=[("readonly", t["card2"])],
                  selectforeground=[("readonly", t["text"])])
        self.option_add("*TCombobox*Listbox.background",       t["card2"])
        self.option_add("*TCombobox*Listbox.foreground",       t["text"])
        self.option_add("*TCombobox*Listbox.selectBackground", t["nav_sel"])
        self.option_add("*TCombobox*Listbox.selectForeground", t["text"])

    # ── UI CONSTRUCTION ────────────────────────────────────────

    def _build_ui(self):
        t = THEMES[self._current_theme]

        self.sidebar = tk.Frame(self, bg=t["sidebar"], width=230)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        logo_f = tk.Frame(self.sidebar, bg=t["sidebar"], height=80)
        logo_f.pack(fill="x")
        logo_f.pack_propagate(False)
        self.lbl_logo = tk.Label(logo_f, text="FS-01",
                                 font=("Helvetica", 24, "bold"),
                                 bg=t["sidebar"], fg=t["accent"])
        self.lbl_logo.pack(pady=(18, 0))
        self.lbl_sub = tk.Label(logo_f, text="Bank Profiling System",
                                font=("Helvetica", 8),
                                bg=t["sidebar"], fg=t["muted"])
        self.lbl_sub.pack()

        self.div1 = tk.Frame(self.sidebar, bg=t["border"], height=1)
        self.div1.pack(fill="x", padx=16, pady=(10, 0))

        self.lbl_nav = tk.Label(self.sidebar, text="NAVIGATION",
                                font=("Helvetica", 8, "bold"),
                                bg=t["sidebar"], fg=t["dim"])
        self.lbl_nav.pack(anchor="w", padx=18, pady=(16, 6))

        self.nav_buttons = {}
        nav_items = [
            ("  ⬆  Upload Data",  "upload",    self._show_upload),
            ("  ≡  Analysis",      "analysis",  self._show_analysis),
            ("  ◉  Dashboard",     "dashboard", self._show_dashboard),
            ("  ⬇  PDF Reports",  "reports",   self._show_reports),
        ]
        for label, key, cmd in nav_items:
            btn = tk.Button(self.sidebar, text=label, font=FONT_LABEL,
                            bg=t["sidebar"], fg=t["muted"], bd=0,
                            activebackground=t["card"],
                            activeforeground=t["accent"],
                            anchor="w", padx=14, pady=11,
                            cursor="hand2", command=cmd)
            btn.pack(fill="x", padx=8, pady=1)
            self.nav_buttons[key] = btn

        self.div2 = tk.Frame(self.sidebar, bg=t["border"], height=1)
        self.div2.pack(fill="x", padx=16, pady=(16, 0))

        self.status_var = tk.StringVar(value="No data loaded")
        self.lbl_status = tk.Label(self.sidebar, textvariable=self.status_var,
                                   font=FONT_SMALL, bg=t["sidebar"], fg=t["muted"],
                                   wraplength=196, justify="left")
        self.lbl_status.pack(side="bottom", padx=16, pady=18, anchor="w")

        self.main_frame = tk.Frame(self, bg=t["bg"])
        self.main_frame.pack(side="left", fill="both", expand=True)

        self.topbar = tk.Frame(self.main_frame, bg=t["topbar"], height=58)
        self.topbar.pack(fill="x")
        self.topbar.pack_propagate(False)
        self.topbar_accent = tk.Frame(self.topbar, bg=t["accent"], width=4)
        self.topbar_accent.pack(side="left", fill="y")
        self.lbl_page_title = tk.Label(self.topbar, text="Upload Bank Data",
                                       font=FONT_LARGE, bg=t["topbar"], fg=t["text"])
        self.lbl_page_title.pack(side="left", padx=20, pady=16)
        self.lbl_page_sub = tk.Label(self.topbar,
                                     text="Load a CSV, Excel, PDF, or Word file to begin",
                                     font=FONT_SMALL, bg=t["topbar"], fg=t["muted"])
        self.lbl_page_sub.pack(side="left", pady=16)

        tk.Label(self.topbar, text="Theme:", font=FONT_SMALL,
                 bg=t["topbar"], fg=t["muted"]).pack(side="right", padx=(0, 4))
        self.theme_var = tk.StringVar(value=self._current_theme)
        self.theme_combo = ttk.Combobox(
            self.topbar, textvariable=self.theme_var,
            values=list(THEMES.keys()), width=18,
            state="readonly", style="App.TCombobox")
        self.theme_combo.pack(side="right", padx=(0, 16))
        self.theme_combo.bind("<<ComboboxSelected>>", self._on_theme_change)

        self.container = tk.Frame(self.main_frame, bg=t["bg"])
        self.container.pack(fill="both", expand=True, padx=20, pady=16)

        self.pages = {}
        self._build_upload_page()
        self._build_analysis_page()
        self._build_dashboard_page()
        self._build_reports_page()
        self._show_upload()

    # ── THEME ENGINE ───────────────────────────────────────────

    def _on_theme_change(self, event=None):
        self._current_theme = self.theme_var.get()
        global T
        T = THEMES[self._current_theme]
        self._apply_ttk_style()
        self._apply_theme()
        if self.df is not None:
            if self._current_fig is not None:
                plt.close(self._current_fig)
                self._current_fig = None
            for w in self.chart_frame.winfo_children():
                w.destroy()
            self._draw_dashboard()

    def _apply_theme(self):
        t = THEMES[self._current_theme]
        self.configure(bg=t["bg"])
        self.sidebar.configure(bg=t["sidebar"])
        self.lbl_logo.configure(bg=t["sidebar"], fg=t["accent"])
        self.lbl_sub.configure(bg=t["sidebar"], fg=t["muted"])
        self.div1.configure(bg=t["border"])
        self.div2.configure(bg=t["border"])
        self.lbl_nav.configure(bg=t["sidebar"], fg=t["dim"])
        self.lbl_status.configure(bg=t["sidebar"], fg=t["muted"])
        self.main_frame.configure(bg=t["bg"])
        self.topbar.configure(bg=t["topbar"])
        self.topbar_accent.configure(bg=t["accent"])
        self.lbl_page_title.configure(bg=t["topbar"], fg=t["text"])
        self.lbl_page_sub.configure(bg=t["topbar"], fg=t["muted"])
        self.container.configure(bg=t["bg"])
        for k, btn in self.nav_buttons.items():
            btn.configure(bg=t["sidebar"], fg=t["muted"],
                          activebackground=t["card"],
                          activeforeground=t["accent"])
        self._activate_nav(getattr(self, "_active_page", "upload"))
        for page in self.pages.values():
            self._recolor_widget(page, t)

    def _recolor_widget(self, widget, t):
        wclass = widget.__class__.__name__
        try:
            if wclass == "Frame":
                widget.configure(bg=t["bg"]
                                 if widget.master == self.container else t["card"])
            elif wclass == "Label":
                pbg = widget.master.cget("bg") if widget.master else t["card"]
                widget.configure(bg=pbg)
                fg = widget.cget("fg")
                if fg in [th["accent"] for th in THEMES.values()]:
                    widget.configure(fg=t["accent"])
                elif fg in [th["muted"] for th in THEMES.values()]:
                    widget.configure(fg=t["muted"])
                elif fg in [th["pass_c"] for th in THEMES.values()]:
                    widget.configure(fg=t["pass_c"])
                elif fg in [th["fail_c"] for th in THEMES.values()]:
                    widget.configure(fg=t["fail_c"])
                else:
                    widget.configure(fg=t["text"])
            elif wclass == "Button":
                bg = widget.cget("bg")
                if bg in [th["accent"] for th in THEMES.values()]:
                    widget.configure(bg=t["accent"], fg=t["btn_fg"],
                                     activebackground=t["accent2"])
                elif bg in [th["pass_c"] for th in THEMES.values()]:
                    widget.configure(bg=t["pass_c"], fg="#FFFFFF")
                else:
                    widget.configure(bg=t["card2"], fg=t["text"],
                                     activebackground=t["border"])
        except Exception:
            pass
        for child in widget.winfo_children():
            self._recolor_widget(child, t)

    # ── NAVIGATION ─────────────────────────────────────────────

    def _activate_nav(self, key):
        self._active_page = key
        t = THEMES[self._current_theme]
        for k, btn in self.nav_buttons.items():
            btn.configure(bg=t["card"] if k == key else t["sidebar"],
                          fg=t["accent"] if k == key else t["muted"])

    def _show_page(self, key, title, subtitle):
        for p in self.pages.values():
            p.pack_forget()
        self.pages[key].pack(fill="both", expand=True)
        self.lbl_page_title.config(text=title)
        self.lbl_page_sub.config(text=subtitle)
        self._activate_nav(key)

    def _show_upload(self):
        self._show_page("upload", "Upload Bank Data",
                        "Load a CSV, Excel, PDF, or Word file to begin analysis")

    def _ensure_analyzed(self):
        if self.raw_df is None:
            messagebox.showwarning("No Data", "Please upload a data file first.")
            return False
        if self.df is None:
            cleaned    = clean_data(self.raw_df.copy())
            calculated = calculate_ratios(cleaned)
            self.df    = check_compliance(calculated)
            t = THEMES[self._current_theme]
            self.analyze_btn.config(text="✔  Analysis Complete",
                                    bg=t["pass_c"], fg="#FFFFFF")
        return True

    def _show_analysis(self):
        if not self._ensure_analyzed():
            return
        self._show_page("analysis", "Analysis Results",
                        "Ratio calculations and BOT compliance status")
        self._populate_analysis()

    def _show_dashboard(self):
        if not self._ensure_analyzed():
            return
        self._show_page("dashboard", "Performance Dashboard",
                        "Visual comparison of all banks")
        self._draw_dashboard()

    def _show_reports(self):
        if not self._ensure_analyzed():
            return
        self._show_page("reports", "PDF Scorecard Reports",
                        "Generate and download individual bank reports")
        self._populate_reports()

    # ── PAGE: UPLOAD ───────────────────────────────────────────

    def _build_upload_page(self):
        t = THEMES[self._current_theme]
        page = tk.Frame(self.container, bg=t["bg"])
        self.pages["upload"] = page

        card = tk.Frame(page, bg=t["card"])
        card.pack(fill="x", pady=(10, 16))

        tk.Label(card, text="Step 1 — Upload your bank data file",
                 font=FONT_BOLD, bg=t["card"], fg=t["accent"]).pack(
                 anchor="w", padx=20, pady=(18, 4))
        tk.Label(card,
                 text="Accepted: CSV (.csv), Excel (.xlsx/.xls), "
                      "PDF (.pdf — real table, not scanned), Word (.docx — first table used).",
                 font=FONT_SMALL, bg=t["card"], fg=t["muted"],
                 wraplength=750, justify="left").pack(anchor="w", padx=20, pady=(0, 4))
        tk.Label(card,
                 text="Required columns: bank_name, year, total_assets_bn_tzs, "
                      "net_profit_bn_tzs, equity_bn_tzs, capital_bn_tzs, "
                      "risk_weighted_assets_bn_tzs, npl_bn_tzs, total_loans_bn_tzs, "
                      "liquid_assets_bn_tzs, short_term_liabilities_bn_tzs",
                 font=FONT_SMALL, bg=t["card"], fg=t["muted"],
                 wraplength=750, justify="left").pack(anchor="w", padx=20, pady=(0, 14))

        btn_row = tk.Frame(card, bg=t["card"])
        btn_row.pack(anchor="w", padx=20, pady=(0, 18))

        tk.Button(btn_row, text="  Browse File (CSV / Excel / PDF / Word)",
                  font=FONT_BOLD, bg=t["accent"], fg=t["btn_fg"],
                  padx=16, pady=9, bd=0, cursor="hand2",
                  activebackground=t["accent2"],
                  command=self._browse_file).pack(side="left", padx=(0, 10))

        tk.Button(btn_row, text="  Use Sample Data", font=FONT_LABEL,
                  bg=t["card2"], fg=t["text"], padx=16, pady=9, bd=0,
                  cursor="hand2", activebackground=t["border"],
                  command=self._load_sample).pack(side="left")

        self.file_label = tk.Label(card, text="No file selected",
                                   font=FONT_SMALL, bg=t["card"], fg=t["muted"])
        self.file_label.pack(anchor="w", padx=20, pady=(0, 12))

        self.analyze_btn = tk.Button(
            page, text="  Analyze Data",
            font=("Helvetica", 11, "bold"),
            bg=t["card2"], fg=t["muted"],
            padx=24, pady=11, bd=0,
            cursor="hand2", state="disabled",
            activebackground=t["accent2"],
            command=self._run_analysis)
        self.analyze_btn.pack(anchor="w", pady=(0, 16))

        preview_card = tk.Frame(page, bg=t["card"])
        preview_card.pack(fill="both", expand=True)
        tk.Label(preview_card, text="Data Preview",
                 font=FONT_BOLD, bg=t["card"], fg=t["accent"]).pack(
                 anchor="w", padx=20, pady=(14, 6))
        tf = tk.Frame(preview_card, bg=t["card"])
        tf.pack(fill="both", expand=True, padx=20, pady=(0, 16))
        self.preview_tree = self._make_tree(tf, [
            "Bank", "Year", "Assets", "Net Profit", "Equity",
            "Capital", "RWA", "NPL Amount", "Loans",
            "Liquid Assets", "Short-Term Liabilities",
        ])

    def _browse_file(self):
        path = filedialog.askopenfilename(
            title="Select bank data file",
            filetypes=[
                ("All supported files", "*.csv *.xlsx *.xls *.pdf *.docx"),
                ("CSV files",   "*.csv"),
                ("Excel files", "*.xlsx *.xls"),
                ("PDF files",   "*.pdf"),
                ("Word files",  "*.docx"),
                ("All files",   "*.*"),
            ])
        if not path:
            return
        ext = os.path.splitext(path)[1].lower()
        if ext in (".xlsx", ".xls"):
            self._load_excel(path)
        elif ext == ".pdf":
            self._load_pdf(path)
        elif ext == ".docx":
            self._load_word(path)
        elif ext == ".doc":
            messagebox.showerror("Unsupported",
                "Old .doc files are not supported.\n"
                "Please save as .docx and try again.")
        else:
            self._load_csv(path)

    def _load_sample(self):
        p = os.path.join("data", "tz_bank_performance.csv")
        if os.path.exists(p):
            self._load_csv(p)
        else:
            messagebox.showerror("Not Found",
                "Sample file not found.\nExpected: data/tz_bank_performance.csv")

    def _prepare_loaded_frame(self, df, path):
        df.columns = df.columns.str.strip().str.lower()
        missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
        if missing:
            messagebox.showerror("Invalid File",
                f"Missing columns:\n{', '.join(missing)}\n\n"
                f"Found columns:\n{', '.join(df.columns.tolist())}")
            return None

        df, clean_issues = clean_data(df, report=True)
        df = calculate_ratios(df)
        self._last_clean_issues = clean_issues
        self.raw_df = df
        self.df     = None

        t = THEMES[self._current_theme]
        self.analyze_btn.config(text="  Analyze Data", bg=t["accent"],
                                fg=t["btn_fg"], state="normal",
                                activebackground=t["accent2"])
        self.file_label.config(
            text=f"✔  {os.path.basename(path)}  —  "
                 f"{len(df)} rows, {df['bank_name'].nunique()} banks",
            fg=t["pass_c"])
        self._fill_preview(df)
        self.status_var.set(
            f"File loaded\n{df['bank_name'].nunique()} banks\n"
            f"Years: {sorted(df['year'].unique().tolist())}")
        return df

    def _load_csv(self, path):
        try:
            df = pd.read_csv(path)
            df = self._prepare_loaded_frame(df, path)
            if df is not None:
                self._show_load_report(df, path)
        except Exception as e:
            messagebox.showerror("Error Loading File", str(e))

    def _load_excel(self, path):
        try:
            df = pd.read_excel(path)
            df = self._prepare_loaded_frame(df, path)
            if df is not None:
                self._show_load_report(df, path)
        except Exception as e:
            messagebox.showerror("Error Loading File", str(e))

    def _load_pdf(self, path):
        try:
            df = read_pdf_table(path)
        except RuntimeError as e:
            messagebox.showerror("Missing Dependency", str(e)); return
        except ValueError as e:
            messagebox.showerror("No Table Found", str(e)); return
        except Exception as e:
            messagebox.showerror("Error Loading PDF", str(e)); return
        df = self._prepare_loaded_frame(df, path)
        if df is not None:
            self._show_load_report(df, path)

    def _load_word(self, path):
        try:
            df = read_word_table(path)
        except RuntimeError as e:
            messagebox.showerror("Missing Dependency", str(e)); return
        except ValueError as e:
            messagebox.showerror("No Table Found", str(e)); return
        except Exception as e:
            messagebox.showerror("Error Loading Word Document", str(e)); return
        df = self._prepare_loaded_frame(df, path)
        if df is not None:
            self._show_load_report(df, path)

    def _show_load_report(self, df, path):
        clean_issues = getattr(self, "_last_clean_issues", [])
        has_warnings = any("[WARNING]" in l for l in clean_issues)
        has_fixes    = any("[FIXED]"   in l for l in clean_issues)
        if has_fixes or has_warnings:
            report_text = (
                f"File loaded: {os.path.basename(path)}\n"
                f"Rows: {len(df)}  |  Banks: {df['bank_name'].nunique()}\n"
                f"\n--- DATA CLEANING REPORT ---\n"
                + "\n".join(clean_issues)
                + "\n\nRatios calculated automatically from the uploaded data."
            )
            if has_warnings:
                messagebox.showwarning("Data Cleaned — Action Needed", report_text)
            else:
                messagebox.showinfo("Data Cleaned Successfully", report_text)

    def _fill_preview(self, df):
        for row in self.preview_tree.get_children():
            self.preview_tree.delete(row)
        for _, r in df.iterrows():
            self.preview_tree.insert("", "end", values=(
                r["bank_name"], int(r["year"]),
                f"{r['total_assets_bn_tzs']:,.1f}",
                f"{r['net_profit_bn_tzs']:,.1f}",
                f"{r['equity_bn_tzs']:,.1f}",
                f"{r['capital_bn_tzs']:,.1f}",
                f"{r['risk_weighted_assets_bn_tzs']:,.1f}",
                f"{r['npl_bn_tzs']:,.1f}",
                f"{r['total_loans_bn_tzs']:,.1f}",
                f"{r['liquid_assets_bn_tzs']:,.1f}",
                f"{r['short_term_liabilities_bn_tzs']:,.1f}",
            ))

    def _run_analysis(self):
        try:
            cleaned = clean_data(self.raw_df.copy())
            cleaned = calculate_ratios(cleaned)
            self.df = check_compliance(cleaned)
            t = THEMES[self._current_theme]
            self.analyze_btn.config(text="✔  Analysis Complete",
                                    bg=t["pass_c"], fg="#FFFFFF")
            n_fail = len(self.df[self.df["failed_count"] > 0]["bank_name"].unique())
            self.status_var.set(
                f"Analysis done\n{self.df['bank_name'].nunique()} banks\n"
                f"{n_fail} with violations")
            messagebox.showinfo("Done",
                "Analysis complete!\nGo to Analysis, Dashboard, or PDF Reports.")
        except Exception as e:
            messagebox.showerror("Analysis Error", str(e))

    # ── PAGE: ANALYSIS ─────────────────────────────────────────

    def _build_analysis_page(self):
        t = THEMES[self._current_theme]
        page = tk.Frame(self.container, bg=t["bg"])
        self.pages["analysis"] = page

        self.summary_row = tk.Frame(page, bg=t["bg"])
        self.summary_row.pack(fill="x", pady=(0, 14))

        filter_card = tk.Frame(page, bg=t["card"])
        filter_card.pack(fill="x", pady=(0, 10))

        tk.Label(filter_card, text="Year:", font=FONT_BOLD,
                 bg=t["card"], fg=t["muted"]).pack(side="left", padx=(16, 6), pady=12)
        self.year_var = tk.StringVar(value="All")
        self.year_combo = ttk.Combobox(filter_card, textvariable=self.year_var,
                                       width=10, state="readonly",
                                       style="App.TCombobox")
        self.year_combo.pack(side="left", pady=12)
        self.year_combo.bind("<<ComboboxSelected>>", lambda e: self._populate_analysis())

        tk.Label(filter_card, text="Status:", font=FONT_BOLD,
                 bg=t["card"], fg=t["muted"]).pack(side="left", padx=(20, 6))
        self.status_filter = tk.StringVar(value="All")
        ttk.Combobox(filter_card, textvariable=self.status_filter,
                     values=["All", "Excellent", "Very Good", "Good", "Bad", "Very Bad"],
                     width=11, state="readonly",
                     style="App.TCombobox").pack(side="left", pady=12)
        self.status_filter.trace("w", lambda *a: self._populate_analysis())

        legend_card = tk.Frame(page, bg=t["card"])
        legend_card.pack(fill="x", pady=(0, 6))
        tk.Label(legend_card, text="Cell colours:",
                 font=FONT_SMALL, bg=t["card"], fg=t["muted"]).pack(
                 side="left", padx=(16, 8))
        tk.Label(legend_card, text="  Blue = ratio met  ",
                 font=FONT_SMALL, bg=t["pass_c"], fg="#FFFFFF").pack(
                 side="left", padx=2, pady=4)
        tk.Label(legend_card, text="  Red = ratio failed  ",
                 font=FONT_SMALL, bg=t["fail_c"], fg="#FFFFFF").pack(
                 side="left", padx=2, pady=4)
        for tier_key, tier_label in [
            ("tier_excellent", "Excellent"), ("tier_verygood", "Very Good"),
            ("tier_good", "Good"), ("tier_bad", "Bad"), ("tier_verybad", "Very Bad"),
        ]:
            tk.Label(legend_card, text=f"  {tier_label}  ",
                     font=FONT_SMALL, bg=t[tier_key], fg="#FFFFFF").pack(
                     side="left", padx=2, pady=4)

        table_card = tk.Frame(page, bg=t["card"])
        table_card.pack(fill="both", expand=True)
        tk.Label(table_card, text="Compliance Results",
                 font=FONT_BOLD, bg=t["card"], fg=t["accent"]).pack(
                 anchor="w", padx=16, pady=(14, 6))
        tf = tk.Frame(table_card, bg=t["card"])
        tf.pack(fill="both", expand=True, padx=16, pady=(0, 16))
        self.analysis_table_frame = tf

    def _populate_analysis(self):
        if self.df is None:
            return
        t  = THEMES[self._current_theme]
        df = self.df.copy()

        years = ["All"] + sorted(df["year"].unique().tolist())
        self.year_combo["values"] = years

        if self.year_var.get() != "All":
            df = df[df["year"] == int(self.year_var.get())]
        sf = self.status_filter.get()
        if sf != "All":
            df = df[df["performance"] == sf]

        for w in self.summary_row.winfo_children():
            w.destroy()

        yr = (self.df[self.df["year"] == self.df["year"].max()]
              if self.year_var.get() == "All"
              else self.df[self.df["year"] == int(self.year_var.get())])

        total   = yr["bank_name"].nunique()
        excell  = int((yr["performance"] == "Excellent").sum())
        avg_car = yr["capital_adequacy_pct"].mean()
        n_fail  = int((yr["failed_count"] > 0).sum())

        for label, val, color in [
            ("Banks Monitored", str(total),        t["text"]),
            ("Excellent",       str(excell),       t["tier_excellent"]),
            ("With Violations", str(n_fail),       t["tier_bad"]),
            ("Avg CAR",         f"{avg_car:.1f}%", t["accent"]),
        ]:
            card = tk.Frame(self.summary_row, bg=t["card"], padx=22, pady=14)
            card.pack(side="left", fill="y", padx=(0, 12))
            tk.Frame(card, bg=color, width=4, height=44).pack(side="left", padx=(0, 12))
            inner = tk.Frame(card, bg=t["card"])
            inner.pack(side="left")
            tk.Label(inner, text=label, font=FONT_SMALL,
                     bg=t["card"], fg=t["muted"]).pack(anchor="w")
            tk.Label(inner, text=val, font=("Helvetica", 22, "bold"),
                     bg=t["card"], fg=color).pack(anchor="w")

        for w in self.analysis_table_frame.winfo_children():
            w.destroy()

        col_headers = ["Bank", "Year", "CAR%", "NPL%", "ROA%", "Liq%", "ROE%",
                       "Performance", "Failed Ratios"]
        ratio_short = {
            "capital_adequacy_pct": "CAR", "npl_ratio_pct": "NPL",
            "roa_pct": "ROA", "liquidity_ratio_pct": "Liquidity", "roe_pct": "ROE",
        }
        tier_colour_key = {
            "Excellent": "tier_excellent", "Very Good": "tier_verygood",
            "Good": "tier_good", "Bad": "tier_bad", "Very Bad": "tier_verybad",
        }

        canvas  = tk.Canvas(self.analysis_table_frame,
                            bg=t["card"], highlightthickness=0)
        scrolly = ttk.Scrollbar(self.analysis_table_frame,
                                orient="vertical", command=canvas.yview)
        scrollx = ttk.Scrollbar(self.analysis_table_frame,
                                orient="horizontal", command=canvas.xview)
        inner_frame = tk.Frame(canvas, bg=t["card"])
        inner_frame.bind("<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.create_window((0, 0), window=inner_frame, anchor="nw")
        canvas.configure(yscrollcommand=scrolly.set, xscrollcommand=scrollx.set)
        scrolly.pack(side="right", fill="y")
        scrollx.pack(side="bottom", fill="x")
        canvas.pack(side="left", fill="both", expand=True)

        col_widths = [120, 55, 60, 60, 60, 60, 60, 100, 180]
        for c, (hdr, w) in enumerate(zip(col_headers, col_widths)):
            tk.Label(inner_frame, text=hdr, font=FONT_BOLD,
                     bg=t["card2"], fg=t["accent"],
                     width=w // 8, anchor="center",
                     relief="flat", padx=4, pady=6).grid(
                     row=0, column=c, padx=1, pady=1, sticky="ew")

        ratio_display_order = [
            "capital_adequacy_pct", "npl_ratio_pct", "roa_pct",
            "liquidity_ratio_pct", "roe_pct",
        ]
        for row_idx, (_, r) in enumerate(df.iterrows(), start=1):
            row_bg = t["card"] if row_idx % 2 == 0 else t["card2"]

            tk.Label(inner_frame, text=r["bank_name"],
                     font=FONT_SMALL, bg=row_bg, fg=t["text"],
                     anchor="w", padx=6, pady=5).grid(
                     row=row_idx, column=0, padx=1, pady=1, sticky="ew")
            tk.Label(inner_frame, text=str(int(r["year"])),
                     font=FONT_SMALL, bg=row_bg, fg=t["text"],
                     anchor="center", pady=5).grid(
                     row=row_idx, column=1, padx=1, pady=1, sticky="ew")

            for col_offset, ratio in enumerate(ratio_display_order):
                val    = r[ratio]
                passed = r[f"{ratio}_pass"]
                cell_bg = t["pass_c"] if passed else t["fail_c"]
                tk.Label(inner_frame, text=f"{val:.1f}",
                         font=FONT_SMALL, bg=cell_bg, fg="#FFFFFF",
                         anchor="center", pady=5).grid(
                         row=row_idx, column=2 + col_offset,
                         padx=1, pady=1, sticky="ew")

            tier     = r["performance"]
            tier_bg  = t[tier_colour_key.get(tier, "tier_bad")]
            tk.Label(inner_frame, text=tier,
                     font=FONT_BOLD, bg=tier_bg, fg="#FFFFFF",
                     anchor="center", pady=5).grid(
                     row=row_idx, column=7, padx=1, pady=1, sticky="ew")

            if r["failed_count"] == 0:
                failed_str = "All ratios met"
                failed_fg  = t["tier_excellent"]
            else:
                failed     = [s for rat, s in ratio_short.items() if not r[f"{rat}_pass"]]
                failed_str = ", ".join(failed)
                failed_fg  = t["fail_c"]
            tk.Label(inner_frame, text=failed_str,
                     font=FONT_SMALL, bg=row_bg, fg=failed_fg,
                     anchor="w", padx=6, pady=5).grid(
                     row=row_idx, column=8, padx=1, pady=1, sticky="ew")

    # ── PAGE: DASHBOARD ────────────────────────────────────────

    def _build_dashboard_page(self):
        t = THEMES[self._current_theme]
        page = tk.Frame(self.container, bg=t["bg"])
        self.pages["dashboard"] = page

        ctrl = tk.Frame(page, bg=t["card"])
        ctrl.pack(fill="x", pady=(0, 8))

        tk.Label(ctrl, text="Year:", font=FONT_BOLD,
                 bg=t["card"], fg=t["muted"]).pack(side="left", padx=(16, 6), pady=12)
        self.dash_year_var = tk.StringVar(value="Latest")
        self.dash_year_combo = ttk.Combobox(ctrl, textvariable=self.dash_year_var,
                                             width=10, state="readonly",
                                             style="App.TCombobox")
        self.dash_year_combo.pack(side="left", pady=12, padx=(0, 18))
        self.dash_year_combo.bind("<<ComboboxSelected>>",
                                  lambda e: self._force_redraw_dashboard())

        tk.Label(ctrl, text="View:", font=FONT_BOLD,
                 bg=t["card"], fg=t["muted"]).pack(side="left", padx=(0, 6))
        self.dash_mode_var = tk.StringVar(value="Bar Chart")
        ttk.Combobox(ctrl, textvariable=self.dash_mode_var,
                     values=["Bar Chart", "Trend Lines"],
                     width=13, state="readonly",
                     style="App.TCombobox").pack(side="left", pady=12, padx=(0, 18))
        self.dash_mode_var.trace("w", lambda *a: self._force_redraw_dashboard())

        tk.Button(ctrl, text="  Save PNG", font=FONT_LABEL,
                  bg=t["card2"], fg=t["text"], padx=12, pady=7, bd=0,
                  cursor="hand2", activebackground=t["border"],
                  command=self._save_dashboard).pack(side="right", padx=14)

        self.dash_summary = tk.Frame(page, bg=t["bg"])
        self.dash_summary.pack(fill="x", pady=(0, 4))

        self.chart_frame = tk.Frame(page, bg=t["bg"])
        self.chart_frame.pack(fill="both", expand=True)

    def _force_redraw_dashboard(self):
        if self._current_fig is not None:
            plt.close(self._current_fig)
            self._current_fig = None
        for w in self.chart_frame.winfo_children():
            w.destroy()
        self._draw_dashboard()

    def _draw_dashboard(self):
        if self.df is None:
            return
        t = THEMES[self._current_theme]

        years = ["Latest"] + sorted(self.df["year"].unique().tolist(), reverse=True)
        self.dash_year_combo["values"] = years
        sel         = self.dash_year_var.get()
        chosen_year = self.df["year"].max() if sel == "Latest" else int(sel)

        for w in self.chart_frame.winfo_children():
            w.destroy()
        for w in self.dash_summary.winfo_children():
            w.destroy()

        tier_symbols    = {"Excellent": "★", "Very Good": "✔", "Good": "~",
                           "Bad": "!", "Very Bad": "✘"}
        tier_colour_key = {"Excellent": "tier_excellent", "Very Good": "tier_verygood",
                           "Good": "tier_good", "Bad": "tier_bad", "Very Bad": "tier_verybad"}

        for _, r in self.df[self.df["year"] == chosen_year].iterrows():
            tier   = r["performance"]
            color  = t[tier_colour_key.get(tier, "tier_bad")]
            symbol = tier_symbols.get(tier, "?")
            short  = r["bank_name"].split()[0]
            tk.Label(self.dash_summary,
                     text=f"  {short} {symbol}  ",
                     font=("Helvetica", 9, "bold"),
                     bg=color, fg="#FFFFFF",
                     padx=4, pady=4).pack(side="left", padx=3, pady=4)

        if self.dash_mode_var.get() == "Bar Chart":
            self._draw_bar_chart(chosen_year, t)
        else:
            self._draw_trend_lines(t)

    def _draw_bar_chart(self, chosen_year, t):
        df    = self.df[self.df["year"] == chosen_year].sort_values(
            "capital_adequacy_pct", ascending=False)
        short  = [n.split()[0] for n in df["bank_name"]]
        ratios = list(BOT_THRESHOLDS.keys())

        plt.rcParams.update({
            "figure.facecolor": t["chart_bg"], "axes.facecolor": t["chart_bg"],
            "axes.edgecolor": t["border"], "axes.labelcolor": t["muted"],
            "xtick.color": t["muted"], "ytick.color": t["muted"],
            "text.color": t["text"], "grid.color": t["chart_gr"],
        })

        fig, axes = plt.subplots(2, 3, figsize=(13, 7))
        fig.patch.set_facecolor(t["chart_bg"])
        fig.suptitle(f"Tanzania Banks — Performance Dashboard  ·  {chosen_year}",
                     fontsize=13, fontweight="bold", color=t["text"], y=0.99)

        for i, ratio in enumerate(ratios):
            ax   = axes.flatten()[i]
            vals = df[ratio].tolist()
            colors = [t["pass_c"] if r else t["fail_c"]
                      for r in df[f"{ratio}_pass"].tolist()]
            bars = ax.bar(short, vals, color=colors,
                          edgecolor=t["chart_bg"], linewidth=0.8, width=0.6)
            info = BOT_THRESHOLDS[ratio]
            tval = info["min"] if info["min"] else info["max"]
            tlbl = f"Min {info['min']}%" if info["min"] else f"Max {info['max']}%"
            ax.axhline(tval, color=t["accent"], linestyle="--",
                       linewidth=1.5, label=tlbl, alpha=0.9)
            for bar, v in zip(bars, vals):
                ax.text(bar.get_x() + bar.get_width() / 2,
                        bar.get_height() + 0.08, f"{v:.1f}",
                        ha="center", va="bottom", fontsize=7,
                        fontweight="bold", color=t["text"])
            ax.set_title(info["label"], fontsize=9, fontweight="bold",
                         color=t["accent"], pad=6)
            ax.set_facecolor(t["chart_bg"])
            ax.set_ylim(0, max(vals) * 1.28)
            ax.tick_params(axis="x", rotation=30, labelsize=7)
            ax.tick_params(axis="y", labelsize=7)
            ax.legend(fontsize=7, framealpha=0, labelcolor=t["muted"])
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color(t["border"])
            ax.spines["bottom"].set_color(t["border"])
            ax.yaxis.grid(True, color=t["chart_gr"], linewidth=0.5)
            ax.set_axisbelow(True)

        axes.flatten()[5].set_visible(False)
        p = mpatches.Patch(color=t["pass_c"], label="Ratio met BOT threshold")
        f = mpatches.Patch(color=t["fail_c"], label="Ratio failed BOT threshold")
        fig.legend(handles=[p, f], loc="lower right", ncol=2,
                   fontsize=9, bbox_to_anchor=(0.98, 0.02),
                   framealpha=0, labelcolor=t["text"])
        plt.tight_layout(rect=[0, 0.04, 1, 0.97])
        self._current_fig = fig
        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    def _draw_trend_lines(self, t):
        ratios = list(BOT_THRESHOLDS.keys())
        years  = sorted(self.df["year"].unique())
        banks  = list(self.df["bank_name"].unique())
        bank_colors = {b: TREND_PALETTE[i % len(TREND_PALETTE)]
                       for i, b in enumerate(banks)}

        plt.rcParams.update({
            "figure.facecolor": t["chart_bg"], "axes.facecolor": t["chart_bg"],
            "axes.edgecolor": t["border"], "axes.labelcolor": t["muted"],
            "xtick.color": t["muted"], "ytick.color": t["muted"],
            "text.color": t["text"], "grid.color": t["chart_gr"],
        })

        fig, axes = plt.subplots(2, 3, figsize=(13, 7))
        fig.patch.set_facecolor(t["chart_bg"])
        fig.suptitle("Tanzania Banks — Performance Trends  (All Years)",
                     fontsize=13, fontweight="bold", color=t["text"], y=0.99)
        fig.text(0.5, 0.955,
                 "Note: Trend view shows all years. Use Bar Chart to filter by year.",
                 ha="center", fontsize=8, color=t["muted"])

        for i, ratio in enumerate(ratios):
            ax   = axes.flatten()[i]
            info = BOT_THRESHOLDS[ratio]
            for bank in banks:
                bdf   = self.df[self.df["bank_name"] == bank].sort_values("year")
                color = bank_colors[bank]
                ax.plot(bdf["year"], bdf[ratio],
                        marker="o", linewidth=2.2, markersize=6,
                        color=color, label=bank.split()[0],
                        markerfacecolor=color,
                        markeredgecolor=t["chart_bg"],
                        markeredgewidth=1.2)
            tval = info["min"] if info["min"] else info["max"]
            tlbl = f"BOT Min {info['min']}%" if info["min"] else f"BOT Max {info['max']}%"
            ax.axhline(tval, color=t["accent"], linestyle="--",
                       linewidth=1.8, alpha=0.9, zorder=0)
            ax.text(years[0], tval + 0.2, tlbl,
                    fontsize=6.5, color=t["accent"], alpha=0.85)
            ax.set_title(info["label"], fontsize=9, fontweight="bold",
                         color=t["accent"], pad=6)
            ax.set_facecolor(t["chart_bg"])
            ax.set_xticks(years)
            ax.tick_params(axis="x", labelsize=7)
            ax.tick_params(axis="y", labelsize=7)
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color(t["border"])
            ax.spines["bottom"].set_color(t["border"])
            ax.yaxis.grid(True, color=t["chart_gr"], linewidth=0.5)
            ax.set_axisbelow(True)

        axes.flatten()[5].set_visible(False)
        handles = [mpatches.Patch(color=bank_colors[b], label=b.split()[0])
                   for b in banks]
        fig.legend(handles=handles, loc="lower right", ncol=4,
                   fontsize=8, bbox_to_anchor=(0.98, 0.01),
                   framealpha=0, labelcolor=t["text"])
        plt.tight_layout(rect=[0, 0.06, 1, 0.97])
        self._current_fig = fig
        canvas = FigureCanvasTkAgg(fig, master=self.chart_frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True)

    def _save_dashboard(self):
        if self._current_fig is None:
            return
        t    = THEMES[self._current_theme]
        mode = self.dash_mode_var.get().replace(" ", "_").lower()
        year = self.dash_year_var.get()
        path = os.path.join(self.output_folder, f"dashboard_{mode}_{year}.png")
        self._current_fig.savefig(path, dpi=150, bbox_inches="tight",
                                  facecolor=t["chart_bg"])
        messagebox.showinfo("Saved", f"Dashboard saved:\n{path}")

    # ── PAGE: PDF REPORTS ──────────────────────────────────────

    def _build_reports_page(self):
        t = THEMES[self._current_theme]
        page = tk.Frame(self.container, bg=t["bg"])
        self.pages["reports"] = page

        top = tk.Frame(page, bg=t["card"])
        top.pack(fill="x", pady=(0, 14))
        tk.Label(top, text="Choose a year and bank, then generate the PDF scorecard.",
                 font=FONT_SMALL, bg=t["card"], fg=t["muted"]).pack(
                 anchor="w", padx=16, pady=(14, 6))

        ctrl = tk.Frame(top, bg=t["card"])
        ctrl.pack(anchor="w", padx=16, pady=(0, 14))

        tk.Label(ctrl, text="Year:", font=FONT_BOLD,
                 bg=t["card"], fg=t["muted"]).pack(side="left", padx=(0, 6))
        self.pdf_year_var = tk.StringVar(value="All Years")
        self.pdf_year_combo = ttk.Combobox(ctrl, textvariable=self.pdf_year_var,
                                            width=12, state="readonly",
                                            style="App.TCombobox")
        self.pdf_year_combo.pack(side="left", padx=(0, 18))

        tk.Button(ctrl, text="  Generate All PDFs",
                  font=FONT_BOLD, bg=t["accent"], fg=t["btn_fg"],
                  padx=14, pady=9, bd=0, cursor="hand2",
                  activebackground=t["accent2"],
                  command=self._generate_all_pdfs).pack(side="left", padx=(0, 10))

        tk.Button(ctrl, text="  Open Downloads Folder",
                  font=FONT_LABEL, bg=t["card2"], fg=t["text"],
                  padx=14, pady=9, bd=0, cursor="hand2",
                  activebackground=t["border"],
                  command=self._open_folder).pack(side="left")

        self.reports_progress = tk.Label(top, text="", font=FONT_SMALL,
                                         bg=t["card"], fg=t["accent"])
        self.reports_progress.pack(anchor="w", padx=16, pady=(0, 10))

        list_card = tk.Frame(page, bg=t["card"])
        list_card.pack(fill="both", expand=True)
        tk.Label(list_card, text="Banks",
                 font=FONT_BOLD, bg=t["card"], fg=t["accent"]).pack(
                 anchor="w", padx=16, pady=(14, 4))

        self.bank_tree = self._make_tree(list_card,
            ["Bank", "Year", "Performance", "CAR%", "NPL%", "ROA%", "PDF"],
            row_tags=True)
        self.bank_tree.pack(fill="both", expand=True, padx=16, pady=(0, 8))

        tk.Button(list_card, text="  Generate PDF for Selected Row",
                  font=FONT_LABEL, bg=t["card2"], fg=t["text"],
                  padx=14, pady=9, bd=0, cursor="hand2",
                  activebackground=t["border"],
                  command=self._generate_selected_pdf).pack(
                  anchor="w", padx=16, pady=(0, 14))

    def _populate_reports(self):
        if self.df is None:
            return
        t = THEMES[self._current_theme]

        years = ["All Years"] + sorted(self.df["year"].unique().tolist())
        self.pdf_year_combo["values"] = years
        if self.pdf_year_var.get() not in years:
            self.pdf_year_var.set("All Years")

        for row in self.bank_tree.get_children():
            self.bank_tree.delete(row)

        sel_year = self.pdf_year_var.get()

        # ── FIX 2: show ALL rows when "All Years" selected ───────
        display_df = (self.df.copy()
                      if sel_year == "All Years"
                      else self.df[self.df["year"] == int(sel_year)].copy())
        display_df = display_df.sort_values(["bank_name", "year"])

        tier_tag_map = {
            "Excellent": "excellent", "Very Good": "verygood",
            "Good": "good", "Bad": "bad", "Very Bad": "verybad",
        }

        for _, r in display_df.iterrows():
            tier = r["performance"]
            tag  = tier_tag_map.get(tier, "bad")
            safe = r["bank_name"].replace(" ", "_").replace("/", "-")
            ytag = f"_{int(r['year'])}" if sel_year != "All Years" else "_all_years"
            exists = os.path.exists(
                os.path.join(self.output_folder, f"{safe}_scorecard{ytag}.pdf"))
            self.bank_tree.insert("", "end", tags=(tag,), values=(
                r["bank_name"],
                int(r["year"]),
                r["performance"],
                f"{r['capital_adequacy_pct']:.1f}%",
                f"{r['npl_ratio_pct']:.1f}%",
                f"{r['roa_pct']:.1f}%",
                "✔ Ready" if exists else "Not yet",
            ))

        self.bank_tree.tag_configure("excellent", foreground=t["tier_excellent"])
        self.bank_tree.tag_configure("verygood",  foreground=t["tier_verygood"])
        self.bank_tree.tag_configure("good",      foreground=t["tier_good"])
        self.bank_tree.tag_configure("bad",        foreground=t["tier_bad"])
        self.bank_tree.tag_configure("verybad",   foreground=t["tier_verybad"])
        self.pdf_year_combo.bind("<<ComboboxSelected>>",
                                 lambda e: self._populate_reports())

    def _generate_all_pdfs(self):
        if not self._ensure_analyzed():
            return
        sel_year = self.pdf_year_var.get()
        year_arg = None if sel_year == "All Years" else int(sel_year)

        def task():
            try:
                banks = self.df["bank_name"].unique()
                for i, bank in enumerate(banks, 1):
                    self.reports_progress.config(
                        text=f"Generating {i}/{len(banks)}: {bank}...")
                    generate_pdf_scorecard(
                        bank,
                        self.df[self.df["bank_name"] == bank],
                        self.output_folder,
                        year=year_arg)
                lbl = sel_year if sel_year != "All Years" else "all years"
                self.reports_progress.config(
                    text=f"✔  All {len(banks)} PDFs saved ({lbl})  →  "
                         f"'{self.output_folder}/'")
                self.after(0, self._populate_reports)
            except Exception as e:
                self.after(0, lambda: messagebox.showerror("PDF Error", str(e)))

        threading.Thread(target=task, daemon=True).start()

    def _generate_selected_pdf(self):
        if not self._ensure_analyzed():
            return
        sel = self.bank_tree.selection()
        if not sel:
            messagebox.showwarning("Select a Row", "Click on a bank row first.")
            return
        values    = self.bank_tree.item(sel[0])["values"]
        bank_name = str(values[0])
        row_year  = int(values[1])
        sel_year  = self.pdf_year_var.get()

        if sel_year == "All Years":
            bank_df  = self.df[self.df["bank_name"] == bank_name]
            year_arg = None
        else:
            bank_df  = self.df[(self.df["bank_name"] == bank_name) &
                               (self.df["year"] == row_year)]
            year_arg = row_year

        try:
            path = generate_pdf_scorecard(bank_name, bank_df,
                                          self.output_folder, year=year_arg)
            messagebox.showinfo("PDF Generated", f"Saved to:\n{path}")
            self._populate_reports()
        except Exception as e:
            messagebox.showerror("PDF Error", str(e))

    def _open_folder(self):
        import subprocess, sys
        folder = os.path.abspath(self.output_folder)
        if sys.platform == "win32":
            os.startfile(folder)
        elif sys.platform == "darwin":
            subprocess.Popen(["open", folder])
        else:
            subprocess.Popen(["xdg-open", folder])

    # ── HELPER: styled Treeview ────────────────────────────────

    def _make_tree(self, parent, columns, row_tags=False):
        t     = THEMES[self._current_theme]
        frame = tk.Frame(parent, bg=t["card"])
        frame.pack(fill="both", expand=True)
        vsb  = ttk.Scrollbar(frame, orient="vertical")
        hsb  = ttk.Scrollbar(frame, orient="horizontal")
        tree = ttk.Treeview(frame, columns=columns, show="headings",
                            style="App.Treeview",
                            yscrollcommand=vsb.set,
                            xscrollcommand=hsb.set)
        vsb.config(command=tree.yview)
        hsb.config(command=tree.xview)
        for col in columns:
            tree.heading(col, text=col)
            tree.column(col, width=110, anchor="center", minwidth=80)
        vsb.pack(side="right", fill="y")
        hsb.pack(side="bottom", fill="x")
        tree.pack(fill="both", expand=True)
        return tree


# ============================================================
# ENTRY POINT
# ============================================================

if __name__ == "__main__":
    app = BankProfilingApp()
    app.mainloop()