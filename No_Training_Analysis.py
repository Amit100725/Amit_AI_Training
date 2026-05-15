"""
╔══════════════════════════════════════════════════════════════════╗
║   Training Exposure Analysis Tool  —  IndianOil L&D             ║
║   Amit Raj · Manager (L&D) · Refineries HQ, Noida              ║
╠══════════════════════════════════════════════════════════════════╣
║  Converts Streamlit → customtkinter desktop app                 ║
║  Features:                                                       ║
║    • Tab 1 — Process YHR93 + YHR65 → No-Training Report        ║
║    • Tab 2 — Summary Dashboard (KPIs + charts in-app)           ║
║    • Tab 3 — Copilot Analysis (auto-prompt + launch)            ║
║    • Tab 4 — Activity Log                                        ║
║                                                                  ║
║  Install: pip install customtkinter pandas openpyxl pywin32     ║
║           pip install matplotlib pillow                         ║
╚══════════════════════════════════════════════════════════════════╝
"""

import os, re, csv, struct, subprocess, threading, webbrowser
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime, date
from pathlib import Path

import customtkinter as ctk
import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import (PatternFill, Font, Alignment, Border, Side)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList

try:
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
    MPL_OK = True
except ImportError:
    MPL_OK = False

try:
    import win32clipboard
    CLIP_OK = True
except ImportError:
    CLIP_OK = False

# ══════════════════════════════════════════════════════════════════
# CONFIG
# ══════════════════════════════════════════════════════════════════
OUTPUT_FOLDER = Path(r"D:\Amit Python\No_Training_last_5_years")
OUTPUT_FOLDER.mkdir(parents=True, exist_ok=True)
LOG_FILE = OUTPUT_FOLDER / "process_log.csv"

COPILOT_URL = "https://m365.cloud.microsoft/chat/"
EDGE_EXE    = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

FINAL_COLUMNS = [
    "Sl. No.", "Employee No.", "Title", "First Name", "Last Name", "Gender",
    "Date of Joining Corporation", "Company Code", "Company Code Description",
    "Personnel Area", "Personnel Sub Area", "Employee Group", "Subgroup Code",
    "Officer/Staff", "Grade considered", "Designation(short text)",
    "Birth Date", "Age", "Age Group", "Emp Contrl Off"
]

# ── Colour palette ────────────────────────────────────────────────
C = dict(
    bg="#121417", card="#1c232b", entry_border="#2e3b4e",
    blue="#0078D4", blue2="#2E5090", green="#27ae60",
    purple="#5a4fcf", orange="#E87722", red="#C0392B",
    text="#d1d8e0", muted="#8a95a5", accent="#00A8FF",
    navy="#1B2A6B", teal="#0D9488"
)

# ══════════════════════════════════════════════════════════════════
# CORE BUSINESS LOGIC
# ══════════════════════════════════════════════════════════════════

def clean_id(val):
    try:
        if pd.isna(val): return ""
        s = str(val).strip()
        if s.lower() in ["nan","none",""]: return ""
        if "." in s: s = s.split(".")[0]
        return s.lstrip("0")
    except: return ""

def extract_duration_from_yhr65(filename):
    match = re.search(r"\((\d{6}_to_\d{6})\)", filename)
    return match.group(1) if match else datetime.now().strftime("%d%m%y")

def calculate_age(dob):
    if pd.isna(dob): return ""
    today = date.today()
    return today.year - dob.year - ((today.month, today.day) < (dob.month, dob.day))

def age_group(age):
    if age == "" or pd.isna(age): return ""
    age = int(age)
    if age < 30:   return "<30"
    elif age < 40: return "30-39"
    elif age < 50: return "40-49"
    elif age < 60: return "50-59"
    else:          return "60+"

def grade_mapper(code):
    if pd.isna(code): return ""
    code = str(code).strip()
    if code.startswith("H"): return "Staff"
    elif code in ["A0","AA","A1","AB","AC","AD","AE","AF","OA","OB","OC","OD","OE","OF"]:
        return "A0-F"
    elif code in ["AG","AH"]: return "G-H"
    elif code == "AI":        return "ED"
    elif code == "AJ":        return "Director"
    return ""

def get_trained_ids(df):
    col_map = {str(c).strip().lower(): c for c in df.columns}
    if "emp no" in col_map:
        raw = df[col_map["emp no"]].astype(str).apply(clean_id)
        return set(raw[raw != ""])
    return set()

def init_log():
    if not LOG_FILE.exists():
        pd.DataFrame(columns=[
            "Timestamp","YHR93_File","YHR65_File",
            "Sheets_Used","Total_Strength","Trained",
            "No_Exposure","Officer_No_Exp","Staff_No_Exp","Output_File"
        ]).to_csv(LOG_FILE, index=False)

def update_log(y93, y65, sheets, total, trained, no_exp, off, staff, out):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    row = pd.DataFrame([{
        "Timestamp": ts, "YHR93_File": y93, "YHR65_File": y65,
        "Sheets_Used": "|".join(sheets),
        "Total_Strength": total, "Trained": trained, "No_Exposure": no_exp,
        "Officer_No_Exp": off, "Staff_No_Exp": staff, "Output_File": out
    }])
    row.to_csv(LOG_FILE, mode="a", header=False, index=False)

def open_copilot():
    if os.path.isfile(EDGE_EXE):
        subprocess.Popen([EDGE_EXE, COPILOT_URL])
    else:
        webbrowser.open(COPILOT_URL)

def set_clipboard(text):
    if CLIP_OK:
        try:
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
            win32clipboard.CloseClipboard()
            return
        except: pass
    # fallback
    r = tk.Tk(); r.withdraw()
    r.clipboard_clear(); r.clipboard_append(text); r.update(); r.destroy()

# ── Excel output with styling + charts ───────────────────────────
def save_excel(officer_df, staff_df, duration, summary):
    out_path = OUTPUT_FOLDER / f"No_Training_Report_{duration}.xlsx"
    hdr_fill   = PatternFill("solid", fgColor="1F3864")
    alt_fill   = PatternFill("solid", fgColor="EEF2FA")
    off_fill   = PatternFill("solid", fgColor="FFF3CD")
    stf_fill   = PatternFill("solid", fgColor="D4EDDA")
    hdr_font   = Font(bold=True, color="FFFFFF", size=10)
    ctr        = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin       = Side(style="thin", color="C8D3E8")
    border     = Border(left=thin, right=thin, top=thin, bottom=thin)

    def style_sheet(ws, df, title_color):
        # Freeze + header
        ws.freeze_panes = "A2"
        for ci, col in enumerate(df.columns, 1):
            c = ws.cell(1, ci, col)
            c.fill   = hdr_fill
            c.font   = hdr_font
            c.alignment = ctr
            c.border = border
        for ri, (_, row) in enumerate(df.iterrows(), 2):
            for ci, v in enumerate(row, 1):
                c = ws.cell(ri, ci, v)
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                c.border    = border
                if ri % 2 == 0: c.fill = alt_fill
        # Auto column width
        for ci in range(1, len(df.columns)+1):
            vals = [str(ws.cell(r, ci).value or "") for r in range(1, min(len(df)+2, 30))]
            ws.column_dimensions[get_column_letter(ci)].width = min(max(len(v) for v in vals) + 2, 35)
        ws.row_dimensions[1].height = 30

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        officer_df.to_excel(writer, index=False, sheet_name="Officer - No Exposure")
        staff_df.to_excel(writer, index=False, sheet_name="Staff - No Exposure")

        # Summary sheet
        ws_sum = writer.book.create_sheet("Summary Dashboard", 0)
        ws_sum.sheet_view.showGridLines = False
        ws_sum.column_dimensions["A"].width = 28
        ws_sum.column_dimensions["B"].width = 16
        ws_sum.column_dimensions["C"].width = 28
        ws_sum.column_dimensions["D"].width = 16

        # KPI block
        kpis = [
            ("Total Strength",    summary["total"],   "1F3864", "FFFFFF"),
            ("Trained",           summary["trained"],  "1E8449", "FFFFFF"),
            ("No Exposure",       summary["no_exp"],   "C0392B", "FFFFFF"),
            ("Officer No Exp",    summary["off_no"],   "E87722", "FFFFFF"),
            ("Staff No Exp",      summary["stf_no"],   "5a4fcf", "FFFFFF"),
            ("Coverage %",        f"{summary['pct']:.1f}%", "0078D4", "FFFFFF"),
        ]
        ws_sum.cell(1, 1, "TRAINING EXPOSURE ANALYSIS — SUMMARY").font = Font(bold=True, size=14, color="1F3864")
        ws_sum.cell(2, 1, f"Period: {duration}  |  Generated: {datetime.now().strftime('%d-%m-%Y %H:%M')}").font = Font(size=10, color="666666")
        ws_sum.merge_cells("A1:D1"); ws_sum.merge_cells("A2:D2")

        for r, (label, value, bg, fg) in enumerate(kpis, 4):
            for col in [1, 2]:
                c = ws_sum.cell(r, col)
                c.fill   = PatternFill("solid", fgColor=bg)
                c.font   = Font(bold=True, color=fg, size=11)
                c.border = border
                c.alignment = Alignment(horizontal="center", vertical="center")
            ws_sum.cell(r, 1, label)
            ws_sum.cell(r, 2, value)
            ws_sum.row_dimensions[r].height = 22

        # Age group breakdown on summary
        row = 11
        ws_sum.cell(row, 1, "Age Group Breakdown — No Exposure").font = Font(bold=True, size=11, color="1F3864")
        ws_sum.cell(row+1, 1, "Age Group").fill = hdr_fill; ws_sum.cell(row+1, 1).font = hdr_font; ws_sum.cell(row+1, 1).alignment = ctr
        ws_sum.cell(row+1, 2, "Officer").fill  = hdr_fill; ws_sum.cell(row+1, 2).font = hdr_font; ws_sum.cell(row+1, 2).alignment = ctr
        ws_sum.cell(row+1, 3, "Staff").fill    = hdr_fill; ws_sum.cell(row+1, 3).font = hdr_font; ws_sum.cell(row+1, 3).alignment = ctr
        ws_sum.cell(row+1, 4, "Total").fill    = hdr_fill; ws_sum.cell(row+1, 4).font = hdr_font; ws_sum.cell(row+1, 4).alignment = ctr
        age_groups = ["<30","30-39","40-49","50-59","60+"]
        chart_data = []
        for i, ag in enumerate(age_groups):
            o = summary["age_off"].get(ag, 0)
            s = summary["age_stf"].get(ag, 0)
            ws_sum.cell(row+2+i, 1, ag)
            ws_sum.cell(row+2+i, 2, o)
            ws_sum.cell(row+2+i, 3, s)
            ws_sum.cell(row+2+i, 4, o+s)
            chart_data.append(o+s)

        # Bar chart
        bc = BarChart()
        bc.type = "col"; bc.title = "No-Exposure by Age Group"
        bc.style = 10; bc.height = 12; bc.width = 18
        bc.y_axis.title = "Count"; bc.x_axis.title = "Age Group"
        cats = Reference(ws_sum, min_col=1, min_row=row+2, max_row=row+1+len(age_groups))
        vals = Reference(ws_sum, min_col=4, min_row=row+1, max_row=row+1+len(age_groups))
        bc.add_data(vals, titles_from_data=True)
        bc.set_categories(cats)
        bc.series[0].graphicalProperties.solidFill = "E87722"
        ws_sum.add_chart(bc, "F4")

        # Style data sheets
        wb = writer.book
        style_sheet(wb["Officer - No Exposure"], officer_df, "E87722")
        style_sheet(wb["Staff - No Exposure"],   staff_df,   "1E8449")

    return out_path

# ══════════════════════════════════════════════════════════════════
# COPILOT PROMPT BUILDER
# ══════════════════════════════════════════════════════════════════
def build_copilot_prompt(summary, out_filename, yhr65_filename):
    return f"""I have uploaded an Excel file named "{out_filename}" which contains a No-Training Exposure Analysis for IndianOil Refineries employees.

The file has two sheets:
  • "Officer - No Exposure" — officers who had NO training in period: {yhr65_filename}
  • "Staff - No Exposure"   — staff who had NO training in the same period

Key summary:
  • Total Strength:     {summary['total']:,}
  • Trained:            {summary['trained']:,}
  • No Exposure:        {summary['no_exp']:,}
  • Coverage:           {summary['pct']:.1f}%
  • Officer No Exp:     {summary['off_no']:,}
  • Staff No Exp:       {summary['stf_no']:,}

Please do the following analysis on the uploaded Excel:

Task 1 — Age-wise Analysis:
- Group the "No Exposure" employees by Age Group column (<30, 30-39, 40-49, 50-59, 60+)
- Show Officer vs Staff breakdown per age group in a table
- Identify which age group has the highest exposure gap

Task 2 — Grade-wise Analysis:
- Group by "Grade considered" column (A0-F, G-H, ED, Director, Staff)
- Show count and % for each grade
- Flag grades with disproportionately high no-exposure count

Task 3 — Location Analysis:
- Group by "Personnel Area" column
- Rank locations by no-exposure count (top 10)
- Identify top 3 locations needing urgent attention

Task 4 — Key Insights & Action Points:
- 5-7 bullet points of actionable insights
- Specific recommendations for each identified group
- Suggested priority order for training deployment

Output: Generate a DOWNLOADABLE EXCEL FILE with:
  Sheet 1 — Age-wise Summary (with chart)
  Sheet 2 — Grade-wise Summary (with chart)
  Sheet 3 — Location-wise Summary (top 10)
  Sheet 4 — Key Insights & Recommendations

Do NOT just show tables in chat — generate and share the Excel file."""

# ══════════════════════════════════════════════════════════════════
# CTk HELPERS
# ══════════════════════════════════════════════════════════════════
def mk_card(parent, **kw):
    return ctk.CTkFrame(parent, fg_color=C["card"], corner_radius=10,
                        border_width=1, border_color=C["entry_border"], **kw)

def mk_btn(parent, text, color, hover, cmd, w=None, h=36, **kw):
    kw.setdefault("font", ("Segoe UI", 11, "bold"))
    return ctk.CTkButton(parent, text=text, fg_color=color, hover_color=hover,
                         width=w or 0, height=h, command=cmd, **kw)

def mk_lbl(parent, text, size=11, bold=False, color=None, **kw):
    return ctk.CTkLabel(parent, text=text,
                        font=("Segoe UI", size, "bold" if bold else "normal"),
                        text_color=color or C["text"], **kw)

def mk_entry(parent, var, placeholder="", w=None, **kw):
    return ctk.CTkEntry(parent, textvariable=var, placeholder_text=placeholder,
                        font=("Segoe UI", 11), height=36,
                        width=w or 0, border_color=C["entry_border"], **kw)

# ══════════════════════════════════════════════════════════════════
# TAB 1 — PROCESS
# ══════════════════════════════════════════════════════════════════
class ProcessTab(ctk.CTkFrame):
    def __init__(self, parent, on_result):
        super().__init__(parent, fg_color=C["bg"])
        self._on_result = on_result   # callback(summary, officer_df, staff_df, out_path)
        self._yhr93_path = tk.StringVar()
        self._yhr65_path = tk.StringVar()
        self._sheets = []
        self._sheet_vars = {}
        self._build()

    def _build(self):
        mk_lbl(self, "Training Exposure Analysis — Generate Report",
               size=14, bold=True, color=C["accent"]).pack(anchor="w", padx=16, pady=(16,4))
        mk_lbl(self, "Load YHR93 (master) + YHR65 (training) → identify employees with NO training exposure",
               size=10, color=C["muted"]).pack(anchor="w", padx=16, pady=(0,14))

        # ── File selectors ──────────────────────────────────────
        for label, var, btn_txt, browse_cmd in [
            ("YHR93 Master File (Employee Master)", self._yhr93_path, "Browse YHR93", self._browse_yhr93),
            ("YHR65 Training File",                 self._yhr65_path, "Browse YHR65", self._browse_yhr65),
        ]:
            card = mk_card(self); card.pack(fill="x", padx=16, pady=5)
            mk_lbl(card, label, size=11, bold=True).pack(anchor="w", padx=12, pady=(10,4))
            row = ctk.CTkFrame(card, fg_color="transparent"); row.pack(fill="x", padx=12, pady=(0,10))
            mk_entry(row, var, placeholder="Click Browse or paste path here...").pack(
                side="left", fill="x", expand=True, padx=(0,8))
            mk_btn(row, f"📁  {btn_txt}", C["blue"], "#005A9E", browse_cmd, w=160, h=36).pack(side="left")

        # ── Sheet selector ──────────────────────────────────────
        self.sheet_card = mk_card(self)
        self.sheet_card.pack(fill="x", padx=16, pady=5)
        mk_lbl(self.sheet_card, "YHR65 Sheets to process:", size=11, bold=True).pack(
            anchor="w", padx=12, pady=(10,4))
        self.sheet_frame = ctk.CTkScrollableFrame(
            self.sheet_card, fg_color="transparent", height=80)
        self.sheet_frame.pack(fill="x", padx=12, pady=(0,6))
        mk_lbl(self.sheet_card, "← Load YHR65 file first to see sheets",
               size=10, color=C["muted"]).pack(anchor="w", padx=12, pady=(0,8))

        # ── Process button + progress ───────────────────────────
        action_row = ctk.CTkFrame(self, fg_color="transparent")
        action_row.pack(fill="x", padx=16, pady=12)
        self.btn_process = mk_btn(
            action_row, "🚀  Process & Generate Report",
            C["orange"], "#c87800", self._process,
            h=46, font=("Segoe UI", 13, "bold"))
        self.btn_process.pack(side="left", padx=(0,12))
        self.progress = ctk.CTkProgressBar(action_row, width=280, height=12)
        self.progress.pack(side="left", pady=4)
        self.progress.set(0)

        self.status_lbl = mk_lbl(self, "", size=10, color=C["muted"])
        self.status_lbl.pack(anchor="w", padx=16)

        # ── Result info ─────────────────────────────────────────
        self.result_card = mk_card(self)
        self.result_card.pack(fill="x", padx=16, pady=(8,4))
        self.result_lbl = mk_lbl(self.result_card, "Process files to see results here.",
                                  size=11, color=C["muted"])
        self.result_lbl.pack(padx=12, pady=12)

    def _browse_yhr93(self):
        p = filedialog.askopenfilename(
            title="Select YHR93 Excel", filetypes=[("Excel","*.xlsx *.xls")])
        if p: self._yhr93_path.set(p)

    def _browse_yhr65(self):
        p = filedialog.askopenfilename(
            title="Select YHR65 Excel", filetypes=[("Excel","*.xlsx *.xls")])
        if not p: return
        self._yhr65_path.set(p)
        # Load sheets
        try:
            xls = pd.ExcelFile(p)
            self._populate_sheets(xls.sheet_names)
        except Exception as e:
            messagebox.showerror("Error", f"Could not read YHR65:\n{e}")

    def _populate_sheets(self, sheet_names):
        for w in self.sheet_frame.winfo_children(): w.destroy()
        self._sheet_vars.clear()
        for sh in sheet_names:
            var = ctk.BooleanVar(value=True)
            self._sheet_vars[sh] = var
            ctk.CTkCheckBox(self.sheet_frame, text=sh, variable=var,
                            font=("Segoe UI", 10), text_color=C["text"],
                            fg_color=C["blue"], hover_color=C["blue2"],
                            checkbox_width=16, checkbox_height=16).pack(
                side="left", padx=8, pady=4)

    def _set_status(self, msg, color=None):
        self.status_lbl.configure(text=msg, text_color=color or C["muted"])

    def _process(self):
        y93 = self._yhr93_path.get().strip()
        y65 = self._yhr65_path.get().strip()
        if not y93 or not os.path.isfile(y93):
            messagebox.showwarning("Missing File", "Please select YHR93 file."); return
        if not y65 or not os.path.isfile(y65):
            messagebox.showwarning("Missing File", "Please select YHR65 file."); return
        sheets_sel = [sh for sh, var in self._sheet_vars.items() if var.get()]
        if not sheets_sel:
            messagebox.showwarning("No Sheets", "Please select at least one YHR65 sheet."); return

        self.btn_process.configure(state="disabled", text="Processing...")
        self.progress.set(0)

        def run():
            try:
                self.after(0, lambda: self._set_status("Reading YHR65 training data..."))
                self.after(0, lambda: self.progress.set(0.15))

                # Trained IDs from YHR65
                trained_ids = set()
                xls65 = pd.ExcelFile(y65)
                for sh in sheets_sel:
                    trained_ids |= get_trained_ids(xls65.parse(sh))

                self.after(0, lambda: self._set_status(f"Found {len(trained_ids):,} trained employee IDs"))
                self.after(0, lambda: self.progress.set(0.35))

                # YHR93 master
                df93 = pd.ExcelFile(y93).parse(
                    pd.ExcelFile(y93).sheet_names[0], dtype=str)
                col_map = {str(c).strip(): c for c in df93.columns}

                if "Employee No." not in col_map:
                    self.after(0, lambda: messagebox.showerror(
                        "Column Missing",
                        "Column 'Employee No.' not found in YHR93.\nCheck file."))
                    return

                df93["Clean_ID"] = df93[col_map["Employee No."]].apply(clean_id)

                # Division filter (optional)
                if "Current Division" in col_map:
                    df93 = df93[df93[col_map["Current Division"]].isin(
                        ["AOD","BRPL","Refineries"])]

                df93["Officer/Staff"] = df93["Subgroup Code"].apply(
                    lambda x: "Staff" if str(x).startswith("H") else "Officer")

                self.after(0, lambda: self.progress.set(0.55))
                self.after(0, lambda: self._set_status("Calculating no-exposure list..."))

                total_df    = df93.copy()
                trained_df  = df93[df93["Clean_ID"].isin(trained_ids)]
                no_exp_df   = df93[~df93["Clean_ID"].isin(trained_ids)].copy()

                no_exp_df["Birth Date"] = pd.to_datetime(
                    no_exp_df.get("Birth Date", pd.Series()), errors="coerce", dayfirst=True)
                no_exp_df["Grade considered"] = no_exp_df["Subgroup Code"].apply(grade_mapper)
                no_exp_df["Age"]       = no_exp_df["Birth Date"].apply(calculate_age)
                no_exp_df["Age Group"] = no_exp_df["Age"].apply(age_group)
                no_exp_df["Birth Date"] = no_exp_df["Birth Date"].dt.strftime("%d-%m-%Y").fillna("")

                officer_df = no_exp_df[no_exp_df["Officer/Staff"]=="Officer"].copy()
                staff_df   = no_exp_df[no_exp_df["Officer/Staff"]=="Staff"].copy()
                officer_df.insert(0, "Sl. No.", range(1, len(officer_df)+1))
                staff_df.insert(0, "Sl. No.",   range(1, len(staff_df)+1))

                # Keep only available FINAL_COLUMNS
                avail_cols = [c for c in FINAL_COLUMNS if c in officer_df.columns]
                officer_df = officer_df[avail_cols]
                staff_df   = staff_df[avail_cols]

                # Summary dict
                pct = (len(trained_df)/len(total_df)*100) if len(total_df) > 0 else 0
                age_off = no_exp_df[no_exp_df["Officer/Staff"]=="Officer"]["Age Group"].value_counts().to_dict()
                age_stf = no_exp_df[no_exp_df["Officer/Staff"]=="Staff"]["Age Group"].value_counts().to_dict()
                summary = {
                    "total":   len(total_df),
                    "trained": len(trained_df),
                    "no_exp":  len(no_exp_df),
                    "off_no":  len(officer_df),
                    "stf_no":  len(staff_df),
                    "pct":     pct,
                    "age_off": age_off,
                    "age_stf": age_stf,
                    "grade_counts": no_exp_df["Grade considered"].value_counts().to_dict(),
                    "area_counts":  no_exp_df.get("Personnel Area", pd.Series()).value_counts().head(10).to_dict(),
                }

                self.after(0, lambda: self.progress.set(0.75))
                self.after(0, lambda: self._set_status("Saving Excel report..."))

                duration  = extract_duration_from_yhr65(os.path.basename(y65))
                out_path  = save_excel(officer_df, staff_df, duration, summary)

                update_log(os.path.basename(y93), os.path.basename(y65),
                           sheets_sel, summary["total"], summary["trained"],
                           summary["no_exp"], summary["off_no"], summary["stf_no"],
                           str(out_path))

                self.after(0, lambda: self.progress.set(1.0))
                self.after(0, lambda: self._set_status(
                    f"✅ Done! Saved: {out_path.name}", "#2ecc71"))
                self.after(0, lambda: self.result_lbl.configure(
                    text=f"✅  Report saved:\n{out_path}\n\n"
                         f"Total: {summary['total']:,}  |  "
                         f"Trained: {summary['trained']:,}  |  "
                         f"No Exposure: {summary['no_exp']:,}  |  "
                         f"Coverage: {pct:.1f}%",
                    text_color="#2ecc71"))
                self.after(0, lambda: subprocess.Popen(
                    f'explorer /select,"{out_path}"'))

                # Trigger dashboard + copilot tabs
                self.after(0, lambda: self._on_result(
                    summary, officer_df, staff_df, out_path, duration,
                    os.path.basename(y65)))

            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Processing Error", str(e)))
                self.after(0, lambda: self._set_status(f"Error: {e}", "#e74c3c"))
            finally:
                self.after(0, lambda: self.btn_process.configure(
                    state="normal", text="🚀  Process & Generate Report"))

        threading.Thread(target=run, daemon=True).start()


# ══════════════════════════════════════════════════════════════════
# TAB 2 — DASHBOARD (in-app charts)
# ══════════════════════════════════════════════════════════════════
class DashboardTab(ctk.CTkFrame):
    def __init__(self, parent):
        super().__init__(parent, fg_color=C["bg"])
        self._placeholder()

    def _placeholder(self):
        mk_lbl(self, "📊  Dashboard will appear here after processing.",
               size=13, color=C["muted"]).pack(expand=True)

    def update(self, summary):
        for w in self.winfo_children(): w.destroy()
        if not MPL_OK:
            mk_lbl(self, "Install matplotlib: pip install matplotlib",
                   size=12, color=C["red"]).pack(expand=True)
            return

        # ── KPI row ──────────────────────────────────────────────
        kpi_row = ctk.CTkFrame(self, fg_color="transparent")
        kpi_row.pack(fill="x", padx=16, pady=(16,8))
        kpis = [
            ("Total\nStrength",  summary["total"],   C["blue"],   "white"),
            ("Trained",          summary["trained"],  C["teal"],   "white"),
            ("No Exposure",      summary["no_exp"],   C["red"],    "white"),
            ("Officer\nNo Exp",  summary["off_no"],   C["orange"], "white"),
            ("Staff\nNo Exp",    summary["stf_no"],   C["purple"], "white"),
            ("Coverage",         f"{summary['pct']:.1f}%", C["green"], "white"),
        ]
        for label, val, bg, fg in kpis:
            box = ctk.CTkFrame(kpi_row, fg_color=bg, corner_radius=8, width=140, height=75)
            box.pack(side="left", padx=5, fill="y")
            box.pack_propagate(False)
            ctk.CTkLabel(box, text=str(val),
                         font=("Segoe UI", 22, "bold"),
                         text_color=fg).pack(expand=True)
            ctk.CTkLabel(box, text=label,
                         font=("Segoe UI", 9),
                         text_color=fg).pack(pady=(0,6))

        # ── Charts ───────────────────────────────────────────────
        chart_outer = ctk.CTkFrame(self, fg_color="transparent")
        chart_outer.pack(fill="both", expand=True, padx=16, pady=8)
        chart_outer.columnconfigure(0, weight=1)
        chart_outer.columnconfigure(1, weight=1)

        self._draw_pie(chart_outer,
                       {"Trained": summary["trained"], "No Exposure": summary["no_exp"]},
                       "Overall Coverage", ["#27ae60","#C0392B"], row=0, col=0)

        self._draw_pie(chart_outer,
                       {"Officer": summary["off_no"], "Staff": summary["stf_no"]},
                       "No Exposure: Officer vs Staff",
                       ["#E87722","#5a4fcf"], row=0, col=1)

        # Age group bar
        age_groups = ["<30","30-39","40-49","50-59","60+"]
        off_vals = [summary["age_off"].get(ag, 0) for ag in age_groups]
        stf_vals = [summary["age_stf"].get(ag, 0) for ag in age_groups]
        self._draw_grouped_bar(chart_outer, age_groups, off_vals, stf_vals,
                               "No Exposure by Age Group", row=1, col=0)

        # Grade bar
        grade_data = summary.get("grade_counts", {})
        if grade_data:
            self._draw_bar(chart_outer, list(grade_data.keys()),
                           list(grade_data.values()),
                           "No Exposure by Grade", C["orange"], row=1, col=1)

    def _draw_pie(self, parent, data, title, colors, row, col):
        fig, ax = plt.subplots(figsize=(4.2, 3.2))
        fig.patch.set_facecolor("#1c232b")
        ax.set_facecolor("#1c232b")
        labels = list(data.keys())
        values = list(data.values())
        def autopct(pct):
            total = sum(values)
            return f"{int(round(pct*total/100))}\n({pct:.1f}%)"
        wedges, texts, autotexts = ax.pie(
            values, labels=labels, colors=colors,
            autopct=autopct, startangle=90,
            textprops={"color":"white","fontsize":9})
        ax.set_title(title, color="white", fontsize=10, fontweight="bold", pad=10)
        ax.axis("equal")
        fig.tight_layout(pad=1.2)
        self._embed_chart(parent, fig, row, col)

    def _draw_grouped_bar(self, parent, labels, vals1, vals2, title, row, col):
        fig, ax = plt.subplots(figsize=(4.6, 3.2))
        fig.patch.set_facecolor("#1c232b")
        ax.set_facecolor("#141920")
        x = range(len(labels))
        w = 0.35
        ax.bar([i-w/2 for i in x], vals1, w, label="Officer", color=C["orange"], alpha=0.9)
        ax.bar([i+w/2 for i in x], vals2, w, label="Staff",   color=C["purple"], alpha=0.9)
        ax.set_xticks(list(x)); ax.set_xticklabels(labels, fontsize=8, color="white")
        ax.tick_params(axis="y", colors="white", labelsize=8)
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
        ax.spines["bottom"].set_color("#2e3b4e"); ax.spines["left"].set_color("#2e3b4e")
        ax.set_title(title, color="white", fontsize=10, fontweight="bold")
        ax.legend(fontsize=8, labelcolor="white", facecolor="#1c232b")
        ax.grid(axis="y", color="#2e3b4e", linewidth=0.5)
        fig.tight_layout(pad=1.2)
        self._embed_chart(parent, fig, row, col)

    def _draw_bar(self, parent, labels, values, title, color, row, col):
        fig, ax = plt.subplots(figsize=(4.6, 3.2))
        fig.patch.set_facecolor("#1c232b")
        ax.set_facecolor("#141920")
        ax.bar(labels, values, color=color, alpha=0.9)
        ax.set_xticks(range(len(labels))); ax.set_xticklabels(labels, fontsize=8, color="white", rotation=20, ha="right")
        ax.tick_params(axis="y", colors="white", labelsize=8)
        ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
        ax.spines["bottom"].set_color("#2e3b4e"); ax.spines["left"].set_color("#2e3b4e")
        ax.set_title(title, color="white", fontsize=10, fontweight="bold")
        ax.grid(axis="y", color="#2e3b4e", linewidth=0.5)
        fig.tight_layout(pad=1.2)
        self._embed_chart(parent, fig, row, col)

    def _embed_chart(self, parent, fig, row, col):
        frame = ctk.CTkFrame(parent, fg_color=C["card"], corner_radius=8)
        frame.grid(row=row, column=col, padx=6, pady=6, sticky="nsew")
        parent.rowconfigure(row, weight=1)
        canvas = FigureCanvasTkAgg(fig, master=frame)
        canvas.draw()
        canvas.get_tk_widget().pack(fill="both", expand=True, padx=4, pady=4)
        plt.close(fig)


# ══════════════════════════════════════════════════════════════════
# TAB 3 — COPILOT ANALYSIS
# ══════════════════════════════════════════════════════════════════
class CopilotTab(ctk.CTkFrame):
    def __init__(self, parent):
        super().__init__(parent, fg_color=C["bg"])
        self._prompt = ""
        self._out_filename = ""
        self._build()

    def _build(self):
        # ── Security explanation ──────────────────────────────────
        sec_card = mk_card(self)
        sec_card.pack(fill="x", padx=16, pady=(16,8))
        ctk.CTkFrame(sec_card, fg_color=C["teal"], height=3,
                     corner_radius=0).pack(fill="x")
        sec_inner = ctk.CTkFrame(sec_card, fg_color="transparent")
        sec_inner.pack(fill="x", padx=14, pady=10)
        ctk.CTkLabel(sec_inner, text="🔒  How Copilot Integration Works (Data Safety)",
                     font=("Segoe UI", 11, "bold"),
                     text_color=C["teal"]).pack(anchor="w")
        ctk.CTkLabel(sec_inner,
                     text="• Python opens Edge browser → Copilot URL (no login, no password sent)\n"
                          "• Your IOCL M365 credentials stay in Edge — Python never sees them\n"
                          "• Python only copies a text PROMPT to clipboard — no data is transmitted\n"
                          "• You manually attach the Excel file in Copilot — full control stays with you\n"
                          "• Employee data never leaves your machine automatically",
                     font=("Segoe UI", 9), text_color="#9ba5c2",
                     justify="left", anchor="w").pack(anchor="w", pady=(6,0))

        # ── Prompt preview ────────────────────────────────────────
        mk_lbl(self, "📋  Ready-to-Use Copilot Prompt:", size=11, bold=True,
               color=C["accent"]).pack(anchor="w", padx=16, pady=(8,4))

        pf = ctk.CTkFrame(self, fg_color="#0f1215", corner_radius=8)
        pf.pack(fill="both", expand=True, padx=16, pady=(0,8))
        self.preview = ctk.CTkTextbox(pf, font=("Consolas", 9),
                                       fg_color="#0f1215", text_color=C["text"],
                                       wrap="word")
        self.preview.pack(fill="both", expand=True, padx=6, pady=6)
        self.preview.insert("end",
            "(Process files in Tab 1 first — prompt will auto-generate here)")
        self.preview.configure(state="disabled")

        # ── File to attach hint ────────────────────────────────────
        self.attach_lbl = mk_lbl(self,
            "📎  File to attach in Copilot: (process files first)",
            size=10, color=C["muted"])
        self.attach_lbl.pack(anchor="w", padx=16, pady=(0,8))

        # ── 3-step action row ─────────────────────────────────────
        mk_lbl(self, "How to use:", size=10, bold=True,
               color=C["muted"]).pack(anchor="w", padx=16, pady=(0,4))

        steps_card = mk_card(self)
        steps_card.pack(fill="x", padx=16, pady=(0,12))
        step_inner = ctk.CTkFrame(steps_card, fg_color="transparent")
        step_inner.pack(fill="x", padx=12, pady=10)

        for num, label, desc in [
            ("1", "Open Copilot",  "Opens M365 Copilot in Edge with your IOCL work account"),
            ("2", "Copy Prompt",   "Copies the analysis prompt to clipboard"),
            ("3", "Attach + Send", "In Copilot: click + → attach the Excel → paste prompt → Enter"),
        ]:
            row = ctk.CTkFrame(step_inner, fg_color="transparent")
            row.pack(fill="x", pady=3)
            ctk.CTkLabel(row, text=num,
                         fg_color=C["navy"], text_color="white",
                         font=("Segoe UI", 11, "bold"),
                         width=28, height=28, corner_radius=14).pack(side="left", padx=(0,10))
            ctk.CTkLabel(row, text=f"{label}:  ",
                         font=("Segoe UI", 10, "bold"),
                         text_color=C["text"]).pack(side="left")
            ctk.CTkLabel(row, text=desc,
                         font=("Segoe UI", 9),
                         text_color=C["muted"]).pack(side="left")

        # Buttons
        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(fill="x", padx=16, pady=(0,16))
        self.btn_open = mk_btn(btn_row, "1️⃣  Open Copilot",
                                C["blue"], "#005A9E", self._open_copilot, w=170, h=40)
        self.btn_open.pack(side="left", padx=(0,10))
        self.btn_copy = mk_btn(btn_row, "2️⃣  Copy Prompt",
                                C["green"], "#219653", self._copy_prompt, w=170, h=40)
        self.btn_copy.pack(side="left", padx=(0,10))
        self.btn_folder = mk_btn(btn_row, "📂  Open Output Folder",
                                  C["blue2"], "#1F3864",
                                  lambda: subprocess.Popen(f'explorer "{OUTPUT_FOLDER}"'),
                                  w=190, h=40)
        self.btn_folder.pack(side="left")

    def update(self, summary, out_path, yhr65_name):
        self._prompt = build_copilot_prompt(summary, out_path.name, yhr65_name)
        self._out_filename = str(out_path)
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.insert("end", self._prompt)
        self.preview.configure(state="disabled")
        self.attach_lbl.configure(
            text=f"📎  File to attach in Copilot:  {out_path.name}",
            text_color="#2ecc71")

    def _open_copilot(self):
        open_copilot()

    def _copy_prompt(self):
        if not self._prompt:
            messagebox.showwarning("No Prompt", "Process files first — prompt will auto-generate.")
            return
        set_clipboard(self._prompt)
        messagebox.showinfo("Copied!",
            "Prompt copied to clipboard!\n\n"
            "In M365 Copilot:\n"
            "  1. Click + → 'Attach a recent file'\n"
            f"  2. Select: {Path(self._out_filename).name}\n"
            "  3. Paste (Ctrl+V) and press Enter\n"
            "  4. Copilot generates detailed Excel analysis")


# ══════════════════════════════════════════════════════════════════
# TAB 4 — ACTIVITY LOG
# ══════════════════════════════════════════════════════════════════
class LogTab(ctk.CTkFrame):
    def __init__(self, parent):
        super().__init__(parent, fg_color=C["bg"])
        init_log()
        self._build()

    def _build(self):
        top_row = ctk.CTkFrame(self, fg_color="transparent")
        top_row.pack(fill="x", padx=16, pady=(16,8))
        mk_lbl(top_row, "📜  Activity Log", size=13, bold=True, color=C["accent"]).pack(side="left")
        mk_btn(top_row, "🔄  Refresh", C["blue"], "#005A9E", self._load, w=110, h=32).pack(side="right", padx=4)
        mk_btn(top_row, "🗑  Clear Log", C["red"],  "#922B21", self._clear, w=110, h=32).pack(side="right", padx=4)
        mk_btn(top_row, "📂  Open Folder", C["blue2"], "#1F3864",
               lambda: subprocess.Popen(f'explorer "{OUTPUT_FOLDER}"'),
               w=130, h=32).pack(side="right", padx=4)

        # Treeview
        card = mk_card(self); card.pack(fill="both", expand=True, padx=16, pady=(0,16))
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Log.Treeview",
                        font=("Segoe UI",9), rowheight=24,
                        background="#1c232b", fieldbackground="#1c232b",
                        foreground="#d1d8e0")
        style.configure("Log.Treeview.Heading",
                        font=("Segoe UI",9,"bold"),
                        background="#1B2A6B", foreground="white")
        style.map("Log.Treeview",
                  background=[("selected","#0078D4")],
                  foreground=[("selected","white")])

        cols = ["Timestamp","YHR93_File","YHR65_File",
                "Total","Trained","No_Exp","Officer","Staff"]
        self.tree = ttk.Treeview(card, columns=cols, show="headings",
                                  style="Log.Treeview")
        widths = [130, 180, 180, 70, 70, 70, 70, 70]
        for col, w in zip(cols, widths):
            self.tree.heading(col, text=col)
            self.tree.column(col,  width=w, anchor="center")
        sb = ttk.Scrollbar(card, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=4, pady=4)
        sb.pack(side="right", fill="y", pady=4)
        self._load()

    def _load(self):
        for row in self.tree.get_children(): self.tree.delete(row)
        if not LOG_FILE.exists(): return
        try:
            df = pd.read_csv(LOG_FILE)
            for _, r in df.sort_values("Timestamp", ascending=False).iterrows():
                self.tree.insert("", "end", values=(
                    r.get("Timestamp",""),
                    r.get("YHR93_File",""),
                    r.get("YHR65_File",""),
                    r.get("Total_Strength",""),
                    r.get("Trained",""),
                    r.get("No_Exposure",""),
                    r.get("Officer_No_Exp",""),
                    r.get("Staff_No_Exp",""),
                ))
        except Exception as e:
            mk_lbl(self, f"Error reading log: {e}", color=C["red"]).pack()

    def _clear(self):
        if not messagebox.askyesno("Clear Log", "Delete all activity log entries?"): return
        pd.DataFrame(columns=[
            "Timestamp","YHR93_File","YHR65_File","Sheets_Used",
            "Total_Strength","Trained","No_Exposure",
            "Officer_No_Exp","Staff_No_Exp","Output_File"
        ]).to_csv(LOG_FILE, index=False)
        self._load()
        messagebox.showinfo("Done", "Activity log cleared.")


# ══════════════════════════════════════════════════════════════════
# MAIN APP
# ══════════════════════════════════════════════════════════════════
class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")
        self.title("Training Exposure Analysis  —  IndianOil L&D")
        self.geometry("1020x760")
        self.minsize(880, 620)
        self.configure(fg_color=C["bg"])
        self._build()

    def _build(self):
        # Header
        hdr = ctk.CTkFrame(self, fg_color=C["navy"], height=56, corner_radius=0)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text="🚫  Training Exposure Analysis",
                     font=("Segoe UI", 17, "bold"),
                     text_color="white").pack(side="left", padx=20, pady=14)
        ctk.CTkLabel(hdr,
                     text="Identify employees with NO training exposure  ·  IndianOil L&D",
                     font=("Segoe UI", 9), text_color="#93A8D4").pack(side="right", padx=20)

        # Tab view
        self.nb = ctk.CTkTabview(self, fg_color=C["bg"],
            segmented_button_fg_color=C["card"],
            segmented_button_selected_color=C["orange"],
            segmented_button_selected_hover_color="#c87800",
            segmented_button_unselected_color=C["card"],
            text_color=C["text"])
        self.nb.pack(fill="both", expand=True, padx=0, pady=0)

        t1 = self.nb.add("📂  Process")
        t2 = self.nb.add("📊  Dashboard")
        t3 = self.nb.add("🤖  Copilot Analysis")
        t4 = self.nb.add("📜  Activity Log")

        self.tab_process   = ProcessTab(t1, on_result=self._on_result)
        self.tab_dashboard = DashboardTab(t2)
        self.tab_copilot   = CopilotTab(t3)
        self.tab_log       = LogTab(t4)

        self.tab_process.pack(fill="both", expand=True)
        self.tab_dashboard.pack(fill="both", expand=True)
        self.tab_copilot.pack(fill="both", expand=True)
        self.tab_log.pack(fill="both", expand=True)

    def _on_result(self, summary, officer_df, staff_df, out_path, duration, yhr65_name):
        """Called after successful processing — update Dashboard + Copilot tabs."""
        self.tab_dashboard.update(summary)
        self.tab_copilot.update(summary, out_path, yhr65_name)
        self.tab_log._load()
        # Switch to dashboard tab automatically
        self.nb.set("📊  Dashboard")


if __name__ == "__main__":
    app = App()
    app.mainloop()
