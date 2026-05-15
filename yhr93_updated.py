import customtkinter as ctk
from tkinterdnd2 import DND_FILES, TkinterDnD
from tkinter import filedialog, messagebox, Listbox
import win32com.client
import pythoncom  
import os
import json
import threading
import pandas as pd
import re
from datetime import datetime
from calendar import monthrange
from openpyxl.styles import PatternFill, Font, Alignment
from openpyxl.utils import get_column_letter

# =======================================================
# 1. PANDAS HELPER FUNCTIONS
# =======================================================
def convert_to_excel_date(date_str):
    if pd.isna(date_str) or date_str in ["", "00.00.0000", "0"]: return pd.NaT
    if isinstance(date_str, datetime): return date_str
    if isinstance(date_str, (int, float)):
        try: return datetime.fromordinal(datetime(1900, 1, 1).toordinal() + int(date_str) - 2)
        except: return pd.NaT
    date_str = str(date_str).strip()
    formats = ["%d-%m-%Y", "%d-%m-%y", "%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"]
    for fmt in formats:
        try: return datetime.strptime(date_str, fmt)
        except ValueError: continue
    return pd.NaT

def determine_officer_staff_and_grade(subgroup_code):
    if pd.isna(subgroup_code): return "Staff", ""
    officer_staff = "Staff" if str(subgroup_code).startswith("H") else "Officer"
    grade = ""
    if officer_staff == "Officer":
        if subgroup_code in ["A0", "AA", "A", "AB", "AC", "A1","OA","OB","OC"]: grade = "A0-C"
        elif subgroup_code in ["AD", "AE"]: grade = "D/E"
        elif subgroup_code in ["AF", "AG", "AH"]: grade = "F/G/H"
        elif subgroup_code == "AI": grade = "I"
        elif subgroup_code == "AJ": grade = "Director"
        elif subgroup_code == "AK": grade = "Chairman"
    return officer_staff, grade

def determine_cluster(subgroup):
    if pd.isna(subgroup): return ""
    subgroup = str(subgroup).strip()
    cluster_mapping = {
        "IOC Non Ofcr Gr 6": "Cluster-B/C", "IOC Non Ofcr Gr 8": "Cluster-B/C",
        "IOC Non Ofcr Gr 9": "Cluster-B/C", "IOC NonOfcr Gr5(SG3)": "Cluster-B/C",
        "IOC Non Ofcr Gr 5": "Cluster-B/C", "IOC Non Ofcr Gr 7": "Cluster-B/C",
        "IOC Non Ofcr Gr 4": "Cluster-B/C", "IOC NonOfcr Gr5(SG1)": "Cluster-B/C",
        "IOC NonOfcr Gr3(SG2)": "Cluster-A", "IOC NonOfcr Gr3(SG3)": "Cluster-A",
        "IOC NonOfcr Gr3(SG1)": "Cluster-A", "IOC Non Ofcr Gr 3": "Cluster-A",
        "IOC Non Ofcr Gr 1": "Cluster-A", "IOC Non Ofcr Gr 2": "Cluster-A",
        "IOC NonOfcr Gr3(SG4)": "Cluster-A", "IOC NonOfcr Gr3(SG5)": "Cluster-A"
    }
    return cluster_mapping.get(subgroup, "")

def calculate_retirement_date(birth_date_obj):
    if pd.isna(birth_date_obj): return pd.NaT
    try:
        retirement_year = birth_date_obj.year + 60
        retirement_month = birth_date_obj.month
        last_day = monthrange(retirement_year, retirement_month)[1]
        return datetime(retirement_year, retirement_month, last_day)
    except Exception: return pd.NaT


# =======================================================
# COLUMN SELECTOR DIALOG
# =======================================================
class ColumnSelectorDialog(ctk.CTkToplevel):
    DEFAULT_EMP_COLS = [
        "Email Id", "Title", "First Name", "Last Name", "Gender",
        "Employee Status", "Date of Joining Corporation",
        "Company Code", "Company Code Description",
        "Personnel Area", "Personnel Sub Area",
        "Emp Contrl Off", "Birth Date", "Retirement Date"
    ]
    DEFAULT_EMAIL_COLS = [
        "Employee No.", "Title", "First Name", "Last Name", "Gender",
        "Employee Status", "Date of Joining Corporation",
        "Company Code", "Company Code Description",
        "Personnel Area", "Personnel Sub Area",
        "Emp Contrl Off", "Birth Date", "Retirement Date"
    ]

    def __init__(self, parent, all_columns, current_config, on_save):
        super().__init__(parent)
        self.title("Select Columns for Lookup Sheets")
        self.geometry("820x640")
        self.configure(fg_color="#121417")
        self.grab_set()
        self.resizable(True, True)

        self.all_columns   = all_columns
        self.on_save       = on_save

        saved_emp   = current_config.get("emp_cols",   self.DEFAULT_EMP_COLS)
        saved_email = current_config.get("email_cols", self.DEFAULT_EMAIL_COLS)

        self.emp_vars   = {col: ctk.BooleanVar(value=(col in saved_emp))   for col in all_columns}
        self.email_vars = {col: ctk.BooleanVar(value=(col in saved_email)) for col in all_columns}

        self._build()

    def _build(self):
        H2  = ("Segoe UI", 13, "bold")
        BODY = ("Segoe UI", 11)

        ctk.CTkLabel(self,
            text="Choose columns for each Lookup Sheet",
            font=("Segoe UI", 16, "bold"),
            text_color="#00A8FF"
        ).pack(pady=(16, 4))

        ctk.CTkLabel(self,
            text="Tick the columns you want from Sheet1 headers  •  Changes saved instantly",
            font=BODY, text_color="#8a95a5"
        ).pack(pady=(0, 10))

        cols_frame = ctk.CTkFrame(self, fg_color="transparent")
        cols_frame.pack(fill="both", expand=True, padx=16, pady=4)
        cols_frame.columnconfigure(0, weight=1)
        cols_frame.columnconfigure(1, weight=1)

        emp_card = ctk.CTkFrame(cols_frame, fg_color="#1c232b",
                                corner_radius=12, border_width=1,
                                border_color="#2e3b4e")
        emp_card.grid(row=0, column=0, padx=(0, 8), pady=4, sticky="nsew")

        ctk.CTkLabel(emp_card,
            text="Employee No. wise Sheet",
            font=H2, text_color="#00A8FF"
        ).pack(pady=(12, 2))
        ctk.CTkLabel(emp_card,
            text="Lookup by Employee No.",
            font=("Segoe UI", 10), text_color="#8a95a5"
        ).pack(pady=(0, 8))

        emp_scroll = ctk.CTkScrollableFrame(emp_card, fg_color="transparent", height=360)
        emp_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        for col in self.all_columns:
            cb = ctk.CTkCheckBox(
                emp_scroll, text=col,
                variable=self.emp_vars[col],
                font=BODY,
                text_color="#d1d8e0",
                checkmark_color="#00A8FF",
                fg_color="#008CBA",
                hover_color="#006b8f"
            )
            cb.pack(anchor="w", pady=2)

        email_card = ctk.CTkFrame(cols_frame, fg_color="#1c232b",
                                  corner_radius=12, border_width=1,
                                  border_color="#2e3b4e")
        email_card.grid(row=0, column=1, padx=(8, 0), pady=4, sticky="nsew")

        ctk.CTkLabel(email_card,
            text="Email Id wise Sheet",
            font=H2, text_color="#2ecc71"
        ).pack(pady=(12, 2))
        ctk.CTkLabel(email_card,
            text="Lookup by Email Id.",
            font=("Segoe UI", 10), text_color="#8a95a5"
        ).pack(pady=(0, 8))

        email_scroll = ctk.CTkScrollableFrame(email_card, fg_color="transparent", height=360)
        email_scroll.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        for col in self.all_columns:
            cb = ctk.CTkCheckBox(
                email_scroll, text=col,
                variable=self.email_vars[col],
                font=BODY,
                text_color="#d1d8e0",
                checkmark_color="#2ecc71",
                fg_color="#27ae60",
                hover_color="#219653"
            )
            cb.pack(anchor="w", pady=2)

        btn_row = ctk.CTkFrame(self, fg_color="transparent")
        btn_row.pack(pady=12)

        ctk.CTkButton(btn_row,
            text="Select All (Both)",
            width=140, fg_color="#555", hover_color="#333",
            font=("Segoe UI", 11),
            command=self._select_all
        ).pack(side="left", padx=6)

        ctk.CTkButton(btn_row,
            text="Clear All (Both)",
            width=140, fg_color="#555", hover_color="#333",
            font=("Segoe UI", 11),
            command=self._clear_all
        ).pack(side="left", padx=6)

        ctk.CTkButton(btn_row,
            text="✅  Save & Close",
            width=160, height=42,
            fg_color="#0052cc", hover_color="#003d99",
            font=("Segoe UI", 13, "bold"),
            command=self._save
        ).pack(side="left", padx=12)

    def _select_all(self):
        for col in self.all_columns:
            self.emp_vars[col].set(True)
            self.email_vars[col].set(True)

    def _clear_all(self):
        for col in self.all_columns:
            self.emp_vars[col].set(False)
            self.email_vars[col].set(False)

    def _save(self):
        emp_selected   = [c for c in self.all_columns if self.emp_vars[c].get()]
        email_selected = [c for c in self.all_columns if self.email_vars[c].get()]
        self.on_save(emp_selected, email_selected)
        self.destroy()


# =======================================================
# 2. GUI APPLICATION (Premium UI)
# =======================================================
class YHR93_App(ctk.CTk, TkinterDnD.DnDWrapper):
    def __init__(self):
        super().__init__()
        self.TkdndVersion = TkinterDnD._require(self)
        
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")
        
        self.title("IOCL YHR93 Auto-Mailer | Premium Edition")
        self.geometry("900x950")
        self.configure(fg_color="#121417") 
        
        self.selected_file    = None
        self.data             = self.load_config()
        self.cancel_event     = threading.Event() 
        self.should_send_email = True
        self._sheet_headers   = []

        # Processing mode flags
        self.raw_convert_mode = ctk.BooleanVar(value=False)   # Raw convert only
        self.gen_extra_sheets = ctk.BooleanVar(value=True)    # Generate extra filtered sheets
        
        self.H1_FONT   = ("Segoe UI", 24, "bold")
        self.H2_FONT   = ("Segoe UI", 14, "bold")
        self.BODY_FONT = ("Segoe UI", 12)
        
        self.setup_gui()

    # =======================================================
    # GUI SETUP
    # =======================================================
    def setup_gui(self):
        # ── Title ────────────────────────────────────────────────────────
        header_frame = ctk.CTkFrame(self, fg_color="transparent")
        header_frame.pack(pady=(18, 6), fill="x")
        ctk.CTkLabel(header_frame, text="⚡ YHR93 Data Automator",
                     font=self.H1_FONT, text_color="#00A8FF").pack()
        ctk.CTkLabel(header_frame,
                     text="Clean, Format, Email & Inject XLOOKUP Formulas Automatically",
                     font=self.BODY_FONT, text_color="#8a95a5").pack()

        # ── YHR93 Drop Zone ──────────────────────────────────────────────
        self.drop_frame = ctk.CTkFrame(self, fg_color="#1c232b", border_width=2,
                                       border_color="#2e3b4e", corner_radius=15)
        self.drop_frame.pack(pady=10, padx=30, fill="x", ipady=10)
        
        self.label_drop = ctk.CTkLabel(self.drop_frame,
                                       text="📥\nDrag & Drop YHR93 Excel Here",
                                       font=("Segoe UI", 16, "bold"), text_color="#d1d8e0")
        self.label_drop.pack(pady=(16, 8))
        
        browse_row = ctk.CTkFrame(self.drop_frame, fg_color="transparent")
        browse_row.pack(pady=(0, 8))

        self.btn_browse = ctk.CTkButton(browse_row, text="📁 Browse YHR93 File",
                                        command=self.browse_file, 
                                        fg_color="#008CBA", hover_color="#006b8f",
                                        font=self.H2_FONT, corner_radius=8)
        self.btn_browse.pack(side="left", padx=8)

        self.btn_cols = ctk.CTkButton(browse_row, text="⚙️ Configure Columns",
                                      command=self._open_column_selector,
                                      fg_color="#5a4fcf", hover_color="#3d34a8",
                                      font=self.H2_FONT, corner_radius=8)
        self.btn_cols.pack(side="left", padx=8)

        self.col_status_lbl = ctk.CTkLabel(self.drop_frame,
            text="Columns: using defaults  (load a file first to customise)",
            font=("Segoe UI", 10), text_color="#8a95a5")
        self.col_status_lbl.pack(pady=(0, 6))

        self.drop_frame.drop_target_register(DND_FILES)
        self.drop_frame.dnd_bind('<<Drop>>', self.on_file_drop)


        # ── Mode Options ─────────────────────────────────────────────────
        mode_frame = ctk.CTkFrame(self, fg_color="#1a1f26", border_width=1,
                                  border_color="#2e3b4e", corner_radius=12)
        mode_frame.pack(pady=6, padx=30, fill="x", ipady=8)

        ctk.CTkLabel(mode_frame, text="⚙️  Processing Options",
                     font=("Segoe UI", 13, "bold"), text_color="#00A8FF").pack(pady=(8, 4))

        opts_row = ctk.CTkFrame(mode_frame, fg_color="transparent")
        opts_row.pack(pady=(0, 8))

        self.cb_raw = ctk.CTkCheckBox(opts_row,
            text="🔄  Raw Convert Only  (skip extra sheets — faster)",
            variable=self.raw_convert_mode,
            font=("Segoe UI", 12),
            text_color="#d1d8e0",
            checkmark_color="#f0a500",
            fg_color="#b8860b", hover_color="#8b6508",
            command=self._on_mode_change)
        self.cb_raw.pack(side="left", padx=16)

        self.cb_extra = ctk.CTkCheckBox(opts_row,
            text="📋  Generate Filtered Lists  (CGM / GM / Officers / RHQ)",
            variable=self.gen_extra_sheets,
            font=("Segoe UI", 12),
            text_color="#d1d8e0",
            checkmark_color="#2ecc71",
            fg_color="#27ae60", hover_color="#219653")
        self.cb_extra.pack(side="left", padx=16)

        # ── Email Recipients ─────────────────────────────────────────────
        email_frame = ctk.CTkFrame(self, fg_color="#1c232b", corner_radius=15)
        email_frame.pack(pady=8, padx=30, fill="x")

        self.tabview = ctk.CTkTabview(email_frame, height=170, fg_color="transparent",
                                      segmented_button_selected_color="#008CBA")
        self.tabview.pack(pady=5, padx=15, fill="x")
        tab_to = self.tabview.add("Recipients (To)")
        tab_cc = self.tabview.add("CC List")

        self.listbox_to = Listbox(tab_to, bg="#0f1215", fg="#00A8FF", font=self.BODY_FONT,
                                  selectmode='single', borderwidth=0, highlightthickness=1,
                                  highlightcolor="#008CBA")
        self.listbox_to.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        self.listbox_cc = Listbox(tab_cc, bg="#0f1215", fg="#00A8FF", font=self.BODY_FONT,
                                  selectmode='single', borderwidth=0, highlightthickness=1,
                                  highlightcolor="#008CBA")
        self.listbox_cc.pack(side="left", fill="both", expand=True, padx=5, pady=5)

        control_frame = ctk.CTkFrame(email_frame, fg_color="transparent")
        control_frame.pack(pady=(5, 12))
        
        self.entry_email = ctk.CTkEntry(control_frame, placeholder_text="✉️ Enter email address...",
                                        width=340, font=self.BODY_FONT, border_color="#2e3b4e")
        self.entry_email.pack(side="left", padx=10)

        ctk.CTkButton(control_frame, text="Add To",
                      command=lambda: self.add_email("to"),
                      width=80, fg_color="#27ae60", hover_color="#219653",
                      font=self.H2_FONT).pack(side="left", padx=5)
        ctk.CTkButton(control_frame, text="Add CC",
                      command=lambda: self.add_email("cc"),
                      width=80, fg_color="#2980b9", hover_color="#2471a3",
                      font=self.H2_FONT).pack(side="left", padx=5)
        ctk.CTkButton(control_frame, text="🗑️ Delete",
                      fg_color="#e74c3c", hover_color="#c0392b",
                      command=self.delete_email, width=90,
                      font=self.H2_FONT).pack(side="left", padx=5)

        # ── Progress ─────────────────────────────────────────────────────
        self.progress_label = ctk.CTkLabel(self, text="0% - Ready to Process",
                                           font=("Segoe UI", 13, "bold"), text_color="#8a95a5")
        self.progress_label.pack(pady=(16, 4))
        
        self.progress_bar = ctk.CTkProgressBar(self, width=750, height=12,
                                               progress_color="#00A8FF",
                                               fg_color="#2e3b4e", corner_radius=10)
        self.progress_bar.set(0)
        self.progress_bar.pack(pady=4)

        # ── Action Buttons ───────────────────────────────────────────────
        action_btn_frame = ctk.CTkFrame(self, fg_color="transparent")
        action_btn_frame.pack(pady=14)

        self.btn_run = ctk.CTkButton(action_btn_frame, text="🚀 PROCESS & EMAIL",
                                     height=50, width=220,
                                     fg_color="#0052cc", hover_color="#003d99",
                                     font=("Segoe UI", 14, "bold"), corner_radius=8, 
                                     command=lambda: self.start_process(send_email=True))
        self.btn_run.pack(side="left", padx=10)

        self.btn_download = ctk.CTkButton(action_btn_frame, text="⬇️ DOWNLOAD ONLY",
                                          height=50, width=200,
                                          fg_color="#27ae60", hover_color="#219653",
                                          font=("Segoe UI", 14, "bold"), corner_radius=8, 
                                          command=lambda: self.start_process(send_email=False))
        self.btn_download.pack(side="left", padx=10)

        self.btn_stop = ctk.CTkButton(action_btn_frame, text="🛑 STOP",
                                      height=50, width=100,
                                      fg_color="#e74c3c", hover_color="#c0392b",
                                      font=("Segoe UI", 14, "bold"), corner_radius=8,
                                      command=self.stop_process, state="disabled")
        self.btn_stop.pack(side="left", padx=10)
        
        self.refresh_ui_lists()

    # =======================================================
    # MODE TOGGLE
    # =======================================================
    def _on_mode_change(self):
        if self.raw_convert_mode.get():
            # Uncheck extra sheets when raw mode is on
            self.gen_extra_sheets.set(False)
            self.cb_extra.configure(state="disabled")
        else:
            self.cb_extra.configure(state="normal")
            self.gen_extra_sheets.set(True)

    # =======================================================
    # COLUMN SELECTOR HELPERS
    # =======================================================
    def _open_column_selector(self):
        if not self._sheet_headers:
            if self.selected_file:
                try:
                    df_peek = pd.read_excel(self.selected_file, nrows=0, engine='openpyxl')
                    self._sheet_headers = list(df_peek.columns)
                except Exception as e:
                    messagebox.showerror("Error", f"Could not read file headers:\n{e}")
                    return
            else:
                messagebox.showwarning(
                    "No File Loaded",
                    "Pehle ek YHR93 Excel file load karein.\n"
                    "Sheet1 ke actual headers tab dikh payenge.")
                return

        ColumnSelectorDialog(
            parent=self,
            all_columns=self._sheet_headers,
            current_config=self.data,
            on_save=self._save_column_selections
        )

    def _save_column_selections(self, emp_cols, email_cols):
        self.data["emp_cols"]   = emp_cols
        self.data["email_cols"] = email_cols
        self.save_config()
        emp_count   = len(emp_cols)
        email_count = len(email_cols)
        self.col_status_lbl.configure(
            text=f"Columns configured:  Employee No. wise = {emp_count} cols  |  Email Id wise = {email_count} cols",
            text_color="#2ecc71")

    # =======================================================
    # 3. FILE SELECTION LOGIC
    # =======================================================
    def browse_file(self):
        filepath = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if filepath:
            self.selected_file = filepath
            self._load_headers(filepath)
            self.label_drop.configure(text=f"✅ FILE LOADED:\n{os.path.basename(filepath)}",
                                      text_color="#2ecc71")
            self.update_progress(0, "Ready to Process", "#8a95a5")

    def on_file_drop(self, event):
        path = event.data.strip('{}')
        if path.lower().endswith(('.xlsx', '.xls')):
            self.selected_file = path
            self._load_headers(path)
            self.label_drop.configure(text=f"✅ FILE LOADED:\n{os.path.basename(path)}",
                                      text_color="#2ecc71")
            self.update_progress(0, "Ready to Process", "#8a95a5")
        else:
            messagebox.showerror("Invalid File", "Sirf Excel files allow hain.")

    def _load_headers(self, filepath):
        try:
            df_peek = pd.read_excel(filepath, nrows=0, engine='openpyxl')
            self._sheet_headers = list(df_peek.columns)
            saved_emp   = self.data.get("emp_cols",   [])
            saved_email = self.data.get("email_cols", [])
            if saved_emp or saved_email:
                self.col_status_lbl.configure(
                    text=f"Columns configured:  Employee No. wise = {len(saved_emp)} cols  |  Email Id wise = {len(saved_email)} cols",
                    text_color="#2ecc71")
            else:
                self.col_status_lbl.configure(
                    text=f"File loaded: {len(self._sheet_headers)} columns found  —  click ⚙️ Configure Columns to customise",
                    text_color="#f39c12")
        except Exception:
            self._sheet_headers = []

    # =======================================================
    # 4. CORE PROCESSING LOGIC
    # =======================================================
    def start_process(self, send_email=True):
        if not self.selected_file:
            messagebox.showwarning("File Missing", "Pehle Excel file select ya drag & drop karein!")
            return
        self.should_send_email = send_email
        self.cancel_event.clear()
        threading.Thread(target=self.run_task, daemon=True).start()

    def stop_process(self):
        if messagebox.askyesno("Stop Process", "Kya aap process ko beech mein rokna chahte hain?"):
            self.cancel_event.set()
            self.btn_stop.configure(state="disabled")
            self.progress_label.configure(text="🛑 Stopping Process...", text_color="#f39c12")

    def update_progress(self, percentage, text, color="#00A8FF"):
        self.progress_bar.set(percentage)
        self.progress_label.configure(text=f"{int(percentage*100)}% - {text}", text_color=color)
        self.progress_bar.configure(progress_color=color)

    def get_formatted_date(self, filename):
        match = re.search(r'(\d{2})\.(\d{2})\.(\d{4})', filename)
        if match:
            dt = datetime.strptime(match.group(), "%d.%m.%Y")
            return dt.strftime("%d %B %Y")
        return datetime.now().strftime("%d %B %Y")

    def check_cancel(self):
        if self.cancel_event.is_set():
            raise InterruptedError("Process Stopped by User")

    def find_col_letter(self, columns_list, target_name):
        target_clean = target_name.lower().strip()
        for i, col in enumerate(columns_list):
            if target_clean == str(col).lower().strip():
                return get_column_letter(i + 1)
        for i, col in enumerate(columns_list):
            col_clean = str(col).lower().strip()
            if "date of joining" in target_clean and "date of joining" in col_clean:
                return get_column_letter(i + 1)
        for i, col in enumerate(columns_list):
            col_clean = str(col).lower().strip()
            if target_clean in col_clean:
                return get_column_letter(i + 1)
        return None

    # -------------------------------------------------------
    # WRITE A FILTERED LIST SHEET (all columns from df)
    # -------------------------------------------------------
    def _write_filtered_sheet(self, wb, sheet_name, df_filtered):
        yellow_fill  = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        bold_font    = Font(bold=True)
        center_align = Alignment(horizontal="center")

        ws = wb.create_sheet(sheet_name)

        df_cols = list(df_filtered.columns)
        if "Employee No." in df_cols:
            final_cols = ["Employee No."] + [c for c in df_cols if c != "Employee No."]
        else:
            final_cols = df_cols

        for c_idx, col_name in enumerate(final_cols, start=1):
            cell = ws.cell(row=1, column=c_idx, value=col_name)
            cell.font = bold_font
            cell.alignment = center_align
            if col_name == "Employee No.":
                cell.fill = yellow_fill

        for r_idx, (_, row) in enumerate(df_filtered.iterrows(), start=2):
            for c_idx, col_name in enumerate(final_cols, start=1):
                if col_name in df_filtered.columns:
                    val = row[col_name]
                    if pd.isna(val):
                        val = ""
                    elif isinstance(val, datetime):
                        val = val.strftime("%d-%m-%Y")
                    elif isinstance(val, float) and val == int(val):
                        val = int(val)
                else:
                    val = ""
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if col_name == "Employee No.":
                    cell.number_format = '@'
                    cell.fill = yellow_fill

        for col_cells in ws.columns:
            max_len = 0
            col_letter = col_cells[0].column_letter
            for cell in col_cells:
                try:
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
                except: pass
            ws.column_dimensions[col_letter].width = min(max_len + 3, 35)

        return ws

    # -------------------------------------------------------
    # MAIN RUN TASK
    # -------------------------------------------------------
    def run_task(self):
        pythoncom.CoInitialize() 
        try:
            self.btn_run.configure(state="disabled")
            self.btn_download.configure(state="disabled")
            self.btn_stop.configure(state="normal")
            
            self.check_cancel()
            self.update_progress(0.05, "Reading Excel File...")
            input_file = self.selected_file
            
            base_filename = os.path.basename(input_file).replace(".xlsx", "_Cleaned.xlsx")
            if not self.should_send_email:
                downloads_folder = os.path.join(os.path.expanduser('~'), 'Downloads')
                output_file = os.path.join(downloads_folder, base_filename)
            else:
                output_file = input_file.replace(".xlsx", "_Cleaned.xlsx")
            
            df = pd.read_excel(input_file, engine='openpyxl', dtype={'Date of Joining C..': str})
            
            def clean_8_digit(x):
                if pd.isna(x): return ""
                val = str(x).strip()
                if val.lower() in ['nan', 'none', '']: return ""
                return val.split('.')[0].zfill(8)

            if 'Employee No.' in df.columns:
                df['Employee No.'] = df['Employee No.'].apply(clean_8_digit)
            if 'Emp Contrl Off' in df.columns:
                df['Emp Contrl Off'] = df['Emp Contrl Off'].apply(clean_8_digit)

            self.check_cancel()

            # ── RAW CONVERT MODE — skip all extra processing ────────────
            if self.raw_convert_mode.get():
                self.update_progress(0.3, "Raw Convert Mode — saving file...")
                with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                    df.to_excel(writer, index=False, sheet_name='Sheet1')
                    ws = writer.sheets['Sheet1']
                    bold_font = Font(bold=True)
                    # Just format Employee No. column
                    if 'Employee No.' in df.columns:
                        emp_idx = df.columns.get_loc('Employee No.') + 1
                        for row in range(2, len(df) + 2):
                            cell = ws.cell(row=row, column=emp_idx)
                            cell.number_format = '@'
                # Send email / download
                self._finish(output_file, input_file, raw_mode=True)
                return

            # ── FULL PROCESSING MODE ────────────────────────────────────
            self.update_progress(0.15, "Formatting Dates & Calculating Retirement...")
            date_columns = [col for col in df.columns if "Date" in col and "Date.1" not in col and col != 'Birth Date']
            for col in date_columns:
                df[col] = df[col].apply(convert_to_excel_date)

            if 'Birth Date' in df.columns:
                df['Birth Date'] = df['Birth Date'].apply(convert_to_excel_date)
                df['Retirement Date'] = df['Birth Date'].apply(calculate_retirement_date)
            else:
                df['Retirement Date'] = pd.NaT

            self.check_cancel()
            self.update_progress(0.25, "Adding Grade, Cluster & Calculated Columns...")
            df['Officer/Staff'], df['Grade'] = zip(*df['Subgroup Code'].apply(determine_officer_staff_and_grade))
            df['Cluster'] = df.apply(lambda row: determine_cluster(row['Subgroup']) if row['Officer/Staff'] == "Staff" else "", axis=1)

            if 'PRAN' in df.columns: df['PRAN'] = df['PRAN'].astype(str).replace('nan', '')
            if 'Cell No' in df.columns: df['Cell No'] = df['Cell No'].astype(str).str.zfill(12).replace('nan', '')

            self.check_cancel()
            self.update_progress(0.35, "Injecting Formulas & Generating XLOOKUP Sheets...")

            col_list = list(df.columns)
            fields_emp   = self.data.get("emp_cols",   ColumnSelectorDialog.DEFAULT_EMP_COLS)
            fields_email = self.data.get("email_cols", ColumnSelectorDialog.DEFAULT_EMAIL_COLS)
            fields_emp   = [f for f in fields_emp   if any(f.lower() == c.lower() for c in col_list)]
            fields_email = [f for f in fields_email if any(f.lower() == c.lower() for c in col_list)]

            with pd.ExcelWriter(output_file, engine='openpyxl', date_format='DD-MM-YYYY') as writer:
                df.to_excel(writer, index=False, sheet_name='Sheet1')
                worksheet = writer.sheets['Sheet1']
                yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                bold_font   = Font(bold=True)

                all_date_cols = date_columns.copy()
                if 'Birth Date' in df.columns:    all_date_cols.append('Birth Date')
                if 'Retirement Date' in df.columns: all_date_cols.append('Retirement Date')

                for col in all_date_cols:
                    if col in df.columns:
                        col_idx = df.columns.get_loc(col) + 1
                        for row in range(2, len(df) + 2):
                            cell = worksheet.cell(row=row, column=col_idx)
                            if cell.value: cell.number_format = 'DD-MM-YYYY'

                for col_name in ['Officer/Staff', 'Grade', 'Cluster', 'Retirement Date']:
                    if col_name in df.columns:
                        col_idx = df.columns.get_loc(col_name) + 1
                        for row in range(1, len(df) + 2):
                            worksheet.cell(row=row, column=col_idx).fill = yellow_fill

                if 'Employee No.' in df.columns:
                    emp_idx = df.columns.get_loc('Employee No.') + 1
                    for row in range(2, len(df) + 2): 
                        cell = worksheet.cell(row=row, column=emp_idx)
                        cell.number_format = '@'
                        if cell.value:
                            val = str(cell.value).split('.')[0]
                            if val.lower() not in ['nan', 'none', '']: cell.value = val.zfill(8)
                
                if 'Emp Contrl Off' in df.columns:
                    eco_idx = df.columns.get_loc('Emp Contrl Off') + 1
                    for row in range(2, len(df) + 2): 
                        cell = worksheet.cell(row=row, column=eco_idx)
                        cell.number_format = '@'
                        if cell.value:
                            val = str(cell.value).split('.')[0]
                            if val.lower() not in ['nan', 'none', '']: cell.value = val.zfill(8)

                if 'PRAN' in df.columns:
                    pran_idx = df.columns.get_loc('PRAN') + 1
                    for row in range(2, len(df) + 2): worksheet.cell(row=row, column=pran_idx).number_format = '@'

                if 'Cell No' in df.columns:
                    cellno_idx = df.columns.get_loc('Cell No') + 1
                    for row in range(2, len(df) + 2): worksheet.cell(row=row, column=cellno_idx).number_format = '000000000000'

                wb = writer.book

                col_emp_no  = self.find_col_letter(col_list, 'Employee No.')
                col_email_id = self.find_col_letter(col_list, 'Email Id')

                # --- SHEET: Employee No. wise ---
                if col_emp_no and fields_emp:
                    ws_emp = wb.create_sheet("Employee No. wise")
                    cell_a1 = ws_emp.cell(row=1, column=1, value="Employee No.")
                    cell_a1.font = bold_font
                    cell_a1.fill = yellow_fill

                    for col_num, field in enumerate(fields_emp, start=2):
                        hdr = ws_emp.cell(row=1, column=col_num, value=field)
                        hdr.font = bold_font

                    for r in range(2, 502):
                        cell_a = ws_emp.cell(row=r, column=1)
                        cell_a.number_format = '@'
                        cell_a.fill = yellow_fill
                        for c, field in enumerate(fields_emp, start=2):
                            target_col_letter = self.find_col_letter(col_list, field)
                            if target_col_letter:
                                formula = (f'=IF($A{r}="","",_xlfn.XLOOKUP('
                                           f'RIGHT("00000000"&$A{r},8),'
                                           f'Sheet1!${col_emp_no}:${col_emp_no},'
                                           f'Sheet1!${target_col_letter}:${target_col_letter},,0))')
                                data_cell = ws_emp.cell(row=r, column=c, value=formula)
                                if "Date" in field: data_cell.number_format = 'DD-MM-YYYY'
                                elif field == "Employee No.": data_cell.number_format = '@'

                # --- SHEET: Email id wise ---
                if col_email_id and fields_email:
                    ws_email = wb.create_sheet("Email id wise")
                    cell_a1 = ws_email.cell(row=1, column=1, value="Email Id")
                    cell_a1.font = bold_font
                    cell_a1.fill = yellow_fill

                    for col_num, field in enumerate(fields_email, start=2):
                        hdr = ws_email.cell(row=1, column=col_num, value=field)
                        hdr.font = bold_font

                    for r in range(2, 502):
                        cell_a = ws_email.cell(row=r, column=1)
                        cell_a.fill = yellow_fill
                        for c, field in enumerate(fields_email, start=2):
                            target_col_letter = self.find_col_letter(col_list, field)
                            if target_col_letter:
                                formula = (f'=IF($A{r}="","",_xlfn.XLOOKUP('
                                           f'$A{r},'
                                           f'Sheet1!${col_email_id}:${col_email_id},'
                                           f'Sheet1!${target_col_letter}:${target_col_letter},,0))')
                                data_cell = ws_email.cell(row=r, column=c, value=formula)
                                if "Date" in field: data_cell.number_format = 'DD-MM-YYYY'
                                elif field == "Employee No.": data_cell.number_format = '@'

                # ── EXTRA FILTERED SHEETS ──────────────────────────────
                if self.gen_extra_sheets.get():
                    self.check_cancel()
                    self.update_progress(0.55, "Generating Filtered List Sheets...")

                    # ── Column detection — exact names as in YHR93 ─────────
                    def find_col_exact(candidates):
                        """Try each candidate name; return first match (case-insensitive)."""
                        for name in candidates:
                            for c in df.columns:
                                if c.strip().lower() == name.lower():
                                    return c
                        # substring fallback
                        for name in candidates:
                            for c in df.columns:
                                if name.lower() in c.strip().lower():
                                    return c
                        return None

                    # "Current Division" — NOT "Parent Division"
                    div_col  = find_col_exact(["Current Division"])
                    sub_col  = find_col_exact(["Subgroup Code"])
                    # "Personnel Area" description col — NOT "Personnel Area Code"
                    area_col = find_col_exact(["Personnel Area Description",
                                               "Personnel Area Name",
                                               "Personnel Area"])
                    # If area_col resolved to "Personnel Area Code", skip it
                    if area_col and "code" in area_col.lower():
                        # try to find a non-code personnel area col
                        for c in df.columns:
                            cl = c.strip().lower()
                            if "personnel" in cl and "area" in cl and "code" not in cl:
                                area_col = c
                                break

                    # ── Target division values ─────────────────────────────
                    TARGET_DIVISIONS = ["AOD", "BRPL", "Refineries"]

                    def in_target_division(val):
                        if pd.isna(val): return False
                        v = str(val).strip()
                        if v in TARGET_DIVISIONS: return True
                        return any(d.lower() in v.lower() for d in TARGET_DIVISIONS)

                    # ── RHQ Personnel Area filter ──────────────────────────
                    # Exact values: "Refineries HQ, Scope" / "Refineries HQ, Noida"
                    RHQ_AREAS = ["Refineries HQ, Scope", "Refineries HQ, Noida"]

                    def in_rhq_area(val):
                        if pd.isna(val): return False
                        v = str(val).strip()
                        if v in RHQ_AREAS: return True
                        vl = v.lower()
                        return ("refineries" in vl and "hq" in vl and
                                ("scope" in vl or "noida" in vl))

                    if div_col and sub_col:
                        # --- CGM List (Subgroup Code = AH) ---
                        self.update_progress(0.60, "Generating CGM List...")
                        df_cgm = df[
                            df[div_col].apply(in_target_division) &
                            (df[sub_col].astype(str).str.strip() == "AH")
                        ].copy()
                        if not df_cgm.empty:
                            self._write_filtered_sheet(wb, "CGM List", df_cgm)

                        self.check_cancel()

                        # --- GM List (Subgroup Code = AG) ---
                        self.update_progress(0.65, "Generating GM List...")
                        df_gm = df[
                            df[div_col].apply(in_target_division) &
                            (df[sub_col].astype(str).str.strip() == "AG")
                        ].copy()
                        if not df_gm.empty:
                            self._write_filtered_sheet(wb, "GM List", df_gm)

                        self.check_cancel()

                        # --- Officers up to Grade F ---
                        GRADE_F_CODES = ["E0", "A0", "AA", "A1", "AB", "AC", "AD", "AE",
                                         "AF", "OA", "OB", "OC", "OD"]
                        self.update_progress(0.70, "Generating Officers (up to Grade F) List...")
                        df_officers = df[
                            df[div_col].apply(in_target_division) &
                            (df[sub_col].astype(str).str.strip().isin(GRADE_F_CODES))
                        ].copy()
                        if not df_officers.empty:
                            self._write_filtered_sheet(wb, "Officers (upto Gr F)", df_officers,
                                                       )

                        self.check_cancel()

                    # --- RHQ Employee List ---
                    self.update_progress(0.78, "Generating RHQ Employee List...")

                    df_rhq = pd.DataFrame()
                    if div_col and area_col:
                        df_rhq = df[
                            df[div_col].apply(in_target_division) &
                            df[area_col].apply(in_rhq_area)
                        ].copy()
                    elif area_col:
                        df_rhq = df[df[area_col].apply(in_rhq_area)].copy()

                    if not df_rhq.empty:
                        self._write_rhq_sheet(wb, df_rhq)
                    else:
                        # Debug sheet — shows actual col names & unique values
                        ws_dbg = wb.create_sheet("RHQ Debug Info")
                        bfont = Font(bold=True)
                        ws_dbg.cell(row=1, column=1,
                            value="RHQ empty. Actual column names & sample values:").font = bfont
                        ws_dbg.cell(row=2, column=1, value=f"Current Division col : {div_col}")
                        ws_dbg.cell(row=3, column=1, value=f"Personnel Area col   : {area_col}")
                        ws_dbg.cell(row=4, column=1,
                            value="All column names in YHR93:").font = bfont
                        for i, c in enumerate(df.columns, start=5):
                            ws_dbg.cell(row=i, column=1, value=c)
                        rp = len(df.columns) + 6
                        if div_col:
                            ws_dbg.cell(row=rp, column=1,
                                value=f"Unique '{div_col}' values:").font = bfont
                            rp += 1
                            for v in df[div_col].dropna().unique()[:30]:
                                ws_dbg.cell(row=rp, column=1, value=str(v)); rp += 1
                            rp += 1
                        if area_col:
                            ws_dbg.cell(row=rp, column=1,
                                value=f"Unique '{area_col}' values:").font = bfont
                            rp += 1
                            for v in df[area_col].dropna().unique()[:30]:
                                ws_dbg.cell(row=rp, column=1, value=str(v)); rp += 1
                        ws_dbg.column_dimensions['A'].width = 60

            self.check_cancel()
            self._finish(output_file, input_file, raw_mode=False)

        except InterruptedError as e:
            self.update_progress(0, str(e), "#f39c12")
            messagebox.showwarning("Cancelled", "Aapne process ko cancel kar diya hai.")
        except Exception as e:
            messagebox.showerror("Error", f"Kuch galat hua:\n{str(e)}")
            self.update_progress(0, "Error Occurred", "#e74c3c")
        finally:
            self.btn_run.configure(state="normal")
            self.btn_download.configure(state="normal")
            self.btn_stop.configure(state="disabled")
            pythoncom.CoUninitialize()

    # -------------------------------------------------------
    # WRITE RHQ EMPLOYEE LIST SHEET — fixed columns only
    # -------------------------------------------------------
    def _write_rhq_sheet(self, wb, df_rhq):
        """
        RHQ Employee List with exact fixed columns (as specified).
        Column order: Employee No. | Email Id | Title | First Name | Last Name |
                      Gender | Date of Joining Corporation | Company Code Description |
                      Personnel Area | Personnel Sub Area | Emp Contrl Off |
                      Date of Joining Current Grade | Birth Date | Retirement Date |
                      Category | Designation(short text)
        """
        # Fixed columns in exact order — only these, nothing else
        FIXED_COLS = [
            "Employee No.",
            "Email Id",
            "Title",
            "First Name",
            "Last Name",
            "Gender",
            "Date of Joining Corporation",
            "Company Code Description",
            "Personnel Area",
            "Personnel Sub Area",
            "Emp Contrl Off",
            "Date of Joining Current Grade",
            "Birth Date",
            "Retirement Date",
            "Category",
            "Designation(short text)",
        ]

        yellow_fill  = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
        bold_font    = Font(bold=True)
        center_aln   = Alignment(horizontal="center")

        ws = wb.create_sheet("RHQ Employee List")

        # Map requested col name → actual df column (case-insensitive, partial match)
        def resolve(name):
            nl = name.lower()
            # exact match first
            for c in df_rhq.columns:
                if c.strip().lower() == nl:
                    return c
            # partial match
            for c in df_rhq.columns:
                if nl in c.strip().lower() or c.strip().lower() in nl:
                    return c
            return None

        # Build final col map: display_name -> actual_col (None if not found)
        col_map = {name: resolve(name) for name in FIXED_COLS}

        # Write header row
        for c_idx, col_name in enumerate(FIXED_COLS, start=1):
            cell = ws.cell(row=1, column=c_idx, value=col_name)
            cell.font = bold_font
            cell.alignment = center_aln
            if col_name == "Employee No.":
                cell.fill = yellow_fill

        # Write data rows
        for r_idx, (_, row) in enumerate(df_rhq.iterrows(), start=2):
            for c_idx, col_name in enumerate(FIXED_COLS, start=1):
                ac = col_map[col_name]
                if ac:
                    val = row[ac]
                    if pd.isna(val):
                        val = ""
                    elif isinstance(val, datetime):
                        val = val.strftime("%d-%m-%Y")
                    elif isinstance(val, float):
                        try:
                            if val == int(val): val = int(val)
                        except: pass
                else:
                    val = ""

                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if col_name == "Employee No.":
                    cell.number_format = '@'
                    cell.fill = yellow_fill
                elif "date" in col_name.lower() and val:
                    cell.number_format = 'DD-MM-YYYY'
                elif col_name == "Emp Contrl Off":
                    cell.number_format = '@'

        # Auto column width
        for col_cells in ws.columns:
            max_len = 0
            col_letter = col_cells[0].column_letter
            for cell in col_cells:
                try:
                    if cell.value:
                        max_len = max(max_len, len(str(cell.value)))
                except: pass
            ws.column_dimensions[col_letter].width = min(max_len + 3, 38)

    
    def _finish(self, output_file, input_file, raw_mode=False):
        """Handle email sending or download completion."""
        mode_note = " (Raw Convert)" if raw_mode else ""
        if self.should_send_email:
            self.update_progress(0.90, "Creating Outlook Email...")
            fname = os.path.basename(self.selected_file)
            formatted_date = self.get_formatted_date(fname)
            outlook = win32com.client.Dispatch("Outlook.Application")
            mail    = outlook.CreateItem(0)
            to_list = self.data.get("to", [])
            cc_list = self.data.get("cc", [])
            mail.To = "; ".join(to_list) if to_list else ""
            mail.CC = "; ".join(cc_list) if cc_list else ""
            mail.Subject = f"YHR93 Cleaned Data File - {formatted_date}{mode_note}"
            if raw_mode:
                mail.Body = (f"Dear Sir/Ma'am,\n\nPlease find attached the YHR93 data file "
                             f"(raw convert) for {formatted_date}.\nChanges: Employee No. formatted as 8-digit text.\n")
            else:
                extra_info = ""
                if self.gen_extra_sheets.get():
                    extra_info = ("\n- Filtered sheets: CGM List, GM List, "
                                  "Officers (upto Gr F), RHQ Employee List.")
                mail.Body = (f"Dear Sir/Ma'am,\n\nPlease find attached the cleaned YHR93 data file "
                             f"for {formatted_date}.\nChanges:\n"
                             f"- Date columns converted to DD-MM-YYYY.\n"
                             f"- Added Officer/Staff, Grade, Cluster, Retirement Date.\n"
                             f"- XLOOKUP sheets (Employee No. wise & Email Id wise).{extra_info}\n")
            abs_output_file = os.path.abspath(output_file)
            mail.Attachments.Add(abs_output_file)
            try:
                mail.Send()
            except TypeError:
                pass
            self.update_progress(1.0, "Completed Successfully! 🎉", "#2ecc71")
            messagebox.showinfo("Done", "Processing complete. File Generated & Emailed!")
        else:
            self.update_progress(1.0, "Saved to Downloads Folder! 💾", "#2ecc71")
            messagebox.showinfo("Done", f"Processing complete!\n\nFile saved to Downloads:\n{output_file}")

    # =======================================================
    # 5. CONFIG & UI HELPERS
    # =======================================================
    def load_config(self):
        if os.path.exists("yhr_config.json"):
            with open("yhr_config.json", "r") as f: return json.load(f)
        return {"to": ["rajamit@indianoil.in"], "cc": [], "emp_cols": [], "email_cols": []}

    def save_config(self):
        with open("yhr_config.json", "w") as f: json.dump(self.data, f, indent=2)

    def refresh_ui_lists(self):
        self.listbox_to.delete(0, 'end'); self.listbox_cc.delete(0, 'end')
        for e in self.data["to"]: self.listbox_to.insert('end', e)
        for e in self.data["cc"]: self.listbox_cc.insert('end', e)

    def add_email(self, cat):
        raw_input = self.entry_email.get().strip()
        if raw_input:
            emails = [e.strip() for e in raw_input.replace(',', ';').split(';') if e.strip()]
            for email in emails:
                if email not in self.data[cat]:
                    self.data[cat].append(email)
            self.save_config()
            self.refresh_ui_lists()
            self.entry_email.delete(0, 'end')

    def delete_email(self):
        try:
            tab = self.tabview.get()
            if "To" in tab:
                self.data["to"].pop(self.listbox_to.curselection()[0])
            else:
                self.data["cc"].pop(self.listbox_cc.curselection()[0])
            self.save_config()
            self.refresh_ui_lists()
        except:
            messagebox.showwarning("Warning", "Pehle list se ek email select karein jise delete karna hai.")

if __name__ == "__main__":
    app = YHR93_App()
    app.mainloop()