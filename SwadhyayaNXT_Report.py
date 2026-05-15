import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import pandas as pd
import os
import shutil
import threading
from datetime import datetime
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import PatternFill
from openpyxl.utils import get_column_letter
import win32com.client as win32

# --- APP THEME SETTINGS ---
ctk.set_appearance_mode("Dark")
ctk.set_default_color_theme("blue")

class IOCLComplianceApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("⚡ Training Compliance Automator")
        self.geometry("850x830") 
        self.resizable(False, False)

        self.target_file = ""
        self.master_file = ""
        self.report_files = []
        self.prev_report_file = "" 

        # --- TITLE ---
        self.lbl_title = ctk.CTkLabel(self, text="⚡ Training Compliance Automator", font=ctk.CTkFont(size=24, weight="bold"), text_color="#3498db")
        self.lbl_title.pack(pady=(15, 0))
        
        self.lbl_subtitle = ctk.CTkLabel(self, text="Process Data, Side-by-Side Comparison, Extract Separated & Email", font=ctk.CTkFont(size=12), text_color="gray")
        self.lbl_subtitle.pack(pady=(0, 15))

        # --- FILE SELECTION FRAMES ---
        self.file_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.file_frame.pack(fill="x", padx=20)

        # Target
        self.f1 = ctk.CTkFrame(self.file_frame, height=50)
        self.f1.pack(pady=5, fill="x")
        ctk.CTkButton(self.f1, text="📁 Browse Target List", command=self.browse_target, width=220).pack(side="left", padx=15, pady=10)
        self.lbl_target_path = ctk.CTkLabel(self.f1, text="No file selected", text_color="gray")
        self.lbl_target_path.pack(side="left", padx=10)

        # YHR93 Master
        self.f2 = ctk.CTkFrame(self.file_frame, height=50)
        self.f2.pack(pady=5, fill="x")
        ctk.CTkButton(self.f2, text="📁 Browse YHR93 Master", command=self.browse_master, width=220).pack(side="left", padx=15, pady=10)
        self.lbl_master_path = ctk.CTkLabel(self.f2, text="No file selected", text_color="gray")
        self.lbl_master_path.pack(side="left", padx=10)

        # CSV Reports
        self.f3 = ctk.CTkFrame(self.file_frame, height=50)
        self.f3.pack(pady=5, fill="x")
        ctk.CTkButton(self.f3, text="📑 Browse Report CSVs", command=self.browse_reports, width=220).pack(side="left", padx=15, pady=10)
        self.lbl_reports_path = ctk.CTkLabel(self.f3, text="0 files selected", text_color="gray")
        self.lbl_reports_path.pack(side="left", padx=10)

        # PREVIOUS REPORT
        self.f4 = ctk.CTkFrame(self.file_frame, height=50)
        self.f4.pack(pady=5, fill="x")
        ctk.CTkButton(self.f4, text="📊 Browse Previous Report (Optional)", command=self.browse_prev, width=220, fg_color="#e67e22", hover_color="#d35400").pack(side="left", padx=15, pady=10)
        self.lbl_prev_path = ctk.CTkLabel(self.f4, text="No file selected (Comparison skipped)", text_color="gray")
        self.lbl_prev_path.pack(side="left", padx=10)

        # --- EMAIL MANAGEMENT SECTION ---
        self.email_container = ctk.CTkFrame(self)
        self.email_container.pack(pady=15, padx=20, fill="both", expand=True)

        ctk.CTkLabel(self.email_container, text="Recipients List", font=ctk.CTkFont(weight="bold")).pack(pady=5)

        self.listbox_frame = ctk.CTkFrame(self.email_container)
        self.listbox_frame.pack(padx=15, pady=5, fill="both", expand=True)
        
        self.email_listbox = tk.Listbox(self.listbox_frame, bg="#2b2b2b", fg="#2ecc71", 
                                        selectbackground="#3498db", borderwidth=0, highlightthickness=0, font=("Arial", 11))
        self.email_listbox.pack(side="left", fill="both", expand=True, padx=5, pady=5)

        self.email_controls = ctk.CTkFrame(self.email_container, fg_color="transparent")
        self.email_controls.pack(pady=10, padx=15, fill="x")

        self.entry_email = ctk.CTkEntry(self.email_controls, placeholder_text="Enter email address...", width=300)
        self.entry_email.pack(side="left", padx=(0, 10))

        ctk.CTkButton(self.email_controls, text="Add To", fg_color="#27ae60", hover_color="#2ecc71", width=80, command=self.add_to).pack(side="left", padx=5)
        ctk.CTkButton(self.email_controls, text="Add CC", fg_color="#2980b9", hover_color="#3498db", width=80, command=self.add_cc).pack(side="left", padx=5)
        ctk.CTkButton(self.email_controls, text="🗑️ Delete", fg_color="#c0392b", hover_color="#e74c3c", width=80, command=self.delete_email).pack(side="right", padx=5)

        # --- PROGRESS & STATUS ---
        self.lbl_status = ctk.CTkLabel(self, text="0% - Ready to Process", text_color="white")
        self.lbl_status.pack(pady=(10, 0))
        
        self.progress_bar = ctk.CTkProgressBar(self, width=600)
        self.progress_bar.pack(pady=5)
        self.progress_bar.set(0)

        # --- ACTION BUTTONS ---
        self.action_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.action_frame.pack(pady=15)

        self.btn_save_only = ctk.CTkButton(self.action_frame, text="💾 GENERATE EXCEL ONLY", font=ctk.CTkFont(weight="bold"), 
                                           height=40, fg_color="#8e44ad", hover_color="#9b59b6", command=lambda: self.start_processing(send_email=False))
        self.btn_save_only.pack(side="left", padx=10)

        self.btn_process_email = ctk.CTkButton(self.action_frame, text="📧 PROCESS & SEND EMAIL", font=ctk.CTkFont(weight="bold"), 
                                               height=40, fg_color="#2980b9", hover_color="#3498db", command=lambda: self.start_processing(send_email=True))
        self.btn_process_email.pack(side="left", padx=10)

    # --- EMAIL UI FUNCTIONS ---
    def add_to(self):
        email = self.entry_email.get().strip()
        if email:
            self.email_listbox.insert(tk.END, f"[TO]  {email}")
            self.entry_email.delete(0, tk.END)

    def add_cc(self):
        email = self.entry_email.get().strip()
        if email:
            self.email_listbox.insert(tk.END, f"[CC]  {email}")
            self.entry_email.delete(0, tk.END)

    def delete_email(self):
        selected = self.email_listbox.curselection()
        if selected:
            self.email_listbox.delete(selected[0])

    # --- FILE BROWSE FUNCTIONS ---
    def browse_target(self):
        self.target_file = filedialog.askopenfilename(title="Select Target List", filetypes=[("Excel", "*.xlsx *.xls")])
        if self.target_file: self.lbl_target_path.configure(text=os.path.basename(self.target_file), text_color="#2ecc71")

    def browse_master(self):
        self.master_file = filedialog.askopenfilename(title="Select YHR93", filetypes=[("Excel", "*.xlsx *.xls")])
        if self.master_file: self.lbl_master_path.configure(text=os.path.basename(self.master_file), text_color="#2ecc71")

    def browse_reports(self):
        files = filedialog.askopenfilenames(title="Select Reports", filetypes=[("CSV", "*.csv")])
        if files:
            self.report_files = list(files)
            self.lbl_reports_path.configure(text=f"{len(self.report_files)} files selected", text_color="#2ecc71")

    def browse_prev(self):
        self.prev_report_file = filedialog.askopenfilename(title="Select Previous Generated Excel", filetypes=[("Excel", "*.xlsx")])
        if self.prev_report_file: 
            self.lbl_prev_path.configure(text=os.path.basename(self.prev_report_file), text_color="#f39c12")

    # --- MAIN PROCESSING LOGIC ---
    def start_processing(self, send_email):
        if not self.target_file or not self.master_file or not self.report_files:
            messagebox.showwarning("Missing Files", "Please select at least Target List, YHR93, and CSV files before processing.")
            return

        if send_email and self.email_listbox.size() == 0:
            messagebox.showwarning("Missing Email", "Please add at least one email recipient to send the report.")
            return
        
        self.btn_save_only.configure(state="disabled")
        self.btn_process_email.configure(state="disabled")
        threading.Thread(target=self.process_data_logic, args=(send_email,), daemon=True).start()

    def process_data_logic(self, send_email):
        output_file = ""
        new_folder_name = ""
        try:
            self.update_status("Reading Excel files...", 0.1)
            target_df = pd.read_excel(self.target_file)
            master_df = pd.read_excel(self.master_file)

            col_A_target = target_df.columns[0]
            col_A_master = master_df.columns[0]
            
            target_df.rename(columns={col_A_target: 'Emp_ID'}, inplace=True)
            master_df.rename(columns={col_A_master: 'Emp_ID'}, inplace=True)
            master_df.columns = master_df.columns.str.strip()

            target_df['Emp_ID'] = pd.to_numeric(target_df['Emp_ID'], errors='coerce')
            target_ids = target_df['Emp_ID'].dropna().unique()
            master_df['Emp_ID'] = pd.to_numeric(master_df['Emp_ID'], errors='coerce')

            # --- SEPARATED EMPLOYEES LOGIC ---
            active_yhr93_ids = master_df['Emp_ID'].dropna().unique()
            missing_df = target_df[~target_df['Emp_ID'].isin(active_yhr93_ids)].copy()
            missing_df.rename(columns={'Emp_ID': 'Employee No'}, inplace=True)
            missing_df['Status / Remarks'] = "Missing in YHR93 (Possible Resignation / Superannuation / Terminated)"

            req_cols = [
                'Title', 'First Name', 'Last Name', 'Employee Status', 
                'Date of Joining Corporation', 'Date in Current Position', 'Company Code', 
                'Company Code Description', 'Personnel Area', 'Personnel Sub Area', 
                'Subgroup Code', 'Birth date'
            ]
            for col in req_cols:
                if col not in master_df.columns: master_df[col] = "" 

            master_df = master_df[['Emp_ID'] + req_cols].copy()
            master_df = master_df[master_df['Emp_ID'].isin(target_ids)]

            def assign_grade_group(code):
                a0_f = ['OA','OB','OC','OD','A0','AA','AB','AC','AD','AE','AF', 'A1']
                gh = ['AG','AH']
                if code in a0_f: return "A0-F"
                elif code in gh: return "G-H"
                return "not required"

            master_df['Grade Group'] = master_df['Subgroup Code'].apply(assign_grade_group)

            all_records = []
            total_files = len(self.report_files)
            
            for i, file in enumerate(self.report_files):
                self.update_status(f"Processing CSV {i+1} of {total_files}...", 0.1 + (0.4 * ((i+1)/total_files)))
                df = pd.read_csv(file, usecols=['User', 'Completion Date', 'Entity Title'])
                df['User'] = pd.to_numeric(df['User'], errors='coerce')
                df = df[df['User'].isin(target_ids)].copy()
                
                if not df.empty:
                    df['Year'] = pd.to_datetime(df['Completion Date'].str[:10], dayfirst=True, errors='coerce').dt.year
                    all_records.append(df[['User', 'Year']])

            self.update_status("Merging data and preparing calculations...", 0.6)
            if not all_records: raise ValueError("No matching records found in the CSV files.")

            combined_reports = pd.concat(all_records)
            yearly_pivot = combined_reports.groupby(['User', 'Year']).size().unstack(fill_value=0)
            
            year_cols = list(range(2019, 2027))
            for yr in year_cols:
                if yr not in yearly_pivot.columns: yearly_pivot[yr] = 0
            
            # CURRENT DATA DATAFRAME
            df_numeric = pd.merge(master_df, yearly_pivot.reset_index(), left_on='Emp_ID', right_on='User', how='left').fillna(0)
            df_numeric.rename(columns={'Emp_ID': 'Employee No'}, inplace=True)
            if 'User' in df_numeric.columns: df_numeric.drop(columns=['User'], inplace=True)
            df_numeric['Total Completed'] = df_numeric[year_cols].sum(axis=1)

            def check_tgt_num(row):
                if row['Grade Group'] == "A0-F" and row['Total Completed'] >= 130: return "Yes"
                if row['Grade Group'] == "G-H" and row['Total Completed'] >= 60: return "Yes"
                return ""
            df_numeric['Target Completed'] = df_numeric.apply(check_tgt_num, axis=1)

            # --- OLD DATA MERGE (SIDE-BY-SIDE LOGIC) ---
            has_prev = bool(self.prev_report_file)
            comp_df = pd.DataFrame() # Comparison placeholder
            
            if has_prev:
                self.update_status("Mapping Previous Report for Side-by-Side View...", 0.65)
                old_df = pd.read_excel(self.prev_report_file, sheet_name='Detailed_Data')
                old_df['Employee No'] = pd.to_numeric(old_df['Employee No'], errors='coerce')

                # Normalize old columns (in case they uploaded a file that already has "New" / "Old" headers)
                for yr in year_cols:
                    old_col = f"{yr} (New)" if f"{yr} (New)" in old_df.columns else yr
                    if old_col not in old_df.columns: old_df[old_col] = 0
                    old_df.rename(columns={old_col: f"{yr}_old_raw"}, inplace=True)
                
                tot_col = "Total Completed (New)" if "Total Completed (New)" in old_df.columns else "Total Completed"
                if tot_col not in old_df.columns: old_df[tot_col] = 0
                old_df.rename(columns={tot_col: "Total Completed_old_raw"}, inplace=True)
                
                tgt_col = "Target Completed (New)" if "Target Completed (New)" in old_df.columns else "Target Completed"
                if tgt_col not in old_df.columns: old_df[tgt_col] = ""
                old_df.rename(columns={tgt_col: "Target Completed_old_raw"}, inplace=True)

                # Merge Old and New
                merged = df_numeric.merge(old_df[['Employee No'] + [f"{yr}_old_raw" for yr in year_cols] + ["Total Completed_old_raw", "Target Completed_old_raw"]], on='Employee No', how='left')

                # Build ordered layout
                ordered_cols = ['Employee No'] + req_cols + ['Grade Group']
                for yr in year_cols:
                    merged[f"{yr} (Old)"] = merged[f"{yr}_old_raw"].fillna(0).astype(int)
                    merged[f"{yr} (New)"] = merged[yr].fillna(0).astype(int)
                    ordered_cols.extend([f"{yr} (Old)", f"{yr} (New)"])
                
                merged["Total Completed (Old)"] = merged["Total Completed_old_raw"].fillna(0).astype(int)
                merged["Total Completed (New)"] = merged["Total Completed"].fillna(0).astype(int)
                merged["Target Completed (Old)"] = merged["Target Completed_old_raw"].fillna("")
                merged["Target Completed (New)"] = merged["Target Completed"].fillna("")

                ordered_cols.extend(["Total Completed (Old)", "Total Completed (New)", "Target Completed (Old)", "Target Completed (New)"])
                final_df = merged[ordered_cols].copy()

                # Generate Overall Comparison Sheet Data
                comp_data = []
                for idx, grp in enumerate(['A0-F', 'G-H'], start=2):
                    old_tot = len(old_df[old_df['Grade Group'] == grp]) if 'Grade Group' in old_df.columns else "N/A"
                    old_ach = len(old_df[(old_df['Grade Group'] == grp) & (old_df['Target Completed_old_raw'] == 'Yes')]) if 'Target Completed_old_raw' in old_df.columns else "N/A"
                    
                    # Columns dynamically calculated for Excel formula
                    gg_col = get_column_letter(final_df.columns.get_loc('Grade Group') + 1)
                    tgt_col_new = get_column_letter(final_df.columns.get_loc('Target Completed (New)') + 1)
                    
                    comp_data.append({
                        'Grade Group': grp,
                        'Previous Total Employees': old_tot,
                        'Previous Target Achieved': old_ach,
                        'Current Total Employees': f'=COUNTIFS(Detailed_Data!{gg_col}:{gg_col}, "{grp}")',
                        'Current Target Achieved': f'=COUNTIFS(Detailed_Data!{gg_col}:{gg_col}, "{grp}", Detailed_Data!{tgt_col_new}:{tgt_col_new}, "Yes")',
                        'Growth in Achievers': f'=E{idx} - C{idx}' if old_ach != "N/A" else "N/A"
                    })
                comp_df = pd.DataFrame(comp_data)

            else:
                # STANDARD RUN (No previous file)
                ordered_cols = ['Employee No'] + req_cols + ['Grade Group'] + year_cols + ['Total Completed', 'Target Completed']
                final_df = df_numeric[ordered_cols].copy()

            # --- DYNAMIC FORMULA EMBEDDING (IN PYTHON) ---
            gg_col_let = get_column_letter(final_df.columns.get_loc('Grade Group') + 1)
            
            if has_prev:
                tot_new_col_let = get_column_letter(final_df.columns.get_loc('Total Completed (New)') + 1)
                for r_idx in range(len(final_df)):
                    row_num = r_idx + 2
                    # Sum format: =P2+R2+T2...
                    sum_parts = [f"{get_column_letter(final_df.columns.get_loc(f'{yr} (New)')+1)}{row_num}" for yr in year_cols]
                    final_df.loc[r_idx, 'Total Completed (New)'] = "=" + "+".join(sum_parts)
                    final_df.loc[r_idx, 'Target Completed (New)'] = f'=IF(AND({gg_col_let}{row_num}="A0-F", {tot_new_col_let}{row_num}>=130), "Yes", IF(AND({gg_col_let}{row_num}="G-H", {tot_new_col_let}{row_num}>=60), "Yes", ""))'
            else:
                tot_col_let = get_column_letter(final_df.columns.get_loc('Total Completed') + 1)
                start_yr = get_column_letter(final_df.columns.get_loc(year_cols[0]) + 1)
                end_yr = get_column_letter(final_df.columns.get_loc(year_cols[-1]) + 1)
                for r_idx in range(len(final_df)):
                    row_num = r_idx + 2
                    final_df.loc[r_idx, 'Total Completed'] = f'=SUM({start_yr}{row_num}:{end_yr}{row_num})'
                    final_df.loc[r_idx, 'Target Completed'] = f'=IF(AND({gg_col_let}{row_num}="A0-F", {tot_col_let}{row_num}>=130), "Yes", IF(AND({gg_col_let}{row_num}="G-H", {tot_col_let}{row_num}>=60), "Yes", ""))'

            # --- SUMMARY ANALYSIS SHEET ---
            summary_base = final_df[final_df['Grade Group'] != 'not required'][['Company Code Description', 'Grade Group']].drop_duplicates().sort_values(by=['Company Code Description', 'Grade Group'])
            
            cc_col_let = get_column_letter(final_df.columns.get_loc('Company Code Description') + 1)
            tgt_col_name = "Target Completed (New)" if has_prev else "Target Completed"
            tgt_col_let = get_column_letter(final_df.columns.get_loc(tgt_col_name) + 1)

            sum_total, sum_achieved, sum_compliance = [], [], []
            for row_num in range(2, len(summary_base) + 2):
                sum_total.append(f'=COUNTIFS(Detailed_Data!{cc_col_let}:{cc_col_let}, A{row_num}, Detailed_Data!{gg_col_let}:{gg_col_let}, B{row_num})')
                sum_achieved.append(f'=COUNTIFS(Detailed_Data!{cc_col_let}:{cc_col_let}, A{row_num}, Detailed_Data!{gg_col_let}:{gg_col_let}, B{row_num}, Detailed_Data!{tgt_col_let}:{tgt_col_let}, "Yes")')
                sum_compliance.append(f'=IFERROR(D{row_num}/C{row_num}, 0)')

            summary_base['Total Employees'] = sum_total
            summary_base['Achieved Targets'] = sum_achieved
            summary_base['Compliance %'] = sum_compliance

            # --- FOLDER CREATION & EXCEL SAVING ---
            self.update_status("Creating Folder and Main Output...", 0.8)
            timestamp_str = datetime.now().strftime('%d-%b-%Y_%H-%M-%S')
            current_folder = os.getcwd()
            
            new_folder_name = f"Processed_Reports_{timestamp_str}"
            new_folder_path = os.path.join(current_folder, new_folder_name)
            os.makedirs(new_folder_path, exist_ok=True)

            output_file = os.path.join(new_folder_path, f"IOCL_Compliance_{timestamp_str}.xlsx")

            with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
                final_df.to_excel(writer, sheet_name='Detailed_Data', index=False)
                if has_prev: comp_df.to_excel(writer, sheet_name='Overall_Comparison', index=False)
                summary_base.to_excel(writer, sheet_name='Summary_Analysis', index=False)
                missing_df.to_excel(writer, sheet_name='Separated_Employees', index=False)
                
                workbook = writer.book
                
                # --- APPLY YELLOW HIGHLIGHTS TO DETAILED_DATA ---
                if has_prev:
                    ws_det = workbook['Detailed_Data']
                    yellow_fill = PatternFill(start_color='FFFF00', end_color='FFFF00', fill_type='solid')
                    
                    for r_idx in range(len(merged)):
                        excel_row = r_idx + 2
                        
                        # Years comparison
                        for yr in year_cols:
                            if merged.loc[r_idx, f"{yr} (Old)"] != merged.loc[r_idx, f"{yr} (New)"]:
                                col_idx = final_df.columns.get_loc(f"{yr} (New)") + 1
                                ws_det.cell(row=excel_row, column=col_idx).fill = yellow_fill
                        
                        # Total comparison
                        if merged.loc[r_idx, "Total Completed (Old)"] != merged.loc[r_idx, "Total Completed (New)"]:
                            col_idx = final_df.columns.get_loc("Total Completed (New)") + 1
                            ws_det.cell(row=excel_row, column=col_idx).fill = yellow_fill

                        # Target comparison
                        if merged.loc[r_idx, "Target Completed (Old)"] != merged.loc[r_idx, "Target Completed (New)"]:
                            col_idx = final_df.columns.get_loc("Target Completed (New)") + 1
                            ws_det.cell(row=excel_row, column=col_idx).fill = yellow_fill

                # --- CHART & SUMMARY FORMATTING ---
                ws_summary = writer.sheets['Summary_Analysis']
                for row in range(2, len(summary_base) + 2): ws_summary[f'E{row}'].number_format = '0.00%'

                chart = BarChart()
                chart.type = "col" 
                chart.style = 11   
                chart.title = "Refinery & Grade-wise Compliance %"
                chart.y_axis.title = "Compliance %"
                chart.y_axis.number_format = '0%' 
                
                data = Reference(ws_summary, min_col=5, min_row=1, max_row=len(summary_base)+1)
                cats = Reference(ws_summary, min_col=1, min_row=2, max_row=len(summary_base)+1)
                chart.add_data(data, titles_from_data=True)
                chart.set_categories(cats)
                chart.width, chart.height = 18, 8  
                ws_summary.add_chart(chart, "G2")

                ws_form = workbook.create_sheet("Embedded_Formulas")
                ws_form['A1'] = "A0-F Compliance Check"
                ws_form['B1'] = '=IFERROR(SUMIF(Summary_Analysis!B:B,"A0-F",Summary_Analysis!D:D)/SUMIF(Summary_Analysis!B:B,"A0-F",Summary_Analysis!C:C), 0)'
                ws_form['B1'].number_format = '0.00%'
                
                ws_form['A2'] = "G-H Compliance Check"
                ws_form['B2'] = '=IFERROR(SUMIF(Summary_Analysis!B:B,"G-H",Summary_Analysis!D:D)/SUMIF(Summary_Analysis!B:B,"G-H",Summary_Analysis!C:C), 0)'
                ws_form['B2'].number_format = '0.00%'

            # --- AUTO-CLEANUP ---
            self.update_status("Moving old CSV files to the new folder...", 0.90)
            for csv_path in self.report_files:
                try: shutil.move(csv_path, os.path.join(new_folder_path, os.path.basename(csv_path)))
                except Exception as e: print(f"Failed to move {csv_path}: {e}")

            # --- OUTLOOK EMAIL ---
            if send_email:
                self.update_status("Opening Outlook and Sending Email...", 0.95)
                to_list, cc_list = [], []
                
                for item in self.email_listbox.get(0, tk.END):
                    if item.startswith("[TO]"): to_list.append(item.replace("[TO]  ", ""))
                    elif item.startswith("[CC]"): cc_list.append(item.replace("[CC]  ", ""))
                
                try:
                    outlook = win32.Dispatch('outlook.application')
                    mail = outlook.CreateItem(0)
                    mail.To = ";".join(to_list)
                    if cc_list: mail.CC = ";".join(cc_list)
                    mail.Subject = f'SwadhyayaNXT Compliance Report 2025-26 - {timestamp_str}'
                    
                    body = "Dear Sir/Madam,\n\nPlease find attached the latest SwadhyayaNXT Compliance Report 2025-26 Analysis."
                    if has_prev:
                        body += "\n\nThe 'Detailed_Data' sheet contains a side-by-side comparison with the previous report, highlighting the latest progress in yellow."
                    body += "\n\nRegards,\nCompliance Automator"
                    
                    mail.Body = body
                    mail.Attachments.Add(os.path.abspath(output_file))
                        
                    mail.Send()
                    self.update_status("100% - Email Sent Successfully", 1.0)
                    messagebox.showinfo("Success", f"Report Generated, Organized and Emailed Successfully!\n\nCheck folder:\n{new_folder_name}")
                except Exception as e:
                    raise Exception(f"Excel generated, but failed to send email via Outlook.\nError: {e}")
            else:
                self.update_status("100% - Process Complete", 1.0)
                messagebox.showinfo("Success", f"Report and Charts Generated Successfully!\n\nCheck folder:\n{new_folder_name}")

        except Exception as e:
            self.update_status("Error occurred!", 0)
            messagebox.showerror("Error", str(e))
        finally:
            self.btn_save_only.configure(state="normal")
            self.btn_process_email.configure(state="normal")

    def update_status(self, text, progress):
        self.lbl_status.configure(text=text)
        self.progress_bar.set(progress)

if __name__ == "__main__":
    app = IOCLComplianceApp()
    app.mainloop()