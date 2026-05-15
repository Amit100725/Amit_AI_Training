"""
╔══════════════════════════════════════════════════════════════════════╗
║         IOCL L&D — Unified Toolkit  v1.0                           ║
║         Amit Raj · Manager (L&D) · Refineries HQ, Noida            ║
╠══════════════════════════════════════════════════════════════════════╣
║  TAB 1 — MIS Copilot Tool   (5 sub-tabs)                           ║
║  TAB 2 — PDF & Image Toolkit (Merge + Split + Copilot OCR)         ║
║  TAB 3 — Feedback Analyser  (Copilot sentiment)                    ║
║  TAB 4 — Email ID Extractor                                         ║
║  TAB 5 — More Tools         (Nameplate, YHR93, EPMS, ML, Excel)    ║
╠══════════════════════════════════════════════════════════════════════╣
║  Install:                                                           ║
║    pip install customtkinter pandas openpyxl pywin32 pymupdf Pillow ║
║                                                                      ║
║  Build .exe:                                                        ║
║    pip install pyinstaller                                          ║
║    pyinstaller --onefile --windowed --name "IOCL_Toolkit"           ║
║                --hidden-import customtkinter                        ║
║                IOCL_Toolkit.py                                      ║
╚══════════════════════════════════════════════════════════════════════╝
"""

import os, re, io, sys, json, struct, shutil, calendar, subprocess
import tempfile, threading, webbrowser
from datetime import datetime, timedelta
from pathlib import Path

import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import customtkinter as ctk

# ── optional heavy deps ───────────────────────────────────────────────
try:
    import pandas as pd
    PANDAS_OK = True
except ImportError:
    PANDAS_OK = False

try:
    from openpyxl import Workbook, load_workbook
    from openpyxl.styles import PatternFill, Font, Alignment
    from openpyxl.utils import get_column_letter
    OPXL_OK = True
except ImportError:
    OPXL_OK = False

try:
    import fitz
    FITZ_OK = True
except ImportError:
    FITZ_OK = False

try:
    from PIL import Image as PILImage, ImageOps
    PIL_OK = True
except ImportError:
    PIL_OK = False

try:
    import win32com.client
    WIN32_OK = True
except ImportError:
    WIN32_OK = False

try:
    import win32clipboard
    CLIP_OK = True
except ImportError:
    CLIP_OK = False

# ══════════════════════════════════════════════════════════════════════
# GLOBAL CONFIG  —  paths, URLs, colours
# ══════════════════════════════════════════════════════════════════════
APPDATA_DIR = Path(os.environ.get("APPDATA", Path.home())) / "IOCL_Toolkit"
APPDATA_DIR.mkdir(parents=True, exist_ok=True)
CFG_FILE = APPDATA_DIR / "config.json"

COPILOT_URL = "https://m365.cloud.microsoft/chat/"
EDGE_EXE    = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"

ONEDRIVE_SAVE = Path.home() / "OneDrive - Indian Oil Corporation Limited" / "Desktop" / "MIS_Using_Copilot"

def get_save_dir():
    if ONEDRIVE_SAVE.parent.exists():
        ONEDRIVE_SAVE.mkdir(parents=True, exist_ok=True)
        return str(ONEDRIVE_SAVE)
    dl = Path.home() / "Downloads"
    dl.mkdir(exist_ok=True)
    return str(dl)

def open_copilot():
    if os.path.isfile(EDGE_EXE):
        subprocess.Popen([EDGE_EXE, COPILOT_URL])
    else:
        webbrowser.open(COPILOT_URL)

def open_save_folder():
    d = get_save_dir()
    subprocess.Popen(f'explorer "{d}"')

def load_config():
    if CFG_FILE.exists():
        try: return json.loads(CFG_FILE.read_text(encoding="utf-8"))
        except: pass
    return {}

def save_config(cfg):
    CFG_FILE.write_text(json.dumps(cfg, indent=2), encoding="utf-8")

def get_clipboard_files():
    if not CLIP_OK: return []
    paths = []
    try:
        win32clipboard.OpenClipboard()
        if win32clipboard.IsClipboardFormatAvailable(15):
            raw = win32clipboard.GetClipboardData(15)
            if isinstance(raw, (list, tuple)):
                paths = [str(p) for p in raw if str(p).strip()]
            elif isinstance(raw, bytes):
                off = struct.unpack_from("<I", raw, 0)[0]
                pay = raw[off:]
                try: txt = pay.decode("utf-16-le")
                except: txt = pay.decode("utf-8", errors="ignore")
                paths = [p.strip() for p in txt.split(chr(0)) if p.strip()]
        win32clipboard.CloseClipboard()
    except:
        try: win32clipboard.CloseClipboard()
        except: pass
    return [p for p in paths if os.path.isfile(p)]

# ── Colours ──────────────────────────────────────────────────────────
C = dict(
    bg="#121417", card="#1c232b", entry_border="#2e3b4e",
    blue="#0078D4", blue2="#2E5090", green="#27ae60",
    purple="#5a4fcf", orange="#E87722", red="#C0392B",
    text="#d1d8e0", muted="#8a95a5", accent="#00A8FF",
    navy="#1B2A6B"
)

# ── CTk helpers ───────────────────────────────────────────────────────
def mk_card(parent, **kw):
    return ctk.CTkFrame(parent, fg_color=C["card"], corner_radius=12,
                        border_width=1, border_color=C["entry_border"], **kw)

def mk_btn(parent, text, color, hover, cmd, w=None, h=36, bold=True, **kw):
    kw.setdefault("font", ("Segoe UI", 11, "bold" if bold else "normal"))
    return ctk.CTkButton(parent, text=text, fg_color=color,
                         hover_color=hover, width=w or 0, height=h,
                         command=cmd, **kw)

def mk_lbl(parent, text, size=11, bold=False, color=None, **kw):
    return ctk.CTkLabel(parent, text=text,
                        font=("Segoe UI", size, "bold" if bold else "normal"),
                        text_color=color or C["text"], **kw)

def mk_entry(parent, var, placeholder="", w=None, **kw):
    return ctk.CTkEntry(parent, textvariable=var,
                        placeholder_text=placeholder,
                        font=("Segoe UI", 11), height=36,
                        width=w or 0, border_color=C["entry_border"], **kw)

# ══════════════════════════════════════════════════════════════════════
# ░░░░░░░░░░░  TAB 1 — MIS COPILOT TOOL  ░░░░░░░░░░░░░░░░░░░░░░░░░░░░
# ══════════════════════════════════════════════════════════════════════

_KNOWN_SHEETS = {'rhq','gr','br','jr','hr','mr','pr','pdr','dr','aod',
                 'bgr','ima','pdrc','prpc'}

MIS_CATEGORIES = {
    "Safety / PSM / HSSE":
        "Safety, PSM, HSSE, Fire Safety, Emergency Response, HAZOP, LOTO, "
        "Permit to Work, Mock Drill, Risk Assessment, Incident Investigation",
    "AI / Digital / Technology":
        "Artificial Intelligence, Machine Learning, Data Analytics, Python, "
        "Digital Transformation, Automation, Cybersecurity, SAP, ERP, Industry 4.0, SRIJAN",
    "Behavioural / Leadership":
        "Leadership, Communication, Team Building, Behavioural Skills, "
        "Motivation, Emotional Intelligence, Stress Management, Soft Skills",
    "Technical / Engineering":
        "Mechanical, Electrical, Instrumentation, Process, Operations, "
        "Maintenance, Inspection, Refinery Operations, Statutory Compliance",
    "Sustainability / Environment":
        "Sustainability, Environment, ESG, Energy Conservation, Carbon Footprint, "
        "Net Zero, Climate Change, Waste Management, ISO 14001",
    "Full Categorisation  (all domains)": None,
    "Year-on-Year Comparison  (2+ files)": "yoy",
    "Custom  (type your own topic)": "custom",
}

# ── Date helpers ─────────────────────────────────────────────────────
def _is_valid(y,m,d):
    try: return 1<=m<=12 and 1<=d<=calendar.monthrange(y,m)[1]
    except: return False

def _norm_yr(y):
    if 0<=y<=49: return 2000+y
    if 50<=y<=99: return 1900+y
    return y

def _serial(v):
    try: return datetime(1899,12,30)+timedelta(days=float(v))
    except: return None

def _uniq(seq):
    seen,out=[],[]
    for x in seq:
        if x is None: continue
        k=x.date() if isinstance(x,(datetime,)) else x
        if k not in seen: seen.append(k); out.append(x)
    return out

def _triplet(s):
    m=re.match(r"^\s*(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})\s*$",s)
    if not m: return None,None
    a,b,c=int(m.group(1)),int(m.group(2)),int(m.group(3)); c=_norm_yr(c)
    return (datetime(c,b,a) if _is_valid(c,b,a) else None,
            datetime(c,a,b) if _is_valid(c,a,b) else None)

def _cands(v):
    if PANDAS_OK:
        import pandas as pd_local
        if v is None or (isinstance(v,float) and pd_local.isna(v)) or (isinstance(v,str) and not v.strip()): return [],None
        if isinstance(v,(pd_local.Timestamp,datetime)): return [pd_local.to_datetime(v)],0
    if isinstance(v,(int,float)):
        d=_serial(v)
        if d: return [d],0 if PANDAS_OK else [d],0
    s=str(v).strip().replace("\u200f"," ")
    s=re.sub(r"\s+\d{1,2}:\d{2}.*$","",s)
    sn=re.sub(r"[./]","-",s)
    cds,di=[],None
    dm,mm=_triplet(sn)
    if dm: cds.append(dm)
    if mm and (not dm or mm.date()!=dm.date()): cds.append(mm)
    if dm: di=0
    return cds,di

def _best(fv,tv):
    fc,fi=_cands(fv); tc,ti=_cands(tv)
    fd=fc[fi] if fc and fi is not None else None
    td=tc[ti] if tc and ti is not None else None
    if not fc and not tc: return None,None
    if not fc: return None,td
    if not tc: return fd,None
    if fd and td and fd<=td: return fd,td
    return fd,td

def clean_dates(fv,tv):
    f,t=_best(fv,tv)
    fmt=lambda d: d.strftime("%d-%m-%Y") if d else ""
    return fmt(f),fmt(t)

def mis_ref(name):
    n=os.path.splitext(name)[0]
    m=re.search(r"Training\s*MIS\s*[-\u2013]\s*([A-Za-z]{3,9}['\u2019]?\s*\d{2,4})",n,re.I)
    if m: return m.group(1).strip()
    m=re.search(r"MIS[_\-\s]+([A-Za-z]{3,9})[_\-\s]+(\d{4})",n,re.I)
    if m: return f"{m.group(1)} {m.group(2)}"
    return n[:30]

def extract_mis_file(path):
    if not OPXL_OK or not PANDAS_OK: return []
    import pandas as pd_local, openpyxl as ox
    wb=ox.load_workbook(path,read_only=True,data_only=True)
    sheets=[n for n in wb.sheetnames if n.strip().lower() in _KNOWN_SHEETS]
    if not sheets:
        sheets=[n for n in wb.sheetnames
                if not any(x in n.lower() for x in ['summary','suggestion','ref division'])]
    wb.close()
    ref=mis_ref(os.path.basename(path))
    rows=[]
    for sh in sheets:
        try:
            df=pd_local.read_excel(path,sheet_name=sh,header=None,
                                   dtype={2:object,3:object},engine="openpyxl")
            top,cap,sk="Unknown",False,False
            for i in range(len(df)):
                rv=str(df.iloc[i,0]).strip().lower()
                if rv in ["s. no.","s.no","s.no.","sno","s no"]:
                    for j in range(1,6):
                        if i-j>=0:
                            ab=str(df.iloc[i-j,0]).strip()
                            if ab and ab.lower() not in("nan",""):
                                if any(k in ab.lower() for k in
                                       ["in-house","external","safety","first aid",
                                        "inhouse","in house","outbound","online"]):
                                    top=ab; break
                    cap=True; sk=True; continue
                if sk: sk=False; continue
                if not cap: continue
                pn=str(df.iloc[i,1]).strip() if len(df.columns)>1 else ""
                if not pn or pn.lower() in["nan","nil","programme","program","total",""]: continue
                if pn.replace(".","").isdigit(): continue
                fr,to_d=clean_dates(df.iloc[i,2] if len(df.columns)>2 else None,
                                    df.iloc[i,3] if len(df.columns)>3 else None)
                try:
                    dy=float(df.iloc[i,4]) if len(df.columns)>4 and pd_local.notna(df.iloc[i,4]) else 0
                    ex=int(float(df.iloc[i,5])) if len(df.columns)>5 and pd_local.notna(df.iloc[i,5]) else 0
                    nx=int(float(df.iloc[i,6])) if len(df.columns)>6 and pd_local.notna(df.iloc[i,6]) else 0
                    tp=ex+nx
                    md=float(df.iloc[i,8]) if len(df.columns)>8 and pd_local.notna(df.iloc[i,8]) else round(dy*tp,2)
                except(ValueError,TypeError): continue
                rows.append({"Name of the Program":pn,"From":fr,"To":to_d,
                             "No. of Program Days":dy,"Executives":ex,
                             "Non Executives":nx,"Total Participants":tp,
                             "Total Mandays":md,"Type of Program":top,
                             "MIS Report Reference":ref,"Unit":sh})
        except Exception: pass
    return rows

def consolidate_mis(paths):
    all_rows=[]
    for p in paths: all_rows.extend(extract_mis_file(p))
    import pandas as pd_local
    return pd_local.DataFrame(all_rows)

def save_mis(df, label="MIS"):
    save_dir=get_save_dir()
    ts=datetime.now().strftime("%Y%m%d_%H%M%S")
    out=os.path.join(save_dir,f"{label}_{ts}.xlsx")
    df2=df.copy(); df2.insert(0,"S. No.",range(1,len(df2)+1))
    wb=Workbook(); ws=wb.active; ws.title="Compiled MIS Data"
    hf=PatternFill(start_color="1F3864",end_color="1F3864",fill_type="solid")
    af=PatternFill(start_color="EEF2FA",end_color="EEF2FA",fill_type="solid")
    for ci,h in enumerate(df2.columns,1):
        c=ws.cell(1,ci,h); c.fill=hf
        c.font=Font(bold=True,color="FFFFFF",size=11)
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    for ri,(_,row) in enumerate(df2.iterrows(),2):
        for ci,v in enumerate(row,1):
            c=ws.cell(ri,ci,v)
            if ri%2==0: c.fill=af
    for ci in range(1,len(df2.columns)+1):
        ml=max((len(str(ws.cell(r,ci).value or "")) for r in range(1,min(len(df2)+2,50))),default=10)
        ws.column_dimensions[get_column_letter(ci)].width=min(ml+2,40)
    ws.freeze_panes="A2"; wb.save(out); return out

def build_mis_prompt(file_names, cat_key, custom_text=""):
    kw=MIS_CATEGORIES.get(cat_key)
    files_str="\n".join(f"  • {n}" for n in file_names)
    n_files=len(file_names)
    if kw=="custom":
        if not custom_text.strip(): return "(Type your topic — prompt will appear here)"
        task=f"Identify ALL training programmes related to: {custom_text.strip()}.\nUse CONTEXTUAL understanding."
    elif kw=="yoy":
        task=("Perform a YEAR-ON-YEAR COMPARISON across all uploaded files.\n"
              "Compare: Total Programmes | Exec Participants | Non-Exec | Total | Mandays.\n"
              "Also compare unit-wise and identify which units improved most.")
    elif kw is None:
        task=("Categorise EVERY training programme into one of these domains:\n"
              "  Safety/PSM | AI/Digital | Behavioural | Technical | "
              "Sustainability | Legal/Compliance | Management | Other\n"
              "Add a new column 'Domain'. Every row must get a domain.")
    else:
        task=f"Identify ALL training programmes related to: {kw}.\nUse CONTEXTUAL understanding. Include ALL matching rows."
    multi_note=f"\nNote: I am uploading {n_files} files — treat each as a separate period.\n" if n_files>1 else ""
    return (f"I am uploading the following consolidated training MIS Excel file(s) "
            f"for IndianOil Refineries Division "
            f"(units: RHQ, GR, BR, JR, HR, MR, PR, PDR, DR, BGR, IMA):\n"
            f"{files_str}\n{multi_note}\nTask: {task}\n\n"
            f"At the end provide a summary:\n• Total programmes\n• Total Exec/Non-Exec/Total Participants/Mandays\n• Unit-wise count\n\n"
            f"IMPORTANT: Generate output as a DOWNLOADABLE EXCEL FILE.\n"
            f"  Sheet 1 — Filtered/Categorised Data\n  Sheet 2 — Summary by Unit")

# ── Shared CopilotSection widget (for MIS tabs) ──────────────────────
class CopilotSection(ctk.CTkFrame):
    def __init__(self, parent, file_names_fn, **kw):
        super().__init__(parent, fg_color="transparent", **kw)
        self._file_names_fn=file_names_fn
        self._cat_var=tk.StringVar(value=list(MIS_CATEGORIES.keys())[0])
        self._custom_var=tk.StringVar()
        self._build()

    def _build(self):
        ctk.CTkFrame(self,fg_color=C["entry_border"],height=1).pack(fill="x",pady=(8,12))
        mk_lbl(self,"What do you want Copilot to find?",size=12,bold=True).pack(anchor="w",padx=4,pady=(0,6))
        self.cat_menu=ctk.CTkOptionMenu(self,values=list(MIS_CATEGORIES.keys()),
            variable=self._cat_var,command=self._on_change,
            fg_color=C["card"],button_color=C["blue2"],
            button_hover_color=C["blue"],font=("Segoe UI",11),height=38)
        self.cat_menu.pack(fill="x",padx=4,pady=(0,6))
        self.custom_frame=ctk.CTkFrame(self,fg_color="transparent")
        self.custom_entry=mk_entry(self.custom_frame,self._custom_var,
                                   placeholder="e.g.  first aid, crane operation...")
        self.custom_entry.pack(fill="x")
        self.custom_entry.bind("<KeyRelease>",lambda e:self._refresh())
        mk_lbl(self,"Prompt preview:",size=10,color=C["muted"]).pack(anchor="w",padx=4,pady=(4,2))
        pf=ctk.CTkFrame(self,fg_color="#0f1215",corner_radius=8)
        pf.pack(fill="both",expand=True,padx=4,pady=(0,10))
        self.preview=ctk.CTkTextbox(pf,font=("Consolas",9),fg_color="#0f1215",
                                    text_color=C["text"],wrap="word",height=120)
        self.preview.pack(fill="both",expand=True,padx=6,pady=6)
        br=ctk.CTkFrame(self,fg_color="transparent")
        br.pack(fill="x",padx=4)
        mk_btn(br,"Open Copilot",C["blue"],"#005A9E",open_copilot,w=150).pack(side="left",padx=(0,8))
        mk_btn(br,"Copy Prompt",C["green"],"#219653",self._copy,w=140).pack(side="left",padx=(0,8))
        mk_btn(br,"Open Save Folder",C["blue2"],"#1F3864",open_save_folder,w=160).pack(side="left")
        self._refresh()

    def _on_change(self,_):
        if MIS_CATEGORIES.get(self._cat_var.get())=="custom":
            self.custom_frame.pack(fill="x",padx=4,pady=(0,6))
        else: self.custom_frame.pack_forget()
        self._refresh()

    def _refresh(self):
        fnames=self._file_names_fn()
        prompt=build_mis_prompt(fnames,self._cat_var.get(),self._custom_var.get())
        self.preview.configure(state="normal")
        self.preview.delete("1.0","end")
        self.preview.insert("end",prompt)
        self.preview.configure(state="disabled")

    def refresh(self): self._refresh()

    def _copy(self):
        fnames=self._file_names_fn()
        if not fnames:
            messagebox.showwarning("No File","Please load a file first.")
            return
        prompt=build_mis_prompt(fnames,self._cat_var.get(),self._custom_var.get())
        if "(Type your topic" in prompt:
            messagebox.showwarning("Type a Topic","Please type your topic.")
            return
        self.clipboard_clear(); self.clipboard_append(prompt); self.update()
        messagebox.showinfo("Copied!","Prompt copied!\n\nIn Copilot:\n1. Click + → attach recent file\n2. Paste prompt (Ctrl+V)\n3. Press Enter")

class MISFileListBox(ctk.CTkFrame):
    def __init__(self,parent,accept_ext=(".xlsx",".xls"),**kw):
        super().__init__(parent,fg_color=C["card"],corner_radius=8,**kw)
        self._files=[]; self._ext=accept_ext; self._build()
    def _build(self):
        self.lb=tk.Listbox(self,bg="#0f1215",fg="#2ecc71",font=("Consolas",10),
                           selectmode="single",borderwidth=0,highlightthickness=0,
                           relief="flat",height=6)
        self.lb.pack(fill="both",expand=True,padx=6,pady=6)
        br=ctk.CTkFrame(self,fg_color="transparent")
        br.pack(fill="x",padx=6,pady=(0,6))
        mk_btn(br,"Add Files",C["green"],"#219653",self._add,w=120,h=30).pack(side="left",padx=(0,6))
        mk_btn(br,"Paste Ctrl+V",C["purple"],"#3d34a8",self._paste,w=130,h=30).pack(side="left",padx=(0,6))
        mk_btn(br,"Remove",C["red"],"#922B21",self._remove,w=100,h=30).pack(side="left")
    def _add(self):
        paths=filedialog.askopenfilenames(title="Select Excel File(s)",
                                          filetypes=[("Excel","*.xlsx *.xls")])
        for p in paths:
            if p not in self._files and p.lower().endswith(self._ext):
                self._files.append(p); self.lb.insert("end",f"  {os.path.basename(p)}")
    def _paste(self):
        files=get_clipboard_files()
        xlsx=[f for f in files if f.lower().endswith(self._ext)]
        if not xlsx:
            messagebox.showinfo("Nothing to Paste","No Excel file on clipboard.\n1. Click file → Ctrl+C → Ctrl+V here")
            return
        for p in xlsx:
            if p not in self._files: self._files.append(p); self.lb.insert("end",f"  {os.path.basename(p)}")
    def _remove(self):
        sel=self.lb.curselection()
        if sel: self._files.pop(sel[0]); self.lb.delete(sel[0])
    def get_files(self): return list(self._files)
    def get_names(self): return [os.path.basename(f) for f in self._files]

# ── MIS Sub-Tabs ─────────────────────────────────────────────────────
class MISTab1(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color="transparent")
        self._path=tk.StringVar(); self._build()
    def _build(self):
        mk_lbl(self,"Already have a consolidated MIS Excel file?  Load it and send to Copilot.",
               size=11,color=C["muted"]).pack(anchor="w",padx=4,pady=(12,10))
        card=mk_card(self); card.pack(fill="x",padx=4,pady=(0,10))
        mk_lbl(card,"Select consolidated MIS file:",size=11,bold=True).pack(anchor="w",padx=12,pady=(10,4))
        row=ctk.CTkFrame(card,fg_color="transparent"); row.pack(fill="x",padx=12,pady=(0,6))
        mk_entry(row,self._path,placeholder="File path...").pack(side="left",fill="x",expand=True,padx=(0,8))
        mk_btn(row,"Browse",C["blue"],"#005A9E",self._browse,w=100,h=36).pack(side="left",padx=(0,6))
        mk_btn(row,"Paste  Ctrl+V",C["purple"],"#3d34a8",self._paste,w=130,h=36).pack(side="left")
        self.status=mk_lbl(card,"",size=10,color=C["muted"]); self.status.pack(anchor="w",padx=12,pady=(0,10))
        self.cop=CopilotSection(self,file_names_fn=self._get_names)
        self.cop.pack(fill="both",expand=True,padx=4)
    def _browse(self):
        p=filedialog.askopenfilename(title="Select Consolidated MIS Excel",filetypes=[("Excel","*.xlsx *.xls")])
        if p: self._load(p)
    def _paste(self):
        files=get_clipboard_files()
        xlsx=[f for f in files if f.lower().endswith((".xlsx",".xls"))]
        if not xlsx: messagebox.showinfo("Nothing to Paste","No Excel on clipboard."); return
        self._load(xlsx[0])
    def _load(self,p):
        self._path.set(p)
        self.status.configure(text=f"Loaded: {os.path.basename(p)}",text_color="#2ecc71")
        self.cop.refresh()
    def _get_names(self):
        p=self._path.get(); return [os.path.basename(p)] if p else []

class MISTab2(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color="transparent"); self._build()
    def _build(self):
        mk_lbl(self,"Add 2 or more consolidated MIS files to compare (e.g. FY 24-25 and FY 25-26).",
               size=11,color=C["muted"]).pack(anchor="w",padx=4,pady=(12,10))
        card=mk_card(self); card.pack(fill="x",padx=4,pady=(0,6))
        mk_lbl(card,"Add consolidated files for comparison:",size=11,bold=True).pack(anchor="w",padx=12,pady=(10,6))
        self.flist=MISFileListBox(card); self.flist.pack(fill="x",padx=12,pady=(0,12))
        mk_lbl(self,"Tip: Select 'Year-on-Year Comparison' in the dropdown below.",
               size=10,color="#f39c12").pack(anchor="w",padx=4,pady=(0,4))
        self.cop=CopilotSection(self,file_names_fn=self.flist.get_names)
        self.cop.pack(fill="both",expand=True,padx=4)

class MISTab3(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color="transparent")
        self._path=tk.StringVar(); self._saved=None; self._build()
    def _build(self):
        mk_lbl(self,"Select one monthly MIS Excel file (13 sheets: RHQ, GR, BR… IMA).",
               size=11,color=C["muted"]).pack(anchor="w",padx=4,pady=(12,10))
        card=mk_card(self); card.pack(fill="x",padx=4,pady=(0,6))
        mk_lbl(card,"Select 13-sheet MIS file:",size=11,bold=True).pack(anchor="w",padx=12,pady=(10,4))
        row=ctk.CTkFrame(card,fg_color="transparent"); row.pack(fill="x",padx=12,pady=(0,6))
        mk_entry(row,self._path,placeholder="File path...").pack(side="left",fill="x",expand=True,padx=(0,8))
        mk_btn(row,"Browse",C["green"],"#219653",self._browse,w=100,h=36).pack(side="left",padx=(0,6))
        mk_btn(row,"Paste  Ctrl+V",C["purple"],"#3d34a8",self._paste,w=130,h=36).pack(side="left")
        self.status=mk_lbl(card,"",size=10,color=C["muted"]); self.status.pack(anchor="w",padx=12,pady=(0,6))
        self.btn_cons=mk_btn(card,"CONSOLIDATE & SAVE TO ONEDRIVE","#0052cc","#003d99",
                              self._consolidate,h=42,font=("Segoe UI",12,"bold"))
        self.btn_cons.pack(padx=12,pady=(0,12))
        self.cop=CopilotSection(self,file_names_fn=self._get_names)
        self.cop.pack(fill="both",expand=True,padx=4)
    def _browse(self):
        p=filedialog.askopenfilename(title="Select 13-Sheet MIS Excel",filetypes=[("Excel","*.xlsx *.xls")])
        if p: self._load(p)
    def _paste(self):
        files=get_clipboard_files()
        xlsx=[f for f in files if f.lower().endswith((".xlsx",".xls"))]
        if not xlsx: messagebox.showinfo("Nothing to Paste","No Excel on clipboard."); return
        self._load(xlsx[0])
    def _load(self,p):
        self._path.set(p); self._saved=None
        self.status.configure(text=f"Loaded: {os.path.basename(p)} — Click Consolidate",text_color="#f39c12")
        self.cop.refresh()
    def _consolidate(self):
        p=self._path.get().strip()
        if not p or not os.path.isfile(p): messagebox.showwarning("No File","Please select a file first."); return
        self.btn_cons.configure(state="disabled",text="Processing...")
        def run():
            try:
                df=consolidate_mis([p])
                if df.empty:
                    self.after(0,lambda:messagebox.showwarning("No Data","No training data found.")); return
                ref=mis_ref(os.path.basename(p)).replace("/","_").replace(" ","_")
                out=save_mis(df,label=f"MIS_{ref}"); self._saved=out
                self.after(0,lambda:self.status.configure(text=f"Saved: {os.path.basename(out)} ({len(df)} rows) → OneDrive",text_color="#2ecc71"))
                self.after(0,lambda:self.cop.refresh())
                self.after(0,lambda:messagebox.showinfo("Done!",f"Consolidated!\nRows: {len(df)}\nFile: {os.path.basename(out)}\n\nFile saved to OneDrive — appears in Copilot 'Attach recent file'."))
            except Exception as e:
                self.after(0,lambda:messagebox.showerror("Error",str(e)))
            finally:
                self.after(0,lambda:self.btn_cons.configure(state="normal",text="CONSOLIDATE & SAVE TO ONEDRIVE"))
        threading.Thread(target=run,daemon=True).start()
    def _get_names(self):
        if self._saved: return [os.path.basename(self._saved)]
        p=self._path.get()
        return [f"[consolidate first] {os.path.basename(p)}"] if p else []

class MISTab4(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color="transparent"); self._saved_files=[]; self._build()
    def _build(self):
        mk_lbl(self,"Add multiple monthly MIS files (each 13 sheets) — consolidate all, compare in Copilot.",
               size=11,color=C["muted"]).pack(anchor="w",padx=4,pady=(12,10))
        card=mk_card(self); card.pack(fill="x",padx=4,pady=(0,6))
        mk_lbl(card,"Add 13-sheet MIS files:",size=11,bold=True).pack(anchor="w",padx=12,pady=(10,6))
        self.flist=MISFileListBox(card); self.flist.pack(fill="x",padx=12,pady=(0,6))
        row2=ctk.CTkFrame(card,fg_color="transparent"); row2.pack(fill="x",padx=12,pady=(0,12))
        self.btn_cons=mk_btn(row2,"CONSOLIDATE ALL & SAVE TO ONEDRIVE","#0052cc","#003d99",
                              self._consolidate,h=42,font=("Segoe UI",12,"bold"))
        self.btn_cons.pack(side="left",padx=(0,10))
        self.status=mk_lbl(row2,"",size=10,color=C["muted"]); self.status.pack(side="left")
        self.cop=CopilotSection(self,file_names_fn=self._get_names)
        self.cop.pack(fill="both",expand=True,padx=4)
    def _consolidate(self):
        files=self.flist.get_files()
        if not files: messagebox.showwarning("No Files","Please add files first."); return
        self.btn_cons.configure(state="disabled",text="Processing..."); self._saved_files=[]
        def run():
            try:
                for p in files:
                    df=consolidate_mis([p])
                    if not df.empty:
                        ref=mis_ref(os.path.basename(p)).replace("/","_").replace(" ","_")
                        out=save_mis(df,label=f"MIS_{ref}"); self._saved_files.append(out)
                n=len(self._saved_files)
                self.after(0,lambda:self.status.configure(text=f"{n} file(s) saved to OneDrive",text_color="#2ecc71"))
                self.after(0,lambda:self.cop.refresh())
                self.after(0,lambda:messagebox.showinfo("Done!",f"Consolidated {n} file(s)!\n\nFiles available in Copilot 'Attach recent file'."))
            except Exception as e:
                self.after(0,lambda:messagebox.showerror("Error",str(e)))
            finally:
                self.after(0,lambda:self.btn_cons.configure(state="normal",text="CONSOLIDATE ALL & SAVE TO ONEDRIVE"))
        threading.Thread(target=run,daemon=True).start()
    def _get_names(self):
        if self._saved_files: return [os.path.basename(f) for f in self._saved_files]
        names=self.flist.get_names()
        return [f"[consolidate first] {n}" for n in names] if names else []

# ── MIS Main Tab container ────────────────────────────────────────────
class MISTool(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color=C["bg"]); self._build()
    def _build(self):
        nb=ctk.CTkTabview(self,fg_color=C["bg"],
            segmented_button_fg_color=C["card"],
            segmented_button_selected_color=C["blue"],
            segmented_button_selected_hover_color="#005A9E",
            segmented_button_unselected_color=C["card"],
            text_color=C["text"],text_color_disabled=C["muted"])
        nb.pack(fill="both",expand=True,padx=12,pady=12)
        t1=nb.add("1  Single\nConsolidated")
        t2=nb.add("2  Multiple\nConsolidated")
        t3=nb.add("3  Single\n13-Sheet File")
        t4=nb.add("4  Multiple\n13-Sheet Files")
        MISTab1(t1).pack(fill="both",expand=True)
        MISTab2(t2).pack(fill="both",expand=True)
        MISTab3(t3).pack(fill="both",expand=True)
        MISTab4(t4).pack(fill="both",expand=True)

# ══════════════════════════════════════════════════════════════════════
# ░░░░░░░░░░░  TAB 2 — PDF & IMAGE TOOLKIT  ░░░░░░░░░░░░░░░░░░░░░░░░░
# ══════════════════════════════════════════════════════════════════════

PDF_SUPPORTED = {".pdf", ".jpg", ".jpeg", ".png"}
PDF_MAX_MB    = 1000

PDF_COPILOT_PROMPT = (
    "This document contains scanned pages. Please use OCR to read all pages "
    "carefully and extract the following information in a clean TABLE format:\n\n"
    "| Field | Value |\n|---|---|\n"
    "| Full Name | |\n| Father / Guardian Name | |\n| Date of Birth | |\n"
    "| Gender | |\n| College / University Name | |\n| Degree / Course Name | |\n"
    "| Branch / Specialisation | |\n| Year / Semester | |\n"
    "| Roll Number / Enrollment No. | |\n| Internship Period (From - To) | |\n"
    "| Department Applied For | |\n| Mobile Number | |\n"
    "| Email Address | |\n| Address | |\n\n"
    "Rules:\n"
    "- If a field is not found, write NOT FOUND.\n"
    "- Do NOT guess or assume any value.\n"
    "- Read all pages before answering.\n"
    "- Return ONLY the table, no extra explanation."
)

# PDF CTk-ified Btn helper (reuse within PDF context)
def pdf_btn(parent, text, bg, fg, hbg, cmd, **kw):
    b = ctk.CTkButton(parent, text=text, fg_color=bg, hover_color=hbg,
                      text_color=fg, font=("Segoe UI",10,"bold"),
                      corner_radius=6, command=cmd, **kw)
    return b

class PDFMergeTab(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color=C["bg"])
        self.files=[]; self.temp_dir=None; self.last_pdf=None; self._build()
        self.after(400,self.auto_load_outlook)

    def _build(self):
        # Banner
        self.banner_var=tk.StringVar(value="Checking Outlook...")
        banner=ctk.CTkFrame(self,fg_color="#163A6B",corner_radius=6)
        banner.pack(fill="x",padx=12,pady=(10,4))
        self.banner_lbl=ctk.CTkLabel(banner,textvariable=self.banner_var,
                                      font=("Segoe UI",10,"bold"),
                                      text_color="#BDD7EE",wraplength=760)
        self.banner_lbl.pack(pady=7)

        # Action buttons
        row1=ctk.CTkFrame(self,fg_color="transparent"); row1.pack(pady=(4,2))
        for txt,cmd,col,hov in [
            ("Reload from Outlook",self.auto_load_outlook,C["blue"],"#005A9E"),
            ("Paste Files  Ctrl+V",self._paste_files,C["purple"],"#3d34a8"),
            ("Browse Files",self._pick_files,C["blue2"],"#1F3864"),
            ("Browse Folder",self._pick_folder,C["blue2"],"#1F3864"),
        ]:
            pdf_btn(row1,txt,col,"white",hov,cmd,width=160,height=34).pack(side="left",padx=3)

        self.winfo_toplevel().bind("<Control-v>",lambda e:self._paste_files())
        self.winfo_toplevel().bind("<Control-V>",lambda e:self._paste_files())

        # Size bar
        sf=ctk.CTkFrame(self,fg_color="transparent"); sf.pack(fill="x",padx=20,pady=(6,2))
        ctk.CTkLabel(sf,text="Selected size:",font=("Segoe UI",9,"bold"),
                     text_color=C["text"]).pack(side="left")
        self.size_lbl=ctk.CTkLabel(sf,text="0.0 MB  /  1000 MB",
                                    font=("Segoe UI",9,"bold"),text_color="#2ecc71")
        self.size_lbl.pack(side="left",padx=6)
        self.count_lbl=ctk.CTkLabel(self,text="No files loaded.",
                                     font=("Segoe UI",9,"italic"),text_color=C["muted"])
        self.count_lbl.pack(anchor="w",padx=22,pady=(2,0))

        # Treeview
        card=ctk.CTkFrame(self,fg_color=C["card"],corner_radius=8)
        card.pack(fill="both",expand=True,padx=12,pady=4)
        style=ttk.Style(); style.theme_use("clam")
        style.configure("PDF.Treeview",font=("Segoe UI",10),rowheight=26,
                         background="#1c232b",fieldbackground="#1c232b",foreground=C["text"])
        style.configure("PDF.Treeview.Heading",font=("Segoe UI",10,"bold"),
                         background=C["card"],foreground=C["accent"])
        style.map("PDF.Treeview",background=[("selected",C["blue"])],foreground=[("selected","white")])
        self.tree=ttk.Treeview(card,columns=("type","name","size"),show="headings",
                                selectmode="browse",style="PDF.Treeview")
        self.tree.heading("type",text="Type",anchor="center")
        self.tree.heading("name",text="File Name",anchor="w")
        self.tree.heading("size",text="Size",anchor="e")
        self.tree.column("type",width=60,anchor="center",stretch=False)
        self.tree.column("name",width=560,anchor="w")
        self.tree.column("size",width=80,anchor="e",stretch=False)
        sb=ttk.Scrollbar(card,orient="vertical",command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left",fill="both",expand=True,padx=4,pady=4)
        sb.pack(side="right",fill="y",pady=4)

        # Reorder / remove
        ctrl=ctk.CTkFrame(self,fg_color="transparent"); ctrl.pack(pady=4)
        for txt,cmd,col,hov in [
            ("Move Up",self._up,C["blue"],"#005A9E"),
            ("Move Down",self._down,C["blue"],"#005A9E"),
            ("Remove",self._remove,C["red"],"#922B21"),
            ("Clear All",self._clear,C["muted"],"#444"),
        ]:
            pdf_btn(ctrl,txt,col,"white",hov,cmd,width=110,height=32).pack(side="left",padx=3)

        # Main action
        act1=ctk.CTkFrame(self,fg_color="transparent"); act1.pack(pady=(4,4))
        pdf_btn(act1,"  COMBINE & SAVE TO DOWNLOADS  ",C["green"],"white","#145A32",
                self._merge,height=44,font=("Segoe UI",12,"bold"),width=340).pack(side="left",padx=6)

        act2=ctk.CTkFrame(self,fg_color="transparent"); act2.pack(pady=(0,12))
        pdf_btn(act2,"Forward via Email",C["orange"],"white","#7D3600",
                self._email_forward,height=36,width=180).pack(side="left",padx=6)
        pdf_btn(act2,"Open in Copilot",C["blue"],"white","#005A9E",
                self._open_copilot,height=36,width=180).pack(side="left",padx=6)

    def _banner(self,msg,color="#4f8ef7"):
        self.banner_var.set(msg); self.banner_lbl.configure(text_color=color)

    def _update_size(self):
        total=sum(os.path.getsize(f) for f in self.files if os.path.exists(f))
        mb=total/(1024*1024)
        color="#2ecc71" if mb<PDF_MAX_MB*0.7 else ("#e67e22" if mb<PDF_MAX_MB*0.9 else "#e74c3c")
        self.size_lbl.configure(text=f"{mb:.1f} MB  /  {PDF_MAX_MB} MB",text_color=color)
        return mb

    def auto_load_outlook(self):
        if not WIN32_OK: self._banner("pywin32 not installed.","#e67e22"); return
        try:
            outlook=win32com.client.GetActiveObject("Outlook.Application")
        except: self._banner("Outlook not open. Open an email then click Reload.","#e67e22"); return
        inspector=outlook.ActiveInspector()
        if inspector is None: self._banner("No email open. Double-click an email, then Reload.","#e67e22"); return
        mail=inspector.CurrentItem
        try: att_count=mail.Attachments.Count
        except: self._banner("Could not read attachments.","#e74c3c"); return
        if att_count==0: self._banner(f'"{(mail.Subject or "")[:60]}" — No attachments.', "#e67e22"); return
        self.temp_dir=tempfile.mkdtemp(prefix="ol_merge_")
        saved=[]
        for i in range(1,att_count+1):
            att=mail.Attachments.Item(i)
            ext=os.path.splitext(att.FileName)[1].lower()
            if ext in PDF_SUPPORTED:
                dest=os.path.join(self.temp_dir,att.FileName)
                att.SaveAsFile(dest); saved.append(dest)
        if not saved: self._banner("No supported attachments (PDF/JPG/PNG).","#e67e22"); return
        self._clear(); self._add_paths(saved)
        self._banner(f'Loaded {len(saved)} file(s) from: "{(mail.Subject or "")[:55]}"',"#2ecc71")

    def _paste_files(self):
        if not CLIP_OK: messagebox.showinfo("Not Available","Run: pip install pywin32"); return
        paths=get_clipboard_files()
        supported=[p for p in paths if os.path.isfile(p) and os.path.splitext(p)[1].lower() in PDF_SUPPORTED]
        if not supported: messagebox.showwarning("No Supported Files","No PDF/JPG/PNG on clipboard."); return
        self._add_paths(supported); self._banner(f"{len(supported)} file(s) added from clipboard.","#2ecc71")

    def _pick_files(self):
        paths=filedialog.askopenfilenames(title="Select files",
                                           filetypes=[("Supported","*.pdf *.jpg *.jpeg *.png")])
        self._add_paths(list(paths))

    def _pick_folder(self):
        folder=filedialog.askdirectory(title="Select folder")
        if not folder: return
        paths=[os.path.join(folder,f) for f in sorted(os.listdir(folder))
               if os.path.splitext(f)[1].lower() in PDF_SUPPORTED]
        if not paths: messagebox.showinfo("Empty","No supported files in folder."); return
        self._add_paths(paths)

    def _add_paths(self,paths):
        for p in paths:
            p=os.path.normpath(p)
            if p in self.files or os.path.splitext(p)[1].lower() not in PDF_SUPPORTED: continue
            self.files.append(p)
            kb=os.path.getsize(p)/1024
            sz=f"{kb/1024:.1f} MB" if kb>=1024 else f"{kb:.0f} KB"
            self.tree.insert("","end",values=(os.path.splitext(p)[1].upper().lstrip("."),os.path.basename(p),sz))
        self._update_count(); self._update_size()

    def _sel(self):
        s=self.tree.selection()
        if not s: return None,None
        ch=self.tree.get_children(); return ch.index(s[0]),s[0]

    def _up(self):
        i,iid=self._sel()
        if iid is None or i==0: return
        prev=self.tree.get_children()[i-1]
        self.files[i-1],self.files[i]=self.files[i],self.files[i-1]
        v1,v2=self.tree.item(iid,"values"),self.tree.item(prev,"values")
        self.tree.item(iid,values=v2); self.tree.item(prev,values=v1); self.tree.selection_set(prev)

    def _down(self):
        i,iid=self._sel()
        if iid is None or i>=len(self.files)-1: return
        nxt=self.tree.get_children()[i+1]
        self.files[i],self.files[i+1]=self.files[i+1],self.files[i]
        v1,v2=self.tree.item(iid,"values"),self.tree.item(nxt,"values")
        self.tree.item(iid,values=v2); self.tree.item(nxt,values=v1); self.tree.selection_set(nxt)

    def _remove(self):
        i,iid=self._sel()
        if iid is None: return
        self.files.pop(i); self.tree.delete(iid); self._update_count(); self._update_size()

    def _clear(self):
        self.files.clear()
        for iid in self.tree.get_children(): self.tree.delete(iid)
        self._update_count(); self._update_size()

    def _update_count(self):
        n=len(self.files)
        if n==0: self.count_lbl.configure(text="No files loaded."); return
        from collections import Counter
        exts=Counter(os.path.splitext(f)[1].lower() for f in self.files)
        parts=[f"{v} {k.upper().lstrip('.')}" for k,v in exts.items()]
        self.count_lbl.configure(text=f"  {n} file(s):  {'  |  '.join(parts)}")

    def _merge(self):
        if not self.files: messagebox.showwarning("No Files","No files to merge."); return
        if not FITZ_OK: messagebox.showerror("Missing Library","Run: pip install pymupdf"); return
        if not PIL_OK: messagebox.showerror("Missing Library","Run: pip install Pillow"); return
        mb=self._update_size()
        if mb>PDF_MAX_MB: messagebox.showerror("Too Large",f"Total {mb:.1f} MB exceeds {PDF_MAX_MB} MB limit."); return
        ts=datetime.now().strftime("%Y%m%d_%H%M%S")
        filename=f"combined_{ts}.pdf"
        downloads=os.path.join(os.path.expanduser("~"),"Downloads")
        os.makedirs(downloads,exist_ok=True); out=os.path.join(downloads,filename)
        result=fitz.open(); errors=[]; total_pages=0
        for path in self.files:
            ext=os.path.splitext(path)[1].lower(); name=os.path.basename(path)
            try:
                if ext==".pdf":
                    src=fitz.open(path); result.insert_pdf(src); total_pages+=src.page_count; src.close()
                elif ext in(".jpg",".jpeg",".png"):
                    img=PILImage.open(path)
                    try: img=ImageOps.exif_transpose(img)
                    except: pass
                    if img.mode not in("RGB","L"): img=img.convert("RGB")
                    w_px,h_px=img.size; scale=min(595/w_px,842/h_px)
                    w_pt,h_pt=w_px*scale,h_px*scale
                    pdoc=fitz.open(); page=pdoc.new_page(width=w_pt,height=h_pt)
                    buf=io.BytesIO(); img.save(buf,format="PNG"); buf.seek(0)
                    page.insert_image(fitz.Rect(0,0,w_pt,h_pt),stream=buf.read())
                    result.insert_pdf(pdoc); total_pages+=1; pdoc.close()
            except Exception as e: errors.append(f"{name}: {e}")
        if result.page_count==0: messagebox.showerror("Error","No pages generated."); return
        result.save(out); result.close(); self.last_pdf=out
        subprocess.Popen(f'explorer /select,"{out}"')
        final_mb=os.path.getsize(out)/(1024*1024)
        self._banner(f"Saved: {filename}  ({final_mb:.2f} MB, {total_pages} pages)","#2ecc71")
        msg=f"Saved to Downloads!\n\nFile: {filename}\nPages: {total_pages}\nSize: {final_mb:.2f} MB"
        if errors: msg+="\n\nErrors:\n"+"\n".join(errors)
        messagebox.showinfo("Done!",msg)

    def _email_forward(self):
        if not self.last_pdf: messagebox.showwarning("No PDF Yet","Generate combined PDF first."); return
        if not WIN32_OK: messagebox.showwarning("Outlook Not Available","Run: pip install pywin32"); return
        _PDFEmailDialog(self.winfo_toplevel(),callback=self._send_email)

    def _send_email(self,to_addr,subject,body):
        if not to_addr: return
        try:
            outlook=win32com.client.Dispatch("Outlook.Application")
            mail=outlook.CreateItem(0)
            mail.To=to_addr; mail.Subject=subject; mail.Body=body
            mail.Attachments.Add(self.last_pdf); mail.Display()
            self._banner(f"Draft created for {to_addr} — click Send in Outlook.","#2ecc71")
        except Exception as e: messagebox.showerror("Email Error",str(e))

    def _open_copilot(self):
        _PDFCopilotPanel(self.winfo_toplevel(),pdf_path=self.last_pdf)


class PDFSplitTab(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color=C["bg"])
        self.src_path=tk.StringVar(); self.total_pgs=0; self.split_files=[]; self._build()

    def _build(self):
        self.banner_var=tk.StringVar(value="Select or paste a PDF to split.")
        banner=ctk.CTkFrame(self,fg_color="#163A6B",corner_radius=6)
        banner.pack(fill="x",padx=12,pady=(10,4))
        self.banner_lbl=ctk.CTkLabel(banner,textvariable=self.banner_var,
                                      font=("Segoe UI",10,"bold"),text_color="#BDD7EE",wraplength=760)
        self.banner_lbl.pack(pady=7)
        src_row=ctk.CTkFrame(self,fg_color="transparent"); src_row.pack(fill="x",padx=24,pady=(10,4))
        ctk.CTkLabel(src_row,text="Source PDF:",font=("Segoe UI",10,"bold"),text_color=C["text"],
                     width=100,anchor="w").pack(side="left")
        ctk.CTkEntry(src_row,textvariable=self.src_path,font=("Segoe UI",10),height=34,
                     border_color=C["entry_border"]).pack(side="left",padx=(4,6),fill="x",expand=True)
        pdf_btn(src_row,"Browse",C["blue"],"white","#005A9E",self._browse_src,width=100,height=34).pack(side="left",padx=3)
        pdf_btn(src_row,"Paste  Ctrl+V",C["purple"],"white","#3d34a8",self._paste_src,width=130,height=34).pack(side="left",padx=3)
        self.info_lbl=ctk.CTkLabel(self,text="",font=("Segoe UI",9,"italic"),text_color=C["muted"])
        self.info_lbl.pack(pady=(2,4))
        card=ctk.CTkFrame(self,fg_color=C["card"],corner_radius=8)
        card.pack(fill="both",expand=True,padx=24,pady=4)
        ctk.CTkLabel(card,text="One output PDF per line  |  Comma = merge into one PDF\n"
                               "Examples:   1-3   (3 pages)     5   (1 page)     1-3,5   (4 pages combined)",
                     font=("Segoe UI",9,"italic"),text_color=C["muted"],justify="left").pack(anchor="w",padx=12,pady=(10,4))
        self.ranges_txt=tk.Text(card,height=10,font=("Consolas",11),
                                 bg="#0f1215",fg="#2ecc71",insertbackground="white",
                                 relief="flat",padx=10,pady=8)
        self.ranges_txt.pack(fill="both",expand=True,padx=10,pady=(0,10))
        self.ranges_txt.bind("<KeyRelease>",self._preview)
        self.preview_lbl=ctk.CTkLabel(self,text="",font=("Segoe UI",9),text_color=C["green"])
        self.preview_lbl.pack(pady=4)
        out_row=ctk.CTkFrame(self,fg_color="transparent"); out_row.pack(fill="x",padx=24,pady=4)
        ctk.CTkLabel(out_row,text="Save to:",font=("Segoe UI",10,"bold"),text_color=C["text"],
                     width=100,anchor="w").pack(side="left")
        self.out_var=tk.StringVar(value=os.path.join(os.path.expanduser("~"),"Downloads"))
        ctk.CTkEntry(out_row,textvariable=self.out_var,font=("Segoe UI",10),height=34,
                     border_color=C["entry_border"]).pack(side="left",padx=(4,8),fill="x",expand=True)
        pdf_btn(out_row,"Change",C["blue"],"white","#005A9E",
                lambda:self.out_var.set(filedialog.askdirectory() or self.out_var.get()),
                width=100,height=34).pack(side="left")
        act=ctk.CTkFrame(self,fg_color="transparent"); act.pack(pady=(6,14))
        pdf_btn(act,"  SPLIT & SAVE  ","#0D9488","white","#0A7462",self._split,height=42,width=220,font=("Segoe UI",12,"bold")).pack(side="left",padx=6)
        pdf_btn(act,"  Forward Split Files via Email  ",C["orange"],"white","#7D3600",self._email_forward,height=42,width=260,font=("Segoe UI",11,"bold")).pack(side="left",padx=6)

    def _banner(self,msg,color="#4f8ef7"):
        self.banner_var.set(msg); self.banner_lbl.configure(text_color=color)

    def _browse_src(self):
        p=filedialog.askopenfilename(title="Select PDF to split",filetypes=[("PDF","*.pdf")])
        if not p: return
        self._load_src(p)

    def _paste_src(self):
        paths=get_clipboard_files()
        pdfs=[p for p in paths if os.path.isfile(p) and p.lower().endswith(".pdf")]
        if not pdfs: messagebox.showinfo("No PDF on Clipboard","Copy a PDF file in Explorer (Ctrl+C), then paste here."); return
        self._load_src(pdfs[0])

    def _load_src(self,path):
        if not FITZ_OK: messagebox.showerror("Missing Library","Run: pip install pymupdf"); return
        self.src_path.set(path)
        doc=fitz.open(path); self.total_pgs=doc.page_count; doc.close()
        self.info_lbl.configure(text=f"{os.path.basename(path)}  —  {self.total_pgs} pages total",text_color=C["blue"])
        self._banner(f"Loaded: {os.path.basename(path)}  ({self.total_pgs} pages)","#2ecc71")
        self._preview()

    def _parse_line(self,line):
        result=[]
        for part in line.split(","):
            part=part.strip()
            if not part: continue
            if "-" in part:
                halves=part.split("-"); s,e=int(halves[0].strip()),int(halves[1].strip())
            else: s=e=int(part.strip())
            if 1<=s<=self.total_pgs and 1<=e<=self.total_pgs and s<=e: result.append((s,e))
        return result

    def _preview(self,event=None):
        txt=self.ranges_txt.get("1.0","end").strip()
        if not txt or not self.total_pgs: self.preview_lbl.configure(text=""); return
        try:
            groups=[self._parse_line(l) for l in txt.splitlines() if l.strip()]
            groups=[g for g in groups if g]
            if not groups: self.preview_lbl.configure(text="No valid ranges yet.",text_color=C["orange"]); return
            total=sum(e-s+1 for grp in groups for s,e in grp)
            labels=[", ".join(f"{s}-{e}" if s!=e else str(s) for s,e in g) for g in groups]
            self.preview_lbl.configure(text=f"{len(groups)} output PDF(s)  |  {total} page(s)  |  Files: {'  /  '.join(labels)}",text_color=C["green"])
        except: self.preview_lbl.configure(text="Check format — e.g.  1-3  or  5  or  1-3,5",text_color=C["red"])

    def _split(self):
        src=self.src_path.get()
        if not src or not os.path.exists(src): messagebox.showwarning("No File","Please select a source PDF."); return
        if not FITZ_OK: messagebox.showerror("Missing Library","Run: pip install pymupdf"); return
        txt=self.ranges_txt.get("1.0","end").strip()
        if not txt: messagebox.showwarning("No Ranges","Please enter page ranges."); return
        groups=[self._parse_line(l) for l in txt.splitlines() if l.strip()]
        groups=[g for g in groups if g]
        if not groups: messagebox.showwarning("No Valid Ranges","No valid page ranges found."); return
        out_dir=self.out_var.get(); os.makedirs(out_dir,exist_ok=True)
        base=os.path.splitext(os.path.basename(src))[0]
        doc=fitz.open(src); count=0; errors=[]; saved_paths=[]
        for idx,group in enumerate(groups,1):
            try:
                new_doc=fitz.open()
                for s,e in group: new_doc.insert_pdf(doc,from_page=s-1,to_page=e-1)
                label=",".join(f"{s}-{e}" if s!=e else str(s) for s,e in group).replace(",","_")
                fname=f"{base}_p{label}.pdf"
                out_path=os.path.join(out_dir,fname)
                new_doc.save(out_path); new_doc.close(); saved_paths.append(out_path); count+=1
            except Exception as ex: errors.append(f"Group {idx}: {ex}")
        doc.close(); self.split_files=saved_paths
        subprocess.Popen(f'explorer "{out_dir}"')
        msg=f"Done!\n\n{count} PDF(s) saved to:\n{out_dir}"
        if errors: msg+="\n\nErrors:\n"+"\n".join(errors)
        self._banner(f"Split complete: {count} PDF(s) saved.","#2ecc71")
        messagebox.showinfo("Split Complete",msg)

    def _email_forward(self):
        if not self.split_files: messagebox.showwarning("No Files Yet","Please split a PDF first."); return
        if not WIN32_OK: messagebox.showwarning("Outlook Not Available","Run: pip install pywin32"); return
        _PDFEmailDialog(self.winfo_toplevel(),callback=self._send_email,file_count=len(self.split_files))

    def _send_email(self,to_addr,subject,body):
        if not to_addr: return
        try:
            outlook=win32com.client.Dispatch("Outlook.Application")
            mail=outlook.CreateItem(0); mail.To=to_addr; mail.Subject=subject; mail.Body=body
            for f in self.split_files:
                if os.path.exists(f): mail.Attachments.Add(f)
            mail.Display()
        except Exception as e: messagebox.showerror("Email Error",str(e))


class _PDFCopilotPanel(ctk.CTkToplevel):
    def __init__(self,parent,pdf_path=None):
        super().__init__(parent)
        self.title("Open in Copilot"); self.configure(fg_color=C["bg"])
        self.resizable(True,True); self.pdf_path=pdf_path; self.grab_set()
        self._build(); self.geometry("680x520")
        self.update_idletasks()
        px=parent.winfo_x()+(parent.winfo_width()-680)//2
        py=parent.winfo_y()+(parent.winfo_height()-520)//2
        self.geometry(f"+{px}+{py}")

    def _build(self):
        hdr=ctk.CTkFrame(self,fg_color=C["blue"],corner_radius=0)
        hdr.pack(fill="x")
        ctk.CTkLabel(hdr,text="Open in Microsoft Copilot",font=("Segoe UI",14,"bold"),text_color="white").pack(pady=(10,2))
        ctk.CTkLabel(hdr,text="Follow 3 steps below",font=("Segoe UI",9),text_color="#BDD7EE").pack(pady=(0,10))
        body=ctk.CTkFrame(self,fg_color=C["bg"]); body.pack(fill="both",expand=True,padx=20,pady=12)
        def step(num,title,desc,btn_text,btn_cmd,btn_color):
            frm=ctk.CTkFrame(body,fg_color="transparent"); frm.pack(fill="x",pady=4)
            ctk.CTkLabel(frm,text=num,font=("Segoe UI",12,"bold"),text_color="white",
                         fg_color=C["navy"],corner_radius=4,width=30).pack(side="left",anchor="n",padx=(0,10),pady=2)
            right=ctk.CTkFrame(frm,fg_color="transparent"); right.pack(side="left",fill="x",expand=True)
            ctk.CTkLabel(right,text=title,font=("Segoe UI",10,"bold"),text_color=C["text"],anchor="w").pack(fill="x")
            ctk.CTkLabel(right,text=desc,font=("Segoe UI",9),text_color=C["muted"],anchor="w",wraplength=480,justify="left").pack(fill="x")
            pdf_btn(right,btn_text,btn_color,"white","#005A9E",btn_cmd,width=180,height=32).pack(anchor="w",pady=(4,0))
        step("1","Open Microsoft M365 Copilot","Opens m365.cloud.microsoft/chat/ in Edge — IOCL work account.","Open M365 Copilot",open_copilot,C["blue"])
        step("2","Upload your PDF","Click the + button in Copilot and upload this file:",
             "Open Downloads Folder",lambda:subprocess.Popen(f'explorer "{os.path.join(os.path.expanduser("~"), "Downloads")}"'),C["blue2"])
        if self.pdf_path:
            ctk.CTkLabel(body,text=os.path.basename(self.pdf_path),font=("Consolas",9),
                         text_color=C["accent"],anchor="w").pack(fill="x",padx=40,pady=(0,8))
        step("3","Paste this prompt in Copilot","Click Copy, then paste in the Copilot chat box and press Enter.","Copy Prompt",self._copy,C["green"])
        pcard=ctk.CTkFrame(self,fg_color=C["card"],corner_radius=8)
        pcard.pack(fill="both",expand=True,padx=20,pady=(0,6))
        txt=ctk.CTkTextbox(pcard,font=("Consolas",8),fg_color=C["card"],text_color=C["text"],wrap="word",height=120)
        txt.insert("end",PDF_COPILOT_PROMPT); txt.configure(state="disabled")
        txt.pack(fill="both",expand=True,padx=6,pady=6)
        pdf_btn(self,"Close",C["muted"],"white","#444",self.destroy,width=120,height=36).pack(pady=(4,14))

    def _copy(self):
        self.clipboard_clear(); self.clipboard_append(PDF_COPILOT_PROMPT); self.update()
        messagebox.showinfo("Copied!","Prompt copied!\nPaste in Copilot after uploading the PDF.",parent=self)


class _PDFEmailDialog(ctk.CTkToplevel):
    def __init__(self,parent,callback,file_count=1):
        super().__init__(parent); self.title("Forward via Email")
        self.configure(fg_color=C["bg"]); self.resizable(False,False)
        self.callback=callback; self.file_count=file_count; self.grab_set()
        self._build(); self.geometry("480x290")
        self.update_idletasks()
        px=parent.winfo_x()+(parent.winfo_width()-480)//2
        py=parent.winfo_y()+(parent.winfo_height()-290)//2
        self.geometry(f"+{px}+{py}")

    def _build(self):
        lbl=f"Forward {self.file_count} file(s) via Outlook" if self.file_count>1 else "Forward Combined PDF via Outlook"
        ctk.CTkLabel(self,text=lbl,font=("Segoe UI",12,"bold"),text_color=C["accent"]).pack(pady=(16,10))
        frm=ctk.CTkFrame(self,fg_color="transparent"); frm.pack(fill="x",padx=24)
        for label,attr,default in [("To (email):","to_var",""),("Subject:","sub_var","Combined Documents"),("Message:","msg_var","Please find the combined PDF attached.")]:
            ctk.CTkLabel(frm,text=label,font=("Segoe UI",10,"bold"),text_color=C["text"],anchor="w").pack(fill="x",pady=(8,1))
            var=tk.StringVar(value=default); setattr(self,attr,var)
            ctk.CTkEntry(frm,textvariable=var,font=("Segoe UI",10),height=34,border_color=C["entry_border"]).pack(fill="x")
        row=ctk.CTkFrame(self,fg_color="transparent"); row.pack(pady=14)
        pdf_btn(row,"Create Draft in Outlook",C["green"],"white","#145A32",self._submit,width=200,height=36).pack(side="left",padx=6)
        pdf_btn(row,"Cancel",C["red"],"white","#922B21",self.destroy,width=100,height=36).pack(side="left",padx=6)

    def _submit(self):
        to=self.to_var.get().strip()
        if not to: messagebox.showwarning("Missing","Please enter email address.",parent=self); return
        self.destroy(); self.callback(to,self.sub_var.get().strip(),self.msg_var.get().strip())


class PDFTool(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color=C["bg"]); self._build()
    def _build(self):
        nb=ctk.CTkTabview(self,fg_color=C["bg"],
            segmented_button_fg_color=C["card"],
            segmented_button_selected_color=C["blue"],
            segmented_button_selected_hover_color="#005A9E",
            segmented_button_unselected_color=C["card"],
            text_color=C["text"],text_color_disabled=C["muted"])
        nb.pack(fill="both",expand=True,padx=12,pady=12)
        t1=nb.add("   MERGE   ")
        t2=nb.add("   SPLIT   ")
        self.merge_tab=PDFMergeTab(t1); self.merge_tab.pack(fill="both",expand=True)
        PDFSplitTab(t2).pack(fill="both",expand=True)

# ══════════════════════════════════════════════════════════════════════
# ░░░░░░░░░░░  TAB 3 — FEEDBACK ANALYSER  ░░░░░░░░░░░░░░░░░░░░░░░░░░░
# ══════════════════════════════════════════════════════════════════════

FEEDBACK_PROMPT = (
    "I am uploading a training feedback Excel file ({fname}) collected via Microsoft Forms "
    "from IndianOil employees after a training session.\n\n"
    "The file has the following columns:\n{col_list}\n\n"
    "The subjective/open-ended feedback column is: '{feedback_col}'\n\n"
    "Please do the following:\n\n"
    "Task 1 — Sentiment Classification:\n"
    "- Add a new column called 'Sentiment' immediately after the '{feedback_col}' column.\n"
    "- Classify each response as exactly one of: Positive, Negative, Neutral, or No Sentiment.\n"
    "- Use 'No Sentiment' when the cell is blank or contains no meaningful text.\n"
    "- Base classification on the actual written feedback, not on the rating scores.\n\n"
    "Task 2 — Summary Chart Sheet:\n"
    "- Create a new sheet called 'Sentiment Summary'.\n"
    "- Add a summary table: Sentiment | Count | Percentage\n"
    "- Add a column chart with distinct colors: Green=Positive, Red=Negative, Yellow=Neutral, Grey=No Sentiment.\n\n"
    "Task 3 — Key Insights:\n"
    "- Below the chart, add 5-7 bullet points of key insights from the feedback.\n"
    "- Mention specific themes (e.g. 'duration too short', 'practical examples appreciated').\n"
    "- Flag any suggestions or complaints that need action.\n\n"
    "Output: Generate a DOWNLOADABLE EXCEL FILE in this chat with both sheets."
)

class FeedbackAnalyser(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color=C["bg"])
        self._path=tk.StringVar(); self._feedback_col=tk.StringVar(value="Not detected yet")
        self._all_cols=[]; self._saved_path=None; self._build()

    def _build(self):
        mk_lbl(self,"Select a training feedback Excel file (MS Forms output) — "
                    "Copilot will add sentiment classification, chart, and key insights.",
               size=11,color=C["muted"]).pack(anchor="w",padx=16,pady=(16,10))
        card=mk_card(self); card.pack(fill="x",padx=16,pady=(0,8))
        mk_lbl(card,"Select Feedback Excel File:",size=11,bold=True).pack(anchor="w",padx=12,pady=(10,4))
        row=ctk.CTkFrame(card,fg_color="transparent"); row.pack(fill="x",padx=12,pady=(0,6))
        mk_entry(row,self._path,placeholder="File path...").pack(side="left",fill="x",expand=True,padx=(0,8))
        mk_btn(row,"Browse",C["green"],"#219653",self._browse,w=100,h=36).pack(side="left",padx=(0,6))
        mk_btn(row,"Paste  Ctrl+V",C["purple"],"#3d34a8",self._paste,w=130,h=36).pack(side="left")
        det_row=ctk.CTkFrame(card,fg_color="transparent"); det_row.pack(fill="x",padx=12,pady=(0,6))
        mk_lbl(det_row,"Feedback column detected:",size=10,color=C["muted"]).pack(side="left",padx=(0,6))
        self.col_lbl=mk_lbl(det_row,"—",size=10,color=C["muted"]); self.col_lbl.pack(side="left")
        self.col_menu=ctk.CTkOptionMenu(card,values=["— load file first —"],variable=self._feedback_col,
                                         command=self._on_col_change,fg_color=C["card"],
                                         button_color=C["blue2"],button_hover_color=C["blue"],
                                         font=("Segoe UI",11),height=32)
        self.col_menu.pack(anchor="w",padx=12,pady=(0,6))
        save_row=ctk.CTkFrame(card,fg_color="transparent"); save_row.pack(fill="x",padx=12,pady=(0,12))
        self.btn_save=mk_btn(save_row,"Save Copy to OneDrive  (so it appears in Copilot recent files)",
                              "#0052cc","#003d99",self._save_to_onedrive,h=38)
        self.btn_save.pack(side="left",padx=(0,10))
        self.save_lbl=mk_lbl(save_row,"",size=10,color=C["muted"]); self.save_lbl.pack(side="left")
        ctk.CTkFrame(self,fg_color=C["entry_border"],height=1).pack(fill="x",padx=16,pady=(4,10))
        mk_lbl(self,"Prompt preview  (sent to Copilot):",size=10,color=C["muted"]).pack(anchor="w",padx=16,pady=(0,4))
        pf=ctk.CTkFrame(self,fg_color="#0f1215",corner_radius=8); pf.pack(fill="both",expand=True,padx=16,pady=(0,10))
        self.preview=ctk.CTkTextbox(pf,font=("Consolas",9),fg_color="#0f1215",text_color=C["text"],wrap="word",height=160)
        self.preview.pack(fill="both",expand=True,padx=6,pady=6)
        btn_row=ctk.CTkFrame(self,fg_color="transparent"); btn_row.pack(fill="x",padx=16,pady=(0,12))
        mk_btn(btn_row,"Open Copilot",C["blue"],"#005A9E",open_copilot,w=150).pack(side="left",padx=(0,8))
        mk_btn(btn_row,"Copy Prompt",C["green"],"#219653",self._copy_prompt,w=140).pack(side="left",padx=(0,8))
        mk_btn(btn_row,"Open Save Folder",C["blue2"],"#1F3864",open_save_folder,w=160).pack(side="left")
        self._refresh_preview()

    def _browse(self):
        p=filedialog.askopenfilename(title="Select Feedback Excel",filetypes=[("Excel","*.xlsx *.xls")])
        if p: self._load(p)

    def _paste(self):
        paths=get_clipboard_files()
        xlsx=[p for p in paths if os.path.isfile(p) and p.lower().endswith((".xlsx",".xls"))]
        if not xlsx: messagebox.showinfo("Nothing to Paste","No Excel file on clipboard."); return
        self._load(xlsx[0])

    def _load(self,path):
        self._path.set(path); self._saved_path=None; self.save_lbl.configure(text="")
        if not OPXL_OK: messagebox.showerror("Missing Library","Run: pip install openpyxl"); return
        try:
            wb=load_workbook(path,read_only=False,data_only=True); ws=wb.active
            cols=[ws.cell(1,c).value for c in range(1,ws.max_column+1)]
            cols=[str(c) if c else f"Column {i+1}" for i,c in enumerate(cols)]
            self._all_cols=cols
            keywords=["feedback","suggest","comment","opinion","remark","describe","detail","experience","any other"]
            detected=cols[-1]
            for col in reversed(cols):
                if any(k in col.lower() for k in keywords): detected=col; break
            self._feedback_col.set(detected)
            self.col_menu.configure(values=cols)
            self.col_lbl.configure(text=f"Auto-detected: '{detected[:60]}'",text_color="#2ecc71")
            self._refresh_preview()
        except Exception as e: messagebox.showerror("Error",f"Could not read file:\n{e}")

    def _on_col_change(self,_): self._refresh_preview()

    def _save_to_onedrive(self):
        p=self._path.get().strip()
        if not p or not os.path.isfile(p): messagebox.showwarning("No File","Please load a file first."); return
        try:
            save_dir=get_save_dir(); fname=os.path.basename(p)
            out=os.path.join(save_dir,fname); shutil.copy2(p,out)
            self._saved_path=out
            self.save_lbl.configure(text=f"Saved: {fname} → OneDrive",text_color="#2ecc71")
            self._refresh_preview()
            messagebox.showinfo("Saved!",f"File copied to OneDrive:\n{out}\n\nIt will appear in Copilot 'Attach recent file'.\n\nNow: Open Copilot → attach file → Copy Prompt → paste → Enter.")
        except Exception as e: messagebox.showerror("Error",str(e))

    def _refresh_preview(self):
        p=self._path.get()
        if not p: txt="(Load a feedback Excel file to see the prompt)"
        else:
            fname=os.path.basename(self._saved_path or p)
            col=self._feedback_col.get()
            col_list="\n".join(f"  - {c}" for c in self._all_cols) if self._all_cols else "  (load file to see columns)"
            txt=FEEDBACK_PROMPT.format(fname=fname,col_list=col_list,feedback_col=col)
        self.preview.configure(state="normal"); self.preview.delete("1.0","end")
        self.preview.insert("end",txt); self.preview.configure(state="disabled")

    def _copy_prompt(self):
        p=self._path.get()
        if not p: messagebox.showwarning("No File","Please load a file first."); return
        fname=os.path.basename(self._saved_path or p); col=self._feedback_col.get()
        col_list="\n".join(f"  - {c}" for c in self._all_cols) if self._all_cols else ""
        prompt=FEEDBACK_PROMPT.format(fname=fname,col_list=col_list,feedback_col=col)
        self.clipboard_clear(); self.clipboard_append(prompt); self.update()
        messagebox.showinfo("Copied!","Prompt copied!\n\nIn Copilot:\n1. Click + → Attach recent file\n2. Paste prompt (Ctrl+V)\n3. Press Enter\n4. Copilot adds Sentiment + chart + insights\n5. Download the generated Excel")

# ══════════════════════════════════════════════════════════════════════
# ░░░░░░░░░░░  TAB 4 — EMAIL ID EXTRACTOR  ░░░░░░░░░░░░░░░░░░░░░░░░░░
# ══════════════════════════════════════════════════════════════════════

EMAIL_RE = re.compile(r'[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}')

def extract_emails(raw_text):
    found=EMAIL_RE.findall(raw_text)
    seen,unique=set(),[]
    for e in found:
        el=e.lower().strip()
        if el not in seen: seen.add(el); unique.append(el)
    return unique

def set_clipboard_text(root,text):
    if CLIP_OK:
        try:
            win32clipboard.OpenClipboard()
            win32clipboard.EmptyClipboard()
            win32clipboard.SetClipboardText(text,win32clipboard.CF_UNICODETEXT)
            win32clipboard.CloseClipboard()
            return
        except: pass
    root.clipboard_clear(); root.clipboard_append(text); root.update()

class EmailExtractor(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color=C["bg"])
        self.sep_var=tk.StringVar(value=";"); self._emails=[]; self._build()

    def _build(self):
        mk_lbl(self,"Paste any text below — names, emails, mixed. Tool extracts only valid email addresses.",
               size=11,color=C["muted"]).pack(anchor="w",padx=16,pady=(16,8))

        # Input
        mk_lbl(self,"📋  Input:",size=11,bold=True).pack(anchor="w",padx=16)
        in_card=mk_card(self); in_card.pack(fill="both",expand=True,padx=16,pady=(4,8))
        self.txt_in=tk.Text(in_card,font=("Consolas",10),bg="#0f1215",fg="#e2e6f0",
                             relief="flat",wrap="word",padx=8,pady=6,undo=True,
                             insertbackground="white",height=8)
        sb_in=ttk.Scrollbar(in_card,orient="vertical",command=self.txt_in.yview)
        self.txt_in.configure(yscrollcommand=sb_in.set)
        self.txt_in.pack(side="left",fill="both",expand=True)
        sb_in.pack(side="right",fill="y")
        self.txt_in.bind("<Control-v>",lambda e:self.after(50,self._auto_extract))
        self.txt_in.bind("<Control-V>",lambda e:self.after(50,self._auto_extract))

        # Action + separator row
        act_row=ctk.CTkFrame(self,fg_color="transparent"); act_row.pack(fill="x",padx=16,pady=(0,8))
        mk_btn(act_row,"⚡  Extract",C["blue"],"#005A9E",self._extract,w=130,h=36).pack(side="left",padx=(0,6))
        mk_btn(act_row,"⬇  Paste & Extract",C["purple"],"#3d34a8",self._paste_and_extract,w=170,h=36).pack(side="left",padx=(0,6))
        mk_btn(act_row,"🗑  Clear All",C["red"],"#922B21",self._clear_all,w=120,h=36).pack(side="left",padx=(0,20))
        mk_lbl(act_row,"Separator:",size=10,color=C["muted"]).pack(side="left",padx=(0,8))
        for label,val in [(" ; semicolon",";"),(" , comma",","),("newline","\n"),("space"," ")]:
            ctk.CTkRadioButton(act_row,text=label,variable=self.sep_var,value=val,
                               font=("Segoe UI",10),text_color=C["text"],
                               fg_color=C["blue"],hover_color=C["blue2"],
                               command=self._reformat).pack(side="left",padx=6)

        # Output
        out_top=ctk.CTkFrame(self,fg_color="transparent"); out_top.pack(fill="x",padx=16,pady=(0,4))
        self.lbl_count=mk_lbl(out_top,"📤  Output  (0 emails found)",size=11,bold=True)
        self.lbl_count.pack(side="left")
        mk_btn(out_top,"📋  Copy All",C["green"],"#219653",self._copy_all,w=120,h=32).pack(side="right")

        out_card=mk_card(self); out_card.pack(fill="both",expand=True,padx=16,pady=(0,12))
        self.txt_out=tk.Text(out_card,font=("Consolas",10),bg="#0a1a0a",fg="#52e0a0",
                              relief="flat",wrap="word",padx=8,pady=6,state="disabled",height=8)
        sb_out=ttk.Scrollbar(out_card,orient="vertical",command=self.txt_out.yview)
        self.txt_out.configure(yscrollcommand=sb_out.set)
        self.txt_out.pack(side="left",fill="both",expand=True)
        sb_out.pack(side="right",fill="y")

        self.lbl_status=ctk.CTkLabel(self,text="Ready — paste text above and click Extract",
                                      font=("Segoe UI",9),text_color=C["muted"],fg_color=C["card"],
                                      anchor="w"); self.lbl_status.pack(fill="x",side="bottom",padx=0)

    def _extract(self):
        raw=self.txt_in.get("1.0","end"); self._emails=extract_emails(raw); self._render()

    def _auto_extract(self):
        raw=self.txt_in.get("1.0","end")
        if raw.strip(): self._emails=extract_emails(raw); self._render()

    def _paste_and_extract(self):
        try:
            if CLIP_OK:
                win32clipboard.OpenClipboard(); text=win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT); win32clipboard.CloseClipboard()
            else: text=self.clipboard_get()
        except: text=""
        if not text.strip(): self.lbl_status.configure(text="Clipboard is empty.",text_color="#ff6b6b"); return
        self.txt_in.delete("1.0","end"); self.txt_in.insert("1.0",text)
        self._emails=extract_emails(text); self._render()

    def _render(self):
        sep=self.sep_var.get(); out=sep.join(self._emails) if self._emails else ""
        self.txt_out.configure(state="normal"); self.txt_out.delete("1.0","end")
        self.txt_out.insert("1.0",out); self.txt_out.configure(state="disabled")
        n=len(self._emails)
        self.lbl_count.configure(text=f"📤  Output  ({n} email{'s' if n!=1 else ''} found)")
        self.lbl_status.configure(text=f"✅  {n} email ID{'s' if n!=1 else ''} extracted." if n else "⚠️  No email addresses found.",
                                   text_color="#52e0a0" if n else "#ff6b6b")

    def _reformat(self):
        if self._emails: self._render()

    def _copy_all(self):
        if not self._emails: self.lbl_status.configure(text="Nothing to copy.",text_color="#ff6b6b"); return
        sep=self.sep_var.get(); text=sep.join(self._emails)
        set_clipboard_text(self,text)
        n=len(self._emails)
        self.lbl_status.configure(text=f"📋  Copied {n} email ID{'s' if n!=1 else ''} to clipboard!",text_color="#52e0a0")

    def _clear_all(self):
        self.txt_in.delete("1.0","end")
        self.txt_out.configure(state="normal"); self.txt_out.delete("1.0","end"); self.txt_out.configure(state="disabled")
        self._emails=[]; self.lbl_count.configure(text="📤  Output  (0 emails found)")
        self.lbl_status.configure(text="Cleared.",text_color=C["muted"])

# ══════════════════════════════════════════════════════════════════════
# ░░░░░░░░░░░  TAB 5 — MORE TOOLS (launcher cards)  ░░░░░░░░░░░░░░░░░
# ══════════════════════════════════════════════════════════════════════

MORE_TOOLS = [
    {"key":"nameplate", "icon":"🪪", "name":"Nameplate Generator",
     "desc":"YHR93 data → Word DOCX nameplates. Auto-abbreviation, Outlook email, print.",
     "patterns":["nameplate","nameplategenerator"], "color":"#52e0a0"},
    {"key":"yhr93", "icon":"📤", "name":"YHR93 Auto-Mailer",
     "desc":"YHR93 Excel export → clean sheets (CGM/GM/Officers) + embedded formulas + Outlook email.",
     "patterns":["yhr93","yhr_93"], "color":"#e8a000"},
    {"key":"epms_extract", "icon":"🗃️", "name":"EPMS Email Extractor",
     "desc":"Scans 103+ Outlook folders, FY keyword extraction, month-wise Excel output.",
     "patterns":["epms_email","epms_extract","epms"], "color":"#c084fc"},
    {"key":"ml_classifier", "icon":"🤖", "name":"ML Training Classifier",
     "desc":"Sentence Transformers + Logistic Regression. 14-category classification (~98% accuracy).",
     "patterns":["training_classifier","ml_classifier","classifier"], "color":"#f97316"},
    {"key":"excel_dash", "icon":"⚡", "name":"Excel Action Dashboard",
     "desc":"Import any Excel, view in Treeview, bulk/single Outlook email with HTML template.",
     "patterns":["excel_action","excel_dashboard"], "color":"#a3e635"},
]

class MoreTools(ctk.CTkFrame):
    def __init__(self,parent):
        super().__init__(parent,fg_color=C["bg"])
        self.cfg=load_config()
        self._build()

    def _build(self):
        hdr=ctk.CTkFrame(self,fg_color=C["card"],corner_radius=0)
        hdr.pack(fill="x")
        ctk.CTkLabel(hdr,text="🚀  More Tools — Launch External Python Tools",
                     font=("Segoe UI",14,"bold"),text_color=C["accent"]).pack(side="left",padx=16,pady=12)
        btn_row=ctk.CTkFrame(hdr,fg_color="transparent"); btn_row.pack(side="right",padx=16)
        mk_btn(btn_row,"🔍  Auto-Scan",C["orange"],"#c87800",self._do_scan,w=130,h=34).pack(side="left",padx=4)
        mk_btn(btn_row,"📁  Add Folder",C["blue2"],"#1F3864",self._add_folder,w=130,h=34).pack(side="left",padx=4)

        info=ctk.CTkLabel(self,text="Set paths once via '🔧 Set Path' or click '🔍 Auto-Scan' to find tools automatically.",
                          font=("Segoe UI",9,"italic"),text_color=C["muted"])
        info.pack(anchor="w",padx=16,pady=(8,4))

        # scroll area
        outer=ctk.CTkFrame(self,fg_color="transparent"); outer.pack(fill="both",expand=True,padx=12,pady=8)
        canvas=tk.Canvas(outer,bg=C["bg"],highlightthickness=0)
        scroll=ctk.CTkScrollbar(outer,command=canvas.yview); canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left",fill="both",expand=True)
        scroll.pack(side="right",fill="y")
        self.grid_frame=ctk.CTkFrame(canvas,fg_color="transparent")
        self._cwin=canvas.create_window((0,0),window=self.grid_frame,anchor="nw")
        def _resize(_=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(self._cwin,width=canvas.winfo_width())
        self.grid_frame.bind("<Configure>",_resize)
        canvas.bind("<Configure>",_resize)
        canvas.bind_all("<MouseWheel>",lambda e:canvas.yview_scroll(int(-1*(e.delta/120)),"units"))

        self._render_cards()

        self.status=ctk.CTkLabel(self,text=f"Config: {CFG_FILE}",
                                  font=("Consolas",8),text_color=C["muted"],anchor="w")
        self.status.pack(fill="x",side="bottom",padx=12,pady=4)

    def _render_cards(self):
        for w in self.grid_frame.winfo_children(): w.destroy()
        self.grid_frame.columnconfigure(0,weight=1,uniform="c")
        self.grid_frame.columnconfigure(1,weight=1,uniform="c")
        for i,tool in enumerate(MORE_TOOLS):
            r,c=divmod(i,2); self._make_card(self.grid_frame,tool,r,c)

    def _make_card(self,parent,tool,row,col):
        path=self.cfg.get(tool["key"],""); exists=bool(path) and os.path.isfile(path)
        card=ctk.CTkFrame(parent,fg_color=C["card"],corner_radius=10,border_width=1,
                           border_color=C["entry_border"])
        card.grid(row=row,column=col,sticky="nsew",padx=8,pady=8,ipadx=2,ipady=2)
        # Top accent
        ctk.CTkFrame(card,fg_color=tool["color"],height=3,corner_radius=0).pack(fill="x")
        inner=ctk.CTkFrame(card,fg_color="transparent"); inner.pack(fill="both",expand=True,padx=14,pady=10)
        top=ctk.CTkFrame(inner,fg_color="transparent"); top.pack(fill="x")
        ctk.CTkLabel(top,text=tool["icon"],font=("Segoe UI Emoji",22),text_color=C["text"]).pack(side="left",padx=(0,10))
        tblk=ctk.CTkFrame(top,fg_color="transparent"); tblk.pack(side="left",fill="x",expand=True)
        ctk.CTkLabel(tblk,text=tool["name"],font=("Segoe UI",11,"bold"),text_color=C["text"],anchor="w").pack(fill="x")
        ctk.CTkLabel(tblk,text="● Ready" if exists else "● Not set",font=("Segoe UI",8),
                     text_color="#52e0a0" if exists else "#ff6b6b",anchor="w").pack(fill="x")
        ctk.CTkLabel(inner,text=tool["desc"],font=("Segoe UI",9),text_color="#9ba5c2",
                     wraplength=380,justify="left",anchor="w").pack(fill="x",pady=(8,4))
        pt=path if len(path)<60 else "..."+path[-57:] if path else "(not set)"
        ctk.CTkLabel(inner,text=pt,font=("Consolas",8),text_color=C["muted"],anchor="w").pack(fill="x",pady=(2,8))
        btn_row=ctk.CTkFrame(inner,fg_color="transparent"); btn_row.pack(fill="x")
        lc=tool["color"] if exists else "#3a3f55"
        lb=mk_btn(btn_row,"▶  Launch",lc,self._darken(lc) if exists else "#3a3f55",
                   lambda t=tool:self._launch(t),w=110,h=32)
        lb.configure(state="normal" if exists else "disabled")
        lb.pack(side="left",padx=(0,6))
        mk_btn(btn_row,"🔧 Set Path",C["blue2"],"#1F3864",lambda t=tool:self._set_path(t),w=110,h=32).pack(side="left",padx=4)
        if exists:
            mk_btn(btn_row,"📂",C["blue2"],"#1F3864",lambda t=tool:self._open_folder(t),w=40,h=32).pack(side="left",padx=4)

    def _launch(self,tool):
        path=self.cfg.get(tool["key"],"")
        if not path or not os.path.isfile(path):
            messagebox.showwarning("Path Missing",f"{tool['name']} ka path set nahi.\n'Set Path' click karo."); return
        try:
            ext=os.path.splitext(path)[1].lower()
            if ext==".exe":
                subprocess.Popen([path],cwd=os.path.dirname(path))
            else:
                py=sys.executable
                pyw=py.replace("python.exe","pythonw.exe")
                exe=pyw if os.path.isfile(pyw) else py
                subprocess.Popen([exe,path],cwd=os.path.dirname(path),
                                  creationflags=getattr(subprocess,"CREATE_NEW_CONSOLE",0))
            self.status.configure(text=f"✅  Launched: {tool['name']}",text_color="#52e0a0")
        except Exception as e: messagebox.showerror("Launch Failed",f"Error:\n{e}")

    def _set_path(self,tool):
        current=self.cfg.get(tool["key"],"")
        initial=os.path.dirname(current) if current else str(Path.home())
        path=filedialog.askopenfilename(title=f"Select {tool['name']} script/exe",
                                         initialdir=initial,
                                         filetypes=[("Python/Exe","*.py *.pyw *.exe"),("All files","*.*")])
        if path:
            self.cfg[tool["key"]]=path; save_config(self.cfg)
            self.status.configure(text=f"✅  Path set: {tool['name']}",text_color="#52e0a0")
            self._render_cards()

    def _open_folder(self,tool):
        path=self.cfg.get(tool["key"],"")
        if path and os.path.isfile(path):
            try: os.startfile(os.path.dirname(path))
            except: pass

    def _do_scan(self):
        dirs=self.cfg.get("scan_dirs",[])
        if not dirs:
            messagebox.showwarning("No Scan Folders","Click '📁 Add Folder' to add folders to scan."); return
        results={}
        for base in dirs:
            for root,subdirs,files in os.walk(base):
                subdirs[:]=[d for d in subdirs if d not in {"__pycache__",".git","venv","node_modules"}]
                for f in files:
                    if not f.lower().endswith((".py",".pyw",".exe")): continue
                    stem=os.path.splitext(f.lower())[0]
                    for tool in MORE_TOOLS:
                        if tool["key"] in results: continue
                        for pat in tool["patterns"]:
                            if pat in stem:
                                results[tool["key"]]=os.path.join(root,f); break
        if not results: messagebox.showwarning("Nothing Found","No tools found in scan folders."); return
        new_count=0
        for key,path in results.items():
            if key not in self.cfg or not os.path.isfile(self.cfg.get(key,"")):
                self.cfg[key]=path; new_count+=1
        save_config(self.cfg); self._render_cards()
        messagebox.showinfo("Scan Complete!",f"✅ Found {len(results)} tools\nNewly set: {new_count}\n\nPaths saved to config.")

    def _add_folder(self):
        d=filedialog.askdirectory(title="Select folder to scan")
        if d:
            dirs=self.cfg.get("scan_dirs",[])
            if d not in dirs: dirs.append(d); self.cfg["scan_dirs"]=dirs; save_config(self.cfg)
            messagebox.showinfo("Added",f"Folder added:\n{d}\n\nNow click '🔍 Auto-Scan'.")

    @staticmethod
    def _darken(hex_color,factor=0.8):
        h=hex_color.lstrip("#")
        r,g,b=(int(h[i:i+2],16) for i in (0,2,4))
        return f"#{int(r*factor):02x}{int(g*factor):02x}{int(b*factor):02x}"

# ══════════════════════════════════════════════════════════════════════
# ░░░░░░░░░░░  MAIN APPLICATION  ░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░░
# ══════════════════════════════════════════════════════════════════════
class App(ctk.CTk):
    # Tab name → index mapping (used by --tab argument)
    TAB_NAMES = {
        "mis":      "📊  MIS Tool",
        "pdf":      "📄  PDF Toolkit",
        "feedback": "💬  Feedback Analyser",
        "email":    "📧  Email Extractor",
    }

    def __init__(self, start_tab=None):
        super().__init__()
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")
        self.start_tab = start_tab
        self.configure(fg_color=C["bg"])
        self.minsize(880, 620)
        self._build()

    def _build(self):
        # Title changes based on which tab opened
        tab_titles = {
            "mis":      ("📊  MIS Copilot Tool",       "Consolidate MIS · Copilot Analysis · 11 Refinery Units"),
            "pdf":      ("📄  PDF & Image Toolkit",     "Merge · Split · Outlook Auto-Load · Copilot OCR"),
            "feedback": ("💬  Feedback Analyser",       "MS Forms Excel → Sentiment Analysis via Copilot"),
            "email":    ("📧  Email ID Extractor",      "Mixed Text → Clean Email List with Separator"),
        }
        if self.start_tab and self.start_tab in tab_titles:
            main_title, sub_title = tab_titles[self.start_tab]
        else:
            main_title, sub_title = "⚡  IOCL L&D — Unified Toolkit", "MIS · PDF · Feedback · Email Extractor"

        self.title(f"{main_title}  ·  Amit Raj, RHQ")
        self.geometry("1020x760")

        # Header
        hdr = ctk.CTkFrame(self, fg_color=C["navy"], height=52, corner_radius=0)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        ctk.CTkLabel(hdr, text=main_title,
                     font=("Segoe UI", 16, "bold"),
                     text_color="white").pack(side="left", padx=20, pady=(14,0))
        ctk.CTkLabel(hdr, text=sub_title,
                     font=("Segoe UI", 9),
                     text_color="#93A8D4").pack(side="left", padx=(8,0), pady=(22,0))
        ctk.CTkLabel(hdr, text="Amit Raj  ·  Manager (L&D)  ·  RHQ Noida",
                     font=("Segoe UI", 9),
                     text_color="#93A8D4").pack(side="right", padx=20)

        # Main tabview
        nb = ctk.CTkTabview(self, fg_color=C["bg"],
            segmented_button_fg_color=C["card"],
            segmented_button_selected_color=C["orange"],
            segmented_button_selected_hover_color="#c87800",
            segmented_button_unselected_color=C["card"],
            text_color=C["text"], text_color_disabled=C["muted"])
        nb.pack(fill="both", expand=True, padx=0, pady=0)

        t1 = nb.add("📊  MIS Tool")
        t2 = nb.add("📄  PDF Toolkit")
        t3 = nb.add("💬  Feedback Analyser")
        t4 = nb.add("📧  Email Extractor")
        t5 = nb.add("🚀  More Tools")

        MISTool(t1).pack(fill="both", expand=True)
        PDFTool(t2).pack(fill="both", expand=True)
        FeedbackAnalyser(t3).pack(fill="both", expand=True)
        EmailExtractor(t4).pack(fill="both", expand=True)
        MoreTools(t5).pack(fill="both", expand=True)

        # Auto-switch to requested tab after UI builds
        if self.start_tab and self.start_tab in self.TAB_NAMES:
            self.after(100, lambda: nb.set(self.TAB_NAMES[self.start_tab]))

# ══════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    import sys
    # Usage: python IOCL_Toolkit.py [--tab mis|pdf|feedback|email]
    start_tab = None
    if "--tab" in sys.argv:
        idx = sys.argv.index("--tab")
        if idx + 1 < len(sys.argv):
            start_tab = sys.argv[idx + 1].lower()
    app = App(start_tab=start_tab)
    app.mainloop()
