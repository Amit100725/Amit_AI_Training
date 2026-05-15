"""
╔══════════════════════════════════════════════════════════════╗
║        IOCL L&D — Master Launcher  v2.1                    ║
║        Amit Raj · Manager (L&D) · Refineries HQ, Noida     ║
╠══════════════════════════════════════════════════════════════╣
║  8 Tools — one launcher window                              ║
║   1. MIS Copilot Tool           (tab in IOCL_Toolkit.py)   ║
║   2. PDF & Image Toolkit         (tab in IOCL_Toolkit.py)  ║
║   3. Training Feedback Analyser  (tab in IOCL_Toolkit.py)  ║
║   4. Email ID Extractor          (tab in IOCL_Toolkit.py)  ║
║   5. Training Exposure Analysis  (No_Training_Analysis.py)  ║
║   6. YHR93 Auto-Mailer           (yhr93_updated.py)        ║
║   7. SwadhyayaNXT Report         (SwadhyayaNXT_Report.py)  ║
║   8. Email Extractor Standalone  (email_extractor.py)      ║
╠══════════════════════════════════════════════════════════════╣
║  First run: click "📁 Change Tool Folder"                   ║
║  Paths auto-saved permanently                               ║
╠══════════════════════════════════════════════════════════════╣
║  Build .exe:                                                ║
║    pip install pyinstaller                                  ║
║    pyinstaller --onefile --windowed                         ║
║      --collect-all customtkinter                            ║
║      --name "IOCL_Launcher" IOCL_Launcher.py               ║
╚══════════════════════════════════════════════════════════════╝
"""

import os, sys, json, subprocess
import tkinter as tk
from tkinter import filedialog, messagebox
from pathlib import Path
import customtkinter as ctk

# ── Persistent config ─────────────────────────────────────────
APPDATA  = Path(os.environ.get("APPDATA", Path.home())) / "IOCL_Launcher"
APPDATA.mkdir(parents=True, exist_ok=True)
CFG_FILE = APPDATA / "config.json"

# ══════════════════════════════════════════════════════════════
# TOOLS REGISTRY
# Tools 1-4: tabs inside IOCL_Toolkit.py — same file, --tab arg
# Tools 5-8: standalone .py files
# ══════════════════════════════════════════════════════════════
TOOLS = [
    {
        "key":     "mis",
        "icon":    "📊",
        "name":    "MIS Copilot Tool",
        "subtitle":"4 workflows · 11 refinery units · Copilot analysis",
        "desc":    (
            "Monthly MIS consolidation across 11 refinery units:\n"
            "  ① Single consolidated file → Copilot\n"
            "  ② Multiple files → Year-on-Year comparison\n"
            "  ③ Single 13-sheet raw MIS → consolidate → Copilot\n"
            "  ④ Multiple 13-sheet files → merge all → Copilot\n"
            "Copilot categories: Safety · AI/Digital · Behavioural · Technical · YoY · Custom"
        ),
        "file":    "IOCL_Toolkit.py",
        "tab_arg": "mis",
        "color":   "#4f8ef7",
        "tags":    ["MIS","Copilot","11 Units","Consolidation","YoY"],
    },
    {
        "key":     "pdf",
        "icon":    "📄",
        "name":    "PDF & Image Toolkit",
        "subtitle":"Merge · Split · Outlook auto-load · Copilot OCR",
        "desc":    (
            "Complete PDF handling tool:\n"
            "  🔀 Merge — PDFs + images, Outlook auto-load from open email,\n"
            "     Ctrl+V paste, real-time size tracker, Forward via Outlook\n"
            "  ✂️  Split — page ranges, forward split files via email\n"
            "  🤖 Copilot OCR — internship docs → structured data extraction"
        ),
        "file":    "IOCL_Toolkit.py",
        "tab_arg": "pdf",
        "color":   "#fb7185",
        "tags":    ["PDF","Merge","Split","Outlook","OCR","Copilot"],
    },
    {
        "key":     "feedback",
        "icon":    "💬",
        "name":    "Training Feedback Analyser",
        "subtitle":"MS Forms Excel → Copilot sentiment + insights",
        "desc":    (
            "Analyse training feedback from MS Forms:\n"
            "  🔍 Auto-detects subjective feedback column\n"
            "  ⚙️  Manual override dropdown if needed\n"
            "  📋 Prompt auto-revises with actual column names\n"
            "  🤖 Copilot adds: Sentiment column · Summary chart · 5-7 key insights\n"
            "  💾 Saves to OneDrive → appears in Copilot recent files"
        ),
        "file":    "IOCL_Toolkit.py",
        "tab_arg": "feedback",
        "color":   "#c084fc",
        "tags":    ["Feedback","MS Forms","Sentiment","Copilot","Analysis"],
    },
    {
        "key":     "email_ext",
        "icon":    "📧",
        "name":    "Email ID Extractor",
        "subtitle":"Mixed text → clean email list with separator",
        "desc":    (
            "Extract email IDs from any mixed text:\n"
            "  📋 Paste names + emails → only valid IDs extracted\n"
            "  ⚙️  Separator: semicolon ; · comma , · newline · space\n"
            "  ⬇️  Paste & Extract — directly from clipboard\n"
            "  📋 Copy All — perfect for Outlook To/CC fields"
        ),
        "file":    "IOCL_Toolkit.py",
        "tab_arg": "email",
        "color":   "#38bdf8",
        "tags":    ["Email","Extract","Clipboard","Outlook","Separator"],
    },
    {
        "key":     "no_training",
        "icon":    "🚫",
        "name":    "Training Exposure Analysis",
        "subtitle":"YHR93 + YHR65 → No-Training Report + Copilot AI",
        "desc":    (
            "Identify employees with NO training exposure:\n"
            "  📂 Load YHR93 master + YHR65 training file\n"
            "  📊 In-app dashboard: pie + grouped bar charts\n"
            "  📋 Styled Excel: Officer · Staff · Summary Dashboard + chart\n"
            "  🤖 Copilot tab: age/grade/location analysis prompt\n"
            "  📜 Activity log with full run history"
        ),
        "file":    "No_Training_Analysis.py",
        "tab_arg": None,
        "color":   "#C0392B",
        "tags":    ["YHR93","YHR65","No-Training","Charts","Copilot"],
    },
    {
        "key":     "yhr93",
        "icon":    "📤",
        "name":    "YHR93 Auto-Mailer",
        "subtitle":"SAP export → clean lists + Excel formulas + Outlook",
        "desc":    (
            "Process YHR93 SAP master export:\n"
            "  🗂️  Auto-extracts CGM / GM / Officers / RHQ lists\n"
            "  📊  Generates clean Excel with embedded formulas\n"
            "  📧  Creates Outlook email draft — one click send\n"
            "  ⚡  Raw Convert mode for quick extraction without email"
        ),
        "file":    "yhr93_updated.py",
        "tab_arg": None,
        "color":   "#e8a000",
        "tags":    ["YHR93","SAP","Email","Outlook","Excel","Formulas"],
    },
    {
        "key":     "swadhyay",
        "icon":    "📘",
        "name":    "SwadhyayaNXT Report Generator",
        "subtitle":"CSV + YHR93 → Completion Report + Comparison",
        "desc":    (
            "Generate SwadhyayaNXT learning drive completion reports:\n"
            "  📑  Processes completion CSVs from SwadhyayaNXT portal\n"
            "  👥  Cross-references YHR93 master data\n"
            "  📊  Side-by-side comparison across two dates\n"
            "  🗂️  Separates Officer / Staff output sheets\n"
            "  📧  Email integration for sharing reports"
        ),
        "file":    "SwadhyayaNXT_Report.py",
        "tab_arg": None,
        "color":   "#38bdf8",
        "tags":    ["SwadhyayaNXT","CSV","YHR93","Report","Comparison"],
    },
    {
        "key":     "email_sa",
        "icon":    "✉️",
        "name":    "Email Extractor (Standalone)",
        "subtitle":"No toolkit needed — runs independently",
        "desc":    (
            "Standalone email ID extractor:\n"
            "  📋 Paste any mixed text (names + emails)\n"
            "  🔍 Extracts only valid email addresses via regex\n"
            "  ⚙️  Output separator: ; , newline or space\n"
            "  📋 One-click Copy All to clipboard"
        ),
        "file":    "email_extractor.py",
        "tab_arg": None,
        "color":   "#52e0a0",
        "tags":    ["Email","Extract","Standalone","Clipboard"],
    },
]

# ── Groups for visual separator ────────────────────────────────
TOOLKIT_TOOLS    = [t for t in TOOLS if t["file"] == "IOCL_Toolkit.py"]
STANDALONE_TOOLS = [t for t in TOOLS if t["file"] != "IOCL_Toolkit.py"]

# ══════════════════════════════════════════════════════════════
# CONFIG HELPERS
# ══════════════════════════════════════════════════════════════
def load_cfg():
    if CFG_FILE.exists():
        try: return json.loads(CFG_FILE.read_text(encoding="utf-8"))
        except: pass
    return {"paths": {}}

def save_cfg(cfg):
    CFG_FILE.write_text(json.dumps(cfg, indent=2), encoding="utf-8")

def auto_detect(folder):
    fp = Path(folder)
    found = {}
    launcher_name = Path(sys.argv[0]).stem.lower()  # exclude self
    for tool in TOOLS:
        # EXACT filename match only — no fuzzy (prevents launcher launching itself)
        c = fp / tool["file"]
        if c.is_file() and c.stem.lower() != launcher_name:
            found[tool["key"]] = str(c)
    return found

def detect_from_script_folder():
    return auto_detect(Path(sys.argv[0]).parent)

def launch_tool(path, tab_arg=None):
    p = Path(path)
    if not p.exists():
        messagebox.showerror("File Missing",
            f"File not found:\n{p}\n\nUse '🔧 Set Path' to update.")
        return
    cwd = str(p.parent)
    if p.suffix.lower() == ".exe":
        subprocess.Popen([str(p)], cwd=cwd)
    else:
        py  = sys.executable
        pyw = py.replace("python.exe", "pythonw.exe")
        exe = pyw if Path(pyw).is_file() else py
        cmd = [exe, str(p)]
        if tab_arg:
            cmd += ["--tab", tab_arg]
        subprocess.Popen(cmd, cwd=cwd,
                         creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0))

# ══════════════════════════════════════════════════════════════
# COLOURS
# ══════════════════════════════════════════════════════════════
BG, SURFACE = "#0d0f14", "#141720"
CARD, BORDER = "#1a1e2e", "#252a3d"
TEXT, MUTED  = "#e2e6f0", "#6b7499"
NAVY, ACCENT = "#1B2A6B", "#E87722"
GREEN, RED   = "#52e0a0", "#ff6b6b"

def darken(h, f=0.80):
    h = h.lstrip("#")
    r,g,b = (int(h[i:i+2],16) for i in (0,2,4))
    return f"#{int(r*f):02x}{int(g*f):02x}{int(b*f):02x}"

# ══════════════════════════════════════════════════════════════
# TOOL CARD
# ══════════════════════════════════════════════════════════════
class ToolCard(ctk.CTkFrame):
    def __init__(self, parent, tool, path, on_set_path, **kw):
        super().__init__(parent, fg_color=CARD, corner_radius=14,
                         border_width=1, border_color=BORDER, **kw)
        self.tool = tool; self.path = path
        self.on_set_path = on_set_path
        self._build()

    def _build(self):
        t = self.tool
        exists = bool(self.path) and os.path.isfile(self.path)
        col = t["color"]

        ctk.CTkFrame(self, fg_color=col, height=4, corner_radius=0).pack(fill="x")

        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=16, pady=(12,10))

        # Header
        hdr = ctk.CTkFrame(body, fg_color="transparent")
        hdr.pack(fill="x", pady=(0,6))

        ctk.CTkLabel(hdr, text=t["icon"],
                     font=("Segoe UI Emoji", 26),
                     text_color=TEXT).pack(side="left", padx=(0,12))

        tblk = ctk.CTkFrame(hdr, fg_color="transparent")
        tblk.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(tblk, text=t["name"],
                     font=("Segoe UI",13,"bold"),
                     text_color=TEXT, anchor="w").pack(fill="x")
        ctk.CTkLabel(tblk, text=t["subtitle"],
                     font=("Segoe UI",9),
                     text_color=MUTED, anchor="w").pack(fill="x")

        ctk.CTkLabel(hdr,
                     text="● Ready" if exists else "● Not set",
                     font=("Segoe UI",9,"bold"),
                     text_color=GREEN if exists else RED
                     ).pack(side="right", anchor="n")

        # Description
        ctk.CTkLabel(body, text=t["desc"],
                     font=("Segoe UI",9), text_color="#9ba5c2",
                     wraplength=440, justify="left", anchor="w"
                     ).pack(fill="x", pady=(0,6))

        # Tags
        tr = ctk.CTkFrame(body, fg_color="transparent")
        tr.pack(fill="x", pady=(0,6))
        for tag in t.get("tags",[])[:6]:
            ctk.CTkLabel(tr, text=tag,
                         fg_color="#1f2640", text_color=MUTED,
                         font=("Segoe UI",8), corner_radius=4,
                         padx=7, pady=2).pack(side="left", padx=(0,4))

        # Path
        pt = (self.path if len(self.path)<58 else "…"+self.path[-55:]) if self.path else f"(looking for: {t['file']})"
        ctk.CTkLabel(body, text=pt,
                     font=("Consolas",8), text_color=MUTED,
                     anchor="w").pack(fill="x", pady=(0,10))

        # Buttons
        br = ctk.CTkFrame(body, fg_color="transparent")
        br.pack(fill="x")

        lc = col if exists else "#2a2f40"
        ctk.CTkButton(br, text="▶   Launch",
                      fg_color=lc, hover_color=darken(lc) if exists else lc,
                      text_color="#0d0f14" if exists else MUTED,
                      font=("Segoe UI",11,"bold"),
                      width=130, height=36,
                      state="normal" if exists else "disabled",
                      command=self._launch).pack(side="left", padx=(0,8))

        ctk.CTkButton(br, text="🔧  Set Path",
                      fg_color=BORDER, hover_color="#2e3550",
                      text_color=TEXT, font=("Segoe UI",10,"bold"),
                      width=120, height=36,
                      command=lambda: self.on_set_path(self.tool)
                      ).pack(side="left", padx=(0,8))

        if exists:
            ctk.CTkButton(br, text="📂",
                          fg_color=BORDER, hover_color="#2e3550",
                          text_color=TEXT, font=("Segoe UI",10),
                          width=42, height=36,
                          command=self._open_folder).pack(side="left")

    def _launch(self):
        if self.path: launch_tool(self.path, self.tool.get("tab_arg"))

    def _open_folder(self):
        if self.path and os.path.isfile(self.path):
            try: os.startfile(os.path.dirname(self.path))
            except: pass


# ══════════════════════════════════════════════════════════════
# GROUP SEPARATOR
# ══════════════════════════════════════════════════════════════
def make_separator(parent, label, row):
    sep = ctk.CTkFrame(parent, fg_color="transparent", height=38)
    sep.grid(row=row, column=0, columnspan=2, sticky="ew",
             padx=8, pady=(20,2))
    sep.columnconfigure(0, weight=1)
    ctk.CTkFrame(sep, fg_color=BORDER, height=1).grid(
        row=0, column=0, sticky="ew", pady=18)
    ctk.CTkLabel(sep, text=f"  {label}  ",
                 font=("Segoe UI",10,"bold"),
                 text_color=MUTED,
                 fg_color=BG).place(relx=0.5, rely=0.5, anchor="center")


# ══════════════════════════════════════════════════════════════
# MAIN LAUNCHER
# ══════════════════════════════════════════════════════════════
class Launcher(ctk.CTk):
    def __init__(self):
        super().__init__()
        ctk.set_appearance_mode("Dark")
        ctk.set_default_color_theme("blue")
        self.title("IOCL L&D — Tool Launcher  ·  Amit Raj, RHQ Noida")
        self.geometry("1040x940")
        self.minsize(880, 720)
        self.configure(fg_color=BG)
        self.cfg = load_cfg()
        self._first_run_detect()
        self._build()

    def _first_run_detect(self):
        if not self.cfg.get("paths"):
            found = detect_from_script_folder()
            if found:
                self.cfg["paths"] = found
                save_cfg(self.cfg)

    def _build(self):
        # ── Header ─────────────────────────────────────────────
        hdr = ctk.CTkFrame(self, fg_color=NAVY, height=68, corner_radius=0)
        hdr.pack(fill="x"); hdr.pack_propagate(False)

        lft = ctk.CTkFrame(hdr, fg_color="transparent")
        lft.pack(side="left", fill="y", padx=20)
        ctk.CTkLabel(lft, text="⚡  IOCL L&D — Tool Launcher",
                     font=("Segoe UI",18,"bold"),
                     text_color="white").pack(anchor="w", pady=(16,0))
        ctk.CTkLabel(lft,
                     text="Amit Raj  ·  Manager (L&D)  ·  Refineries HQ, Noida",
                     font=("Segoe UI",9), text_color="#93A8D4").pack(anchor="w")

        rgt = ctk.CTkFrame(hdr, fg_color="transparent")
        rgt.pack(side="right", fill="y", padx=20)
        ctk.CTkButton(rgt, text="📁  Change Tool Folder",
                      fg_color=BORDER, hover_color="#2e3550",
                      text_color=TEXT, font=("Segoe UI",10,"bold"),
                      width=190, height=36,
                      command=self._browse_folder).pack(pady=16)

        # ── Stats bar ──────────────────────────────────────────
        stats = ctk.CTkFrame(self, fg_color=SURFACE, height=44, corner_radius=0)
        stats.pack(fill="x"); stats.pack_propagate(False)

        si = ctk.CTkFrame(stats, fg_color="transparent")
        si.pack(side="left", fill="y", padx=20)

        paths = self.cfg.get("paths", {})
        ready = sum(1 for t in TOOLS if os.path.isfile(paths.get(t["key"],"")))

        self.stats_lbl = ctk.CTkLabel(si,
                     text=f"🟢  {ready} / {len(TOOLS)} tools ready",
                     font=("Segoe UI",10,"bold"),
                     text_color=GREEN if ready==len(TOOLS) else "#f39c12")
        self.stats_lbl.pack(side="left", pady=12)
        ctk.CTkLabel(si, text=f"  ·  Config: {CFG_FILE}",
                     font=("Consolas",8),
                     text_color=MUTED).pack(side="left")

        ctk.CTkLabel(stats,
                     text="Tools 1–4 open tabs in IOCL_Toolkit.py  ·  Tools 5–8 are standalone",
                     font=("Segoe UI",9), text_color=MUTED
                     ).pack(side="right", padx=20, pady=12)

        # ── Scroll canvas ──────────────────────────────────────
        outer = ctk.CTkFrame(self, fg_color=BG)
        outer.pack(fill="both", expand=True, padx=16, pady=(12,4))

        canvas = tk.Canvas(outer, bg=BG, highlightthickness=0)
        scroll = ctk.CTkScrollbar(outer, command=canvas.yview,
                                   fg_color=SURFACE,
                                   button_color=BORDER,
                                   button_hover_color="#3a3f55")
        canvas.configure(yscrollcommand=scroll.set)
        canvas.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")

        self.cf = ctk.CTkFrame(canvas, fg_color=BG)
        self._cwin = canvas.create_window((0,0), window=self.cf, anchor="nw")

        def _resize(_=None):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(self._cwin, width=canvas.winfo_width())

        self.cf.bind("<Configure>", _resize)
        canvas.bind("<Configure>", _resize)
        canvas.bind_all("<MouseWheel>",
                        lambda e: canvas.yview_scroll(
                            int(-1*(e.delta/120)), "units"))

        self._render_cards()

        # ── Footer ─────────────────────────────────────────────
        foot = ctk.CTkFrame(self, fg_color=SURFACE, height=36, corner_radius=0)
        foot.pack(fill="x", side="bottom"); foot.pack_propagate(False)
        ctk.CTkLabel(foot,
                     text="🔒  All tools run locally · No data sent to cloud · "
                          "Copilot: Python only opens browser + copies prompt — credentials never leave Edge",
                     font=("Segoe UI",8), text_color=MUTED
                     ).pack(side="left", padx=20, pady=8)

    def _render_cards(self):
        for w in self.cf.winfo_children(): w.destroy()
        self.cf.columnconfigure(0, weight=1, uniform="col")
        self.cf.columnconfigure(1, weight=1, uniform="col")

        paths = self.cfg.get("paths", {})
        grid_row = 0

        # Group 1 — IOCL_Toolkit tabs
        make_separator(self.cf,
                       "── From IOCL_Toolkit.py  (one file, 4 direct-open tabs) ──",
                       grid_row)
        grid_row += 1

        for i, tool in enumerate(TOOLKIT_TOOLS):
            path = paths.get(tool["key"], "")
            ToolCard(self.cf, tool, path,
                     on_set_path=self._set_path).grid(
                row=grid_row + i//2, column=i%2,
                sticky="nsew", padx=8, pady=6)
        grid_row += (len(TOOLKIT_TOOLS) + 1) // 2

        # Group 2 — Standalone tools
        make_separator(self.cf,
                       "── Standalone Tools (individual .py files) ──",
                       grid_row)
        grid_row += 1

        for i, tool in enumerate(STANDALONE_TOOLS):
            path = paths.get(tool["key"], "")
            ToolCard(self.cf, tool, path,
                     on_set_path=self._set_path).grid(
                row=grid_row + i//2, column=i%2,
                sticky="nsew", padx=8, pady=6)

    def _set_path(self, tool):
        current = self.cfg.get("paths", {}).get(tool["key"], "")
        initial = os.path.dirname(current) if current else str(Path.home())
        path = filedialog.askopenfilename(
            title=f"Select '{tool['name']}' file",
            initialdir=initial,
            filetypes=[("Python / Exe","*.py *.pyw *.exe"),
                       ("All files","*.*")])
        if path:
            self.cfg.setdefault("paths", {})[tool["key"]] = path
            save_cfg(self.cfg)
            self._refresh()

    def _browse_folder(self):
        folder = filedialog.askdirectory(
            title="Select folder where IOCL tools are saved")
        if not folder: return
        found = auto_detect(folder)
        paths = self.cfg.setdefault("paths", {})
        new_cnt = 0
        for key, p in found.items():
            if key not in paths or not os.path.isfile(paths.get(key,"")):
                paths[key] = p; new_cnt += 1
        save_cfg(self.cfg)
        self._refresh()
        if not found:
            messagebox.showwarning("Nothing found",
                f"No recognised files in:\n{folder}\n\n"
                "Use '🔧 Set Path' on each card.")
        else:
            messagebox.showinfo("Done!",
                f"✅  Found {len(found)} / {len(TOOLS)} tools\n"
                f"Newly set: {new_cnt}\n\n"
                "Remaining: use '🔧 Set Path'.")

    def _refresh(self):
        paths = self.cfg.get("paths", {})
        ready = sum(1 for t in TOOLS if os.path.isfile(paths.get(t["key"],"")))
        self.stats_lbl.configure(
            text=f"🟢  {ready} / {len(TOOLS)} tools ready",
            text_color=GREEN if ready==len(TOOLS) else "#f39c12")
        self._render_cards()


# ══════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = Launcher()
    app.mainloop()
