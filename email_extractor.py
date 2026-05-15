"""
Email ID Extractor  —  IndianOil L&D
======================================
Mixed text (names + emails) paste karo → email IDs extract ho jaate hain
Output separator: newline / semicolon / comma / space

Install: pip install pywin32  (optional — for clipboard)
Run:     python email_extractor.py
"""

import re
import tkinter as tk
from tkinter import messagebox

# ── try win32 clipboard (better than tk clipboard on Windows) ──
try:
    import win32clipboard
    WIN32 = True
except ImportError:
    WIN32 = False

# ─────────────────────────────────────────────────────────────
# CORE LOGIC
# ─────────────────────────────────────────────────────────────
EMAIL_RE = re.compile(r'[a-zA-Z0-9._%+\-]+@[a-zA-Z0-9.\-]+\.[a-zA-Z]{2,}')

def extract_emails(raw_text: str) -> list[str]:
    """Find all unique emails in raw text, preserve order, lowercase."""
    found = EMAIL_RE.findall(raw_text)
    seen, unique = set(), []
    for e in found:
        el = e.lower().strip()
        if el not in seen:
            seen.add(el)
            unique.append(el)
    return unique

def set_clipboard(text: str):
    if WIN32:
        win32clipboard.OpenClipboard()
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardText(text, win32clipboard.CF_UNICODETEXT)
        win32clipboard.CloseClipboard()
    else:
        root.clipboard_clear()
        root.clipboard_append(text)
        root.update()

# ─────────────────────────────────────────────────────────────
# COLORS
# ─────────────────────────────────────────────────────────────
BG       = "#F0F4F8"
CARD     = "#FFFFFF"
HDR      = "#1F3864"
BTN_BLUE = "#0078D4"
BTN_GRN  = "#217346"
BTN_RED  = "#C00000"
BTN_GREY = "#555555"
FG       = "#1A1A2E"
FG_MID   = "#555555"
BORDER   = "#D0D7E3"

# ─────────────────────────────────────────────────────────────
# MAIN APP
# ─────────────────────────────────────────────────────────────
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Email ID Extractor  —  IndianOil L&D")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.minsize(640, 520)

        # separator variable: ";" | "," | "\n" | " "
        self.sep_var = tk.StringVar(value=";")

        self._build()
        self.geometry("720x600")
        self.update_idletasks()
        x = (self.winfo_screenwidth()  - 720) // 2
        y = (self.winfo_screenheight() - 600) // 2
        self.geometry(f"720x600+{x}+{y}")

    # ── UI ──────────────────────────────────────────────────
    def _build(self):
        # Header
        hdr = tk.Frame(self, bg=HDR, pady=10)
        hdr.pack(fill="x")
        tk.Label(hdr, text="📧  Email ID Extractor",
                 font=("Segoe UI", 15, "bold"),
                 bg=HDR, fg="white").pack()
        tk.Label(hdr, text="Mixed text (names + emails) paste karo  →  clean email list milega",
                 font=("Segoe UI", 9), bg=HDR, fg="#BDD7EE").pack()

        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True, padx=16, pady=12)
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(1, weight=1)
        body.rowconfigure(3, weight=1)

        # ── INPUT ────────────────────────────────────────────
        tk.Label(body, text="📋  Input  (paste anything — names, emails, mixed text):",
                 font=("Segoe UI", 10, "bold"), bg=BG, fg=HDR,
                 anchor="w").grid(row=0, column=0, columnspan=2,
                                  sticky="w", pady=(0, 4))

        in_frame = tk.Frame(body, bg=BORDER, bd=1)
        in_frame.grid(row=1, column=0, columnspan=2, sticky="nsew", pady=(0, 8))

        self.txt_in = tk.Text(in_frame,
                              font=("Consolas", 10), bg=CARD, fg=FG,
                              relief="flat", wrap="word",
                              padx=8, pady=6, undo=True)
        sb_in = tk.Scrollbar(in_frame, orient="vertical",
                             command=self.txt_in.yview)
        self.txt_in.configure(yscrollcommand=sb_in.set)
        self.txt_in.pack(side="left", fill="both", expand=True)
        sb_in.pack(side="right", fill="y")
        self.txt_in.bind("<Control-v>", lambda e: self.after(50, self._auto_extract))
        self.txt_in.bind("<Control-V>", lambda e: self.after(50, self._auto_extract))

        # ── ACTION BUTTONS row ───────────────────────────────
        btn_row = tk.Frame(body, bg=BG)
        btn_row.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(0, 8))

        def btn(parent, text, bg, cmd, width=None):
            b = tk.Button(parent, text=text, bg=bg, fg="white",
                          font=("Segoe UI", 9, "bold"),
                          relief="flat", cursor="hand2",
                          padx=10, pady=6, command=cmd,
                          width=width or 0)
            b.pack(side="left", padx=4)
            b.bind("<Enter>", lambda e: b.configure(bg=_darken(bg)))
            b.bind("<Leave>", lambda e: b.configure(bg=bg))
            return b

        btn(btn_row, "⚡  Extract",    BTN_BLUE, self._extract)
        btn(btn_row, "⬇  Paste & Extract", "#6C3483", self._paste_and_extract)
        btn(btn_row, "🗑  Clear All",  BTN_RED,  self._clear_all)

        # separator options (right side)
        sep_frame = tk.Frame(btn_row, bg=BG)
        sep_frame.pack(side="right", padx=8)
        tk.Label(sep_frame, text="Output separator:",
                 font=("Segoe UI", 9), bg=BG, fg=FG_MID).pack(side="left", padx=(0, 6))

        for label, val in [("  ;  (semicolon)", ";"),
                            ("  ,  (comma)",     ","),
                            ("newline",          "\n"),
                            ("space",            " ")]:
            tk.Radiobutton(sep_frame, text=label,
                           variable=self.sep_var, value=val,
                           font=("Segoe UI", 9), bg=BG, fg=FG,
                           activebackground=BG,
                           selectcolor="#D0E8FF",
                           command=self._reformat_output).pack(side="left")

        # ── OUTPUT ───────────────────────────────────────────
        out_hdr = tk.Frame(body, bg=BG)
        out_hdr.grid(row=3, column=0, columnspan=2, sticky="nsew")
        body.rowconfigure(3, weight=1)

        out_top = tk.Frame(out_hdr, bg=BG)
        out_top.pack(fill="x", pady=(0, 4))
        self.lbl_count = tk.Label(out_top,
                                  text="📤  Output  (0 emails found)",
                                  font=("Segoe UI", 10, "bold"),
                                  bg=BG, fg=HDR, anchor="w")
        self.lbl_count.pack(side="left")

        btn(out_top, "📋  Copy All",  BTN_GRN,  self._copy_all)
        btn(out_top, "🔄  Reformat",  BTN_GREY, self._reformat_output)

        out_frame = tk.Frame(out_hdr, bg=BORDER, bd=1)
        out_frame.pack(fill="both", expand=True)

        self.txt_out = tk.Text(out_frame,
                               font=("Consolas", 10), bg="#F8FFFE", fg="#004D40",
                               relief="flat", wrap="word",
                               padx=8, pady=6)
        sb_out = tk.Scrollbar(out_frame, orient="vertical",
                              command=self.txt_out.yview)
        self.txt_out.configure(yscrollcommand=sb_out.set)
        self.txt_out.pack(side="left", fill="both", expand=True)
        sb_out.pack(side="right", fill="y")

        # Status bar
        self.lbl_status = tk.Label(self, text="Ready — paste text above and click Extract",
                                   font=("Segoe UI", 9), bg=HDR, fg="#BDD7EE",
                                   anchor="w", padx=12, pady=4)
        self.lbl_status.pack(fill="x", side="bottom")

        # store extracted emails for reformat
        self._emails: list[str] = []

    # ── ACTIONS ─────────────────────────────────────────────
    def _extract(self):
        raw = self.txt_in.get("1.0", "end")
        self._emails = extract_emails(raw)
        self._render_output()

    def _auto_extract(self):
        """Auto-extract when user pastes into input box."""
        raw = self.txt_in.get("1.0", "end")
        if raw.strip():
            self._emails = extract_emails(raw)
            self._render_output()

    def _paste_and_extract(self):
        """Get clipboard content, put in input, then extract."""
        try:
            if WIN32:
                win32clipboard.OpenClipboard()
                text = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
                win32clipboard.CloseClipboard()
            else:
                text = self.clipboard_get()
        except Exception:
            text = ""
        if not text.strip():
            self._status("Clipboard is empty.", error=True)
            return
        self.txt_in.delete("1.0", "end")
        self.txt_in.insert("1.0", text)
        self._emails = extract_emails(text)
        self._render_output()

    def _render_output(self):
        sep = self.sep_var.get()
        out = sep.join(self._emails) if self._emails else ""
        self.txt_out.configure(state="normal")
        self.txt_out.delete("1.0", "end")
        self.txt_out.insert("1.0", out)
        self.txt_out.configure(state="disabled")
        n = len(self._emails)
        self.lbl_count.configure(text=f"📤  Output  ({n} email{'s' if n!=1 else ''} found)")
        self._status(f"✅  {n} email ID{'s' if n!=1 else ''} extracted." if n
                     else "⚠️  No email addresses found in input.")

    def _reformat_output(self):
        """Re-join already extracted emails with new separator."""
        if self._emails:
            self._render_output()

    def _copy_all(self):
        if not self._emails:
            self._status("Nothing to copy.", error=True)
            return
        sep  = self.sep_var.get()
        text = sep.join(self._emails)
        set_clipboard(text)
        n = len(self._emails)
        self._status(f"📋  Copied {n} email ID{'s' if n!=1 else ''} to clipboard!")

    def _clear_all(self):
        self.txt_in.delete("1.0", "end")
        self.txt_out.configure(state="normal")
        self.txt_out.delete("1.0", "end")
        self.txt_out.configure(state="disabled")
        self._emails = []
        self.lbl_count.configure(text="📤  Output  (0 emails found)")
        self._status("Cleared.")

    def _status(self, msg, error=False):
        self.lbl_status.configure(text=msg,
                                  fg="#FFB3B3" if error else "#BDD7EE")


# ── helper ───────────────────────────────────────────────────
def _darken(hex_color: str, factor=0.85) -> str:
    hex_color = hex_color.lstrip("#")
    r, g, b = (int(hex_color[i:i+2], 16) for i in (0, 2, 4))
    return f"#{int(r*factor):02x}{int(g*factor):02x}{int(b*factor):02x}"


# ─────────────────────────────────────────────────────────────
if __name__ == "__main__":
    root = App()
    root.mainloop()
