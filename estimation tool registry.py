"""
Elevator SW Estimation Tool
===========================
Page 1  — Feature selection + SW hour estimation
Page 2  — Feature detail / I/O view
Page 3  — Jira Dashboard
           Left  : Feature list (DOE, VFD, Door Control …)
           Right : Sale orders for selected feature
                   Each row → Sale Order | Dev Est | Dev Spent | IT Est | IT Spent | Total
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import csv, json, re, threading, base64, io
from datetime import datetime
import platform

# ── Windows Registry helpers ──────────────────────────────────
_REG_PATH = r"Software\KONE\ElevatorSWEstimation"

def reg_save(key, value):
    """Save a string value to Windows Registry."""
    try:
        import winreg
        with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER,
                                _REG_PATH, 0,
                                winreg.KEY_SET_VALUE) as k:
            winreg.SetValueEx(k, key, 0, winreg.REG_SZ, value)
        return True
    except Exception:
        return False

def reg_load(key, default=""):
    """Load a string value from Windows Registry."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            _REG_PATH, 0,
                            winreg.KEY_READ) as k:
            val, _ = winreg.QueryValueEx(k, key)
            return val or default
    except Exception:
        return default

def reg_delete(key):
    """Delete a value from Windows Registry."""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER,
                            _REG_PATH, 0,
                            winreg.KEY_SET_VALUE) as k:
            winreg.DeleteValue(k, key)
    except Exception:
        pass

try:
    import requests
    from requests.auth import HTTPBasicAuth
except ImportError:
    requests = None

# ── Embedded C-SW logo (base64 PNG) ──────────────────────────
_CSW_LOGO_B64 = (
    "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"
)

def _make_logo_image(size=48):
    """Decode embedded logo and return a tk.PhotoImage sized to fit topbar."""
    try:
        from PIL import Image, ImageTk
        data = base64.b64decode(_CSW_LOGO_B64)
        img  = Image.open(io.BytesIO(data))
        h    = size
        w    = int(img.width * h / img.height)
        img  = img.resize((w, h), Image.LANCZOS)
        return ImageTk.PhotoImage(img)
    except Exception:
        return None  # PIL not available — fall back to text

    requests = None

# ─────────────────────────────────────────────────────────────
#  JIRA CONFIG  — edit these or enter them in the Settings tab
# ─────────────────────────────────────────────────────────────
JIRA_BASE    = "https://kone.atlassian.net"
JIRA_PROJECT = "CSW"
JIRA_EMAIL   = ""          # filled by user in UI
JIRA_TOKEN   = ""          # filled by user in UI

# Features shown in left panel of Jira Dashboard
# Each entry: display label  +  keyword that appears at END of epic name
JIRA_FEATURES_DEFAULT = [
    ("DOE", "DOE"),
    ("HGS", "HGS"),
    ("EBD", "EBD"),
    ("OCL AT", "OCL"),
    ("FRD", "FRD"),
    ("FRE", "FRE"),
    ("AGV", "AGV"),
    ("PGA", "PGA"),
    ("Auto car call", "Auto car call"),
    ("Manual Mode", "Manual Mode"),
]



# ─────────────────────────────────────────────────────────────
#  DESIGN SYSTEM  —  Professional dark-navy + white card
# ─────────────────────────────────────────────────────────────
# Background layers
BG      = "#0B0F19"      # deepest background
PANEL   = "#141927"      # card / panel background
PANEL2  = "#1C2333"      # raised panel / header strip
PANEL3  = "#242D42"      # table header / hover
BORDER  = "#2E3A52"      # subtle border

# Brand colours
ACCENT  = "#4A9EFF"      # primary blue (links, headings)
ACCENT2 = "#FF9A3C"      # amber (spent/actual hours)
ACCENT3 = "#A78BFA"      # violet (features)
GREEN   = "#34D399"      # green (estimated hours)
RED     = "#F87171"      # red (danger / error)
GOLD    = "#FCD34D"      # gold (PDM number — clickable)
TEAL    = "#2DD4BF"      # teal (CSW ID)

# Text
TEXT    = "#E8EDF5"      # primary text
SUBTEXT = "#8896B3"      # secondary / muted text
DIMTEXT = "#4A5568"      # very muted / placeholder

# Table
ROW_ALT = "#171E2E"      # alternating row
SEL_BG  = "#1E3A5C"      # selected background
SEL_BRD = "#4A9EFF"      # selected border
SUBTOT  = "#1C2A42"      # subtotal row

# Buttons
BTN_FG  = "#FFFFFF"
PURPLE  = "#A78BFA"

# ── Typography ────────────────────────────────────────────────
# Uses Segoe UI on Windows, falls back to system sans
import platform
_OS = platform.system()
if _OS == "Windows":
    _F_TITLE  = "Segoe UI"
    _F_BODY   = "Segoe UI"
    _F_MONO   = "Consolas"
elif _OS == "Darwin":
    _F_TITLE  = "SF Pro Display"
    _F_BODY   = "SF Pro Text"
    _F_MONO   = "Menlo"
else:
    _F_TITLE  = "DejaVu Sans"
    _F_BODY   = "DejaVu Sans"
    _F_MONO   = "DejaVu Sans Mono"

# Font definitions
FH1  = (_F_TITLE, 18, "bold")    # Page title
FH2  = (_F_TITLE, 13, "bold")    # Section heading
FH3  = (_F_BODY,  11, "bold")    # Sub-heading
FB   = (_F_BODY,  10, "bold")    # Bold body
FSM  = (_F_BODY,  10)            # Regular body
FTAG = (_F_BODY,   9)            # Tag / caption
FBOD = (_F_BODY,  11)            # Larger body
FMONO= (_F_MONO,  10)            # Monospace (code/IDs)
FMONOSM=(_F_MONO,  9)            # Small mono


# ─────────────────────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────────────────────
def btn(parent, text, cmd, bg=None, fg=None, bold=False, padx=14, pady=7):
    b_bg  = bg or ACCENT
    b_fg  = fg or BTN_FG
    b_hov = _dk(b_bg)
    f     = FB if bold else FSM
    b = tk.Button(parent, text=text, command=cmd,
                  bg=b_bg, fg=b_fg, font=f,
                  relief="flat", padx=padx, pady=pady,
                  cursor="hand2", bd=0,
                  activebackground=b_hov, activeforeground=b_fg)
    b.bind("<Enter>", lambda e: b.config(bg=b_hov))
    b.bind("<Leave>", lambda e: b.config(bg=b_bg))
    return b

def _dk(h):
    r=max(0,int(h[1:3],16)-25)
    g=max(0,int(h[3:5],16)-25)
    b=max(0,int(h[5:7],16)-25)
    return f"#{r:02x}{g:02x}{b:02x}"

def scrollable(parent, bg=BG):
    c = tk.Canvas(parent, bg=bg, bd=0, highlightthickness=0)
    sb= ttk.Scrollbar(parent, orient="vertical", command=c.yview)
    f = tk.Frame(c, bg=bg)
    f.bind("<Configure>", lambda e: c.configure(scrollregion=c.bbox("all")))
    c.create_window((0,0), window=f, anchor="nw")
    c.configure(yscrollcommand=sb.set)
    c.pack(side="left", fill="both", expand=True)
    sb.pack(side="right", fill="y")
    c.bind_all("<MouseWheel>",
               lambda e: c.yview_scroll(-1*(e.delta//120),"units"))
    return c, f

def secs_to_h(s):
    """Convert Jira seconds to hours. Jira: 1d = 8h = 28800s."""
    if not s: return 0.0
    return round(float(s) / 3600, 1)

def parse_sale_order(epic_name):
    """
    Extract the sale/order number from epic summary.
    Handles: SL_XXXXXXX, SOC_XXXXXXX, NEB_XXXXXXX, SEB_XXXXXXX etc.
    Epic format example:
      SOC_SL_1137513632/ 45417465-70 /Super Micro.../DOE_IND
      NEB_SL_350903642 / 45547549 / Maulburg.../HGS
    Strategy: grab the FIRST token before the first '/' or space,
    which contains the order prefix + number.
    """
    name = epic_name.strip()

    # Try to find known prefixes with number: SOC_SL_, NEB_SL_, SEB_SL_, SL_
    # Pattern: PREFIX_NUMBER where number is 6+ digits
    patterns = [
        r'((?:SOC|NEB|SEB|SL|SOM|SCC)_SL_\d+)',   # SOC_SL_xxx, NEB_SL_xxx
        r'((?:SOC|NEB|SEB|SOM|SCC)_\d+)',           # SOC_xxx, NEB_xxx
        r'(SL_\d+)',                                  # SL_xxx standalone
    ]
    for pat in patterns:
        m = re.search(pat, name, re.IGNORECASE)
        if m:
            return m.group(1)

    # Fallback: grab first segment before '/' and strip spaces
    parts = name.split("/")
    if parts:
        return parts[0].strip()

    return epic_name[:30]

def parse_feature_code(epic_name):
    """Extract feature name from last segment e.g. DOE_IND, HGS, VFD_IND."""
    parts = epic_name.strip().split("/")
    return parts[-1].strip() if parts else epic_name[:20]

def parse_pdm(epic_name):
    """
    Extract PDM number from epic name.
    Format: SOC_SL_xxx / 45417465 / Company / 52259434D03 / DOE_IND
    PDM pattern: digits followed by letter(s) followed by digits e.g. 52259434D03
    """
    # Match pattern like 52259434D03 — 6+ digits, 1-3 letters, 2+ digits
    m = re.search(r'\b(\d{6,}[A-Z]{1,3}\d{2,})\b', epic_name, re.IGNORECASE)
    if m:
        return m.group(1).upper()
    return "—"

# ─────────────────────────────────────────────────────────────
#  JFROG CONFIG
# ─────────────────────────────────────────────────────────────
JFROG_BASE    = "https://kpackage.jfrog.io"
JFROG_REPO    = "kcecpu"           # repo root
JFROG_CPROC   = "cprocess"        # subfolder
JFROG_PKG     = "kcecpuc-g99-elevator"
JFROG_TOKEN   = ""                 # filled by user in Settings


# ─────────────────────────────────────────────────────────────
#  FEATURE CARD  (Page 1)
# ─────────────────────────────────────────────────────────────
class FeatureCard(tk.Frame):
    def __init__(self, parent, feature, on_toggle):
        super().__init__(parent, bg=PANEL, bd=0)
        self.feature   = feature
        self.on_toggle = on_toggle
        self.selected  = tk.BooleanVar(value=False)
        self._build()

    def _build(self):
        self.config(highlightthickness=2, highlightbackground=PANEL, cursor="hand2")
        row = tk.Frame(self, bg=PANEL)
        row.pack(fill="x", padx=12, pady=12)

        self.chk = tk.Checkbutton(row, variable=self.selected, bg=PANEL,
                                   activebackground=PANEL, fg=ACCENT,
                                   selectcolor=SEL_BG, relief="flat",
                                   command=self._on_chk)
        self.chk.pack(side="left")

        lbl = tk.Label(row, text=self.feature["name"],
                       bg=PANEL, fg=TEXT, font=FH2, anchor="w", cursor="hand2")
        lbl.pack(side="left", padx=(6,0))
        lbl.bind("<Button-1>", lambda e: self._click())

        tk.Label(row,
                 text=f"  {self.feature['min_hours']}–{self.feature['max_hours']} hrs  ",
                 bg=ACCENT, fg=BTN_FG, font=FB, padx=6, pady=3).pack(side="right")

        tk.Frame(self, bg="#1e3a52", height=1).pack(fill="x")
        self.bind("<Button-1>", lambda e: self._click())
        row.bind("<Button-1>", lambda e: self._click())

    def _click(self):
        self.selected.set(not self.selected.get())
        self._style(); self.on_toggle()

    def _on_chk(self):
        self._style(); self.on_toggle()

    def _style(self):
        c = SEL_BG if self.selected.get() else PANEL
        b = SEL_BRD if self.selected.get() else PANEL
        self.config(highlightbackground=b, bg=c)
        self.chk.config(bg=c)
        for w in self.winfo_children():
            try: w.config(bg=c)
            except: pass
            for s in w.winfo_children():
                try: s.config(bg=c)
                except: pass

    def force(self, val):
        self.selected.set(val); self._style()


# ─────────────────────────────────────────────────────────────
#  PAGE 1 — FEATURE SELECTION
# ─────────────────────────────────────────────────────────────
class Page1(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=BG)
        self.app=app; self.cards=[]
        self._build()

    def _build(self):
        hdr = tk.Frame(self, bg=BG)
        hdr.pack(fill="x", padx=24, pady=(18,6))
        tk.Label(hdr, text="⬆  ELEVATOR SW ESTIMATION",
                 bg=BG, fg=ACCENT, font=FH1).pack(side="left")
        tk.Label(hdr, text="  Tender Hour Calculator",
                 bg=BG, fg=SUBTEXT, font=FBOD).pack(side="left", pady=(5,0))

        bar = tk.Frame(self, bg=BG)
        bar.pack(fill="x", padx=24, pady=(0,10))
        btn(bar,"✔  Select All", self._sel_all).pack(side="left",padx=(0,6))
        btn(bar,"✘  Clear All",  self._clr_all, bg=RED, fg="white").pack(side="left",padx=(0,6))
        btn(bar,"＋  Add Feature",self._add_dlg).pack(side="left")
        btn(bar,"⬇  Export CSV", self._export).pack(side="right")
        jb = tk.Button(bar, text="🔗  Jira Dashboard",
                       command=self.app.show_page3,
                       bg=PURPLE, fg="white", font=FSM,
                       relief="flat", padx=12, pady=7, cursor="hand2",
                       activebackground=_dk(PURPLE), activeforeground="white")
        jb.bind("<Enter>", lambda e: jb.config(bg=_dk(PURPLE)))
        jb.bind("<Leave>", lambda e: jb.config(bg=PURPLE))
        jb.pack(side="right", padx=(0,8))

        pane = tk.PanedWindow(self, orient="horizontal", bg=BG, sashwidth=6)
        pane.pack(fill="both", expand=True, padx=16, pady=(0,16))

        left = tk.Frame(pane, bg=BG)
        pane.add(left, minsize=440)
        tk.Label(left, text="SELECT FEATURES",
                 bg=BG, fg=SUBTEXT, font=FTAG).pack(anchor="w", padx=8, pady=(4,6))
        cf = tk.Frame(left, bg=BG)
        cf.pack(fill="both", expand=True)
        _, self.sf = scrollable(cf)
        self._populate()

        right = tk.Frame(pane, bg=BG)
        pane.add(right, minsize=280)
        self._build_summary(right)

    def _build_summary(self, p):
        tk.Label(p, text="ESTIMATION SUMMARY",
                 bg=BG, fg=SUBTEXT, font=FTAG).pack(anchor="w", padx=8, pady=(4,6))
        card = tk.Frame(p, bg=PANEL, highlightthickness=1, highlightbackground=SEL_BRD)
        card.pack(fill="both", expand=True, padx=4)

        tot = tk.Frame(card, bg=PANEL)
        tot.pack(fill="x", padx=16, pady=16)
        tk.Label(tot,text="MIN TOTAL",bg=PANEL,fg=SUBTEXT,font=FTAG).grid(row=0,column=0,sticky="w")
        tk.Label(tot,text="MAX TOTAL",bg=PANEL,fg=SUBTEXT,font=FTAG).grid(row=0,column=1,sticky="w",padx=(24,0))
        self.lbl_min=tk.Label(tot,text="0 hrs",bg=PANEL,fg=GREEN,font=("Georgia",22,"bold"))
        self.lbl_max=tk.Label(tot,text="0 hrs",bg=PANEL,fg=ACCENT2,font=("Georgia",22,"bold"))
        self.lbl_min.grid(row=1,column=0,sticky="w")
        self.lbl_max.grid(row=1,column=1,sticky="w",padx=(24,0))
        self.lbl_mid=tk.Label(tot,text="Midpoint: 0 hrs",bg=PANEL,fg=ACCENT,font=FBOD)
        self.lbl_mid.grid(row=2,column=0,columnspan=2,sticky="w",pady=(4,0))

        tk.Frame(card, bg="#1e3a52", height=1).pack(fill="x")
        tk.Label(card,text="SELECTED FEATURES",bg=PANEL,fg=SUBTEXT,font=FTAG).pack(anchor="w",padx=14,pady=(10,3))

        lc = tk.Frame(card, bg=PANEL)
        lc.pack(fill="both", expand=True, padx=6, pady=(0,6))
        bc = tk.Canvas(lc, bg=PANEL, bd=0, highlightthickness=0)
        bs = ttk.Scrollbar(lc, orient="vertical", command=bc.yview)
        self.bd = tk.Frame(bc, bg=PANEL)
        self.bd.bind("<Configure>", lambda e: bc.configure(scrollregion=bc.bbox("all")))
        bc.create_window((0,0), window=self.bd, anchor="nw")
        bc.configure(yscrollcommand=bs.set)
        bc.pack(side="left", fill="both", expand=True)
        bs.pack(side="right", fill="y")

        tk.Frame(card, bg="#1e3a52", height=1).pack(fill="x")
        foot = tk.Frame(card, bg=PANEL)
        foot.pack(fill="x", padx=12, pady=10)
        btn(foot,"📋  Copy Summary", self._copy).pack(fill="x",pady=(0,8))
        det = tk.Button(foot, text="📄  View Feature Details & I/O  →",
                        command=self._view_details,
                        bg=ACCENT2, fg=BTN_FG, font=FB,
                        relief="flat", padx=14, pady=10, cursor="hand2",
                        activebackground=_dk(ACCENT2), activeforeground=BTN_FG)
        det.bind("<Enter>", lambda e: det.config(bg=_dk(ACCENT2)))
        det.bind("<Leave>", lambda e: det.config(bg=ACCENT2))
        det.pack(fill="x")

    def _populate(self):
        for w in self.sf.winfo_children(): w.destroy()
        self.cards=[]
        for f in self.app.features:
            c=FeatureCard(self.sf, f, self._recalc)
            c.pack(fill="x", padx=8, pady=4)
            self.cards.append(c)

    def _recalc(self):
        sel=[c for c in self.cards if c.selected.get()]
        mn=sum(c.feature["min_hours"] for c in sel)
        mx=sum(c.feature["max_hours"] for c in sel)
        self.lbl_min.config(text=f"{mn} hrs")
        self.lbl_max.config(text=f"{mx} hrs")
        self.lbl_mid.config(text=f"Midpoint: {(mn+mx)/2:.1f} hrs")
        for w in self.bd.winfo_children(): w.destroy()
        if not sel:
            tk.Label(self.bd,text="No features selected.",
                     bg=PANEL,fg=SUBTEXT,font=FSM).pack(anchor="w",padx=8,pady=6)
        else:
            for c in sel:
                f=c.feature
                r=tk.Frame(self.bd,bg=PANEL); r.pack(fill="x",pady=2,padx=6)
                tk.Label(r,text=f"• {f['name']}",bg=PANEL,fg=TEXT,
                         font=FSM,anchor="w",wraplength=175).pack(side="left")
                tk.Label(r,text=f"{f['min_hours']}–{f['max_hours']}h",
                         bg=PANEL,fg=ACCENT,font=FSM).pack(side="right")

    def _selected(self): return [c.feature for c in self.cards if c.selected.get()]
    def _sel_all(self):
        [c.force(True) for c in self.cards]; self._recalc()
    def _clr_all(self):
        [c.force(False) for c in self.cards]; self._recalc()
    def _view_details(self):
        sel=self._selected()
        if not sel: messagebox.showinfo("Nothing Selected","Select at least one feature."); return
        self.app.show_page2(sel)

    def _copy(self):
        sel=self._selected()
        if not sel: messagebox.showinfo("Nothing Selected","Select features first."); return
        mn=sum(f["min_hours"] for f in sel); mx=sum(f["max_hours"] for f in sel)
        lines=["ELEVATOR SW ESTIMATION SUMMARY","="*44]
        for f in sel: lines.append(f"  {f['name']}: {f['min_hours']}–{f['max_hours']} hrs")
        lines+=["-"*44,f"  TOTAL   : {mn} – {mx} hrs",
                f"  MIDPOINT: {(mn+mx)/2:.1f} hrs",
                f"  Date    : {datetime.now().strftime('%Y-%m-%d %H:%M')}"]
        self.clipboard_clear(); self.clipboard_append("\n".join(lines))
        messagebox.showinfo("Copied","Summary copied to clipboard!")

    def _export(self):
        path=filedialog.asksaveasfilename(defaultextension=".csv",
            filetypes=[("CSV","*.csv")],
            initialfile=f"estimation_{datetime.now().strftime('%Y%m%d_%H%M')}.csv")
        if not path: return
        with open(path,"w",newline="") as fh:
            w=csv.writer(fh)
            w.writerow(["Feature","Min Hours","Max Hours","Midpoint","Selected"])
            mn=mx=0
            for c in self.cards:
                f=c.feature; sel=c.selected.get()
                mid=(f["min_hours"]+f["max_hours"])/2
                w.writerow([f["name"],f["min_hours"],f["max_hours"],mid,"YES" if sel else "no"])
                if sel: mn+=f["min_hours"]; mx+=f["max_hours"]
            w.writerow([]); w.writerow(["TOTAL",mn,mx,(mn+mx)/2,""])
        messagebox.showinfo("Exported",f"Saved:\n{path}")

    def _add_dlg(self):
        dlg=tk.Toplevel(self); dlg.title("Add Feature")
        dlg.configure(bg=BG); dlg.geometry("520x560")
        dlg.resizable(False,False); dlg.grab_set(); dlg.columnconfigure(1,weight=1)
        vs={k:tk.StringVar() for k in("name","min","max")}
        vs["min"].set("4"); vs["max"].set("8")
        def er(l,v,r):
            tk.Label(dlg,text=l,bg=BG,fg=SUBTEXT,font=FSM).grid(row=r,column=0,sticky="nw",padx=20,pady=6)
            e=tk.Entry(dlg,textvariable=v,bg=PANEL,fg=TEXT,font=FSM,insertbackground=TEXT,
                       relief="flat",highlightthickness=1,highlightbackground=ACCENT)
            e.grid(row=r,column=1,padx=(0,20),pady=6,sticky="ew")
        def tr(l,r,h=3):
            tk.Label(dlg,text=l,bg=BG,fg=SUBTEXT,font=FSM).grid(row=r,column=0,sticky="nw",padx=20,pady=6)
            t=tk.Text(dlg,height=h,bg=PANEL,fg=TEXT,font=FSM,insertbackground=TEXT,
                      relief="flat",highlightthickness=1,highlightbackground=ACCENT,wrap="word")
            t.grid(row=r,column=1,padx=(0,20),pady=6,sticky="ew"); return t
        er("Feature Name",vs["name"],0); er("Min Hours",vs["min"],1); er("Max Hours",vs["max"],2)
        dw=tr("Description",3,3); iw=tr("Inputs (one/line)",4,4); ow=tr("Outputs (one/line)",5,4)
        def save():
            name=vs["name"].get().strip()
            if not name: messagebox.showwarning("Missing","Name required.",parent=dlg); return
            try: mn,mx=int(vs["min"].get()),int(vs["max"].get()); assert mn<=mx
            except: messagebox.showwarning("Invalid","Hours: integers, min≤max.",parent=dlg); return
            self.app.features.append({"name":name,"min_hours":mn,"max_hours":mx,
                "description":dw.get("1.0","end").strip(),
                "inputs":[l.strip() for l in iw.get("1.0","end").splitlines() if l.strip()],
                "outputs":[l.strip() for l in ow.get("1.0","end").splitlines() if l.strip()]})
            self._populate(); self._recalc(); dlg.destroy()
        btn(dlg,"＋  Add Feature",save).grid(row=6,column=0,columnspan=2,padx=20,pady=16,sticky="ew")


# ─────────────────────────────────────────────────────────────
#  PAGE 2 — FEATURE DETAIL / I/O
# ─────────────────────────────────────────────────────────────
class Page2(tk.Frame):
    def __init__(self, parent, app, features):
        super().__init__(parent, bg=BG)
        self.app=app; self.features=features; self._build()

    def _build(self):
        nav=tk.Frame(self,bg=PANEL2,highlightthickness=1,highlightbackground="#1e3a52")
        nav.pack(fill="x")
        btn(nav,"←  Back",self.app.show_page1).pack(side="left",padx=12,pady=8)
        tk.Label(nav,text="FEATURE DETAILS & I/O",bg=PANEL2,fg=ACCENT,font=FH1).pack(side="left",padx=16)
        mn=sum(f["min_hours"] for f in self.features)
        mx=sum(f["max_hours"] for f in self.features)
        badge=tk.Frame(nav,bg=BG,highlightthickness=1,highlightbackground=ACCENT)
        badge.pack(side="right",padx=16,pady=8)
        tk.Label(badge,text="TOTAL",bg=BG,fg=SUBTEXT,font=FTAG).pack(padx=12,pady=(6,0))
        tk.Label(badge,text=f"{mn} – {mx} hrs",bg=BG,fg=ACCENT2,font=("Georgia",14,"bold")).pack(padx=12)
        tk.Label(badge,text=f"mid: {(mn+mx)/2:.1f} hrs",bg=BG,fg=SUBTEXT,font=FTAG).pack(padx=12,pady=(0,6))

        tk.Label(self,text=f"{len(self.features)} feature(s) — Description, Inputs & Outputs",
                 bg=BG,fg=SUBTEXT,font=FSM).pack(anchor="w",padx=20,pady=(8,4))
        tk.Frame(self,bg="#1e3a52",height=1).pack(fill="x",padx=16,pady=(0,8))

        wrap=tk.Frame(self,bg=BG)
        wrap.pack(fill="both",expand=True,padx=14,pady=(0,14))
        _,inner=scrollable(wrap)
        for idx,f in enumerate(self.features): self._card(inner,f,idx)

    def _card(self,parent,feat,idx):
        card=tk.Frame(parent,bg=PANEL,highlightthickness=2,highlightbackground=SEL_BRD)
        card.pack(fill="x",padx=4,pady=8)
        title=tk.Frame(card,bg=PANEL2); title.pack(fill="x")
        tk.Label(title,text=f"  {idx+1:02d}  ",bg=ACCENT,fg=BTN_FG,
                 font=("Georgia",13,"bold"),width=3).pack(side="left")
        tk.Label(title,text=feat["name"],bg=PANEL2,fg=TEXT,font=FH2).pack(side="left",padx=14,pady=10)
        hb=tk.Frame(title,bg=PANEL2); hb.pack(side="right",padx=14,pady=8)
        tk.Label(hb,text="SW ESTIMATION",bg=PANEL2,fg=SUBTEXT,font=FTAG).pack(anchor="e")
        tk.Label(hb,text=f"{feat['min_hours']} – {feat['max_hours']} hrs",
                 bg=PANEL2,fg=ACCENT2,font=("Georgia",15,"bold")).pack(anchor="e")
        mid=(feat["min_hours"]+feat["max_hours"])/2
        tk.Label(hb,text=f"mid {mid:.1f} hrs",bg=PANEL2,fg=SUBTEXT,font=FTAG).pack(anchor="e")

        body=tk.Frame(card,bg=PANEL); body.pack(fill="x")
        body.columnconfigure(0,weight=5,minsize=260)
        body.columnconfigure(1,weight=0); body.columnconfigure(2,weight=4,minsize=210)
        body.columnconfigure(3,weight=0); body.columnconfigure(4,weight=4,minsize=210)

        def col(parent,title,color,items,c):
            f=tk.Frame(body,bg=PANEL)
            f.grid(row=0,column=c,sticky="nsew",padx=(16 if c==0 else 12,16 if c==4 else 8),pady=14)
            tk.Label(f,text=title,bg=PANEL,fg=color,font=FB).pack(anchor="w")
            tk.Frame(f,bg=color,height=2).pack(fill="x",pady=(3,8))
            for item in items:
                r=tk.Frame(f,bg=PANEL); r.pack(fill="x",pady=2)
                tk.Label(r,text="▸" if c==2 else ("◂" if c==4 else ""),
                         bg=PANEL,fg=color,font=FTAG).pack(side="left")
                tk.Label(r,text=item,bg=PANEL,fg=TEXT,font=FSM,
                         wraplength=240 if c==0 else 185,justify="left",anchor="w"
                         ).pack(side="left",padx=(4,0))

        col(body,"📋  DESCRIPTION",ACCENT,[feat.get("description","—")],0)
        tk.Frame(body,bg="#1e3a52",width=1).grid(row=0,column=1,sticky="ns",pady=10)
        col(body,"▶  INPUTS",GREEN,feat.get("inputs",[]),2)
        tk.Frame(body,bg="#1e3a52",width=1).grid(row=0,column=3,sticky="ns",pady=10)
        col(body,"◀  OUTPUTS",ACCENT,feat.get("outputs",[]),4)
        tk.Frame(card,bg=ACCENT2,height=3).pack(fill="x")


# ─────────────────────────────────────────────────────────────
#  PAGE 3 — JIRA DASHBOARD
# ─────────────────────────────────────────────────────────────
class Page3(tk.Frame):
    def __init__(self, parent, app):
        super().__init__(parent, bg=BG)
        self.app        = app
        self._cache     = {}
        self._sel_feat  = None
        self._all_rows  = []
        self._rows      = []
        self._build()

    # ── MASTER LAYOUT ──────────────────────────────────────
    def _build(self):
        self.configure(bg=BG)
        self._build_topbar()
        self._build_statusbar()
        # PanedWindow gives a drag-handle between sidebar and table
        self._body_pane = tk.PanedWindow(
            self, orient="horizontal",
            bg=BORDER, sashwidth=5,
            sashrelief="flat", sashpad=0)
        self._body_pane.pack(fill="both", expand=True)
        self._build_sidebar(self._body_pane)
        self._build_main(self._body_pane)

    # ── TOP BAR ────────────────────────────────────────────
    def _build_topbar(self):
        bar = tk.Frame(self, bg=PANEL2)
        bar.pack(fill="x")
        tk.Frame(bar, bg=ACCENT, width=4).pack(side="left", fill="y")

        # Logo + title
        brand = tk.Frame(bar, bg=PANEL2)
        brand.pack(side="left", padx=(16,0), pady=10)

        # SW text logo box
        logo_box = tk.Frame(brand, bg=ACCENT)
        logo_box.pack(side="left")
        tk.Label(logo_box, text=" SW ",
                 bg=ACCENT, fg=BTN_FG,
                 font=(_F_TITLE, 13, "bold"),
                 padx=6, pady=6).pack()

        titles = tk.Frame(brand, bg=PANEL2)
        titles.pack(side="left", padx=(10,0))
        tk.Label(titles, text="ELEVATOR SW  •  JIRA DASHBOARD",
                 bg=PANEL2, fg=TEXT,
                 font=(_F_TITLE,13,"bold")).pack(anchor="w")
        tk.Label(titles, text="Real-time hours tracking from Jira",
                 bg=PANEL2, fg=SUBTEXT,
                 font=(_F_BODY,9)).pack(anchor="w")

        # Right buttons
        right = tk.Frame(bar, bg=PANEL2)
        right.pack(side="right", padx=16, pady=10)
        btn(right, "⟳  Refresh",    self._refresh,
            bg=PANEL3, fg=SUBTEXT, padx=12, pady=5).pack(side="right", padx=(6,0))
        btn(right, "↓  Export CSV", self._export_csv,
            bg=GREEN, fg="#0a1a12",   padx=12, pady=5).pack(side="right", padx=(6,0))
        btn(right, "⚙  Settings",   self._open_settings,
            bg=ACCENT, fg=BTN_FG,    padx=12, pady=5).pack(side="right")

    # ── STATUS BAR ─────────────────────────────────────────
    def _build_statusbar(self):
        self.status_bar = tk.Label(
            self,
            text="  ●  Select a feature on the left to load data from Jira",
            bg=PANEL3, fg=TEXT,
            font=(_F_BODY, 9),
            anchor="w", pady=5)
        self.status_bar.pack(fill="x")

    # ── LEFT SIDEBAR ────────────────────────────────────────
    def _build_sidebar(self, parent):
        self._side = tk.Frame(parent, bg=PANEL)
        parent.add(self._side, minsize=180, width=220)

        # ── Header ──
        shdr = tk.Frame(self._side, bg=PANEL3)
        shdr.pack(fill="x")
        tk.Frame(shdr, bg=ACCENT, width=3).pack(side="left", fill="y")
        tk.Label(shdr, text="  FEATURES",
                 bg=PANEL3, fg=TEXT,
                 font=(_F_BODY, 9, "bold"),
                 padx=12, pady=10).pack(side="left")

        tk.Frame(self._side, bg=BORDER, height=1).pack(fill="x")

        # ── Scrollable feature list ──
        list_wrap = tk.Frame(self._side, bg=PANEL)
        list_wrap.pack(fill="both", expand=True)

        feat_canvas = tk.Canvas(list_wrap, bg=PANEL, bd=0,
                                highlightthickness=0)
        feat_sb = ttk.Scrollbar(list_wrap, orient="vertical",
                                command=feat_canvas.yview)
        self._feat_frame = tk.Frame(feat_canvas, bg=PANEL)
        self._feat_frame.bind("<Configure>",
            lambda e: feat_canvas.configure(
                scrollregion=feat_canvas.bbox("all")))
        feat_canvas.create_window((0,0), window=self._feat_frame, anchor="nw")
        feat_canvas.configure(yscrollcommand=feat_sb.set)
        feat_canvas.pack(side="left", fill="both", expand=True)
        feat_sb.pack(side="right", fill="y")
        feat_canvas.bind("<MouseWheel>",
            lambda e: feat_canvas.yview_scroll(-1*(e.delta//120), "units"))

        # ── Bottom bar ──
        tk.Frame(self._side, bg=BORDER, height=1).pack(fill="x")
        bot = tk.Frame(self._side, bg=PANEL2)
        bot.pack(fill="x", pady=0)
        self.feat_count = tk.Label(bot, text="",
                                    bg=PANEL2, fg=TEXT,
                                    font=(_F_BODY, 8))
        self.feat_count.pack(side="left", padx=10, pady=6)

        btn(bot, "＋  Add Feature",
            self._add_feature_dialog,
            bg=ACCENT, fg=BTN_FG,
            padx=10, pady=4).pack(side="right", padx=6, pady=4)

        # Render initial feature buttons
        self.feat_btns = []
        self._render_feature_buttons()

    def _render_feature_buttons(self):
        """Rebuild the feature button list from self.app.jira_features."""
        for w in self._feat_frame.winfo_children():
            w.destroy()
        self.feat_btns = []

        features = self.app.jira_features
        for i, (label, keyword) in enumerate(features):
            wrap = tk.Frame(self._feat_frame, bg=PANEL)
            wrap.pack(fill="x")

            indicator = tk.Frame(wrap, bg=PANEL, width=3)
            indicator.pack(side="left", fill="y")

            # Main feature button
            fb = tk.Button(
                wrap,
                text=f"  {label}",
                command=lambda k=keyword, l=label,
                         ind=indicator: self._on_feat_click(k, l, ind),
                bg=PANEL, fg=SUBTEXT,
                font=(_F_BODY, 10),
                relief="flat", anchor="w",
                padx=10, pady=8,
                cursor="hand2", bd=0,
                activebackground=SEL_BG,
                activeforeground=ACCENT)
            fb.pack(side="left", fill="both", expand=True)

            # Edit button
            eb = tk.Button(
                wrap, text="✎",
                command=lambda i=i, l=label, k=keyword: self._edit_feature_dialog(i, l, k),
                bg=PANEL, fg=DIMTEXT,
                font=(_F_BODY, 9),
                relief="flat", padx=5, pady=8,
                cursor="hand2", bd=0,
                activebackground=PANEL3,
                activeforeground=ACCENT)
            eb.pack(side="right")

            # Delete button
            db = tk.Button(
                wrap, text="✕",
                command=lambda i=i: self._delete_feature(i),
                bg=PANEL, fg=DIMTEXT,
                font=(_F_BODY, 9),
                relief="flat", padx=5, pady=8,
                cursor="hand2", bd=0,
                activebackground=PANEL3,
                activeforeground=RED)
            db.pack(side="right")

            # Hover effects — show edit/delete on hover
            def on_enter(e, f=fb, ind=indicator, e_btn=eb, d_btn=db):
                f.config(bg=SEL_BG, fg=TEXT)
                ind.config(bg=BORDER)
                e_btn.config(bg=SEL_BG, fg=ACCENT)
                d_btn.config(bg=SEL_BG, fg=RED)
                wrap.config(bg=SEL_BG)

            def on_leave(e, f=fb, ind=indicator, e_btn=eb, d_btn=db, w=wrap):
                # Don't reset if this feature is selected
                is_sel = any(kw == keyword and ind_w.cget("bg") == ACCENT
                             for kw, _, ind_w in self.feat_btns)
                if not is_sel:
                    f.config(bg=PANEL, fg=SUBTEXT)
                    ind.config(bg=PANEL)
                e_btn.config(bg=PANEL, fg=DIMTEXT)
                d_btn.config(bg=PANEL, fg=DIMTEXT)
                w.config(bg=PANEL)

            for widget in [wrap, fb, eb, db]:
                widget.bind("<Enter>", on_enter)
                widget.bind("<Leave>", on_leave)

            tk.Frame(self._feat_frame, bg=BORDER, height=1).pack(fill="x")
            self.feat_btns.append((keyword, fb, indicator))

        # Update count
        self.feat_count.config(
            text=f"{len(features)} feature(s)")

    # ── Add Feature Dialog ──────────────────────────────────
    def _add_feature_dialog(self, prefill_label="", prefill_keyword="",
                             edit_index=None):
        is_edit = edit_index is not None
        dlg = tk.Toplevel(self)
        dlg.title("Edit Feature" if is_edit else "Add New Feature")
        dlg.configure(bg=BG)
        dlg.geometry("420x230")
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.columnconfigure(1, weight=1)

        # Header
        hdr = tk.Frame(dlg, bg=ACCENT if not is_edit else ACCENT3)
        hdr.grid(row=0, column=0, columnspan=2, sticky="ew")
        tk.Label(hdr,
                 text=f"  {'✎  Edit Feature' if is_edit else '＋  Add New Feature'}",
                 bg=ACCENT if not is_edit else ACCENT3,
                 fg=BTN_FG,
                 font=(_F_TITLE, 12, "bold"),
                 pady=12).pack(anchor="w")

        # Fields
        def make_field(row, label, default=""):
            tk.Label(dlg, text=label,
                     bg=BG, fg=SUBTEXT,
                     font=(_F_BODY, 10),
                     width=16, anchor="w"
                     ).grid(row=row, column=0, padx=20, pady=8, sticky="w")
            var = tk.StringVar(value=default)
            e = tk.Entry(dlg, textvariable=var,
                         bg=PANEL, fg=TEXT,
                         font=(_F_BODY, 11),
                         insertbackground=ACCENT,
                         relief="flat",
                         highlightthickness=1,
                         highlightbackground=BORDER)
            e.grid(row=row, column=1, padx=(0,20), pady=8,
                   sticky="ew", ipady=6)
            return var

        v_label   = make_field(1, "Feature Name",  prefill_label)
        v_keyword = make_field(2, "Jira Keyword",  prefill_keyword)

        tk.Label(dlg,
                 text="  💡 Keyword = text that appears in the Jira epic name",
                 bg=BG, fg=DIMTEXT,
                 font=(_F_BODY, 8)
                 ).grid(row=3, column=0, columnspan=2, padx=20, sticky="w")

        def save():
            label   = v_label.get().strip()
            keyword = v_keyword.get().strip().upper()
            if not label:
                messagebox.showwarning("Missing",
                    "Feature name is required.", parent=dlg)
                return
            if not keyword:
                messagebox.showwarning("Missing",
                    "Jira keyword is required.", parent=dlg)
                return
            if is_edit:
                self.app.jira_features[edit_index] = (label, keyword)
                # Clear cache for old keyword
                self._cache.pop(prefill_keyword, None)
            else:
                self.app.jira_features.append((label, keyword))
            self._render_feature_buttons()
            dlg.destroy()
            self._set_status(
                f"●  Feature '{'updated' if is_edit else 'added'}': {label}  [{keyword}]",
                GREEN)

        btn(dlg,
            "💾  Save" if is_edit else "＋  Add Feature",
            save,
            bg=ACCENT3 if is_edit else ACCENT,
            fg=BTN_FG
            ).grid(row=4, column=0, columnspan=2,
                   padx=20, pady=(6,16), sticky="ew")

    def _edit_feature_dialog(self, index, label, keyword):
        self._add_feature_dialog(
            prefill_label=label,
            prefill_keyword=keyword,
            edit_index=index)

    def _delete_feature(self, index):
        label, keyword = self.app.jira_features[index]
        if not messagebox.askyesno(
            "Delete Feature",
            f"Remove '{label}' [{keyword}] from the sidebar?\n\n"
            "This only removes it from the list — no Jira data is deleted.",
            parent=self):
            return
        self.app.jira_features.pop(index)
        self._cache.pop(keyword, None)
        self._render_feature_buttons()
        self._set_status(f"●  Feature '{label}' removed.", SUBTEXT)

    # ── Tooltip helper ──────────────────────────────────────
    def _tip(self, widget, text):
        """Simple hover tooltip."""
        tip_win = [None]
        def show(e):
            x = widget.winfo_rootx() + 20
            y = widget.winfo_rooty() + widget.winfo_height() + 4
            tip_win[0] = tw = tk.Toplevel(widget)
            tw.wm_overrideredirect(True)
            tw.wm_geometry(f"+{x}+{y}")
            tk.Label(tw, text=text, bg="#1C2333", fg=TEXT,
                     font=(_F_BODY, 9),
                     relief="flat", padx=8, pady=4,
                     highlightthickness=1,
                     highlightbackground=BORDER).pack()
        def hide(e):
            if tip_win[0]:
                tip_win[0].destroy()
                tip_win[0] = None
        widget.bind("<Enter>", show)
        widget.bind("<Leave>", hide)

    # ── MAIN PANEL ──────────────────────────────────────────
    def _build_main(self, parent):
        main = tk.Frame(parent, bg=BG)
        parent.add(main, minsize=500)
        main.rowconfigure(2, weight=1)
        main.columnconfigure(0, weight=1)

        # Title strip
        title_strip = tk.Frame(main, bg=PANEL)
        title_strip.grid(row=0, column=0, sticky="ew")
        tk.Frame(title_strip, bg=BORDER, height=1).pack(side="bottom", fill="x")

        ti = tk.Frame(title_strip, bg=PANEL)
        ti.pack(side="left", padx=20, pady=12)
        self.result_title = tk.Label(
            ti, text="Select a feature",
            bg=PANEL, fg=TEXT,
            font=(_F_TITLE, 15, "bold"))
        self.result_title.pack(anchor="w")
        self.result_subtitle = tk.Label(
            ti, text="",
            bg=PANEL, fg=TEXT,
            font=(_F_BODY, 9))
        self.result_subtitle.pack(anchor="w")

        # PDM hint label on right
        tk.Label(title_strip,
                 text="👆 Click any PDM number to open JFrog details",
                 bg=PANEL, fg=GOLD,
                 font=(_F_BODY, 9)).pack(side="right", padx=20)

        # ＋ Add Feature button
        add_feat_btn = tk.Button(
            title_strip,
            text="＋  Add Feature",
            command=self._add_feature_dialog,
            bg=ACCENT, fg=BTN_FG,
            font=(_F_BODY, 9, "bold"),
            relief="flat", padx=12, pady=5,
            cursor="hand2", bd=0,
            activebackground=_dk(ACCENT),
            activeforeground=BTN_FG)
        add_feat_btn.bind("<Enter>",
            lambda e: add_feat_btn.config(bg=_dk(ACCENT)))
        add_feat_btn.bind("<Leave>",
            lambda e: add_feat_btn.config(bg=ACCENT))
        add_feat_btn.pack(side="right", padx=(0,12))

        # Filter bar
        fbar = tk.Frame(main, bg=PANEL3)
        fbar.grid(row=1, column=0, sticky="ew")
        tk.Frame(fbar, bg=BORDER, height=1).pack(side="bottom", fill="x")

        fi = tk.Frame(fbar, bg=PANEL3)
        fi.pack(side="left", padx=16, pady=8)
        tk.Label(fi, text="🔍  Filter by:",
                 bg=PANEL3, fg=TEXT,
                 font=(_F_BODY, 9, "bold")).pack(side="left", padx=(0,12))

        for lbl, attr in [("Sale Order", "filter_so"), ("Feature", "filter_feat")]:
            tk.Label(fi, text=lbl, bg=PANEL3, fg=TEXT,
                     font=(_F_BODY, 9, "bold")).pack(side="left", padx=(0,4))
            e = tk.Entry(fi, bg=PANEL, fg=TEXT, font=(_F_BODY, 10),
                         insertbackground=ACCENT, relief="flat",
                         highlightthickness=1, highlightbackground=BORDER,
                         width=18)
            e.pack(side="left", ipady=5, padx=(0,14))
            e.bind("<KeyRelease>", lambda ev: self._apply_filters())
            setattr(self, attr, e)

        btn(fi, "✕  Clear", self._clear_filters,
            bg=PANEL3, fg=TEXT, padx=10, pady=4).pack(side="left")

        # Table container
        tbl_outer = tk.Frame(main, bg=PANEL)
        tbl_outer.grid(row=2, column=0, sticky="nsew", padx=0, pady=0)
        tbl_outer.rowconfigure(1, weight=1)
        tbl_outer.columnconfigure(0, weight=1)

        # Column definitions: (header, key, min_width, initial_width)
        self._COLS = [
            ("CSW ID",        "Epic Key",       80,  110),
            ("Sale Order",    "Sale Order",     120, 180),
            ("PDM Number",    "PDM",            100, 130),
            ("Feature",       "Feature",        90,  120),
            ("Epic Est (h)",  "Epic Est (h)",   80,  100),
            ("Dev Est (h)",   "Dev Est (h)",    80,  100),
            ("Dev Spent (h)", "Dev Spent (h)",  90,  110),
            ("IT Est (h)",    "IT Est (h)",     80,  100),
            ("IT Spent (h)",  "IT Spent (h)",   80,  100),
            ("Total Est",     "Total Est (h)",  80,  100),
            ("Total Spent",   "Total Spent (h)",90,  110),
        ]

        # ── ttk.Treeview — has built-in resizable column handles ──
        tbl_frame = tk.Frame(tbl_outer, bg=PANEL)
        tbl_frame.grid(row=0, column=0, rowspan=2, sticky="nsew")
        tbl_outer.rowconfigure(0, weight=1)

        # Style the treeview to match our dark theme
        style = ttk.Style()
        style.theme_use("default")
        style.configure("Dashboard.Treeview",
                         background=PANEL,
                         foreground=TEXT,
                         rowheight=34,
                         fieldbackground=PANEL,
                         borderwidth=0,
                         font=(_F_BODY, 10))
        style.configure("Dashboard.Treeview.Heading",
                         background=PANEL3,
                         foreground=TEXT,
                         relief="flat",
                         font=(_F_BODY, 9, "bold"),
                         padding=(10, 8))
        style.map("Dashboard.Treeview",
                  background=[("selected", SEL_BG)],
                  foreground=[("selected", ACCENT)])
        style.map("Dashboard.Treeview.Heading",
                  background=[("active", PANEL2)],
                  relief=[("active","flat")])
        # Alternating row tags
        col_ids = [c[1].replace(" ","_").replace("(","").replace(")","")
                   for c in self._COLS]

        self.tree = ttk.Treeview(
            tbl_frame,
            style="Dashboard.Treeview",
            columns=col_ids,
            show="headings",
            selectmode="browse")

        # Configure each column with heading + width
        for (hdr_lbl, key, min_w, init_w), col_id in zip(self._COLS, col_ids):
            self.tree.heading(col_id, text=hdr_lbl.upper(),
                              anchor="w")
            self.tree.column(col_id, width=init_w, minwidth=min_w,
                             anchor="w", stretch=True)

        # Alternating row colours via tags
        self.tree.tag_configure("even",    background=PANEL,    foreground=TEXT)
        self.tree.tag_configure("odd",     background=ROW_ALT,  foreground=TEXT)
        self.tree.tag_configure("subtot",  background=SUBTOT,   foreground=ACCENT)
        self.tree.tag_configure("csw",     foreground=TEAL)
        self.tree.tag_configure("pdm_tag", foreground=GOLD)
        self.tree.tag_configure("feat",    foreground=ACCENT3)
        self.tree.tag_configure("est",     foreground=GREEN)
        self.tree.tag_configure("spent",   foreground=ACCENT2)
        self.tree.tag_configure("epic_est",foreground="#60a5fa")
        self.tree.tag_configure("total",   foreground=ACCENT)

        # Scrollbars
        v_sb = ttk.Scrollbar(tbl_frame, orient="vertical",
                              command=self.tree.yview)
        h_sb = ttk.Scrollbar(tbl_frame, orient="horizontal",
                              command=self.tree.xview)
        self.tree.configure(yscrollcommand=v_sb.set,
                             xscrollcommand=h_sb.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        v_sb.grid(row=0, column=1, sticky="ns")
        h_sb.grid(row=1, column=0, sticky="ew")
        tbl_frame.rowconfigure(0, weight=1)
        tbl_frame.columnconfigure(0, weight=1)

        # Mousewheel scroll
        self.tree.bind("<MouseWheel>",
            lambda e: self.tree.yview_scroll(-1*(e.delta//120), "units"))

        # Change cursor to hand2 only when hovering over PDM column
        self.tree.bind("<Motion>", self._on_tree_motion)
        self.tree.bind("<Leave>",  lambda e: self.tree.config(cursor=""))

        # Click on PDM column opens Page4
        self.tree.bind("<ButtonRelease-1>", self._on_tree_click)

        # Keep row_canvas reference for compatibility
        self.row_canvas = None
        self.row_inner  = None   # not used with Treeview

        # Totals bar
        tk.Frame(tbl_outer, bg=ACCENT, height=2).grid(row=2, column=0, sticky="ew")
        tots = tk.Frame(tbl_outer, bg=PANEL2)
        tots.grid(row=3, column=0, sticky="ew")

        tk.Label(tots, text="  TOTAL",
                 bg=PANEL2, fg=TEXT,
                 font=(_F_BODY, 9, "bold"),
                 pady=10).pack(side="left", padx=(8,16))
        tk.Frame(tots, bg=BORDER, width=1).pack(side="left", fill="y", pady=6)

        tot_defs = [
            ("Epic Est",   "#60a5fa"),
            ("Dev Est",    GREEN),
            ("Dev Spent",  ACCENT2),
            ("IT Est",     GREEN),
            ("IT Spent",   ACCENT2),
            ("Total Est",  ACCENT),
            ("Total Spent",ACCENT2),
        ]
        self._tot_lbls = {}
        for name, color in tot_defs:
            cell = tk.Frame(tots, bg=PANEL2)
            cell.pack(side="left")
            tk.Label(cell, text=name.upper(),
                     bg=PANEL2, fg=TEXT,
                     font=(_F_BODY, 8, "bold"), pady=5).pack(anchor="w", padx=(14,0))
            lbl = tk.Label(cell, text="—",
                           bg=PANEL2, fg=color,
                           font=(_F_TITLE, 12, "bold"))
            lbl.pack(anchor="w", padx=(14,0), pady=(0,5))
            tk.Frame(tots, bg=BORDER, width=1).pack(side="left", fill="y", pady=6)
            self._tot_lbls[name] = lbl

        self.row_count_lbl = tk.Label(tots, text="",
                                       bg=PANEL2, fg=TEXT,
                                       font=(_F_BODY, 9))
        self.row_count_lbl.pack(side="right", padx=16)

    def _on_feat_click(self, keyword, label, indicator=None):
        # Reset all buttons
        for kw, fb, ind in self.feat_btns:
            is_sel = (kw == keyword)
            fb.config(bg=SEL_BG if is_sel else PANEL,
                      fg=ACCENT  if is_sel else SUBTEXT,
                      font=(_F_BODY,10,"bold") if is_sel else (_F_BODY,10))
            ind.config(bg=ACCENT if is_sel else PANEL)

        self._sel_feat = (keyword, label)
        self.result_title.config(text=label)
        self.result_subtitle.config(text="")
        self._all_rows = []
        self.filter_so.delete(0,"end")
        self.filter_feat.delete(0,"end")

        if keyword in self._cache:
            self._all_rows = self._cache[keyword]
            self._apply_filters()
            self.result_subtitle.config(
                text=f"{len(self._all_rows)} sale order(s)  —  click PDM to view details")
            return

        if not self.app.jira_email or not self.app.jira_token:
            messagebox.showwarning("Not Configured",
                "Please open ⚙ Settings and enter your Jira email and API token.")
            self._open_settings()
            return
        self._fetch_jira(keyword, label)
        so_q   = self.filter_so.get().strip().upper()
        feat_q = self.filter_feat.get().strip().upper()
        filtered = [r for r in self._all_rows
                    if (not so_q   or so_q   in r.get("Sale Order","").upper()) and
                       (not feat_q or feat_q in r.get("Feature","").upper())]
        self._display(filtered)
        self.row_count_lbl.config(
            text=f"{len(filtered)} of {len(self._all_rows)} row(s)")

    def _apply_filters(self):
        so_q   = self.filter_so.get().strip().upper()
        feat_q = self.filter_feat.get().strip().upper()
        filtered = [r for r in self._all_rows
                    if (not so_q   or so_q   in r.get("Sale Order","").upper()) and
                       (not feat_q or feat_q in r.get("Feature","").upper())]
        self._display(filtered)
        self.row_count_lbl.config(
            text=f"{len(filtered)} of {len(self._all_rows)} row(s)")

    def _clear_filters(self):
        self.filter_so.delete(0,"end")
        self.filter_feat.delete(0,"end")
        self._display(self._all_rows)

    def _refresh(self):
        self._cache.clear()
        if self._sel_feat:
            self._fetch_jira(*self._sel_feat)

    def _show_loading(self):
        try:
            for item in self.tree.get_children():
                self.tree.delete(item)
        except Exception:
            pass
        self._rows = []
        self._all_rows = []
        self._loading_dots = 0
        try:
            self.tree.insert("", "end", iid="loading",
                values=("⏳  Fetching from Jira  ●○○○",) + ("",)*10,
                tags=("even",))
        except Exception:
            pass
        self.update()
        self._animate_loading()

    def _animate_loading(self):
        try:
            frames = ["●○○○","●●○○","●●●○","●●●●"]
            f = frames[self._loading_dots % 4]
            self.tree.item("loading",
                values=(f"⏳  Fetching from Jira  {f}",) + ("",)*10)
            self._loading_dots += 1
            self._anim_id = self.after(300, self._animate_loading)
        except Exception:
            pass

    def _stop_loading(self):
        if hasattr(self, "_anim_id"):
            try: self.after_cancel(self._anim_id)
            except: pass
        try:
            if "loading" in self.tree.get_children(""):
                self.tree.delete("loading")
        except Exception:
            pass

    # ── Fetch from Jira ─────────────────────────────────────
    def _fetch_jira(self, keyword, label):
        if requests is None:
            messagebox.showerror("Missing Library",
                "Run this in Command Prompt:\n\n    pip install requests\n\nThen restart the tool.")
            return

        self._set_status(f"Connecting to Jira for '{label}'…", ACCENT)
        self._show_loading()

        email = self.app.jira_email.strip()
        token = self.app.jira_token.strip()
        base  = JIRA_BASE.rstrip("/")
        proj  = JIRA_PROJECT

        def do():
            debug_lines = []
            try:
                auth    = HTTPBasicAuth(email, token)
                headers = {"Accept": "application/json"}

                # ── STEP 1: Test connection first ──
                test_url = f"{base}/rest/api/3/myself"
                debug_lines.append("=== STEP 1: Test Connection ===")
                debug_lines.append(f"URL: {test_url}")
                debug_lines.append(f"Email: {email}")
                debug_lines.append(f"Token length: {len(token)} chars")

                rt = requests.get(test_url, headers=headers, auth=auth, timeout=15)
                debug_lines.append(f"HTTP Status: {rt.status_code}")
                debug_lines.append(f"Response: {rt.text[:300]}")

                if rt.status_code == 401:
                    self.after(0, lambda: self._stop_loading())
                    self.after(0, lambda: self._show_err_debug(
                        "Authentication failed (401).\n\n"
                        "SSO users: API token must be generated from\n"
                        "https://id.atlassian.com/manage-profile/security/api-tokens\n\n"
                        "Use your SSO login EMAIL (not username) in the Email field.",
                        debug_lines, rt.text))
                    return

                if rt.status_code == 403:
                    self.after(0, lambda: self._stop_loading())
                    self.after(0, lambda: self._show_err_debug(
                        "Access denied (403). Your account may not have API access.",
                        debug_lines, rt.text))
                    return

                if rt.status_code != 200:
                    self.after(0, lambda: self._stop_loading())
                    self.after(0, lambda: self._show_err_debug(
                        f"Connection failed (HTTP {rt.status_code}).",
                        debug_lines, rt.text))
                    return

                user_info = rt.json()
                debug_lines.append(f"Logged in as: {user_info.get('displayName','?')} ({user_info.get('emailAddress','?')})")
                self.after(0, lambda: self._set_status(
                    f"Connected as {user_info.get('displayName','?')} — searching epics…", GREEN))

                # ── STEP 2: Search epics using POST /search/jql ──
                debug_lines.append(f"\n=== STEP 2: Fetch All Epics in {proj} ===")
                search_url = f"{base}/rest/api/3/search/jql"
                payload = {
                    "jql": f'project = {proj} AND issuetype = Epic ORDER BY created DESC',
                    "maxResults": 200,
                    "fields": ["summary", "status", "key"]
                }
                debug_lines.append(f"URL: {search_url}")
                debug_lines.append(f"JQL: {payload['jql']}")
                print(f"[DEBUG] POST {search_url}")
                print(f"[DEBUG] JQL: {payload['jql']}")

                r = requests.post(search_url,
                                  headers={**headers, "Content-Type": "application/json"},
                                  auth=auth,
                                  json=payload,
                                  timeout=20)
                debug_lines.append(f"HTTP Status: {r.status_code}")
                debug_lines.append(f"Response: {r.text[:500]}")
                print(f"[DEBUG] Step2 Status: {r.status_code}")
                print(f"[DEBUG] Step2 Response: {r.text[:500]}")

                if r.status_code != 200:
                    self.after(0, lambda: self._stop_loading())
                    self.after(0, lambda: self._show_err_debug(
                        f"Failed to fetch epics (HTTP {r.status_code}).",
                        debug_lines, r.text))
                    return

                all_epics = r.json().get("issues", [])
                debug_lines.append(f"Total epics in project: {len(all_epics)}")

                # Filter by keyword (case-insensitive, anywhere in summary)
                epics = [e for e in all_epics
                         if keyword.upper() in e["fields"].get("summary","").upper()]
                debug_lines.append(f"Epics matching '{keyword}': {len(epics)}")
                for e in epics:
                    debug_lines.append(f"  → {e['key']}: {e['fields'].get('summary','')}")

                if not epics:
                    self.after(0, lambda: self._stop_loading())
                    sample = "\n".join(f"  • {e['fields'].get('summary','')}"
                                       for e in all_epics[:8])
                    self.after(0, lambda: self._show_err_debug(
                        f"No epics found containing '{keyword}'.\n\n"
                        f"Total epics in {proj}: {len(all_epics)}\n\n"
                        f"First epic names found:\n{sample}",
                        debug_lines, ""))
                    return

                # ── STEP 3: For each epic → read epic est + DEV/IT stories ──
                rows = []
                for i, epic in enumerate(epics):
                    epic_key     = epic["key"]
                    epic_summary = epic["fields"].get("summary", "")
                    sale_order   = parse_sale_order(epic_summary)

                    self.after(0, lambda i=i, total=len(epics), ek=epic_key:
                        self._set_status(
                            f"●  Loading epic {i+1}/{total}  —  {ek}…", ACCENT))

                    debug_lines.append(f"\n=== STEP 3: Epic {epic_key} ===")
                    debug_lines.append(f"Summary : {epic_summary}")
                    debug_lines.append(f"Sale Order: {sale_order}")

                    # ── Read EPIC's own original estimation ──
                    epic_detail_r = requests.get(
                        f"{base}/rest/api/3/issue/{epic_key}",
                        headers=headers, auth=auth,
                        params={"fields": "timeoriginalestimate,timespent,"
                                          "timetracking,aggregatetimeoriginalestimate,"
                                          "aggregatetimespent"},
                        timeout=20)
                    epic_est = 0.0
                    if epic_detail_r.status_code == 200:
                        ef  = epic_detail_r.json().get("fields", {})
                        ett = ef.get("timetracking") or {}
                        epic_est = (
                            secs_to_h(ef.get("timeoriginalestimate")) or
                            secs_to_h(ef.get("aggregatetimeoriginalestimate")) or
                            secs_to_h(ett.get("originalEstimateSeconds"))
                        )
                    debug_lines.append(f"  Epic Original Estimation: {epic_est}h")
                    print(f"[DEBUG] Epic {epic_key} est: {epic_est}h")

                    # ── Fetch child stories of this epic ──
                    child_payload = {
                        "jql": f'parent = {epic_key}',
                        "maxResults": 50,
                        "fields": [
                            "summary",
                            "timeoriginalestimate",
                            "timespent",
                            "timetracking",
                            "aggregatetimeoriginalestimate",
                            "aggregatetimespent",
                            "issuetype",
                            "status"
                        ]
                    }
                    r2 = requests.post(search_url,
                                       headers={**headers, "Content-Type": "application/json"},
                                       auth=auth,
                                       json=child_payload,
                                       timeout=20)
                    stories = r2.json().get("issues", []) if r2.status_code == 200 else []
                    debug_lines.append(f"  Child stories: {len(stories)}")

                    dev_est = dev_sp = it_est = it_sp = 0.0

                    for story in stories:
                        s_sum     = story["fields"].get("summary","").strip().upper()
                        story_key = story["key"]
                        sf        = story["fields"]
                        stt       = sf.get("timetracking") or {}

                        debug_lines.append(f"  Story: {story_key} | {s_sum}")
                        print(f"[DEBUG] Story: {story_key} | {s_sum}")
                        print(f"[DEBUG]   timeoriginalestimate    = {sf.get('timeoriginalestimate')}")
                        print(f"[DEBUG]   timespent               = {sf.get('timespent')}")
                        print(f"[DEBUG]   aggregatetimespent      = {sf.get('aggregatetimespent')}")
                        print(f"[DEBUG]   timetracking            = {stt}")

                        # ── Original Estimation ──
                        # Use story's own timeoriginalestimate (confirmed from debug)
                        # e.g. "5w 2d 4h" = 792000 seconds = 220h
                        s_est = secs_to_h(
                            sf.get("timeoriginalestimate") or
                            stt.get("originalEstimateSeconds") or 0
                        )

                        # ── Time Spent ──
                        # Debug shows: timespent = None on the story itself
                        # The "4h logged" in Jira UI comes from subtasks
                        # which rolls up into aggregatetimespent = 14400s = 4h
                        # So we must use aggregatetimespent for spent hours
                        s_sp = secs_to_h(
                            sf.get("aggregatetimespent") or
                            sf.get("timespent") or
                            stt.get("timeSpentSeconds") or 0
                        )

                        debug_lines.append(
                            f"    → est={s_est}h  spent={s_sp}h")
                        print(f"[DEBUG]   → est={s_est}h  spent={s_sp}h")

                        # Bucket into DEV or IT
                        if s_sum.startswith("DEV"):
                            dev_est += s_est
                            dev_sp  += s_sp
                        elif s_sum.startswith("IT"):
                            it_est  += s_est
                            it_sp   += s_sp

                    rows.append({
                        "Epic Key":        epic_key,
                        "Sale Order":      sale_order,
                        "PDM":             parse_pdm(epic_summary),
                        "Feature":         parse_feature_code(epic_summary),
                        "Epic Summary":    epic_summary,
                        "Epic Est (h)":    round(epic_est, 1),
                        "Dev Est (h)":     round(dev_est, 1),
                        "Dev Spent (h)":   round(dev_sp,  1),
                        "IT Est (h)":      round(it_est,  1),
                        "IT Spent (h)":    round(it_sp,   1),
                        "Total Est (h)":   round(dev_est + it_est, 1),
                        "Total Spent (h)": round(dev_sp  + it_sp,  1),
                    })

                self._cache[keyword] = rows
                debug_lines.append(f"\n=== COMPLETE: {len(rows)} sale orders ===")
                self.after(0, lambda: self._stop_loading())
                self.after(0, lambda r=rows, l=label: self._finish_load(r, l))

            except Exception as ex:
                import traceback
                tb = traceback.format_exc()
                debug_lines.append(f"\nEXCEPTION: {ex}\n{tb}")
                self.after(0, lambda: self._stop_loading())
                self.after(0, lambda: self._show_err_debug(str(ex), debug_lines, ""))

        threading.Thread(target=do, daemon=True).start()

    def _finish_load(self, rows, label):
        self._all_rows = rows
        self.result_subtitle.config(
            text=f"{len(rows)} sale order(s)  —  click any PDM number to view details")
        self.feat_count.config(text=f"{len(rows)} order(s)")
        self._set_status(f"●  {len(rows)} sale order(s) loaded for '{label}'", GREEN)
        self._display(rows, label)

    # ── Tree click handler ───────────────────────────────────
    def _on_tree_motion(self, event):
        """Show hand2 cursor only when hovering over PDM column."""
        region = self.tree.identify("region", event.x, event.y)
        if region == "cell":
            col_id = self.tree.identify_column(event.x)
            item   = self.tree.identify_row(event.y)
            try:
                col_idx = int(col_id.replace("#","")) - 1
            except ValueError:
                self.tree.config(cursor=""); return
            if (col_idx < len(self._COLS) and
                    self._COLS[col_idx][1] == "PDM" and
                    item not in ("loading","err","subtotal","nodata","")):
                val = self.tree.set(item, self._COLS[col_idx][1].replace(" ","_")
                                    .replace("(","").replace(")",""))
                if val and val != "—":
                    self.tree.config(cursor="hand2")
                    return
        self.tree.config(cursor="")

    def _on_tree_click(self, event):
        """Open Page4 only when PDM column cell is clicked."""
        region = self.tree.identify("region", event.x, event.y)
        if region != "cell": return
        col_id = self.tree.identify_column(event.x)
        item   = self.tree.identify_row(event.y)
        if not item or item in ("loading","err","subtotal","nodata"): return

        try:
            col_idx = int(col_id.replace("#","")) - 1
        except ValueError:
            return
        if col_idx >= len(self._COLS): return

        # Only act on PDM column
        if self._COLS[col_idx][1] != "PDM": return

        # Get the PDM value to confirm it's real
        col_tree_id = self._COLS[col_idx][1].replace(" ","_").replace("(","").replace(")","")
        pdm_val = self.tree.set(item, col_tree_id)
        if not pdm_val or pdm_val == "—":
            return   # no PDM — don't navigate

        # Match to full row data using Epic Key (first column)
        epic_key_col = self._COLS[0][1].replace(" ","_").replace("(","").replace(")","")
        epic_key = self.tree.set(item, epic_key_col)
        for r in self._rows:
            if str(r.get("Epic Key","")) == str(epic_key):
                self.app.show_page4(r)
                return

    # ── Display rows ────────────────────────────────────────
    def _display(self, rows, label=""):
        # Clear tree
        try:
            for item in self.tree.get_children():
                self.tree.delete(item)
        except Exception:
            pass
        self._rows = rows

        if label:
            self._set_status(f"●  {len(rows)} sale order(s) loaded for '{label}'", GREEN)

        if not rows:
            self._update_totals(0,0,0,0,0)
            self.row_count_lbl.config(text="0 rows")
            return

        KEYS = [c[1] for c in self._COLS]
        t_dev_est=t_dev_sp=t_it_est=t_it_sp=t_epic_est=0.0

        for i, row in enumerate(rows):
            vals = []
            for key in KEYS:
                v = row.get(key,"—")
                if isinstance(v, float):
                    vals.append(f"{v:.1f}h" if v > 0 else "—")
                else:
                    vals.append(str(v) if v else "—")
            tag = "even" if i % 2 == 0 else "odd"
            self.tree.insert("", "end", iid=f"row_{i}",
                             values=vals, tags=(tag,))
            t_dev_est  += row.get("Dev Est (h)",  0)
            t_dev_sp   += row.get("Dev Spent (h)", 0)
            t_it_est   += row.get("IT Est (h)",   0)
            t_it_sp    += row.get("IT Spent (h)",  0)
            t_epic_est += row.get("Epic Est (h)",  0)

        # Subtotal row
        sub_vals = [
            "SUBTOTAL", f"{len(rows)} orders", "", "",
            f"{t_epic_est:.1f}h",
            f"{t_dev_est:.1f}h",  f"{t_dev_sp:.1f}h",
            f"{t_it_est:.1f}h",   f"{t_it_sp:.1f}h",
            f"{t_dev_est+t_it_est:.1f}h",
            f"{t_dev_sp+t_it_sp:.1f}h"
        ]
        self.tree.insert("", "end", iid="subtotal",
                         values=sub_vals, tags=("subtot",))

        self._update_totals(t_dev_est, t_dev_sp, t_it_est, t_it_sp, t_epic_est)
        self.row_count_lbl.config(text=f"{len(rows)} row(s)")

    def _update_totals(self, dev_est, dev_sp, it_est, it_sp, epic_est=0.0):
        self._tot_lbls["Epic Est"].config(   text=f"{epic_est:.1f}h")
        self._tot_lbls["Dev Est"].config(    text=f"{dev_est:.1f}h")
        self._tot_lbls["Dev Spent"].config(  text=f"{dev_sp:.1f}h")
        self._tot_lbls["IT Est"].config(     text=f"{it_est:.1f}h")
        self._tot_lbls["IT Spent"].config(   text=f"{it_sp:.1f}h")
        self._tot_lbls["Total Est"].config(  text=f"{dev_est+it_est:.1f}h")
        self._tot_lbls["Total Spent"].config(text=f"{dev_sp+it_sp:.1f}h")

    # ── Settings dialog ─────────────────────────────────────
    def _open_settings(self):
        dlg = tk.Toplevel(self)
        dlg.title("Settings")
        dlg.configure(bg=BG)
        dlg.geometry("480x400")
        dlg.minsize(400, 380)
        dlg.resizable(True, False)
        dlg.grab_set()
        dlg.columnconfigure(1, weight=1)

        # Header
        hdr = tk.Frame(dlg, bg=ACCENT)
        hdr.grid(row=0, column=0, columnspan=2, sticky="ew")
        tk.Label(hdr, text="  ⚙  JIRA CLOUD SETTINGS",
                 bg=ACCENT, fg=BTN_FG,
                 font=(_F_TITLE, 12, "bold"),
                 pady=12).pack(anchor="w")

        # Check if token already saved in registry
        saved_token = reg_load("jira_token", "")
        token_status = "✅  Token saved — leave blank to keep existing" \
                       if saved_token else \
                       "⚠  No saved token — please enter your API token"

        fields = [
            ("Base URL",  JIRA_BASE,                    False),
            ("Email",     self.app.jira_email or "",     False),
            ("API Token", "",                             True),
            ("Project",   JIRA_PROJECT,                  False),
        ]
        entries = []
        for i, (lbl, val, hide) in enumerate(fields):
            tk.Label(dlg, text=lbl,
                     bg=BG, fg=TEXT,
                     font=(_F_BODY, 10),
                     width=12, anchor="w"
                     ).grid(row=i+1, column=0, padx=20, pady=8, sticky="w")
            e = tk.Entry(dlg,
                         bg=PANEL, fg=TEXT,
                         font=(_F_BODY, 10),
                         insertbackground=ACCENT,
                         relief="flat",
                         highlightthickness=1,
                         highlightbackground=BORDER,
                         show="•" if hide else "")
            e.grid(row=i+1, column=1, padx=(0,20), pady=8, sticky="ew", ipady=7)
            if val: e.insert(0, val)
            entries.append(e)

        # Token status indicator
        token_color = GREEN if saved_token else ACCENT2
        tk.Label(dlg,
                 text=f"  {token_status}",
                 bg=BG, fg=token_color,
                 font=(_F_BODY, 8)
                 ).grid(row=3, column=1, padx=(0,20), sticky="w")

        tk.Label(dlg,
                 text="  💡 Token: id.atlassian.com → Security → API Tokens",
                 bg=BG, fg=SUBTEXT,
                 font=(_F_BODY, 8)
                 ).grid(row=5, column=0, columnspan=2, padx=20, pady=(0,4), sticky="w")

        # Registry info
        tk.Label(dlg,
                 text=f"  🔒 Credentials saved to Windows Registry  ({_REG_PATH})",
                 bg=BG, fg=DIMTEXT,
                 font=(_F_BODY, 8)
                 ).grid(row=6, column=0, columnspan=2, padx=20, sticky="w")

        # Separator
        tk.Frame(dlg, bg=BORDER, height=1).grid(
            row=7, column=0, columnspan=2, sticky="ew", padx=0, pady=(8,0))

        def save():
            email = entries[1].get().strip()
            token = entries[2].get().strip()

            if email:
                self.app.jira_email = email
                reg_save("jira_email", email)

            if token:
                # New token entered — save it
                self.app.jira_token = token
                reg_save("jira_token", token)
            elif saved_token:
                # No new token entered — keep existing saved token
                self.app.jira_token = saved_token

            self._cache.clear()
            dlg.destroy()
            self._set_status(
                "●  Settings saved to Registry — credentials auto-load next time",
                GREEN)

        def clear_credentials():
            if messagebox.askyesno(
                "Clear Saved Credentials",
                "This will delete your saved email and API token\n"
                "from the Windows Registry.\n\n"
                "You will need to re-enter them next time.\n\n"
                "Continue?", parent=dlg):
                reg_delete("jira_email")
                reg_delete("jira_token")
                self.app.jira_email = ""
                self.app.jira_token = ""
                entries[1].delete(0, "end")
                entries[2].delete(0, "end")
                messagebox.showinfo("Cleared",
                    "Saved credentials removed from Registry.", parent=dlg)
                dlg.destroy()

        # Buttons
        btn_row = tk.Frame(dlg, bg=BG)
        btn_row.grid(row=8, column=0, columnspan=2,
                     padx=20, pady=12, sticky="ew")
        btn_row.columnconfigure(0, weight=1)
        btn_row.columnconfigure(1, weight=0)

        btn(btn_row, "💾  Save & Remember",
            save, bg=ACCENT, fg=BTN_FG).grid(
            row=0, column=0, sticky="ew", ipady=4, padx=(0,8))

        btn(btn_row, "🗑  Clear Saved",
            clear_credentials,
            bg=RED, fg=BTN_FG).grid(
            row=0, column=1, ipady=4)

    # ── Helpers ─────────────────────────────────────────────
    def _clear_rows(self):
        self._stop_loading()
        try:
            for item in self.tree.get_children():
                self.tree.delete(item)
        except Exception:
            pass
        self._rows = []

    def _set_status(self, msg, color=None):
        self.status_bar.config(text=f"  {msg}", fg=color or SUBTEXT)

    def _show_err_debug(self, msg, debug_lines, raw):
        self._stop_loading()
        self._set_status(f"Error — {msg.splitlines()[0]}", RED)
        self._clear_rows()
        try:
            self.tree.insert("", "end", iid="err",
                values=(f"❌  {msg[:80]}",) + ("",)*10,
                tags=("odd",))
        except Exception:
            pass
        self.after(200, lambda: self._show_debug_popup(debug_lines, raw))

    def _show_debug_popup(self, debug_lines, raw=""):
        dlg = tk.Toplevel(self)
        dlg.title("Debug Info — Jira Response")
        dlg.configure(bg=BG)
        dlg.geometry("780x520")
        tk.Label(dlg, text="Debug Info — paste this here to get help",
                 bg=BG, fg=SUBTEXT, font=FSM).pack(anchor="w", padx=12, pady=(10,4))
        txt = tk.Text(dlg, bg=PANEL, fg=TEXT, font=("Courier New",8),
                      relief="flat", wrap="word",
                      highlightthickness=1, highlightbackground=ACCENT)
        sb  = ttk.Scrollbar(dlg, orient="vertical", command=txt.yview)
        txt.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        txt.pack(fill="both", expand=True, padx=12, pady=(0,8))
        content = "\n".join(debug_lines)
        if raw:
            content += f"\n\n=== RAW RESPONSE ===\n{raw[:2000]}"
        txt.insert("1.0", content)
        txt.config(state="disabled")
        def copy_all():
            dlg.clipboard_clear(); dlg.clipboard_append(content)
            messagebox.showinfo("Copied","Debug info copied!", parent=dlg)
        foot = tk.Frame(dlg, bg=BG); foot.pack(fill="x", padx=12, pady=(0,10))
        btn(foot,"📋  Copy All", copy_all).pack(side="left")
        btn(foot,"Close", dlg.destroy, bg=RED, fg="white").pack(side="right")

    def _show_err(self, msg):
        self._show_err_debug(msg, [msg], "")

    def _no_data(self, msg):
        self._stop_loading()
        self._set_status(msg, SUBTEXT)
        self._clear_rows()
        try:
            self.tree.insert("", "end", iid="nodata",
                values=(msg,) + ("",)*10, tags=("even",))
        except Exception:
            pass

    def _export_csv(self):
        if not getattr(self,"_rows",None):
            messagebox.showinfo("No Data","Fetch data first."); return
        path=filedialog.asksaveasfilename(defaultextension=".csv",
            filetypes=[("CSV","*.csv")],
            initialfile=f"jira_{datetime.now().strftime('%Y%m%d_%H%M')}.csv")
        if not path: return
        export_fields = ["Epic Key","Sale Order","PDM","Feature",
                         "Epic Est (h)",
                         "Dev Est (h)","Dev Spent (h)",
                         "IT Est (h)","IT Spent (h)",
                         "Total Est (h)","Total Spent (h)"]
        with open(path,"w",newline="",encoding="utf-8") as fh:
            w=csv.DictWriter(fh, fieldnames=export_fields, extrasaction="ignore")
            w.writeheader(); w.writerows(self._rows)
        messagebox.showinfo("Exported",f"Saved:\n{path}")


# ─────────────────────────────────────────────────────────────
#  PAGE 4 — PDM DETAIL + JFROG RELEASE NOTES
# ─────────────────────────────────────────────────────────────

# ─────────────────────────────────────────────────────────────
#  PAGE 4 — PDM DETAIL + JFROG RELEASE NOTES
# ─────────────────────────────────────────────────────────────
class Page4(tk.Frame):
    def __init__(self, parent, app, row_data):
        super().__init__(parent, bg=BG)
        self.app       = app
        self.row       = row_data
        self._versions = []
        self._build()

    def _build(self):
        # ── Top bar — same style as Jira page ──
        bar = tk.Frame(self, bg=PANEL2)
        bar.pack(fill="x")
        tk.Frame(bar, bg=ACCENT, width=4).pack(side="left", fill="y")

        brand = tk.Frame(bar, bg=PANEL2)
        brand.pack(side="left", padx=(16,0), pady=10)

        # PDM text logo box
        logo_box = tk.Frame(brand, bg=GOLD)
        logo_box.pack(side="left")
        tk.Label(logo_box, text=" PDM ",
                 bg=GOLD, fg=BTN_FG,
                 font=(_F_TITLE, 13, "bold"),
                 padx=6, pady=6).pack()

        titles = tk.Frame(brand, bg=PANEL2)
        titles.pack(side="left", padx=(10,0))
        tk.Label(titles,
                 text=f"PDM  {self.row.get('PDM','—')}  —  JFROG & RELEASE NOTES",
                 bg=PANEL2, fg=TEXT,
                 font=(_F_TITLE, 13, "bold")).pack(anchor="w")

        # Subtitle — Sale Order / Feature / CSW in white
        sub_row = tk.Frame(titles, bg=PANEL2)
        sub_row.pack(anchor="w")
        for lbl, key, color in [
            ("Sale Order: ", "Sale Order", SUBTEXT),
            ("",             "Sale Order", TEXT),
            ("   Feature: ", "Feature",   SUBTEXT),
            ("",             "Feature",   TEXT),
            ("   CSW: ",     "Epic Key",  SUBTEXT),
            ("",             "Epic Key",  TEXT),
        ]:
            val = lbl if lbl else self.row.get(key, "—")
            tk.Label(sub_row, text=val,
                     bg=PANEL2,
                     fg=SUBTEXT if lbl else TEXT,
                     font=(_F_BODY, 9)).pack(side="left")

        # Back button
        btn(bar, "←  Back to Dashboard",
            lambda: self.app.show_page3(restore=True),
            bg=PANEL3, fg=TEXT,
            padx=12, pady=5).pack(side="right", padx=16, pady=10)

        # ── Status bar ──
        self._status = tk.Label(
            self, text="  ●  Select a version and load release notes",
            bg=PANEL3, fg=TEXT,
            font=(_F_BODY, 9), anchor="w", pady=5)
        self._status.pack(fill="x")

        # ── Hours summary ──
        hrs = tk.Frame(self, bg=PANEL2)
        hrs.pack(fill="x")
        tk.Frame(hrs, bg=BORDER, height=1).pack(side="bottom", fill="x")

        tk.Label(hrs, text="  HOURS SUMMARY",
                 bg=PANEL2, fg=TEXT,
                 font=(_F_BODY, 9, "bold"),
                 pady=10).pack(side="left", padx=(8,16))
        tk.Frame(hrs, bg=BORDER, width=1).pack(side="left", fill="y", pady=6)

        r = self.row
        for name, val, color in [
            ("EPIC EST",    r.get("Epic Est (h)",  0), "#60a5fa"),
            ("DEV EST",     r.get("Dev Est (h)",   0), GREEN),
            ("DEV SPENT",   r.get("Dev Spent (h)", 0), ACCENT2),
            ("IT EST",      r.get("IT Est (h)",    0), GREEN),
            ("IT SPENT",    r.get("IT Spent (h)",  0), ACCENT2),
            ("TOTAL EST",   r.get("Total Est (h)", 0), ACCENT),
            ("TOTAL SPENT", r.get("Total Spent (h)",0),ACCENT2),
        ]:
            cell = tk.Frame(hrs, bg=PANEL2)
            cell.pack(side="left")
            tk.Label(cell, text=name,
                     bg=PANEL2, fg=TEXT,           # ← white
                     font=(_F_BODY, 8, "bold"),
                     pady=5).pack(anchor="w", padx=(14,0))
            tk.Label(cell,
                     text=f"{float(val):.1f}h" if isinstance(val,(int,float)) else str(val),
                     bg=PANEL2, fg=color,
                     font=(_F_TITLE, 12, "bold")).pack(anchor="w", padx=(14,0), pady=(0,5))
            tk.Frame(hrs, bg=BORDER, width=1).pack(side="left", fill="y", pady=6)

        # ── Info chips ──
        chips = tk.Frame(self, bg=BG)
        chips.pack(fill="x", padx=16, pady=(8,4))
        for label, key, color, mono in [
            ("CSW ID",     "Epic Key",   TEAL,    True),
            ("SALE ORDER", "Sale Order", TEXT,    True),
            ("PDM NUMBER", "PDM",        GOLD,    True),
            ("FEATURE",    "Feature",    ACCENT3, False),
        ]:
            chip = tk.Frame(chips, bg=PANEL,
                            highlightthickness=1, highlightbackground=BORDER)
            chip.pack(side="left", padx=(0,8))
            tk.Label(chip, text=label,
                     bg=PANEL, fg=TEXT,            # ← white
                     font=(_F_BODY, 8, "bold"),
                     pady=3).pack(anchor="w", padx=10)
            tk.Label(chip, text=self.row.get(key,"—"),
                     bg=PANEL, fg=color,
                     font=FMONO if mono else FSM
                     ).pack(anchor="w", padx=10, pady=(0,6))

        tk.Frame(self, bg=BORDER, height=1).pack(fill="x", pady=(4,0))

        # ── Resizable paned split ──
        pane = tk.PanedWindow(self, orient="horizontal",
                               bg=BORDER,
                               sashwidth=5, sashrelief="flat", sashpad=0)
        pane.pack(fill="both", expand=True)
        self._build_jfrog_panel(pane)
        self._build_notes_panel(pane)

    # ── LEFT: JFrog panel ───────────────────────────────────
    def _build_jfrog_panel(self, parent):
        left = tk.Frame(parent, bg=PANEL)
        parent.add(left, minsize=240, width=300)

        # Header
        hdr = tk.Frame(left, bg=PANEL3)
        hdr.pack(fill="x")
        tk.Frame(hdr, bg=ACCENT3, width=3).pack(side="left", fill="y")
        tk.Label(hdr, text="  📦  JFROG REPOSITORY",
                 bg=PANEL3, fg=TEXT,
                 font=(_F_BODY, 10, "bold"),
                 pady=10).pack(side="left")
        tk.Frame(left, bg=BORDER, height=1).pack(fill="x")

        # Token
        tk.Label(left, text="API TOKEN",
                 bg=PANEL, fg=SUBTEXT,
                 font=(_F_BODY, 8, "bold")).pack(anchor="w", padx=14, pady=(12,3))
        tok_row = tk.Frame(left, bg=PANEL)
        tok_row.pack(fill="x", padx=14, pady=(0,10))
        self.jfrog_tok_entry = tk.Entry(
            tok_row, bg=PANEL2, fg=TEXT,
            font=FMONOSM,
            insertbackground=ACCENT,
            relief="flat",
            highlightthickness=1,
            highlightbackground=BORDER,
            show="•")
        self.jfrog_tok_entry.pack(fill="x", expand=True, ipady=5)
        # Auto-load from registry if available
        saved_jfrog = self.app.jfrog_token or reg_load("jfrog_token", "")
        if saved_jfrog:
            self.jfrog_tok_entry.insert(0, saved_jfrog)
            self.app.jfrog_token = saved_jfrog

        # Path
        pdm = self.row.get("PDM","—")
        tk.Frame(left, bg=BORDER, height=1).pack(fill="x", padx=14, pady=4)
        tk.Label(left, text="REPOSITORY PATH",
                 bg=PANEL, fg=SUBTEXT,
                 font=(_F_BODY, 8, "bold")).pack(anchor="w", padx=14, pady=(4,2))
        tk.Label(left,
                 text=f"{JFROG_REPO}/{JFROG_CPROC}/{pdm}/{JFROG_PKG}/",
                 bg=PANEL, fg=GOLD,
                 font=(_F_MONO, 8),
                 wraplength=230, justify="left").pack(anchor="w", padx=14, pady=(0,10))

        # Fetch button
        btn(left, "🔍  Fetch Available Versions",
            self._fetch_versions,
            bg=ACCENT, fg=BTN_FG,
            padx=10, pady=8).pack(fill="x", padx=14, pady=(0,10))

        tk.Frame(left, bg=BORDER, height=1).pack(fill="x", padx=14, pady=4)
        tk.Label(left, text="AVAILABLE VERSIONS",
                 bg=PANEL, fg=SUBTEXT,
                 font=(_F_BODY, 8, "bold")).pack(anchor="w", padx=14, pady=(4,4))

        # Version list
        ver_wrap = tk.Frame(left, bg=PANEL)
        ver_wrap.pack(fill="both", expand=True, padx=14, pady=(0,8))
        self.ver_canvas = tk.Canvas(ver_wrap, bg=PANEL, bd=0, highlightthickness=0)
        ver_sb = ttk.Scrollbar(ver_wrap, orient="vertical",
                                command=self.ver_canvas.yview)
        self.ver_inner = tk.Frame(self.ver_canvas, bg=PANEL)
        self.ver_inner.bind("<Configure>",
            lambda e: self.ver_canvas.configure(
                scrollregion=self.ver_canvas.bbox("all")))
        self.ver_canvas.create_window((0,0), window=self.ver_inner, anchor="nw")
        self.ver_canvas.configure(yscrollcommand=ver_sb.set)
        self.ver_canvas.pack(side="left", fill="both", expand=True)
        ver_sb.pack(side="right", fill="y")

        tk.Label(self.ver_inner,
                 text="Click 'Fetch Versions' above",
                 bg=PANEL, fg=DIMTEXT,
                 font=(_F_BODY, 9)).pack(pady=10, padx=8)

        # Status label
        self.jfrog_status = tk.Label(left, text="",
                                      bg=PANEL, fg=SUBTEXT,
                                      font=(_F_BODY, 8),
                                      wraplength=220, justify="left")
        self.jfrog_status.pack(anchor="w", padx=14, pady=(0,8))

    # ── RIGHT: Release notes viewer ─────────────────────────
    def _build_notes_panel(self, parent):
        right = tk.Frame(parent, bg=PANEL)
        parent.add(right, minsize=300)

        # Header
        hdr = tk.Frame(right, bg=PANEL3)
        hdr.pack(fill="x")
        tk.Frame(hdr, bg=GREEN, width=3).pack(side="left", fill="y")
        tk.Label(hdr, text="  📄  RELEASE NOTES",
                 bg=PANEL3, fg=TEXT,
                 font=(_F_BODY, 10, "bold"),
                 pady=10).pack(side="left")
        self.notes_version_lbl = tk.Label(hdr, text="",
                                           bg=PANEL3, fg=GREEN,
                                           font=(_F_BODY, 9, "bold"))
        self.notes_version_lbl.pack(side="left", padx=8)
        tk.Frame(hdr, bg=BORDER, height=1).pack(side="bottom", fill="x")

        # Toolbar
        toolbar = tk.Frame(right, bg=PANEL2)
        toolbar.pack(fill="x")
        tk.Frame(toolbar, bg=BORDER, height=1).pack(side="bottom", fill="x")
        btn(toolbar, "⬇  Download .txt",
            self._save_notes,
            bg=PANEL2, fg=SUBTEXT,
            padx=10, pady=4).pack(side="right", padx=8, pady=4)

        # Text display
        txt_wrap = tk.Frame(right, bg=PANEL)
        txt_wrap.pack(fill="both", expand=True)
        self.notes_txt = tk.Text(
            txt_wrap,
            bg="#0C1A0E", fg="#86EFAC",
            font=(_F_MONO, 10),
            relief="flat", highlightthickness=0,
            wrap="word", state="disabled",
            padx=16, pady=12)
        notes_sb = ttk.Scrollbar(txt_wrap, orient="vertical",
                                  command=self.notes_txt.yview)
        self.notes_txt.configure(yscrollcommand=notes_sb.set)
        notes_sb.pack(side="right", fill="y")
        self.notes_txt.pack(side="left", fill="both", expand=True)

        self._set_notes_text(
            "← Fetch versions from the left panel,\n"
            "   then click any version to load its release notes.")

    # ── Fetch versions ──────────────────────────────────────
    def _fetch_versions(self):
        if requests is None:
            messagebox.showerror("Missing", "Run: pip install requests"); return
        token = self.jfrog_tok_entry.get().strip()
        if not token:
            messagebox.showwarning("Missing", "Please enter your JFrog API token.")
            return
        self.app.jfrog_token = token
        reg_save("jfrog_token", token)   # remember for next session

        pdm  = self.row.get("PDM","—")
        if pdm == "—":
            messagebox.showwarning("No PDM",
                "This sale order has no PDM number — cannot fetch JFrog versions.")
            return

        base = JFROG_BASE.rstrip("/")
        path = f"{JFROG_REPO}/{JFROG_CPROC}/{pdm}/{JFROG_PKG}"
        full_url = f"{base}/artifactory/api/storage/{path}"

        # Show loading state
        self.jfrog_status.config(text="⏳  Connecting to JFrog…", fg=ACCENT)
        for w in self.ver_inner.winfo_children(): w.destroy()
        tk.Label(self.ver_inner, text="⏳  Fetching versions…",
                 bg=PANEL, fg=ACCENT,
                 font=(_F_BODY, 10, "bold")).pack(pady=10)

        def _clear_loading():
            """Always call this before showing any result or error."""
            for w in self.ver_inner.winfo_children():
                w.destroy()

        def do():
            try:
                r = requests.get(full_url,
                    headers={"Authorization": f"Bearer {token}",
                             "Accept": "application/json"},
                    timeout=12)

                if r.status_code == 401:
                    self.after(0, _clear_loading)
                    self.after(0, lambda: (
                        self.jfrog_status.config(
                            text="❌  Authentication failed (401)\n"
                                 "Check your JFrog API token.", fg=RED),
                        self._show_ver_error(
                            "❌  Authentication Failed",
                            "Your JFrog API token is invalid or expired.\n\n"
                            "Generate a new token from JFrog → User Profile → "
                            "Edit Profile → API Key.")))
                    return

                if r.status_code == 404:
                    self.after(0, _clear_loading)
                    self.after(0, lambda: (
                        self.jfrog_status.config(
                            text=f"❌  PDM '{pdm}' not found in JFrog (404)\n"
                                 f"Path: {path}", fg=RED),
                        self._show_ver_error(
                            f"❌  PDM Not Found in JFrog",
                            f"PDM number  {pdm}  was not found in JFrog.\n\n"
                            f"Path checked:\n{path}\n\n"
                            f"Possible reasons:\n"
                            f"• This PDM has not been published to JFrog yet\n"
                            f"• The PDM number extracted from Jira may be incorrect\n"
                            f"• The repository path may have changed")))
                    return

                if r.status_code == 403:
                    self.after(0, _clear_loading)
                    self.after(0, lambda: (
                        self.jfrog_status.config(
                            text="❌  Access denied (403)\n"
                                 "You don't have permission for this path.", fg=RED),
                        self._show_ver_error(
                            "❌  Access Denied",
                            f"You don't have permission to access:\n{path}\n\n"
                            "Contact your JFrog administrator.")))
                    return

                if r.status_code != 200:
                    self.after(0, _clear_loading)
                    self.after(0, lambda: (
                        self.jfrog_status.config(
                            text=f"❌  JFrog error ({r.status_code})\n{r.text[:80]}",
                            fg=RED),
                        self._show_ver_error(
                            f"❌  JFrog Error {r.status_code}",
                            f"Unexpected response from JFrog:\n{r.text[:300]}")))
                    return

                children = r.json().get("children", [])
                versions = sorted(
                    [c["uri"].strip("/") for c in children if c.get("folder")],
                    key=lambda v: [int(x) if x.isdigit() else x
                                   for x in re.split(r'[\.\-]', v)],
                    reverse=True)

                if not versions:
                    self.after(0, _clear_loading)
                    self.after(0, lambda: (
                        self.jfrog_status.config(
                            text=f"⚠  No versions found for PDM '{pdm}'", fg=ACCENT2),
                        self._show_ver_error(
                            f"⚠  No Versions Found",
                            f"PDM  {pdm}  exists in JFrog but has no version folders.\n\n"
                            f"Path: {path}\n\n"
                            f"This may mean the software has not been released yet.")))
                    return

                self._versions = versions
                self.after(0, lambda: self._show_versions(versions))

            except requests.exceptions.Timeout:
                self.after(0, _clear_loading)
                self.after(0, lambda: (
                    self.jfrog_status.config(
                        text="❌  Connection timed out (12s)\n"
                             "Check your network or JFrog URL.", fg=RED),
                    self._show_ver_error(
                        "❌  Connection Timeout",
                        f"JFrog did not respond within 12 seconds.\n\n"
                        f"URL: {full_url}\n\n"
                        f"• Check your internet connection\n"
                        f"• Verify JFrog is accessible from your network")))

            except requests.exceptions.ConnectionError as ex:
                self.after(0, _clear_loading)
                self.after(0, lambda: (
                    self.jfrog_status.config(
                        text=f"❌  Cannot connect to JFrog\n{JFROG_BASE}", fg=RED),
                    self._show_ver_error(
                        "❌  Connection Error",
                        f"Cannot reach JFrog at:\n{JFROG_BASE}\n\n"
                        f"Error: {ex}\n\n"
                        f"Check your network connection and VPN.")))

            except Exception as ex:
                self.after(0, _clear_loading)
                self.after(0, lambda: (
                    self.jfrog_status.config(text=f"❌  Error: {ex}", fg=RED),
                    self._show_ver_error("❌  Unexpected Error", str(ex))))

        threading.Thread(target=do, daemon=True).start()

    def _show_ver_error(self, title, message):
        """Show a clear error message in the versions panel."""
        for w in self.ver_inner.winfo_children():
            w.destroy()
        tk.Label(self.ver_inner, text=title,
                 bg=PANEL, fg=RED,
                 font=(_F_BODY, 10, "bold"),
                 wraplength=220, justify="left").pack(anchor="w", padx=10, pady=(12,4))
        tk.Label(self.ver_inner, text=message,
                 bg=PANEL, fg=SUBTEXT,
                 font=(_F_BODY, 9),
                 wraplength=220, justify="left").pack(anchor="w", padx=10, pady=(0,10))

    def _show_versions(self, versions):
        for w in self.ver_inner.winfo_children(): w.destroy()
        if not versions:
            tk.Label(self.ver_inner, text="No versions found.",
                     bg=PANEL, fg=SUBTEXT, font=(_F_BODY,9)).pack(pady=8)
            self.jfrog_status.config(text="No versions found.", fg=SUBTEXT)
            return

        self.jfrog_status.config(
            text=f"✔  {len(versions)} version(s)\nClick to load release notes.", fg=GREEN)

        for ver in versions:
            row_f = tk.Frame(self.ver_inner, bg=PANEL)
            row_f.pack(fill="x")
            ind = tk.Frame(row_f, bg=PANEL, width=3)
            ind.pack(side="left", fill="y")
            vbtn = tk.Button(row_f,
                text=f"  📦  {ver}",
                command=lambda v=ver, i=ind: self._fetch_release_notes(v, i),
                bg=PANEL, fg=SUBTEXT,
                font=(_F_BODY, 10),
                relief="flat", anchor="w",
                padx=10, pady=7, cursor="hand2", bd=0,
                activebackground=SEL_BG, activeforeground=ACCENT)
            vbtn.pack(side="left", fill="both", expand=True)
            vbtn.bind("<Enter>", lambda e, b=vbtn, i=ind: (
                b.config(bg=SEL_BG, fg=ACCENT), i.config(bg=BORDER)))
            vbtn.bind("<Leave>", lambda e, b=vbtn, i=ind: (
                b.config(bg=PANEL, fg=SUBTEXT), i.config(bg=PANEL)))
            tk.Frame(self.ver_inner, bg=BORDER, height=1).pack(fill="x")

    def _fetch_release_notes(self, version, indicator=None):
        token = self.jfrog_tok_entry.get().strip()
        pdm   = self.row.get("PDM","—")
        base  = JFROG_BASE.rstrip("/")

        if indicator:
            # Reset all indicators
            for w in self.ver_inner.winfo_children():
                if isinstance(w, tk.Frame):
                    for c in w.winfo_children():
                        if isinstance(c, tk.Frame) and c.cget("width")==3:
                            c.config(bg=PANEL)
            indicator.config(bg=ACCENT)

        self._set_notes_text(f"⏳  Loading release notes for v{version}…")
        self.notes_version_lbl.config(text=f"  v{version}")
        self.jfrog_status.config(text=f"Loading v{version}…", fg=ACCENT)
        self._status.config(text=f"  ●  Loading release notes for v{version}", fg=ACCENT)

        def do():
            for fname in ["release_notes.txt","release_notes.md",
                          "ReleaseNotes.txt","RELEASE_NOTES.txt","changelog.txt"]:
                url = (f"{base}/artifactory/{JFROG_REPO}/{JFROG_CPROC}/"
                       f"{pdm}/{JFROG_PKG}/{version}/{fname}")
                try:
                    r = requests.get(url,
                        headers={"Authorization": f"Bearer {token}"},
                        timeout=15)
                    if r.status_code == 200:
                        content = r.text
                        self._notes_content = content
                        self._notes_version = version
                        self.after(0, lambda c=content, v=version:
                            self._show_notes(c, v))
                        return
                except Exception:
                    pass
            self.after(0, lambda: (
                self._set_notes_text(
                    f"❌  No release notes found for v{version}\n\n"
                    f"Tried: release_notes.txt, release_notes.md, "
                    f"ReleaseNotes.txt, changelog.txt"),
                self.jfrog_status.config(
                    text=f"❌  Notes not found for v{version}", fg=RED)))

        threading.Thread(target=do, daemon=True).start()

    def _show_notes(self, content, version):
        self._set_notes_text(content)
        self.notes_version_lbl.config(text=f"  v{version}")
        self.jfrog_status.config(text=f"✔  Loaded — v{version}", fg=GREEN)
        self._status.config(
            text=f"  ✔  Release notes loaded for v{version}", fg=GREEN)

    def _set_notes_text(self, text):
        self.notes_txt.config(state="normal")
        self.notes_txt.delete("1.0", "end")
        self.notes_txt.insert("1.0", text)
        self.notes_txt.config(state="disabled")

    def _save_notes(self):
        if not hasattr(self, "_notes_content"):
            messagebox.showinfo("No Data", "Load release notes first."); return
        path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("Text files","*.txt"),("All files","*.*")],
            initialfile=f"release_notes_{self.row.get('PDM','pdm')}"
                        f"_v{getattr(self,'_notes_version','')}.txt")
        if not path: return
        with open(path,"w",encoding="utf-8") as f:
            f.write(self._notes_content)
        messagebox.showinfo("Saved", f"Saved to:\n{path}")


# ─────────────────────────────────────────────────────────────
#  APP SHELL
# ─────────────────────────────────────────────────────────────
class ElevatorEstimationTool(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Elevator SW Estimation  —  Jira Dashboard")
        self.configure(bg=BG)
        self.geometry("1250x840")
        self.minsize(1000, 680)
        self.resizable(True, True)
        self.jira_email   = ""
        self.jira_token   = ""
        self.jfrog_token  = ""
        self.jira_features = list(JIRA_FEATURES_DEFAULT)
        self._page = None
        self._p3   = None

        # ── Auto-load saved credentials from Windows Registry ──
        self.jira_email  = reg_load("jira_email",  "")
        self.jira_token  = reg_load("jira_token",  "")
        self.jfrog_token = reg_load("jfrog_token", "")

        # ── Window icon (title bar / taskbar) — C-SW logo ──
        try:
            from PIL import Image, ImageTk
            img = Image.open(io.BytesIO(base64.b64decode(_CSW_LOGO_B64)))
            img = img.resize((32, 32), Image.LANCZOS)
            self._icon_img = ImageTk.PhotoImage(img)
            self.iconphoto(True, self._icon_img)
        except Exception:
            pass   # silently skip if Pillow not available

        self.show_page3()

    def _clear(self):
        if self._page:
            self._page.destroy()
            self._page = None

    def show_page3(self, restore=False):
        # If Page3 already exists and we're restoring, just show it
        if restore and self._p3 and self._p3.winfo_exists():
            if self._page and self._page != self._p3:
                self._page.destroy()
                self._page = None
            self._p3.pack(fill="both", expand=True)
            self._page = self._p3
            self.title("Elevator SW Estimation  —  Jira Dashboard")
            return
        # Otherwise build fresh
        self._clear()
        p = Page3(self, self)
        p.pack(fill="both", expand=True)
        self._page = p
        self._p3   = p
        self.title("Elevator SW Estimation  —  Jira Dashboard")

    def show_page4(self, row_data):
        # Hide Page3 instead of destroying it — preserves all loaded data
        if self._p3 and self._p3.winfo_exists():
            self._p3.pack_forget()
        self._page = None
        p = Page4(self, self, row_data)
        p.pack(fill="both", expand=True)
        self._page = p
        self.title(f"PDM Detail  —  {row_data.get('PDM','—')}")


if __name__ == "__main__":
    ElevatorEstimationTool().mainloop()
