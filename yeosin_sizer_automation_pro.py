"""
YEOSIN Sizer Automation Pro v1.0 (2026) - batch jersey/garment personalisation for Photoshop.
Runs on Windows 7 SP1 / 8 / 8.1 / 10 / 11 (build with Python 3.8 for Windows 7, 3.9+ for newer systems).
Requires: Adobe Photoshop and:  pip install pywin32 pillow tkinterdnd2
          (tkinterdnd2 is optional - it only enables drag & drop)
Run:      python yeosin_sizer_automation_pro.py

Formerly "QOW Sizing Automation Pro". What is new in this release
  * Rebranded: YEOSIN Sizer Automation Pro, v1.0 (2026), with a neon-pink theme set as the default look
    (other accent colours are still one click away on the sidebar).
  * Size chart: XSMALL / SMALL / MEDIUM / LARGE / XLARGE / XXLARGE / 3XLARGE / 4XLARGE / 5XLARGE / 6XLARGE,
    plus a nameable Custom size you can save as your own default ("Make it Default"). Old abbreviations
    (XS, XL, 2XL, 3XL...) in older PSDs, CSVs or rosters still match automatically.
  * Quick preset "Sleeves" renamed to "Short Sleeve".
  * Roster: Add Player now reads Name, Size, No - in that order.
  * Batch options next to Fast mode: Sort into Size Folder, Notify, Sound, Save Report.
  * A two-tone finish sound (toggle with "Sound"), a taskbar flash + in-app toast ("Notify"), and an
    optional CSV batch report saved to the output folder ("Save Report").
  * Faster large batches: the live preview thumbnail now redraws every few items instead of every single
    one, so Fast mode spends more of its time in Photoshop and less redrawing the screen - the exported
    file itself is pixel-for-pixel the same either way, nothing about garment quality changes.
  * Right-click the logo in the sidebar for a new app pop-up menu (About, Open Settings Folder, Exit).
  * Still here: opens fast and stays responsive off the UI thread, Fast mode duplicates the template once,
    remembers your settings and size chart, Retry Failed, Excel-friendly CSV import/export, crash log.
"""
import os, sys, re, csv, json, time, queue, threading, subprocess, traceback, tkinter as tk
from collections import Counter
from tkinter import ttk, filedialog, messagebox, font as tkfont

if os.name == "nt":  # crisp text on scaled displays - must run before the first Tk() is created
    try:
        import ctypes
        try: ctypes.windll.shcore.SetProcessDpiAwareness(1)        # Windows 8.1 / 10 / 11
        except Exception: ctypes.windll.user32.SetProcessDPIAware()  # Windows Vista / 7 / 8
    except Exception:
        pass
try:
    import winsound
except ImportError:
    winsound = None
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
except Exception:
    TkinterDnD = DND_FILES = None

# pywin32 and Pillow are imported lazily (in the background) so the window opens immediately
pythoncom = wc = Image = ImageTk = None
_lazy_lock = threading.Lock()


def load_com():
    global pythoncom, wc
    with _lazy_lock:
        if wc is None:
            try:
                import pythoncom as _pc
                import win32com.client as _wc
                pythoncom, wc = _pc, _wc
            except Exception:
                return False
    return True


def load_pil():
    global Image, ImageTk
    with _lazy_lock:
        if Image is None:
            try:
                from PIL import Image as _im, ImageTk as _it
                _im.MAX_IMAGE_PIXELS = None  # big print-size exports are fine
                Image, ImageTk = _im, _it
            except Exception:
                return False
    return True

# ------------------------------------------------------------------ data
APP_NAME = "YEOSIN Sizer Automation Pro"
APP_VERSION = "v1.0 \u2022 2026"
APP_TITLE = f"{APP_NAME} {APP_VERSION}"
ACCENTS = {"Neon Pink": "#ff2fd1", "Emerald Green": "#00e676", "Ocean Blue": "#29b6f6", "Royal Purple": "#b388ff",
           "Sunset Orange": "#ff9800", "Crimson Red": "#ff5252", "Cyber Pink": "#ff4081", "Teal Slate": "#1de9b6"}
DEFAULT_THEME = "Neon Pink"
CONFIG = os.path.join(os.path.expanduser("~"), ".yeosin_sizer_theme.json")
OLD_CONFIG = os.path.join(os.path.expanduser("~"), ".qow_sizing_theme.json")  # settings saved under the old name
SIZES = ["XSMALL", "SMALL", "MEDIUM", "LARGE", "XLARGE", "XXLARGE", "3XLARGE", "4XLARGE", "5XLARGE", "6XLARGE", "Custom"]
BASE = [(38, 27), (40, 28), (42, 29), (44, 30), (46, 31), (48, 32), (50, 33), (52, 33), (54, 33), (56, 33), (52, 23)]
GARMENT_SCALE = {"T-Shirt": 1.0, "Jersey": 1.03, "Hoodie": 1.12, "Shorts": 0.55,
                 "Short Sleeve": 0.45, "Longsleeves": 1.25}  # sample presets only
NAME_KEYS = {"player name", "name", "pname"}
NUM_KEYS = {"player number", "number", "no", "#"}
# old abbreviations still match a PSD / CSV / roster that was set up before the size chart was renamed
SIZE_ALIASES = {"XSMALL": ("xs", "x-small", "extra small"), "SMALL": ("s",), "MEDIUM": ("m",), "LARGE": ("l",),
                "XLARGE": ("xl", "x-large", "extra large"), "XXLARGE": ("xxl", "2xl", "2x", "xx-large"),
                "3XLARGE": ("3xl", "3x", "xxxlarge", "xxx-large"), "4XLARGE": ("4xl", "4x"),
                "5XLARGE": ("5xl", "5x"), "6XLARGE": ("6xl", "6x")}
SIZE_ALIAS_MAP = {alias: canon for canon, aliases in SIZE_ALIASES.items() for alias in aliases}
SIZE_KEYS = {"size label", "size"} | {s.lower() for s in SIZES} | set(SIZE_ALIAS_MAP)
FONT = "Segoe UI"  # falls back to Tahoma / Arial on systems without it
Z = 1.0  # UI scale factor, set from the screen DPI once the window exists
CRASH_LOG = os.path.join(os.path.expanduser("~"), ".yeosin_sizer_error.log")
SAVED = ("tpl", "out", "garment", "fmt", "mode", "dpi", "naming", "case", "size")  # remembered between runs


def px(n):
    return max(1, int(round(n * Z)))

# ------------------------------------------------------------------ palette
P = {}


def _rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def blend(a, b, t):
    return "#%02x%02x%02x" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def lum(h):
    r, g, b = _rgb(h)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255


def on(color):
    return "#000000" if lum(color) > 0.55 else "#ffffff"


def set_palette(mode, accent_name):
    acc = ACCENTS[accent_name]
    if mode == "light":
        p = dict(bg="#f3f5f9", side="#e8ebf2", card="#ffffff", field="#eef1f6", border="#d3d8e2", fg="#1b1f29",
                 muted="#667085", ok="#16a34a", warn="#d97706", err="#dc2626", info="#2563eb", hov="#000000", hovt=0.08,
                 acc_text=blend(acc, "#000000", 0.4))
    else:
        p = dict(bg="#0f1115", side="#0a0c0f", card="#171a21", field="#1f242d", border="#2a303b", fg="#e8eaf0",
                 muted="#8b93a3", ok="#34d399", warn="#fbbf24", err="#f87171", info="#60a5fa", hov="#ffffff", hovt=0.12,
                 acc_text=acc)
    p["acc"], p["acc_fg"], p["mode"] = acc, on(acc), mode
    p["acc_dim"] = blend(acc, p["card"], 0.82)
    P.clear(); P.update(p)


def kind_colors(kind):  # -> fill, text, outline
    if kind == "primary": return P["acc"], P["acc_fg"], P["acc"]
    if kind == "danger": return P["err"], on(P["err"]), P["err"]
    if kind == "info": return P["info"], on(P["info"]), P["info"]
    if kind == "success": return P["ok"], on(P["ok"]), P["ok"]
    return P["field"], P["fg"], P["border"]


def rr(c, x1, y1, x2, y2, r, **kw):
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


class RBtn(tk.Canvas):
    """Flat rounded button with hover, pressed, focus-ring and disabled states."""

    def __init__(self, parent, text, command=None, kind="secondary", w=None, h=32, size=9):
        self.fnt = tkfont.Font(family=FONT, size=size, weight="bold")
        self.text, self.command, self.kind = text, command, kind
        self.enabled, self.hover, self.down = True, False, False
        self._last = None
        super().__init__(parent, width=px(w) if w else self.fnt.measure(text) + px(30), height=px(h), bg=parent.cget("bg"),
                         highlightthickness=0, bd=0, cursor="hand2", takefocus=1)
        for ev, fn in (("<Enter>", self._enter), ("<Leave>", self._leave), ("<ButtonPress-1>", self._press),
                       ("<ButtonRelease-1>", self._release), ("<Configure>", lambda e: self._draw()),
                       ("<FocusIn>", lambda e: self._draw()), ("<FocusOut>", lambda e: self._draw()),
                       ("<Return>", self._key), ("<space>", self._key)):
            self.bind(ev, fn)
        self._draw()

    def _draw(self):
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4: w, h = int(self["width"]), int(self["height"])
        try: focused = self.enabled and self.focus_get() is self
        except Exception: focused = False
        key = (w, h, self.enabled, self.down, self.hover, focused, self.kind, self.text)
        if key == self._last: return  # nothing changed -> skip the redraw
        self._last = key
        self.delete("all")
        bg, fg, bd = kind_colors(self.kind)
        if not self.enabled: bg, fg, bd = P["field"], P["muted"], P["border"]
        elif self.down: bg = blend(bg, "#000000", 0.18)
        elif self.hover: bg = blend(bg, P["hov"], P["hovt"])
        rr(self, 1, 1, w - 1, h - 1, px(9), fill=bg, outline=P["acc_text"] if focused else bd, width=2 if focused else 1)
        self.create_text(w / 2, h / 2, text=self.text, fill=fg, font=self.fnt)

    def _enter(self, e): self.hover = True; self._draw()
    def _leave(self, e): self.hover = self.down = False; self._draw()
    def _press(self, e):
        if self.enabled: self.down = True; self.focus_set(); self._draw()

    def _release(self, e):
        was, self.down = self.down, False
        self._draw()
        if was and self.enabled and 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height() and self.command:
            self.command()

    def _key(self, e):
        if self.enabled and self.command: self.command()

    def set_enabled(self, flag):
        self.enabled = flag; self.configure(cursor="hand2" if flag else "arrow"); self._draw()

    def set_kind(self, kind):
        self.kind = kind; self._draw()

    def set_text(self, text):
        self.text = text; self._draw()


def walk(container):
    for l in container.ArtLayers:
        yield l
    for s in container.LayerSets:
        yield from walk(s)


def com_retry(fn, *a, tries=60, delay=0.5):
    """Photoshop answers "busy" (0x8001010A / 0x80010001) while it is loading or showing a dialog.
    Wait and retry (up to ~30 s) instead of failing."""
    for i in range(tries):
        try: return fn(*a)
        except Exception as e:
            code = e.args[0] if getattr(e, "args", None) else None
            if code in (-2147417846, -2147418111) and i < tries - 1: time.sleep(delay); continue
            raise


def scan_layers(container, path=()):
    """[(path, index, lower-case name)] for every art layer. `path` = LayerSet indexes from the document,
    so the same layer can be found again in a duplicate of the document without walking it again."""
    out = []
    arts = container.ArtLayers
    for i in range(1, arts.Count + 1):
        out.append((path, i, arts.Item(i).Name.lower().strip()))
    sets = container.LayerSets
    for j in range(1, sets.Count + 1):
        out += scan_layers(sets.Item(j), path + (j,))
    return out


def classify(scan):
    t = {"name": [], "no": [], "size": [], "logo": []}
    for path, i, n in scan:
        if "logo" in n: t["logo"].append((path, i))
        elif n in NAME_KEYS: t["name"].append((path, i))
        elif n in NUM_KEYS: t["no"].append((path, i))
        elif n in SIZE_KEYS: t["size"].append((path, i))
    return t


def layer_at(doc, path, i):
    c = doc
    for j in path: c = c.LayerSets.Item(j)
    return c.ArtLayers.Item(i)


# ------------------------------------------------------------------ app
class App(tk.Tk):
    PAGES = (("setup", "⚙", "Setup", "Template, export and sizing"),
             ("roster", "☰", "Roster", "Players, numbers and sizes"),
             ("run", "▶", "Run", "Batch, progress and log"))

    def __init__(self):
        super().__init__()
        self.withdraw()  # hidden until the UI is fully built -> no flicker, appears instantly
        global Z, FONT
        try: Z = min(3.0, max(1.0, self.winfo_fpixels("1i") / 96.0))
        except Exception: Z = 1.0
        try:
            fams = set(tkfont.families(self))
            if FONT not in fams: FONT = next((f for f in ("Tahoma", "Arial", "Helvetica") if f in fams), "TkDefaultFont")
        except Exception:
            pass
        self.q = queue.Queue()  # worker threads -> UI thread
        threading.Thread(target=load_com, daemon=True).start()  # pywin32 loads while the UI is being built
        self.dnd_ok = False
        if TkinterDnD:
            try: TkinterDnD._require(self); self.dnd_ok = True
            except Exception: pass
        cfg = self._load_cfg()
        self.theme = cfg.get("theme") if cfg.get("theme") in ACCENTS else DEFAULT_THEME
        self.mode = cfg.get("mode") if cfg.get("mode") in ("dark", "light") else "dark"
        self.page = cfg.get("page") if cfg.get("page") in [p[0] for p in self.PAGES] else "setup"
        set_palette(self.mode, self.theme)
        self.custom_sizes = [n.strip() for n in cfg.get("custom_sizes", [])
                              if isinstance(n, str) and n.strip()] if isinstance(cfg.get("custom_sizes"), list) else []
        self.title(APP_TITLE)
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(px(1320), sw - 40), min(px(820), sh - 60)  # never taller than a 1366x768 laptop screen
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 3)))
        self.minsize(min(px(1100), w), min(px(700), h)); self.configure(bg=P["bg"])
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.pause_ev, self.cancel_ev = threading.Event(), threading.Event()
        self.pause_ev.set()
        self.last_export = self.worker_thread = self._img = self._img_path = None
        self._pv_busy = self._ps_busy = False
        self._rj = self._sj = None
        d = dict(tpl="", out="", garment="T-Shirt", fmt="JPG", mode="CMYK", dpi="150",
                 naming="[Garment]_[Name]_[No]", case="UPPERCASE", name="", no="", size="SMALL", search="")
        saved = cfg.get("settings") if isinstance(cfg.get("settings"), dict) else {}
        self.v = {k: tk.StringVar(value=str(saved.get(k, x)) if k in SAVED else x) for k, x in d.items()}
        for k, ok in (("fmt", ("JPG", "PNG", "PDF")), ("mode", ("RGB", "CMYK")), ("dpi", ("72", "150", "300")),
                      ("case", ("UPPERCASE", "lowercase", "Title Case", "As Typed"))):
            if self.v[k].get() not in ok: self.v[k].set(d[k])
        if not os.path.isfile(self.v["tpl"].get()): self.v["tpl"].set("")
        if not os.path.isdir(self.v["out"].get()): self.v["out"].set("")
        if self.v["garment"].get() not in GARMENT_SCALE: self.v["garment"].set("T-Shirt")
        if not self.v["naming"].get().strip(): self.v["naming"].set(d["naming"])
        if self.v["size"].get() not in self.all_sizes(): self.v["size"].set("SMALL")
        self.dims = {s: (tk.StringVar(), tk.StringVar()) for s in self.all_sizes()}
        self.shutdown = tk.BooleanVar()
        self.fast = tk.BooleanVar(value=bool(cfg.get("fast", True)))
        self.sort_size = tk.BooleanVar(value=bool(cfg.get("sort_size", False)))
        self.notify = tk.BooleanVar(value=bool(cfg.get("notify", True)))
        self.sound = tk.BooleanVar(value=bool(cfg.get("sound", True)))
        self.report = tk.BooleanVar(value=bool(cfg.get("report", False)))
        # state that survives theme rebuilds
        self.rows, self._next_id, self.by_id = [], 1, {}
        self.add_rows([("SANTOS", "10", "SMALL"), ("REYES", "7", "MEDIUM")])
        self.log_lines, self.running, self.paused = [], False, False
        self.status_text, self.prog_val, self.prog_max = "Ready.", 0, 1
        self.met_vals = {k: "0" for k in ("Total", "Success", "Failed", "Time", "ETA", "Speed")}
        self.ps_ok, self.sort_col, self.sort_rev, self._ed = None, None, False, None
        self.chips = {}
        self._style(); self._build(); self.apply_preset(self.v["garment"].get())
        sd = cfg.get("dims") if isinstance(cfg.get("dims"), dict) else {}
        for s in self.all_sizes():  # restore the user's own size chart (built-in sizes + any custom ones)
            try:
                wv, hv = sd[s]; float(wv); float(hv)
                self.dims[s][0].set(str(wv)); self.dims[s][1].set(str(hv))
            except Exception:
                pass
        self._apply_state()
        # traces are attached after the initial fill so start-up does not trigger saves / refreshes
        self.v["search"].trace_add("write", lambda *_: self._refresh_soon())
        for k in SAVED: self.v[k].trace_add("write", lambda *_: self._save_soon())
        for a, b in self.dims.values():
            a.trace_add("write", lambda *_: self._save_soon()); b.trace_add("write", lambda *_: self._save_soon())
        for v in (self.fast, self.sort_size, self.notify, self.sound, self.report):
            v.trace_add("write", lambda *_: self._save_soon())
        for i, (k, *_r) in enumerate(self.PAGES, 1):
            self.bind_all(f"<Control-Key-{i}>", lambda e, k=k: self.show_page(k))
        self.update_idletasks(); self.deiconify()
        self.after(10, self._pump); self.after(1200, self.check_ps)

    # ---------- styling ----------
    def _style(self):
        s = ttk.Style(self); s.theme_use("clam")
        s.configure("TCombobox", fieldbackground=P["field"], background=P["field"], foreground=P["fg"], arrowcolor=P["muted"],
                    bordercolor=P["border"], lightcolor=P["field"], darkcolor=P["field"], selectbackground=P["field"],
                    selectforeground=P["fg"], padding=4, arrowsize=14)
        s.map("TCombobox", fieldbackground=[("readonly", P["field"])], foreground=[("readonly", P["fg"])],
              bordercolor=[("focus", P["acc"]), ("hover", P["acc"])], background=[("active", P["field"])],
              arrowcolor=[("hover", P["acc_text"])])
        for opt, val in (("background", P["card"]), ("foreground", P["fg"]), ("selectBackground", P["acc"]),
                         ("selectForeground", P["acc_fg"]), ("font", (FONT, 10))):
            self.option_add(f"*TCombobox*Listbox.{opt}", val)
        s.configure("Q.Horizontal.TProgressbar", background=P["acc"], troughcolor=P["field"], bordercolor=P["field"],
                    lightcolor=P["acc"], darkcolor=P["acc"], thickness=10)
        s.configure("Q.Treeview", background=P["card"], fieldbackground=P["card"], foreground=P["fg"], bordercolor=P["card"],
                    lightcolor=P["card"], darkcolor=P["card"], rowheight=px(28), font=(FONT, 10), borderwidth=0)
        s.map("Q.Treeview", background=[("selected", P["acc"])], foreground=[("selected", P["acc_fg"])])
        s.configure("Q.Treeview.Heading", background=P["field"], foreground=P["muted"], relief="flat",
                    font=(FONT, 9, "bold"), padding=(8, 6), borderwidth=0)
        s.map("Q.Treeview.Heading", background=[("active", P["border"])], foreground=[("active", P["fg"])])
        s.configure("Vertical.TScrollbar", background=P["field"], troughcolor=P["card"], bordercolor=P["card"],
                    arrowcolor=P["muted"], lightcolor=P["field"], darkcolor=P["field"])
        s.map("Vertical.TScrollbar", background=[("active", P["border"])])

    # ---------- widget helpers ----------
    def lbl(self, parent, text, muted=False, size=9, bold=True, fg=None, **kw):
        return tk.Label(parent, text=text, bg=kw.pop("bg", parent.cget("bg")), fg=fg or (P["muted"] if muted else P["fg"]),
                        font=(FONT, size, "bold" if bold else "normal"), **kw)

    def card(self, parent, title=None):
        o = tk.Frame(parent, bg=P["card"], highlightthickness=1, highlightbackground=P["border"])
        if title: tk.Label(o, text=title.upper(), bg=P["card"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w", padx=16, pady=(12, 0))
        b = tk.Frame(o, bg=P["card"]); b.pack(fill="both", expand=True, padx=16, pady=(6, 14))
        return o, b

    def btn(self, parent, text, cmd, kind="secondary", **kw):
        return RBtn(parent, text, cmd, kind, **kw)

    def entry(self, parent, var, w=18, **kw):
        return tk.Entry(parent, textvariable=var, width=w, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat",
                        highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["acc"], font=(FONT, 10), **kw)

    def combo(self, parent, var, vals, w=18):
        return ttk.Combobox(parent, textvariable=var, values=vals, width=w, state="readonly", font=(FONT, 10))

    def badge(self, parent, text, color):
        return tk.Label(parent, text=text, fg=color, bg=blend(color, parent.cget("bg"), 0.82), font=(FONT, 9, "bold"), padx=10, pady=3)

    def hover_bind(self, w, base, over):
        w.bind("<Enter>", lambda e: w.config(bg=over)); w.bind("<Leave>", lambda e: w.config(bg=base))

    # ---------- layout ----------
    def _build(self):
        self.chips = {}
        self.columnconfigure(1, weight=1); self.rowconfigure(0, weight=1)
        self._sidebar()
        main = tk.Frame(self, bg=P["bg"]); main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1); main.rowconfigure(1, weight=1)
        hd = tk.Frame(main, bg=P["bg"]); hd.grid(row=0, column=0, sticky="ew", padx=24, pady=(18, 10))
        self.h_title = tk.Label(hd, bg=P["bg"], fg=P["fg"], font=(FONT, 18, "bold")); self.h_title.pack(side="left")
        self.h_sub = tk.Label(hd, bg=P["bg"], fg=P["muted"], font=(FONT, 10)); self.h_sub.pack(side="left", padx=12, pady=(8, 0))
        self.ps_badge = tk.Label(hd, font=(FONT, 9, "bold"), padx=12, pady=5); self.ps_badge.pack(side="right")
        self.stage = tk.Frame(main, bg=P["bg"]); self.stage.grid(row=1, column=0, sticky="nsew", padx=24, pady=(0, 14))
        self.stage.columnconfigure(0, weight=1); self.stage.rowconfigure(0, weight=1)
        self.pages = {"setup": self._pg_setup(self.stage), "roster": self._pg_roster(self.stage), "run": self._pg_run(self.stage)}
        for f in self.pages.values(): f.grid(row=0, column=0, sticky="nsew")
        self.show_page(self.page, save=False)
        if self.dnd_ok:
            for w in (self, *self.pages.values()): self._dnd(w)

    def _sidebar(self):
        sb = tk.Frame(self, bg=P["side"], width=px(210)); sb.grid(row=0, column=0, sticky="nsew")
        sb.pack_propagate(False); sb.grid_propagate(False)
        logo = tk.Frame(sb, bg=P["side"], cursor="hand2"); logo.pack(fill="x", padx=18, pady=(24, 20))
        lg_icon = tk.Label(logo, text="⚡", bg=P["side"], fg=P["acc_text"], font=(FONT, 22)); lg_icon.pack(side="left")
        col = tk.Frame(logo, bg=P["side"]); col.pack(side="left", padx=8)
        lg_t1 = tk.Label(col, text="YEOSIN", bg=P["side"], fg=P["fg"], font=(FONT, 13, "bold")); lg_t1.pack(anchor="w")
        lg_t2 = tk.Label(col, text="Sizer Automation Pro", bg=P["side"], fg=P["muted"], font=(FONT, 9)); lg_t2.pack(anchor="w")
        self._build_app_menu()  # right-click the logo for a pop-up menu (About, Settings Folder, Exit)
        for w in (logo, lg_icon, col, lg_t1, lg_t2):
            w.bind("<Button-3>", lambda e: self.app_menu.tk_popup(e.x_root, e.y_root))
        self.nav = {}
        for key, icon, title, _ in self.PAGES:
            row = tk.Frame(sb, bg=P["side"], cursor="hand2"); row.pack(fill="x", pady=1)
            bar = tk.Frame(row, bg=P["side"], width=4); bar.pack(side="left", fill="y")
            lab = tk.Label(row, text=f"{icon}   {title}", bg=P["side"], fg=P["muted"], font=(FONT, 11, "bold"), anchor="w",
                           padx=16, pady=11, cursor="hand2"); lab.pack(side="left", fill="x", expand=True)
            self.nav[key] = (row, bar, lab)
            for w in (row, bar, lab):
                w.bind("<Button-1>", lambda e, k=key: self.show_page(k))
                w.bind("<Enter>", lambda e, k=key: self._nav_paint(k, True))
                w.bind("<Leave>", lambda e, k=key: self._nav_paint(k, False))
        bot = tk.Frame(sb, bg=P["side"]); bot.pack(side="bottom", fill="x", padx=18, pady=18)
        self.btn(bot, "☀  Light mode" if self.mode == "dark" else "☾  Dark mode", self.toggle_mode, w=174).pack(pady=(0, 14))
        tk.Label(bot, text="ACCENT", bg=P["side"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w")
        dots = tk.Frame(bot, bg=P["side"]); dots.pack(anchor="w", pady=(6, 2))
        self.acc_name = tk.Label(bot, text=self.theme, bg=P["side"], fg=P["muted"], font=(FONT, 9)); self.acc_name.pack(anchor="w")
        for name, color in ACCENTS.items():
            c = tk.Canvas(dots, width=px(22), height=px(22), bg=P["side"], highlightthickness=0, cursor="hand2"); c.pack(side="left", padx=1)
            c.create_oval(px(3), px(3), px(19), px(19), fill=color, outline=P["fg"] if name == self.theme else color, width=2)
            c.bind("<Button-1>", lambda e, n=name: self.apply_theme(n))
            c.bind("<Enter>", lambda e, n=name: self.acc_name.config(text=n))
            c.bind("<Leave>", lambda e: self.acc_name.config(text=self.theme))

    def _nav_paint(self, key, hover=False):
        row, bar, lab = self.nav[key]; active = key == self.page
        bg = P["card"] if active else (P["field"] if hover else P["side"])
        row.config(bg=bg); lab.config(bg=bg, fg=P["acc_text"] if active else (P["fg"] if hover else P["muted"]))
        bar.config(bg=P["acc"] if active else bg)

    def show_page(self, key, save=True):
        self.end_edit(True)
        self.page = key; self.pages[key].tkraise()
        for k in self.nav: self._nav_paint(k)
        info = next(p for p in self.PAGES if p[0] == key)
        self.h_title.config(text=info[2]); self.h_sub.config(text=info[3])
        if save: self._save()

    def _pg_setup(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.rowconfigure(0, weight=1)
        pg.columnconfigure(0, weight=3, uniform="s"); pg.columnconfigure(1, weight=2, uniform="s")
        L = tk.Frame(pg, bg=P["bg"]); L.grid(row=0, column=0, sticky="nsew", padx=(0, 8)); L.columnconfigure(0, weight=1)
        R = tk.Frame(pg, bg=P["bg"]); R.grid(row=0, column=1, sticky="nsew", padx=(8, 0)); R.columnconfigure(0, weight=1)

        o, b = self.card(L, "Files"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12)); b.columnconfigure(1, weight=1)
        drop = tk.Label(b, text="⇩   Drop a PSD / PSB here, or a folder to set the output" if self.dnd_ok
                        else "Click Browse to choose your PSD template and output folder",
                        bg=P["field"], fg=P["muted"], font=(FONT, 10), pady=14, highlightthickness=1, highlightbackground=P["border"])
        drop.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 10))
        for r, (t, k, cmd) in enumerate([("PSD Template", "tpl", self.pick_psd), ("Output Folder", "out", self.pick_out)], 1):
            self.lbl(b, t).grid(row=r, column=0, sticky="w", padx=(0, 12))
            self.entry(b, self.v[k], 24).grid(row=r, column=1, sticky="ew", ipady=4, pady=4)
            self.btn(b, "Browse", cmd).grid(row=r, column=2, padx=(8, 0))
        self.btn(b, "✓  Validate PSD", self.validate, "info").grid(row=3, column=1, sticky="w", pady=(8, 0))
        tips = ("Layer names:  Name / Player Name / PName   ·   Number / No / #   ·   Size / Size Label / Small…\n"
                "Include “Logo” in a layer name to protect it from distortion.")
        self.lbl(b, tips, muted=True, size=8, bold=False, justify="left").grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 0))
        if self.dnd_ok:
            for w in (drop, o): self._dnd(w)

        o, b = self.card(L, "Export settings"); o.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        b.columnconfigure((0, 1), weight=1, uniform="e")
        for i, (t, k, vals) in enumerate([("Garment type", "garment", list(GARMENT_SCALE)), ("File format", "fmt", ["JPG", "PNG", "PDF"]),
                                          ("Colour mode", "mode", ["RGB", "CMYK"]), ("Export DPI", "dpi", ["72", "150", "300"])]):
            r, c = (i // 2) * 2, i % 2
            self.lbl(b, t).grid(row=r, column=c, sticky="w", padx=(0 if c == 0 else 8, 0))
            self.combo(b, self.v[k], vals, 16).grid(row=r + 1, column=c, sticky="ew", padx=(0 if c == 0 else 8, 0 if c else 8), pady=(2, 8))

        o, b = self.card(L, "File naming"); o.grid(row=2, column=0, sticky="ew"); b.columnconfigure(1, weight=1)
        self.lbl(b, "Naming format").grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.combo(b, self.v["naming"], ["[Garment]_[Name]_[No]", "[Name]_[No]", "[No]_[Name]_[Size]", "[Size]_[Name]_[No]", "[Garment]_[Name]_[No]_[Size]"], 30).grid(row=0, column=1, sticky="ew", pady=3)
        self.lbl(b, "Auto text case").grid(row=1, column=0, sticky="w", padx=(0, 12))
        self.combo(b, self.v["case"], ["UPPERCASE", "lowercase", "Title Case", "As Typed"], 30).grid(row=1, column=1, sticky="ew", pady=3)

        o, b = self.card(R, "Quick presets"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        fl = tk.Frame(b, bg=P["card"]); fl.pack(fill="x")
        for i, g in enumerate(GARMENT_SCALE):
            self.chips[g] = self.btn(fl, g, lambda g=g: self.apply_preset(g), h=30)
            self.chips[g].grid(row=i // 3, column=i % 3, padx=3, pady=3, sticky="ew"); fl.columnconfigure(i % 3, weight=1)

        o, b = self.card(R, "Size dimensions (inches)"); o.grid(row=1, column=0, sticky="ew")
        for c, t in enumerate(("Size", "Width", "", "Height")):
            self.lbl(b, t, muted=True, size=8).grid(row=0, column=c, sticky="w", padx=3)
        sizes_here = self.all_sizes()
        for r, s_ in enumerate(sizes_here, 1):
            self.lbl(b, s_).grid(row=r, column=0, sticky="w", padx=(0, 14))
            self.entry(b, self.dims[s_][0], 7, justify="center").grid(row=r, column=1, padx=3, pady=2, ipady=2)
            self.lbl(b, "×", muted=True).grid(row=r, column=2)
            self.entry(b, self.dims[s_][1], 7, justify="center").grid(row=r, column=3, padx=3, ipady=2)
        nr = len(sizes_here) + 1
        self.custom_name_var = tk.StringVar()
        self.lbl(b, "Name your Custom size:", muted=True, size=8).grid(row=nr, column=0, columnspan=4, sticky="w", pady=(12, 2))
        self.entry(b, self.custom_name_var, 14).grid(row=nr + 1, column=0, columnspan=4, sticky="ew", pady=(0, 6))
        self.btn(b, "★  Make it Default", self.make_default_size, "primary", h=30).grid(row=nr + 2, column=0, columnspan=4, sticky="ew")
        self.lbl(b, "Sample sizing presets only. Follow your official size chart.", size=8, fg=P["warn"]).grid(row=nr + 3, column=0, columnspan=4, sticky="w", pady=(10, 0))
        return pg

    def _pg_roster(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(1, weight=1)
        o, b = self.card(pg, "Add player"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        row = tk.Frame(b, bg=P["card"]); row.pack(fill="x")
        self.lbl(row, "Name").pack(side="left")
        e1 = self.entry(row, self.v["name"], 16); e1.pack(side="left", padx=(6, 12), ipady=4)
        self.lbl(row, "Size").pack(side="left")
        self.combo(row, self.v["size"], self.all_sizes(), 9).pack(side="left", padx=(6, 12))
        self.lbl(row, "No").pack(side="left")
        e2 = self.entry(row, self.v["no"], 5); e2.pack(side="left", padx=(6, 12), ipady=4)
        self.btn(row, "+  Add", self.add_player, "primary").pack(side="left")
        for e in (e1, e2): e.bind("<Return>", lambda ev: self.add_player())
        self.btn(row, "Export CSV", self.export_csv).pack(side="right", padx=(6, 0))
        self.btn(row, "Import CSV", self.import_csv).pack(side="right", padx=(6, 0))
        self.btn(row, "Paste", self.paste).pack(side="right", padx=(6, 0))

        o, b = self.card(pg); o.grid(row=1, column=0, sticky="nsew"); b.rowconfigure(1, weight=1); b.columnconfigure(0, weight=1)
        bar = tk.Frame(b, bg=P["card"]); bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        self.lbl(bar, "Search").pack(side="left")
        self.entry(bar, self.v["search"], 22).pack(side="left", padx=8, ipady=3)
        self.bd_total = self.badge(bar, "0 players", P["info"]); self.bd_total.pack(side="left", padx=(8, 4))
        self.bd_warn = self.badge(bar, "⚠ 0", P["warn"]); self.bd_warn.pack(side="left", padx=4)
        self.bd_err = self.badge(bar, "✘ 0", P["err"]); self.bd_err.pack(side="left", padx=4)
        self.btn(bar, "Clear All", self.clear_all, "danger").pack(side="right")
        self.btn(bar, "Delete Selected", self.del_selected).pack(side="right", padx=6)

        cols = ("idx", "name", "no", "size", "status")
        self.tree = t = ttk.Treeview(b, columns=cols, show="headings", style="Q.Treeview", selectmode="extended")
        for c, (w, anc) in zip(cols, ((50, "center"), (280, "w"), (90, "center"), (120, "center"), (200, "w"))):
            t.column(c, width=px(w), anchor=anc, stretch=c in ("name", "status"))
        self._headings()
        sc = ttk.Scrollbar(b, orient="vertical", command=t.yview); t.configure(yscrollcommand=sc.set)
        t.grid(row=1, column=0, sticky="nsew"); sc.grid(row=1, column=1, sticky="ns")
        t.tag_configure("even", background=P["card"]); t.tag_configure("odd", background=blend(P["card"], P["field"], 0.55))
        t.tag_configure("hit", background=P["acc_dim"])
        for tag, col in (("warn", P["warn"]), ("err", P["err"]), ("ok", P["ok"]), ("busy", P["info"])): t.tag_configure(tag, foreground=col)
        self.lbl(b, "Double-click a cell to edit  ·  click a header to sort  ·  Delete removes selected  ·  right-click for more"
                 + ("  ·  drop a CSV here" if self.dnd_ok else ""), muted=True, size=8, bold=False).grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        t.bind("<Double-1>", self.edit_cell); t.bind("<Button-1>", lambda e: self.end_edit(True))
        t.bind("<MouseWheel>", lambda e: self.end_edit(False)); t.bind("<Delete>", lambda e: self.del_selected())
        t.bind("<Control-a>", lambda e: (t.selection_set(t.get_children()), "break")[1]); t.bind("<Button-3>", self.ctx_menu)
        self.ctx = tk.Menu(self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"], activeforeground=P["acc_fg"], bd=0)
        self.ctx.add_command(label="Duplicate", command=self.dup_selected); self.ctx.add_command(label="Delete", command=self.del_selected)
        if self.dnd_ok: self._dnd(t)
        return pg

    def _pg_run(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(2, weight=1)
        o, b = self.card(pg, "Batch control"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        top = tk.Frame(b, bg=P["card"]); top.pack(fill="x")
        self.status = self.lbl(top, "Ready.", fg=P["acc_text"], size=10); self.status.pack(side="left")
        tk.Checkbutton(top, text="Shut down PC after batch", variable=self.shutdown, bg=P["card"], fg=P["fg"], selectcolor=P["field"],
                       activebackground=P["card"], activeforeground=P["fg"], highlightthickness=0, font=(FONT, 9)).pack(side="right")
        tk.Checkbutton(top, text="Fast mode (open template once)", variable=self.fast, bg=P["card"], fg=P["fg"], selectcolor=P["field"],
                       activebackground=P["card"], activeforeground=P["fg"], highlightthickness=0, font=(FONT, 9)).pack(side="right", padx=(0, 18))
        opts = tk.Frame(b, bg=P["card"]); opts.pack(fill="x", pady=(6, 0))
        self.lbl(opts, "Batch options:", muted=True, size=8).pack(side="left", padx=(0, 10))
        for txt, var in (("Sort into Size Folder", self.sort_size), ("Notify", self.notify),
                         ("Sound", self.sound), ("Save Report", self.report)):
            tk.Checkbutton(opts, text=txt, variable=var, bg=P["card"], fg=P["fg"], selectcolor=P["field"],
                           activebackground=P["card"], activeforeground=P["fg"], highlightthickness=0,
                           font=(FONT, 9)).pack(side="left", padx=(0, 14))
        self.prog = ttk.Progressbar(b, style="Q.Horizontal.TProgressbar"); self.prog.pack(fill="x", pady=10)
        ctl = tk.Frame(b, bg=P["card"]); ctl.pack(fill="x")
        self.b_start = self.btn(ctl, "▶   START BATCH", self.start, "primary", h=42, size=11); self.b_start.pack(side="left", fill="x", expand=True)
        self.b_pause = self.btn(ctl, "Pause", self.pause, h=42); self.b_pause.pack(side="left", padx=(8, 0))
        self.b_resume = self.btn(ctl, "Resume", self.resume, h=42); self.b_resume.pack(side="left", padx=(8, 0))
        self.b_cancel = self.btn(ctl, "Cancel Job", self.cancel, "danger", h=42); self.b_cancel.pack(side="left", padx=(8, 0))
        self.b_retry = self.btn(ctl, "Retry Failed", self.retry_failed, h=42); self.b_retry.pack(side="left", padx=(8, 0))

        mt = tk.Frame(pg, bg=P["bg"]); mt.grid(row=1, column=0, sticky="ew", pady=(0, 12)); self.met = {}
        colors = {"Success": P["ok"], "Failed": P["err"]}
        for i, k in enumerate(self.met_vals):
            mt.columnconfigure(i, weight=1, uniform="m")
            t = tk.Frame(mt, bg=P["card"], highlightthickness=1, highlightbackground=P["border"])
            t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 6, 0))
            self.lbl(t, k.upper(), muted=True, size=8).pack(anchor="w", padx=14, pady=(10, 0))
            self.met[k] = self.lbl(t, "0", fg=colors.get(k, P["acc_text"]), size=18); self.met[k].pack(anchor="w", padx=14, pady=(0, 10))

        bot = tk.Frame(pg, bg=P["bg"]); bot.grid(row=2, column=0, sticky="nsew"); bot.rowconfigure(0, weight=1)
        bot.columnconfigure(0, weight=1)
        o, b = self.card(bot, "Live activity log"); o.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        b.rowconfigure(0, weight=1); b.columnconfigure(0, weight=1)
        self.log = tk.Text(b, bg=P["field"], fg=P["fg"], relief="flat", state="disabled", font=("Consolas", 9), height=6,
                           highlightthickness=0, padx=8, pady=6)
        self.log.grid(row=0, column=0, sticky="nsew"); self.log.tag_config("ok", foreground=P["ok"]); self.log.tag_config("err", foreground=P["err"])
        sc = ttk.Scrollbar(b, orient="vertical", command=self.log.yview); self.log.configure(yscrollcommand=sc.set); sc.grid(row=0, column=1, sticky="ns")
        o, b = self.card(bot, "Live export preview"); o.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        self.prev = tk.Label(b, text="No export yet", bg=P["field"], fg=P["muted"], width=30, height=7, font=(FONT, 9)); self.prev.pack(fill="x")
        for t, c, k in (("Open Output Folder", self.open_out, "secondary"), ("View Last Export", self.view_last, "info"), ("Clear Log", self.clear_log, "secondary")):
            self.btn(b, t, c, k).pack(fill="x", pady=(8, 0))
        return pg

    def _apply_state(self):
        self.paint_ps(); self.status.config(text=self.status_text)
        self.prog.config(maximum=self.prog_max, value=self.prog_val)
        for k, v in self.met_vals.items(): self.met[k].config(text=v)
        for ln in self.log_lines: self._log_write(ln)
        self.set_run_buttons(); self.show_preview(); self.refresh_tree()
        for g, b in self.chips.items(): b.set_kind("primary" if g == self.v["garment"].get() else "secondary")

    def _load_cfg(self):
        for path in (CONFIG, OLD_CONFIG):  # fall back to settings saved under the old "QOW" name, once
            try:
                with open(path, encoding="utf-8") as f: cfg = json.load(f)
                return cfg if isinstance(cfg, dict) else {}
            except Exception:
                continue
        return {}

    def _save_soon(self):
        if self._sj:
            try: self.after_cancel(self._sj)
            except Exception: pass
        self._sj = self.after(800, self._save)

    def _save(self):
        self._sj = None
        try:
            data = {"theme": self.theme, "mode": self.mode, "page": self.page, "fast": bool(self.fast.get()),
                    "sort_size": bool(self.sort_size.get()), "notify": bool(self.notify.get()),
                    "sound": bool(self.sound.get()), "report": bool(self.report.get()),
                    "custom_sizes": list(self.custom_sizes),
                    "settings": {k: self.v[k].get() for k in SAVED},
                    "dims": {s: [self.dims[s][0].get(), self.dims[s][1].get()] for s in self.all_sizes()}}
            tmp = CONFIG + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f: json.dump(data, f)
            os.replace(tmp, CONFIG)  # atomic: a crash can never leave a half-written settings file
        except Exception:
            pass

    def apply_theme(self, name):
        self.theme = name; self.after(10, self._restyle)

    def toggle_mode(self):
        self.mode = "light" if self.mode == "dark" else "dark"; self.after(10, self._restyle)

    def _rebuild(self):  # rebuild every page's widgets in place (new theme, new size chart, etc.)
        self.end_edit(False)
        for w in self.winfo_children(): w.destroy()
        self._style(); self._build(); self._apply_state()

    def _restyle(self):
        set_palette(self.mode, self.theme); self.configure(bg=P["bg"])
        self._rebuild(); self._save()
        self.say(f"Look changed: {self.mode} mode, {self.theme}")

    # ---------- app pop-up menu (right-click the logo) ----------
    def _build_app_menu(self):
        self.app_menu = tk.Menu(self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"],
                                activeforeground=P["acc_fg"], bd=0)
        self.app_menu.add_command(label="\u2139  About " + APP_NAME, command=self.show_about)
        self.app_menu.add_command(label="\U0001F4C2  Open Settings Folder", command=self.open_settings_folder)
        self.app_menu.add_separator()
        self.app_menu.add_command(label="\u2922  Reset Window Size", command=self.reset_window)
        self.app_menu.add_separator()
        self.app_menu.add_command(label="\u2716  Exit", command=self.on_close)

    def show_about(self):
        messagebox.showinfo("About", f"{APP_TITLE}\n\nBatch jersey / garment personalisation for Adobe Photoshop.")

    def open_settings_folder(self):
        folder = os.path.dirname(CONFIG)
        if os.path.isdir(folder): os.startfile(folder)

    def reset_window(self):
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(px(1320), sw - 40), min(px(820), sh - 60)
        self.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 3)))

    # ---------- helpers ----------
    def post(self, fn, *a):
        """Thread-safe: run fn(*a) later on the Tk thread."""
        self.q.put((fn, a))

    def _pump(self):
        t0 = time.perf_counter()
        try:
            while time.perf_counter() - t0 < 0.025:  # never hog the UI thread for more than ~25 ms
                fn, a = self.q.get_nowait()
                try: fn(*a)
                except tk.TclError: pass  # widget was rebuilt / destroyed meanwhile
                except Exception: self.report_callback_exception(*sys.exc_info())
        except queue.Empty:
            pass
        finally:
            self.after(15 if not self.q.empty() else 40, self._pump)

    def report_callback_exception(self, exc, val, tb):
        txt = "".join(traceback.format_exception(exc, val, tb))
        try:
            with open(CRASH_LOG, "a", encoding="utf-8") as f: f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + txt + "\n")
        except OSError:
            pass
        try: self._say(f"[{time.strftime('%H:%M:%S')}] ✘ Internal error: {val}  (details: {CRASH_LOG})")
        except Exception: pass

    def _refresh_soon(self):  # debounce roster refresh while typing in the search box
        if self._rj:
            try: self.after_cancel(self._rj)
            except Exception: pass
        self._rj = self.after(120, self.refresh_tree)

    def say(self, msg):
        self.post(self._say, f"[{time.strftime('%H:%M:%S')}] {msg}")

    def _say(self, line):
        self.log_lines = (self.log_lines + [line])[-500:]; self._log_write(line)

    def _log_write(self, line):
        tag = "ok" if "] ✔" in line else ("err" if "] ✘" in line or "Fatal" in line else "")
        try:
            lg = self.log; lg.config(state="normal"); lg.insert("end", line + "\n", tag)
            if int(lg.index("end-1c").split(".")[0]) > 700: lg.delete("1.0", "201.0")  # keep the widget light
            lg.see("end"); lg.config(state="disabled")
        except tk.TclError: pass

    def clear_log(self):
        self.log_lines = []
        self.log.config(state="normal"); self.log.delete("1.0", "end"); self.log.config(state="disabled")

    def paint_ps(self):
        col, txt = {None: (P["muted"], "● Photoshop: checking…"), True: (P["ok"], "● Photoshop connected"),
                    False: (P["warn"], "● Photoshop not detected (launches on start)"),
                    "nocom": (P["err"], "● pywin32 missing - cannot talk to Photoshop")}[self.ps_ok]
        self.ps_badge.config(text=txt, fg=col, bg=blend(col, P["bg"], 0.82))

    def check_ps(self):  # the COM probe can block while Photoshop is busy -> never on the UI thread
        if not self.running and not self._ps_busy:
            self._ps_busy = True
            threading.Thread(target=self._ps_probe, daemon=True).start()
        self.after(4000, self.check_ps)

    def _ps_probe(self):
        state = False
        try:
            if not load_com(): state = "nocom"
            else:
                pythoncom.CoInitialize()
                try: wc.GetActiveObject("Photoshop.Application"); state = True
                except Exception: pass
                finally: pythoncom.CoUninitialize()
        except Exception:
            pass
        self.post(self._ps_done, state)

    def _ps_done(self, state):
        self._ps_busy = False
        if not self.running:
            self.ps_ok = state; self.paint_ps()

    def pick_psd(self):
        p = filedialog.askopenfilename(filetypes=[("Photoshop", "*.psd *.psb")])
        if p: self.v["tpl"].set(p)

    def pick_out(self):
        p = filedialog.askdirectory()
        if p: self.v["out"].set(p)

    def apply_preset(self, g):
        self.v["garment"].set(g)
        for s, (w, h) in zip(SIZES, BASE):
            k = GARMENT_SCALE[g]; self.dims[s][0].set(f"{w * k:.1f}"); self.dims[s][1].set(f"{h * k:.1f}")
        for name, b in self.chips.items():
            if b.winfo_exists(): b.set_kind("primary" if name == g else "secondary")

    def make_default_size(self):
        """'Make it Default': names the current Custom width/height and saves it as a size of its own,
        selected by default on the Roster page - without touching the generic Custom row itself."""
        name = self.custom_name_var.get().strip()
        if not name: return messagebox.showwarning("Custom size", "Type a name for your custom size first.")
        if name.lower() in (s.lower() for s in SIZES[:-1]) or name.lower() == "custom":
            return messagebox.showwarning("Custom size", f"\"{name}\" is already a built-in size name.")
        try:
            w, h = float(self.dims["Custom"][0].get()), float(self.dims["Custom"][1].get())
            if w <= 0 or h <= 0: raise ValueError
        except ValueError:
            return messagebox.showwarning("Custom size", "Enter a valid width and height on the Custom row first.")
        if name not in self.custom_sizes: self.custom_sizes.append(name)
        if name not in self.dims: self.dims[name] = (tk.StringVar(), tk.StringVar())
        self.dims[name][0].set(f"{w:.1f}"); self.dims[name][1].set(f"{h:.1f}")
        self.v["size"].set(name)
        self._rebuild(); self._save()
        self.say(f"\u2605 \"{name}\" saved as your default size ({w:.1f}\" \u00d7 {h:.1f}\").")

    # ---------- drag & drop ----------
    def _dnd(self, widget):
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", lambda e: self.drop_files(self.tk.splitlist(e.data)))
        except Exception: pass

    def drop_files(self, paths):
        for p in paths:
            low = p.lower()
            if os.path.isdir(p): self.v["out"].set(p); self.say(f"Output folder set: {p}")
            elif low.endswith((".psd", ".psb")): self.v["tpl"].set(p); self.say(f"PSD template set: {os.path.basename(p)}")
            elif low.endswith((".csv", ".txt")): self.import_file(p); self.show_page("roster")

    # ---------- size chart (built-in sizes + any custom ones the user saved) ----------
    def all_sizes(self):
        base = SIZES[:-1]  # every built-in size except the trailing "Custom" slot
        extra = [n for n in self.custom_sizes if n not in base]
        return base + extra + ["Custom"]

    def canon(self, size):
        s = (size or "").strip().lower()
        for n in self.all_sizes():
            if n.lower() == s: return n
        return SIZE_ALIAS_MAP.get(s)

    # ---------- roster ----------
    def parse_line(self, ln):
        ln = ln.strip()
        if not ln: return None
        p = [x.strip() for x in (ln.split("\t") if "\t" in ln else next(csv.reader([ln])))]
        if not p or p[0].lower() in ("name", "player name"): return None
        if len(p) >= 3: return p[0], p[1], p[2]
        if len(p) == 2: return p[0], p[1], self.v["size"].get()
        return None

    def add_rows(self, items):
        for n, no, sz in items:
            self.rows.append(dict(id=self._next_id, name=n, no=no, size=sz, run="", export="", err="")); self._next_id += 1
        self.refresh_tree()
        try: self.tree.yview_moveto(1)
        except (AttributeError, tk.TclError): pass

    def add_player(self):
        n, no = self.v["name"].get().strip(), self.v["no"].get().strip()
        if not n: return
        self.add_rows([(n, no, self.v["size"].get())]); self.v["name"].set(""); self.v["no"].set("")

    def paste(self):
        try: text = self.clipboard_get()
        except tk.TclError: return
        items = [i for i in map(self.parse_line, text.splitlines()) if i]
        self.add_rows(items); self.say(f"Pasted {len(items)} player(s)")

    def import_file(self, p):
        with open(p, "rb") as f: raw = f.read()
        for enc in ("utf-8-sig", "cp1252", "latin-1"):  # Excel on Windows saves CSV as Windows-1252
            try: text = raw.decode(enc); break
            except UnicodeDecodeError: continue
        items = [i for i in map(self.parse_line, text.splitlines()) if i]
        self.add_rows(items); self.say(f"Imported {len(items)} player(s) from {os.path.basename(p)}")

    def import_csv(self):
        p = filedialog.askopenfilename(filetypes=[("CSV/Text", "*.csv *.txt")])
        if p: self.import_file(p)

    def export_csv(self):
        p = filedialog.asksaveasfilename(defaultextension=".csv")
        if p:
            with open(p, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f); w.writerow(["Name", "No", "Size"]); w.writerows((r["name"], r["no"], r["size"]) for r in self.rows)

    def del_selected(self):
        ids = {int(i) for i in self.tree.selection()}
        if ids: self.rows = [r for r in self.rows if r["id"] not in ids]; self.refresh_tree()

    def dup_selected(self):
        ids = {int(i) for i in self.tree.selection()}
        self.add_rows([(r["name"], r["no"], r["size"]) for r in self.rows if r["id"] in ids])

    def clear_all(self):
        if self.rows and messagebox.askyesno("Clear roster", f"Remove all {len(self.rows)} players?"):
            self.rows = []; self.refresh_tree()

    def ctx_menu(self, e):
        iid = self.tree.identify_row(e.y)
        if iid:
            if iid not in self.tree.selection(): self.tree.selection_set(iid)
            self.ctx.tk_popup(e.x_root, e.y_root)

    def issues(self):
        nos = Counter(r["no"].strip().lower() for r in self.rows if r["no"].strip())
        full = Counter((r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()) for r in self.rows)
        out = {}
        for r in self.rows:
            n, no, sz = r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()
            if self.canon(r["size"]) is None: out[r["id"]] = ("✘ Unknown size", "err")
            elif full[(n, no, sz)] > 1: out[r["id"]] = ("⚠ Exact duplicate", "warn")
            elif no and nos[no] > 1: out[r["id"]] = ("⚠ Duplicate number", "warn")
            elif not n: out[r["id"]] = ("⚠ Missing name", "warn")
        return out

    def row_status(self, r, iss):
        run = r["run"]
        if run: return run, "ok" if run.startswith("✔") else "err" if run.startswith("✘") else "busy" if run.startswith("Proc") else ""
        return iss.get(r["id"], ("Ready", ""))

    def _headings(self):
        for c, t in zip(("idx", "name", "no", "size", "status"), ("#", "Name", "No", "Size", "Status")):
            arrow = (" ▼" if self.sort_rev else " ▲") if c == self.sort_col else ""
            self.tree.heading(c, text=t + arrow, anchor="w" if c in ("name", "status") else "center", command=lambda c=c: self.sort_by(c))

    def sort_by(self, col):
        self.end_edit(True)
        self.sort_rev = not self.sort_rev if col == self.sort_col else False; self.sort_col = col
        iss = self.issues()

        def key(r):
            if col == "idx": return r["id"]
            if col == "no":
                s = r["no"].strip(); return (0, int(s), "") if s.isdigit() else (1, 0, s.lower())
            if col == "size":
                c = self.canon(r["size"]); return self.all_sizes().index(c) if c else 99
            if col == "status": return self.row_status(r, iss)[0]
            return r["name"].lower()
        self.rows.sort(key=key, reverse=self.sort_rev); self._headings(); self.refresh_tree()

    def refresh_tree(self):
        self._rj = None
        self.by_id = {r["id"]: r for r in self.rows}
        t = getattr(self, "tree", None)
        if t is None or not t.winfo_exists(): return
        sel = set(t.selection()); t.delete(*t.get_children())
        iss, q, warn, err = self.issues(), self.v["search"].get().strip().lower(), 0, 0
        for i, r in enumerate(self.rows):
            text, lvl = self.row_status(r, iss)
            if not r["run"]: warn += lvl == "warn"; err += lvl == "err"
            tags = ["odd" if i % 2 else "even", lvl]
            if q and q in f"{r['name']} {r['no']} {r['size']}".lower(): tags.append("hit")
            t.insert("", "end", iid=str(r["id"]), values=(i + 1, r["name"], r["no"], r["size"], text), tags=tuple(x for x in tags if x))
        t.selection_set([s for s in sel if t.exists(s)])
        card = P["card"]
        for w, txt, col in ((self.bd_total, f"{len(self.rows)} players", P["info"]), (self.bd_warn, f"⚠ {warn} warning{'s' * (warn != 1)}", P["warn"] if warn else P["muted"]),
                            (self.bd_err, f"✘ {err} invalid", P["err"] if err else P["muted"])):
            w.config(text=txt, fg=col, bg=blend(col, card, 0.82))
        try: self.set_run_buttons()  # keeps "Retry Failed" in step with the table
        except (AttributeError, tk.TclError): pass

    # ---------- inline editing ----------
    def edit_cell(self, e):
        t = self.tree
        if t.identify_region(e.x, e.y) != "cell": return
        key, iid = {"#2": "name", "#3": "no", "#4": "size"}.get(t.identify_column(e.x)), t.identify_row(e.y)
        if not key or not iid: return
        self.end_edit(True)
        x, y, w, h = t.bbox(iid, t.identify_column(e.x))
        row = next(r for r in self.rows if str(r["id"]) == iid)
        if key == "size":
            ed = ttk.Combobox(t, values=self.all_sizes(), state="readonly", font=(FONT, 10)); ed.set(row[key])
            ed.bind("<<ComboboxSelected>>", lambda ev: self.end_edit(True))
        else:
            ed = tk.Entry(t, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat", font=(FONT, 10), highlightthickness=2,
                          highlightbackground=P["acc"], highlightcolor=P["acc"])
            ed.insert(0, row[key]); ed.select_range(0, "end")
            ed.bind("<FocusOut>", lambda ev: self.after_idle(self.end_edit, True))
        ed.bind("<Return>", lambda ev: self.end_edit(True)); ed.bind("<Escape>", lambda ev: self.end_edit(False))
        ed.place(x=x, y=y, width=w, height=h); ed.focus_set(); self._ed = (ed, row, key)

    def end_edit(self, commit):
        if not self._ed: return
        ed, row, key = self._ed; self._ed = None
        try: val = ed.get().strip()
        except tk.TclError: val = None
        try: ed.destroy()
        except tk.TclError: pass
        if commit and val is not None and val != row[key]:
            row[key], row["run"] = val, ""; self.refresh_tree()

    # ---------- Photoshop ----------
    def _dlg(self, kind, title, msg):
        self.after(10, lambda: getattr(messagebox, kind)(title, msg))

    def validate(self):
        tpl = self.v["tpl"].get()
        if not os.path.isfile(tpl): return messagebox.showwarning("PSD", "Choose a PSD template first.")
        if self.running: return messagebox.showinfo("Validate PSD", "A batch is running - validate again when it finishes.")
        if not load_com(): return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        self.say("Validating PSD… (Photoshop may take a moment)")
        threading.Thread(target=self._validate_job, args=(tpl,), daemon=True).start()

    def _validate_job(self, tpl):  # runs off the UI thread so the window never freezes
        try:
            pythoncom.CoInitialize()
            try:
                ps = com_retry(wc.Dispatch, "Photoshop.Application")
                try: com_retry(setattr, ps, "DisplayDialogs", 3)  # no pop-ups that would keep Photoshop "busy"
                except Exception: pass
                doc = com_retry(ps.Open, tpl)
                try: names = com_retry(lambda: [l.Name for l in walk(doc)])
                finally: doc.Close(2)
            finally:
                pythoncom.CoUninitialize()
        except Exception as e:
            return self.post(self._dlg, "showerror", "Validate PSD", f"Could not read the PSD in Photoshop:\n{e}")
        low = [n.lower().strip() for n in names]
        res = [("Name layer", any(n in NAME_KEYS for n in low)), ("Number layer", any(n in NUM_KEYS for n in low)),
               ("Size layer", any(n in SIZE_KEYS for n in low)), ("Logo layer(s)", any("logo" in n for n in low))]
        self.post(self._dlg, "showinfo", "Validate PSD",
                  "\n".join(f"{'✔' if ok else '✘'} {t}" for t, ok in res) + f"\n\n{len(names)} layers scanned.")

    def _setup_ps(self, ps):
        saved = {}
        try: saved["DisplayDialogs"] = ps.DisplayDialogs; ps.DisplayDialogs = 3  # no pop-ups that would stall a batch
        except Exception: pass
        saved["RulerUnits"] = com_retry(lambda: ps.Preferences.RulerUnits); com_retry(setattr, ps.Preferences, "RulerUnits", 2)  # inches
        return saved

    def _restore_ps(self, ps, saved):
        if "DisplayDialogs" in saved:
            try: ps.DisplayDialogs = saved["DisplayDialogs"]
            except Exception: pass
        try: ps.Preferences.RulerUnits = saved["RulerUnits"]
        except Exception: pass

    def _render(self, doc, tg, strict, ow, oh, c, name, no, size, size_c, W, H):
        """Fill the text, resize, convert and save one document. The caller closes `doc`."""
        for key, val in (("name", name), ("no", no), ("size", size)):
            for ref in list(tg[key]):
                try: layer_at(doc, *ref).TextItem.Contents = val
                except Exception:
                    if strict: raise
                    tg[key].remove(ref)  # not a text layer: ignore it from now on
        logos = []
        for ref in tg["logo"]:
            try: logos.append(layer_at(doc, *ref))
            except Exception: pass
        com_retry(doc.ResizeImage, W, H, c["dpi"], 4)  # bicubic
        for l in logos:  # undo distortion on logos
            try: l.Resize(100 * ow / W, 100 * oh / H, 5)
            except Exception: pass
        fmt = c["fmt"]
        want = 3 if (c["mode"] == "CMYK" and fmt != "PNG") else 2  # Photoshop modes: 2 = RGB, 3 = CMYK
        try: cur = doc.Mode
        except Exception: cur = None
        if cur != want: doc.ChangeMode(want)
        fname = c["naming"].replace("[Garment]", c["garment"]).replace("[Name]", name).replace("[No]", no).replace("[Size]", size)
        fname = re.sub(r'[\\/:*?"<>|]+', "", fname).strip() or "export"
        ext = {"JPG": ".jpg", "PNG": ".png", "PDF": ".pdf"}[fmt]
        outdir = c["out"]
        if c.get("sort_size"):
            folder = re.sub(r'[\\/:*?"<>|]+', "", size_c).strip() or "Unsized"
            outdir = os.path.join(c["out"], folder)
            os.makedirs(outdir, exist_ok=True)
        path, i = os.path.join(outdir, fname + ext), 1
        while os.path.exists(path):
            path = os.path.join(outdir, f"{fname}_{i}{ext}"); i += 1
        opt = wc.Dispatch({"JPG": "Photoshop.JPEGSaveOptions", "PNG": "Photoshop.PNGSaveOptions", "PDF": "Photoshop.PDFSaveOptions"}[fmt])
        if fmt == "JPG": opt.Quality = 12
        com_retry(doc.SaveAs, path, opt, True)
        return path

    def _slow(self, ps, c, name, no, size, size_c, W, H):  # classic method: open the PSD for every player
        doc = com_retry(ps.Open, c["tpl"])
        try:
            ow, oh = doc.Width, doc.Height
            return self._render(doc, classify(com_retry(scan_layers, doc)), False, ow, oh, c, name, no, size, size_c, W, H)
        finally:
            doc.Close(2)  # never save changes to the template

    def _dup(self, ps, ctx, c):  # fast method: template opened once, a duplicate is edited per player
        if ctx["master"] is None:
            m = com_retry(ps.Open, c["tpl"])
            try: ow, oh, tg = m.Width, m.Height, classify(com_retry(scan_layers, m))
            except Exception:
                try: m.Close(2)
                except Exception: pass
                raise
            ctx.update(master=m, ow=ow, oh=oh, tg=tg)
        return com_retry(ctx["master"].Duplicate)

    def process(self, ps, row, c, ctx):
        name, no, size = row
        fix = {"UPPERCASE": str.upper, "lowercase": str.lower, "Title Case": str.title}.get(c["case"], lambda s: s)
        name = fix(name)
        size_c = self.canon(size) or size
        W, H = c["dims"][self.canon(size)]
        fast_err = None
        if ctx["fast"]:
            doc = None
            try:
                doc = self._dup(ps, ctx, c)
                path = self._render(doc, ctx["tg"], ctx["probed"], ctx["ow"], ctx["oh"], c, name, no, size, size_c, W, H)
                ctx["probed"] = True
                return path
            except Exception as e:
                fast_err = e
            finally:
                if doc is not None:
                    try: doc.Close(2)
                    except Exception: pass
        path = self._slow(ps, c, name, no, size, size_c, W, H)  # (a genuine error, e.g. disk full, is raised from here)
        if fast_err is not None:
            ctx["fast"] = False
            self.say(f"Fast mode switched off for this batch ({fast_err}); using the normal method.")
        return path

    # ---------- batch control ----------
    def retry_failed(self):
        self.start(retry=True)

    def start(self, retry=False):
        if self.running: return
        self.end_edit(True)
        if not load_com(): return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        if not self.rows: return messagebox.showwarning("Roster", "Roster is empty. Add players on the Roster page.")
        if not os.path.isfile(self.v["tpl"].get()) or not os.path.isdir(self.v["out"].get()):
            self.show_page("setup"); return messagebox.showwarning("Setup", "Select a valid PSD template and output folder.")
        iss = self.issues()
        bad = [r for r in self.rows if iss.get(r["id"], ("", ""))[1] == "err"]
        if bad:
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in bad]); self.tree.see(str(bad[0]["id"]))
            return messagebox.showwarning("Size", f"Unknown size: {bad[0]['size']}")
        warns = [r for r in self.rows if iss.get(r["id"], ("", ""))[1] == "warn"]
        if warns and not retry and not messagebox.askyesno("Check roster", f"{len(warns)} row(s) have warnings (duplicates or missing names).\n\nStart the batch anyway?"):
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in warns]); return
        todo = [r for r in self.rows if r["run"].startswith("✘")] if retry else list(self.rows)
        if not todo: return messagebox.showinfo("Retry failed", "There are no failed rows to retry.")
        dims = {}
        try:
            for s in {self.canon(r["size"]) for r in todo}:
                w, h = (float(x.get()) for x in self.dims[s])
                if w <= 0 or h <= 0: raise ValueError
                dims[s] = (w, h)
            dpi = int(self.v["dpi"].get())
        except ValueError:
            self.show_page("setup"); return messagebox.showwarning("Size dimensions", "Check the width / height values for the sizes used in your roster.")
        cfg = dict(tpl=self.v["tpl"].get(), out=self.v["out"].get(), garment=self.v["garment"].get(), fmt=self.v["fmt"].get(),
                   mode=self.v["mode"].get(), dpi=dpi, naming=self.v["naming"].get(), case=self.v["case"].get(), dims=dims,
                   fast=bool(self.fast.get()), sort_size=bool(self.sort_size.get()))
        jobs = [(r["id"], r["name"], r["no"], r["size"]) for r in todo]
        for r in todo: r["run"] = "Queued"
        self.cancel_ev.clear(); self.pause_ev.set(); self.running, self.paused = True, False
        self.prog_val, self.prog_max = 0, len(jobs); self.status_text = "Starting…"
        self.met_vals = {k: "0" for k in self.met_vals}; self.met_vals["Total"] = str(len(jobs))
        self._apply_state()
        self.worker_thread = threading.Thread(target=self.worker, args=(jobs, cfg), daemon=True)
        self.worker_thread.start()

    def worker(self, jobs, cfg):  # background thread: talks to Photoshop, reports through self.post()
        ok = bad = 0; t0 = time.time()
        prev_every = 1 if len(jobs) <= 20 else 5  # bigger batches redraw the live preview less often -> faster Fast mode
        ctx = dict(master=None, fast=cfg["fast"], probed=False)
        ps = saved = None; com = False
        try:
            pythoncom.CoInitialize(); com = True
            ps = com_retry(wc.Dispatch, "Photoshop.Application"); saved = self._setup_ps(ps)
            self.say(f"Batch started: {len(jobs)} item(s)" + ("  ·  fast mode" if ctx["fast"] else ""))
            for i, (rid, name, no, size) in enumerate(jobs, 1):
                self.pause_ev.wait()
                if self.cancel_ev.is_set(): self.say("Cancelled."); break
                self.post(self.set_run, rid, "Processing…")
                try:
                    self.last_export = self.process(ps, (name, no, size), cfg, ctx); ok += 1
                    self.say(f"✔ {os.path.basename(self.last_export)}")
                    self.post(self.set_run, rid, "✔ Done", self.last_export, "")
                    if i == len(jobs) or i % prev_every == 0: self.post(self.show_preview)
                except Exception as e:
                    bad += 1; self.say(f"✘ {name} #{no}: {e}"); self.post(self.set_run, rid, "✘ Failed", "", str(e))
                self.post(self.update_metrics, i, len(jobs), ok, bad, time.time() - t0)
        except Exception as e:
            self.say(f"Fatal: {e}")
        finally:
            if ctx["master"] is not None:
                try: ctx["master"].Close(2)
                except Exception: pass
            if saved is not None: self._restore_ps(ps, saved)
            if com:
                try: pythoncom.CoUninitialize()
                except Exception: pass
        self.post(self.finish, ok, bad, time.time() - t0)

    def set_run(self, rid, text, export="", err=""):  # updates ONE table row instead of rebuilding the whole table
        r = self.by_id.get(rid)
        if r is None: return
        r["run"] = text
        if export: r["export"] = export
        if err: r["err"] = err
        t, iid = getattr(self, "tree", None), str(rid)
        try:
            if t is None or not t.exists(iid): return
            i = t.index(iid); q = self.v["search"].get().strip().lower()
            tags = ["odd" if i % 2 else "even", self.row_status(r, {})[1]]
            if q and q in f"{r['name']} {r['no']} {r['size']}".lower(): tags.append("hit")
            t.item(iid, values=(i + 1, r["name"], r["no"], r["size"], text), tags=tuple(x for x in tags if x))
            t.see(iid)
        except tk.TclError: pass

    def update_metrics(self, i, n, ok, bad, el):
        self.prog_val, self.prog_max, self.status_text = i, n, f"Processing {i}/{n}"
        self.met_vals = dict(zip(self.met_vals, map(str, [n, ok, bad, f"{el:.1f}s", f"{el / i * (n - i):.0f}s", f"{i / el * 60 if el else 0:.1f} p/m"])))
        try:
            self.prog.config(value=i); self.status.config(text=self.status_text)
            for k, v in self.met_vals.items(): self.met[k].config(text=v)
        except tk.TclError: pass

    def set_run_buttons(self):
        failed = not self.running and any(r["run"].startswith("✘") for r in self.rows)
        for b, flag in ((self.b_start, not self.running), (self.b_pause, self.running and not self.paused),
                        (self.b_resume, self.running and self.paused), (self.b_cancel, self.running), (self.b_retry, failed)):
            b.set_enabled(flag)

    def finish(self, ok=0, bad=0, el=0.0):
        cancelled = self.cancel_ev.is_set()
        self.running = self.paused = False
        for r in self.rows:
            if r["run"] == "Queued": r["run"] = ""
        self.status_text = ("Cancelled." if cancelled else "Done.") + f"  {ok} ok, {bad} failed"
        self.status.config(text=self.status_text)
        self.set_run_buttons(); self.refresh_tree(); self.show_preview()
        self.say(f"Finished: {ok} done, {bad} failed in {el:.1f}s")
        if not cancelled:
            self._play_finish_sound()
            self._save_report(ok, bad, el)
            if self.notify.get():
                self._flash_taskbar()
                self._toast(APP_NAME, f"Batch finished: {ok} done, {bad} failed in {el:.1f}s.")
        if self.shutdown.get() and not cancelled:
            subprocess.run(["shutdown", "/s", "/t", "60"], creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            self.say("PC will shut down in 60s (run 'shutdown /a' to abort).")

    def _play_finish_sound(self):  # a quick two-tone "pop" instead of one flat beep; "Sound" turns it off
        if not (winsound and self.sound.get()): return
        def go():
            try: winsound.Beep(1046, 90); winsound.Beep(1568, 110)
            except Exception:
                try: winsound.MessageBeep(0x40)
                except Exception: pass
        threading.Thread(target=go, daemon=True).start()

    def _flash_taskbar(self):  # flashes the taskbar button so a finished batch gets noticed from another window
        try:
            import ctypes
            ctypes.windll.user32.FlashWindow(int(self.frame(), 16), True)
        except Exception:
            pass

    def _toast(self, title, msg):  # small in-app pop-up in the corner of the screen, auto-dismisses
        try:
            top = tk.Toplevel(self); top.overrideredirect(True); top.attributes("-topmost", True)
            w, h = px(320), px(76)
            x = self.winfo_screenwidth() - w - 24; y = self.winfo_screenheight() - h - 60
            top.geometry(f"{w}x{h}+{x}+{y}"); top.configure(bg=P["card"], highlightthickness=2, highlightbackground=P["acc"])
            tk.Label(top, text=title, bg=P["card"], fg=P["acc_text"], font=(FONT, 10, "bold"), anchor="w").pack(fill="x", padx=14, pady=(10, 0))
            tk.Label(top, text=msg, bg=P["card"], fg=P["fg"], font=(FONT, 9), anchor="w", justify="left",
                     wraplength=w - 28).pack(fill="x", padx=14, pady=(2, 10))
            top.bind("<Button-1>", lambda e: top.destroy()); top.after(4500, lambda: top.winfo_exists() and top.destroy())
        except Exception:
            pass

    def _save_report(self, ok, bad, el):  # "Save Report": a CSV summary dropped in the output folder
        if not self.report.get(): return
        outdir = self.v["out"].get()
        if not os.path.isdir(outdir): return
        path = os.path.join(outdir, "Batch_Report_" + time.strftime("%Y%m%d_%H%M%S") + ".csv")
        try:
            with open(path, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["Batch finished", time.strftime("%Y-%m-%d %H:%M:%S"), f"{ok} succeeded", f"{bad} failed", f"{el:.1f}s"])
                w.writerow([])
                w.writerow(["Name", "No", "Size", "Result", "Export file", "Details"])
                for r in self.rows:
                    w.writerow([r["name"], r["no"], r["size"], r["run"], os.path.basename(r.get("export") or ""), r.get("err", "")])
            self.say(f"Report saved: {os.path.basename(path)}")
        except Exception as e:
            self.say(f"Could not save report: {e}")

    def pause(self):
        self.pause_ev.clear(); self.paused = True; self.status_text = "Paused"; self.status.config(text="Paused"); self.set_run_buttons()

    def resume(self):
        self.pause_ev.set(); self.paused = False; self.status_text = f"Processing {self.prog_val}/{self.prog_max}"
        self.status.config(text=self.status_text); self.set_run_buttons()

    def cancel(self):
        self.cancel_ev.set(); self.pause_ev.set(); self.paused = False; self.set_run_buttons()

    # ---------- preview (thumbnail is made in a background thread) ----------
    def show_preview(self):
        p, w = self.last_export, getattr(self, "prev", None)
        if not p or w is None or not w.winfo_exists(): return
        if p == self._img_path and self._img is not None:
            w.config(image=self._img, text="", width=0, height=0)
        elif p.lower().endswith((".jpg", ".png")):
            if not self._pv_busy:
                self._pv_busy = True
                threading.Thread(target=self._preview_job, args=(p,), daemon=True).start()
        else:
            w.config(image="", text=os.path.basename(p), width=30, height=7)

    def _preview_job(self, path):
        im = None
        try:
            if load_pil():
                im = Image.open(path)
                try: im.draft("RGB", (px(500), px(300)))  # JPEG: decode at reduced size = much faster
                except Exception: pass
                im = im.convert("RGB"); im.thumbnail((px(250), px(150)))
        except Exception:
            im = None
        self.post(self._thumb_ready, im, path)

    def _thumb_ready(self, im, path):
        self._pv_busy = False
        w = getattr(self, "prev", None)
        if im is not None and w is not None and w.winfo_exists():
            self._img = ImageTk.PhotoImage(im); self._img_path = path
            w.config(image=self._img, text="", width=0, height=0)
        if self.last_export and self.last_export != path: self.show_preview()  # a newer export arrived meanwhile

    def on_close(self):
        if self.running:
            if not messagebox.askyesno("Batch running", "A batch is still running.\n\nCancel it and exit?"): return
            self.cancel()
            if self.worker_thread is not None: self.worker_thread.join(5)
        self._save(); self.destroy()

    def open_out(self):
        if os.path.isdir(self.v["out"].get()): os.startfile(self.v["out"].get())

    def view_last(self):
        if self.last_export and os.path.exists(self.last_export): os.startfile(self.last_export)


def main():
    try:
        App().mainloop()
    except Exception:
        txt = traceback.format_exc()
        try:
            with open(CRASH_LOG, "a", encoding="utf-8") as f: f.write(time.strftime("%Y-%m-%d %H:%M:%S ") + txt + "\n")
        except OSError:
            pass
        try:
            r = tk.Tk(); r.withdraw()
            messagebox.showerror(APP_NAME, "The app could not start.\n\n" + txt[-700:] + "\nDetails saved to:\n" + CRASH_LOG)
            r.destroy()
        except Exception:
            pass


if __name__ == "__main__":
    main()
