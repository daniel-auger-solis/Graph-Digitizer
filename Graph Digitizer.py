"""
Graph Digitizer v6  –  Daniel Ignacio Auger Solis
Requiere: pip install pillow openpyxl numpy
"""

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
import math, csv, json, base64
from io import BytesIO
import numpy as np

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

try:
    from PIL import Image, ImageTk, ImageGrab, ImageDraw
except ImportError:
    import subprocess, sys
    subprocess.check_call([sys.executable, "-m", "pip", "install", "pillow"])
    from PIL import Image, ImageTk, ImageGrab, ImageDraw

# ── Paleta ─────────────────────────────────────────────────────────────────────
BG       = "#0f1117"
PANEL    = "#1a1d27"
PANEL2   = "#141720"
ACCENT   = "#00e5ff"
ACCENT2  = "#ff6b6b"
ACCENT3  = "#a8ff78"
WARN     = "#ffaa00"
TEXT     = "#e8eaf0"
TDIM     = "#6b7280"
BORDER   = "#2d3148"
SEL      = "#1e3a4a"
PTCOLOR  = "#c084fc"
REGCOLOR = "#f97316"
INTCOLOR = "#38bdf8"

CALIB_COLORS = ["#ff6b6b", "#ffaa00", "#00e5ff", "#a8ff78"]
CALIB_LABELS = ["X1", "X2", "Y1", "Y2"]
REG_MODELS   = ["Lineal","Cuadrática","Cúbica","Potencial","Exponencial","Logarítmica"]
INT_PALETTE  = ["#38bdf8","#fb923c","#a3e635","#f472b6","#818cf8","#34d399"]

# ══════════════════════════════════════════════════════════════════════════════
# Modelos de datos
# ══════════════════════════════════════════════════════════════════════════════
class CalibPoint:
    def __init__(self, label, color):
        self.label = label; self.color = color
        self.ix = None; self.iy = None
        self.value = tk.StringVar()
        self._btn_widget = None; self._status_label = None

class DataPoint:
    _counter = 0
    def __init__(self, vx, vy, ix, iy, note=""):
        DataPoint._counter += 1
        self.idx = DataPoint._counter
        self.vx = vx; self.vy = vy
        self.ix = ix; self.iy = iy
        self.note = note

class RegPoint:
    def __init__(self, vx, vy, ix, iy):
        self.vx = vx; self.vy = vy; self.ix = ix; self.iy = iy

class Regression:
    _id = 0
    def __init__(self, name=""):
        Regression._id += 1
        self.rid = Regression._id
        self.name = name or f"Reg {self.rid}"
        self.model = tk.StringVar(value="Lineal")
        self.points: list[RegPoint] = []
        self.result = {}
        self.visible = True
        self.color = REGCOLOR

class InterpPoint:
    def __init__(self, vx, vy, ix, iy):
        self.vx = vx; self.vy = vy; self.ix = ix; self.iy = iy

class Interpolation:
    _id = 0
    def __init__(self, name=""):
        Interpolation._id += 1
        self.iid = Interpolation._id
        self.name = name or f"Interp {self.iid}"
        self.raw_ix: list[float] = []
        self.raw_iy: list[float] = []
        self.n_pts  = tk.IntVar(value=20)
        self.points: list[InterpPoint] = []
        self.visible_curve  = True
        self.visible_points = True
        self.color = INT_PALETTE[(self.iid - 1) % len(INT_PALETTE)]

# ══════════════════════════════════════════════════════════════════════════════
# Regresión pura (funciones)
# ══════════════════════════════════════════════════════════════════════════════
def _r2(y_true, y_pred):
    ss_res = np.sum((y_true - y_pred)**2)
    ss_tot = np.sum((y_true - np.mean(y_true))**2)
    return 1.0 if ss_tot == 0 else float(1 - ss_res / ss_tot)

def _fit_model(model, xs, ys):
    try:
        if model == "Lineal":
            c = np.polyfit(xs, ys, 1); yp = np.polyval(c, xs); a, b = c
            s = "+" if b >= 0 else "-"
            return {"eq": f"y = {a:.4g}x {s} {abs(b):.4g}", "r2": _r2(ys,yp), "coeffs": list(c), "model": model}
        elif model == "Cuadrática":
            c = np.polyfit(xs, ys, 2); yp = np.polyval(c, xs); a, b, cc = c
            return {"eq": f"y = {a:.4g}x² + {b:.4g}x + {cc:.4g}", "r2": _r2(ys,yp), "coeffs": list(c), "model": model}
        elif model == "Cúbica":
            c = np.polyfit(xs, ys, 3); yp = np.polyval(c, xs); a, b, cc, d = c
            return {"eq": f"y = {a:.4g}x³ + {b:.4g}x² + {cc:.4g}x + {d:.4g}", "r2": _r2(ys,yp), "coeffs": list(c), "model": model}
        elif model == "Potencial":
            if np.any(xs <= 0) or np.any(ys <= 0): return None
            cl = np.polyfit(np.log(xs), np.log(ys), 1); b, lna = cl; a = np.exp(lna)
            yp = a * xs**b
            return {"eq": f"y = {a:.4g}·x^{b:.4g}", "r2": _r2(ys,yp), "coeffs": [a, b], "model": model}
        elif model == "Exponencial":
            if np.any(ys <= 0): return None
            cl = np.polyfit(xs, np.log(ys), 1); b, lna = cl; a = np.exp(lna)
            yp = a * np.exp(b * xs)
            return {"eq": f"y = {a:.4g}·e^({b:.4g}x)", "r2": _r2(ys,yp), "coeffs": [a, b], "model": model}
        elif model == "Logarítmica":
            if np.any(xs <= 0): return None
            c = np.polyfit(np.log(xs), ys, 1); yp = np.polyval(c, np.log(xs)); a, b = c
            s = "+" if b >= 0 else "-"
            return {"eq": f"y = {a:.4g}·ln(x) {s} {abs(b):.4g}", "r2": _r2(ys,yp), "coeffs": list(c), "model": model}
    except: pass
    return None

def _eval_model(model, coeffs, xs):
    if model == "Logarítmica":
        return np.polyval(coeffs, np.log(np.maximum(xs, 1e-300)))
    elif model in ("Lineal","Cuadrática","Cúbica"):
        return np.polyval(coeffs, xs)
    elif model == "Potencial":
        a, b = coeffs; return a * np.maximum(xs, 1e-300)**b
    elif model == "Exponencial":
        a, b = coeffs; return a * np.exp(b * xs)
    return np.zeros_like(xs)

# ══════════════════════════════════════════════════════════════════════════════
# App principal
# ══════════════════════════════════════════════════════════════════════════════
class GraphDigitizer(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Graph Digitizer")
        self.configure(bg=BG)
        self.minsize(1120, 740)

        self._orig  = None
        self._photo = None
        self._zoom  = 1.0
        self._ox = 0.0; self._oy = 0.0
        self._pan_last = (0, 0)

        # Calibración
        self._cps = [CalibPoint(l, c) for l, c in zip(CALIB_LABELS, CALIB_COLORS)]
        self._calib_step   = 0
        self._calibrated   = False
        self._calib_started = False   # si el usuario ya presionó "Iniciar"
        self._moving_calib = None
        self._x_log  = tk.BooleanVar(value=False)
        self._y_log  = tk.BooleanVar(value=False)
        self._x_base = tk.StringVar(value="10")
        self._y_base = tk.StringVar(value="10")

        # Modo: None | "data" | "reg" | "interp"
        self._mode = None

        # Visibilidad
        self._show_calib_markers = tk.BooleanVar(value=True)
        self._show_data_markers  = tk.BooleanVar(value=True)
        self._show_reg_curves    = tk.BooleanVar(value=True)
        self._show_interp_curves = tk.BooleanVar(value=True)
        self._show_interp_pts    = tk.BooleanVar(value=True)

        # Datos
        self._data_points: list[DataPoint] = []

        # Regresiones
        self._regressions: list[Regression] = []
        self._active_reg: Regression | None = None

        # Interpolaciones (lista como regresiones)
        self._interpolations: list[Interpolation] = []
        self._active_interp: Interpolation | None = None
        self._drawing = False

        # Estilo Excel
        self._excel_locale = tk.StringVar(value="es")  # "es" | "en"

        self._build_ui()
        self._bind_events()

    # ══════════════════════════════════════════════════════════════════════════
    # Transformaciones
    # ══════════════════════════════════════════════════════════════════════════
    def _i2c(self, ix, iy): return ix*self._zoom+self._ox, iy*self._zoom+self._oy
    def _c2i(self, cx, cy): return (cx-self._ox)/self._zoom, (cy-self._oy)/self._zoom

    # ══════════════════════════════════════════════════════════════════════════
    # BUILD UI
    # ══════════════════════════════════════════════════════════════════════════
    def _build_ui(self):
        self.columnconfigure(0, weight=1)
        self.columnconfigure(1, weight=0)
        self.rowconfigure(1, weight=1)

        # ── Barra superior ─────────────────────────────────────────────────────
        topbar = tk.Frame(self, bg=PANEL2, height=34)
        topbar.grid(row=0, column=0, columnspan=2, sticky="ew")
        topbar.pack_propagate(False)

        tk.Label(topbar, text="  Graph Digitizer", fg=ACCENT, bg=PANEL2,
                 font=("Courier New", 10, "bold")).pack(side="left", padx=(6, 4))
        self._mkbtn(topbar, "💾 Guardar proyecto", self._save_project, ACCENT3).pack(side="left", padx=2, pady=3)
        self._mkbtn(topbar, "📂 Abrir proyecto",   self._load_project, ACCENT).pack(side="left", padx=2, pady=3)

        # Selector estilo Excel
        tk.Label(topbar, text=" | Excel:", fg=TDIM, bg=PANEL2, font=("Courier New",8)).pack(side="left", padx=(8,2))
        tk.Radiobutton(topbar, text="ES", variable=self._excel_locale, value="es",
                       bg=PANEL2, fg=ACCENT3, selectcolor=BG, activebackground=PANEL2,
                       font=("Courier New",8)).pack(side="left")
        tk.Radiobutton(topbar, text="EN", variable=self._excel_locale, value="en",
                       bg=PANEL2, fg=ACCENT3, selectcolor=BG, activebackground=PANEL2,
                       font=("Courier New",8)).pack(side="left")

        self._mkbtn(topbar, "ℹ  Acerca de", self._show_about, TDIM).pack(side="right", padx=8, pady=3)

        # ── Canvas area ────────────────────────────────────────────────────────
        cf = tk.Frame(self, bg=BG)
        cf.grid(row=1, column=0, sticky="nsew", padx=(12,4), pady=8)
        cf.rowconfigure(0, weight=1); cf.columnconfigure(0, weight=1)

        self._canvas = tk.Canvas(cf, bg="#111318", highlightthickness=1,
                                  highlightbackground=BORDER, cursor="crosshair")
        self._canvas.grid(row=0, column=0, sticky="nsew")

        self._drop_lbl = tk.Label(self._canvas,
            text="Arrastra una imagen aquí\no pega con  Ctrl+V",
            fg=TDIM, bg="#111318", font=("Courier New", 14), justify="center")
        self._drop_lbl.place(relx=0.5, rely=0.5, anchor="center")

        self._hud = tk.Label(self._canvas, text="", fg=ACCENT, bg="#0d1020",
                              font=("Courier New", 11, "bold"), padx=10, pady=5)

        # Toolbar modos
        tb = tk.Frame(cf, bg=BG)
        tb.grid(row=1, column=0, sticky="ew", pady=(4, 0))

        self._mkbtn(tb, "📂 Abrir imagen",  self._open_file, ACCENT).pack(side="left", padx=(0,4))
        self._mkbtn(tb, "✦ Recalibrar",     self._recalibrate, ACCENT2).pack(side="left", padx=4)
        self._data_btn = self._mkbtn(tb, "✚ Capturar",     self._toggle_data_mode, PTCOLOR)
        self._data_btn.pack(side="left", padx=4)
        self._reg_btn  = self._mkbtn(tb, "⌬ Regresión",    self._toggle_reg_mode, REGCOLOR)
        self._reg_btn.pack(side="left", padx=4)
        self._int_btn  = self._mkbtn(tb, "〜 Interpolación", self._toggle_interp_mode, INTCOLOR)
        self._int_btn.pack(side="left", padx=4)
        self._mkbtn(tb, "👁 Visibilidad", self._show_visibility_menu, TDIM).pack(side="right", padx=4)
        self._mkbtn(tb, "📊 Excel", self._export_xlsx, ACCENT3).pack(side="right", padx=2)
        self._mkbtn(tb, "💾 CSV",   self._export_csv,  ACCENT3).pack(side="right", padx=2)

        # ── Panel lateral ──────────────────────────────────────────────────────
        self._panel_outer = tk.Frame(self, bg=PANEL, width=305)
        self._panel_outer.grid(row=1, column=1, sticky="nsew", padx=(4, 12), pady=8)
        self._panel_outer.pack_propagate(False)
        self._build_panel()

    # ── Panel lateral ──────────────────────────────────────────────────────────
    def _build_panel(self):
        p = self._panel_outer
        tk.Label(p, text="GRAPH DIGITIZER", fg=ACCENT, bg=PANEL,
                 font=("Courier New", 11, "bold")).pack(pady=(12, 1))
        tk.Label(p, text="Daniel Ignacio Auger Solis", fg=TDIM, bg=PANEL,
                 font=("Courier New", 7)).pack(pady=(0, 6))
        self._sep(p)

        # ── Pre-calibración: mostrar imagen cargada + botón iniciar ────────────
        self._precalib_frame = tk.Frame(p, bg=PANEL)
        self._precalib_frame.pack(fill="x")
        tk.Label(self._precalib_frame, text="IMAGEN CARGADA", fg=TEXT, bg=PANEL,
                 font=("Courier New", 9, "bold")).pack(anchor="w", padx=12, pady=(8, 4))
        self._mkbtn(self._precalib_frame, "✦ Iniciar calibración",
                    self._begin_calibration, ACCENT3).pack(fill="x", padx=12, pady=(0, 8))
        self._sep(self._precalib_frame)

        # ── Calibración (ocultable) ────────────────────────────────────────────
        self._calib_frame = tk.Frame(p, bg=PANEL)
        tk.Label(self._calib_frame, text="CALIBRACIÓN", fg=TEXT, bg=PANEL,
                 font=("Courier New", 9, "bold")).pack(anchor="w", padx=12, pady=(8, 2))
        self._step_lbl = tk.Label(self._calib_frame, text="Carga una imagen",
                                   fg=TDIM, bg=PANEL, font=("Courier New", 8),
                                   wraplength=272, justify="left")
        self._step_lbl.pack(anchor="w", padx=12, pady=(0, 6))
        for cp in self._cps:
            r = tk.Frame(self._calib_frame, bg=PANEL); r.pack(fill="x", padx=12, pady=2)
            btn = tk.Button(r, text=cp.label, width=3, bg=PANEL2, fg=cp.color,
                            activebackground=SEL, font=("Courier New", 9, "bold"),
                            relief="flat", bd=0, padx=4, pady=2, cursor="hand2",
                            highlightthickness=1, highlightbackground=cp.color,
                            command=lambda c=cp: self._start_move_calib(c))
            btn.pack(side="left"); cp._btn_widget = btn
            tk.Label(r, text=" val:", fg=TDIM, bg=PANEL, font=("Courier New", 8)).pack(side="left")
            tk.Entry(r, textvariable=cp.value, width=8, bg=BG, fg=TEXT,
                     insertbackground=ACCENT, font=("Courier New", 9), relief="flat",
                     highlightthickness=1, highlightbackground=BORDER,
                     highlightcolor=ACCENT).pack(side="left", padx=(2, 4))
            sl = tk.Label(r, text="○", fg=TDIM, bg=PANEL, font=("Courier New", 10))
            sl.pack(side="left"); cp._status_label = sl
        self._sep(self._calib_frame)

        self._scale_frame = tk.Frame(p, bg=PANEL)
        tk.Label(self._scale_frame, text="TIPO DE ESCALA", fg=TEXT, bg=PANEL,
                 font=("Courier New", 9, "bold")).pack(anchor="w", padx=12, pady=(8, 4))
        self._build_scale_row(self._scale_frame, "Eje X", self._x_log, self._x_base)
        self._build_scale_row(self._scale_frame, "Eje Y", self._y_log, self._y_base)
        self._sep(self._scale_frame)

        self._confirm_frame = tk.Frame(p, bg=PANEL)
        self._mkbtn(self._confirm_frame, "✓  Confirmar calibración",
                    self._confirm_calibration, ACCENT3).pack(fill="x", padx=12, pady=(6, 4))
        self._calib_status = tk.Label(self._confirm_frame, text="Sin calibración",
                                       fg=TDIM, bg=PANEL, font=("Courier New", 8))
        self._calib_status.pack(anchor="w", padx=12, pady=(0, 4))
        self._sep(self._confirm_frame)

        # ── Paneles de modo ────────────────────────────────────────────────────
        self._data_panel   = self._build_data_panel(p)
        self._reg_panel    = self._build_reg_panel(p)
        self._interp_panel = self._build_interp_panel(p)

        self._status_lbl = tk.Label(p, text="", fg=TDIM, bg=PANEL,
                                     font=("Courier New", 7), wraplength=285, justify="left")
        self._status_lbl.pack(anchor="w", padx=12, pady=(2, 6))

    def _build_scale_row(self, parent, label, log_var, base_var):
        outer = tk.Frame(parent, bg=PANEL); outer.pack(fill="x", padx=12, pady=2)
        tk.Label(outer, text=label, fg=TEXT, bg=PANEL, font=("Courier New", 8, "bold"),
                 width=6, anchor="w").pack(side="left")
        base_e = tk.Entry(outer, textvariable=base_var, width=4, bg=BG, fg=ACCENT,
                           insertbackground=ACCENT, font=("Courier New", 8), relief="flat",
                           highlightthickness=1, highlightbackground=BORDER)
        def upd(*_):
            base_e.pack(side="right", padx=(4,0)) if log_var.get() else base_e.pack_forget()
        tk.Radiobutton(outer, text="Lineal", variable=log_var, value=False,
                       bg=PANEL, fg=TEXT, selectcolor=BG, activebackground=PANEL,
                       font=("Courier New", 8), command=upd).pack(side="left")
        tk.Radiobutton(outer, text="Logarítmico", variable=log_var, value=True,
                       bg=PANEL, fg=TEXT, selectcolor=BG, activebackground=PANEL,
                       font=("Courier New", 8), command=upd).pack(side="left")
        upd()

    # ── Panel datos ────────────────────────────────────────────────────────────
    def _build_data_panel(self, parent):
        f = tk.Frame(parent, bg=PANEL)
        tk.Label(f, text="PUNTOS CAPTURADOS", fg=PTCOLOR, bg=PANEL,
                 font=("Courier New", 9, "bold")).pack(anchor="w", padx=12, pady=(8, 2))
        ar = tk.Frame(f, bg=PANEL); ar.pack(fill="x", padx=12, pady=(0, 4))
        self._mkbtn(ar, "+ Manual", self._add_data_manual, PTCOLOR).pack(side="left")
        tbl = tk.Frame(f, bg=PANEL); tbl.pack(fill="both", expand=True, padx=6, pady=(0,2))
        cols = ("#", "X", "Y", "Nota")
        self._tree = ttk.Treeview(tbl, columns=cols, show="headings", style="G.Treeview", height=7)
        for col, w in zip(cols, [28, 70, 70, 88]):
            self._tree.heading(col, text=col)
            self._tree.column(col, width=w, minwidth=w, anchor="w" if col=="Nota" else "center")
        vsb = ttk.Scrollbar(tbl, orient="vertical", command=self._tree.yview)
        self._tree.configure(yscrollcommand=vsb.set)
        self._tree.pack(side="left", fill="both", expand=True); vsb.pack(side="right", fill="y")
        self._tree.bind("<Double-1>", self._edit_data_cell)
        self._tree.bind("<Delete>",   self._delete_data_selected)
        btns = tk.Frame(f, bg=PANEL); btns.pack(fill="x", padx=12, pady=(0,4))
        self._mkbtn(btns, "🗑 Limpiar", self._clear_data, TDIM).pack(side="left")
        self._mkbtn(btns, "📋 Fórmula Excel",
                    lambda: self._show_piecewise_formula(self._data_points, "Datos capturados"), ACCENT).pack(side="right")
        self._sep(f)
        return f

    # ── Panel regresión ────────────────────────────────────────────────────────
    def _build_reg_panel(self, parent):
        f = tk.Frame(parent, bg=PANEL)
        tk.Label(f, text="REGRESIONES", fg=REGCOLOR, bg=PANEL,
                 font=("Courier New", 9, "bold")).pack(anchor="w", padx=12, pady=(8,2))
        top = tk.Frame(f, bg=PANEL); top.pack(fill="x", padx=12, pady=(0,4))
        self._mkbtn(top, "+ Nueva", self._new_regression, REGCOLOR).pack(side="left")
        self._mkbtn(top, "🗑 Eliminar", self._delete_active_reg, TDIM).pack(side="left", padx=4)
        # Listbox
        lbf = tk.Frame(f, bg=PANEL2, highlightthickness=1, highlightbackground=BORDER)
        lbf.pack(fill="x", padx=12, pady=(0,6))
        self._reg_listbox = tk.Listbox(lbf, bg=PANEL2, fg=TEXT, selectbackground=SEL,
                                        font=("Courier New",8), height=3, relief="flat", activestyle="none")
        self._reg_listbox.pack(fill="x", padx=2, pady=2)
        self._reg_listbox.bind("<<ListboxSelect>>", self._on_reg_select)
        # Detalle
        self._reg_detail = tk.Frame(f, bg=PANEL); self._reg_detail.pack(fill="both", expand=True)
        self._build_reg_detail(self._reg_detail)
        self._sep(f)
        return f

    def _build_reg_detail(self, parent):
        mr = tk.Frame(parent, bg=PANEL); mr.pack(fill="x", padx=12, pady=(4,2))
        tk.Label(mr, text="Modelo:", fg=TEXT, bg=PANEL, font=("Courier New",8)).pack(side="left")
        self._reg_combo = ttk.Combobox(mr, values=REG_MODELS, state="readonly",
                                        font=("Courier New",8), width=14)
        self._reg_combo.pack(side="left", padx=6)
        self._reg_combo.bind("<<ComboboxSelected>>", self._on_reg_model_change)
        ar = tk.Frame(parent, bg=PANEL); ar.pack(fill="x", padx=12, pady=(0,4))
        self._mkbtn(ar, "+ Manual", self._add_reg_manual, REGCOLOR).pack(side="left")
        tf = tk.Frame(parent, bg=PANEL); tf.pack(fill="both", expand=True, padx=6, pady=(0,2))
        rcols = ("#", "X", "Y")
        self._reg_tree = ttk.Treeview(tf, columns=rcols, show="headings", style="G.Treeview", height=5)
        for col, w in zip(rcols, [32,90,90]):
            self._reg_tree.heading(col, text=col)
            self._reg_tree.column(col, width=w, minwidth=w, anchor="center")
        rvsb = ttk.Scrollbar(tf, orient="vertical", command=self._reg_tree.yview)
        self._reg_tree.configure(yscrollcommand=rvsb.set)
        self._reg_tree.pack(side="left", fill="both", expand=True); rvsb.pack(side="right", fill="y")
        self._reg_tree.bind("<Double-1>", self._edit_reg_cell)
        self._reg_tree.bind("<Delete>",   self._delete_reg_selected)
        self._reg_result_lbl = tk.Label(parent, text="", fg=ACCENT3, bg=PANEL,
                                         font=("Courier New",8), wraplength=272, justify="left")
        self._reg_result_lbl.pack(anchor="w", padx=12, pady=(4,2))
        btns = tk.Frame(parent, bg=PANEL); btns.pack(fill="x", padx=12, pady=(2,4))
        self._mkbtn(btns, "🗑 Limpiar pts", self._clear_active_reg, TDIM).pack(side="left")
        self._mkbtn(btns, "📋 Fórmula Excel", self._show_reg_excel_formula, ACCENT).pack(side="right")

    # ── Panel interpolación ────────────────────────────────────────────────────
    def _build_interp_panel(self, parent):
        f = tk.Frame(parent, bg=PANEL)
        tk.Label(f, text="INTERPOLACIONES", fg=INTCOLOR, bg=PANEL,
                 font=("Courier New",9,"bold")).pack(anchor="w", padx=12, pady=(8,2))
        top = tk.Frame(f, bg=PANEL); top.pack(fill="x", padx=12, pady=(0,4))
        self._mkbtn(top, "+ Nueva", self._new_interpolation, INTCOLOR).pack(side="left")
        self._mkbtn(top, "🗑 Eliminar", self._delete_active_interp, TDIM).pack(side="left", padx=4)
        # Listbox de interpolaciones
        ilbf = tk.Frame(f, bg=PANEL2, highlightthickness=1, highlightbackground=BORDER)
        ilbf.pack(fill="x", padx=12, pady=(0,6))
        self._interp_listbox = tk.Listbox(ilbf, bg=PANEL2, fg=TEXT, selectbackground=SEL,
                                           font=("Courier New",8), height=3, relief="flat", activestyle="none")
        self._interp_listbox.pack(fill="x", padx=2, pady=2)
        self._interp_listbox.bind("<<ListboxSelect>>", self._on_interp_select)
        # Detalle
        self._interp_detail = tk.Frame(f, bg=PANEL); self._interp_detail.pack(fill="both", expand=True)
        self._build_interp_detail(self._interp_detail)
        self._sep(f)
        return f

    def _build_interp_detail(self, parent):
        tk.Label(parent, text="Arrastra en la imagen para trazar",
                 fg=TDIM, bg=PANEL, font=("Courier New",7)).pack(anchor="w", padx=12)
        ctrl = tk.Frame(parent, bg=PANEL); ctrl.pack(fill="x", padx=12, pady=(4,4))
        tk.Label(ctrl, text="N° puntos:", fg=TEXT, bg=PANEL, font=("Courier New",8)).pack(side="left")
        self._interp_npts_spin = tk.Spinbox(ctrl, from_=2, to=5000, width=6, bg=BG, fg=TEXT,
                                             insertbackground=ACCENT, font=("Courier New",8),
                                             buttonbackground=PANEL2, relief="flat",
                                             command=self._on_npts_change)
        self._interp_npts_spin.pack(side="left", padx=6)
        self._interp_npts_spin.bind("<Return>", lambda _: self._on_npts_change())
        self._interp_npts_spin.bind("<FocusOut>", lambda _: self._on_npts_change())
        self._mkbtn(ctrl, "↺ Generar", self._generate_active_interp, INTCOLOR).pack(side="left")
        ar = tk.Frame(parent, bg=PANEL); ar.pack(fill="x", padx=12, pady=(0,4))
        self._mkbtn(ar, "+ Manual", self._add_interp_manual, INTCOLOR).pack(side="left")
        self._mkbtn(ar, "🗑 Borrar trazo", self._clear_active_interp_stroke, TDIM).pack(side="left", padx=4)
        tf = tk.Frame(parent, bg=PANEL); tf.pack(fill="both", expand=True, padx=6, pady=(0,2))
        icols = ("#", "X", "Y")
        self._interp_tree = ttk.Treeview(tf, columns=icols, show="headings", style="G.Treeview", height=6)
        for col, w in zip(icols, [32,100,100]):
            self._interp_tree.heading(col, text=col)
            self._interp_tree.column(col, width=w, minwidth=w, anchor="center")
        ivsb = ttk.Scrollbar(tf, orient="vertical", command=self._interp_tree.yview)
        self._interp_tree.configure(yscrollcommand=ivsb.set)
        self._interp_tree.pack(side="left", fill="both", expand=True); ivsb.pack(side="right", fill="y")
        self._interp_tree.bind("<Double-1>", self._edit_interp_cell)
        self._interp_tree.bind("<Delete>",   self._delete_interp_selected)
        btns = tk.Frame(parent, bg=PANEL); btns.pack(fill="x", padx=12, pady=(2,4))
        self._mkbtn(btns, "🗑 Limpiar todo", self._clear_active_interp, TDIM).pack(side="left")
        self._mkbtn(btns, "📋 Fórmula Excel",
                    lambda: self._show_piecewise_formula(
                        self._active_interp.points if self._active_interp else [],
                        self._active_interp.name if self._active_interp else "Interpolación"),
                    ACCENT).pack(side="right")

    def _sep(self, parent):
        ttk.Separator(parent, orient="horizontal").pack(fill="x", padx=8, pady=3)

    def _mkbtn(self, parent, text, cmd, color=ACCENT):
        return tk.Button(parent, text=text, command=cmd, bg=PANEL2, fg=color,
                         activebackground=SEL, activeforeground=color,
                         font=("Courier New",9,"bold"), relief="flat", bd=0,
                         padx=7, pady=4, cursor="hand2",
                         highlightthickness=1, highlightbackground=color)

    # ══════════════════════════════════════════════════════════════════════════
    # EVENTOS
    # ══════════════════════════════════════════════════════════════════════════
    def _bind_events(self):
        self._canvas.bind("<Button-1>",       self._on_click)
        self._canvas.bind("<B1-Motion>",       self._on_drag)
        self._canvas.bind("<ButtonRelease-1>", self._on_release)
        self._canvas.bind("<Motion>",          self._on_motion)
        self._canvas.bind("<Configure>",       self._on_resize)
        self._canvas.bind("<MouseWheel>",      self._on_wheel)
        self._canvas.bind("<Button-4>",        self._on_wheel)
        self._canvas.bind("<Button-5>",        self._on_wheel)
        self._canvas.bind("<Button-2>",        self._on_pan_start)
        self._canvas.bind("<B2-Motion>",       self._on_pan_move)
        self._canvas.bind("<ButtonRelease-2>", self._on_pan_end)
        self.bind("<Control-v>", self._on_paste)
        self.bind("<Control-V>", self._on_paste)
        self.bind("<Escape>",    self._on_escape)
        style = ttk.Style(); style.theme_use("clam")
        style.configure("G.Treeview", background=PANEL2, foreground=TEXT,
                         fieldbackground=PANEL2, rowheight=22, font=("Courier New",8))
        style.configure("G.Treeview.Heading", background=BORDER, foreground=ACCENT,
                         font=("Courier New",8,"bold"), relief="flat")
        style.map("G.Treeview", background=[("selected",SEL)], foreground=[("selected",ACCENT)])

    def _on_paste(self, _=None):
        try:
            img = ImageGrab.grabclipboard()
            if isinstance(img, Image.Image): self._load_image(img)
            else: self._set_status("No hay imagen en el portapapeles")
        except Exception as e: self._set_status(f"Error: {e}")

    def _open_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Imágenes","*.png *.jpg *.jpeg *.bmp *.gif *.tiff *.webp"),("Todos","*.*")])
        if path: self._load_image(Image.open(path))

    def _on_resize(self, _=None):
        if self._orig: self._fit_image(); self._redraw()

    def _on_escape(self, _=None):
        if self._moving_calib:
            self._moving_calib = None; self._canvas.config(cursor="crosshair")
            self._update_step_label()
        elif self._mode: self._set_mode(None)

    def _on_wheel(self, event):
        if not self._orig: return
        delta = 1 if (event.num==4 or (event.num not in (4,5) and event.delta>0)) else -1
        f = 1.15 if delta > 0 else 1/1.15
        self._ox = event.x - (event.x - self._ox) * f
        self._oy = event.y - (event.y - self._oy) * f
        self._zoom *= f
        iw, ih = self._orig.size
        minz = min(self._canvas.winfo_width()/iw, self._canvas.winfo_height()/ih) * 0.1
        self._zoom = max(minz, min(40.0, self._zoom)); self._redraw()

    def _on_pan_start(self, event):
        self._pan_last = (event.x, event.y); self._canvas.config(cursor="fleur")
    def _on_pan_move(self, event):
        if not self._orig: return
        dx = event.x - self._pan_last[0]; dy = event.y - self._pan_last[1]
        self._ox += dx; self._oy += dy; self._pan_last = (event.x, event.y); self._redraw()
    def _on_pan_end(self, _):
        self._canvas.config(cursor="plus" if self._mode else "crosshair")

    def _on_click(self, event):
        if not self._orig: return
        ix, iy = self._c2i(event.x, event.y)

        if self._moving_calib:
            cp = self._moving_calib; cp.ix, cp.iy = ix, iy
            cp._status_label.config(text="●", fg=cp.color)
            self._moving_calib = None; self._canvas.config(cursor="crosshair")
            self._redraw(); self._update_step_label(); return

        if self._calib_started and self._calib_step < 4:
            cp = self._cps[self._calib_step]; cp.ix, cp.iy = ix, iy
            cp._status_label.config(text="●", fg=cp.color)
            self._calib_step += 1; self._redraw(); self._update_step_label(); return

        if self._mode == "interp" and self._active_interp:
            self._drawing = True
            self._active_interp.raw_ix = [ix]; self._active_interp.raw_iy = [iy]
            return

        if self._mode == "data" and self._calibrated:
            try: vx, vy = self._img_to_val(ix, iy)
            except: return
            dp = DataPoint(vx, vy, ix, iy); self._data_points.append(dp)
            self._redraw(); self._add_data_row(dp); return

        if self._mode == "reg" and self._calibrated and self._active_reg:
            try: vx, vy = self._img_to_val(ix, iy)
            except: return
            rp = RegPoint(vx, vy, ix, iy); self._active_reg.points.append(rp)
            self._redraw(); self._refresh_reg_tree(); self._update_regression(self._active_reg); return

    def _on_drag(self, event):
        if not self._drawing or self._mode != "interp" or not self._active_interp: return
        ix, iy = self._c2i(event.x, event.y)
        self._active_interp.raw_ix.append(ix); self._active_interp.raw_iy.append(iy)
        if len(self._active_interp.raw_ix) >= 2:
            x1, y1 = self._i2c(self._active_interp.raw_ix[-2], self._active_interp.raw_iy[-2])
            x2, y2 = self._i2c(ix, iy)
            self._canvas.create_line(x1,y1,x2,y2, fill=self._active_interp.color,
                                      width=2, stipple="gray50", tags="interp_stroke")

    def _on_release(self, event):
        if self._drawing:
            self._drawing = False
            self._redraw()
            self._generate_active_interp()

    def _on_motion(self, event):
        if not self._calibrated: self._hud.place_forget(); return
        ix, iy = self._c2i(event.x, event.y)
        try: vx, vy = self._img_to_val(ix, iy)
        except: self._hud.place_forget(); return
        self._hud.config(text=f"  X: {self._fmt(vx)}    Y: {self._fmt(vy)}  ")
        self._hud.place(x=10, y=self._canvas.winfo_height()-38); self._hud.lift()

    # ══════════════════════════════════════════════════════════════════════════
    # IMAGEN
    # ══════════════════════════════════════════════════════════════════════════
    def _load_image(self, img: Image.Image):
        self._orig = img.convert("RGB"); self._drop_lbl.place_forget()
        self._reset_all(); self._fit_image(); self._redraw()
        # Mostrar frame pre-calibración (sin empezar aún)
        self._calib_started = False
        self._show_calib_ui(False)
        self._precalib_frame.pack(fill="x")
        self._set_mode(None)

    def _fit_image(self):
        if not self._orig: return
        cw = max(self._canvas.winfo_width(),1); ch = max(self._canvas.winfo_height(),1)
        iw, ih = self._orig.size
        self._zoom = min(cw/iw, ch/ih, 1.0)
        self._ox = (cw - iw*self._zoom)/2; self._oy = (ch - ih*self._zoom)/2

    def _redraw(self):
        if not self._orig: return
        self._canvas.delete("all")
        iw, ih = self._orig.size
        nw = max(1, int(iw*self._zoom)); nh = max(1, int(ih*self._zoom))

        # Dibujar trazos de interpolación sobre la imagen
        base = self._orig.resize((nw, nh), Image.LANCZOS)
        if self._show_interp_curves.get():
            for interp in self._interpolations:
                if interp.visible_curve and len(interp.raw_ix) >= 2:
                    overlay = Image.new("RGBA", base.size, (0,0,0,0))
                    draw = ImageDraw.Draw(overlay)
                    pts2 = [(ix*self._zoom, iy*self._zoom)
                            for ix, iy in zip(interp.raw_ix, interp.raw_iy)]
                    r, g, b = tuple(int(interp.color[i:i+2], 16) for i in (1,3,5))
                    draw.line(pts2, fill=(r,g,b,110), width=max(2, int(3*self._zoom)))
                    base = Image.alpha_composite(base.convert("RGBA"), overlay).convert("RGB")

        self._photo = ImageTk.PhotoImage(base)
        self._canvas.create_image(int(self._ox), int(self._oy), anchor="nw", image=self._photo)

        if self._show_calib_markers.get():
            for cp in self._cps:
                if cp.ix is not None:
                    cx, cy = self._i2c(cp.ix, cp.iy); self._draw_calib_at(cp, cx, cy)

        if self._show_data_markers.get():
            for dp in self._data_points:
                cx, cy = self._i2c(dp.ix, dp.iy); self._draw_dot(dp.idx, cx, cy, PTCOLOR)

        if self._show_reg_curves.get():
            for reg in self._regressions:
                if not reg.visible: continue
                for rp in reg.points:
                    cx, cy = self._i2c(rp.ix, rp.iy); self._draw_dot("·", cx, cy, reg.color)
                self._draw_reg_curve(reg)

        if self._show_interp_pts.get():
            for interp in self._interpolations:
                if not interp.visible_points: continue
                for i, ip in enumerate(interp.points):
                    cx, cy = self._i2c(ip.ix, ip.iy); self._draw_dot(i+1, cx, cy, interp.color)

        self._hud.lift()

    def _draw_calib_at(self, cp, cx, cy):
        r = 7
        self._canvas.create_oval(cx-r,cy-r,cx+r,cy+r, outline=cp.color, width=2)
        self._canvas.create_line(cx-14,cy,cx+14,cy, fill=cp.color, width=1)
        self._canvas.create_line(cx,cy-14,cx,cy+14, fill=cp.color, width=1)
        self._canvas.create_text(cx+10,cy-12, text=cp.label, fill=cp.color,
                                  font=("Courier New",8,"bold"))

    def _draw_dot(self, label, cx, cy, color):
        r = 5
        self._canvas.create_oval(cx-r,cy-r,cx+r,cy+r, outline=color, fill="#0a0015", width=2)
        self._canvas.create_text(cx+8,cy-8, text=str(label), fill=color, font=("Courier New",7))

    def _draw_reg_curve(self, reg: Regression):
        if len(reg.points) < 2 or not reg.result: return
        model = reg.result.get("model"); coeffs = reg.result.get("coeffs")
        if coeffs is None: return
        xs = [rp.vx for rp in reg.points]
        x_min, x_max = min(xs), max(xs)
        if x_min >= x_max: return
        xs_c = np.linspace(x_min, x_max, 300)
        try: ys_c = _eval_model(model, coeffs, xs_c)
        except: return
        pts = []
        for vx, vy in zip(xs_c, ys_c):
            try: ix, iy = self._val_to_img(vx, vy); cx, cy = self._i2c(ix, iy); pts.append((cx,cy))
            except: pass
        if len(pts) >= 2:
            self._canvas.create_line([c for p in pts for c in p],
                                      fill=reg.color, width=2, smooth=True)

    # ══════════════════════════════════════════════════════════════════════════
    # CALIBRACIÓN
    # ══════════════════════════════════════════════════════════════════════════
    def _begin_calibration(self):
        """El usuario presiona 'Iniciar calibración' en el panel."""
        self._calib_started = True
        self._calib_step = 0
        for cp in self._cps:
            cp.ix = cp.iy = None
            if cp._status_label: cp._status_label.config(text="○", fg=TDIM)
        self._calib_status.config(text="Sin calibración", fg=TDIM)
        self._precalib_frame.pack_forget()
        self._show_calib_ui(True)
        self._update_step_label()
        self._redraw()

    def _start_calibration(self):
        """Llama desde load/recalibrate: muestra el frame pre-calibración."""
        self._calibrated = False; self._moving_calib = None; self._calib_step = 0
        self._calib_started = False
        for cp in self._cps:
            cp.ix = cp.iy = None
            if cp._status_label: cp._status_label.config(text="○", fg=TDIM)
        if hasattr(self,"_calib_status"): self._calib_status.config(text="Sin calibración", fg=TDIM)
        self._set_mode(None); self._show_calib_ui(False)
        self._precalib_frame.pack(fill="x")
        self._update_step_label()

    def _recalibrate(self):
        if not self._orig: return
        self._reset_all(); self._fit_image(); self._redraw(); self._start_calibration()

    def _reset_all(self):
        DataPoint._counter = 0; Regression._id = 0; Interpolation._id = 0
        self._data_points.clear(); self._regressions.clear(); self._interpolations.clear()
        self._active_reg = None; self._active_interp = None
        if hasattr(self,"_tree"): self._tree.delete(*self._tree.get_children())
        if hasattr(self,"_reg_tree"): self._reg_tree.delete(*self._reg_tree.get_children())
        if hasattr(self,"_interp_tree"): self._interp_tree.delete(*self._interp_tree.get_children())
        if hasattr(self,"_reg_listbox"): self._reg_listbox.delete(0,"end")
        if hasattr(self,"_interp_listbox"): self._interp_listbox.delete(0,"end")
        if hasattr(self,"_reg_result_lbl"): self._reg_result_lbl.config(text="")
        for cp in self._cps:
            cp.ix = cp.iy = None
            if cp._status_label: cp._status_label.config(text="○", fg=TDIM)
        self._calibrated = False; self._calib_step = 0; self._calib_started = False

    def _show_calib_ui(self, visible):
        if visible:
            self._calib_frame.pack(fill="x"); self._scale_frame.pack(fill="x")
            self._confirm_frame.pack(fill="x")
        else:
            self._calib_frame.pack_forget(); self._scale_frame.pack_forget()
            self._confirm_frame.pack_forget()

    def _start_move_calib(self, cp):
        self._moving_calib = cp; self._canvas.config(cursor="tcross")
        self._step_lbl.config(text=f"Clic para reubicar {cp.label}\n→ Esc cancela", fg=cp.color)

    def _update_step_label(self):
        if self._moving_calib: return
        msgs = ["Clic en X1 — punto conocido eje X","Clic en X2 — otro punto eje X",
                "Clic en Y1 — punto conocido eje Y","Clic en Y2 — otro punto eje Y"]
        if self._calib_step < 4:
            cp = self._cps[self._calib_step]
            self._step_lbl.config(text=f"[{self._calib_step+1}/4] {msgs[self._calib_step]}\n"
                                        "Botón del punto → reubicarlo.", fg=cp.color)
        else:
            self._step_lbl.config(text="Ingresa valores y confirma.", fg=ACCENT3)

    def _confirm_calibration(self):
        errors = []
        for cp in self._cps:
            if cp.ix is None: errors.append(f"Falta marcar {cp.label}")
            v = cp.value.get().strip()
            if not v: errors.append(f"Falta valor para {cp.label}")
            else:
                try:
                    val = float(v)
                    ax = "x" if cp.label in ("X1","X2") else "y"
                    lv = self._x_log if ax=="x" else self._y_log
                    if lv.get() and val <= 0:
                        errors.append(f"{cp.label}: valor {val} inválido para escala logarítmica (debe ser > 0)")
                except ValueError: errors.append(f"Valor inválido en {cp.label}: '{v}'")
        if errors: messagebox.showerror("Error de calibración", "\n".join(errors)); return
        self._calibrated = True
        self._calib_status.config(text="✓ Calibración activa", fg=ACCENT3)
        self._show_calib_ui(False); self._set_mode("data")

    # ══════════════════════════════════════════════════════════════════════════
    # MODOS
    # ══════════════════════════════════════════════════════════════════════════
    def _set_mode(self, mode):
        self._mode = mode
        self._data_btn.config(fg=BG if mode=="data" else PTCOLOR,
                               bg=PTCOLOR if mode=="data" else PANEL2,
                               highlightbackground=PTCOLOR)
        self._reg_btn.config(fg=BG if mode=="reg" else REGCOLOR,
                              bg=REGCOLOR if mode=="reg" else PANEL2,
                              highlightbackground=REGCOLOR)
        self._int_btn.config(fg=BG if mode=="interp" else INTCOLOR,
                              bg=INTCOLOR if mode=="interp" else PANEL2,
                              highlightbackground=INTCOLOR)
        self._canvas.config(cursor="plus" if mode else "crosshair")
        self._data_panel.pack_forget(); self._reg_panel.pack_forget()
        self._interp_panel.pack_forget()
        if mode == "data": self._data_panel.pack(fill="both", expand=True)
        elif mode == "reg": self._reg_panel.pack(fill="both", expand=True)
        elif mode == "interp": self._interp_panel.pack(fill="both", expand=True)
        elif self._calibrated: self._data_panel.pack(fill="both", expand=True)

    def _toggle_data_mode(self):
        if not self._calibrated: messagebox.showinfo("Calibración requerida","Calibra primero."); return
        self._show_calib_ui(False); self._precalib_frame.pack_forget()
        self._set_mode(None if self._mode=="data" else "data")

    def _toggle_reg_mode(self):
        if not self._calibrated: messagebox.showinfo("Calibración requerida","Calibra primero."); return
        self._show_calib_ui(False); self._precalib_frame.pack_forget()
        if self._mode != "reg":
            if not self._regressions: self._new_regression()
            self._set_mode("reg")
        else: self._set_mode(None)

    def _toggle_interp_mode(self):
        if not self._calibrated: messagebox.showinfo("Calibración requerida","Calibra primero."); return
        self._show_calib_ui(False); self._precalib_frame.pack_forget()
        if self._mode != "interp":
            if not self._interpolations: self._new_interpolation()
            self._set_mode("interp")
        else: self._set_mode(None)

    # ══════════════════════════════════════════════════════════════════════════
    # VISIBILIDAD
    # ══════════════════════════════════════════════════════════════════════════
    def _show_visibility_menu(self):
        w = tk.Toplevel(self); w.title("Visibilidad"); w.configure(bg=PANEL); w.resizable(False,False)
        def row(text, var, cmd=None):
            f = tk.Frame(w, bg=PANEL); f.pack(fill="x", padx=16, pady=3)
            tk.Checkbutton(f, text=text, variable=var, bg=PANEL, fg=TEXT, selectcolor=BG,
                           activebackground=PANEL, font=("Courier New",9),
                           command=cmd or self._redraw).pack(side="left")
        row("Marcadores de calibración", self._show_calib_markers)
        row("Puntos capturados",         self._show_data_markers)
        row("Curvas de regresión",        self._show_reg_curves)
        row("Trazos de interpolación",    self._show_interp_curves)
        row("Puntos de interpolación",    self._show_interp_pts)
        if self._regressions:
            self._sep(w)
            tk.Label(w,text="Regresiones:",fg=TDIM,bg=PANEL,font=("Courier New",8)).pack(anchor="w",padx=16)
            for reg in self._regressions:
                vr = tk.BooleanVar(value=reg.visible)
                def tog(r=reg,v=vr): r.visible=v.get(); self._redraw()
                f = tk.Frame(w,bg=PANEL); f.pack(fill="x",padx=24,pady=2)
                tk.Checkbutton(f,text=reg.name,variable=vr,bg=PANEL,fg=reg.color,
                               selectcolor=BG,activebackground=PANEL,font=("Courier New",9),
                               command=tog).pack(side="left")
        if self._interpolations:
            self._sep(w)
            tk.Label(w,text="Interpolaciones:",fg=TDIM,bg=PANEL,font=("Courier New",8)).pack(anchor="w",padx=16)
            for interp in self._interpolations:
                vr = tk.BooleanVar(value=interp.visible_curve)
                def togc(it=interp,v=vr): it.visible_curve=v.get(); self._redraw()
                f = tk.Frame(w,bg=PANEL); f.pack(fill="x",padx=24,pady=2)
                tk.Checkbutton(f,text=interp.name,variable=vr,bg=PANEL,fg=interp.color,
                               selectcolor=BG,activebackground=PANEL,font=("Courier New",9),
                               command=togc).pack(side="left")
        self._mkbtn(w,"Cerrar",w.destroy,TDIM).pack(pady=8)

    # ══════════════════════════════════════════════════════════════════════════
    # DATOS
    # ══════════════════════════════════════════════════════════════════════════
    def _add_data_row(self, dp):
        self._tree.insert("","end",iid=str(dp.idx),
                           values=(dp.idx, self._fmt(dp.vx), self._fmt(dp.vy), dp.note))
        self._tree.see(str(dp.idx))

    def _add_data_manual(self):
        if not self._calibrated: return
        dlg = self._xy_dialog("Agregar punto de datos")
        if dlg is None: return
        vx, vy = dlg
        try: ix, iy = self._val_to_img(vx, vy)
        except Exception as e: messagebox.showerror("Error", str(e)); return
        dp = DataPoint(vx, vy, ix, iy); self._data_points.append(dp)
        self._redraw(); self._add_data_row(dp)

    def _edit_data_cell(self, event):
        item = self._tree.identify_row(event.y)
        if not item: return
        col = self._tree.identify_column(event.x); ci = int(col[1])-1
        if ci == 0: return
        bbox = self._tree.bbox(item, col)
        if not bbox: return
        x,y,w,h = bbox
        var = tk.StringVar(value=self._tree.set(item, self._tree["columns"][ci]))
        e = tk.Entry(self._tree, textvariable=var, bg=SEL, fg=TEXT, insertbackground=ACCENT,
                     font=("Courier New",8), relief="flat", highlightthickness=1, highlightbackground=ACCENT)
        e.place(x=x,y=y,width=w,height=h); e.focus_set(); e.select_range(0,"end")
        def save(_=None):
            nv = var.get(); self._tree.set(item, self._tree["columns"][ci], nv)
            idx = int(item)
            for dp in self._data_points:
                if dp.idx == idx:
                    if ci==1:
                        try: dp.vx=float(nv); ix2,iy2=self._val_to_img(dp.vx,dp.vy); dp.ix=ix2; dp.iy=iy2
                        except: pass
                    elif ci==2:
                        try: dp.vy=float(nv); ix2,iy2=self._val_to_img(dp.vx,dp.vy); dp.ix=ix2; dp.iy=iy2
                        except: pass
                    elif ci==3: dp.note=nv
                    break
            self._redraw()
            try: e.destroy()
            except: pass
        e.bind("<Return>",save); e.bind("<Escape>",lambda _:e.destroy()); e.bind("<FocusOut>",save)

    def _delete_data_selected(self, _=None):
        for iid in list(self._tree.selection()):
            self._tree.delete(iid)
            self._data_points = [d for d in self._data_points if d.idx != int(iid)]
        self._redraw()

    def _clear_data(self):
        if not self._data_points: return
        if messagebox.askyesno("Confirmar","¿Borrar todos los puntos capturados?"):
            self._data_points.clear(); DataPoint._counter=0
            self._tree.delete(*self._tree.get_children()); self._redraw()

    # ══════════════════════════════════════════════════════════════════════════
    # REGRESIONES
    # ══════════════════════════════════════════════════════════════════════════
    REG_PALETTE = ["#f97316","#e879f9","#34d399","#fb7185","#60a5fa","#fbbf24"]

    def _new_regression(self):
        name = simpledialog.askstring("Nueva regresión","Nombre:",
                                       initialvalue=f"Reg {Regression._id+1}",parent=self)
        if name is None: return
        reg = Regression(name)
        reg.color = self.REG_PALETTE[(len(self._regressions))%len(self.REG_PALETTE)]
        self._regressions.append(reg)
        self._reg_listbox.insert("end",reg.name)
        self._reg_listbox.selection_clear(0,"end"); self._reg_listbox.selection_set("end")
        self._on_reg_select(None)

    def _on_reg_select(self, _):
        sel = self._reg_listbox.curselection()
        if not sel: return
        self._active_reg = self._regressions[sel[0]]
        self._reg_combo.set(self._active_reg.model.get())
        self._refresh_reg_tree()
        if self._active_reg.result: self._show_reg_result(self._active_reg)
        else: self._reg_result_lbl.config(text="")

    def _on_reg_model_change(self, _):
        if not self._active_reg: return
        self._active_reg.model.set(self._reg_combo.get())
        self._update_regression(self._active_reg)

    def _delete_active_reg(self):
        if not self._active_reg: return
        if not messagebox.askyesno("Confirmar",f"¿Eliminar '{self._active_reg.name}'?"): return
        idx = self._regressions.index(self._active_reg)
        self._regressions.remove(self._active_reg)
        self._reg_listbox.delete(idx)
        self._active_reg = None
        self._reg_tree.delete(*self._reg_tree.get_children())
        self._reg_result_lbl.config(text=""); self._redraw()

    def _refresh_reg_tree(self):
        self._reg_tree.delete(*self._reg_tree.get_children())
        if not self._active_reg: return
        for i, rp in enumerate(self._active_reg.points, 1):
            self._reg_tree.insert("","end",iid=str(i),values=(i,self._fmt(rp.vx),self._fmt(rp.vy)))

    def _add_reg_manual(self):
        if not self._calibrated or not self._active_reg: return
        dlg = self._xy_dialog(f"Agregar punto a '{self._active_reg.name}'")
        if dlg is None: return
        vx, vy = dlg
        try: ix, iy = self._val_to_img(vx, vy)
        except Exception as e: messagebox.showerror("Error",str(e)); return
        rp = RegPoint(vx,vy,ix,iy); self._active_reg.points.append(rp)
        self._refresh_reg_tree(); self._update_regression(self._active_reg); self._redraw()

    def _edit_reg_cell(self, event):
        if not self._active_reg: return
        item = self._reg_tree.identify_row(event.y)
        if not item: return
        col = self._reg_tree.identify_column(event.x); ci = int(col[1])-1
        if ci == 0: return
        bbox = self._reg_tree.bbox(item, col)
        if not bbox: return
        x,y,w,h = bbox; idx = int(item)-1
        if idx < 0 or idx >= len(self._active_reg.points): return
        rp = self._active_reg.points[idx]
        var = tk.StringVar(value=self._fmt(rp.vx if ci==1 else rp.vy))
        e = tk.Entry(self._reg_tree, textvariable=var, bg=SEL, fg=TEXT, insertbackground=ACCENT,
                     font=("Courier New",8), relief="flat", highlightthickness=1, highlightbackground=ACCENT)
        e.place(x=x,y=y,width=w,height=h); e.focus_set(); e.select_range(0,"end")
        def save(_=None):
            try:
                val = float(var.get())
                if ci==1: rp.vx=val
                else: rp.vy=val
                try: ix2,iy2=self._val_to_img(rp.vx,rp.vy); rp.ix=ix2; rp.iy=iy2
                except: pass
                self._refresh_reg_tree(); self._update_regression(self._active_reg); self._redraw()
            except: pass
            try: e.destroy()
            except: pass
        e.bind("<Return>",save); e.bind("<Escape>",lambda _:e.destroy()); e.bind("<FocusOut>",save)

    def _delete_reg_selected(self, _=None):
        if not self._active_reg: return
        sels = sorted([int(iid)-1 for iid in self._reg_tree.selection()], reverse=True)
        for i in sels:
            if 0 <= i < len(self._active_reg.points):
                self._active_reg.points.pop(i)
        self._refresh_reg_tree(); self._update_regression(self._active_reg); self._redraw()

    def _clear_active_reg(self):
        if not self._active_reg: return
        self._active_reg.points.clear(); self._active_reg.result={}
        self._refresh_reg_tree(); self._reg_result_lbl.config(text=""); self._redraw()

    def _update_regression(self, reg: Regression):
        if len(reg.points) < 2:
            reg.result={}
            if reg is self._active_reg: self._reg_result_lbl.config(text="Se necesitan ≥ 2 puntos.",fg=WARN)
            self._redraw(); return
        model = reg.model.get()
        xs = np.array([rp.vx for rp in reg.points])
        ys = np.array([rp.vy for rp in reg.points])
        result = _fit_model(model, xs, ys)
        if result is None:
            reg.result={}
            if reg is self._active_reg:
                self._reg_result_lbl.config(text=f"No se pudo ajustar '{model}'\n"
                    "(verifica valores para este tipo de regresión)",fg=ACCENT2)
            self._redraw(); return
        reg.result = result
        if reg is self._active_reg: self._show_reg_result(reg)
        self._redraw()

    def _show_reg_result(self, reg: Regression):
        r2 = reg.result.get("r2",0)
        color = ACCENT3 if r2>=0.9 else WARN if r2>=0.6 else ACCENT2
        self._reg_result_lbl.config(
            text=f"{reg.name} · {reg.result.get('model','')}\n"
                 f"{reg.result.get('eq','')}\nR² = {r2:.6f}", fg=color)

    # ══════════════════════════════════════════════════════════════════════════
    # INTERPOLACIONES
    # ══════════════════════════════════════════════════════════════════════════
    def _new_interpolation(self):
        name = simpledialog.askstring("Nueva interpolación","Nombre:",
                                       initialvalue=f"Interp {Interpolation._id+1}",parent=self)
        if name is None: return
        interp = Interpolation(name)
        self._interpolations.append(interp)
        self._interp_listbox.insert("end", interp.name)
        self._interp_listbox.selection_clear(0,"end"); self._interp_listbox.selection_set("end")
        self._on_interp_select(None)

    def _on_interp_select(self, _):
        sel = self._interp_listbox.curselection()
        if not sel: return
        self._active_interp = self._interpolations[sel[0]]
        # Actualizar spinbox con n_pts de esta interpolación
        self._interp_npts_spin.config(textvariable=self._active_interp.n_pts)
        self._rebuild_interp_tree()

    def _delete_active_interp(self):
        if not self._active_interp: return
        if not messagebox.askyesno("Confirmar",f"¿Eliminar '{self._active_interp.name}'?"): return
        idx = self._interpolations.index(self._active_interp)
        self._interpolations.remove(self._active_interp)
        self._interp_listbox.delete(idx)
        self._active_interp = None
        self._interp_tree.delete(*self._interp_tree.get_children())
        self._redraw()

    def _on_npts_change(self):
        """Llamado cuando cambia el spinbox de N° puntos."""
        if not self._active_interp: return
        try:
            n = int(self._interp_npts_spin.get())
            self._active_interp.n_pts.set(n)
        except: pass
        if self._active_interp.raw_ix:
            self._generate_active_interp()

    def _generate_active_interp(self):
        if not self._active_interp: return
        interp = self._active_interp
        raw_ix = interp.raw_ix; raw_iy = interp.raw_iy
        if len(raw_ix) < 2: return
        n = max(2, interp.n_pts.get())

        # Parametrizar por longitud de arco — MANTENER ORDEN DEL DIBUJO
        dists = [0.0]
        for i in range(1, len(raw_ix)):
            d = math.hypot(raw_ix[i]-raw_ix[i-1], raw_iy[i]-raw_iy[i-1])
            dists.append(dists[-1]+d)
        total = dists[-1]
        if total == 0: return

        t_arr = np.array(dists)/total
        t_new = np.linspace(0, 1, n)
        ix_new = np.interp(t_new, t_arr, raw_ix)
        iy_new = np.interp(t_new, t_arr, raw_iy)
        # NO ordenar por X — mantener orden del trazo

        interp.points.clear()
        for ix, iy in zip(ix_new, iy_new):
            try:
                vx, vy = self._img_to_val(float(ix), float(iy))
                interp.points.append(InterpPoint(vx, vy, float(ix), float(iy)))
            except: pass
        self._rebuild_interp_tree(); self._redraw()

    def _rebuild_interp_tree(self):
        self._interp_tree.delete(*self._interp_tree.get_children())
        if not self._active_interp: return
        for i, ip in enumerate(self._active_interp.points, 1):
            self._interp_tree.insert("","end",iid=str(i),values=(i,self._fmt(ip.vx),self._fmt(ip.vy)))

    def _add_interp_manual(self):
        if not self._calibrated or not self._active_interp: return
        dlg = self._xy_dialog("Agregar punto de interpolación")
        if dlg is None: return
        vx, vy = dlg
        try: ix, iy = self._val_to_img(vx, vy)
        except Exception as e: messagebox.showerror("Error",str(e)); return
        ip = InterpPoint(vx, vy, ix, iy)
        self._active_interp.points.append(ip)
        self._rebuild_interp_tree(); self._redraw()

    def _edit_interp_cell(self, event):
        if not self._active_interp: return
        item = self._interp_tree.identify_row(event.y)
        if not item: return
        col = self._interp_tree.identify_column(event.x); ci = int(col[1])-1
        if ci == 0: return
        bbox = self._interp_tree.bbox(item, col)
        if not bbox: return
        x,y,w,h = bbox; idx = int(item)-1
        if idx<0 or idx>=len(self._active_interp.points): return
        ip = self._active_interp.points[idx]
        var = tk.StringVar(value=self._fmt(ip.vx if ci==1 else ip.vy))
        e = tk.Entry(self._interp_tree, textvariable=var, bg=SEL, fg=TEXT, insertbackground=ACCENT,
                     font=("Courier New",8), relief="flat", highlightthickness=1, highlightbackground=ACCENT)
        e.place(x=x,y=y,width=w,height=h); e.focus_set(); e.select_range(0,"end")
        def save(_=None):
            try:
                val = float(var.get())
                if ci==1: ip.vx=val
                else: ip.vy=val
                try: ix2,iy2=self._val_to_img(ip.vx,ip.vy); ip.ix=ix2; ip.iy=iy2
                except: pass
                self._rebuild_interp_tree(); self._redraw()
            except: pass
            try: e.destroy()
            except: pass
        e.bind("<Return>",save); e.bind("<Escape>",lambda _:e.destroy()); e.bind("<FocusOut>",save)

    def _delete_interp_selected(self, _=None):
        if not self._active_interp: return
        sels = sorted([int(iid)-1 for iid in self._interp_tree.selection()], reverse=True)
        for i in sels:
            if 0<=i<len(self._active_interp.points): self._active_interp.points.pop(i)
        self._rebuild_interp_tree(); self._redraw()

    def _clear_active_interp_stroke(self):
        if not self._active_interp: return
        self._active_interp.raw_ix.clear(); self._active_interp.raw_iy.clear(); self._redraw()

    def _clear_active_interp(self):
        if not self._active_interp: return
        if not messagebox.askyesno("Confirmar","¿Borrar trazo y puntos de esta interpolación?"): return
        self._active_interp.raw_ix.clear(); self._active_interp.raw_iy.clear()
        self._active_interp.points.clear()
        self._rebuild_interp_tree(); self._redraw()

    # ══════════════════════════════════════════════════════════════════════════
    # FÓRMULAS EXCEL
    # ══════════════════════════════════════════════════════════════════════════
    def _excel_sep(self):
        return ";" if self._excel_locale.get()=="es" else ","

    def _excel_num(self, v):
        """Formatea número para Excel según locale."""
        s = f"{v:.8g}"
        if self._excel_locale.get() == "es":
            s = s.replace(".", ",")
        return s

    def _excel_fn(self, name):
        """Nombre de función según locale."""
        es = {"IF":"SI","LN":"LN","EXP":"EXP","AND":"Y","OR":"O"}
        if self._excel_locale.get()=="es" and name in es:
            return es[name]
        return name

    # ── Detección de segmentos monotónicos ────────────────────────────────────
    def _split_monotonic(self, points):
        """
        Divide la lista de puntos en segmentos donde X es estrictamente
        monótono (creciente o decreciente).  Cada segmento es una sublista
        de puntos que constituye una función Y=f(X) válida.
        Devuelve lista de sublistas; cada sublista tiene ≥ 2 puntos.
        """
        if len(points) < 2:
            return [list(points)]

        segments = []
        seg = [points[0], points[1]]
        # dirección inicial: +1 creciente, -1 decreciente, 0 plano
        dx0 = points[1].vx - points[0].vx
        direction = (1 if dx0 > 0 else -1 if dx0 < 0 else 0)

        for i in range(2, len(points)):
            dx = points[i].vx - points[i-1].vx
            new_dir = (1 if dx > 0 else -1 if dx < 0 else 0)

            # Si cambia de dirección (y no era plano) → corte
            if new_dir != 0 and direction != 0 and new_dir != direction:
                segments.append(seg)
                seg = [points[i-1], points[i]]   # compartir nodo frontera
                direction = new_dir
            else:
                if new_dir != 0:
                    direction = new_dir
                seg.append(points[i])

        segments.append(seg)
        # Filtrar segmentos triviales (todos con el mismo X)
        result = []
        for s in segments:
            xs = [p.vx for p in s]
            if max(xs) - min(xs) > 1e-12:
                result.append(s)
        return result if result else [list(points)]

    def _one_formula(self, pts, cell_ref):
        """Genera una sola fórmula SI() anidada para una lista de puntos monotónicos."""
        sep = self._excel_sep()
        si  = self._excel_fn("IF")
        # Ordenar por X para que los SI queden bien (el segmento ya es monótono)
        pts_sorted = sorted(pts, key=lambda p: p.vx)

        def seg(i):
            x1, y1 = pts_sorted[i].vx,   pts_sorted[i].vy
            x2, y2 = pts_sorted[i+1].vx, pts_sorted[i+1].vy
            if abs(x2 - x1) < 1e-12:
                return self._excel_num(y1)
            m = (y2 - y1) / (x2 - x1)
            b = y1 - m * x1
            bfmt = f"+{self._excel_num(b)}" if b >= 0 else self._excel_num(b)
            return f"{self._excel_num(m)}*{cell_ref}{bfmt}"

        n = len(pts_sorted)
        parts = [f"={si}({cell_ref}<={self._excel_num(pts_sorted[1].vx)}{sep}{seg(0)}"]
        for i in range(1, n - 1):
            parts.append(f"{sep}{si}({cell_ref}<={self._excel_num(pts_sorted[i+1].vx)}{sep}{seg(i)}")
        parts.append(f"{sep}{seg(n - 2)}")
        parts.append(")" * (n - 1))
        return parts[0] + "".join(parts[1:])

    def _excel_interp_formula(self, points, cell_ref):
        """
        Genera una o varias fórmulas Excel según si la curva es función o no.
        Devuelve una cadena de texto lista para mostrar.
        """
        if len(points) < 2:
            return "Se necesitan ≥ 2 puntos"

        segments = self._split_monotonic(list(points))

        if len(segments) == 1:
            # Curva es función — una sola fórmula
            return self._one_formula(segments[0], cell_ref)

        # Curva no es función — múltiples tramos
        lines = []
        lines.append(
            f"⚠  La curva no es función en X: se detectaron {len(segments)} tramo(s) con X único."
        )
        lines.append("")
        for k, seg in enumerate(segments, 1):
            xs = [p.vx for p in seg]
            x_min, x_max = min(xs), max(xs)
            lines.append(
                f"— Tramo {k}  (X: {self._fmt(x_min)} → {self._fmt(x_max)},  {len(seg)} puntos)"
            )
            lines.append(self._one_formula(seg, cell_ref))
            lines.append("")

        lines.append(
            "Copia la fórmula del tramo que necesites según el rango de X de tu caso."
        )
        return "\n".join(lines)

    def _excel_reg_formula(self, reg: Regression, cell_ref):
        if not reg.result: return "Sin resultado de regresión"
        model = reg.result["model"]; coeffs = reg.result["coeffs"]
        c = cell_ref; n = self._excel_num; sep = self._excel_sep()
        ln  = self._excel_fn("LN"); exp = self._excel_fn("EXP")
        if model == "Lineal":
            a,b = coeffs; bs = f"+{n(b)}" if b>=0 else n(b)
            return f"={n(a)}*{c}{bs}"
        elif model == "Cuadrática":
            a,b,cc = coeffs; bs = f"+{n(b)}" if b>=0 else n(b); cs = f"+{n(cc)}" if cc>=0 else n(cc)
            return f"={n(a)}*{c}^2{bs}*{c}{cs}"
        elif model == "Cúbica":
            a,b,cc,d = coeffs; bs = f"+{n(b)}" if b>=0 else n(b)
            cs = f"+{n(cc)}" if cc>=0 else n(cc); ds = f"+{n(d)}" if d>=0 else n(d)
            return f"={n(a)}*{c}^3{bs}*{c}^2{cs}*{c}{ds}"
        elif model == "Potencial":
            a,b = coeffs; return f"={n(a)}*{c}^{n(b)}"
        elif model == "Exponencial":
            a,b = coeffs; return f"={n(a)}*{exp}({n(b)}*{c})"
        elif model == "Logarítmica":
            a,b = coeffs; bs = f"+{n(b)}" if b>=0 else n(b)
            return f"={n(a)}*{ln}({c}){bs}"
        return "Modelo no soportado"

    def _show_piecewise_formula(self, points, title):
        if len(points) < 2: messagebox.showinfo("Sin puntos","Se necesitan ≥ 2 puntos."); return
        self._formula_dialog(f"Fórmula Excel — {title}",
                             lambda cr: self._excel_interp_formula(points, cr))

    def _show_reg_excel_formula(self):
        if not self._active_reg: messagebox.showinfo("Sin regresión","Selecciona una regresión."); return
        self._formula_dialog(f"Fórmula Excel — {self._active_reg.name}",
                             lambda cr: self._excel_reg_formula(self._active_reg, cr))

    def _formula_dialog(self, title, gen_fn):
        w = tk.Toplevel(self); w.title(title); w.configure(bg=PANEL); w.resizable(True,True)
        w.minsize(560, 340)

        top = tk.Frame(w, bg=PANEL); top.pack(fill="x", padx=16, pady=(14,4))
        tk.Label(top, text="Celda con el valor de X:", fg=TEXT, bg=PANEL,
                 font=("Courier New",9)).pack(side="left")
        cell_var = tk.StringVar(value="A2")
        cell_e = tk.Entry(top, textvariable=cell_var, width=8, bg=BG, fg=ACCENT,
                           insertbackground=ACCENT, font=("Courier New",10), relief="flat",
                           highlightthickness=1, highlightbackground=BORDER)
        cell_e.pack(side="left", padx=(8,0))
        cell_e.focus_set(); cell_e.select_range(0,"end")

        # Info label: indica si es 1 fórmula o múltiples
        info_lbl = tk.Label(w, text="", fg=WARN, bg=PANEL,
                             font=("Courier New",8), wraplength=520, justify="left")
        info_lbl.pack(anchor="w", padx=16, pady=(0,4))

        # Text area con scrollbar
        txt_frame = tk.Frame(w, bg=PANEL); txt_frame.pack(fill="both", expand=True, padx=16, pady=(0,4))
        result_txt = tk.Text(txt_frame, bg=BG, fg=ACCENT3, font=("Courier New",9),
                              relief="flat", wrap="word", height=12,
                              selectbackground=SEL, selectforeground=TEXT)
        vsb = ttk.Scrollbar(txt_frame, orient="vertical", command=result_txt.yview)
        result_txt.configure(yscrollcommand=vsb.set)
        result_txt.pack(side="left", fill="both", expand=True)
        vsb.pack(side="right", fill="y")

        # Tags de color para distinguir advertencia vs fórmula
        result_txt.tag_config("warn",  foreground=WARN)
        result_txt.tag_config("label", foreground=TDIM)
        result_txt.tag_config("formula", foreground=ACCENT3)

        def refresh(*_):
            content = gen_fn(cell_var.get() or "A2")
            result_txt.config(state="normal")
            result_txt.delete("1.0","end")

            if content.startswith("⚠"):
                # Múltiples tramos: colorear por partes
                for line in content.splitlines():
                    if line.startswith("⚠") or line.startswith("Copia"):
                        result_txt.insert("end", line+"\n", "warn")
                    elif line.startswith("—"):
                        result_txt.insert("end", line+"\n", "label")
                    elif line.startswith("="):
                        result_txt.insert("end", line+"\n", "formula")
                    else:
                        result_txt.insert("end", line+"\n")
                # Contar tramos para info_lbl
                n_seg = content.count("— Tramo ")
                info_lbl.config(
                    text=f"⚠  Curva no biunívoca: se generaron {n_seg} fórmulas independientes.",
                    fg=WARN)
            else:
                result_txt.insert("1.0", content, "formula")
                info_lbl.config(text="✓  Curva válida como función — una sola fórmula.", fg=ACCENT3)

            result_txt.config(state="disabled")

        cell_var.trace_add("write", lambda *_: refresh())
        self._excel_locale.trace_add("write", lambda *_: refresh())
        refresh()

        def copy_all():
            w.clipboard_clear(); w.clipboard_append(result_txt.get("1.0","end-1c"))
            self._set_status("Contenido copiado al portapapeles")

        def copy_sel():
            try:
                sel = result_txt.get(tk.SEL_FIRST, tk.SEL_LAST)
                w.clipboard_clear(); w.clipboard_append(sel)
                self._set_status("Selección copiada al portapapeles")
            except tk.TclError:
                copy_all()

        btns = tk.Frame(w, bg=PANEL); btns.pack(fill="x", padx=16, pady=(4,12))
        self._mkbtn(btns,"📋 Copiar todo",  copy_all, ACCENT3).pack(side="left", padx=(0,4))
        self._mkbtn(btns,"📋 Copiar selección", copy_sel, ACCENT).pack(side="left")
        self._mkbtn(btns,"Cerrar", w.destroy, TDIM).pack(side="right")

    # ══════════════════════════════════════════════════════════════════════════
    # DIÁLOGO X,Y
    # ══════════════════════════════════════════════════════════════════════════
    def _xy_dialog(self, title):
        w = tk.Toplevel(self); w.title(title); w.configure(bg=PANEL)
        w.resizable(False,False); w.grab_set()
        result = [None]
        tk.Label(w,text="Valor X:",fg=TEXT,bg=PANEL,font=("Courier New",9)).grid(row=0,column=0,padx=12,pady=(12,4),sticky="e")
        tk.Label(w,text="Valor Y:",fg=TEXT,bg=PANEL,font=("Courier New",9)).grid(row=1,column=0,padx=12,pady=4,sticky="e")
        xv = tk.StringVar(); yv = tk.StringVar()
        xe = tk.Entry(w,textvariable=xv,bg=BG,fg=TEXT,insertbackground=ACCENT,
                      font=("Courier New",9),relief="flat",highlightthickness=1,
                      highlightbackground=BORDER,width=14)
        ye = tk.Entry(w,textvariable=yv,bg=BG,fg=TEXT,insertbackground=ACCENT,
                      font=("Courier New",9),relief="flat",highlightthickness=1,
                      highlightbackground=BORDER,width=14)
        xe.grid(row=0,column=1,padx=12,pady=(12,4)); ye.grid(row=1,column=1,padx=12,pady=4)
        xe.focus_set()
        err = tk.Label(w,text="",fg=ACCENT2,bg=PANEL,font=("Courier New",8))
        err.grid(row=2,column=0,columnspan=2,padx=12)
        def ok(_=None):
            try: vx=float(xv.get()); vy=float(yv.get()); result[0]=(vx,vy); w.destroy()
            except: err.config(text="Ingresa valores numéricos válidos")
        bf = tk.Frame(w,bg=PANEL); bf.grid(row=3,column=0,columnspan=2,pady=10)
        self._mkbtn(bf,"Agregar",ok,ACCENT3).pack(side="left",padx=6)
        self._mkbtn(bf,"Cancelar",lambda _:w.destroy(),TDIM).pack(side="left",padx=6)
        xe.bind("<Return>",lambda _:ye.focus_set()); ye.bind("<Return>",ok)
        w.bind("<Escape>",lambda _:w.destroy()); w.wait_window(); return result[0]

    # ══════════════════════════════════════════════════════════════════════════
    # EXPORTAR CSV / XLSX
    # ══════════════════════════════════════════════════════════════════════════
    def _export_csv(self):
        path = filedialog.asksaveasfilename(defaultextension=".csv",
            filetypes=[("CSV","*.csv")],initialfile="datos_grafico.csv")
        if not path: return
        with open(path,"w",newline="",encoding="utf-8") as f:
            w = csv.writer(f)
            if self._data_points:
                w.writerow(["DATOS CAPTURADOS"]); w.writerow(["#","X","Y","Nota"])
                for dp in self._data_points: w.writerow([dp.idx,dp.vx,dp.vy,dp.note])
                w.writerow([])
            for interp in self._interpolations:
                w.writerow([f"INTERPOLACIÓN: {interp.name}"]); w.writerow(["#","X","Y"])
                for i,ip in enumerate(interp.points,1): w.writerow([i,ip.vx,ip.vy])
                w.writerow([])
            for reg in self._regressions:
                w.writerow([f"REGRESIÓN: {reg.name}  ({reg.model.get()})"])
                w.writerow(["#","X","Y"])
                for i,rp in enumerate(reg.points,1): w.writerow([i,rp.vx,rp.vy])
                if reg.result:
                    w.writerow(["Ecuación",reg.result.get("eq",""),f"R²={reg.result.get('r2',0):.6f}"])
                w.writerow([])
        self._set_status(f"CSV guardado: {path}")

    def _export_xlsx(self):
        if not HAS_XLSX: messagebox.showerror("openpyxl no disponible","pip install openpyxl"); return
        path = filedialog.asksaveasfilename(defaultextension=".xlsx",
            filetypes=[("Excel","*.xlsx")],initialfile="datos_grafico.xlsx")
        if not path: return
        wb = openpyxl.Workbook()
        hf = Font(bold=True,color="00e5ff",name="Courier New")
        hfill = PatternFill("solid",fgColor="1a1d27")
        def hdr(ws, cols):
            for ci,h in enumerate(cols,1):
                c = ws.cell(row=1,column=ci,value=h); c.font=hf; c.fill=hfill
                c.alignment=Alignment(horizontal="center")
        def cw(ws, widths):
            for i,ww in enumerate(widths,1):
                ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=ww
        ws1 = wb.active; ws1.title="Datos capturados"
        hdr(ws1,["#","X","Y","Nota"]); cw(ws1,[8,18,18,22])
        for dp in self._data_points: ws1.append([dp.idx,dp.vx,dp.vy,dp.note])
        for interp in self._interpolations:
            wsi = wb.create_sheet(interp.name[:30])
            hdr(wsi,["#","X","Y"]); cw(wsi,[8,20,20])
            for i,ip in enumerate(interp.points,1): wsi.append([i,ip.vx,ip.vy])
        for reg in self._regressions:
            wsr = wb.create_sheet(reg.name[:30])
            hdr(wsr,["#","X","Y"]); cw(wsr,[8,20,20])
            for i,rp in enumerate(reg.points,1): wsr.append([i,rp.vx,rp.vy])
            if reg.result:
                wsr.append([]); wsr.append(["Modelo",reg.result.get("model",""),""])
                wsr.append(["Ecuación",reg.result.get("eq",""),""])
                wsr.append(["R²",round(reg.result.get("r2",0),8),""])
        wb.save(path); self._set_status(f"Excel guardado: {path}")

    # ══════════════════════════════════════════════════════════════════════════
    # GUARDAR / CARGAR PROYECTO
    # ══════════════════════════════════════════════════════════════════════════
    def _save_project(self):
        if not self._orig: messagebox.showinfo("Sin imagen","Carga una imagen primero."); return
        path = filedialog.asksaveasfilename(defaultextension=".gdp",
            filetypes=[("Graph Digitizer Project","*.gdp"),("Todos","*.*")],
            initialfile="proyecto.gdp")
        if not path: return
        buf = BytesIO(); self._orig.save(buf,format="PNG")
        img_b64 = base64.b64encode(buf.getvalue()).decode()
        proj = {
            "image_b64": img_b64,
            "excel_locale": self._excel_locale.get(),
            "calib": [{"label":cp.label,"ix":cp.ix,"iy":cp.iy,"value":cp.value.get()} for cp in self._cps],
            "calibrated": self._calibrated,
            "x_log":self._x_log.get(),"y_log":self._y_log.get(),
            "x_base":self._x_base.get(),"y_base":self._y_base.get(),
            "data_points":[{"vx":d.vx,"vy":d.vy,"ix":d.ix,"iy":d.iy,"note":d.note} for d in self._data_points],
            "regressions":[{"name":r.name,"model":r.model.get(),"color":r.color,"visible":r.visible,
                             "result":r.result,
                             "points":[{"vx":p.vx,"vy":p.vy,"ix":p.ix,"iy":p.iy} for p in r.points]}
                            for r in self._regressions],
            "interpolations":[{"name":it.name,"color":it.color,
                                "raw_ix":it.raw_ix,"raw_iy":it.raw_iy,"n_pts":it.n_pts.get(),
                                "points":[{"vx":ip.vx,"vy":ip.vy,"ix":ip.ix,"iy":ip.iy} for ip in it.points]}
                               for it in self._interpolations],
        }
        with open(path,"w",encoding="utf-8") as f: json.dump(proj,f,ensure_ascii=False)
        self._set_status(f"Proyecto guardado: {path}")

    def _load_project(self):
        path = filedialog.askopenfilename(
            filetypes=[("Graph Digitizer Project","*.gdp"),("Todos","*.*")])
        if not path: return
        with open(path,"r",encoding="utf-8") as f: proj = json.load(f)
        img = Image.open(BytesIO(base64.b64decode(proj["image_b64"])))
        self._orig = img.convert("RGB"); self._drop_lbl.place_forget()
        self._reset_all(); self._fit_image()
        self._excel_locale.set(proj.get("excel_locale","es"))
        self._x_log.set(proj.get("x_log",False)); self._y_log.set(proj.get("y_log",False))
        self._x_base.set(proj.get("x_base","10")); self._y_base.set(proj.get("y_base","10"))
        for cp,cd in zip(self._cps, proj.get("calib",[])):
            cp.value.set(cd.get("value","")); cp.ix=cd.get("ix"); cp.iy=cd.get("iy")
            if cp.ix is not None and cp._status_label: cp._status_label.config(text="●",fg=cp.color)
        self._calibrated = proj.get("calibrated",False)
        if self._calibrated: self._calib_status.config(text="✓ Calibración activa",fg=ACCENT3)
        self._calib_step = 4 if self._calibrated else 0
        self._calib_started = self._calibrated
        DataPoint._counter=0
        for d in proj.get("data_points",[]):
            dp = DataPoint(d["vx"],d["vy"],d["ix"],d["iy"],d.get("note",""))
            self._data_points.append(dp); self._add_data_row(dp)
        Regression._id=0
        for rd in proj.get("regressions",[]):
            reg = Regression(rd["name"]); reg.color=rd.get("color",REGCOLOR)
            reg.model.set(rd["model"]); reg.visible=rd.get("visible",True); reg.result=rd.get("result",{})
            for pd in rd.get("points",[]): reg.points.append(RegPoint(pd["vx"],pd["vy"],pd["ix"],pd["iy"]))
            self._regressions.append(reg); self._reg_listbox.insert("end",reg.name)
        Interpolation._id=0
        for itd in proj.get("interpolations",[]):
            it = Interpolation(itd["name"]); it.color=itd.get("color",INTCOLOR)
            it.raw_ix=itd.get("raw_ix",[]); it.raw_iy=itd.get("raw_iy",[])
            it.n_pts.set(itd.get("n_pts",20))
            for ipd in itd.get("points",[]): it.points.append(InterpPoint(ipd["vx"],ipd["vy"],ipd["ix"],ipd["iy"]))
            self._interpolations.append(it); self._interp_listbox.insert("end",it.name)
        self._precalib_frame.pack_forget()
        self._show_calib_ui(not self._calibrated)
        if not self._calibrated: self._precalib_frame.pack(fill="x")
        self._set_mode("data" if self._calibrated else None)
        self._redraw(); self._update_step_label(); self._set_status(f"Proyecto cargado: {path}")

    # ══════════════════════════════════════════════════════════════════════════
    # CONVERSIÓN
    # ══════════════════════════════════════════════════════════════════════════
    def _img_to_val(self, ix, iy):
        cp = self._cps
        x1i,x2i = cp[0].ix,cp[1].ix; y1i,y2i = cp[2].iy,cp[3].iy
        vx1,vx2 = float(cp[0].value.get()),float(cp[1].value.get())
        vy1,vy2 = float(cp[2].value.get()),float(cp[3].value.get())
        if self._x_log.get():
            bx=float(self._x_base.get() or 10); lx1,lx2=math.log(vx1,bx),math.log(vx2,bx)
            tx=(ix-x1i)/(x2i-x1i) if x2i!=x1i else 0; val_x=bx**(lx1+tx*(lx2-lx1))
        else:
            tx=(ix-x1i)/(x2i-x1i) if x2i!=x1i else 0; val_x=vx1+tx*(vx2-vx1)
        if self._y_log.get():
            by=float(self._y_base.get() or 10); ly1,ly2=math.log(vy1,by),math.log(vy2,by)
            ty=(iy-y1i)/(y2i-y1i) if y2i!=y1i else 0; val_y=by**(ly1+ty*(ly2-ly1))
        else:
            ty=(iy-y1i)/(y2i-y1i) if y2i!=y1i else 0; val_y=vy1+ty*(vy2-vy1)
        return val_x, val_y

    def _val_to_img(self, vx, vy):
        cp = self._cps
        x1i,x2i = cp[0].ix,cp[1].ix; y1i,y2i = cp[2].iy,cp[3].iy
        vx1,vx2 = float(cp[0].value.get()),float(cp[1].value.get())
        vy1,vy2 = float(cp[2].value.get()),float(cp[3].value.get())
        if self._x_log.get():
            bx=float(self._x_base.get() or 10); lx1,lx2=math.log(vx1,bx),math.log(vx2,bx)
            lv=math.log(vx,bx); tx=(lv-lx1)/(lx2-lx1) if lx2!=lx1 else 0
        else:
            tx=(vx-vx1)/(vx2-vx1) if vx2!=vx1 else 0
        ix = x1i+tx*(x2i-x1i)
        if self._y_log.get():
            by=float(self._y_base.get() or 10); ly1,ly2=math.log(vy1,by),math.log(vy2,by)
            lv=math.log(vy,by); ty=(lv-ly1)/(ly2-ly1) if ly2!=ly1 else 0
        else:
            ty=(vy-vy1)/(vy2-vy1) if vy2!=vy1 else 0
        iy = y1i+ty*(y2i-y1i)
        return ix, iy

    # ══════════════════════════════════════════════════════════════════════════
    # UTILIDADES
    # ══════════════════════════════════════════════════════════════════════════
    def _fmt(self, v):
        if v==0: return "0"
        if abs(v)<1e-3 or abs(v)>=1e6: return f"{v:.4e}"
        if abs(v)>=100: return f"{v:.4f}"
        return f"{v:.6g}"

    def _set_status(self, msg):
        self._status_lbl.config(text=msg, fg=TDIM)
        self.after(6000, lambda: self._status_lbl.config(text=""))

    def _show_about(self):
        w = tk.Toplevel(self); w.title("Acerca de"); w.configure(bg=PANEL); w.resizable(False,False)
        tk.Label(w,text="Graph Digitizer",fg=ACCENT,bg=PANEL,font=("Courier New",14,"bold")).pack(pady=(20,4),padx=30)
        tk.Label(w,text="Extrae y analiza datos de gráficos",fg=TEXT,bg=PANEL,font=("Courier New",9)).pack()
        self._sep(w)
        tk.Label(w,text="Daniel Ignacio Auger Solis",fg=ACCENT3,bg=PANEL,font=("Courier New",10,"bold")).pack(pady=(10,2))
        tk.Label(w,text="daniel.auger1998@gmail.com",fg=ACCENT,bg=PANEL,font=("Courier New",9)).pack(pady=(0,16))
        self._mkbtn(w,"Cerrar",w.destroy,TDIM).pack(pady=(0,16))


# ══════════════════════════════════════════════════════════════════════════════
if __name__ == "__main__":
    app = GraphDigitizer()
    app.mainloop()