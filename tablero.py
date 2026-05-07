"""
TABLERO DE MANDO — ERP Integra | Mubi Medical
Versión 2.0 — Diseño limpio, sin canvas, layout grid responsivo
"""

import os, sys, re, glob, time, threading, subprocess
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from datetime import datetime

# ═══════════════════════════════════════════════════════════════
#  CONFIGURACIÓN
# ═══════════════════════════════════════════════════════════════

PROYECTO_RAIZ = r"C:\Users\diseno2mubi\MODELOS_IA\BO_INTEGRA V2 + COMPARADOR"
BOT_RAIZ      = PROYECTO_RAIZ   # main.py y main_ensa.py están en la misma carpeta
CARPETA_RAIZ  = r"C:\Users\diseno2mubi\OneDrive - INORCA SAS\IMPLEMENTACIÓN INTEGRA\COMPARATIVOS"
REPORTE_NOMBRE = "reporte_errores.xlsx"

# Paleta
C = {
    "bg":      "#0D1117",
    "panel":   "#161B22",
    "card":    "#1C2330",
    "border":  "#30363D",
    "blue":    "#2563EB",
    "blue2":   "#1D4ED8",
    "purple":  "#7C3AED",
    "green":   "#16A34A",
    "green2":  "#15803D",
    "red":     "#DC2626",
    "red2":    "#B91C1C",
    "orange":  "#D97706",
    "orange2": "#B45309",
    "text":    "#F0F6FC",
    "text2":   "#8B949E",
    "text3":   "#6E7681",
    "white":   "#FFFFFF",
    "success": "#238636",
    "warn":    "#9E6A03",
    "error":   "#8B1A1A",
}

# ═══════════════════════════════════════════════════════════════
#  HELPERS UI
# ═══════════════════════════════════════════════════════════════

def mk_btn(parent, text, cmd, bg, fg="#FFFFFF", font=("Segoe UI", 11, "bold"),
           padx=20, pady=10, width=None, state="normal"):
    kw = dict(text=text, command=cmd, bg=bg, fg=fg, font=font,
              activebackground=bg, activeforeground=fg,
              relief="flat", bd=0, padx=padx, pady=pady,
              cursor="hand2", state=state)
    if width: kw["width"] = width
    b = tk.Button(parent, **kw)
    def _on(e):
        if str(b["state"]) != "disabled":
            r = int(bg[1:3],16); g2 = int(bg[3:5],16); b2 = int(bg[5:7],16)
            r=min(255,r+25); g2=min(255,g2+25); b2=min(255,b2+25)
            b.config(bg=f"#{r:02x}{g2:02x}{b2:02x}")
    def _off(e):
        if str(b["state"]) != "disabled":
            b.config(bg=bg)
    b.bind("<Enter>", _on); b.bind("<Leave>", _off)
    return b

def mk_label(parent, text, font, fg, bg, **kw):
    return tk.Label(parent, text=text, font=font, fg=fg, bg=bg, **kw)

def divider(parent, bg=None, pady=8):
    tk.Frame(parent, bg=bg or C["border"], height=1).pack(fill="x", pady=pady)

# ═══════════════════════════════════════════════════════════════
#  PARSERS (del lanzador.py)
# ═══════════════════════════════════════════════════════════════

def _load_comparador():
    path = os.path.join(PROYECTO_RAIZ, "lanzador.py")
    if not os.path.exists(path):
        raise FileNotFoundError(f"lanzador.py no encontrado en:\n{PROYECTO_RAIZ}")
    src = open(path, encoding="utf-8").read()
    src = re.sub(r'^import tkinter.*\n', '', src, flags=re.MULTILINE)
    src = re.sub(r'^from tkinter.*\n',  '', src, flags=re.MULTILINE)
    ns = {}
    exec(src.split('class Lanzador')[0], ns)
    return ns

def _read_env():
    env = {}
    p = os.path.join(PROYECTO_RAIZ, ".env")
    if not os.path.exists(p): return env
    for line in open(p, encoding="utf-8"):
        line = line.strip()
        if line and not line.startswith("#") and "=" in line:
            k,_,v = line.partition("="); env[k.strip()] = v.strip()
    return env


# ═══════════════════════════════════════════════════════════════
#  TABLERO
# ═══════════════════════════════════════════════════════════════

class Tablero(tk.Tk):

    def __init__(self):
        super().__init__()

        # DPI aware — elimina blur en Windows HiDPI
        try:
            from ctypes import windll
            windll.shcore.SetProcessDpiAwareness(2)
        except Exception:
            try: windll.user32.SetProcessDPIAware()
            except Exception: pass

        self.title("Tablero de Mando — ERP Integra  |  Mubi Medical")
        self.configure(bg=C["bg"])
        self.state("zoomed")           # maximizado por defecto
        self.minsize(1100, 720)

        # Estado
        self._carpeta   = None
        self._sim_path  = None
        self._int_path  = None
        self._stats     = {}
        self._df        = None
        self._busy      = False

        # Refs widgets
        self._badges    = {}
        self._btns_corr = {}
        self._btn_todo  = None
        self._lbl_estado = None
        self._lbl_carpeta = None
        self._lbl_sim   = None
        self._lbl_int   = None
        self._btn_analizar = None
        self._btn_precios = None
        self._btn_comp = None

        self._build()

    # ═══════════════════════════════════════════════════════════
    #  BUILD
    # ═══════════════════════════════════════════════════════════

    def _build(self):
        self._build_header()

        # Área scrolleable — necesaria en pantallas pequeñas
        outer = tk.Frame(self, bg=C["bg"])
        outer.pack(fill="both", expand=True)

        canvas = tk.Canvas(outer, bg=C["bg"], highlightthickness=0, bd=0)
        vscroll = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vscroll.set)
        vscroll.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        content = tk.Frame(canvas, bg=C["bg"])
        _win = canvas.create_window((0,0), window=content, anchor="nw")

        def _on_resize(e):
            canvas.configure(scrollregion=canvas.bbox("all"))
            canvas.itemconfig(_win, width=canvas.winfo_width())
        content.bind("<Configure>", _on_resize)
        canvas.bind("<Configure>", lambda e: canvas.itemconfig(_win, width=e.width))

        # Mousewheel scroll
        def _wheel(e): canvas.yview_scroll(int(-1*(e.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", _wheel)

        # Padding interior
        inner = tk.Frame(content, bg=C["bg"])
        inner.pack(fill="both", expand=True, padx=32, pady=(16, 16))

        # 3 columnas: Comparador | Correcciones | Bot
        inner.columnconfigure(0, weight=2, minsize=320)
        inner.columnconfigure(1, weight=3, minsize=480)
        inner.columnconfigure(2, weight=2, minsize=260)

        # Construir las 3 columnas dentro del área scrolleable
        self._build_col_comparador(inner)
        self._build_col_correcciones(inner)
        self._build_col_bot(inner)

        self._build_footer()

    # ── HEADER ────────────────────────────────────────────────

    def _build_header(self):
        hdr = tk.Frame(self, bg="#070B0F")
        hdr.pack(fill="x")

        # Barra de acento degradada simulada
        accent = tk.Frame(hdr, bg=C["blue"], height=3)
        accent.pack(fill="x")

        inner = tk.Frame(hdr, bg="#070B0F", padx=32, pady=16)
        inner.pack(fill="x")

        left = tk.Frame(inner, bg="#070B0F")
        left.pack(side="left")

        mk_label(left, "⬡", ("Segoe UI", 26), C["blue"], "#070B0F").pack(side="left", padx=(0,10))
        mk_label(left, "TABLERO DE MANDO", ("Segoe UI Semibold", 22, "bold"),
                 C["white"], "#070B0F").pack(side="left")
        mk_label(left, "  ERP Integra  ·  Mubi Medical", ("Segoe UI", 12),
                 C["text2"], "#070B0F").pack(side="left", pady=(6,0))

        self._lbl_hora = mk_label(inner, "", ("Consolas", 12), C["text2"], "#070B0F")
        self._lbl_hora.pack(side="right")
        self._tick()

    def _tick(self):
        self._lbl_hora.config(text=datetime.now().strftime("%d/%m/%Y   %H:%M:%S"))
        self.after(1000, self._tick)

    # ── COLUMNA 1: COMPARADOR ─────────────────────────────────

    def _build_col_comparador(self, parent):
        col = tk.Frame(parent, bg=C["panel"], padx=0, pady=0)
        col.grid(row=0, column=0, sticky="nsew", padx=(0,8), pady=0)

        # Título sección
        self._sec_title(col, "① COMPARADOR", C["blue"])

        body = tk.Frame(col, bg=C["panel"], padx=20, pady=16)
        body.pack(fill="both", expand=True)

        # Carpeta
        mk_label(body, "Carpeta del producto", ("Segoe UI", 10, "bold"),
                 C["text2"], C["panel"], anchor="w").pack(fill="x")

        self._lbl_carpeta = mk_label(
            body, "— Ninguna seleccionada —",
            ("Segoe UI", 10), C["text2"], C["card"],
            anchor="w", padx=12, pady=8, justify="left", wraplength=280
        )
        self._lbl_carpeta.pack(fill="x", pady=(4,8))

        mk_btn(body, "📁  Examinar carpeta…", self._sel_carpeta,
               bg=C["purple"], pady=9).pack(fill="x")

        divider(body, pady=14)

        # Archivos detectados
        row_sim = tk.Frame(body, bg=C["panel"])
        row_sim.pack(fill="x", pady=2)
        mk_label(row_sim, "SIM:", ("Segoe UI", 10, "bold"),
                 C["text2"], C["panel"], width=8, anchor="w").pack(side="left")
        self._lbl_sim = mk_label(row_sim, "—", ("Segoe UI", 10),
                                  C["text3"], C["panel"], anchor="w")
        self._lbl_sim.pack(side="left", fill="x", expand=True)

        row_int = tk.Frame(body, bg=C["panel"])
        row_int.pack(fill="x", pady=2)
        mk_label(row_int, "Integra:", ("Segoe UI", 10, "bold"),
                 C["text2"], C["panel"], width=8, anchor="w").pack(side="left")
        self._lbl_int = mk_label(row_int, "—", ("Segoe UI", 10),
                                  C["text3"], C["panel"], anchor="w")
        self._lbl_int.pack(side="left", fill="x", expand=True)

        divider(body, pady=14)

        # Botón analizar
        self._btn_analizar = mk_btn(
            body, "▶   ANALIZAR Y GENERAR REPORTE",
            self._analizar, bg=C["green"], pady=12
        )
        self._btn_analizar.pack(fill="x", pady=(0, 4))

        # Botón comparativo Excel
        self._btn_comp = mk_btn(
            body, "📊  Generar Comparativo Excel",
            self._generar_comparativo, bg="#0369A1", pady=10
        )
        self._btn_comp.pack(fill="x")

        divider(body, pady=14)

        # Badges de errores — 2x2 grid
        mk_label(body, "Errores detectados", ("Segoe UI", 10, "bold"),
                 C["text2"], C["panel"]).pack(anchor="w", pady=(0,8))

        badge_grid = tk.Frame(body, bg=C["panel"])
        badge_grid.pack(fill="x")
        badge_grid.columnconfigure(0, weight=1)
        badge_grid.columnconfigure(1, weight=1)

        badge_data = [
            ("falta", "Falta MP",    C["orange"], 0, 0),
            ("proc",  "Col E",       C["red"],    0, 1),
            ("coef",  "Col H",       C["orange"], 1, 0),
            ("ud",    "Col K",       C["orange"], 1, 1),
            ("trans", "Col N",       C["red"],    2, 0),
        ]

        for key, lbl, color, r, c in badge_data:
            cell = tk.Frame(badge_grid, bg=C["card"], padx=10, pady=8)
            cell.grid(row=r, column=c, padx=3, pady=3, sticky="nsew")
            mk_label(cell, lbl, ("Segoe UI", 9, "bold"),
                     C["text2"], C["card"]).pack()
            badge = mk_label(cell, "—", ("Segoe UI Semibold", 20, "bold"),
                             color, C["card"])
            badge.pack()
            self._badges[key] = badge

    # ── COLUMNA 2: CORRECCIONES ───────────────────────────────

    def _build_col_correcciones(self, parent):
        col = tk.Frame(parent, bg=C["panel"])
        col.grid(row=0, column=1, sticky="nsew", padx=8, pady=0)

        self._sec_title(col, "② CORRECCIONES AUTOMÁTICAS EN INTEGRA", C["red"])

        body = tk.Frame(col, bg=C["panel"], padx=20, pady=16)
        body.pack(fill="both", expand=True)

        mk_label(body,
            "Los botones se activan tras el análisis, solo si hay errores del tipo correspondiente.",
            ("Segoe UI", 10), C["text3"], C["panel"],
            wraplength=460, justify="left"
        ).pack(anchor="w", pady=(0,14))

        # 4 cards en 2x2
        cards_frame = tk.Frame(body, bg=C["panel"])
        cards_frame.pack(fill="x")
        cards_frame.columnconfigure(0, weight=1)
        cards_frame.columnconfigure(1, weight=1)

        cards = [
            ("col_e", "COL  E", "Subarea en Componentes",
             "Busca el subproducto → Tab Componentes → cambia Subarea",
             C["red"], C["red2"], 0, 0),
            ("col_h", "COL  H", "Coeficiente Total",
             "Busca el padre → Tab Materia Prima → cambia campo Coef",
             C["orange"], C["orange2"], 0, 1),
            ("col_k", "COL  K", "Unidad de Medida",
             "Navega a Variables de Materiales → edita Unidad medida",
             C["orange"], C["orange2"], 1, 0),
            ("col_n", "COL  N", "Subarea en Materia Prima",
             "Busca la pieza → Tab Materia Prima → cambia Subarea",
             C["red"], C["red2"], 1, 1),
        ]

        for key, col_lbl, titulo, desc, color, color2, r, c in cards:
            card = tk.Frame(cards_frame, bg=C["card"], padx=0, pady=0)
            card.grid(row=r, column=c, padx=5, pady=5, sticky="nsew")

            # Color top bar
            top = tk.Frame(card, bg=color, padx=16, pady=10)
            top.pack(fill="x")
            mk_label(top, col_lbl, ("Segoe UI Semibold", 15, "bold"),
                     C["white"], color).pack(side="left")

            inner = tk.Frame(card, bg=C["card"], padx=16, pady=12)
            inner.pack(fill="both", expand=True)

            mk_label(inner, titulo, ("Segoe UI", 12, "bold"),
                     C["text"], C["card"]).pack(anchor="w")
            mk_label(inner, desc, ("Segoe UI", 9),
                     C["text2"], C["card"],
                     wraplength=200, justify="left").pack(anchor="w", pady=(4,10))

            btn = mk_btn(inner, "🔧  Corregir este error",
                         lambda k=key: self._corregir_tipo(k),
                         bg=C["border"], fg=C["text2"],
                         font=("Segoe UI", 10, "bold"),
                         pady=8, state="disabled")
            btn.pack(fill="x")
            self._btns_corr[key] = btn

        divider(body, pady=16)

        # Corregir Todo
        todo_card = tk.Frame(body, bg=C["card"], padx=20, pady=16)
        todo_card.pack(fill="x")

        left_todo = tk.Frame(todo_card, bg=C["card"])
        left_todo.pack(side="left", fill="both", expand=True)

        mk_label(left_todo, "⚡  CORREGIR TODO",
                 ("Segoe UI Semibold", 14, "bold"), C["white"], C["card"]
                 ).pack(anchor="w")
        mk_label(left_todo,
                 "Ejecuta Col E → H → K → N en secuencia.\nChrome se abre una sola vez.",
                 ("Segoe UI", 10), C["text2"], C["card"], justify="left"
                 ).pack(anchor="w", pady=(4,0))

        self._btn_todo = mk_btn(
            todo_card, "⚡  Ejecutar todo",
            self._corregir_todo, bg=C["red2"],
            font=("Segoe UI", 11, "bold"),
            pady=12, width=16, state="disabled"
        )
        self._btn_todo.pack(side="right", padx=(16,0))

    # ── COLUMNA 3: BOT INTEGRA ────────────────────────────────

    def _build_col_bot(self, parent):
        col = tk.Frame(parent, bg=C["panel"])
        col.grid(row=0, column=2, sticky="nsew", padx=(8,0), pady=0)

        self._sec_title(col, "③ BOT INTEGRA", C["purple"])

        body = tk.Frame(col, bg=C["panel"], padx=20, pady=16)
        body.pack(fill="both", expand=True)

        mk_label(body, "Automatización de carga masiva al ERP.",
                 ("Segoe UI", 10), C["text2"], C["panel"],
                 wraplength=250, justify="left").pack(anchor="w", pady=(0,12))

        pasos = [
            (1, "Paso 1",  "Crear registros",        C["blue"]),
            (2, "Paso 2",  "Estructura producto",    C["blue"]),
            (3, "Paso 3",  "Materia Prima",           C["blue"]),
            (4, "Paso 4",  "Ensambles",               C["purple"]),
            (5, "Paso 5",  "Componentes",             C["purple"]),
        ]

        for num, lbl, desc, color in pasos:
            card = tk.Frame(body, bg=C["card"], padx=14, pady=12)
            card.pack(fill="x", pady=3)

            left = tk.Frame(card, bg=C["card"])
            left.pack(side="left", fill="both", expand=True)

            mk_label(left, lbl, ("Segoe UI", 11, "bold"),
                     C["white"], C["card"]).pack(anchor="w")
            mk_label(left, desc, ("Segoe UI", 9),
                     C["text2"], C["card"]).pack(anchor="w")

            mk_btn(card, f"▶",
                   lambda n=num: self._ejecutar_paso(n),
                   bg=color, font=("Segoe UI", 12, "bold"),
                   padx=14, pady=8
                   ).pack(side="right")

        divider(body, pady=14)

        # Botón ejecutar todo el bot
        mk_label(body, "Ejecutar secuencia completa",
                 ("Segoe UI", 10, "bold"), C["text2"], C["panel"]
                 ).pack(anchor="w", pady=(0,6))

        mk_btn(body, "▶▶  Pasos 1 + 2 + 3",
               lambda: self._ejecutar_paso(0),
               bg=C["blue2"], pady=10
               ).pack(fill="x", pady=2)

        mk_btn(body, "▶▶  Pasos 4 + 5",
               lambda: self._ejecutar_paso(-1),
               bg=C["purple"], pady=10
               ).pack(fill="x", pady=2)

        divider(body, pady=14)

        # ── SUBIR PRECIOS ────────────────────────────────────
        mk_label(body, "Subir Precios",
                 ("Segoe UI", 11, "bold"), C["white"], C["panel"]
                 ).pack(anchor="w", pady=(0,4))
        mk_label(body, "Precios_2026k.xlsx → ERP COMERCIAL",
                 ("Segoe UI", 9), C["text2"], C["panel"]
                 ).pack(anchor="w", pady=(0,8))

        self._btn_precios = mk_btn(
            body, "💲  Subir Precios",
            self._subir_precios,
            bg="#0F766E", pady=10
        )
        self._btn_precios.pack(fill="x", pady=2)

    # ── FOOTER ────────────────────────────────────────────────

    def _build_footer(self):
        footer = tk.Frame(self, bg="#070B0F", padx=32, pady=12)
        footer.pack(fill="x", side="bottom")
        tk.Frame(footer, bg=C["border"], height=1).pack(fill="x", pady=(0,10))

        self._lbl_estado = mk_label(
            footer, "●  Listo — selecciona una carpeta para comenzar",
            ("Segoe UI", 10), C["green"], "#070B0F"
        )
        self._lbl_estado.pack(side="left")

        mk_label(footer, PROYECTO_RAIZ,
                 ("Consolas", 9), C["text3"], "#070B0F"
                 ).pack(side="right")

    # ── UTIL ──────────────────────────────────────────────────

    def _sec_title(self, parent, text, color):
        tk.Frame(parent, bg=color, height=4).pack(fill="x")
        mk_label(parent, text, ("Segoe UI Semibold", 13, "bold"),
                 C["text"], C["panel"],
                 padx=20, pady=14, anchor="w").pack(fill="x")
        tk.Frame(parent, bg=C["border"], height=1).pack(fill="x")

    # ═══════════════════════════════════════════════════════════
    #  ACCIONES — COMPARADOR
    # ═══════════════════════════════════════════════════════════

    def _sel_carpeta(self):
        d = filedialog.askdirectory(
            title="Selecciona la carpeta del producto",
            initialdir=CARPETA_RAIZ if os.path.isdir(CARPETA_RAIZ)
                        else os.path.expanduser("~")
        )
        if not d: return

        self._carpeta  = d
        self._sim_path = (glob.glob(os.path.join(d,"*_SIM.xlsx")) or [None])[0]
        self._int_path = (glob.glob(os.path.join(d,"*_INT.xlsx")) or [None])[0]

        # Mostrar carpeta (solo nombre corto)
        nombre = os.path.basename(d)
        self._lbl_carpeta.config(text=f"📁  {nombre}\n{d}",
                                  fg=C["text"])

        self._lbl_sim.config(
            text=os.path.basename(self._sim_path) if self._sim_path else "⚠ No encontrado",
            fg=C["green"] if self._sim_path else C["red"]
        )
        self._lbl_int.config(
            text=os.path.basename(self._int_path) if self._int_path else "⚠ No encontrado",
            fg=C["green"] if self._int_path else C["red"]
        )

        # Reset badges y botones
        self._stats = {}; self._df = None
        for b in self._badges.values(): b.config(text="—")
        for b in self._btns_corr.values():
            b.config(state="disabled", bg=C["border"], fg=C["text2"])
        if self._btn_todo:
            self._btn_todo.config(state="disabled", bg=C["red2"])

        self._set_estado("✔  Carpeta cargada — haz clic en Analizar", C["blue"])

    def _analizar(self):
        if not self._sim_path or not self._int_path:
            messagebox.showerror("Faltan archivos",
                "La carpeta no contiene *_SIM.xlsx o *_INT.xlsx")
            return
        if self._busy: return
        self._btn_analizar.config(state="disabled", text="⏳  Analizando…")
        self._set_estado("⏳  Analizando archivos…", C["orange"])
        threading.Thread(target=self._run_analisis, daemon=True).start()

    def _run_analisis(self):
        try:
            if PROYECTO_RAIZ not in sys.path:
                sys.path.insert(0, PROYECTO_RAIZ)
            os.chdir(PROYECTO_RAIZ)

            ns = _load_comparador()
            df_sim = ns["parsear_sim"](self._sim_path)
            df_int = ns["parsear_integra"](self._int_path)
            res    = ns["comparar"](df_sim, df_int)
            stats  = ns["calcular_stats"](res)
            ruta   = ns["exportar_reporte"](res, stats, self._carpeta,
                                             os.path.basename(self._carpeta))
            self._stats = stats
            self._df    = res

            # Actualizar badges
            bmap = {
                "falta": stats.get("falta_ep", 0),
                "proc":  stats.get("proc_err", 0),
                "coef":  stats.get("coef_err", 0),
                "ud":    stats.get("ud_err",   0),
                "trans": stats.get("trans_err",0),
            }
            for k, v in bmap.items():
                col = C["green"] if v==0 else (C["red"] if v>10 else C["orange"])
                self.after(0, lambda k=k, v=v, c=col:
                    self._badges[k].config(text=str(v), fg=c))

            # Activar botones con errores
            bkey = {"col_e":"proc","col_h":"coef","col_k":"ud","col_n":"trans"}
            col_map = {"col_e":C["red"],"col_h":C["orange"],
                       "col_k":C["orange"],"col_n":C["red"]}
            hay = False
            for key, stat in bkey.items():
                if stats.get(f"{stat}_err",0) > 0:
                    hay = True
                    self.after(0, lambda k=key, c=col_map[key]:
                        self._btns_corr[k].config(
                            state="normal", bg=c, fg=C["white"]))
            if hay:
                self.after(0, lambda:
                    self._btn_todo.config(state="normal", bg=C["red"]))

            total = sum(bmap[k] for k in ["proc","coef","ud","trans"])
            self.after(0, lambda:
                self._set_estado(
                    f"✅  Análisis completado — {total} errores encontrados  |  "
                    f"Reporte: {os.path.basename(ruta)}",
                    C["green"] if total==0 else C["orange"]
                ))

            self.after(0, lambda:
                messagebox.showinfo("📊  Análisis completado",
                    f"Producto: {os.path.basename(self._carpeta)}\n\n"
                    f"  Col E — Subarea Componentes:   {stats.get('proc_err',0):>5}\n"
                    f"  Col H — Coeficiente:           {stats.get('coef_err',0):>5}\n"
                    f"  Col K — Unidad de medida:      {stats.get('ud_err',0):>5}\n"
                    f"  Col N — Subarea Mat. Prima:    {stats.get('trans_err',0):>5}\n\n"
                    f"Total errores: {total}\n\n"
                    f"Reporte guardado en la carpeta del producto."
                )
            )

            if os.name == "nt" and self._carpeta:
                self.after(600, lambda: os.startfile(self._carpeta))

        except Exception as exc:
            self.after(0, lambda e=str(exc):
                messagebox.showerror("Error en análisis", e))
            self.after(0, lambda e=str(exc):
                self._set_estado(f"❌  {e}", C["red"]))
        finally:
            self.after(0, lambda:
                self._btn_analizar.config(
                    state="normal", text="▶   ANALIZAR Y GENERAR REPORTE"))

    # ═══════════════════════════════════════════════════════════
    #  ACCIONES — CORRECCIONES
    # ═══════════════════════════════════════════════════════════

    def _corregir_tipo(self, tipo):
        if self._busy:
            messagebox.showwarning("En curso", "Hay una operación en ejecución."); return
        if self._df is None:
            messagebox.showerror("Sin datos", "Primero ejecuta el análisis."); return

        nombres = {"col_e":"Col E — Subarea Componentes",
                   "col_h":"Col H — Coeficiente Total",
                   "col_k":"Col K — Unidad de Medida",
                   "col_n":"Col N — Subarea Mat. Prima"}
        cnt_k   = {"col_e":"proc_err","col_h":"coef_err",
                   "col_k":"ud_err","col_n":"trans_err"}
        cnt = self._stats.get(cnt_k[tipo], 0)

        if not messagebox.askyesno("Confirmar corrección",
            f"Se corregirán {cnt} errores:\n{nombres[tipo]}\n\n"
            f"Chrome se abrirá automáticamente.\n¿Continuar?"):
            return

        self._busy = True
        self._deshabilitar_corr()
        self._set_estado(f"⏳  Corrigiendo {nombres[tipo]}…", C["orange"])
        threading.Thread(target=self._run_corr, args=([tipo],), daemon=True).start()

    def _corregir_todo(self):
        if self._busy:
            messagebox.showwarning("En curso", "Hay una operación en ejecución."); return
        if self._df is None:
            messagebox.showerror("Sin datos", "Primero ejecuta el análisis."); return

        total = sum(self._stats.get(k,0) for k in
                    ["proc_err","coef_err","ud_err","trans_err"])
        if not messagebox.askyesno("⚠  Confirmar corrección completa",
            f"Se corregirán {total} errores en total.\n\n"
            f"  Col E: {self._stats.get('proc_err',0)}\n"
            f"  Col H: {self._stats.get('coef_err',0)}\n"
            f"  Col K: {self._stats.get('ud_err',0)}\n"
            f"  Col N: {self._stats.get('trans_err',0)}\n\n"
            f"Chrome se abre UNA vez y procesa todo.\n¿Continuar?"):
            return

        self._busy = True
        self._deshabilitar_corr()
        self._set_estado("⏳  Ejecutando todas las correcciones…", C["orange"])
        threading.Thread(target=self._run_corr,
                         args=(["col_e","col_h","col_k","col_n"],),
                         daemon=True).start()

    def _run_corr(self, tipos):
        driver = None
        resultados = {}
        try:
            if PROYECTO_RAIZ not in sys.path:
                sys.path.insert(0, PROYECTO_RAIZ)
            # Agregar core/ al path si los módulos están ahí
            _core = os.path.join(PROYECTO_RAIZ, "core")
            if os.path.isdir(_core) and _core not in sys.path:
                sys.path.insert(0, _core)
            os.chdir(PROYECTO_RAIZ)

            env = _read_env()
            url_login = env.get("URL_LOGIN","")
            url_paso2 = env.get("URL_PASO2","")
            usuario   = env.get("ERP_USUARIO","")
            password  = env.get("ERP_PASSWORD","")
            timeout   = int(env.get("TIMEOUT","10"))

            if not all([url_login, usuario, password]):
                raise RuntimeError("Faltan credenciales en .env\n"
                                   "(URL_LOGIN, ERP_USUARIO, ERP_PASSWORD)")

            from selenium import webdriver
            from selenium.webdriver.chrome.options import Options
            from selenium.webdriver.common.by import By
            from selenium.webdriver.support.ui import WebDriverWait
            from selenium.webdriver.support import expected_conditions as EC

            opts = Options()
            opts.add_argument("--start-maximized")
            opts.add_argument("--disable-notifications")
            opts.add_experimental_option("excludeSwitches",["enable-automation"])
            opts.add_experimental_option("prefs",{
                "credentials_enable_service":False,
                "profile.password_manager_enabled":False})

            try:
                from webdriver_manager.chrome import ChromeDriverManager
                from selenium.webdriver.chrome.service import Service
                driver = webdriver.Chrome(
                    service=Service(ChromeDriverManager().install()), options=opts)
            except Exception:
                driver = webdriver.Chrome(options=opts)

            driver.implicitly_wait(timeout)
            # ── Login robusto ────────────────────────────────────
            # Tiempos generosos para red interna corporativa
            LOGIN_TIMEOUT = max(timeout, 20)  # mínimo 20s para página de login
            driver.get(url_login)

            # Esperar que la página de login cargue completamente
            wait_login = WebDriverWait(driver, LOGIN_TIMEOUT)
            try:
                u = wait_login.until(EC.element_to_be_clickable(
                    (By.ID, "frmContent:txt_usuario")))
            except Exception:
                # Fallback por si el ID cambia
                u = wait_login.until(EC.element_to_be_clickable(
                    (By.XPATH, "//input[@type='text' and not(@disabled)][1]")))

            u.clear(); u.send_keys(usuario)

            p = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.ID, "frmContent:txt_password")))
            p.clear(); p.send_keys(password)

            btn_ing = WebDriverWait(driver, 10).until(
                EC.element_to_be_clickable((By.ID, "frmContent:btn_ingresar")))
            driver.execute_script("arguments[0].click();", btn_ing)

            # Esperar redirección — puede tardar 5-15s en red interna
            # NO usar time.sleep fijo — esperar hasta que la URL cambie
            import time as _t
            _deadline = _t.time() + LOGIN_TIMEOUT
            while _t.time() < _deadline:
                cur = driver.current_url.lower()
                # Página post-login tiene "interno" o "home" o simplemente
                # ya no tiene "login" en la URL
                if "login" not in cur or "interno" in cur:
                    break
                # Verificar si hay mensaje de error visible
                try:
                    err_el = driver.find_element(
                        By.XPATH,
                        "//*[contains(@class,'ui-messages-error') "
                        "or contains(@class,'ui-message-error')]"
                        "[normalize-space(.)!='']"
                    )
                    if err_el.is_displayed():
                        raise RuntimeError(
                            f"ERP rechazó las credenciales: {err_el.text.strip()}\n"
                            f"Verifica ERP_USUARIO y ERP_PASSWORD en el .env"
                        )
                except RuntimeError:
                    raise
                except Exception:
                    pass
                _t.sleep(0.8)
            else:
                raise RuntimeError(
                    f"Timeout de login ({LOGIN_TIMEOUT}s) — la página no redirigió.\n"
                    f"La red interna puede estar lenta. Aumenta TIMEOUT en el .env."
                )

            # Esperar que la página post-login esté completamente cargada
            WebDriverWait(driver, 15).until(
                lambda d: d.execute_script("return document.readyState") == "complete"
            )
            WebDriverWait(driver, 10).until(
                lambda d: d.execute_script(
                    "return (typeof jQuery==='undefined')||(jQuery.active===0)"
                )
            )

            from erp_base import cerrar_driver_limpio
            from correccion_col_e import corregir_subarea_componente
            from correccion_col_h import corregir_coeficiente
            from correccion_col_k import corregir_unidad_medida
            from correccion_col_n import corregir_subarea_mp

            df = self._df

            for tipo in tipos:
                ok_n=0; fail_n=0; errs=[]

                if tipo == "col_e":
                    # Col E: agrupar por Subproducto_ref — 1 corrección por subproducto
                    # (múltiples piezas del mismo subproducto = 1 solo error real)
                    err_cole = df[df["Est_Proceso"]=="ERROR"].copy()
                    subprod_col = "Subproducto_ref"

                    if subprod_col in err_cole.columns:
                        # Una fila representativa por subproducto
                        representativas = err_cole.drop_duplicates(
                            subset=[subprod_col], keep="first"
                        )
                    else:
                        representativas = err_cole

                    for _,r in representativas.iterrows():
                        try:
                            ok,det = corregir_subarea_componente(
                                driver, r["Padre"], r["MP"],
                                r["Proceso_s"], timeout,
                                subproducto_ref=str(r.get("Subproducto_ref","")) )
                            if ok: ok_n+=1
                            else: fail_n+=1; errs.append(f"{r['Padre']}/{r['MP']}: {det}")
                        except Exception as ex:
                            fail_n+=1; errs.append(f"{r['Padre']}/{r['MP']}: {ex}")

                elif tipo == "col_h":
                    for _,r in df[df["Est_Coef"]=="ERROR"].iterrows():
                        try:
                            ok,det = corregir_coeficiente(
                                driver, r["Padre"], r["MP"],
                                float(r["Coef_s"]), timeout)
                            if ok: ok_n+=1
                            else: fail_n+=1; errs.append(f"{r['Padre']}/{r['MP']}: {det}")
                        except Exception as ex:
                            fail_n+=1; errs.append(f"{r['Padre']}/{r['MP']}: {ex}")

                elif tipo == "col_k":
                    for _,r in df[df["Est_UD"].isin(["ERROR","VACÍA"])].iterrows():
                        try:
                            ok,det = corregir_unidad_medida(
                                driver, r["MP"], r["UD_s"], timeout)
                            if ok: ok_n+=1
                            else: fail_n+=1; errs.append(f"{r['MP']}: {det}")
                        except Exception as ex:
                            fail_n+=1; errs.append(f"{r['MP']}: {ex}")

                elif tipo == "col_n":
                    for _,r in df[df["Est_Trans"]=="ERROR"].iterrows():
                        try:
                            ok,det = corregir_subarea_mp(
                                driver, r["Padre"], r["MP"],
                                r["Trans_s"], timeout)
                            if ok: ok_n+=1
                            else: fail_n+=1; errs.append(f"{r['Padre']}/{r['MP']}: {det}")
                        except Exception as ex:
                            fail_n+=1; errs.append(f"{r['Padre']}/{r['MP']}: {ex}")

                resultados[tipo] = {"ok":ok_n,"fail":fail_n,"errs":errs}

            # Resultado
            nombres = {"col_e":"Col E (Subarea Comp.)",
                       "col_h":"Col H (Coeficiente)",
                       "col_k":"Col K (Unidad)",
                       "col_n":"Col N (Subarea MP)"}
            tok = sum(r["ok"]   for r in resultados.values())
            tfa = sum(r["fail"] for r in resultados.values())

            msg = "RESULTADO FINAL\n" + "─"*36 + "\n\n"
            for t,res in resultados.items():
                msg += f"{nombres.get(t,t)}:\n"
                msg += f"  ✅ Corregidos: {res['ok']}\n"
                if res["fail"]:
                    msg += f"  ❌ Fallidos:  {res['fail']}\n"
                    for e in res["errs"][:3]:
                        msg += f"     → {str(e)[:65]}\n"
                msg += "\n"
            msg += f"TOTAL: {tok} corregidos  |  {tfa} fallidos"

            self.after(0, lambda m=msg:
                messagebox.showinfo("✅  Correcciones completadas", m))
            self.after(0, lambda:
                self._set_estado(
                    f"✅  {tok} corregidos  |  {tfa} fallidos",
                    C["green"] if tfa==0 else C["orange"]))

        except Exception as exc:
            self.after(0, lambda e=str(exc):
                messagebox.showerror("Error en corrección", e))
            self.after(0, lambda e=str(exc):
                self._set_estado(f"❌  {e}", C["red"]))
        finally:
            if driver:
                try: cerrar_driver_limpio(driver)
                except Exception: pass
            self._busy = False
            self.after(0, self._rehabilitar_corr)

    # ═══════════════════════════════════════════════════════════
    #  ACCIONES — BOT
    # ═══════════════════════════════════════════════════════════

    def _ejecutar_paso(self, paso):
        if self._busy:
            messagebox.showwarning("En curso","Hay una operación activa."); return

        cmd_map = {
            1: [["python","main.py","--paso","1"],      BOT_RAIZ],
            2: [["python","main.py","--paso","2"],      BOT_RAIZ],
            3: [["python","main.py","--paso","3"],      BOT_RAIZ],
            4: [["python","main_ensa.py","--paso","4"], BOT_RAIZ],
            5: [["python","main_ensa.py","--paso","5"], BOT_RAIZ],
            0: [["python","main.py"],                   BOT_RAIZ],
           -1: [["python","main_ensa.py"],              BOT_RAIZ],
        }
        nombres = {
            1:"Paso 1 — Crear registros",
            2:"Paso 2 — Estructura producto",
            3:"Paso 3 — Materia Prima",
            4:"Paso 4 — Ensambles",
            5:"Paso 5 — Componentes",
            0:"Pasos 1 + 2 + 3 completos",
           -1:"Pasos 4 + 5 completos",
        }

        cmd_args, cwd = cmd_map[paso]

        # Usar el mismo ejecutable Python del venv activo
        python_exe = sys.executable
        # Reemplazar "python" por la ruta exacta del ejecutable
        cmd_final = [python_exe] + cmd_args[1:]

        # Verificar que la carpeta existe
        if not os.path.isdir(cwd):
            messagebox.showerror(
                "Carpeta no encontrada",
                f"No se encontró la carpeta del bot:\n{cwd}\n\n"
                f"Verifica la constante BOT_RAIZ en tablero.py"
            )
            return

        # Verificar que el script existe
        script = os.path.join(cwd, cmd_args[1])
        if not os.path.isfile(script):
            messagebox.showerror(
                "Script no encontrado",
                f"No se encontró el script:\n{script}\n\n"
                f"Verifica que {cmd_args[1]} esté en:\n{cwd}"
            )
            return

        if not messagebox.askyesno(f"Ejecutar {nombres[paso]}",
            f"¿Ejecutar: {nombres[paso]}?\n\n"
            f"Comando: {' '.join(cmd_final)}\n"
            f"Carpeta: {cwd}\n\n"
            f"Se abrirá una consola independiente."):
            return

        try:
            proc = subprocess.Popen(
                cmd_final,
                cwd=cwd,
                creationflags=subprocess.CREATE_NEW_CONSOLE if os.name == "nt" else 0
            )
            self._set_estado(
                f"▶  {nombres[paso]} lanzado (PID {proc.pid})", C["blue"])
        except Exception as exc:
            messagebox.showerror(
                "Error al lanzar",
                f"No se pudo ejecutar el paso {paso}:\n\n{exc}\n\n"
                f"Comando: {' '.join(cmd_final)}\n"
                f"Carpeta: {cwd}"
            )

    # ═══════════════════════════════════════════════════════════
    #  UTILS
    # ═══════════════════════════════════════════════════════════

    def _subir_precios(self):
        if self._busy:
            messagebox.showwarning("En curso", "Hay una operación activa."); return

        excel = os.path.join(
            PROYECTO_RAIZ, "data", "input", "Precios_2026k.xlsx"
        )
        if not os.path.exists(excel):
            messagebox.showerror(
                "Archivo no encontrado",
                f"No se encontró el archivo de precios:\n{excel}\n\n"
                f"Verifica que esté en data/input/"
            )
            return

        if not messagebox.askyesno(
            "Subir Precios al ERP",
            f"Se subirán los precios del archivo:\n"
            f"Precios_2026k.xlsx\n\n"
            f"Se usarán las credenciales COMERCIAL del .env\n"
            f"(ERP_USUARIO_COM / ERP_PASSWORD_COM)\n\n"
            f"Chrome se abrirá automáticamente.\n¿Continuar?"
        ):
            return

        self._busy = True
        if self._btn_precios:
            self._btn_precios.config(state="disabled", text="⏳ Subiendo…")
        self._set_estado("⏳ Subiendo precios al ERP…", C["orange"])
        threading.Thread(target=self._run_precios, args=(excel,), daemon=True).start()

    def _run_precios(self, excel_path):
        driver = None
        try:
            if PROYECTO_RAIZ not in sys.path:
                sys.path.insert(0, PROYECTO_RAIZ)
            # Agregar core/ al path si los módulos están ahí
            _core = os.path.join(PROYECTO_RAIZ, "core")
            if os.path.isdir(_core) and _core not in sys.path:
                sys.path.insert(0, _core)
            os.chdir(PROYECTO_RAIZ)

            env = _read_env()
            url_login = env.get("URL_LOGIN", "")
            timeout   = int(env.get("TIMEOUT", "10"))

            if not url_login:
                raise RuntimeError("URL_LOGIN no encontrada en .env")

            # Abrir Chrome
            from selenium import webdriver
            from selenium.webdriver.chrome.options import Options
            opts = Options()
            opts.add_argument("--start-maximized")
            opts.add_argument("--disable-notifications")
            opts.add_experimental_option("excludeSwitches", ["enable-automation"])

            try:
                from webdriver_manager.chrome import ChromeDriverManager
                from selenium.webdriver.chrome.service import Service
                driver = webdriver.Chrome(
                    service=Service(ChromeDriverManager().install()), options=opts)
            except Exception:
                driver = webdriver.Chrome(options=opts)

            driver.implicitly_wait(timeout)

            # Asegurar que el path esté correcto antes de importar
            if PROYECTO_RAIZ not in sys.path:
                sys.path.insert(0, PROYECTO_RAIZ)
            # También agregar la subcarpeta core/ donde están los módulos
            core_path = os.path.join(PROYECTO_RAIZ, "core")
            if os.path.isdir(core_path) and core_path not in sys.path:
                sys.path.insert(0, core_path)

            # Login con perfil COMERCIAL
            from procesador_precios import login_comercial, procesar_precios
            login_comercial(driver, env, timeout=max(timeout, 20))

            # Ejecutar carga
            resultado = procesar_precios(driver, excel_path, env)

            ok     = resultado.get("exitosos", 0)
            fallos = resultado.get("fallidos", 0)

            self.after(0, lambda: messagebox.showinfo(
                "✅ Precios subidos",
                f"  Exitosos: {ok}\n"
                f"  Fallidos: {fallos}\n\n"
                f"Reporte: data/output/reporte_precios.xlsx"
            ))
            self.after(0, lambda: self._set_estado(
                f"✅ Precios: {ok} OK | {fallos} fallidos", C["green"]))

        except Exception as exc:
            self.after(0, lambda e=str(exc): messagebox.showerror("Error", e))
            self.after(0, lambda e=str(exc): self._set_estado(f"❌ {e}", C["red"]))
        finally:
            if driver:
                try:
                    from erp_base import cerrar_driver_limpio
                    cerrar_driver_limpio(driver)
                except Exception:
                    pass
            self._busy = False
            self.after(0, lambda: self._btn_precios.config(
                state="normal", text="💲  Subir Precios") if self._btn_precios else None)

    def _generar_comparativo(self):
        """Genera el Excel de comparativo para el par SIM/INT de la carpeta seleccionada."""
        if self._busy:
            messagebox.showwarning("En curso", "Hay una operación activa."); return
        if not self._carpeta:
            messagebox.showerror("Sin carpeta", "Selecciona una carpeta primero."); return
        if not self._sim_path or not self._int_path:
            messagebox.showerror("Faltan archivos",
                "La carpeta no tiene archivos *_SIM.xlsx y *_INT.xlsx"); return

        self._busy = True
        self._btn_comp.config(state="disabled", text="⏳  Generando…")
        self._set_estado("⏳  Generando comparativo Excel…", C["orange"])
        threading.Thread(target=self._run_comparativo, daemon=True).start()

    def _run_comparativo(self):
        try:
            if PROYECTO_RAIZ not in sys.path:
                sys.path.insert(0, PROYECTO_RAIZ)
            _core = os.path.join(PROYECTO_RAIZ, "core")
            if os.path.isdir(_core) and _core not in sys.path:
                sys.path.insert(0, _core)

            from generador_comparativo import generar_comparativo
            salida = generar_comparativo(self._sim_path, self._int_path)

            self.after(0, lambda:
                messagebox.showinfo("✅ Comparativo generado",
                    f"Archivo guardado:\n{os.path.basename(salida)}\n\n"
                    f"Carpeta: {self._carpeta}"
                ))
            self.after(0, lambda:
                self._set_estado(f"✅ Comparativo: {os.path.basename(salida)}", C["green"]))

            if os.name == "nt":
                self.after(400, lambda: os.startfile(salida))

        except ImportError:
            self.after(0, lambda: messagebox.showerror("Módulo no encontrado",
                "No se encontró generador_comparativo.py\n\n"
                f"Colócalo en: {PROYECTO_RAIZ}"))
            self.after(0, lambda: self._set_estado("❌ generador_comparativo.py no encontrado", C["red"]))
        except Exception as exc:
            self.after(0, lambda e=str(exc): messagebox.showerror("Error", e))
            self.after(0, lambda e=str(exc): self._set_estado(f"❌ {e}", C["red"]))
        finally:
            self._busy = False
            self.after(0, lambda: self._btn_comp.config(
                state="normal", text="📊  Generar Comparativo Excel"))

    def _set_estado(self, txt, color):
        self.after(0, lambda: self._lbl_estado.config(
            text=f"●  {txt}", fg=color))

    def _deshabilitar_corr(self):
        for b in self._btns_corr.values():
            b.config(state="disabled", bg=C["border"], fg=C["text2"])
        if self._btn_todo:
            self._btn_todo.config(state="disabled")

    def _rehabilitar_corr(self):
        bkey = {"col_e":"proc_err","col_h":"coef_err",
                "col_k":"ud_err","col_n":"trans_err"}
        col_map = {"col_e":C["red"],"col_h":C["orange"],
                   "col_k":C["orange"],"col_n":C["red"]}
        hay = False
        for key, sk in bkey.items():
            if self._stats.get(sk, 0) > 0:
                hay = True
                self._btns_corr[key].config(
                    state="normal", bg=col_map[key], fg=C["white"])
        if hay and self._btn_todo:
            self._btn_todo.config(state="normal", bg=C["red"])


# ═══════════════════════════════════════════════════════════════
#  ENTRY POINT
# ═══════════════════════════════════════════════════════════════

if __name__ == "__main__":
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(2)
    except Exception:
        try: windll.user32.SetProcessDPIAware()
        except Exception: pass

    Tablero().mainloop()
