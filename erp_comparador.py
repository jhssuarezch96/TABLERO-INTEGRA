"""
╔══════════════════════════════════════════════════════════════════════════════╗
║          COMPARADOR ERP  –  SIM (Antiguo)  vs  EP (Nuevo)                  ║
║          Versión 2.0  |  Uso empresarial  |  BOMs extensos                 ║
╚══════════════════════════════════════════════════════════════════════════════╝

Instrucciones de ejecución:
    python erp_comparador.py

Dependencias (instalar una sola vez):
    pip install pandas openpyxl

────────────────────────────────────────────────────────────────────────────────
ESTRUCTURA DE ARCHIVOS SOPORTADA
────────────────────────────────────────────────────────────────────────────────
ERP Antiguo (SIM):
    Encabezados detectados por nombre (fila variable).
    Columnas clave: Padre, MP, Proceso, Consumo (coeficiente real)
    • El Padre solo aparece en la primera MP de cada bloque.
    • El Coeficiente real está en "Consumo" (siempre completo).

ERP Nuevo (EP) – Reporte de estructura de producto:
    Columnas clave:
      Nivel                → jerarquía (1=PT, 2=Pieza, 3=Sub-pieza)
      Código antiguo padre → código SIM del padre actual
      Código antiguo       → código SIM de la MP
      Proceso              → proceso de fabricación
      Coef                 → coeficiente de consumo

    Regla de parseo:
      • Cuando Nivel no está vacío + hay Código antiguo padre → actualizar Padre
      • Cada fila con Código antiguo → registro MP con el Padre actual
────────────────────────────────────────────────────────────────────────────────
"""

import os
import re
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


# ═══════════════════════════════════════════════════════════════════════════════
#  1. CONFIGURACIÓN GLOBAL
# ═══════════════════════════════════════════════════════════════════════════════

COEF_TOLERANCIA = 0.0001

HOMOLOGACION_PROCESOS = {
    "ENSA":   "ENSAMBLE",  "ENSAM":  "ENSAMBLE",  "ENSAMB": "ENSAMBLE",
    "SOLD":   "SOLDADURA", "SOLDA":  "SOLDADURA",
    "EMPQ":   "EMPAQUE",   "EMPA":   "EMPAQUE",   "EMPAQ":  "EMPAQUE",
    "CORT":   "CORTE",     "CORTE":  "CORTE",
    "PINT":   "PINTURA",   "PINTU":  "PINTURA",
    "TAPI":   "TAPIZADO",  "TAPIZ":  "TAPIZADO",
    "COST":   "COSTURA",   "COSTU":  "COSTURA",
    "LAMI":   "LAMINADO",  "LAMIN":  "LAMINADO",
    "MAQUI":  "MAQUINADO", "MECAN":  "MECANIZADO",
    "TRAT":   "TRATAMIENTO","TRATA": "TRATAMIENTO",
    "TROQUE": "TROQUELADO","TROQ":   "TROQUELADO",
    "DSGR":   "DISEÑO",    "PREP":   "PREPARACION","PREPA": "PREPARACION",
    "TERM":   "TERMINADO", "TERMI":  "TERMINADO",
    "FORM":   "FORMADO",   "FORMA":  "FORMADO",
    "TORNI":  "TORNILLERIA","DOBLA": "DOBLADO",
}

COLOR = {
    "OK":             "C6EFCE", "SOLO_ANTIGUO":   "FFEB9C",
    "SOLO_NUEVO":     "FFEB9C", "DIF_PROCESO":    "FFC7CE",
    "DIF_COEF":       "FFC7CE", "DIF_AMBOS":      "FFC7CE",
    "ENCABEZADO":     "2F4F8F", "RESUMEN_TITULO": "1F3A6B",
    "RESUMEN_OK":     "70AD47", "RESUMEN_WARN":   "FFB900",
    "RESUMEN_ERROR":  "C00000",
}

_FB = Font(bold=True, color="FFFFFF", name="Calibri", size=11)
_FN = Font(name="Calibri", size=10)
_FBD = Font(bold=True, name="Calibri", size=10)


# ═══════════════════════════════════════════════════════════════════════════════
#  2. UTILIDADES
# ═══════════════════════════════════════════════════════════════════════════════

def _norm(v):
    if v is None or (isinstance(v, float) and v != v): return ""
    return str(v).strip().upper()

def homologar(p):
    p = _norm(p)
    if not p: return ""
    if p in HOMOLOGACION_PROCESOS: return HOMOLOGACION_PROCESOS[p]
    for k, e in HOMOLOGACION_PROCESOS.items():
        if k in p: return e
    return p

def a_float(v):
    try: return float(str(v).replace(",", ".").strip())
    except: return float("nan")

def _fill(hex_c): return PatternFill("solid", start_color=hex_c, fgColor=hex_c)


# ═══════════════════════════════════════════════════════════════════════════════
#  3. PARSEO SIM
# ═══════════════════════════════════════════════════════════════════════════════

def _hdr_sim(df):
    for i, row in df.iterrows():
        vals = {str(v).strip().lower() for v in row if pd.notna(v)}
        if {"padre", "mp", "proceso"}.issubset(vals) and any("coef" in v or "consumo" in v for v in vals):
            return i
    raise ValueError("SIM: No se encontró fila de encabezados.\nSe requieren: Padre, MP, Proceso, Coef/Consumo.")

def _map_sim(hrow):
    low = {i: str(v).strip().lower() for i, v in hrow.items() if pd.notna(v)}
    def b(*pats):
        for i, h in low.items():
            for p in pats:
                if re.search(p, h): return i
        return None
    ip = b(r"\bpadre\b")
    im = b(r"^mp$", r"\bmp\b", r"materia.?prima")
    ir = b(r"\bproceso\b")
    # Priorizar "Consumo" porque siempre está completo; Coef CF solo en primera MP
    ic = b(r"^consumo$") or b(r"\bcoef\b", r"\bcoef")
    miss = [n for n, v in [("Padre",ip),("MP",im),("Proceso",ir),("Coef/Consumo",ic)] if v is None]
    if miss: raise ValueError(f"SIM: Columnas no encontradas: {', '.join(miss)}\nDetectadas: {list(low.values())}")
    return ip, im, ir, ic

def parsear_sim(ruta):
    df = pd.read_excel(ruta, header=None, dtype=str)
    fh = _hdr_sim(df)
    ip, im, ir, ic = _map_sim(df.iloc[fh])
    recs, padre = [], None
    for _, row in df.iloc[fh+1:].iterrows():
        p = _norm(row.get(ip)); m = _norm(row.get(im))
        if p: padre = p
        if m and padre:
            recs.append({"Padre": padre, "MP": m,
                         "Proceso_old": homologar(row.get(ir)),
                         "Coef_old": a_float(row.get(ic))})
    if not recs: raise ValueError("SIM: No se generaron registros.")
    return pd.DataFrame(recs, columns=["Padre","MP","Proceso_old","Coef_old"])


# ═══════════════════════════════════════════════════════════════════════════════
#  4. PARSEO EP
# ═══════════════════════════════════════════════════════════════════════════════

def _hdr_ep(df):
    for i, row in df.iterrows():
        vals = [str(v).strip().lower() for v in row if pd.notna(v)]
        has_pa = any(re.search(r"código antiguo padre|codigo antiguo padre", v) for v in vals)
        has_ca = any(re.search(r"^código antiguo$|^codigo antiguo$", v) for v in vals)
        has_ref = any(re.search(r"proceso|coef|coeficiente", v) for v in vals)
        if has_pa and has_ca and has_ref: return i
        # fallback
        has_niv = any(v == "nivel" for v in vals)
        has_itm = any(v in ("ítem","item") for v in vals)
        if has_niv and has_itm and has_ca: return i
    raise ValueError("EP: No se encontró fila de encabezados.\nSe requieren: Nivel, Código antiguo padre, Código antiguo, Proceso, Coef.")

def _map_ep(hrow):
    low = {i: str(v).strip().lower() for i, v in hrow.items() if pd.notna(v)}
    def b(*pats):
        for i, h in low.items():
            for p in pats:
                if re.search(p, h): return i
        return None
    in_ = b(r"^nivel$")
    iit = b(r"^ítem$", r"^item$")
    ipa = b(r"código antiguo padre|codigo antiguo padre")
    # Código antiguo SIN "padre"
    ica = None
    for i, h in low.items():
        if re.search(r"código antiguo|codigo antiguo", h) and "padre" not in h:
            ica = i; break
    ipr = b(r"^proceso$")
    ico = b(r"^coef$", r"^coeficiente$") or b(r"\bcoef\b")
    miss = [n for n, v in [("Nivel",in_),("Código antiguo padre",ipa),
                             ("Código antiguo",ica),("Proceso",ipr),("Coef",ico)] if v is None]
    if miss: raise ValueError(f"EP: Columnas no encontradas: {', '.join(miss)}\nDetectadas: {[v for v in low.values() if v][:25]}")
    return {"nivel":in_,"item":iit,"padre_ant":ipa,"cod_ant":ica,"proceso":ipr,"coef":ico}

def parsear_ep(ruta):
    df = pd.read_excel(ruta, header=None, dtype=str)
    fh = _hdr_ep(df)
    m = _map_ep(df.iloc[fh])
    recs, padre = [], None
    for _, row in df.iloc[fh+1:].iterrows():
        nivel     = row.get(m["nivel"])
        padre_ant = _norm(row.get(m["padre_ant"]))
        cod_ant   = _norm(row.get(m["cod_ant"]))
        proceso   = _norm(row.get(m["proceso"]))
        coef      = row.get(m["coef"])
        # Actualizar padre cuando hay Nivel explícito
        if pd.notna(nivel) and str(nivel).strip() not in ("", "nan") and padre_ant:
            padre = padre_ant
        # Registrar MP
        if cod_ant and padre:
            recs.append({"Padre": padre, "MP": cod_ant,
                         "Proceso_new": proceso, "Coef_new": a_float(coef)})
    if not recs: raise ValueError("EP: No se generaron registros.")
    return pd.DataFrame(recs, columns=["Padre","MP","Proceso_new","Coef_new"])


# ═══════════════════════════════════════════════════════════════════════════════
#  5. VALIDACIONES
# ═══════════════════════════════════════════════════════════════════════════════

def validar_df(df, nombre):
    adv = []
    cp = "Proceso_old" if "Proceso_old" in df.columns else "Proceso_new"
    cc = "Coef_old"    if "Coef_old"    in df.columns else "Coef_new"
    nd = df.duplicated(subset=["Padre","MP"], keep=False).sum()
    if nd: adv.append(f"⚠ {nombre}: {nd} filas con clave duplicada (Padre+MP). Se conserva la primera.")
    nc = pd.to_numeric(df[cc], errors="coerce").isna().sum()
    if nc: adv.append(f"⚠ {nombre}: {nc} registros con coeficiente nulo o no numérico.")
    np_ = (df[cp] == "").sum()
    if np_: adv.append(f"⚠ {nombre}: {np_} registros sin proceso definido.")
    return adv


# ═══════════════════════════════════════════════════════════════════════════════
#  6. COMPARACIÓN
# ═══════════════════════════════════════════════════════════════════════════════

def _estado(row):
    if pd.isna(row.get("_old")): return "Solo en ERP Nuevo"
    if pd.isna(row.get("_new")): return "Solo en ERP Antiguo"
    dp = row["Proceso_old"] != row["Proceso_new"]
    co, cn = row["Coef_old"], row["Coef_new"]
    nan_c = (co != co) or (cn != cn)
    dc = nan_c or abs(float(co) - float(cn)) >= COEF_TOLERANCIA
    if dp and dc: return "Diferencia en Proceso y Coeficiente"
    if dp:        return "Diferencia en Proceso"
    if dc:        return "Diferencia en Coeficiente"
    return "OK"

_ORD = {"Diferencia en Proceso y Coeficiente":0,"Diferencia en Proceso":1,
        "Diferencia en Coeficiente":2,"Solo en ERP Antiguo":3,"Solo en ERP Nuevo":4,"OK":5}

def comparar_erps(sim, ep):
    sim = sim.drop_duplicates(["Padre","MP"], keep="first").copy()
    ep  = ep.drop_duplicates( ["Padre","MP"], keep="first").copy()
    sim["_old"] = True; ep["_new"] = True
    mg = pd.merge(sim, ep, on=["Padre","MP"], how="outer")
    mg["Proceso_old"] = mg["Proceso_old"].fillna("")
    mg["Proceso_new"] = mg["Proceso_new"].fillna("")
    mg["Estado"] = mg.apply(_estado, axis=1)
    res = mg[["Padre","MP","Proceso_old","Proceso_new","Coef_old","Coef_new","Estado"]].copy()
    res["_o"] = res["Estado"].map(_ORD).fillna(9)
    res = res.sort_values(["_o","Padre","MP"]).drop(columns=["_o"]).reset_index(drop=True)
    total = len(res); cnt = res["Estado"].value_counts().to_dict(); ok = cnt.get("OK",0)
    return res, {"total":total,"ok":ok,"pct_ok":round(ok/total*100,1) if total else 0.0,
                 "conteos":cnt,"total_sim":len(sim),"total_ep":len(ep)}


# ═══════════════════════════════════════════════════════════════════════════════
#  7. EXPORTAR EXCEL
# ═══════════════════════════════════════════════════════════════════════════════

def _ce(e): return {"OK":COLOR["OK"],"Solo en ERP Antiguo":COLOR["SOLO_ANTIGUO"],
    "Solo en ERP Nuevo":COLOR["SOLO_NUEVO"],"Diferencia en Proceso":COLOR["DIF_PROCESO"],
    "Diferencia en Coeficiente":COLOR["DIF_COEF"],
    "Diferencia en Proceso y Coeficiente":COLOR["DIF_AMBOS"]}.get(e,"FFFFFF")

def exportar_excel(res, stats, advertencias, ruta):
    wb = Workbook()
    ws = wb.active; ws.title = "Comparación"
    COLS = ["Padre","MP","Proceso_old","Proceso_new","Coef_old","Coef_new","Estado"]
    ANCH = [20,18,22,22,13,13,36]
    for ci,(h,w) in enumerate(zip(COLS,ANCH),1):
        c = ws.cell(row=1,column=ci,value=h)
        c.font=_FB; c.fill=_fill(COLOR["ENCABEZADO"])
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        ws.column_dimensions[get_column_letter(ci)].width=w
    ws.row_dimensions[1].height=28
    for ri,row in res.iterrows():
        er=ri+2; bg=_fill(_ce(row["Estado"]))
        vals=[row["Padre"],row["MP"],row["Proceso_old"],row["Proceso_new"],
              None if pd.isna(row["Coef_old"]) else float(row["Coef_old"]),
              None if pd.isna(row["Coef_new"]) else float(row["Coef_new"]),row["Estado"]]
        for ci,val in enumerate(vals,1):
            c=ws.cell(row=er,column=ci,value=val)
            c.fill=bg; c.font=_FN; c.alignment=Alignment(vertical="center")
            if ci in (5,6) and val is not None: c.number_format="#,##0.0000"
    ws.auto_filter.ref=f"A1:{get_column_letter(len(COLS))}1"; ws.freeze_panes="A2"

    ws2=wb.create_sheet("Resumen")
    ws2.column_dimensions["A"].width=42; ws2.column_dimensions["B"].width=18
    def fr(f,label,val,bg=None):
        c1=ws2.cell(row=f,column=1,value=label); c2=ws2.cell(row=f,column=2,value=val)
        c1.font=_FBD; c2.font=_FN; c2.alignment=Alignment(horizontal="center")
        if bg: c1.fill=c2.fill=_fill(bg)
    t=ws2.cell(row=1,column=1,value="RESUMEN – COMPARACIÓN ERP SIM vs EP")
    t.font=Font(bold=True,color="FFFFFF",name="Calibri",size=13)
    t.fill=_fill(COLOR["RESUMEN_TITULO"]); ws2.cell(row=1,column=2).fill=_fill(COLOR["RESUMEN_TITULO"])
    ws2.row_dimensions[1].height=28
    fr(2,"Total registros comparados",stats["total"])
    fr(3,"Registros ERP Antiguo (SIM)",stats["total_sim"])
    fr(4,"Registros ERP Nuevo (EP)",stats["total_ep"])
    fr(5,"Coincidencias exactas (OK)",stats["ok"],COLOR["RESUMEN_OK"])
    fr(6,"% Coincidencia",f"{stats['pct_ok']}%",COLOR["RESUMEN_OK"])
    f=8; ws2.cell(row=f,column=1,value="DETALLE POR TIPO DE DIFERENCIA").font=_FBD; f+=1
    for estado,n in sorted(stats["conteos"].items()):
        if estado=="OK": continue
        bg=COLOR["RESUMEN_WARN"] if "Solo" in estado else COLOR["RESUMEN_ERROR"]
        fr(f,estado,n,bg); f+=1
    if advertencias:
        f+=1
        ws2.cell(row=f,column=1,value="ADVERTENCIAS DE CALIDAD").font=Font(bold=True,color="C00000",name="Calibri",size=11)
        f+=1
        for adv in advertencias:
            c=ws2.cell(row=f,column=1,value=adv)
            c.font=Font(name="Calibri",size=9,italic=True)
            ws2.merge_cells(f"A{f}:B{f}"); f+=1

    ws3=wb.create_sheet("Leyenda")
    ws3.column_dimensions["A"].width=40; ws3.column_dimensions["B"].width=14
    ley=[("Estado","Color",None),("OK – exactamente igual","🟢 Verde",COLOR["OK"]),
         ("Solo en ERP Antiguo – falta en EP","🟡 Amarillo",COLOR["SOLO_ANTIGUO"]),
         ("Solo en ERP Nuevo – falta en SIM","🟡 Amarillo",COLOR["SOLO_NUEVO"]),
         ("Diferencia en Proceso","🔴 Rojo",COLOR["DIF_PROCESO"]),
         ("Diferencia en Coeficiente","🔴 Rojo",COLOR["DIF_COEF"]),
         ("Diferencia en Proceso y Coeficiente","🔴 Rojo",COLOR["DIF_AMBOS"])]
    for ri,(e,ct,bg) in enumerate(ley,1):
        c1=ws3.cell(row=ri,column=1,value=e); c2=ws3.cell(row=ri,column=2,value=ct)
        if ri==1: c1.font=c2.font=_FB; c1.fill=c2.fill=_fill(COLOR["ENCABEZADO"])
        elif bg:  c1.fill=c2.fill=_fill(bg); c1.font=c2.font=_FN
        ws3.row_dimensions[ri].height=20
    wb.save(ruta)


# ═══════════════════════════════════════════════════════════════════════════════
#  8. INTERFAZ TKINTER
# ═══════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    BG="  #F0F4F8"; AZUL="#2F4F8F"; VERDE="#2F7D2F"

    def __init__(self):
        super().__init__()
        self.title("Comparador ERP  –  SIM vs EP  v2.0")
        self.geometry("780x640"); self.minsize(700,560)
        self.configure(bg="#F0F4F8")
        self._sim=tk.StringVar(); self._ep=tk.StringVar()
        self._out=tk.StringVar()
        self._msg=tk.StringVar(value="Listo. Carga los dos archivos y haz clic en Comparar.")
        self._build(); self._centrar()

    def _build(self):
        hdr=tk.Frame(self,bg="#2F4F8F",pady=16); hdr.pack(fill="x")
        tk.Label(hdr,text="⚙  COMPARADOR ERP",font=("Calibri",20,"bold"),bg="#2F4F8F",fg="white").pack()
        tk.Label(hdr,text="ERP Antiguo (SIM)  ←→  ERP Nuevo (EP)",font=("Calibri",10),bg="#2F4F8F",fg="#BDD0F0").pack()
        body=tk.Frame(self,bg="#F0F4F8",padx=30,pady=18); body.pack(fill="both",expand=True)
        body.columnconfigure(1,weight=1)
        self._fila(body,0,"📂  ERP Antiguo (SIM):",self._sim,self._sel_sim)
        self._fila(body,1,"📂  ERP Nuevo (EP):",self._ep,self._sel_ep)
        self._fila(body,2,"💾  Guardar resultado:",self._out,self._sel_out,salida=True)
        tk.Frame(body,height=2,bg="#CBD5E0").grid(row=3,column=0,columnspan=3,sticky="ew",pady=(16,12))
        tk.Button(body,text="▶   COMPARAR AHORA",font=("Calibri",13,"bold"),
                  bg="#2F7D2F",fg="white",activebackground="#1F5C1F",
                  relief="flat",padx=26,pady=11,cursor="hand2",command=self._lanzar)\
            .grid(row=4,column=0,columnspan=3,pady=(0,10))
        self._bar=ttk.Progressbar(body,mode="indeterminate",length=560)
        self._bar.grid(row=5,column=0,columnspan=3,sticky="ew",pady=(0,8))
        tk.Label(body,textvariable=self._msg,font=("Calibri",9,"italic"),
                 bg="#F0F4F8",fg="#4A5568",wraplength=680,justify="left")\
            .grid(row=6,column=0,columnspan=3,sticky="w")
        lf=tk.LabelFrame(body,text=" Registro de proceso ",bg="#F0F4F8",font=("Calibri",9,"bold"),fg="#4A5568")
        lf.grid(row=7,column=0,columnspan=3,sticky="nsew",pady=(12,0)); body.rowconfigure(7,weight=1)
        self._log=tk.Text(lf,height=10,font=("Consolas",9),bg="#1A202C",fg="#A0AEC0",relief="flat",state="disabled",wrap="word")
        sb=ttk.Scrollbar(lf,command=self._log.yview); self._log.configure(yscrollcommand=sb.set)
        self._log.pack(side="left",fill="both",expand=True,padx=(4,0),pady=4)
        sb.pack(side="right",fill="y",pady=4)
        pie=tk.Frame(self,bg="#E2E8F0",pady=6); pie.pack(fill="x",side="bottom")
        tk.Label(pie,text="Tolerancia coeficientes: ±0.0001  |  Homologación automática de procesos  |  v2.0",
                 font=("Calibri",8),bg="#E2E8F0",fg="#718096").pack()

    def _fila(self,parent,row,label,var,cmd,salida=False):
        tk.Label(parent,text=label,font=("Calibri",10,"bold"),bg="#F0F4F8",fg="#2D3748")\
            .grid(row=row,column=0,sticky="w",pady=7)
        tk.Entry(parent,textvariable=var,font=("Calibri",9),bg="white",relief="solid",bd=1,width=46)\
            .grid(row=row,column=1,padx=(10,8),sticky="ew")
        tk.Button(parent,text="Guardar como…" if salida else "Examinar…",
                  font=("Calibri",9),bg="#4A90D9",fg="white",relief="flat",padx=10,cursor="hand2",command=cmd)\
            .grid(row=row,column=2,sticky="ew")

    def _centrar(self):
        self.update_idletasks(); w,h=self.winfo_width(),self.winfo_height()
        self.geometry(f"+{(self.winfo_screenwidth()-w)//2}+{(self.winfo_screenheight()-h)//2}")

    def _sel_sim(self):
        r=filedialog.askopenfilename(title="ERP Antiguo (SIM)",filetypes=[("Excel","*.xlsx *.xls *.xlsm"),("Todos","*.*")])
        if r: self._sim.set(r); self._log_add(f"ERP Antiguo → {os.path.basename(r)}")
    def _sel_ep(self):
        r=filedialog.askopenfilename(title="ERP Nuevo (EP)",filetypes=[("Excel","*.xlsx *.xls *.xlsm"),("Todos","*.*")])
        if r: self._ep.set(r); self._log_add(f"ERP Nuevo   → {os.path.basename(r)}")
    def _sel_out(self):
        r=filedialog.asksaveasfilename(title="Guardar resultado",defaultextension=".xlsx",
            filetypes=[("Excel","*.xlsx")],initialfile="Comparacion_ERP.xlsx")
        if r: self._out.set(r); self._log_add(f"Salida      → {r}")

    def _lanzar(self):
        sim=self._sim.get().strip(); ep=self._ep.get().strip(); out=self._out.get().strip()
        if not sim or not os.path.isfile(sim):
            messagebox.showerror("Archivo faltante","Selecciona el archivo ERP Antiguo (SIM)."); return
        if not ep or not os.path.isfile(ep):
            messagebox.showerror("Archivo faltante","Selecciona el archivo ERP Nuevo (EP)."); return
        if not out:
            messagebox.showerror("Ruta de salida","Indica dónde guardar el resultado."); return
        self._bar.start(10); self._msg.set("⏳ Procesando… por favor espera.")
        threading.Thread(target=self._run,args=(sim,ep,out),daemon=True).start()

    def _run(self,sim_path,ep_path,out_path):
        advertencias=[]
        try:
            self._log_add("── Leyendo ERP Antiguo (SIM)…")
            df_sim=parsear_sim(sim_path); self._log_add(f"   ✓ {len(df_sim):,} registros.")
            adv=validar_df(df_sim,"SIM"); advertencias.extend(adv)
            for a in adv: self._log_add(a)

            self._log_add("── Leyendo ERP Nuevo (EP)…")
            df_ep=parsear_ep(ep_path); self._log_add(f"   ✓ {len(df_ep):,} registros.")
            adv=validar_df(df_ep,"EP"); advertencias.extend(adv)
            for a in adv: self._log_add(a)

            self._log_add("── Comparando (merge OUTER por Padre + MP)…")
            df_res,stats=comparar_erps(df_sim,df_ep)

            self._log_add("── Generando Excel de auditoría…")
            exportar_excel(df_res,stats,advertencias,out_path)

            self._log_add("─"*58)
            self._log_add("✅  COMPARACIÓN COMPLETADA")
            self._log_add(f"    Total registros  : {stats['total']:,}")
            self._log_add(f"    Coincidencias OK : {stats['ok']:,}  ({stats['pct_ok']}%)")
            for estado,n in sorted(stats["conteos"].items()):
                if estado!="OK": self._log_add(f"    {estado:<44}: {n:,}")
            self._log_add(f"    Archivo          : {out_path}")
            self._msg.set(f"✅ {stats['total']:,} registros  |  {stats['ok']:,} OK ({stats['pct_ok']}%)  |  {os.path.basename(out_path)}")
            messagebox.showinfo("Comparación exitosa ✅",
                f"Proceso completado.\n\n"
                f"  Total registros:          {stats['total']:>8,}\n"
                f"  Coincidencias OK:         {stats['ok']:>8,}  ({stats['pct_ok']}%)\n"
                f"  Diferencias / faltantes:  {stats['total']-stats['ok']:>5,}\n\n"
                f"Guardado en:\n{out_path}")
            if os.name=="nt":
                carpeta=os.path.dirname(os.path.abspath(out_path))
                self.after(400,lambda: os.startfile(carpeta))
        except Exception as exc:
            err=str(exc); self._log_add(f"❌ ERROR: {err}")
            self._msg.set(f"❌ {err}"); messagebox.showerror("Error",err)
        finally:
            self._bar.stop()

    def _log_add(self,texto):
        def _ins():
            self._log.configure(state="normal"); self._log.insert("end",texto+"\n")
            self._log.see("end"); self._log.configure(state="disabled")
        self.after(0,_ins)


# ═══════════════════════════════════════════════════════════════════════════════
#  9. PUNTO DE ENTRADA
# ═══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    App().mainloop()
