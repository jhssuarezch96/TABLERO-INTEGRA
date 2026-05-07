"""
╔══════════════════════════════════════════════════════════════════════════════╗

║          COMPARADOR ERP  –  SIM (Fuente de verdad)  vs  Integra (Nuevo ERP)         ║
║          Versión 4.0  |  5 dimensiones  |  Integra debe igualar al SIM          ║
╚══════════════════════════════════════════════════════════════════════════════╝

REGLA FUNDAMENTAL:
  El SIM (Excel antiguo) es la fuente de verdad. No se modifica.
  El EP (nuevo ERP) debe replicar exactamente al SIM en 5 dimensiones:
    1. Existencia de MP   → MP del SIM debe existir en Integra
    2. Proceso            → SIM col K/F homologado == Integra col L/K
    3. Coeficiente        → SIM col J == Integra col Q (±0.0001)
    4. Unidad de medida   → SIM col H convertida == Integra col N
    5. Sección siguiente  → SIM Transforma homologado == Integra Transforma

Instrucciones:
    python erp_comparador.py
    pip install pandas openpyxl
"""

import os, re, threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
from openpyxl.utils import get_column_letter


# ═══════════════════════════════════════════════════════════════════════════════

#  CONFIGURACIÓN
=======
#  1. CONFIGURACIÓN GLOBAL
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
# ═══════════════════════════════════════════════════════════════════════════════

COEF_TOLERANCIA = 0.0001


# Proceso SIM (abrev.) → nombre estándar EP
HOMOLOGACION_PROCESO = {
    "ENSA":"ENSAMBLE",    "ENSAM":"ENSAMBLE",  "ENSAMB":"ENSAMBLE",
    "SOLD":"SOLDADURA",   "SOLDA":"SOLDADURA",
    "EMPQ":"EMPAQUE",     "EMPA":"EMPAQUE",    "EMPAQ":"EMPAQUE",
    "MECA":"MECANIZADO",  "MECAN":"MECANIZADO","MAQUI":"MAQUINADO",
    "CERR":"TROQUELADO, CERRAJERIA",
    "TROQUE":"TROQUELADO, CERRAJERIA","TROQ":"TROQUELADO, CERRAJERIA",
    "LASE":"CORTE LASER", "LASER":"CORTE LASER",
    "CORT":"CORTE",       "PINT":"PINTURA",    "PINTU":"PINTURA",
    "TAPI":"TAPICERIA",   "TAPIZ":"TAPICERIA",
    "COST":"COSTURA",     "COSTU":"COSTURA",
    "LAMI":"LAMINADO",    "LAMIN":"LAMINADO",
    "TRAT":"TRATAMIENTO", "TRATA":"TRATAMIENTO",
    "DSGR":"DISENO GRAFICO","DISE":"DISENO ELECTRONICO",
    "PREP":"PREPARACION", "PREPA":"PREPARACION",
    "TERM":"TERMINADO",   "FORM":"FORMADO",
    "DOBLA":"DOBLADO",    "TORNI":"TORNILLERIA",
}

# Transforma SIM (abrev.) → nombre estándar EP
# Mismo mapa — Transforma usa las mismas abreviaturas de proceso
HOMOLOGACION_TRANSFORMA = HOMOLOGACION_PROCESO.copy()

# Unidad de medida SIM → EP
UD_MAP = {
    "KG":  "KILOGRAMO",
    "UND": "UNIDAD",
    "M":   "METRO",
    "M2":  "METRO CUADRADO",
    "PAR": "JUEGO",
    "JGO": "JUEGO",
    "LT":  "LITRO",
    "GL":  "GALON",
    "TAPI":"TAPICERIA",
}
# ═══════════════════════════════════════════════════════════════════════════════
#  CLASIFICADOR DE GRUPO MP  (por descripción)
#  Reglas confirmadas — el resto va a 104-COMPLEMENTOS DE ENSAMBLE
# ═══════════════════════════════════════════════════════════════════════════════

# Lista completa de grupos Integra: número → nombre
GRUPOS_INTEGRA = {
    1:"LAMINAS", 2:"TUBOS", 3:"ACEROS", 4:"HIERRO", 5:"ACERO FUNDIDO",
    6:"PLATINAS", 7:"ALUMINIO", 8:"ANGULOS", 9:"ALAMBRES", 10:"TORNILLOS",
    11:"TUERCAS", 12:"ARANDELAS", 13:"GUAZAS", 14:"CHAVETAS", 15:"RODAMIENTOS",
    16:"BALINERAS", 17:"CONOS", 18:"CUNAS", 19:"TOPES", 20:"BUJES",
    21:"BANDA", 22:"ABRAZADERAS", 23:"MANGUERAS", 24:"PERNO", 25:"PINES",
    26:"BRONCE", 27:"ANILLOS", 28:"BALINES", 29:"RETENES", 30:"SELLOS",
    31:"REMACHES", 32:"ELECTRICOS", 33:"TELAS BONDEADAS", 34:"TELAS SIN BONDEAR",
    35:"VINILOS SIN BONDEO", 36:"VINILOS BONDEADOS", 37:"CUEROS", 38:"VIVOS",
    39:"TAPETES", 40:"LONAS", 41:"PERFILES", 42:"HILOS", 43:"CREMALLERAS",
    44:"STICKER", 45:"MARQUILLAS", 46:"GASES", 47:"LUBRICANTES", 48:"ACEITES",
    49:"GRASAS", 50:"FILTROS", 52:"COMBUSTIBLES", 53:"PEGANTE", 54:"SELLANTE",
    55:"PINTURAS", 56:"POLIURETANO", 57:"PIEZAS PLASTICAS", 58:"PLASTICOS",
    59:"CAUCHOS", 60:"POLIMERO", 61:"QUIMICOS", 62:"RESORTES", 63:"TINTAS",
    64:"MINERAL", 65:"PAPEL", 66:"MADERA", 67:"GRAPAS", 68:"VIDRIOS",
    69:"CAFETERIA", 70:"PAPELERIA", 71:"ACDR", 72:"ASEO", 73:"SSP",
    74:"MECANIMOS", 75:"EJES", 76:"CKD", 77:"VELCRO", 78:"COBRE",
    79:"REPUESTO", 80:"HERRAMIENTAS", 81:"ELEMENTOS PARA TAPICERIA",
    82:"ARMADURA", 83:"LIENZO", 84:"TEXTILES", 86:"INSUMOS", 87:"CARTON",
    88:"EPP", 89:"DOTACION", 90:"SUMINISTROS", 91:"FORROS", 92:"HERRAMENTALES",
    93:"ABRASIVOS", 94:"ESPUMAS", 95:"ABOLLONADOS", 96:"CONCORDE INTERNATIONAL",
    97:"MAZDA", 98:"DOMETAL", 99:"ESPUMLATEX", 100:"CORDON",
    101:"MANTENIMIENTO", 102:"MATERIAL EN CONTROL ADUANERO",
    103:"SERVICIO-TERCEROS", 104:"COMPLEMENTOS DE ENSAMBLE", 105:"ACRILICOS",
    106:"COLCHONES", 107:"SENALIZACION", 108:"FORMICA", 109:"WASA",
    110:"GUIAS - MANUALES", 111:"RODOS - RUEDAS", 112:"TAPICERIA",
    113:"PRODUCTO TERMINADO", 114:"HIDRAULICOS", 115:"TAPONES",
    116:"PRODUCTO EN PROCESO", 117:"DISOLVENTES", 118:"PEDALES",
    119:"BANDEJAS", 120:"ADHESIVO",
}

# Reglas de clasificación: (palabras_clave, numero_grupo)
# Orden importa — se evalúa de arriba hacia abajo, primera coincidencia gana
REGLAS_GRUPO = [
    (["LAMINA", "LÁMINA", "CHAPA", "COLD ROLLED", "HOT ROLLED", "PLANCHA", "PLATINA"], 1),   # LAMINAS
    (["TUBO", "TUBERIA", "TUBERÍA"],                                                    2),   # TUBOS
    (["TELA", "VINILO", "FORRO", "ESPUMA", "FOAM", "CUERO", "TELA BOND",
      "ABOLLONADO", "LONA", "TAPETE", "VIVO ", "HILO", "VELCRO"],                     112),  # TAPICERIA
]
GRUPO_DEFAULT = 104  # COMPLEMENTOS DE ENSAMBLE

def clasificar_grupo(descripcion: str) -> tuple[int, str]:
    """
    Dado el nombre/descripción de una MP, retorna (numero_grupo, nombre_grupo).
    Aplica reglas en orden de prioridad; si ninguna coincide: 104-COMPLEMENTOS.
    """
    desc = descripcion.upper()
    for palabras, num_grupo in REGLAS_GRUPO:
        if any(kw in desc for kw in palabras):
            return num_grupo, GRUPOS_INTEGRA[num_grupo]
    return GRUPO_DEFAULT, GRUPOS_INTEGRA[GRUPO_DEFAULT]



# Colores Excel
C = {
    "OK":       "C6EFCE", "DIF":    "FFC7CE",
    "WARN":     "FFEB9C", "GRIS":   "F2F2F2",
    "HDR":      "2F4F8F", "HDR2":   "1F3A6B", "HDR3": "3B6EA5",
    "OK_D":     "70AD47", "DIF_D":  "C00000", "WARN_D":"B8860B",
    "NEUTRO":   "D9E1F2",
}

def _F(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, name="Calibri", size=size)
def _fill(h): return PatternFill("solid", start_color=h, fgColor=h)
def _b():
    s = Side(style="thin", color="8EA9C1")
    return Border(left=s, right=s, top=s, bottom=s)


# ═══════════════════════════════════════════════════════════════════════════════
#  UTILIDADES
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
# ═══════════════════════════════════════════════════════════════════════════════

def _norm(v):
    if v is None or (isinstance(v, float) and v != v): return ""
    return str(v).strip().upper()


def _hom(v, mapa):
    p = _norm(v)
    if not p: return ""
    if p in mapa: return mapa[p]
    for k, e in mapa.items():
        if k in p: return e
    return p

def _float(v):
    try: return float(str(v).replace(",", ".").strip())
    except: return float("nan")

def _ud(v):
    """Convierte abreviatura SIM a nombre completo EP."""
    p = _norm(v)
    return UD_MAP.get(p, p)

def pct(n, d): return round(n / d * 100, 2) if d else 0.0


# ═══════════════════════════════════════════════════════════════════════════════
#  PARSEO SIM  (fuente de verdad — 5 campos por registro)
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
# ═══════════════════════════════════════════════════════════════════════════════

def _hdr_sim(df):
    for i, row in df.iterrows():
        vals = {str(v).strip().lower() for v in row if pd.notna(v)}

        if {"padre","mp","proceso"}.issubset(vals) and any("coef" in v or "consumo" in v for v in vals):
            return i
    raise ValueError("SIM: No se encontró encabezado. Requiere: Padre, MP, Proceso, Coef/Consumo.")

def _map_sim(hrow):
    low = {i: str(v).strip().lower() for i, v in hrow.items() if pd.notna(v)}
    def b(*pp):
        for i,h in low.items():
            for p in pp:
                if re.search(p,h): return i
        return None
    ip   = b(r"\bpadre\b")                              # col C → padre
    im   = b(r"^mp$", r"\bmp\b", r"materia.?prima")    # col D → código MP
    ir   = b(r"\bproceso\b")                            # col K → proceso pieza (primario)
    irsp = b(r"subprod", r"proceso.*sub", r"^f$")         # col F → proceso subproducto
    iud  = b(r"^cortes$", r"^h$", r"unidad.*medida")      # col H → unidad de piezas
    inum = b(r"^g$", r"num.*piez", r"cantidad")           # col G → número de piezas
    ic   = b(r"consumo total") or b(r"^j$") or b(r"^consumo$") or b(r"\bcoef\b")  # col J → coef total
    itr  = b(r"^transforma$", r"transforma")              # transforma / sección siguiente
    miss = [n for n,v in [("Padre",ip),("MP",im),("Proceso Pieza (K)",ir),("Coef Total (J)",ic)] if v is None]
    if miss: raise ValueError(f"SIM: Columnas faltantes: {', '.join(miss)}")
    return ip, im, ir, irsp, iud, inum, ic, itr
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550

def parsear_sim(ruta):
    df = pd.read_excel(ruta, header=None, dtype=str)
    fh = _hdr_sim(df)

    ip, im, ir, irsp, iud, inum, ic, itr = _map_sim(df.iloc[fh])
=======
    ip, im, ir, ic = _map_sim(df.iloc[fh])
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
    recs, padre = [], None
    for _, row in df.iloc[fh+1:].iterrows():
        p = _norm(row.get(ip)); m = _norm(row.get(im))
        if p: padre = p
        if m and padre:

            recs.append({
                "Padre":       padre,
                "MP":          m,
                "Proceso_s":   _hom(row.get(ir),   HOMOLOGACION_PROCESO),    # col K
                "ProcesoSP_s": _hom(row.get(irsp), HOMOLOGACION_PROCESO) if irsp else "",  # col F
                "UD_s":        _ud(row.get(iud))   if iud  else "",           # col H
                "NumPiezas_s": _float(row.get(inum)) if inum else float("nan"),# col G
                "Coef_s":      _float(row.get(ic)),                           # col J
                "Trans_s":     _hom(row.get(itr),  HOMOLOGACION_TRANSFORMA) if itr else "",
                "Desc_s":      _norm(row.get(4)) if 4 in df.columns else "",  # col E descripción
            })
    if not recs: raise ValueError("SIM: Sin registros válidos.")
    return pd.DataFrame(recs)


# ═══════════════════════════════════════════════════════════════════════════════
#  PARSEO EP  (debe igualar al SIM)
=======
            recs.append({"Padre": padre, "MP": m,
                         "Proceso_old": homologar(row.get(ir)),
                         "Coef_old": a_float(row.get(ic))})
    if not recs: raise ValueError("SIM: No se generaron registros.")
    return pd.DataFrame(recs, columns=["Padre","MP","Proceso_old","Coef_old"])


# ═══════════════════════════════════════════════════════════════════════════════
#  4. PARSEO EP
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
# ═══════════════════════════════════════════════════════════════════════════════

def _hdr_ep(df):
    for i, row in df.iterrows():
        vals = [str(v).strip().lower() for v in row if pd.notna(v)]
        has_pa = any(re.search(r"código antiguo padre|codigo antiguo padre", v) for v in vals)
        has_ca = any(re.search(r"^código antiguo$|^codigo antiguo$", v) for v in vals)

        if has_pa and has_ca: return i
        if any(v=="nivel" for v in vals) and any(v in("ítem","item") for v in vals) and has_ca: return i
    raise ValueError("EP: No se encontró encabezado.")

def _map_ep(hrow):
    low = {i: str(v).strip().lower() for i, v in hrow.items() if pd.notna(v)}
    def b(*pp):
        for i,h in low.items():
            for p in pp:
                if re.search(p,h): return i
        return None
    in_  = b(r"^nivel$")
    ipa  = b(r"código antiguo padre|codigo antiguo padre")
    ica  = next((i for i,h in low.items()
                 if re.search(r"código antiguo|codigo antiguo",h) and "padre" not in h), None)
    ipr  = b(r"^proceso$")
    itr  = b(r"^transforma$")
    iud  = b(r"unidad.?medida|unidad")
    ico  = b(r"^coef$", r"^coeficiente$") or b(r"\bcoef\b")
    miss = [n for n,v in [("Nivel",in_),("Cód. antiguo padre",ipa),
                           ("Cód. antiguo",ica),("Proceso",ipr),("Coef",ico)] if v is None]
    if miss: raise ValueError(f"EP: Columnas faltantes: {', '.join(miss)}")
    return {"nivel":in_,"padre_ant":ipa,"cod_ant":ica,"proceso":ipr,
            "transforma":itr,"ud":iud,"coef":ico}
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550

def parsear_ep(ruta):
    df = pd.read_excel(ruta, header=None, dtype=str)
    fh = _hdr_ep(df)
    m = _map_ep(df.iloc[fh])
    recs, padre = [], None
    for _, row in df.iloc[fh+1:].iterrows():

        nivel = row.get(m["nivel"])
        pa    = _norm(row.get(m["padre_ant"]))
        ca    = _norm(row.get(m["cod_ant"]))
        if pd.notna(nivel) and str(nivel).strip() not in ("","nan") and pa:
            padre = pa
        if ca and padre:
            recs.append({
                "Padre":   padre,
                "MP":      ca,
                "Proceso_e": _norm(row.get(m["proceso"])),
                "UD_e":      _norm(row.get(m["ud"])) if m["ud"] else "",
                "Coef_e":    _float(row.get(m["coef"])),
                "Trans_e":   _norm(row.get(m["transforma"])) if m["transforma"] else "",
            })
    if not recs: raise ValueError("EP: Sin registros válidos.")
    return pd.DataFrame(recs)


# ═══════════════════════════════════════════════════════════════════════════════
#  COMPARACIÓN — 5 DIMENSIONES INDEPENDIENTES
#  Regla: SIM es verdad. Todo error indica que EP debe corregirse.
# ═══════════════════════════════════════════════════════════════════════════════

def _st(ok, na=False):
    if na:  return "N/A"
    return "OK" if ok else "ERROR EP"

def comparar(sim, ep):
    sim = sim.drop_duplicates(["Padre","MP"], keep="first").copy()
    ep  = ep.drop_duplicates( ["Padre","MP"], keep="first").copy()
    sim["_s"] = True; ep["_e"] = True

    # LEFT join — universo = registros del SIM
    mg = pd.merge(sim, ep, on=["Padre","MP"], how="left")

    en_ep = mg["_e"].notna()

    # ── Dimensión 1: Existencia ──────────────────────────────────────────────
    mg["En_Integra"]      = en_ep.map({True:"SI", False:"NO"})
    mg["Est_MP"]     = en_ep.map({True:"OK", False:"FALTA EN EP"})

    # ── Dimensión 2: Proceso ─────────────────────────────────────────────────
    mg["Proceso_e"]  = mg["Proceso_e"].fillna("")
    mg["Est_Proceso"]= mg.apply(
        lambda r: "N/A" if not r["_e"]==True
        else ("OK" if r["Proceso_s"]==r["Proceso_e"] else "ERROR EP"), axis=1)

    # ── Dimensión 3: Coeficiente ─────────────────────────────────────────────
    def _est_coef(r):
        if r["_e"] is not True: return "N/A"
        cs, ce = r["Coef_s"], r["Coef_e"]
        if cs!=cs or ce!=ce: return "NULO EN EP"
        return "OK" if abs(float(cs)-float(ce)) < COEF_TOLERANCIA else "ERROR EP"
    mg["Est_Coef"]   = mg.apply(_est_coef, axis=1)
    mg["Diff_Coef"]  = mg.apply(
        lambda r: round(float(r["Coef_e"])-float(r["Coef_s"]),6)
        if r["_e"]==True and r["Coef_s"]==r["Coef_s"] and r["Coef_e"]==r["Coef_e"] else None, axis=1)
    mg["Diff_Coef_Pct"] = mg.apply(
        lambda r: round((float(r["Coef_e"])-float(r["Coef_s"]))/abs(float(r["Coef_s"]))*100,2)
        if r["_e"]==True and r["Coef_s"]==r["Coef_s"] and r["Coef_e"]==r["Coef_e"] and float(r["Coef_s"])!=0 else None, axis=1)

    # ── Dimensión 4: Unidad de medida ────────────────────────────────────────
    mg["UD_e"]       = mg["UD_e"].fillna("")
    mg["Est_UD"]     = mg.apply(
        lambda r: "N/A" if r["_e"] is not True
        else ("VACIA EN EP" if not r["UD_e"]
              else ("OK" if r["UD_s"]==r["UD_e"] else "ERROR EP")), axis=1)

    # ── Dimensión 5: Transforma (Sección siguiente) ──────────────────────────
    mg["Trans_e"]    = mg["Trans_e"].fillna("")
    mg["Est_Trans"]  = mg.apply(
        lambda r: "N/A" if r["_e"] is not True
        else ("OK" if not r["Trans_s"]  # SIM no tiene Transforma = no comparar
              else ("OK" if r["Trans_s"]==r["Trans_e"] else "ERROR EP")), axis=1)

    # ── Grupo sugerido para Integra (por descripción del SIM) ──────────────
    def _grupo(r):
        desc = r.get("Desc_s", "")
        if not desc: return ""
        num, nombre = clasificar_grupo(desc)
        return f"{num} - {nombre}"
    mg["Grupo_sugerido"] = mg.apply(_grupo, axis=1)

    # ── Estado global ────────────────────────────────────────────────────────
    def _global(r):
        if r["Est_MP"] == "FALTA EN EP": return "FALTA EN EP"
        errs = [r["Est_Proceso"],r["Est_Coef"],r["Est_UD"],r["Est_Trans"]]
        if any(e in ("ERROR EP","NULO EN EP","VACIA EN EP") for e in errs): return "ERROR EP"
        return "OK"
    mg["Est_Global"] = mg.apply(_global, axis=1)

    # ── Columnas de salida ───────────────────────────────────────────────────
    cols = ["Padre","MP","En_Integra",
            "Proceso_s","Proceso_e","Est_Proceso",
            "Coef_s","Coef_e","Diff_Coef","Diff_Coef_Pct","Est_Coef",
            "UD_s","UD_e","Est_UD",
            "Trans_s","Trans_e","Est_Trans",
            "Grupo_sugerido",
            "Est_MP","Est_Global"]

    ord_g = {"FALTA EN EP":0,"ERROR EP":1,"OK":2}
    mg["_o"] = mg["Est_Global"].map(ord_g).fillna(9)
    res = mg.sort_values(["_o","Padre","MP"]).reset_index(drop=True)[cols]

    # ── Estadísticas por dimensión ───────────────────────────────────────────
    total = len(res)
    def cnt(col, val): return (res[col]==val).sum()

    falta_ep  = cnt("Est_MP","FALTA EN EP")
    en_ambos  = total - falta_ep
    proc_err  = cnt("Est_Proceso","ERROR EP")
    proc_ok   = cnt("Est_Proceso","OK")
    coef_err  = cnt("Est_Coef","ERROR EP")
    coef_nulo = cnt("Est_Coef","NULO EN EP")
    coef_ok   = cnt("Est_Coef","OK")
    ud_err    = cnt("Est_UD","ERROR EP")
    ud_vacia  = cnt("Est_UD","VACIA EN EP")
    ud_ok     = cnt("Est_UD","OK")
    tr_err    = cnt("Est_Trans","ERROR EP")
    tr_ok     = cnt("Est_Trans","OK")
    g_ok      = cnt("Est_Global","OK")
    g_err     = cnt("Est_Global","ERROR EP")

    stats = {
        "total":total, "en_ambos":en_ambos, "falta_ep":falta_ep,
        "pct_exist": pct(en_ambos,total),
        # Proceso
        "proc_comp":en_ambos, "proc_ok":proc_ok, "proc_err":proc_err,
        "pct_proc_ok": pct(proc_ok,en_ambos), "pct_proc_err":pct(proc_err,en_ambos),
        # Coef
        "coef_ok":coef_ok, "coef_err":coef_err, "coef_nulo":coef_nulo,
        "pct_coef_ok": pct(coef_ok,en_ambos), "pct_coef_err":pct(coef_err,en_ambos),
        # UD
        "ud_ok":ud_ok, "ud_err":ud_err, "ud_vacia":ud_vacia,
        "pct_ud_ok": pct(ud_ok,en_ambos), "pct_ud_err":pct(ud_err+ud_vacia,en_ambos),
        # Transforma
        "tr_ok":tr_ok, "tr_err":tr_err,
        "pct_tr_ok": pct(tr_ok,en_ambos), "pct_tr_err":pct(tr_err,en_ambos),
        # Global
        "g_ok":g_ok, "g_err":g_err,
        "pct_g_ok": pct(g_ok,total),
        "total_errores_ep": falta_ep + proc_err + coef_err + coef_nulo + ud_err + ud_vacia + tr_err,
    }
    return res, stats


# ═══════════════════════════════════════════════════════════════════════════════
#  EXPORTAR EXCEL — 4 hojas
# ═══════════════════════════════════════════════════════════════════════════════

def _hc(ws, r, c, v, bg=None, bold=True, color="FFFFFF", wrap=True, h="center", size=10):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = _F(bold=bold, color=color, size=size)
    cell.fill = _fill(bg or C["HDR"])
    cell.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    cell.border = _b()
    return cell

def _dc(ws, r, c, v, bg="FFFFFF", fmt=None, bold=False, h="left", color="000000"):
    cell = ws.cell(row=r, column=c, value=v)
    cell.font = _F(bold=bold, color=color)
    cell.fill = _fill(bg)
    cell.alignment = Alignment(horizontal=h, vertical="center")
    cell.border = _b()
    if fmt: cell.number_format = fmt
    return cell

def _bg_est(est):
    return {"OK":C["OK"],"FALTA EN EP":C["WARN"],"ERROR EP":C["DIF"],
            "NULO EN EP":C["WARN"],"VACIA EN EP":C["WARN"],"N/A":C["GRIS"]}.get(est,"FFFFFF")

def _row_bg(row):
    g = row["Est_Global"]
    return {"FALTA EN EP":C["WARN"],"ERROR EP":C["DIF"],"OK":C["OK"]}.get(g,"FFFFFF")


# ── HOJA 1: Comparación ──────────────────────────────────────────────────────
def _h_comparacion(wb, res):
    ws = wb.active; ws.title = "Comparación"
    ws.freeze_panes = "A3"

    # Fila 1 — grupos
    grupos = [
        (1,3,"CLAVE / EXISTENCIA", C["HDR2"]),
        (4,6,"PROCESO",            "8B4513"),
        (7,11,"COEFICIENTE",       "1A5276"),
        (12,14,"UNIDAD DE MEDIDA", "2E6B3E"),
        (15,17,"SECCIÓN SIGUIENTE","6B2E6B"),
        (18,18,"GRUPO SUGERIDO",   "4A235A"),
        (19,20,"ESTADO",           C["HDR2"]),
    ]
    for c1,c2,lbl,bg in grupos:
        ws.merge_cells(start_row=1,start_column=c1,end_row=1,end_column=c2)
        _hc(ws,1,c1,lbl,bg=bg,size=9)

    # Fila 2 — encabezados
    hdrs = [
        ("Padre",18),("MP",15),("En EP",8),
        ("Proceso\nSIM",16),("Proceso\nEP",16),("Est\nProceso",12),
        ("Coef\nSIM",12),("Coef\nEP",12),("Δ Coef",11),("Δ %",10),("Est\nCoef",12),
        ("UD\nSIM",12),("UD\nEP",14),("Est\nUD",12),
        ("Trans\nSIM",16),("Trans\nEP",16),("Est\nTrans",12),
        ("Est\nMP",12),("Est\nGlobal",14),
    ]
    for ci,(h,w) in enumerate(hdrs,1):
        _hc(ws,2,ci,h,bg=C["HDR"],size=9)
        ws.column_dimensions[get_column_letter(ci)].width=w
    ws.row_dimensions[1].height=18; ws.row_dimensions[2].height=32
    ws.auto_filter.ref=f"A2:{get_column_letter(len(hdrs))}2"

    for ri, row in res.iterrows():
        er = ri+3
        rbg = _row_bg(row)

        def dc(col,val,fmt=None,h="left",bg=None,bold=False):
            _dc(ws,er,col,val,bg=bg or rbg,fmt=fmt,h=h,bold=bold)

        dc(1,row["Padre"]); dc(2,row["MP"])
        # En EP
        ep_bg = C["OK"] if row["En_Integra"]=="SI" else C["WARN"]
        _dc(ws,er,3,row["En_Integra"],bg=ep_bg,h="center",bold=True)

        dc(4,row["Proceso_s"] or "—"); dc(5,row["Proceso_e"] or "—")
        _dc(ws,er,6,row["Est_Proceso"],bg=_bg_est(row["Est_Proceso"]),h="center",bold=row["Est_Proceso"]!="OK")

        co = None if pd.isna(row["Coef_s"]) else float(row["Coef_s"])
        ce = None if pd.isna(row["Coef_e"]) else float(row["Coef_e"])
        dc(7,co,fmt="#,##0.0000",h="right"); dc(8,ce,fmt="#,##0.0000",h="right")
        df = None if pd.isna(row["Diff_Coef"]) else float(row["Diff_Coef"])
        dp = None if pd.isna(row["Diff_Coef_Pct"]) else float(row["Diff_Coef_Pct"])
        dc(9,df,fmt="+#,##0.0000;-#,##0.0000;0",h="right")
        dc(10,dp,fmt="+0.00;-0.00;0",h="right")
        _dc(ws,er,11,row["Est_Coef"],bg=_bg_est(row["Est_Coef"]),h="center",bold=row["Est_Coef"]!="OK")

        dc(12,row["UD_s"] or "—"); dc(13,row["UD_e"] or "—")
        _dc(ws,er,14,row["Est_UD"],bg=_bg_est(row["Est_UD"]),h="center",bold=row["Est_UD"]!="OK")

        dc(15,row["Trans_s"] or "—"); dc(16,row["Trans_e"] or "—")
        _dc(ws,er,17,row["Est_Trans"],bg=_bg_est(row["Est_Trans"]),h="center",bold=row["Est_Trans"]!="OK")

        # Grupo sugerido — col 18
        gs = row.get("Grupo_sugerido","")
        _dc(ws,er,18,gs,bg="EAD1DC" if gs else C["GRIS"],h="left")
        _dc(ws,er,19,row["Est_MP"],bg=_bg_est(row["Est_MP"]),h="center",bold=row["Est_MP"]!="OK")
        _dc(ws,er,20,row["Est_Global"],bg=_bg_est(row["Est_Global"]),h="center",
            bold=row["Est_Global"]!="OK",
            color=C["DIF_D"] if row["Est_Global"]=="ERROR EP" else
                  C["WARN_D"] if row["Est_Global"]=="FALTA EN EP" else "000000")


# ── HOJA 2: Correcciones EP (lo que debe cambiar en el EP) ───────────────────
def _h_correcciones(wb, res):
    """
    Una fila por cada campo que el EP debe corregir para igualar al SIM.
    Esta hoja es el insumo para el script de automatización futuro.
    """
    ws = wb.create_sheet("Correcciones_EP")
    hdrs = ["#","Padre","MP","Dimension",
            "Valor correcto (SIM)","Valor actual (EP)","Acción en EP","Prioridad"]
    anchos = [5,18,15,20,26,26,42,10]
    for ci,(h,w) in enumerate(zip(hdrs,anchos),1):
        _hc(ws,1,ci,h,bg=C["HDR"],size=9)
        ws.column_dimensions[get_column_letter(ci)].width=w
    ws.row_dimensions[1].height=22; ws.freeze_panes="A2"
    ws.auto_filter.ref=f"A1:{get_column_letter(len(hdrs))}1"

    col_dim = {"PROCESO":"orange","FALTANTE":"red","COEF":"orange",
               "UNIDAD":"orange","TRANSFORMA":"orange"}
    ops = []
    ops2 = []

    for _, r in res.iterrows():
        padre=r["Padre"]; mp=r["MP"]

        if r["Est_MP"]=="FALTA EN EP":
            ops.append(("FALTA MP","MP completa",
                f"Proceso={r['Proceso_s']} | Coef={r['Coef_s']} | UD={r['UD_s']} | Trans={r['Trans_s']}",
                "—", f"Crear MP {mp} en BOM de {padre} con todos los campos del SIM","CRÍTICA"))
        else:
            # Grupo sugerido siempre se incluye para MPs en Integra
            gs = r.get("Grupo_sugerido","")
            if gs and gs not in ("", "nan"):
                ops2.append(["GRUPO",padre,mp,"Código Grupo",
                    gs, r.get("Grupo_actual_e","?"),
                    f"Verificar y asignar grupo: {gs} en Variables de materiales","INFO"])
            if r["Est_Proceso"]=="ERROR EP":
                ops.append(("PROCESO",r["Proceso_s"],r["Proceso_e"],
                    f"Cambiar Proceso de '{r['Proceso_e']}' a '{r['Proceso_s']}'","ALTA"))
            if r["Est_Coef"]=="ERROR EP":
                dp = f"{r['Diff_Coef_Pct']:+.2f}%" if pd.notna(r["Diff_Coef_Pct"]) else "?"
                ops.append(("COEFICIENTE",r["Coef_s"],r["Coef_e"],
                    f"Cambiar Coef de {r['Coef_e']} a {r['Coef_s']} (Δ={dp})","ALTA"))
            if r["Est_Coef"]=="NULO EN EP":
                ops.append(("COEFICIENTE",r["Coef_s"],"NULO",
                    f"Completar Coef con valor del SIM: {r['Coef_s']}","CRÍTICA"))
            if r["Est_UD"] in ("ERROR EP","VACIA EN EP"):
                ops.append(("UNIDAD MEDIDA",r["UD_s"],r["UD_e"] or "VACÍA",
                    f"Cambiar Unidad de '{r['UD_e']}' a '{r['UD_s']}'","ALTA"))
            if r["Est_Trans"]=="ERROR EP":
                ops.append(("TRANSFORMA",r["Trans_s"],r["Trans_e"],
                    f"Cambiar Transforma de '{r['Trans_e']}' a '{r['Trans_s']}'","MEDIA"))

        # Agregar Padre y MP a la op recién añadida
        for op in ops[-1:] if ops else []:
            pass  # ya tienen padre/mp en el loop, se asignan abajo

    # Reestructurar con padre/mp
    ops2 = []
    for _, r in res.iterrows():
        padre=r["Padre"]; mp=r["MP"]
        if r["Est_MP"]=="FALTA EN EP":
            ops2.append(["FALTA MP",padre,mp,"MP completa",
                f"Proceso={r['Proceso_s']} | Coef={r['Coef_s']} | UD={r['UD_s']} | Trans={r['Trans_s']}",
                "—", f"Crear MP {mp} en BOM de {padre} con todos los campos del SIM","CRÍTICA"])
        else:
            # Grupo sugerido siempre se incluye para MPs en Integra
            gs = r.get("Grupo_sugerido","")
            if gs and gs not in ("", "nan"):
                ops2.append(["GRUPO",padre,mp,"Código Grupo",
                    gs, r.get("Grupo_actual_e","?"),
                    f"Verificar y asignar grupo: {gs} en Variables de materiales","INFO"])
            if r["Est_Proceso"]=="ERROR EP":
                ops2.append(["PROCESO",padre,mp,"Proceso",
                    r["Proceso_s"],r["Proceso_e"],
                    f"Cambiar Proceso: '{r['Proceso_e']}' → '{r['Proceso_s']}'","ALTA"])
            if r["Est_Coef"]=="ERROR EP":
                dp = f"{r['Diff_Coef_Pct']:+.2f}%" if pd.notna(r["Diff_Coef_Pct"]) else "?"
                ops2.append(["COEFICIENTE",padre,mp,"Coef",
                    r["Coef_s"],r["Coef_e"],
                    f"Cambiar Coef: {r['Coef_e']} → {r['Coef_s']} (Δ={dp})","ALTA"])
            if r["Est_Coef"]=="NULO EN EP":
                ops2.append(["COEFICIENTE",padre,mp,"Coef",
                    r["Coef_s"],"NULO",
                    f"Completar Coef con: {r['Coef_s']}","CRÍTICA"])
            if r["Est_UD"] in ("ERROR EP","VACIA EN EP"):
                ops2.append(["UNIDAD",padre,mp,"Unidad medida",
                    r["UD_s"],r["UD_e"] or "VACÍA",
                    f"Cambiar UD: '{r['UD_e']}' → '{r['UD_s']}'","ALTA"])
            if r["Est_Trans"]=="ERROR EP":
                ops2.append(["TRANSFORMA",padre,mp,"Transforma",
                    r["Trans_s"],r["Trans_e"],
                    f"Cambiar Transforma: '{r['Trans_e']}' → '{r['Trans_s']}'","MEDIA"])

    col_bg = {"FALTA MP":C["WARN"],"PROCESO":C["DIF"],"COEFICIENTE":C["DIF"],
              "UNIDAD":C["DIF"],"TRANSFORMA":"EAD1DC","GRUPO":C["NEUTRO"]}
    col_prio = {"CRÍTICA":C["DIF_D"],"ALTA":C["WARN_D"],"MEDIA":"185FA5"}

    for idx,op in enumerate(ops2,1):
        er=idx+1; bg=col_bg.get(op[0],"FFFFFF")
        vals=[idx]+op[1:]  # #, Padre, MP, Dimension, ValSIM, ValEP, Accion, Prioridad
        for ci,val in enumerate(vals,1):
            prio_c = col_prio.get(op[-1],"000000") if ci==8 else "000000"
            _dc(ws,er,ci,val,bg=bg,bold=ci in(1,4,8),
                color=prio_c,h="center" if ci in(1,4,8) else "left")

    ws.cell(row=len(ops2)+3,column=1,
        value=f"Total operaciones de corrección en EP: {len(ops2)}").font=_F(bold=True,size=10,color=C["HDR"])
    ws.cell(row=len(ops2)+4,column=1,
        value="Nota: Todas las correcciones aplican SOBRE EL EP. El SIM (Excel) NO se modifica.").font=_F(size=9,color=C["DIF_D"],bold=True)
    ws.cell(row=len(ops2)+5,column=1,
        value='  df = pd.read_excel("Comparacion_ERP.xlsx", sheet_name="Correcciones_EP")').font=_F(size=8,color="555555")

    return len(ops2)


# ── HOJA 3: Resumen Ejecutivo ────────────────────────────────────────────────
def _h_resumen(wb, stats, n_ops, advertencias):
    ws = wb.create_sheet("Resumen_Ejecutivo")
    ws.column_dimensions["A"].width=42
    ws.column_dimensions["B"].width=14
    ws.column_dimensions["C"].width=14
    ws.column_dimensions["D"].width=12

    def titulo(r,txt,bg=C["HDR2"]):
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4)
        c=ws.cell(row=r,column=1,value=txt)
        c.font=_F(bold=True,color="FFFFFF",size=13)
        c.fill=_fill(bg); c.alignment=Alignment(horizontal="center",vertical="center")
        ws.row_dimensions[r].height=26

    def sec(r,txt):
        ws.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4)
        c=ws.cell(row=r,column=1,value=txt)
        c.font=_F(bold=True,color="FFFFFF",size=10)
        c.fill=_fill(C["HDR3"])
        c.alignment=Alignment(horizontal="left",vertical="center")
        ws.row_dimensions[r].height=20

    def kpi(r,label,n,p=None,bg=None,nota=""):
        auto_bg = bg or (C["OK"] if p is None or p>=95 else (C["WARN"] if p>=70 else C["DIF"]))
        ws.cell(row=r,column=1,value=label).font=_F(bold=True)
        c2=ws.cell(row=r,column=2,value=n)
        c2.font=_F(bold=True,size=11); c2.alignment=Alignment(horizontal="center")
        c2.fill=_fill(auto_bg)
        if p is not None:
            c3=ws.cell(row=r,column=3,value=p/100)
            c3.number_format="0.00%"; c3.alignment=Alignment(horizontal="center")
            c3.font=_F(bold=True); c3.fill=_fill(auto_bg)
            sem = "\U0001f7e2" if p>=95 else ("\U0001f7e1" if p>=70 else "\U0001f534")
            ws.cell(row=r,column=4,value=sem).alignment=Alignment(horizontal="center")
        if nota:
            ws.cell(row=r,column=4,value=nota).font=_F(size=8,color="555555")

    f=1
    titulo(f,"COMPARACIÓN ERP  –  SIM (fuente de verdad) vs EP"); f+=2

    for ci,lbl in enumerate(["Indicador","Cantidad","% del universo","Semáforo"],1):
        _hc(ws,f,ci,lbl,bg=C["HDR"],size=9)
    f+=1

    sec(f,"UNIVERSO"); f+=1
    kpi(f,"Total registros SIM (universo)",stats["total"],bg=C["NEUTRO"]); f+=1
    kpi(f,"  MP presentes en EP",stats["en_ambos"],pct(stats["en_ambos"],stats["total"])); f+=1
    kpi(f,"  MP faltantes en EP — deben crearse",stats["falta_ep"],
        pct(stats["falta_ep"],stats["total"]),
        bg=C["WARN"] if stats["falta_ep"] else C["OK"]); f+=1

    f+=1; sec(f,"DIMENSIÓN 1 — PROCESO"); f+=1
    kpi(f,"Proceso correcto en EP",stats["proc_ok"],stats["pct_proc_ok"]); f+=1
    kpi(f,"Proceso incorrecto en EP — debe corregirse",stats["proc_err"],stats["pct_proc_err"],
        bg=C["DIF"] if stats["proc_err"] else C["OK"]); f+=1

    f+=1; sec(f,"DIMENSIÓN 2 — COEFICIENTE"); f+=1
    kpi(f,"Coeficiente correcto en EP",stats["coef_ok"],stats["pct_coef_ok"]); f+=1
    kpi(f,"Coeficiente incorrecto en EP",stats["coef_err"],stats["pct_coef_err"],
        bg=C["DIF"] if stats["coef_err"] else C["OK"]); f+=1
    kpi(f,"Coeficiente nulo en EP",stats["coef_nulo"],
        pct(stats["coef_nulo"],stats["en_ambos"]),
        bg=C["WARN"] if stats["coef_nulo"] else C["OK"]); f+=1

    f+=1; sec(f,"DIMENSIÓN 3 — UNIDAD DE MEDIDA"); f+=1
    kpi(f,"Unidad correcta en EP",stats["ud_ok"],stats["pct_ud_ok"]); f+=1
    kpi(f,"Unidad incorrecta o vacía en EP",stats["ud_err"]+stats["ud_vacia"],stats["pct_ud_err"],
        bg=C["DIF"] if (stats["ud_err"]+stats["ud_vacia"]) else C["OK"]); f+=1

    f+=1; sec(f,"DIMENSIÓN 4 — SECCIÓN SIGUIENTE (TRANSFORMA)"); f+=1
    kpi(f,"Transforma correcta en EP",stats["tr_ok"],stats["pct_tr_ok"]); f+=1
    kpi(f,"Transforma incorrecta en EP",stats["tr_err"],stats["pct_tr_err"],
        bg=C["DIF"] if stats["tr_err"] else C["OK"]); f+=1

    f+=1; sec(f,"RESULTADO GLOBAL"); f+=1
    kpi(f,"Registros EP 100% correctos vs SIM",stats["g_ok"],stats["pct_g_ok"]); f+=1
    kpi(f,"Total correcciones necesarias en EP",n_ops,
        bg=C["DIF"] if n_ops else C["OK"]); f+=1
    ws.cell(row=f,column=1,
        value="\u25ba El SIM (Excel) NO se modifica. Todas las correcciones aplican sobre el EP.").font=_F(bold=True,color=C["DIF_D"],size=10)
    f+=2

    if advertencias:
        sec(f,"ADVERTENCIAS DE CALIDAD EN DATOS FUENTE"); f+=1
        for adv in advertencias:
            c=ws.cell(row=f,column=1,value=adv)
            c.font=_F(size=9,color=C["WARN_D"],bold=True)
            ws.merge_cells(f"A{f}:D{f}"); f+=1


# ── HOJA 4: Leyenda ──────────────────────────────────────────────────────────
def _h_leyenda(wb):
    ws = wb.create_sheet("Leyenda")
    ws.column_dimensions["A"].width=38; ws.column_dimensions["B"].width=42; ws.column_dimensions["C"].width=12

    _hc(ws,1,1,"Estado / Campo",bg=C["HDR"])
    _hc(ws,1,2,"Significado — el EP debe corregirse",bg=C["HDR"])
    _hc(ws,1,3,"Color",bg=C["HDR"])

    ley=[
        ("── EXISTENCIA ──","",C["HDR3"]),
        ("FALTA EN EP","MP del SIM no existe en el EP — debe crearse",C["WARN"]),
        ("── ESTADOS POR CAMPO ──","",C["HDR3"]),
        ("OK","Campo EP igual al SIM — correcto",C["OK"]),
        ("ERROR EP","Campo EP difiere del SIM — corregir en EP",C["DIF"]),
        ("NULO EN EP","Campo vacío en EP — completar con valor SIM",C["WARN"]),
        ("VACIA EN EP","Unidad de medida vacía en EP",C["WARN"]),
        ("N/A","MP no existe en EP — sin campo comparable",C["GRIS"]),
        ("── ESTADO GLOBAL ──","",C["HDR3"]),
        ("OK","Registro EP 100% igual al SIM",C["OK"]),
        ("ERROR EP","Al menos un campo difiere — EP debe corregirse",C["DIF"]),
        ("FALTA EN EP","MP ausente en EP — debe crearse completa",C["WARN"]),
        ("── CORRECCIONES EP ──","",C["HDR3"]),
        ("Dimensiones comparadas","Proceso | Coeficiente | Unidad | Transforma",C["NEUTRO"]),
        ("REGLA FUNDAMENTAL","El SIM no se modifica. El EP replica al SIM.",C["DIF"]),
    ]
    for ri,(e,s,bg) in enumerate(ley,2):
        c1=ws.cell(row=ri,column=1,value=e); c2=ws.cell(row=ri,column=2,value=s)
        c3=ws.cell(row=ri,column=3,value="")
        es_hdr = bg==C["HDR3"]
        c1.fill=c2.fill=c3.fill=_fill(bg)
        c1.font=_F(bold=es_hdr,color="FFFFFF" if es_hdr else "000000")
        c2.font=_F(color="FFFFFF" if es_hdr else "000000")
        for c in (c1,c2,c3):
            c.border=_b(); c.alignment=Alignment(vertical="center")
        ws.row_dimensions[ri].height=18


# ── Orquestador ──────────────────────────────────────────────────────────────
def exportar(res, stats, advertencias, ruta):
    wb = Workbook()
    _h_comparacion(wb, res)
    n_ops = _h_correcciones(wb, res)
    _h_resumen(wb, stats, n_ops, advertencias)
    _h_leyenda(wb)
    wb.save(ruta)
    return n_ops


# ═══════════════════════════════════════════════════════════════════════════════
#  VALIDACIONES
# ═══════════════════════════════════════════════════════════════════════════════

def validar(df, nombre):
    adv = []
    nd = df.duplicated(subset=["Padre","MP"], keep=False).sum()
    if nd: adv.append(f"⚠ {nombre}: {nd} filas con Padre+MP duplicado.")
    cc = "Coef_s" if "Coef_s" in df.columns else "Coef_e"
    nc = pd.to_numeric(df[cc], errors="coerce").isna().sum()
    if nc: adv.append(f"⚠ {nombre}: {nc} registros con coeficiente nulo.")
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
    return adv


# ═══════════════════════════════════════════════════════════════════════════════

#  INTERFAZ TKINTER
# ═══════════════════════════════════════════════════════════════════════════════

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Comparador ERP  v5.0  –  SIM vs EP")
        self.geometry("800x680"); self.minsize(700,580)
        self.configure(bg="#F0F4F8")
        self._sim=tk.StringVar(); self._ep=tk.StringVar(); self._out=tk.StringVar()
        self._msg=tk.StringVar(value="Listo. Carga ambos archivos y haz clic en Comparar.")
        self._build(); self._centrar()

    def _build(self):
        hdr=tk.Frame(self,bg="#2F4F8F",pady=14); hdr.pack(fill="x")
        tk.Label(hdr,text="⚙  COMPARADOR ERP  v5.0",font=("Calibri",18,"bold"),bg="#2F4F8F",fg="white").pack()
        tk.Label(hdr,text="SIM = fuente de verdad  |  Integra debe igualar al SIM en 5 dimensiones",
                 font=("Calibri",9),bg="#2F4F8F",fg="#BDD0F0").pack()

        body=tk.Frame(self,bg="#F0F4F8",padx=28,pady=16)
        body.pack(fill="both",expand=True); body.columnconfigure(1,weight=1)

        self._fila(body,0,"📂  ERP Antiguo (SIM) — fuente de verdad:",self._sim,self._sel_sim)
        self._fila(body,1,"📂  ERP Nuevo (Integra) — debe igualarse al SIM:",self._ep,self._sel_ep)
        self._fila(body,2,"💾  Guardar resultado en:",self._out,self._sel_out,salida=True)

        tk.Frame(body,height=2,bg="#CBD5E0").grid(row=3,column=0,columnspan=3,sticky="ew",pady=(14,10))

        # Dimensiones box
        dim_frame = tk.Frame(body,bg="#EBF2FA",bd=1,relief="solid",padx=10,pady=6)
        dim_frame.grid(row=4,column=0,columnspan=3,sticky="ew",pady=(0,10))
        tk.Label(dim_frame,text="Dimensiones comparadas → EP debe corregirse si difiere:",
                 font=("Calibri",8,"bold"),bg="#EBF2FA",fg="#2F4F8F").pack(anchor="w")
        dims = "  1. Existencia de MP   2. Proceso   3. Coeficiente   4. Unidad de medida   5. Sección siguiente (Transforma)"
        tk.Label(dim_frame,text=dims,font=("Calibri",8),bg="#EBF2FA",fg="#4A5568").pack(anchor="w")

        tk.Button(body,text="▶   COMPARAR — IDENTIFICAR ERRORES EN EP",
                  font=("Calibri",12,"bold"),bg="#2F7D2F",fg="white",
                  activebackground="#1F5C1F",relief="flat",padx=24,pady=10,
                  cursor="hand2",command=self._lanzar)            .grid(row=5,column=0,columnspan=3,pady=(0,8))

        self._bar=ttk.Progressbar(body,mode="indeterminate",length=570)
        self._bar.grid(row=6,column=0,columnspan=3,sticky="ew",pady=(0,6))
        tk.Label(body,textvariable=self._msg,font=("Calibri",9,"italic"),
                 bg="#F0F4F8",fg="#4A5568",wraplength=700,justify="left")            .grid(row=7,column=0,columnspan=3,sticky="w")

        lf=tk.LabelFrame(body,text=" Registro de proceso ",bg="#F0F4F8",
                          font=("Calibri",9,"bold"),fg="#4A5568")
        lf.grid(row=8,column=0,columnspan=3,sticky="nsew",pady=(10,0))
        body.rowconfigure(8,weight=1)
        self._log=tk.Text(lf,height=10,font=("Consolas",9),bg="#1A202C",fg="#A0AEC0",
                          relief="flat",state="disabled",wrap="word")
        sb=ttk.Scrollbar(lf,command=self._log.yview)
        self._log.configure(yscrollcommand=sb.set)
        self._log.pack(side="left",fill="both",expand=True,padx=(4,0),pady=4)
        sb.pack(side="right",fill="y",pady=4)

        pie=tk.Frame(self,bg="#E2E8F0",pady=5); pie.pack(fill="x",side="bottom")
        tk.Label(pie,text="Tolerancia coef ±0.0001  |  SIM no se modifica  |  v5.0",
                 font=("Calibri",8),bg="#E2E8F0",fg="#718096").pack()

    def _fila(self,p,r,lbl,var,cmd,salida=False):
        tk.Label(p,text=lbl,font=("Calibri",10,"bold"),bg="#F0F4F8",fg="#2D3748")            .grid(row=r,column=0,sticky="w",pady=6)
        tk.Entry(p,textvariable=var,font=("Calibri",9),bg="white",
                 relief="solid",bd=1,width=46).grid(row=r,column=1,padx=(8,8),sticky="ew")
        tk.Button(p,text="Guardar como…" if salida else "Examinar…",
                  font=("Calibri",9),bg="#4A90D9",fg="white",relief="flat",
                  padx=10,cursor="hand2",command=cmd).grid(row=r,column=2,sticky="ew")
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550

    def _centrar(self):
        self.update_idletasks(); w,h=self.winfo_width(),self.winfo_height()
        self.geometry(f"+{(self.winfo_screenwidth()-w)//2}+{(self.winfo_screenheight()-h)//2}")

    def _sel_sim(self):

        r=filedialog.askopenfilename(title="ERP Antiguo - SIM (fuente de verdad)",
            filetypes=[("Excel","*.xlsx *.xls *.xlsm"),("Todos","*.*")])
        if r: self._sim.set(r); self._log_add(f"SIM (verdad) → {os.path.basename(r)}")
    def _sel_ep(self):
        r=filedialog.askopenfilename(title="ERP Nuevo - EP (debe igualar al SIM)",
            filetypes=[("Excel","*.xlsx *.xls *.xlsm"),("Todos","*.*")])
        if r: self._ep.set(r); self._log_add(f"EP (corregir) → {os.path.basename(r)}")
    def _sel_out(self):
        r=filedialog.asksaveasfilename(title="Guardar resultado",
            defaultextension=".xlsx",filetypes=[("Excel","*.xlsx")],
            initialfile="Comparacion_ERP_v5.xlsx")
        if r: self._out.set(r); self._log_add(f"Salida → {r}")
=======
        r=filedialog.askopenfilename(title="ERP Antiguo (SIM)",filetypes=[("Excel","*.xlsx *.xls *.xlsm"),("Todos","*.*")])
        if r: self._sim.set(r); self._log_add(f"ERP Antiguo → {os.path.basename(r)}")
    def _sel_ep(self):
        r=filedialog.askopenfilename(title="ERP Nuevo (EP)",filetypes=[("Excel","*.xlsx *.xls *.xlsm"),("Todos","*.*")])
        if r: self._ep.set(r); self._log_add(f"ERP Nuevo   → {os.path.basename(r)}")
    def _sel_out(self):
        r=filedialog.asksaveasfilename(title="Guardar resultado",defaultextension=".xlsx",
            filetypes=[("Excel","*.xlsx")],initialfile="Comparacion_ERP.xlsx")
        if r: self._out.set(r); self._log_add(f"Salida      → {r}")
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550

    def _lanzar(self):
        sim=self._sim.get().strip(); ep=self._ep.get().strip(); out=self._out.get().strip()
        if not sim or not os.path.isfile(sim):

            messagebox.showerror("Archivo faltante","Selecciona el archivo SIM."); return
        if not ep or not os.path.isfile(ep):
            messagebox.showerror("Archivo faltante","Selecciona el archivo EP."); return
        if not out:
            messagebox.showerror("Ruta de salida","Indica dónde guardar el resultado."); return
        self._bar.start(10); self._msg.set("\u23f3 Procesando…")
        threading.Thread(target=self._run,args=(sim,ep,out),daemon=True).start()

    def _run(self,sp,ep,op):
        adv=[]
        try:
            self._log_add("── [1/4] Leyendo SIM (fuente de verdad)…")
            df_sim=parsear_sim(sp)
            self._log_add(f"        ✓ {len(df_sim):,} registros con 5 campos.")
            adv+=validar(df_sim,"SIM")

            self._log_add("── [2/4] Leyendo EP…")
            df_ep=parsear_ep(ep)
            self._log_add(f"        ✓ {len(df_ep):,} registros.")
            adv+=validar(df_ep,"EP")

            self._log_add("── [3/4] Comparando 5 dimensiones…")
            res,stats=comparar(df_sim,df_ep)

            self._log_add("── [4/4] Generando Excel de correcciones EP…")
            n_ops=exportar(res,stats,adv,op)

            self._log_add("─"*58)
            self._log_add("✅  COMPLETADO — errores identificados en EP:")
            self._log_add(f"    Total SIM (universo)    : {stats['total']:,}")
            self._log_add(f"    [1] MP FALTA EN EP      : {stats['falta_ep']:,}  ({pct(stats['falta_ep'],stats['total']):.1f}%)")
            self._log_add(f"    [2] Proceso ERROR EP    : {stats['proc_err']:,}  ({stats['pct_proc_err']:.1f}%)")
            self._log_add(f"    [3] Coef ERROR EP       : {stats['coef_err']:,}  | Nulos: {stats['coef_nulo']:,}")
            self._log_add(f"    [4] Unidad ERROR EP     : {stats['ud_err']+stats['ud_vacia']:,}")
            self._log_add(f"    [5] Transforma ERROR EP : {stats['tr_err']:,}")
            self._log_add(f"    Total ops corrección EP : {n_ops:,}")
            self._log_add(f"    EP 100% correcto        : {stats['g_ok']:,}  ({stats['pct_g_ok']:.1f}%)")

            self._msg.set(
                f"✅ {stats['total']:,} regs SIM  |  "
                f"Falta en EP: {stats['falta_ep']}  |  "
                f"Proceso: {stats['proc_err']}  |  "
                f"Coef: {stats['coef_err']}  |  "
                f"UD: {stats['ud_err']+stats['ud_vacia']}  |  "
                f"Trans: {stats['tr_err']}"
            )
            messagebox.showinfo("✅ Completado",
                f"Errores identificados en EP:\n\n"
                f"  [1] MP falta en EP:       {stats['falta_ep']:>6,}\n"
                f"  [2] Proceso incorrecto:   {stats['proc_err']:>6,}\n"
                f"  [3] Coef incorrecto:      {stats['coef_err']:>6,}\n"
                f"  [4] Unidad incorrecta:    {stats['ud_err']+stats['ud_vacia']:>6,}\n"
                f"  [5] Transforma incorrecta:{stats['tr_err']:>6,}\n\n"
                f"  Total correcciones en EP: {n_ops:>6,}\n"
                f"  EP correcto al 100%:      {stats['g_ok']:>6,}  ({stats['pct_g_ok']}%)\n\n"
                f"Guardado en:\n{op}")
            if os.name=="nt":
                self.after(400,lambda: os.startfile(os.path.dirname(os.path.abspath(op))))
        except Exception as e:
            err=str(e); self._log_add(f"❌ {err}")
=======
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
>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
            self._msg.set(f"❌ {err}"); messagebox.showerror("Error",err)
        finally:
            self._bar.stop()


    def _log_add(self,t):
        def _i():
            self._log.configure(state="normal"); self._log.insert("end",t+"\n")
            self._log.see("end"); self._log.configure(state="disabled")
        self.after(0,_i)


=======
    def _log_add(self,texto):
        def _ins():
            self._log.configure(state="normal"); self._log.insert("end",texto+"\n")
            self._log.see("end"); self._log.configure(state="disabled")
        self.after(0,_ins)


# ═══════════════════════════════════════════════════════════════════════════════
#  9. PUNTO DE ENTRADA
# ═══════════════════════════════════════════════════════════════════════════════

>>>>>>> 27e409c1e5a8946c6c15c32e75a57f6802dcd550
if __name__ == "__main__":
    App().mainloop()
