"""
╔══════════════════════════════════════════════════════════════════════════════╗
║   COMPARADOR + CORRECTOR ERP  —  Lanzador principal                        ║
║   Versión 1.0  |  Un producto a la vez                                     ║
╚══════════════════════════════════════════════════════════════════════════════╝

Uso:
    python lanzador.py

Flujo:
    1. Selecciona la carpeta del producto
    2. Detecta automáticamente *_SIM.xlsx y *_INT.xlsx
    3. Genera reporte_errores.xlsx en la misma carpeta
    4. (Opcional) Ejecuta las correcciones automáticas en Integra

Estructura esperada por carpeta:
    📁 3263C/
      ├── 3263C_SIM.xlsx
      ├── 3263C_INT.xlsx
      └── reporte_errores.xlsx  ← generado por este script

Dependencias:
    pip install pandas openpyxl selenium
"""

import os
import sys
import glob
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
import threading
import time

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter


# ═══════════════════════════════════════════════════════════════════════════════
#  CONFIGURACIÓN
# ═══════════════════════════════════════════════════════════════════════════════

REPORTE_NOMBRE   = "reporte_errores.xlsx"

# ── Carpeta raíz con las 128 subcarpetas de productos ─────────
# Cambia esta ruta a la carpeta donde están todas las carpetas de producto.
# El selector de archivos se abrirá directamente aquí.
CARPETA_RAIZ = r"C:\Users\diseno2mubi\OneDrive - INORCA SAS\IMPLEMENTACIÓN INTEGRA\COMPARATIVOS"

# ── Raíz del proyecto ERP (donde están main.py, core/, .env) ──
# Misma carpeta donde vive este lanzador.py
PROYECTO_RAIZ = r"C:\Users\diseno2mubi\MODELOS_IA\COMPARADOR EP"

COEF_TOLERANCIA  = 0.0001

PROC_HOM = {
    "ENSA": "ENSAMBLE",    "ENSAM": "ENSAMBLE",
    "SOLD": "SOLDADURA",   "SOLDA": "SOLDADURA",
    "EMPQ": "EMPAQUE",
    "CERR": "TROQUELADO, CERRAJERIA",
    "TROQUE": "TROQUELADO, CERRAJERIA",
    "LASE": "CORTE LASER", "LASER": "CORTE LASER",
    "MECA": "MECANIZADO",  "MECAN": "MECANIZADO",
    "PINT": "PINTURA",
    "DSGR": "DISENO GRAFICO",
    # Tapicería — TAPI es equivalente a TAPICERIA
    "TAPI": "TAPICERIA",   "TAPIC": "TAPICERIA",  "TAPICERIA": "TAPICERIA",
    # Preparación
    "PREP": "PREPARACION", "PREPA": "PREPARACION", "PREPARACION": "PREPARACION",
    # Diseño electrónico
    "DISE": "DISENO ELECTRONICO", "DISEE": "DISENO ELECTRONICO",
    "DISENO ELECTRONICO": "DISENO ELECTRONICO",
}

UD_MAP = {
    "KG":  "KILOGRAMO",
    "UND": "UNIDAD",
    "M":   "METRO",
    "JGO": "JUEGO",
    "PAR": "PAR",
    "M2":  "METRO CUADRADO",
    # SET, PAR = JUEGO (equivalentes)
    "SET": "JUEGO",
    "PAR": "JUEGO",
}

C = {
    "OK":    "C6EFCE", "ERR":   "FFC7CE",
    "WARN":  "FFEB9C", "GRIS":  "F2F2F2",
    "HDR":   "1F3864", "HDR2":  "2F4F8F",
    "OK_D":  "375623", "ERR_D": "843C0C",
}


# ═══════════════════════════════════════════════════════════════════════════════
#  DETECCIÓN DE ARCHIVOS
# ═══════════════════════════════════════════════════════════════════════════════

def detectar_archivos(carpeta: str) -> tuple[str | None, str | None]:
    """
    Busca *_SIM.xlsx y *_INT.xlsx en la carpeta.
    Retorna (ruta_sim, ruta_int) — None si no encuentra.
    """
    sim  = glob.glob(os.path.join(carpeta, "*_SIM.xlsx"))
    int_ = glob.glob(os.path.join(carpeta, "*_INT.xlsx"))
    return (sim[0]  if sim  else None,
            int_[0] if int_ else None)


# ═══════════════════════════════════════════════════════════════════════════════
#  PARSEO SIM
# ═══════════════════════════════════════════════════════════════════════════════

def _norm(v) -> str:
    if v is None or (isinstance(v, float) and v != v): return ""
    return str(v).strip().upper()


def parsear_sim(ruta: str) -> pd.DataFrame:
    df = pd.read_excel(ruta, header=None, dtype=str)

    # Detectar fila de encabezado
    fh = None
    for i, row in df.iterrows():
        vals = {str(v).strip().lower() for v in row if pd.notna(v)}
        if {"padre", "mp", "proceso"}.issubset(vals) and \
           any("coef" in v or "consumo" in v for v in vals):
            fh = i
            break
    if fh is None:
        raise ValueError(f"SIM: No se encontró encabezado en {ruta}")

    # Mapear columnas por nombre
    low = {i: str(v).strip().lower() for i, v in df.iloc[fh].items() if pd.notna(v)}
    def b(*pp):
        for i, h in low.items():
            for p in pp:
                import re
                if re.search(p, h): return i
        return None

    ip  = b(r"\bpadre\b")
    im  = b(r"^mp$", r"\bmp\b")
    ir  = b(r"\bproceso\b")
    iud = b(r"^cortes$", r"unidad")
    ic  = b(r"consumo total") or b(r"^consumo$") or b(r"\bcoef\b")
    itr = b(r"^transforma$")

    recs = []
    padre_act = pieza_act = None

    for _, row in df.iloc[fh + 1:].iterrows():
        nivel     = _norm(row.get(0))
        padre_col = _norm(row.get(ip)) if ip is not None else ""
        mp        = _norm(row.get(im)) if im is not None else ""
        proc      = _norm(row.get(ir)) if ir is not None else ""
        ud        = _norm(row.get(iud)) if iud is not None else ""
        coef_raw  = row.get(ic) if ic is not None else None
        trans     = _norm(row.get(itr)) if itr is not None else ""

        # Jerarquía SIM:
        #   Nivel 1 → producto final   (padre_act = producto,    subprod_act = "")
        #   Nivel 2 → subproducto      (padre_act = subproducto, subprod_act = subproducto)
        #   Nivel 3 → pieza            (pieza_act = pieza,       subprod_act = subproducto padre)
        # Las MPs sin nivel explícito heredan el padre actual
        # Jerarquía dinámica — soporta N niveles (2, 3, 4, etc.)
        # Nivel 1 = producto final
        # Nivel 2 = subproducto (tiene guión normalmente)
        # Nivel 3 = pieza
        # Nivel 4+ = sub-pieza (electrónica, etc.)
        # Cualquier nivel con padre explícito actualiza el padre_act
        if nivel == "1":
            padre_act   = padre_col
            pieza_act   = None
            subprod_act = ""
        elif nivel and padre_col:
            # Para nivel 2, 3, 4, etc.: el padre_col ES el nuevo padre activo
            # El subproducto es el nivel 2 (primer nivel con guión o alfanumérico)
            if nivel == "2":
                subprod_act = padre_col
                pieza_act   = None
            else:
                # Nivel 3, 4, 5... → el padre_col es el padre directo de las MPs
                pieza_act = padre_col
            padre_act = padre_col
        elif padre_col:
            padre_act = padre_col

        padre_key = pieza_act if pieza_act else padre_act
        if mp and padre_key:
            try:    coef = float(str(coef_raw).replace(",", "."))
            except: coef = float("nan")
            recs.append({
                "Padre":           padre_key,
                "MP":              mp,
                "Proceso_s":       PROC_HOM.get(proc, proc),
                "UD_s":            UD_MAP.get(ud, ud),
                "Coef_s":          coef,
                "Trans_s":         PROC_HOM.get(trans, trans),
                # Subproducto al que pertenece esta pieza (para corrección Col E)
                # Si el padre ES el subproducto (nivel 2), subprod_act == padre_key
                # Si el padre es una pieza (nivel 3), subprod_act = subproducto de nivel 2
                "Subproducto_ref": subprod_act,
            })

    if not recs:
        raise ValueError(f"SIM: Sin registros válidos en {ruta}")
    return pd.DataFrame(recs).drop_duplicates(["Padre", "MP"], keep="first")


# ═══════════════════════════════════════════════════════════════════════════════
#  PARSEO INTEGRA
# ═══════════════════════════════════════════════════════════════════════════════

def parsear_integra(ruta: str) -> pd.DataFrame:
    import unicodedata

    def _st(s):
        if s is None or (isinstance(s, float) and s != s): return ""
        normalized = unicodedata.normalize("NFD", str(s).strip())
        return normalized.encode("ascii", "ignore").decode("ascii").upper()

    df = pd.read_excel(ruta, header=None, dtype=str)

    # Detectar encabezado: fila con NIVEL + CODIGO ANTIGUO
    fh = None
    for i, row in df.iterrows():
        vals = [_st(v) for v in row if pd.notna(v)]
        if "NIVEL" in vals and any("CODIGO ANTIGUO" in v for v in vals):
            fh = i
            break
    if fh is None:
        raise ValueError(f"Integra: No se encontro encabezado en {ruta}")

    # Mapear columnas por nombre normalizado
    hdrs = {}
    for i, v in df.iloc[fh].items():
        if pd.notna(v):
            hdrs[_st(v)] = i

    in_ = hdrs.get("NIVEL")
    ipa = hdrs.get("CODIGO ANTIGUO PADRE")
    ica = hdrs.get("CODIGO ANTIGUO")
    ipr = hdrs.get("PROCESO")
    itr = hdrs.get("TRANSFORMA")
    iud = hdrs.get("UNIDAD MEDIDA")
    ico = hdrs.get("COEF TOTAL") or hdrs.get("COEF")

    miss = [n for n, v in [("Nivel", in_), ("Cod. antiguo padre", ipa),
                             ("Cod. antiguo", ica), ("Proceso", ipr), ("Coef", ico)]
            if v is None]
    if miss:
        raise ValueError(f"Integra: Columnas no encontradas: {miss}")

    recs = []
    padre_cur = None

    for _, row in df.iloc[fh + 1:].iterrows():
        nivel   = _st(row.get(in_))
        pa      = _st(row.get(ipa))
        ca      = _st(row.get(ica))
        proc_e  = _st(row.get(ipr))
        trans_e = _st(row.get(itr)) if itr else ""
        ud_e    = _st(row.get(iud)) if iud else ""
        coef_r  = row.get(ico)

        # CORRECCIÓN: Actualizar padre_cur cuando el campo CODIGO ANTIGUO PADRE
        # tiene valor — independientemente de si NIVEL está lleno o no.
        # En el reporte de Integra, solo la primera MP de cada padre tiene
        # NIVEL lleno; las siguientes tienen NIVEL vacío pero PADRE puede
        # estar lleno o vacío (forward-fill cuando está vacío).
        if pa and pa not in ("NAN", ""):
            padre_cur = pa
        # Si pa está vacío pero nivel indica un nuevo bloque, también actualizar
        elif nivel and nivel not in ("NAN", "1", "") and pa == "":
            # nivel 2,3,4 sin padre explícito — mantener padre_cur actual
            pass

        if ca and ca != "NAN" and padre_cur:
            try:
                coef = float(str(coef_r).replace(",", "."))
            except Exception:
                coef = float("nan")
            recs.append({
                "Padre":     padre_cur,
                "MP":        ca,
                "Proceso_e": proc_e,
                "Trans_e":   trans_e,
                "UD_e":      ud_e,
                "Coef_e":    coef,
            })

    if not recs:
        raise ValueError(f"Integra: Sin registros validos en {ruta}")
    return pd.DataFrame(recs).drop_duplicates(["Padre", "MP"], keep="first")



def comparar(sim: pd.DataFrame, integra: pd.DataFrame) -> pd.DataFrame:
    """
    LEFT join sobre (Padre, MP).
    Retorna DataFrame con estado por cada dimensión.
    """
    sim["_s"] = True
    integra["_e"] = True

    # OUTER join para detectar en ambas direcciones:
    #   - MPs en SIM pero no en Integra → "FALTA EN INTEGRA"
    #   - MPs en Integra pero no en SIM → "SOLO EN INTEGRA" (error grave)
    mg = pd.merge(sim, integra, on=["Padre", "MP"], how="outer")

    for col in ["Proceso_e", "Trans_e", "UD_e"]:
        mg[col] = mg[col].fillna("")
    for col in ["Proceso_s", "Trans_s", "UD_s"]:
        if col in mg.columns:
            mg[col] = mg[col].fillna("")

    en_s = mg["_s"].notna()  # existe en SIM
    en_e = mg["_e"].notna()  # existe en Integra

    mg["Est_MP"] = mg.apply(
        lambda r: "FALTA EN INTEGRA" if r["_s"] == True and r["_e"] != True
        else ("SOLO EN INTEGRA"    if r["_s"] != True and r["_e"] == True
        else "OK"), axis=1
    )
    # Para filas SOLO EN INTEGRA: _s es NaN → no hay valores del SIM para comparar
    def _ambos(r): return r["_s"] == True and r["_e"] == True

    mg["Est_Proceso"] = mg.apply(
        lambda r: "N/A" if not _ambos(r)
        else ("OK" if r["Proceso_s"] == r["Proceso_e"] else "ERROR"), axis=1)
    mg["Est_Coef"]    = mg.apply(
        lambda r: "N/A" if not _ambos(r)
        else ("OK" if (r["Coef_s"] == r["Coef_s"] and r["Coef_e"] == r["Coef_e"]
                       and abs(float(r["Coef_s"]) - float(r["Coef_e"])) < COEF_TOLERANCIA)
              else "ERROR"), axis=1)
    mg["Est_UD"]      = mg.apply(
        lambda r: "N/A" if not _ambos(r)
        else ("VACÍA" if not r["UD_e"]
              else ("OK" if r["UD_s"] == r["UD_e"] else "ERROR")), axis=1)
    mg["Est_Trans"]   = mg.apply(
        lambda r: "N/A" if not _ambos(r)
        else ("OK" if (not r["Trans_s"] or r["Trans_s"] == r["Trans_e"])
              else "ERROR"), axis=1)

    def global_(r):
        if r["Est_MP"] == "FALTA EN INTEGRA": return "FALTA EN INTEGRA"
        if r["Est_MP"] == "SOLO EN INTEGRA":  return "SOLO EN INTEGRA"
        if any(r[c] in ("ERROR", "VACÍA")
               for c in ["Est_Proceso", "Est_Coef", "Est_UD", "Est_Trans"]):
            return "ERROR"
        return "OK"

    mg["Est_Global"] = mg.apply(global_, axis=1)

    # ── Deduplicar errores Col E por subproducto ──────────────────────────────
    # Si múltiples piezas del mismo subproducto tienen Est_Proceso=ERROR,
    # el error real es UNO SOLO (la Subarea del subproducto en el producto final).
    # Conservar solo la PRIMERA fila por subproducto para Col E.
    # Las demás se marcan como DUPLICADO para no generar correcciones extra.
    if "Subproducto_ref" in mg.columns:
        mask_cole = (
            (mg["Est_Proceso"] == "ERROR") &
            (mg["Subproducto_ref"].notna()) &
            (mg["Subproducto_ref"].str.strip() != "")
        )
        if mask_cole.any():
            subprod_seen = set()
            idx_dup = []
            for idx_r, row in mg[mask_cole].iterrows():
                sp = str(row["Subproducto_ref"]).strip()
                if sp in subprod_seen:
                    idx_dup.append(idx_r)
                else:
                    subprod_seen.add(sp)
            if idx_dup:
                mg.loc[idx_dup, "Est_Proceso"] = "DUPLICADO"
                mg.loc[idx_dup, "Est_Global"]  = "OK"


    mg["_o"] = mg["Est_Global"].map(
        {"FALTA EN INTEGRA": 0, "SOLO EN INTEGRA": 0, "ERROR": 1, "DUPLICADO": 2, "OK": 3}
    ).fillna(9)
    cols = ["Padre", "MP",
            "Proceso_s", "Proceso_e", "Est_Proceso",
            "Coef_s", "Coef_e", "Est_Coef",
            "UD_s", "UD_e", "Est_UD",
            "Trans_s", "Trans_e", "Est_Trans",
            "Est_MP", "Est_Global", "Subproducto_ref"]
    return mg.sort_values(["_o", "Padre", "MP"]).reset_index(drop=True)[cols]


def calcular_stats(res: pd.DataFrame) -> dict:
    total    = len(res)
    falta    = (res["Est_MP"] == "FALTA EN INTEGRA").sum()
    en_ambos = total - falta
    return {
        "total":       total,
        "falta_ep":    int(falta),
        "en_ambos":    int(en_ambos),
        "proc_err":    int((res["Est_Proceso"] == "ERROR").sum()),
        "coef_err":    int((res["Est_Coef"] == "ERROR").sum()),
        "ud_err":      int((res["Est_UD"].isin(["ERROR", "VACÍA"])).sum()),
        "trans_err":   int((res["Est_Trans"] == "ERROR").sum()),
        "global_ok":   int((res["Est_Global"] == "OK").sum()),
        "pct_ok":      round((res["Est_Global"] == "OK").sum() / total * 100, 1)
                       if total else 0.0,
    }


# ═══════════════════════════════════════════════════════════════════════════════
#  REPORTE EXCEL
# ═══════════════════════════════════════════════════════════════════════════════

def _fill(h):  return PatternFill("solid", start_color=h, fgColor=h)
def _F(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, name="Calibri", size=size)
def _b():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def _bg_est(est: str) -> str:
    return {"OK": C["OK"], "ERROR": C["ERR"],
            "FALTA EN INTEGRA": C["WARN"], "VACÍA": C["WARN"],
            "SOLO EN INTEGRA": "FF6B6B",   # rojo intenso — error grave
            "DUPLICADO": "FFF3CD",         # amarillo suave — error agrupado
            "N/A": C["GRIS"]}.get(est, "FFFFFF")


def exportar_reporte(res: pd.DataFrame, stats: dict,
                     carpeta: str, nombre_producto: str) -> str:
    wb = Workbook()

    # ── Hoja 1: Errores ──────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Errores"
    ws.freeze_panes = "A3"

    # Solo filas con algún error
    errores = res[res["Est_Global"] != "OK"].copy()

    # Grupos de encabezado fila 1
    grupos = [
        (1, 2,  "CLAVE",           C["HDR"]),
        (3, 5,  "PROCESO",         "8B4513"),
        (6, 8,  "COEFICIENTE",     "1A5276"),
        (9, 11, "UNIDAD",          "2E6B3E"),
        (12,14, "TRANSFORMA",      "6B2E6B"),
        (15,16, "ESTADO",          C["HDR"]),
    ]
    for c1, c2, lbl, bg in grupos:
        ws.merge_cells(start_row=1, start_column=c1, end_row=1, end_column=c2)
        c = ws.cell(row=1, column=c1, value=lbl)
        c.font = _F(bold=True, color="FFFFFF", size=9)
        c.fill = _fill(bg)
        c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 16

    # Encabezados fila 2
    hdrs = [
        ("Padre", 18), ("MP", 14),
        ("Proceso SIM", 20), ("Proceso Integra", 20), ("Est. Proceso", 12),
        ("Coef SIM", 12), ("Coef Integra", 12), ("Est.", 10),
        ("UD SIM", 12), ("UD Integra", 14), ("Est.", 10),
        ("Trans SIM", 18), ("Trans Integra", 18), ("Est.", 10),
        ("Est. MP", 14), ("Est. Global", 16),
        ("Subproducto\n(Col E guión)", 20),
    ]
    for ci, (h, w) in enumerate(hdrs, 1):
        c = ws.cell(row=2, column=ci, value=h)
        c.font = _F(bold=True, color="FFFFFF", size=9)
        c.fill = _fill(C["HDR2"])
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = _b()
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[2].height = 28
    ws.auto_filter.ref = f"A2:{get_column_letter(len(hdrs))}2"

    for ri, row in errores.iterrows():
        er  = list(errores.index).index(ri) + 3
        rbg = _bg_est(row["Est_Global"])

        def dc(col, val, bg=None, fmt=None, h="left"):
            cell = ws.cell(row=er, column=col, value=val)
            cell.fill = _fill(bg or rbg)
            cell.font = _F(size=9)
            cell.border = _b()
            cell.alignment = Alignment(vertical="center", horizontal=h)
            if fmt: cell.number_format = fmt

        dc(1, row["Padre"]); dc(2, row["MP"])
        dc(3, row["Proceso_s"] or "—"); dc(4, row["Proceso_e"] or "—")
        ws.cell(row=er, column=5, value=row["Est_Proceso"]).fill = _fill(_bg_est(row["Est_Proceso"]))
        ws.cell(row=er, column=5).font = _F(size=9, bold=row["Est_Proceso"] != "OK")
        ws.cell(row=er, column=5).border = _b()
        ws.cell(row=er, column=5).alignment = Alignment(horizontal="center", vertical="center")

        co = None if pd.isna(row["Coef_s"]) else float(row["Coef_s"])
        ce = None if pd.isna(row["Coef_e"]) else float(row["Coef_e"])
        dc(6, co, fmt="#,##0.0000", h="right")
        dc(7, ce, fmt="#,##0.0000", h="right")
        ws.cell(row=er, column=8, value=row["Est_Coef"]).fill = _fill(_bg_est(row["Est_Coef"]))
        ws.cell(row=er, column=8).font = _F(size=9, bold=row["Est_Coef"] != "OK")
        ws.cell(row=er, column=8).border = _b()
        ws.cell(row=er, column=8).alignment = Alignment(horizontal="center", vertical="center")

        dc(9, row["UD_s"] or "—"); dc(10, row["UD_e"] or "—")
        ws.cell(row=er, column=11, value=row["Est_UD"]).fill = _fill(_bg_est(row["Est_UD"]))
        ws.cell(row=er, column=11).font = _F(size=9, bold=row["Est_UD"] != "OK")
        ws.cell(row=er, column=11).border = _b()
        ws.cell(row=er, column=11).alignment = Alignment(horizontal="center", vertical="center")

        dc(12, row["Trans_s"] or "—"); dc(13, row["Trans_e"] or "—")
        ws.cell(row=er, column=14, value=row["Est_Trans"]).fill = _fill(_bg_est(row["Est_Trans"]))
        ws.cell(row=er, column=14).font = _F(size=9, bold=row["Est_Trans"] != "OK")
        ws.cell(row=er, column=14).border = _b()
        ws.cell(row=er, column=14).alignment = Alignment(horizontal="center", vertical="center")

        for col, est in [(15, row["Est_MP"]), (16, row["Est_Global"])]:
            c = ws.cell(row=er, column=col, value=est)
            c.fill = _fill(_bg_est(est))
            c.font = _F(size=9, bold=est != "OK",
                        color=C["ERR_D"] if est == "ERROR"
                        else C["OK_D"] if est == "OK" else "856404")
            c.border = _b()
            c.alignment = Alignment(horizontal="center", vertical="center")

        # Col 17 — Subproducto_ref (solo para errores Col E con guión)
        subp = row.get("Subproducto_ref", "")
        c17 = ws.cell(row=er, column=17, value=subp if subp else "")
        c17.fill = _fill("D9E1F2" if subp else rbg)
        c17.font = _F(size=9, bold=bool(subp), color="1F3864" if subp else "888888")
        c17.border = _b()
        c17.alignment = Alignment(horizontal="center", vertical="center")

    # ── Hoja 2: Resumen ──────────────────────────────────────────────────────
    ws2 = wb.create_sheet("Resumen")
    ws2.column_dimensions["A"].width = 38
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 14

    def titulo(r, txt):
        ws2.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c = ws2.cell(row=r, column=1, value=txt)
        c.font = _F(bold=True, color="FFFFFF", size=12)
        c.fill = _fill(C["HDR"])
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws2.row_dimensions[r].height = 24

    def kpi(r, lbl, n, pct=None, bg=None):
        auto = bg or (C["OK"] if pct is None or pct >= 95
                      else (C["WARN"] if pct >= 70 else C["ERR"]))
        ws2.cell(row=r, column=1, value=lbl).font = _F(bold=True)
        c2 = ws2.cell(row=r, column=2, value=n)
        c2.font = _F(bold=True, size=11)
        c2.fill = _fill(auto)
        c2.alignment = Alignment(horizontal="center")
        if pct is not None:
            c3 = ws2.cell(row=r, column=3, value=pct / 100)
            c3.number_format = "0.0%"
            c3.font = _F(bold=True); c3.fill = _fill(auto)
            c3.alignment = Alignment(horizontal="center")

    f = 1
    titulo(f, f"RESUMEN — {nombre_producto}"); f += 2

    for ci, lbl in enumerate(["Indicador", "Cantidad", "% del total"], 1):
        c = ws2.cell(row=f, column=ci, value=lbl)
        c.font = _F(bold=True, color="FFFFFF", size=9)
        c.fill = _fill(C["HDR2"])
        c.alignment = Alignment(horizontal="center")
    f += 1

    kpi(f, "Total registros SIM",         stats["total"],      bg="D9E1F2"); f += 1
    kpi(f, "Falta en Integra",            stats["falta_ep"],
        round(stats["falta_ep"] / stats["total"] * 100, 1) if stats["total"] else 0,
        bg=C["WARN"] if stats["falta_ep"] else C["OK"]); f += 1
    kpi(f, "Proceso incorrecto",          stats["proc_err"],
        round(stats["proc_err"] / max(stats["en_ambos"], 1) * 100, 1),
        bg=C["ERR"] if stats["proc_err"] else C["OK"]); f += 1
    kpi(f, "Coeficiente incorrecto",      stats["coef_err"],
        round(stats["coef_err"] / max(stats["en_ambos"], 1) * 100, 1),
        bg=C["ERR"] if stats["coef_err"] else C["OK"]); f += 1
    kpi(f, "Unidad incorrecta o vacía",   stats["ud_err"],
        round(stats["ud_err"] / max(stats["en_ambos"], 1) * 100, 1),
        bg=C["ERR"] if stats["ud_err"] else C["OK"]); f += 1
    kpi(f, "Transforma incorrecta",       stats["trans_err"],
        round(stats["trans_err"] / max(stats["en_ambos"], 1) * 100, 1),
        bg=C["ERR"] if stats["trans_err"] else C["OK"]); f += 1
    f += 1
    kpi(f, "Registros 100% correctos",    stats["global_ok"],  stats["pct_ok"]); f += 1

    # Nota de corrección automática
    f += 1
    nota = ws2.cell(row=f, column=1,
        value="► Ejecuta integra_corrector.py para corregir automáticamente en Integra.")
    nota.font = _F(bold=True, color=C["HDR2"], size=9)
    ws2.merge_cells(start_row=f, start_column=1, end_row=f, end_column=3)

    ruta_out = os.path.join(carpeta, REPORTE_NOMBRE)
    wb.save(ruta_out)
    return ruta_out


# ═══════════════════════════════════════════════════════════════════════════════
#  INTERFAZ GRÁFICA
# ═══════════════════════════════════════════════════════════════════════════════

class Lanzador(tk.Tk):

    def __init__(self):
        super().__init__()
        self.title("Comparador ERP — Lanzador v1.0")
        self.geometry("640x540")
        self.minsize(580, 480)
        self.configure(bg="#F0F4F8")

        self._carpeta      = tk.StringVar()
        self._sim_path     = tk.StringVar()
        self._int_path     = tk.StringVar()
        self._msg          = tk.StringVar(value="Selecciona la carpeta del producto.")
        # Guardados tras el análisis para pasarlos al corrector
        self._sim_full     = None   # ruta completa *_SIM.xlsx
        self._int_full     = None   # ruta completa *_INT.xlsx
        self._carpeta_full = None   # carpeta del producto
        self._stats_cache  = None   # stats del último análisis
        self._btn_corregir = None   # referencia al botón de corrección

        self._build()
        self._centrar()

    def _build(self):
        # Cabecera
        hdr = tk.Frame(self, bg="#1F3864", pady=14)
        hdr.pack(fill="x")
        tk.Label(hdr, text="⚙  COMPARADOR ERP",
                 font=("Calibri", 18, "bold"), bg="#1F3864", fg="white").pack()
        tk.Label(hdr, text="Selecciona la carpeta del producto — detecta SIM e Integra automáticamente",
                 font=("Calibri", 9), bg="#1F3864", fg="#BDD0F0").pack()

        body = tk.Frame(self, bg="#F0F4F8", padx=28, pady=16)
        body.pack(fill="both", expand=True)
        body.columnconfigure(1, weight=1)

        # Selector de carpeta
        tk.Label(body, text="📁  Carpeta del producto:",
                 font=("Calibri", 10, "bold"), bg="#F0F4F8", fg="#2D3748")\
            .grid(row=0, column=0, sticky="w", pady=6)
        tk.Entry(body, textvariable=self._carpeta, font=("Calibri", 9),
                 bg="white", relief="solid", bd=1)\
            .grid(row=0, column=1, padx=(8, 8), sticky="ew")
        tk.Button(body, text="Examinar…", font=("Calibri", 9),
                  bg="#4A90D9", fg="white", relief="flat", padx=10,
                  cursor="hand2", command=self._sel_carpeta)\
            .grid(row=0, column=2, sticky="ew")

        # Archivos detectados (readonly)
        tk.Label(body, text="📄  SIM detectado:",
                 font=("Calibri", 9), bg="#F0F4F8", fg="#4A5568")\
            .grid(row=1, column=0, sticky="w", pady=2)
        tk.Entry(body, textvariable=self._sim_path, font=("Calibri", 8),
                 bg="#F7F7F7", relief="flat", state="readonly")\
            .grid(row=1, column=1, columnspan=2, padx=(8, 0), sticky="ew")

        tk.Label(body, text="📄  Integra detectado:",
                 font=("Calibri", 9), bg="#F0F4F8", fg="#4A5568")\
            .grid(row=2, column=0, sticky="w", pady=2)
        tk.Entry(body, textvariable=self._int_path, font=("Calibri", 8),
                 bg="#F7F7F7", relief="flat", state="readonly")\
            .grid(row=2, column=1, columnspan=2, padx=(8, 0), sticky="ew")

        # Separador
        tk.Frame(body, height=2, bg="#CBD5E0")\
            .grid(row=3, column=0, columnspan=3, sticky="ew", pady=(14, 10))

        # Botón principal
        tk.Button(body, text="▶   ANALIZAR Y GENERAR REPORTE",
                  font=("Calibri", 12, "bold"), bg="#2F7D2F", fg="white",
                  activebackground="#1F5C1F", relief="flat",
                  padx=24, pady=10, cursor="hand2", command=self._ejecutar)\
            .grid(row=4, column=0, columnspan=3, pady=(0, 8))

        # Botón corrector — oculto hasta que haya errores corregibles
        self._btn_corregir = tk.Button(
            body, text="🔧   CORREGIR AUTOMÁTICAMENTE EN INTEGRA",
            font=("Calibri", 11, "bold"), bg="#8B2500", fg="white",
            activebackground="#6B1A00", relief="flat",
            padx=20, pady=8, cursor="hand2",
            command=self._corregir,
        )
        # No se muestra hasta que haya errores detectados
        # self._btn_corregir.grid(row=...) se llama en _run cuando hay errores

        # Barra de progreso
        self._bar = ttk.Progressbar(body, mode="indeterminate", length=480)
        self._bar.grid(row=6, column=0, columnspan=3, sticky="ew", pady=(0, 6))

        # Estado
        tk.Label(body, textvariable=self._msg, font=("Calibri", 9, "italic"),
                 bg="#F0F4F8", fg="#4A5568", wraplength=560, justify="left")\
            .grid(row=7, column=0, columnspan=3, sticky="w")

        # Log
        lf = tk.LabelFrame(body, text=" Log ",
                           bg="#F0F4F8", font=("Calibri", 9, "bold"), fg="#4A5568")
        lf.grid(row=8, column=0, columnspan=3, sticky="nsew", pady=(10, 0))
        body.rowconfigure(8, weight=1)

        self._log = tk.Text(lf, height=8, font=("Consolas", 9),
                            bg="#1A202C", fg="#A0AEC0",
                            relief="flat", state="disabled", wrap="word")
        sb = ttk.Scrollbar(lf, command=self._log.yview)
        self._log.configure(yscrollcommand=sb.set)
        self._log.pack(side="left", fill="both", expand=True, padx=(4, 0), pady=4)
        sb.pack(side="right", fill="y", pady=4)

        # Pie
        pie = tk.Frame(self, bg="#E2E8F0", pady=5)
        pie.pack(fill="x", side="bottom")
        tk.Label(pie, text="*_SIM.xlsx  +  *_INT.xlsx  →  reporte_errores.xlsx",
                 font=("Calibri", 8), bg="#E2E8F0", fg="#718096").pack()

    def _centrar(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(
            f"+{(self.winfo_screenwidth()-w)//2}"
            f"+{(self.winfo_screenheight()-h)//2}"
        )

    def _sel_carpeta(self):
        carpeta = filedialog.askdirectory(
            title="Selecciona la carpeta del producto",
            initialdir=CARPETA_RAIZ if os.path.isdir(CARPETA_RAIZ) else os.path.expanduser("~"),
        )
        if not carpeta:
            return

        self._carpeta.set(carpeta)
        sim, int_ = detectar_archivos(carpeta)

        self._sim_path.set(os.path.basename(sim)  if sim  else "⚠ No encontrado")
        self._int_path.set(os.path.basename(int_) if int_ else "⚠ No encontrado")

        if sim and int_:
            self._msg.set("✔ Archivos detectados. Haz clic en Analizar.")
            self._log_add(f"Carpeta: {carpeta}")
            self._log_add(f"SIM:     {os.path.basename(sim)}")
            self._log_add(f"Integra: {os.path.basename(int_)}")
            # Ocultar botón corrector al cambiar de carpeta
            if self._btn_corregir:
                self._btn_corregir.grid_remove()
            self._stats_cache = None
        else:
            falta = []
            if not sim:  falta.append("*_SIM.xlsx")
            if not int_: falta.append("*_INT.xlsx")
            self._msg.set(f"⚠ Faltan archivos: {', '.join(falta)}")

    def _ejecutar(self):
        carpeta = self._carpeta.get().strip()
        if not carpeta or not os.path.isdir(carpeta):
            messagebox.showerror("Error", "Selecciona una carpeta válida.")
            return

        sim, int_ = detectar_archivos(carpeta)
        if not sim:
            messagebox.showerror("Error", "No se encontró archivo *_SIM.xlsx en la carpeta.")
            return
        if not int_:
            messagebox.showerror("Error", "No se encontró archivo *_INT.xlsx en la carpeta.")
            return

        self._bar.start(10)
        self._msg.set("⏳ Procesando…")
        threading.Thread(
            target=self._run, args=(carpeta, sim, int_), daemon=True
        ).start()

    def _run(self, carpeta, sim_path, int_path):
        try:
            nombre = os.path.basename(carpeta)

            self._log_add("── [1/3] Leyendo SIM…")
            df_sim = parsear_sim(sim_path)
            self._log_add(f"        ✓ {len(df_sim):,} registros")

            self._log_add("── [2/3] Leyendo Integra…")
            df_int = parsear_integra(int_path)
            self._log_add(f"        ✓ {len(df_int):,} registros")

            self._log_add("── [3/3] Comparando y generando reporte…")
            res    = comparar(df_sim, df_int)
            stats  = calcular_stats(res)
            ruta   = exportar_reporte(res, stats, carpeta, nombre)

            errores_total = (stats["falta_ep"] + stats["proc_err"] +
                             stats["coef_err"] + stats["ud_err"] +
                             stats["trans_err"])

            self._log_add("─" * 50)
            self._log_add(f"✅ Completado — {nombre}")
            self._log_add(f"   Total SIM           : {stats['total']:,}")
            self._log_add(f"   Falta en Integra     : {stats['falta_ep']:,}")
            self._log_add(f"   Proceso incorrecto   : {stats['proc_err']:,}")
            self._log_add(f"   Coeficiente incorrecto: {stats['coef_err']:,}")
            self._log_add(f"   Unidad incorrecta    : {stats['ud_err']:,}")
            self._log_add(f"   Transforma incorrecta: {stats['trans_err']:,}")
            self._log_add(f"   Registros OK         : {stats['global_ok']:,}  ({stats['pct_ok']}%)")
            self._log_add(f"   Reporte guardado en  : {ruta}")

            self._msg.set(
                f"✅ {stats['total']:,} registros | "
                f"{errores_total:,} errores | "
                f"{stats['pct_ok']}% OK | "
                f"reporte_errores.xlsx guardado"
            )

            messagebox.showinfo(
                "✅ Análisis completado",
                f"Producto: {nombre}\n\n"
                f"  Total registros:       {stats['total']:>6,}\n"
                f"  Falta en Integra:      {stats['falta_ep']:>6,}\n"
                f"  Proceso incorrecto:    {stats['proc_err']:>6,}\n"
                f"  Coeficiente incorrecto:{stats['coef_err']:>6,}\n"
                f"  Unidad incorrecta:     {stats['ud_err']:>6,}\n"
                f"  Transforma incorrecta: {stats['trans_err']:>6,}\n\n"
                f"  Registros OK:          {stats['global_ok']:>6,}  ({stats['pct_ok']}%)\n\n"
                f"Reporte guardado en:\n{ruta}"
            )

            # Guardar contexto para el corrector
            self._sim_full     = sim_path
            self._int_full     = int_path
            self._carpeta_full = carpeta
            self._stats_cache  = stats

            # Mostrar botón corrector solo si hay errores corregibles
            # (proceso o unidad — los que el corrector ya sabe tratar)
            errores_corregibles = stats["proc_err"] + stats["ud_err"]
            if errores_corregibles > 0:
                self.after(0, lambda: self._btn_corregir.grid(
                    row=5, column=0, columnspan=3, pady=(4, 4)
                ))
                self.after(0, lambda: self._log_add(
                    f"   ── {errores_corregibles} errores corregibles detectados "
                    f"(proceso + unidad). Usa el botón rojo para corregir en Integra."
                ))
            else:
                # Ocultar botón si no hay nada que corregir
                self.after(0, lambda: self._btn_corregir.grid_remove())

            # Abrir carpeta en Windows
            if os.name == "nt":
                self.after(400, lambda: os.startfile(carpeta))

        except Exception as e:
            self._log_add(f"❌ {e}")
            self._msg.set(f"❌ {e}")
            messagebox.showerror("Error", str(e))
        finally:
            self._bar.stop()

    def _corregir(self):
        """
        Lanza el corrector automático en un hilo separado.
        Usa la misma infraestructura de login que main.py:
          crear_driver() + hacer_login() + navegar_a_estructura_producto()
        """
        if not self._sim_full or not self._int_full:
            messagebox.showerror("Error", "Primero ejecuta el análisis.")
            return

        stats = self._stats_cache or {}
        errores = stats.get("proc_err", 0) + stats.get("ud_err", 0)

        confirm = messagebox.askyesno(
            "Confirmar corrección automática",
            f"Se corregirán {errores} errores en Integra:\n\n"
            f"  • Proceso incorrecto:  {stats.get('proc_err', 0):>4}\n"
            f"  • Unidad incorrecta:   {stats.get('ud_err', 0):>4}\n\n"
            f"El script abrirá Chrome, hará login automático\n"
            f"y ejecutará las correcciones.\n\n"
            f"¿Deseas continuar?",
        )
        if not confirm:
            return

        # Deshabilitar ambos botones durante la corrección
        self._btn_corregir.config(state="disabled", text="⏳ Corrigiendo en Integra…")
        self._bar.start(10)
        self._msg.set("⏳ Abriendo Chrome y conectando a Integra…")

        threading.Thread(
            target=self._run_corrector,
            args=(self._sim_full, self._int_full),
            daemon=True,
        ).start()

    def _run_corrector(self, sim_path, int_path):
        """
        Corrector completamente independiente.
        Lee .env directamente — no depende de ningún módulo externo.
        """
        driver = None
        try:
            import sys as _sys
            import time
            if PROYECTO_RAIZ not in _sys.path:
                _sys.path.insert(0, PROYECTO_RAIZ)
            os.chdir(PROYECTO_RAIZ)

            # ── 1. Leer .env ──────────────────────────────────────────────
            env_path = os.path.join(PROYECTO_RAIZ, ".env")
            if not os.path.exists(env_path):
                raise RuntimeError(f"No se encontró .env en: {env_path}")

            env_vars = {}
            with open(env_path, encoding="utf-8") as f:
                for line in f:
                    line = line.strip()
                    if line and not line.startswith("#") and "=" in line:
                        k, _, v = line.partition("=")
                        env_vars[k.strip()] = v.strip()

            url_login = env_vars.get("URL_LOGIN", "")
            url_paso2 = env_vars.get("URL_PASO2", "")
            usuario   = env_vars.get("ERP_USUARIO", "")
            password  = env_vars.get("ERP_PASSWORD", "")
            headless  = env_vars.get("HEADLESS", "False").lower() == "true"
            timeout   = int(env_vars.get("TIMEOUT", "10"))

            if not url_login or not usuario or not password:
                raise RuntimeError(
                    "Faltan credenciales en .env\n"
                    "Verifica: URL_LOGIN, ERP_USUARIO, ERP_PASSWORD"
                )

            # ── 2. Abrir Chrome ───────────────────────────────────────────
            self._log_add("── [C1/5] Iniciando Chrome…")
            from selenium import webdriver
            from selenium.webdriver.chrome.options import Options
            from selenium.webdriver.common.by import By
            from selenium.webdriver.common.keys import Keys
            from selenium.webdriver.support.ui import WebDriverWait
            from selenium.webdriver.support import expected_conditions as EC

            opts = Options()
            if headless:
                opts.add_argument("--headless=new")
            opts.add_argument("--start-maximized")
            opts.add_argument("--disable-notifications")

            try:
                from webdriver_manager.chrome import ChromeDriverManager
                from selenium.webdriver.chrome.service import Service
                driver = webdriver.Chrome(
                    service=Service(ChromeDriverManager().install()),
                    options=opts,
                )
            except Exception:
                driver = webdriver.Chrome(options=opts)

            driver.implicitly_wait(timeout)
            self._log_add("        ✓ Chrome iniciado")

            # ── 3. Login ──────────────────────────────────────────────────
            self._log_add(f"── [C2/5] Login en Integra…")
            driver.get(url_login)
            time.sleep(2)

            wait = WebDriverWait(driver, timeout)
            campo_user = None
            for sel in [
                (By.NAME,  "usuario"),
                (By.NAME,  "j_username"),
                (By.XPATH, "//input[@type='text'][1]"),
                (By.XPATH, "//input[contains(@id,'user') or contains(@name,'user')]"),
            ]:
                try:
                    campo_user = wait.until(EC.presence_of_element_located(sel))
                    break
                except Exception:
                    continue

            if not campo_user:
                raise RuntimeError(
                    f"No se encontró campo usuario en: {url_login}"
                )

            campo_user.clear()
            campo_user.send_keys(usuario)
            campo_pass = driver.find_element(By.XPATH, "//input[@type='password']")
            campo_pass.clear()
            campo_pass.send_keys(password)
            campo_pass.send_keys(Keys.RETURN)
            time.sleep(3)

            # Verificar login: el ERP redirige fuera de la página de login.
            # Login exitoso = la URL cambió a algo que NO es la página de login.
            # Obtenemos el path de login para comparar solo esa parte.
            from urllib.parse import urlparse
            login_path = urlparse(url_login).path.rstrip("/")  # ej: /PRO83
            current_path = urlparse(driver.current_url).path.rstrip("/")

            # Seguimos en login si el path actual == path de login
            # O si hay un campo de password todavía visible (login rechazado)
            aun_en_login = (current_path == login_path)
            if not aun_en_login:
                try:
                    driver.find_element(By.XPATH, "//input[@type='password']")
                    aun_en_login = True  # campo password visible = login rechazado
                except Exception:
                    pass  # no hay campo password = login exitoso

            if aun_en_login:
                raise RuntimeError(
                    "Login fallido — ERP rechazó las credenciales.\n"
                    "Verifica ERP_USUARIO y ERP_PASSWORD en el .env"
                )
            self._log_add("        ✓ Login exitoso")

            # ── 4. Navegar a Estructura de Producto ───────────────────────
            self._log_add("── [C3/5] Navegando a Estructura de Producto…")
            driver.get(url_paso2)
            time.sleep(2)
            self._log_add("        ✓ Módulo abierto")

            # ── 5. Ejecutar correcciones ──────────────────────────────────
            self._log_add("── [C4/5] Cargando módulo corrector…")
            from procesador_corrector import procesar_correcciones
            self._log_add("── [C5/5] Ejecutando correcciones en Integra…")
            resultado = procesar_correcciones(driver, sim_path, int_path)

            ok     = resultado.get("exitosos", 0)
            fallos = resultado.get("fallidos", 0)

            self._log_add("─" * 50)
            self._log_add("✅ Corrección completada")
            self._log_add(f"   Corregidos : {ok}/{ok+fallos}")
            self._log_add(f"   Fallidos   : {fallos}")
            if resultado.get("errores"):
                for e in resultado["errores"][:5]:
                    self._log_add(
                        f"   ✘ [{e.get('tipo','')}] "
                        f"Padre={e.get('padre','')} MP={e.get('mp','')} "
                        f"→ {str(e.get('error',''))[:55]}"
                    )

            self._msg.set(f"✅ {ok} corregidos | {fallos} fallidos")
            messagebox.showinfo(
                "✅ Corrección completada",
                f"  Corregidos: {ok}\n"
                f"  Fallidos:   {fallos}\n\n"
                f"Reporte: data/output/reporte_corrector.xlsx"
            )

        except Exception as exc:
            self._log_add(f"❌ Corrector: {exc}")
            self._msg.set(f"❌ {exc}")
            messagebox.showerror("Error en corrección", str(exc))

        finally:
            if driver:
                try: driver.quit()
                except Exception: pass
            self._bar.stop()
            self.after(0, lambda: self._btn_corregir.config(
                state="normal",
                text="🔧   CORREGIR AUTOMÁTICAMENTE EN INTEGRA",
            ))


    def _log_add(self, texto):
        def _ins():
            self._log.configure(state="normal")
            self._log.insert("end", texto + "\n")
            self._log.see("end")
            self._log.configure(state="disabled")
        self.after(0, _ins)


# ═══════════════════════════════════════════════════════════════════════════════
#  PUNTO DE ENTRADA
# ═══════════════════════════════════════════════════════════════════════════════

if __name__ == "__main__":
    Lanzador().mainloop()
