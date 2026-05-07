"""
generador_comparativo.py
Genera un Excel de comparativo por cada par de archivos *_SIM.xlsx / *_INT.xlsx
encontrado en una carpeta.

Estructura del Excel generado:
  Hoja1 — Datos SIM (copia exacta, col D convertida a número)
  Hoja2 — Datos INT (copia exacta, col F convertida a número)
  Hoja3 — Dos tablas: SIM (MP / Consumo Total) e INT (MP / Coef total)
           + columnas VERDADERO/FALSO de comparación
  Hoja4 — Dos tablas dinámicas filtradas por discrepancias

Uso:
  python generador_comparativo.py <carpeta>
  python generador_comparativo.py .           ← carpeta actual
"""

import sys
import os
import glob

import pandas as pd
import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter

# ── Colores ───────────────────────────────────────────────────
AZUL_HDR  = "1F3864"
AZUL_CLR  = "2563EB"
GRIS_ALT  = "F2F2F2"
VERDE_OK  = "C6EFCE"
ROJO_ERR  = "FFC7CE"
NARANJA   = "FFEB9C"
BLANCO    = "FFFFFF"

def _b(color="BFBFBF"):
    s = Side(style="thin", color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _font(bold=False, color="000000", size=10):
    return Font(bold=bold, color=color, size=size, name="Calibri")

def _aln(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


# ══════════════════════════════════════════════════════════════
#  LEER DATOS
# ══════════════════════════════════════════════════════════════

def leer_sim(ruta: str) -> pd.DataFrame:
    """Lee SIM desde fila 6 (header=5), convierte col D = MP a número donde aplique."""
    df = pd.read_excel(ruta, header=5, dtype=str)
    col_d = df.columns[3]
    df[col_d] = df[col_d].apply(lambda x: int(float(x)) if pd.notna(x) and str(x).strip().replace(".","").isdigit() else x)
    for c in df.columns:
        if "consumo" in c.lower() and "total" in c.lower():
            df[c] = pd.to_numeric(df[c].astype(str).str.replace(",","."), errors="coerce")
    return df

def leer_int(ruta: str) -> pd.DataFrame:
    """Lee INT desde fila 5 (header=4), convierte col F = Código antiguo a número donde aplique."""
    df = pd.read_excel(ruta, header=4, dtype=str)
    col_f = df.columns[5]
    df[col_f] = df[col_f].apply(lambda x: int(float(x)) if pd.notna(x) and str(x).strip().replace(".","").isdigit() else x)
    for col in df.columns:
        if "coef" in col.lower() and "total" in col.lower():
            df[col] = pd.to_numeric(df[col].astype(str).str.replace(",", "."), errors="coerce")
    return df


# ══════════════════════════════════════════════════════════════
#  ESCRIBIR HOJA DE DATOS (1 ó 2)
# ══════════════════════════════════════════════════════════════

def escribir_hoja_datos(ws, df: pd.DataFrame, titulo: str):
    """Copia el DataFrame al worksheet con formato."""
    ws.title = titulo

    # Encabezados
    for ci, col in enumerate(df.columns, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.font      = _font(bold=True, color="FFFFFF", size=10)
        c.fill      = _fill(AZUL_HDR)
        c.alignment = _aln("center")
        c.border    = _b()
        ws.column_dimensions[get_column_letter(ci)].width = max(12, len(str(col)) + 2)

    # Datos
    for ri, row in enumerate(df.itertuples(index=False), 2):
        fill = _fill(GRIS_ALT) if ri % 2 == 0 else _fill(BLANCO)
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.font      = _font(size=9)
            c.fill      = fill
            c.border    = _b()
            c.alignment = _aln()
            # Número con 4 decimales si es float
            if isinstance(val, float):
                c.number_format = "#,##0.####"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(df.columns))}1"


# ══════════════════════════════════════════════════════════════
#  CONSTRUIR TABLA PIVOT (agrupada por MP / suma de valor)
# ══════════════════════════════════════════════════════════════

def pivot_sim(df_sim: pd.DataFrame) -> pd.DataFrame:
    """MP → Suma Consumo Total."""
    # Detectar columna MP (col D = índice 3)
    col_mp = df_sim.columns[3]
    for c in df_sim.columns:
        if c.strip().upper() in ("MP", "MATERIAL", "MATERIA PRIMA", "COD. MP", "CODIGO MP"):
            col_mp = c; break

    # Detectar columna Consumo Total
    col_val = None
    for c in df_sim.columns:
        if "consumo" in c.lower() and "total" in c.lower():
            col_val = c; break
    if col_val is None:
        for c in df_sim.columns:
            if "consumo" in c.lower():
                col_val = c; break
    if col_val is None:
        col_val = df_sim.columns[8] if len(df_sim.columns) > 8 else df_sim.columns[-1]

    # Asegurar numérico
    df_sim = df_sim.copy()
    df_sim[col_val] = pd.to_numeric(df_sim[col_val].astype(str).str.replace(",","."), errors="coerce").fillna(0)

    grp = df_sim.groupby(col_mp, as_index=False)[col_val].sum()
    grp = grp.rename(columns={col_mp: "MP", col_val: "Suma de Consumo Total"})
    grp["MP"] = grp["MP"].astype(str)
    grp["_sk"] = grp["MP"].apply(lambda x: (0, float(x)) if x.strip().replace(".","").isdigit() else (1, x))
    grp = grp.sort_values("_sk").drop(columns=["_sk"])
    return grp

def pivot_int(df_int: pd.DataFrame) -> pd.DataFrame:
    """MP (código antiguo) → Suma Coef total."""
    # Detectar columna Código antiguo (col F = índice 5)
    col_mp = df_int.columns[5]
    for c in df_int.columns:
        if "antiguo" in c.lower() and "padre" not in c.lower():
            col_mp = c; break

    # Detectar columna Coef total
    col_val = None
    for c in df_int.columns:
        if "coef" in c.lower() and "total" in c.lower():
            col_val = c; break
    if col_val is None:
        for c in df_int.columns:
            if "coef" in c.lower():
                col_val = c; break
    if col_val is None:
        col_val = df_int.columns[15] if len(df_int.columns) > 15 else df_int.columns[-1]

    # Asegurar numérico
    df_int = df_int.copy()
    df_int[col_val] = pd.to_numeric(df_int[col_val].astype(str).str.replace(",","."), errors="coerce").fillna(0)

    grp = df_int.groupby(col_mp, as_index=False)[col_val].sum()
    grp = grp.rename(columns={col_mp: "MP", col_val: "Suma de Coef total"})
    grp["MP"] = grp["MP"].astype(str)
    grp["_sk"] = grp["MP"].apply(lambda x: (0, float(x)) if x.strip().replace(".","").isdigit() else (1, x))
    grp = grp.sort_values("_sk").drop(columns=["_sk"])
    return grp


# ══════════════════════════════════════════════════════════════
#  HOJA 3 — Dos tablas + comparativos VERDADERO/FALSO
# ══════════════════════════════════════════════════════════════

def escribir_hoja3(ws, df_sim, df_int):
    ws.title = "Comparativo"

    pv_sim = pivot_sim(df_sim)
    pv_int = pivot_int(df_int)

    # Merge outer para tener todas las MPs
    pv_sim["MP"] = pv_sim["MP"].astype(str)
    pv_int["MP"] = pv_int["MP"].astype(str)
    merged = pv_sim.merge(pv_int, on="MP", how="outer", suffixes=("_sim","_int"))
    merged["_sortk"] = merged["MP"].apply(lambda x: (0, float(x)) if str(x).replace(".","").isdigit() else (1, x))
    merged = merged.sort_values("_sortk").drop(columns=["_sortk"])

    # Columna: Coef == Consumo (redondeado a 4 decimales)
    merged["Consumo = Coef"] = merged.apply(
        lambda r: "VERDADERO"
        if pd.notna(r["Suma de Consumo Total"]) and pd.notna(r["Suma de Coef total"])
           and round(float(r["Suma de Consumo Total"]), 4) == round(float(r["Suma de Coef total"]), 4)
        else ("FALSO" if pd.notna(r["Suma de Consumo Total"]) and pd.notna(r["Suma de Coef total"])
              else "FALTA"),
        axis=1
    )
    merged["MP existe en ambos"] = merged.apply(
        lambda r: "VERDADERO"
        if pd.notna(r["Suma de Consumo Total"]) and pd.notna(r["Suma de Coef total"])
        else "FALSO",
        axis=1
    )

    # ── Tabla izquierda: SIM ─────────────────────────────────
    col_offset_sim = 2  # Col B
    col_offset_int = 5  # Col E
    col_offset_cmp = 8  # Col H

    hdrs_sim = ["MP (SIM)", "Suma de Consumo Total"]
    hdrs_int = ["MP (INT)", "Suma de Coef total"]
    hdrs_cmp = ["Consumo = Coef", "MP en ambos"]

    for ci, h in enumerate(hdrs_sim, col_offset_sim):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = _font(bold=True, color="FFFFFF"); c.fill = _fill("1F3864")
        c.alignment = _aln("center"); c.border = _b()

    for ci, h in enumerate(hdrs_int, col_offset_int):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = _font(bold=True, color="FFFFFF"); c.fill = _fill("1F5C3E")
        c.alignment = _aln("center"); c.border = _b()

    for ci, h in enumerate(hdrs_cmp, col_offset_cmp):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = _font(bold=True, color="FFFFFF"); c.fill = _fill("7C3AED")
        c.alignment = _aln("center"); c.border = _b()

    for ri, (_, row) in enumerate(merged.iterrows(), 2):
        alt = ri % 2 == 0

        # SIM side
        for ci, val in enumerate([row["MP"], row.get("Suma de Consumo Total")], col_offset_sim):
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = _fill(GRIS_ALT if alt else BLANCO)
            c.font = _font(size=9); c.border = _b()
            c.alignment = _aln("center" if ci == col_offset_sim else "right")
            if isinstance(val, float): c.number_format = "#,##0.####"

        # INT side
        for ci, val in enumerate([row["MP"], row.get("Suma de Coef total")], col_offset_int):
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = _fill(GRIS_ALT if alt else BLANCO)
            c.font = _font(size=9); c.border = _b()
            c.alignment = _aln("center" if ci == col_offset_int else "right")
            if isinstance(val, float): c.number_format = "#,##0.####"

        # Comparativo
        verdad  = row["Consumo = Coef"]
        existe  = row["MP existe en ambos"]

        c1 = ws.cell(row=ri, column=col_offset_cmp, value=verdad)
        c1.fill = _fill(VERDE_OK if verdad == "VERDADERO" else ROJO_ERR)
        c1.font = _font(bold=verdad != "VERDADERO", size=9)
        c1.alignment = _aln("center"); c1.border = _b()

        c2 = ws.cell(row=ri, column=col_offset_cmp + 1, value=existe)
        c2.fill = _fill(VERDE_OK if existe == "VERDADERO" else ROJO_ERR)
        c2.font = _font(bold=existe != "VERDADERO", size=9)
        c2.alignment = _aln("center"); c2.border = _b()

    # Anchos
    for col in [col_offset_sim, col_offset_int]:
        ws.column_dimensions[get_column_letter(col)].width = 16
    for col in [col_offset_sim+1, col_offset_int+1]:
        ws.column_dimensions[get_column_letter(col)].width = 22
    for col in [col_offset_cmp, col_offset_cmp+1]:
        ws.column_dimensions[get_column_letter(col)].width = 18

    ws.freeze_panes = "B2"
    return merged


# ══════════════════════════════════════════════════════════════
#  HOJA 4 — Sólo discrepancias (FALSO)
# ══════════════════════════════════════════════════════════════

def escribir_hoja4(ws, merged: pd.DataFrame):
    ws.title = "Errores"

    falsos = merged[
        (merged["Consumo = Coef"] != "VERDADERO") |
        (merged["MP existe en ambos"] != "VERDADERO")
    ].copy()

    hdrs = [
        ("MP", 16), ("Consumo SIM", 18), ("Coef INT", 18),
        ("Diferencia", 16), ("Consumo = Coef", 18), ("MP en ambos", 16)
    ]

    # Título
    ws.merge_cells(f"A1:{get_column_letter(len(hdrs))}1")
    c = ws.cell(row=1, column=1, value="⚠  DISCREPANCIAS DETECTADAS")
    c.font = _font(bold=True, color="FFFFFF", size=12)
    c.fill = _fill("DC2626")
    c.alignment = _aln("center")

    for ci, (h, w) in enumerate(hdrs, 1):
        c = ws.cell(row=2, column=ci, value=h)
        c.font = _font(bold=True, color="FFFFFF")
        c.fill = _fill(AZUL_HDR)
        c.alignment = _aln("center")
        c.border = _b()
        ws.column_dimensions[get_column_letter(ci)].width = w

    if falsos.empty:
        ws.cell(row=3, column=1, value="✅ Sin discrepancias — SIM e Integra coinciden").font = _font(bold=True, color="15803D")
        return

    for ri, (_, row) in enumerate(falsos.iterrows(), 3):
        sim_v  = row.get("Suma de Consumo Total")
        int_v  = row.get("Suma de Coef total")
        diff   = (float(sim_v) - float(int_v)) if pd.notna(sim_v) and pd.notna(int_v) else None
        verdad = row["Consumo = Coef"]
        existe = row["MP existe en ambos"]
        es_err = verdad != "VERDADERO" or existe != "VERDADERO"

        vals = [row["MP"], sim_v, int_v, diff, verdad, existe]
        for ci, val in enumerate(vals, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill = _fill(ROJO_ERR) if es_err else _fill(NARANJA)
            c.font = _font(bold=ci >= 5, size=9,
                           color=("DC2626" if ci >= 5 and val != "VERDADERO" else "000000"))
            c.alignment = _aln("center" if ci in (1,5,6) else "right")
            c.border = _b()
            if isinstance(val, float):
                c.number_format = "#,##0.####"

    ws.freeze_panes = "A3"

    # Resumen en pie
    pie = falsos.shape[0] + 4
    ws.cell(row=pie, column=1, value=f"Total discrepancias: {len(falsos)}").font = _font(bold=True)
    ws.cell(row=pie+1, column=1, value=f"  Coef diferente: {(falsos['Consumo = Coef']=='FALSO').sum()}").font = _font()
    ws.cell(row=pie+2, column=1, value=f"  MP faltante:    {(falsos['MP existe en ambos']=='FALSO').sum()}").font = _font()


# ══════════════════════════════════════════════════════════════
#  GENERADOR PRINCIPAL
# ══════════════════════════════════════════════════════════════

def generar_comparativo(ruta_sim: str, ruta_int: str) -> str:
    base     = os.path.splitext(ruta_sim)[0].replace("_SIM", "")
    salida   = base + "_COMP.xlsx"
    nombre   = os.path.basename(base)

    print(f"  Procesando: {nombre}")

    df_sim = leer_sim(ruta_sim)
    df_int = leer_int(ruta_int)

    wb = Workbook()

    # Hoja1 — SIM
    ws1 = wb.active
    escribir_hoja_datos(ws1, df_sim, "SIM")

    # Hoja2 — Integra
    ws2 = wb.create_sheet("Integra")
    escribir_hoja_datos(ws2, df_int, "Integra")

    # Hoja3 — Comparativo
    ws3 = wb.create_sheet("Comparativo")
    merged = escribir_hoja3(ws3, df_sim, df_int)

    # Hoja4 — Errores
    ws4 = wb.create_sheet("Errores")
    escribir_hoja4(ws4, merged)

    wb.save(salida)
    print(f"  ✅ Guardado: {os.path.basename(salida)}")
    return salida


def procesar_carpeta(carpeta: str):
    carpeta = os.path.abspath(carpeta)
    sims    = glob.glob(os.path.join(carpeta, "**", "*_SIM.xlsx"), recursive=True)
    sims   += glob.glob(os.path.join(carpeta, "*_SIM.xlsx"))
    sims    = list(set(sims))

    if not sims:
        print(f"❌ No se encontraron archivos *_SIM.xlsx en: {carpeta}")
        return

    print(f"\n📂 Carpeta: {carpeta}")
    print(f"   Encontrados: {len(sims)} producto(s)\n")

    ok = 0; err = 0
    for sim in sorted(sims):
        int_ = sim.replace("_SIM.xlsx", "_INT.xlsx")
        if not os.path.exists(int_):
            print(f"  ⚠ Sin par INT: {os.path.basename(sim)} — omitido")
            err += 1
            continue
        try:
            generar_comparativo(sim, int_)
            ok += 1
        except Exception as e:
            print(f"  ❌ Error en {os.path.basename(sim)}: {e}")
            err += 1

    print(f"\n{'='*40}")
    print(f"  ✅ Generados: {ok}  |  ⚠ Errores: {err}")
    print(f"{'='*40}\n")


# ── Entry point ───────────────────────────────────────────────
if __name__ == "__main__":
    carpeta = sys.argv[1] if len(sys.argv) > 1 else "."
    procesar_carpeta(carpeta)
