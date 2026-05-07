#!/usr/bin/env python3
# ============================================================
#  auditoria.py
#  Compara los Excel de entrada del Paso 5 contra los reportes
#  de salida y genera un Excel de auditoría con:
#    - Lo que se esperaba procesar
#    - Lo que quedó registrado como exitoso
#    - Las diferencias / pendientes
#
#  NO requiere navegador ni conexión al ERP.
#
#  Uso:
#    python auditoria.py                    → audita todos los productos
#    python auditoria.py --producto 730238  → audita un producto específico
#    python auditoria.py --paso 4           → solo audita Paso 4
#    python auditoria.py --paso 5           → solo audita Paso 5
#    python auditoria.py --paso 4 5         → audita ambos
# ============================================================

import os
import sys
import argparse
from datetime import datetime

import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Rutas ─────────────────────────────────────────────────────
EXCEL_PASO4     = "data/input/datos_registros_ensa_subp.xlsx"
CARPETA_PASO5   = "data/input/paso5"
REPORTE_PASO4   = "data/output/reporte_paso4.xlsx"
REPORTE_PASO5   = "data/output/reporte_paso5.xlsx"
REPORTE_AUDIT   = "data/output/auditoria.xlsx"

# ── Estilos ───────────────────────────────────────────────────
C_HDR_BG   = "1F3864"
C_HDR_FG   = "FFFFFF"
C_OK       = "E2EFDA"
C_OK_FONT  = "375623"
C_WARN     = "FFF2CC"
C_WARN_FONT= "7F6000"
C_ERR      = "FCE4D6"
C_ERR_FONT = "843C0C"
C_RES      = "D6E4F0"
C_PEND     = "F4CCCC"


def _borde():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def _celda(ws, row, col, value, fill_color=None, bold=False,
           font_color="000000", wrap=False, center=False):
    c = ws.cell(row=row, column=col, value=value)
    if fill_color:
        c.fill = PatternFill("solid", fgColor=fill_color)
    c.font   = Font(bold=bold, color=font_color)
    c.border = _borde()
    c.alignment = Alignment(
        vertical="center",
        wrap_text=wrap,
        horizontal="center" if center else "left"
    )
    return c


# ══════════════════════════════════════════════════════════════
#  AUDITORÍA PASO 4
# ══════════════════════════════════════════════════════════════

def auditar_paso4() -> dict:
    """
    Compara datos_registros_ensa_subp.xlsx (entrada) contra
    reporte_paso4.xlsx (salida).
    Retorna dict con listas: ok, pendientes, errores.
    """
    resultado = {"ok": [], "pendientes": [], "errores": []}

    if not os.path.exists(EXCEL_PASO4):
        print(f"  ⚠️  No se encontró el Excel de entrada: {EXCEL_PASO4}")
        return resultado
    if not os.path.exists(REPORTE_PASO4):
        print(f"  ⚠️  No se encontró el reporte: {REPORTE_PASO4}")
        return resultado

    # Leer entrada
    df_entrada = pd.read_excel(EXCEL_PASO4, dtype=str, engine="openpyxl")
    df_entrada.columns = [c.strip() for c in df_entrada.columns]
    df_entrada = df_entrada.fillna("").applymap(str.strip)

    col_padre = "Padre"
    if col_padre not in df_entrada.columns:
        print(f"  ⚠️  Columna '{col_padre}' no encontrada en {EXCEL_PASO4}")
        return resultado

    padres_esperados = set(
        df_entrada[col_padre].str.strip()
        .replace("", None).dropna().tolist()
    )

    # Leer reporte de salida
    try:
        df_reporte = pd.read_excel(
            REPORTE_PASO4, sheet_name="Detalle Paso 4",
            header=7, dtype=str, engine="openpyxl"
        )
        df_reporte.columns = [c.strip() for c in df_reporte.columns]
        df_reporte = df_reporte.fillna("").applymap(str.strip)
    except Exception as exc:
        print(f"  ⚠️  Error leyendo reporte Paso 4: {exc}")
        return resultado

    # Padres procesados exitosamente
    col_estado = "Estado" if "Estado" in df_reporte.columns else df_reporte.columns[7]
    col_padre_rep = "Padre" if "Padre" in df_reporte.columns else df_reporte.columns[1]

    padres_ok = set(
        df_reporte[df_reporte[col_estado].str.upper() == "OK"][col_padre_rep]
        .str.strip().tolist()
    )
    padres_error = set(
        df_reporte[df_reporte[col_estado].str.upper() == "ERROR"][col_padre_rep]
        .str.strip().tolist()
    )

    for padre in sorted(padres_esperados):
        fila_entrada = df_entrada[df_entrada[col_padre] == padre].iloc[0] \
            if not df_entrada[df_entrada[col_padre] == padre].empty else None

        descripcion = fila_entrada.get("Descripción", "") if fila_entrada is not None else ""
        tipo_reg    = fila_entrada.get("Tipo registro", "") if fila_entrada is not None else ""

        if padre in padres_ok:
            resultado["ok"].append({
                "padre": padre, "descripcion": descripcion,
                "tipo_registro": tipo_reg, "estado": "OK"
            })
        elif padre in padres_error:
            fila_err = df_reporte[df_reporte[col_padre_rep] == padre]
            error = fila_err.iloc[0].get("Sub-paso / Error", "Error desconocido") \
                if not fila_err.empty else "Error desconocido"
            resultado["errores"].append({
                "padre": padre, "descripcion": descripcion,
                "tipo_registro": tipo_reg, "estado": "ERROR", "detalle": error
            })
        else:
            resultado["pendientes"].append({
                "padre": padre, "descripcion": descripcion,
                "tipo_registro": tipo_reg, "estado": "PENDIENTE"
            })

    return resultado


# ══════════════════════════════════════════════════════════════
#  AUDITORÍA PASO 5
# ══════════════════════════════════════════════════════════════

def auditar_paso5(filtro_producto: str = None) -> dict:
    """
    Por cada archivo Excel en data/input/paso5/:
      - Cuenta componentes y MP esperados
      - Compara contra reporte_paso5.xlsx
    """
    resultado = {"productos": [], "resumen": {}}

    if not os.path.exists(CARPETA_PASO5):
        print(f"  ⚠️  Carpeta no encontrada: {CARPETA_PASO5}")
        return resultado

    archivos = [
        os.path.join(CARPETA_PASO5, f)
        for f in sorted(os.listdir(CARPETA_PASO5))
        if f.endswith(".xlsx") and not f.startswith("~")
    ]

    if filtro_producto:
        archivos = [a for a in archivos if filtro_producto in os.path.basename(a)]

    if not archivos:
        print("  ⚠️  No se encontraron archivos en la carpeta paso5.")
        return resultado

    # Cargar reporte de salida
    reporte_ok = set()
    reporte_err = {}
    if os.path.exists(REPORTE_PASO5):
        try:
            df_rep = pd.read_excel(
                REPORTE_PASO5, sheet_name="Detalle Paso 5",
                header=7, dtype=str, engine="openpyxl"
            )
            df_rep.columns = [c.strip() for c in df_rep.columns]
            df_rep = df_rep.fillna("").applymap(str.strip)
            col_est = "Estado" if "Estado" in df_rep.columns else df_rep.columns[5]
            col_pad = "Padre"  if "Padre"  in df_rep.columns else df_rep.columns[2]
            col_det = "Detalle" if "Detalle" in df_rep.columns else df_rep.columns[6]

            for _, row in df_rep.iterrows():
                padre = row.get(col_pad, "").strip()
                estado = row.get(col_est, "").strip().upper()
                if estado == "OK":
                    reporte_ok.add(padre)
                elif estado == "ERROR":
                    reporte_err[padre] = row.get(col_det, "Error")
        except Exception as exc:
            print(f"  ⚠️  Error leyendo reporte Paso 5: {exc}")

    from core.excel_reader_paso5 import cargar_datos_paso5

    total_esp_comp = 0
    total_esp_mp   = 0
    total_ok       = 0
    total_pend     = 0
    total_err      = 0

    for ruta in archivos:
        nombre = os.path.basename(ruta)
        try:
            registros = cargar_datos_paso5(ruta)
        except Exception as exc:
            resultado["productos"].append({
                "archivo": nombre,
                "registros": [],
                "error_lectura": str(exc),
            })
            continue

        detalle_registros = []
        for reg in registros:
            padre   = reg["padre"]
            n_comp  = len(reg["componentes"])
            n_mp    = len(reg["mp_directas"])

            total_esp_comp += n_comp
            total_esp_mp   += n_mp

            if padre in reporte_ok:
                estado  = "OK"
                detalle = "Procesado correctamente"
                total_ok += 1
            elif padre in reporte_err:
                estado  = "ERROR"
                detalle = reporte_err[padre]
                total_err += 1
            else:
                estado  = "PENDIENTE"
                detalle = "No procesado aún"
                total_pend += 1

            detalle_registros.append({
                "padre":       padre,
                "descripcion": reg.get("descripcion", ""),
                "componentes": n_comp,
                "mp_directas": n_mp,
                "estado":      estado,
                "detalle":     detalle,
            })

        resultado["productos"].append({
            "archivo":   nombre,
            "registros": detalle_registros,
            "error_lectura": None,
        })

    resultado["resumen"] = {
        "total_padres":    total_ok + total_pend + total_err,
        "ok":              total_ok,
        "pendientes":      total_pend,
        "errores":         total_err,
        "comp_esperados":  total_esp_comp,
        "mp_esperadas":    total_esp_mp,
    }
    return resultado


# ══════════════════════════════════════════════════════════════
#  GENERAR REPORTE EXCEL
# ══════════════════════════════════════════════════════════════

def generar_reporte_auditoria(result_p4: dict, result_p5: dict) -> None:
    os.makedirs("data/output", exist_ok=True)
    ahora = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    wb    = openpyxl.Workbook()

    # ── Hoja 1: Resumen General ───────────────────────────────
    ws = wb.active
    ws.title = "Resumen"

    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value     = f"AUDITORÍA GENERAL — {ahora}"
    c.font      = Font(bold=True, size=14, color=C_HDR_FG)
    c.fill      = PatternFill("solid", fgColor=C_HDR_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # Resumen Paso 4
    fila = 3
    _celda(ws, fila, 1, "PASO 4 — Registros Ensamble",
           fill_color=C_HDR_BG, bold=True, font_color=C_HDR_FG)
    ws.merge_cells(f"A{fila}:F{fila}")
    fila += 1

    p4_ok   = len(result_p4.get("ok", []))
    p4_pend = len(result_p4.get("pendientes", []))
    p4_err  = len(result_p4.get("errores", []))
    p4_tot  = p4_ok + p4_pend + p4_err

    for lbl, val, color in [
        ("Total esperados",  p4_tot,  C_RES),
        ("✔ Procesados OK",  p4_ok,   C_OK),
        ("⏳ Pendientes",    p4_pend, C_WARN),
        ("✘ Con error",      p4_err,  C_ERR),
        ("Tasa completitud", f"{p4_ok/p4_tot*100:.1f}%" if p4_tot else "0%", C_RES),
    ]:
        _celda(ws, fila, 1, lbl, fill_color=color, bold=True)
        _celda(ws, fila, 2, val, fill_color=color)
        ws.column_dimensions["A"].width = 25
        ws.column_dimensions["B"].width = 20
        fila += 1

    # Resumen Paso 5
    fila += 1
    _celda(ws, fila, 1, "PASO 5 — Componentes y MP",
           fill_color=C_HDR_BG, bold=True, font_color=C_HDR_FG)
    ws.merge_cells(f"A{fila}:F{fila}")
    fila += 1

    res5 = result_p5.get("resumen", {})
    p5_tot  = res5.get("total_padres", 0)
    p5_ok   = res5.get("ok", 0)
    p5_pend = res5.get("pendientes", 0)
    p5_err  = res5.get("errores", 0)

    for lbl, val, color in [
        ("Total padres",       p5_tot,  C_RES),
        ("✔ Procesados OK",    p5_ok,   C_OK),
        ("⏳ Pendientes",      p5_pend, C_WARN),
        ("✘ Con error",        p5_err,  C_ERR),
        ("Comp. esperados",    res5.get("comp_esperados", 0), C_RES),
        ("MP esperadas",       res5.get("mp_esperadas", 0),   C_RES),
        ("Tasa completitud",   f"{p5_ok/p5_tot*100:.1f}%" if p5_tot else "0%", C_RES),
    ]:
        _celda(ws, fila, 1, lbl, fill_color=color, bold=True)
        _celda(ws, fila, 2, val, fill_color=color)
        fila += 1

    # ── Hoja 2: Detalle Paso 4 ───────────────────────────────
    ws4 = wb.create_sheet("Detalle Paso 4")
    encabezados = ["#", "Padre", "Descripción", "Tipo Registro", "Estado", "Detalle"]
    anchos      = [6,   18,      40,             20,              12,       50]

    ws4.merge_cells("A1:F1")
    c = ws4["A1"]
    c.value     = "AUDITORÍA PASO 4 — Registros de Ensamble"
    c.font      = Font(bold=True, size=12, color=C_HDR_FG)
    c.fill      = PatternFill("solid", fgColor=C_HDR_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")

    for col, (t, a) in enumerate(zip(encabezados, anchos), 1):
        c = ws4.cell(row=2, column=col, value=t)
        c.font      = Font(bold=True, color=C_HDR_FG)
        c.fill      = PatternFill("solid", fgColor=C_HDR_BG)
        c.alignment = Alignment(horizontal="center")
        c.border    = _borde()
        ws4.column_dimensions[get_column_letter(col)].width = a

    todos_p4 = (
        [(r, "OK")        for r in result_p4.get("ok", [])] +
        [(r, "PENDIENTE") for r in result_p4.get("pendientes", [])] +
        [(r, "ERROR")     for r in result_p4.get("errores", [])]
    )
    todos_p4.sort(key=lambda x: x[0]["padre"])

    COLOR_ESTADO = {"OK": C_OK, "PENDIENTE": C_WARN, "ERROR": C_ERR}
    FONT_ESTADO  = {"OK": C_OK_FONT, "PENDIENTE": C_WARN_FONT, "ERROR": C_ERR_FONT}

    for i, (reg, estado) in enumerate(todos_p4, start=1):
        fila_xl = i + 2
        color   = COLOR_ESTADO.get(estado, C_RES)
        for col, val in enumerate([
            i, reg["padre"], reg.get("descripcion", ""),
            reg.get("tipo_registro", ""), estado,
            reg.get("detalle", "OK" if estado == "OK" else "Pendiente"),
        ], 1):
            c = ws4.cell(row=fila_xl, column=col, value=val)
            c.fill   = PatternFill("solid", fgColor=color)
            c.border = _borde()
            c.alignment = Alignment(vertical="center", wrap_text=(col == 6))
            if col == 5:
                c.font = Font(bold=True, color=FONT_ESTADO.get(estado, "000000"))
                c.alignment = Alignment(horizontal="center", vertical="center")

    ws4.freeze_panes = "A3"
    ws4.auto_filter.ref = f"A2:F{len(todos_p4)+2}"

    # ── Hoja 3+: Detalle Paso 5 por producto ─────────────────
    for prod in result_p5.get("productos", []):
        nombre_hoja = prod["archivo"].replace(".xlsx", "")[:31]
        wsp = wb.create_sheet(nombre_hoja)

        if prod.get("error_lectura"):
            wsp["A1"] = f"Error leyendo archivo: {prod['error_lectura']}"
            continue

        wsp.merge_cells("A1:G1")
        c = wsp["A1"]
        c.value     = f"Auditoría: {prod['archivo']}"
        c.font      = Font(bold=True, size=12, color=C_HDR_FG)
        c.fill      = PatternFill("solid", fgColor=C_HDR_BG)
        c.alignment = Alignment(horizontal="center", vertical="center")

        enc = ["#", "Padre", "Descripción", "Componentes", "MP Directas", "Estado", "Detalle"]
        anc = [6,   18,      35,            14,            14,            12,       50]
        for col, (t, a) in enumerate(zip(enc, anc), 1):
            c = wsp.cell(row=2, column=col, value=t)
            c.font      = Font(bold=True, color=C_HDR_FG)
            c.fill      = PatternFill("solid", fgColor=C_HDR_BG)
            c.alignment = Alignment(horizontal="center")
            c.border    = _borde()
            wsp.column_dimensions[get_column_letter(col)].width = a

        for i, reg in enumerate(prod["registros"], start=1):
            estado  = reg["estado"]
            color   = COLOR_ESTADO.get(estado, C_RES)
            fila_xl = i + 2
            for col, val in enumerate([
                i, reg["padre"], reg.get("descripcion", ""),
                reg["componentes"], reg["mp_directas"],
                estado, reg["detalle"],
            ], 1):
                c = wsp.cell(row=fila_xl, column=col, value=val)
                c.fill   = PatternFill("solid", fgColor=color)
                c.border = _borde()
                c.alignment = Alignment(vertical="center", wrap_text=(col == 7))
                if col == 6:
                    c.font = Font(bold=True, color=FONT_ESTADO.get(estado, "000000"))
                    c.alignment = Alignment(horizontal="center", vertical="center")

        wsp.freeze_panes = "A3"
        if prod["registros"]:
            wsp.auto_filter.ref = f"A2:G{len(prod['registros'])+2}"

    wb.save(REPORTE_AUDIT)
    print(f"\n  ✔ Reporte de auditoría guardado: {REPORTE_AUDIT}")


# ══════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Auditoría — compara Excel de entrada vs reportes de salida"
    )
    parser.add_argument(
        "--paso", type=int, nargs="+", choices=[4, 5],
        help="Pasos a auditar (4, 5 o ambos). Sin este arg audita todos."
    )
    parser.add_argument(
        "--producto", type=str, default=None,
        help="Filtrar por nombre de archivo de producto (ej: 730238)"
    )
    args = parser.parse_args()

    pasos = set(args.paso) if args.paso else {4, 5}

    print("\n" + "=" * 55)
    print("  AUDITORÍA — Verificación de procesos")
    print("=" * 55)

    result_p4 = {}
    result_p5 = {}

    if 4 in pasos:
        print("\n  Auditando Paso 4...")
        result_p4 = auditar_paso4()
        p4_ok   = len(result_p4.get("ok", []))
        p4_pend = len(result_p4.get("pendientes", []))
        p4_err  = len(result_p4.get("errores", []))
        print(f"    ✔ OK: {p4_ok} | ⏳ Pendientes: {p4_pend} | ✘ Errores: {p4_err}")

    if 5 in pasos:
        print("\n  Auditando Paso 5...")
        result_p5 = auditar_paso5(args.producto)
        res = result_p5.get("resumen", {})
        print(f"    ✔ OK: {res.get('ok',0)} | ⏳ Pendientes: {res.get('pendientes',0)} | ✘ Errores: {res.get('errores',0)}")
        print(f"    Componentes esperados: {res.get('comp_esperados',0)} | MP esperadas: {res.get('mp_esperadas',0)}")

    generar_reporte_auditoria(result_p4, result_p5)

    print("\n  Resumen:")
    if result_p4:
        tot = len(result_p4.get("ok",[])) + len(result_p4.get("pendientes",[])) + len(result_p4.get("errores",[]))
        ok  = len(result_p4.get("ok",[]))
        print(f"    Paso 4: {ok}/{tot} registros completos "
              f"({ok/tot*100:.1f}%)" if tot else "    Paso 4: sin datos")
    if result_p5 and result_p5.get("resumen"):
        res = result_p5["resumen"]
        tot = res.get("total_padres", 0)
        ok  = res.get("ok", 0)
        print(f"    Paso 5: {ok}/{tot} padres completos "
              f"({ok/tot*100:.1f}%)" if tot else "    Paso 5: sin datos")
    print()


if __name__ == "__main__":
    main()
