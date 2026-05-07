# ============================================================
#  core/reporte.py
#  Genera el Excel de auditoría con evidencia del proceso.
# ============================================================

import logging
import os
from datetime import datetime

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config.settings import REPORTE_PATH

logger = logging.getLogger("erp_automation")

# ── Paleta de colores ────────────────────────────────────────
C_HEADER_BG   = "1F3864"   # azul oscuro — encabezado
C_HEADER_FG   = "FFFFFF"   # blanco — texto encabezado
C_OK_BG       = "E2EFDA"   # verde suave — fila exitosa
C_OK_BADGE    = "375623"   # verde oscuro — texto badge OK
C_ERR_BG      = "FCE4D6"   # rojo suave — fila fallida
C_ERR_BADGE   = "843C0C"   # rojo oscuro — texto badge ERROR
C_RESUMEN_BG  = "D6E4F0"   # azul claro — sección resumen
C_ZEBRA       = "F5F5F5"   # gris muy claro — filas alternas


def generar_reporte(registros: list[dict], errores: list[dict]) -> None:
    os.makedirs(os.path.dirname(REPORTE_PATH), exist_ok=True)

    errores_idx = {e["fila"]: e["error"] for e in errores}
    total       = len(registros)
    exitosos    = total - len(errores)
    fallidos    = len(errores)
    ahora       = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    wb = openpyxl.Workbook()

    # ── Hoja 1: Detalle completo ─────────────────────────────
    ws = wb.active
    ws.title = "Detalle"
    _construir_hoja_detalle(ws, registros, errores_idx, total, exitosos, fallidos, ahora)

    # ── Hoja 2: Solo fallidos (para reingresar si hace falta) ─
    fallidos_lista = [
        {"fila": e["fila"], "descripcion": e["descripcion"],
         "cod_antiguo": e["cod_antiguo"], "error": e["error"]}
        for e in errores
    ]
    if fallidos_lista:
        ws2 = wb.create_sheet("Fallidos")
        _construir_hoja_fallidos(ws2, fallidos_lista)

    wb.save(REPORTE_PATH)
    logger.info(f"Reporte de auditoría guardado en: {REPORTE_PATH}")
    logger.info(f"  Total: {total} | Exitosos: {exitosos} | Fallidos: {fallidos}")


# ── Hoja Detalle ─────────────────────────────────────────────
def _construir_hoja_detalle(ws, registros, errores_idx,
                             total, exitosos, fallidos, ahora):
    borde = _borde_fino()

    # ── Título ───────────────────────────────────────────────
    ws.merge_cells("A1:F1")
    c = ws["A1"]
    c.value = "REPORTE DE AUDITORÍA — CARGA MASIVA ERP"
    c.font      = Font(bold=True, size=14, color=C_HEADER_FG)
    c.fill      = PatternFill("solid", fgColor=C_HEADER_BG)
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # ── Metadatos ────────────────────────────────────────────
    meta = [
        ("Fecha de ejecución:", ahora),
        ("Total registros:",    total),
        ("✔ Exitosos:",         exitosos),
        ("✘ Fallidos:",         fallidos),
        ("Tasa de éxito:",      f"{(exitosos/total*100):.1f}%" if total else "0%"),
    ]
    for i, (label, valor) in enumerate(meta, start=2):
        ws[f"A{i}"] = label
        ws[f"A{i}"].font = Font(bold=True)
        ws[f"B{i}"] = valor
        ws[f"A{i}"].fill = PatternFill("solid", fgColor=C_RESUMEN_BG)
        ws[f"B{i}"].fill = PatternFill("solid", fgColor=C_RESUMEN_BG)
    fila_inicio_tabla = len(meta) + 3   # fila 8

    # ── Encabezados de tabla ─────────────────────────────────
    encabezados = ["#", "Descripción", "Código Antiguo",
                   "Estado", "Detalle", "Fecha/Hora"]
    anchos      = [6,    45,            22,              12,  50,    20]

    for col, (titulo, ancho) in enumerate(zip(encabezados, anchos), 1):
        c = ws.cell(row=fila_inicio_tabla, column=col, value=titulo)
        c.font      = Font(bold=True, color=C_HEADER_FG)
        c.fill      = PatternFill("solid", fgColor=C_HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border    = borde
        ws.column_dimensions[get_column_letter(col)].width = ancho
    ws.row_dimensions[fila_inicio_tabla].height = 20

    # ── Filas de datos ───────────────────────────────────────
    fill_ok  = PatternFill("solid", fgColor=C_OK_BG)
    fill_err = PatternFill("solid", fgColor=C_ERR_BG)
    fill_zeb = PatternFill("solid", fgColor=C_ZEBRA)

    for i, fila in enumerate(registros, start=1):
        fila_excel = fila_inicio_tabla + i
        error_msg  = errores_idx.get(i)
        es_error   = error_msg is not None
        fill       = fill_err if es_error else (fill_ok if i % 2 == 0 else fill_zeb)
        estado_txt = "ERROR" if es_error else "OK"
        estado_col = C_ERR_BADGE if es_error else C_OK_BADGE

        valores = [
            i,
            fila["descripcion"],
            fila["cod_antiguo"],
            estado_txt,
            error_msg or "Registro guardado correctamente",
            ahora,
        ]
        for col, val in enumerate(valores, 1):
            c = ws.cell(row=fila_excel, column=col, value=val)
            c.fill      = fill
            c.border    = borde
            c.alignment = Alignment(vertical="center", wrap_text=(col == 5))
            if col == 4:   # badge Estado
                c.font      = Font(bold=True, color=estado_col)
                c.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[fila_excel].height = 18

    # Congelar encabezados
    ws.freeze_panes = f"A{fila_inicio_tabla + 1}"

    # Filtro automático
    ultima_fila = fila_inicio_tabla + len(registros)
    ws.auto_filter.ref = (
        f"A{fila_inicio_tabla}:F{ultima_fila}"
    )


# ── Hoja Fallidos ────────────────────────────────────────────
def _construir_hoja_fallidos(ws, fallidos_lista):
    borde = _borde_fino()

    ws.merge_cells("A1:D1")
    c = ws["A1"]
    c.value     = "REGISTROS FALLIDOS — Requieren revisión manual"
    c.font      = Font(bold=True, size=12, color=C_HEADER_FG)
    c.fill      = PatternFill("solid", fgColor="843C0C")
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 24

    encabezados = ["Fila original", "Descripción", "Código Antiguo", "Error del ERP"]
    anchos      = [14,              45,             22,               70]
    for col, (titulo, ancho) in enumerate(zip(encabezados, anchos), 1):
        c = ws.cell(row=2, column=col, value=titulo)
        c.font      = Font(bold=True, color=C_HEADER_FG)
        c.fill      = PatternFill("solid", fgColor=C_HEADER_BG)
        c.alignment = Alignment(horizontal="center")
        c.border    = borde
        ws.column_dimensions[get_column_letter(col)].width = ancho

    fill_err = PatternFill("solid", fgColor=C_ERR_BG)
    for i, e in enumerate(fallidos_lista, start=3):
        valores = [e["fila"], e["descripcion"], e["cod_antiguo"], e["error"]]
        for col, val in enumerate(valores, 1):
            c = ws.cell(row=i, column=col, value=val)
            c.fill      = fill_err
            c.border    = borde
            c.alignment = Alignment(vertical="center", wrap_text=(col == 4))
        ws.row_dimensions[i].height = 18

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:D{len(fallidos_lista) + 2}"


# ── Helper ───────────────────────────────────────────────────
def _borde_fino() -> Border:
    lado = Side(style="thin", color="BFBFBF")
    return Border(left=lado, right=lado, top=lado, bottom=lado)
