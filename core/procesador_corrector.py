# ============================================================
#  core/procesador_corrector.py
#  Orquesta las correcciones de Sección y Unidad de Medida
#  sobre MPs ya existentes en Integra.
#
#  Misma arquitectura que procesador_paso3.py:
#    - Checkpoint JSON para reanudar en caso de interrupción
#    - Reintentos configurables para errores Selenium
#    - Errores críticos (no reintentables) aislados
#    - Reporte Excel de auditoría al finalizar
#    - Integración con memoria para evitar reprocesar
#
#  Fuente de datos:
#    Lee los mismos archivos SIM e Integra que el comparador
#    y calcula automáticamente qué corregir — no requiere
#    un Excel adicional de correcciones.
#
#  Uso desde main.py (o directamente):
#    from procesador_corrector import procesar_correcciones
#    procesar_correcciones(driver, sim_path, integra_path)
# ============================================================

import json
import logging
import os
import time
from datetime import datetime
from dataclasses import dataclass, field
from typing import Literal

import openpyxl
import pandas as pd
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from selenium.webdriver.remote.webdriver import WebDriver
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.keys import Keys

# ── Constantes inline — sin dependencias externas ────────────
LOGIN_INDICADOR  = None   # no se usa en el corrector
MAX_REINTENTOS   = 3
REINTENTO_ESPERA = 2
URL_PASO2        = None   # se usa la URL ya cargada en el driver

from formulario_corrector import (
    FormularioCorrector,
    MPNoEncontradaError,
    SeccionNoEncontradaError,
    UnidadNoEncontradaError,
)

def sesion_activa(driver, indicador):
    """Verificación básica de sesión — detecta redirección al login."""
    try:
        url = driver.current_url.lower()
        return "login" not in url and "faces/login" not in url
    except Exception:
        return False

logger = logging.getLogger("erp_automation")

CHECKPOINT_CORRECTOR = "data/progress_corrector.json"
REPORTE_CORRECTOR    = "data/output/reporte_corrector.xlsx"

# Homologación Sección SIM → Integra (igual que el comparador)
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
    "TAPI": "TAPICERIA",
}

UD_MAP = {
    "KG":  "KILOGRAMO",
    "UND": "UNIDAD",
    "M":   "METRO",
    "JGO": "JUEGO",
    "PAR": "PAR",
}


# ══════════════════════════════════════════════════════════════
#  MODELO DE CORRECCIÓN
# ══════════════════════════════════════════════════════════════

@dataclass
class Correccion:
    tipo:           Literal["SECCION", "UNIDAD"]
    padre:          str   # Código antiguo del Padre (para SECCION)
    mp:             str   # Código antiguo de la MP
    valor_actual:   str   # Lo que tiene Integra hoy
    valor_correcto: str   # Lo que debe quedar (del SIM)
    estado:         str = "PENDIENTE"
    tipo_error:     str = ""
    detalle:        str = ""


# ══════════════════════════════════════════════════════════════
#  CÁLCULO DE CORRECCIONES (desde los Excels)
# ══════════════════════════════════════════════════════════════

def _norm(v) -> str:
    if v is None or (isinstance(v, float) and v != v): return ""
    return str(v).strip().upper()


def calcular_correcciones(sim_path: str, integra_path: str) -> list[Correccion]:
    """
    Lee ambos Excels y genera la lista exacta de correcciones.
    Solo incluye MPs que YA EXISTEN en Integra pero tienen el valor incorrecto.
    """
    # ── Parsear SIM ────────────────────────────────────────────
    df_sim = pd.read_excel(sim_path, header=None, dtype=str)
    sim_recs = []
    padre_act = pieza_act = None

    for _, row in df_sim.iloc[6:].iterrows():
        nivel     = _norm(row.get(0))
        padre_col = _norm(row.get(2))
        mp        = _norm(row.get(3))
        proc      = _norm(row.get(5))
        ud        = _norm(row.get(7))

        if nivel == "1":
            padre_act = padre_col; pieza_act = None
        elif nivel in ("2", "3"):
            pieza_act = padre_col

        padre_key = pieza_act if pieza_act else padre_act
        if mp and padre_key:
            sim_recs.append({
                "Padre": padre_key,
                "MP":    mp,
                "Proceso_s": PROC_HOM.get(proc, proc),
                "UD_s":      UD_MAP.get(ud, ud),
            })

    df_s = pd.DataFrame(sim_recs).drop_duplicates(["Padre", "MP"], keep="first")

    # ── Parsear Integra ────────────────────────────────────────
    df_int = pd.read_excel(integra_path, header=None, dtype=str)
    int_recs = []
    padre_cur = None

    for _, row in df_int.iloc[5:].iterrows():
        nivel   = _norm(row.get(0))
        cod_ap  = _norm(row.get(3))   # Código antiguo padre
        cod_ant = _norm(row.get(5))   # Código antiguo MP
        proc_e  = _norm(row.get(10))  # Proceso
        ud_e    = _norm(row.get(13))  # Unidad medida

        if nivel and nivel != "NAN" and cod_ap:
            padre_cur = cod_ap
        if cod_ant and padre_cur:
            int_recs.append({
                "Padre":     padre_cur,
                "MP":        cod_ant,
                "Proceso_e": proc_e,
                "UD_e":      ud_e,
            })

    df_i = pd.DataFrame(int_recs).drop_duplicates(["Padre", "MP"], keep="first")

    # ── Detectar diferencias ───────────────────────────────────
    mg = pd.merge(df_s, df_i, on=["Padre", "MP"], how="inner")  # INNER: solo MPs que existen en ambos

    correcciones: list[Correccion] = []

    for _, r in mg.iterrows():
        # Sección incorrecta
        if r["Proceso_s"] and r["Proceso_e"] and r["Proceso_s"] != r["Proceso_e"]:
            correcciones.append(Correccion(
                tipo="SECCION",
                padre=r["Padre"],
                mp=r["MP"],
                valor_actual=r["Proceso_e"],
                valor_correcto=r["Proceso_s"],
            ))

        # Unidad incorrecta o vacía
        if r["UD_s"] and r["UD_e"] and r["UD_s"] != r["UD_e"]:
            correcciones.append(Correccion(
                tipo="UNIDAD",
                padre=r["Padre"],
                mp=r["MP"],
                valor_actual=r["UD_e"],
                valor_correcto=r["UD_s"],
            ))

    logger.info(
        f"[Corrector] Correcciones calculadas: "
        f"{sum(1 for c in correcciones if c.tipo=='SECCION')} sección | "
        f"{sum(1 for c in correcciones if c.tipo=='UNIDAD')} unidad"
    )
    return correcciones


# ══════════════════════════════════════════════════════════════
#  CHECKPOINT
# ══════════════════════════════════════════════════════════════

def _cargar_checkpoint() -> dict:
    if not os.path.exists(CHECKPOINT_CORRECTOR):
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}
    try:
        with open(CHECKPOINT_CORRECTOR, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}


def _guardar_checkpoint(estado: dict) -> None:
    os.makedirs(os.path.dirname(CHECKPOINT_CORRECTOR), exist_ok=True)
    with open(CHECKPOINT_CORRECTOR, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=2)


def _borrar_checkpoint() -> None:
    if os.path.exists(CHECKPOINT_CORRECTOR):
        os.remove(CHECKPOINT_CORRECTOR)


def _recuperar_estado(driver: WebDriver) -> None:
    try:
        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
        time.sleep(1)
    except Exception:
        pass


# ══════════════════════════════════════════════════════════════
#  PROCESADOR PRINCIPAL
# ══════════════════════════════════════════════════════════════

def procesar_correcciones(
    driver: WebDriver,
    sim_path: str,
    integra_path: str,
) -> dict:
    """
    Orquesta todas las correcciones de Sección y Unidad.

    Errores CRÍTICOS (no reintentables):
      - MPNoEncontradaError       → la MP no aparece en la tabla del padre
      - SeccionNoEncontradaError  → el valor no existe en el dropdown
      - UnidadNoEncontradaError   → la unidad no existe en el dropdown

    Errores REINTENTABLES:
      - Cualquier otro error Selenium (timeout, stale, etc.)
    """
    logger.info("[Corrector] Calculando correcciones desde Excels…")
    correcciones = calcular_correcciones(sim_path, integra_path)

    if not correcciones:
        logger.info("[Corrector] No hay correcciones pendientes. Todo OK.")
        return {"exitosos": 0, "fallidos": 0, "errores": []}

    formulario = FormularioCorrector(driver)
    estado     = _cargar_checkpoint()
    inicio     = estado["ultimo_indice"] + 1
    total      = len(correcciones)

    if inicio > 0:
        logger.info(f"[Corrector] Reanudando desde corrección {inicio + 1}/{total}")

    # Separar por tipo para procesar en orden: primero unidades, luego secciones
    # (unidades son en módulo distinto, más simples; secciones requieren BOM)
    unidades  = [c for c in correcciones if c.tipo == "UNIDAD"]
    secciones = [c for c in correcciones if c.tipo == "SECCION"]
    orden     = unidades + secciones  # procesar unidades primero

    logger.info(f"[Corrector] Plan: {len(unidades)} unidades + {len(secciones)} secciones = {total} total")

    for idx in range(inicio, total):
        c        = orden[idx]
        num      = idx + 1

        logger.info(
            f"[Corrector] {num}/{total} — {c.tipo} | "
            f"Padre={c.padre!r} MP={c.mp!r} | "
            f"{c.valor_actual!r} → {c.valor_correcto!r}"
        )

        # ── Verificar sesión ─────────────────────────────────
        if not sesion_activa(driver, LOGIN_INDICADOR):
            logger.warning("⚠️  Sesión expirada en Corrector.")
            print("\n" + "=" * 55)
            print("  Sesión expirada. Inicia sesión y presiona ENTER.")
            print("=" * 55)
            input("  → ENTER: ")
            driver.get(URL_PASO2)
            time.sleep(2)

        exito      = False
        detalle    = ""
        tipo_error = ""

        for intento in range(1, MAX_REINTENTOS + 1):
            try:
                if c.tipo == "UNIDAD":
                    exito, detalle = _corregir_unidad(formulario, c)
                else:
                    exito, detalle = _corregir_seccion(formulario, c, driver)
                break

            except (MPNoEncontradaError, SeccionNoEncontradaError,
                    UnidadNoEncontradaError) as exc:
                # Errores críticos — no tiene sentido reintentar
                detalle    = str(exc)
                tipo_error = type(exc).__name__
                logger.error(f"✘ [Corrector] Error crítico fila {num}: {exc}")
                break

            except Exception as exc:
                detalle    = str(exc)
                tipo_error = "ERROR_SELENIUM"
                logger.warning(
                    f"[Corrector] Intento {intento}/{MAX_REINTENTOS} "
                    f"fallido fila {num}: {exc}"
                )
                if intento < MAX_REINTENTOS:
                    _recuperar_estado(driver)
                    # Volver a la URL base antes de reintentar
                    driver.get(URL_PASO2)
                    time.sleep(2)
                else:
                    logger.error(f"✘ [Corrector] Error definitivo fila {num}: {exc}")

        # ── Actualizar estado ────────────────────────────────
        c.estado     = "OK" if exito else "FALLO"
        c.detalle    = detalle
        c.tipo_error = tipo_error

        if exito:
            logger.info(
                f"✔ [Corrector] {c.tipo} corregida — "
                f"Padre={c.padre!r} MP={c.mp!r}"
            )
            estado["exitosos"] += 1
        else:
            logger.error(f"✘ [Corrector] Fila {num} fallida — {detalle}")
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila":           num,
                "tipo":           c.tipo,
                "padre":          c.padre,
                "mp":             c.mp,
                "valor_actual":   c.valor_actual,
                "valor_correcto": c.valor_correcto,
                "tipo_error":     tipo_error or "ERROR_ERP",
                "error":          detalle,
            })

        estado["ultimo_indice"] = idx
        _guardar_checkpoint(estado)

    # ── Reporte y cierre ─────────────────────────────────────
    _generar_reporte(orden, estado["errores"])
    _borrar_checkpoint()
    _imprimir_resumen(estado, total)
    return estado


# ══════════════════════════════════════════════════════════════
#  FLUJOS INDIVIDUALES
# ══════════════════════════════════════════════════════════════

def _corregir_seccion(
    formulario: FormularioCorrector,
    c: Correccion,
    driver: WebDriver,
) -> tuple[bool, str]:
    """
    Corrige la Sección de una MP existente en el BOM.
    Retorna (exito, detalle).
    """
    driver.get(URL_PASO2)
    time.sleep(1.5)

    formulario.buscar_padre(c.padre)
    formulario.activar_tab_materia_prima()
    # Las filas siempre están en modo edición — no hay click_editar_fila
    idx = formulario.encontrar_indice_fila_mp(c.mp)
    formulario.cambiar_seccion(idx, c.valor_correcto)
    formulario.click_guardar_bom()
    formulario.click_confirmar_si()
    exito, detalle = formulario.obtener_resultado_bom()
    return exito, detalle


def _corregir_unidad(
    formulario: FormularioCorrector,
    c: Correccion,
) -> tuple[bool, str]:
    """
    Corrige la Unidad de Medida de una MP en Variables de Materiales.
    Retorna (exito, detalle).
    """
    formulario.abrir_variables_materiales()

    if not formulario.buscar_mp_en_variables(c.mp):
        raise MPNoEncontradaError(
            f"MP '{c.mp}' no encontrada en Variables de Materiales."
        )

    formulario.click_editar_variables()
    formulario.cambiar_unidad_medida(c.valor_correcto)
    formulario.click_guardar_variables()

    return True, f"Unidad cambiada: '{c.valor_actual}' → '{c.valor_correcto}'"


# ══════════════════════════════════════════════════════════════
#  REPORTE EXCEL DE AUDITORÍA
# ══════════════════════════════════════════════════════════════

def _generar_reporte(correcciones: list[Correccion], errores: list[dict]) -> None:
    os.makedirs("data/output", exist_ok=True)
    ahora      = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    total      = len(correcciones)
    exitosos   = sum(1 for c in correcciones if c.estado == "OK")
    fallidos   = total - exitosos

    borde = Border(
        left=Side(style="thin",   color="BFBFBF"),
        right=Side(style="thin",  color="BFBFBF"),
        top=Side(style="thin",    color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF"),
    )
    fill_ok   = PatternFill("solid", fgColor="E2EFDA")
    fill_err  = PatternFill("solid", fgColor="FCE4D6")
    fill_crit = PatternFill("solid", fgColor="FF0000")
    fill_hdr  = PatternFill("solid", fgColor="1F3864")
    fill_res  = PatternFill("solid", fgColor="D6E4F0")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Correcciones"

    # Título
    ws.merge_cells("A1:J1")
    c = ws["A1"]
    c.value     = "REPORTE CORRECCIONES — SECCIÓN Y UNIDAD DE MEDIDA"
    c.font      = Font(bold=True, size=13, color="FFFFFF")
    c.fill      = fill_hdr
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    # Resumen
    for i, (lbl, val) in enumerate([
        ("Fecha:",        ahora),
        ("Total:",        total),
        ("Exitosos:",     exitosos),
        ("Fallidos:",     fallidos),
        ("Tasa éxito:",   f"{exitosos/total*100:.1f}%" if total else "0%"),
    ], start=2):
        ws[f"A{i}"] = lbl; ws[f"A{i}"].font = Font(bold=True)
        ws[f"B{i}"] = val
        for col in "AB":
            ws[f"{col}{i}"].fill = fill_res

    # Encabezados
    fila_enc  = 8
    encabezados = ["#", "Tipo", "Padre", "MP",
                   "Valor actual\n(Integra)", "Valor correcto\n(SIM)",
                   "Estado", "Tipo Error", "Detalle", "Fecha/Hora"]
    anchos      = [5,    10,     20,     16,
                   26,                    26,
                   10,     22,             55,          20]

    for col, (t, a) in enumerate(zip(encabezados, anchos), 1):
        c = ws.cell(row=fila_enc, column=col, value=t)
        c.font      = Font(bold=True, color="FFFFFF")
        c.fill      = fill_hdr
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = borde
        ws.column_dimensions[get_column_letter(col)].width = a
    ws.row_dimensions[fila_enc].height = 32

    # Datos
    for i, corr in enumerate(correcciones, start=1):
        fila_xl   = fila_enc + i
        es_critico = corr.tipo_error in (
            "MPNoEncontradaError", "SeccionNoEncontradaError",
            "UnidadNoEncontradaError"
        )
        fill = (fill_crit if es_critico and corr.estado == "FALLO"
                else fill_err if corr.estado == "FALLO"
                else fill_ok)

        for col, val in enumerate([
            i,
            corr.tipo,
            corr.padre,
            corr.mp,
            corr.valor_actual,
            corr.valor_correcto,
            corr.estado,
            corr.tipo_error,
            corr.detalle,
            ahora,
        ], 1):
            c = ws.cell(row=fila_xl, column=col, value=val)
            c.fill   = fill
            c.border = borde
            c.alignment = Alignment(
                vertical="center",
                horizontal="center" if col in (1, 2, 7) else "left",
                wrap_text=(col == 9),
            )
            if col == 7:
                c.font = Font(
                    bold=True,
                    color="843C0C" if corr.estado == "FALLO" else "375623"
                )
            if col == 8 and es_critico and corr.estado == "FALLO":
                c.font = Font(bold=True, color="FFFFFF")

    ws.freeze_panes = f"A{fila_enc + 1}"
    ws.auto_filter.ref = (
        f"A{fila_enc}:{get_column_letter(len(encabezados))}"
        f"{fila_enc + len(correcciones)}"
    )

    wb.save(REPORTE_CORRECTOR)
    logger.info(f"[Corrector] Reporte guardado: {REPORTE_CORRECTOR}")


def _imprimir_resumen(estado: dict, total: int) -> None:
    logger.info("=" * 55)
    logger.info("[CORRECTOR] RESUMEN FINAL")
    logger.info(
        f"  Total : {total} | "
        f"✔ {estado['exitosos']} | ✘ {estado['fallidos']}"
    )
    if estado["errores"]:
        for e in estado["errores"]:
            logger.info(
                f"  [{e['tipo']:<8}] Padre={e['padre']} MP={e['mp']} "
                f"[{e.get('tipo_error','')}] → {e['error'][:60]}"
            )
    logger.info("=" * 55)
