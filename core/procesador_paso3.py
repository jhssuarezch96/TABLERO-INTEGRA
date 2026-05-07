# ============================================================
#  core/procesador_paso3.py
#  Orquesta el Paso 3: ingreso de Materia Prima en la tab
#  "MATERIA PRIMA" de la página de Estructura de Producto.
#
#  Misma URL que el Paso 2 — no se navega a otra página.
#
#  Flujo por fila:
#    buscar_codigo_antiguo → tab MATERIA PRIMA → botón "+"
#    → seleccionar_subarea → escribir_y_validar_mp
#    → desperdicio(0) → coef(consumo) → guardar → confirmar
# ============================================================

import json
import logging
import os
import time
from datetime import datetime

import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.remote.webdriver import WebDriver

from config.settings import LOGIN_INDICADOR, MAX_REINTENTOS, REINTENTO_ESPERA
from erp_selectors.erp_selectors_paso2 import URL_PASO2
from core.formulario_paso3 import (
    FormularioPaso3,
    SubareaNoDefinidaError,
    MPNoEncontradoError,
    MPCoincidenciaExactaError,
    UnidadMedidaNoCoincideError,
)
from utils.helpers import sesion_activa
from memoria       import filtrar_no_procesados, registrar_exitosos

logger = logging.getLogger("erp_automation")

CHECKPOINT_PASO3 = "data/progress_paso3.json"
REPORTE_PASO3    = "data/output/reporte_paso3.xlsx"


# ── Checkpoint interno ───────────────────────────────────────

def _cargar_checkpoint() -> dict:
    if not os.path.exists(CHECKPOINT_PASO3):
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}
    try:
        with open(CHECKPOINT_PASO3, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}


def _guardar_checkpoint(estado: dict) -> None:
    os.makedirs(os.path.dirname(CHECKPOINT_PASO3), exist_ok=True)
    with open(CHECKPOINT_PASO3, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=2)


def _borrar_checkpoint() -> None:
    if os.path.exists(CHECKPOINT_PASO3):
        os.remove(CHECKPOINT_PASO3)


# ── Recuperación ante errores ────────────────────────────────

def _recuperar_estado(driver: WebDriver) -> None:
    """Intenta cerrar modales/overlays antes de reintentar."""
    try:
        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
        time.sleep(1)
    except Exception:
        pass


# ── Procesador principal ─────────────────────────────────────

def procesar_paso3(driver: WebDriver, registros: list[dict]) -> dict:
    """
    Procesa cada fila del Excel en el tab Materia Prima.

    Errores CRÍTICOS (no reintentables):
      - SubareaNoDefinidaError  → subarea vacía/NO ENCONTRADO en Excel
      - MPCoincidenciaExactaError → ninguna sugerencia coincide exactamente

    Errores REINTENTABLES:
      - Cualquier otra excepción de Selenium (timeout, stale element, etc.)
    """
    # Filtrar registros ya procesados en memoria (clave: padre/mp)
    # Agregar clave compuesta a cada registro para el filtro
    for r in registros:
        r["_clave_mem"] = f"{r['padre']}/{r['mp']}"
    registros, _ = filtrar_no_procesados("paso3", registros, campo_clave="_clave_mem")
    if not registros:
        logger.info("[Paso 3] Todos los registros ya están en memoria.")
        return {"exitosos": 0, "fallidos": 0, "errores": []}

    formulario = FormularioPaso3(driver)
    estado     = _cargar_checkpoint()
    inicio     = estado["ultimo_indice"] + 1
    total      = len(registros)

    if inicio > 0:
        logger.info(f"[Paso 3] Reanudando desde fila {inicio + 1}/{total}")

    for idx in range(inicio, total):
        fila     = registros[idx]
        num_fila = idx + 1
        padre    = fila["padre"]
        mp       = fila["mp"]
        cortes   = fila.get("cortes", "")
        consumo  = fila["consumo"]
        subarea  = fila["subarea"]

        logger.info(
            f"[Paso 3] Fila {num_fila}/{total} — "
            f"Padre: {padre!r} | MP: {mp!r} | Cortes: {cortes!r} | "
            f"Consumo: {consumo!r} | Subarea: {subarea!r}"
        )

        # ── Verificar sesión ─────────────────────────────────
        if not sesion_activa(driver, LOGIN_INDICADOR):
            logger.warning("⚠️  Sesión expirada en Paso 3.")
            print("\n" + "=" * 55)
            print("  Sesión expirada. Inicia sesión y presiona ENTER.")
            print("=" * 55)
            input("  → ENTER: ")
            driver.get(URL_PASO2)
            time.sleep(2)

        # ── Errores críticos del Excel — no reintentables ────
        if not cortes:
            detalle = (
                f"Columna 'Cortes' vacía para Padre '{padre}' / MP '{mp}'. "
                f"No se puede determinar la unidad de medida."
            )
            logger.error(f"✘ [Paso 3] Fila {num_fila} — {detalle}")
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila": num_fila, "padre": padre, "mp": mp, "cortes": cortes,
                "consumo": consumo, "subarea": subarea,
                "tipo_error": "CORTES_VACIO", "error": detalle,
            })
            estado["ultimo_indice"] = idx
            _guardar_checkpoint(estado)
            continue

        if fila.get("subarea_invalida"):
            detalle = (
                f"SUBAREA NO DEFINIDA — columna R vacía o 'NO ENCONTRADO' "
                f"para Padre '{padre}'. No se procesó esta fila."
            )
            logger.error(f"✘ [Paso 3] Fila {num_fila} — {detalle}")
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila":    num_fila,
                "padre":   padre,
                "mp":      mp,
                "consumo": consumo,
                "subarea": subarea,
                "tipo_error": "SUBAREA_NO_DEFINIDA",
                "error":   detalle,
            })
            estado["ultimo_indice"] = idx
            _guardar_checkpoint(estado)
            continue  # Pasar a la siguiente fila sin reintentos

        # ── Flujo normal con reintentos ──────────────────────
        exito        = False
        detalle      = ""
        tipo_error   = ""
        alerta_unidad = ""

        for intento in range(1, MAX_REINTENTOS + 1):
            try:
                formulario.buscar_codigo_antiguo(padre)
                formulario.click_tab_materia_prima()

                # Verificar si la MP ya existe antes de crear duplicado
                if formulario.mp_ya_existe(mp):
                    logger.info(
                        f"[Paso 3] Fila {num_fila} — MP '{mp}' ya existe "
                        f"para Padre '{padre}' — omitiendo."
                    )
                    exito   = True
                    detalle = f"MP '{mp}' ya existía — omitida correctamente"
                    break

                formulario.click_agregar_fila()
                formulario.seleccionar_subarea(subarea)
                formulario.escribir_y_validar_mp(mp)

                # Validar unidad de medida ERP vs Excel (columna Cortes)
                unidad_erp   = formulario.leer_unidad_medida_erp()
                unidad_excel = cortes.strip().upper()
                if unidad_erp and unidad_erp.strip().upper() != unidad_excel:
                    raise UnidadMedidaNoCoincideError(
                        f"Unidad ERP '{unidad_erp}' ≠ Unidad Excel '{unidad_excel}' "
                        f"para MP '{mp}'. No se asignará para evitar error de datos."
                    )

                formulario.escribir_consumo_segun_unidad(consumo, unidad_excel)
                formulario.click_guardar()
                formulario.click_confirmar_si()
                exito, detalle = formulario.obtener_resultado()

                if exito:
                    break
                else:
                    logger.warning(f"[Paso 3] ERP rechazó fila {num_fila}: {detalle}")
                    break  # Error del ERP — no reintentar

            except UnidadMedidaNoCoincideError as exc:
                detalle    = str(exc)
                tipo_error = "UNIDAD_MEDIDA_NO_COINCIDE"
                logger.error(f"✘ [Paso 3] Fila {num_fila} — {detalle}")
                break  # No reintentable — diferencia de configuración ERP/Excel

            except (SubareaNoDefinidaError, MPCoincidenciaExactaError) as exc:
                # Errores críticos de validación — no tiene sentido reintentar
                detalle    = str(exc)
                tipo_error = type(exc).__name__
                logger.error(
                    f"✘ [Paso 3] Fila {num_fila} — Error crítico ({tipo_error}): {exc}"
                )
                break

            except MPNoEncontradoError as exc:
                detalle    = str(exc)
                tipo_error = "MP_NO_ENCONTRADO"
                logger.error(f"✘ [Paso 3] Fila {num_fila} — MP no encontrado: {exc}")
                break  # No reintentable — el código no existe en ERP

            except Exception as exc:
                detalle    = str(exc)
                tipo_error = "ERROR_SELENIUM"
                logger.warning(
                    f"[Paso 3] Intento {intento}/{MAX_REINTENTOS} "
                    f"fallido fila {num_fila}: {exc}"
                )
                if intento < MAX_REINTENTOS:
                    _recuperar_estado(driver)
                    time.sleep(REINTENTO_ESPERA)
                else:
                    logger.error(f"✘ [Paso 3] Error definitivo fila {num_fila}: {exc}")

        # ── Actualizar estado ────────────────────────────────
        if exito:
            logger.info(f"✔ [Paso 3] Fila {num_fila} guardada — Padre {padre!r}, MP {mp!r}")
            estado["exitosos"] += 1
        else:
            logger.error(
                f"✘ [Paso 3] Fila {num_fila} fallida — {detalle}"
            )
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila":       num_fila,
                "padre":      padre,
                "mp":         mp,
                "cortes":     cortes,
                "consumo":    consumo,
                "subarea":    subarea,
                "tipo_error": tipo_error or "ERROR_ERP",
                "error":      detalle,
            })

        estado["ultimo_indice"] = idx
        _guardar_checkpoint(estado)

    # ── Generar reporte y cerrar ─────────────────────────────
    # Guardar exitosos en memoria (clave padre/mp)
    errores_filas = {e["fila"] for e in estado["errores"]}
    claves_ok = [
        f"{registros[i]['padre']}/{registros[i]['mp']}"
        for i in range(len(registros))
        if (i+1) not in errores_filas
    ]
    registrar_exitosos("paso3", claves_ok)

    _generar_reporte_paso3(registros, estado["errores"])
    _borrar_checkpoint()
    _imprimir_resumen(estado, total)
    return estado


# ── Reporte Excel de auditoría ───────────────────────────────

def _generar_reporte_paso3(registros: list[dict], errores: list[dict]) -> None:
    os.makedirs("data/output", exist_ok=True)
    errores_idx = {e["fila"]: e for e in errores}
    total       = len(registros)
    exitosos    = total - len(errores)
    ahora       = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    borde = Border(
        left=Side(style="thin",   color="BFBFBF"),
        right=Side(style="thin",  color="BFBFBF"),
        top=Side(style="thin",    color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF"),
    )
    fill_ok  = PatternFill("solid", fgColor="E2EFDA")
    fill_err = PatternFill("solid", fgColor="FCE4D6")
    fill_hdr = PatternFill("solid", fgColor="1F3864")
    fill_res = PatternFill("solid", fgColor="D6E4F0")
    fill_crit = PatternFill("solid", fgColor="FF0000")  # Error crítico de MP

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Detalle Paso 3"

    # Título
    ws.merge_cells("A1:I1")
    c = ws["A1"]
    c.value     = "REPORTE AUDITORÍA — PASO 3: MATERIA PRIMA"
    c.font      = Font(bold=True, size=13, color="FFFFFF")
    c.fill      = fill_hdr
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    # Resumen
    for i, (lbl, val) in enumerate([
        ("Fecha:",       ahora),
        ("Total:",       total),
        ("Exitosos:",    exitosos),
        ("Fallidos:",    len(errores)),
        ("Tasa éxito:",  f"{exitosos/total*100:.1f}%" if total else "0%"),
    ], start=2):
        ws[f"A{i}"] = lbl;  ws[f"A{i}"].font = Font(bold=True)
        ws[f"B{i}"] = val
        for col in "AB":
            ws[f"{col}{i}"].fill = fill_res

    fila_enc = 8
    encabezados = ["#", "Padre", "MP", "Consumo", "Subarea", "Estado", "Tipo Error", "Detalle", "Fecha/Hora"]
    anchos      = [6,   20,      18,   12,         20,        12,       22,           60,         20]

    for col, (t, a) in enumerate(zip(encabezados, anchos), 1):
        c = ws.cell(row=fila_enc, column=col, value=t)
        c.font      = Font(bold=True, color="FFFFFF")
        c.fill      = fill_hdr
        c.alignment = Alignment(horizontal="center")
        c.border    = borde
        ws.column_dimensions[get_column_letter(col)].width = a

    for i, fila in enumerate(registros, start=1):
        fila_xl = fila_enc + i
        err_obj = errores_idx.get(i)
        es_critico = err_obj and err_obj.get("tipo_error") in (
            "SUBAREA_NO_DEFINIDA", "MP_NO_ENCONTRADO",
            "MPCoincidenciaExactaError", "UNIDAD_MEDIDA_NO_COINCIDE", "CORTES_VACIO"
        )
        fill    = fill_crit if es_critico else (fill_err if err_obj else fill_ok)
        estado  = "ERROR" if err_obj else "OK"

        for col, val in enumerate([
            i,
            fila["padre"],
            fila["mp"],
            fila["consumo"],
            fila["subarea"],
            estado,
            err_obj["tipo_error"] if err_obj else "",
            err_obj["error"]      if err_obj else "Guardado correctamente",
            ahora,
        ], 1):
            c = ws.cell(row=fila_xl, column=col, value=val)
            c.fill   = fill
            c.border = borde
            c.alignment = Alignment(vertical="center", wrap_text=(col in (8,)))
            if col == 6:
                c.font = Font(
                    bold=True,
                    color="843C0C" if err_obj else "375623"
                )
                c.alignment = Alignment(horizontal="center", vertical="center")
            if col == 7 and es_critico:
                c.font = Font(bold=True, color="FFFFFF")

    ws.freeze_panes = f"A{fila_enc+1}"
    ws.auto_filter.ref = f"A{fila_enc}:I{fila_enc+len(registros)}"
    wb.save(REPORTE_PASO3)
    logger.info(f"Reporte Paso 3 guardado: {REPORTE_PASO3}")


# ── Resumen en consola / log ─────────────────────────────────

def _imprimir_resumen(estado: dict, total: int) -> None:
    logger.info("=" * 55)
    logger.info("[PASO 3] RESUMEN FINAL")
    logger.info(f"  Total : {total} | ✔ {estado['exitosos']} | ✘ {estado['fallidos']}")
    if estado["errores"]:
        for e in estado["errores"]:
            tipo = e.get("tipo_error", "")
            logger.info(
                f"  Fila {e['fila']:>4}: Padre={e['padre']} | MP={e['mp']} "
                f"[{tipo}] → {e['error'][:60]}"
            )
    logger.info("=" * 55)
