# ============================================================
#  core/procesador_paso2.py
#  Orquesta el Paso 2: Estructura de Producto.
#  Reutiliza checkpoint, reporte y detección de sesión del Paso 1.
# ============================================================

import logging
import time

from selenium.webdriver.remote.webdriver import WebDriver

from config.settings import (
    URL_ERP, LOGIN_INDICADOR,
    MAX_REINTENTOS, REINTENTO_ESPERA,
)
from erp_selectors.erp_selectors_paso2 import URL_PASO2
from core.formulario_paso2 import FormularioPaso2
from utils.helpers import sesion_activa
from memoria       import filtrar_no_procesados, registrar_exitosos

logger = logging.getLogger("erp_automation")

CHECKPOINT_PASO2 = "data/progress_paso2.json"
REPORTE_PASO2   = "data/output/reporte_paso2.xlsx"


def procesar_paso2(driver: WebDriver, registros: list[dict]) -> dict:
    """
    Procesa cada fila del Excel de piezas en la página de Estructura de Producto.
    Flujo por fila:
      buscar_codigo_antiguo → Code128 → Línea → Sublínea → Familia → Guardar
    """
    from core.checkpoint import cargar_checkpoint, guardar_checkpoint, borrar_checkpoint
    from core.reporte    import generar_reporte

    # Checkpoint independiente para el paso 2
    import json, os
    def _cargar():
        if not os.path.exists(CHECKPOINT_PASO2):
            return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}
        try:
            with open(CHECKPOINT_PASO2, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}

    def _guardar(estado):
        os.makedirs(os.path.dirname(CHECKPOINT_PASO2), exist_ok=True)
        with open(CHECKPOINT_PASO2, "w", encoding="utf-8") as f:
            json.dump(estado, f, ensure_ascii=False, indent=2)

    def _borrar():
        if os.path.exists(CHECKPOINT_PASO2):
            os.remove(CHECKPOINT_PASO2)

    # Filtrar registros ya procesados en memoria
    registros, _ = filtrar_no_procesados("paso2", registros, campo_clave="padre")
    if not registros:
        logger.info("[Paso 2] Todos los registros ya están en memoria.")
        return {"exitosos": 0, "fallidos": 0, "errores": []}

    formulario = FormularioPaso2(driver)
    estado     = _cargar()
    inicio     = estado["ultimo_indice"] + 1
    total      = len(registros)

    if inicio > 0:
        logger.info(f"[Paso 2] Reanudando desde fila {inicio + 1}/{total}")

    for idx in range(inicio, total):
        fila     = registros[idx]
        num_fila = idx + 1
        padre    = fila["padre"]
        sublinea = fila["sublinea"]
        familia  = fila["familia"]

        logger.info(f"[Paso 2] Fila {num_fila}/{total} — Padre: {padre!r} | Sublínea: {sublinea!r} | Familia: {familia!r}")

        # Verificar sesión
        if not sesion_activa(driver, LOGIN_INDICADOR):
            logger.warning("⚠️  Sesión expirada en Paso 2.")
            print("\n" + "="*55)
            print("  Sesión expirada. Inicia sesión y presiona ENTER.")
            print("="*55)
            input("  → ENTER: ")
            driver.get(URL_PASO2)
            time.sleep(2)

        exito   = False
        detalle = ""

        for intento in range(1, MAX_REINTENTOS + 1):
            try:
                # ── Flujo completo ───────────────────────────
                formulario.buscar_codigo_antiguo(padre)
                
                if formulario.ya_configurado():
                    logger.info(
                        f"[Paso 2] Fila {num_fila} — '{padre}' "
                        f"ya configurado en ERP — omitiendo."
                    )
                    exito   = True
                    detalle = "Ya configurado — omitido"
                    break

                formulario.seleccionar_codbar()
                formulario.seleccionar_linea()
                formulario.seleccionar_sublinea(sublinea)
                formulario.abrir_picklist_familia()
                formulario.seleccionar_familia(familia)
                formulario.cerrar_picklist()
                formulario.click_guardar()
                formulario.click_confirmar_si()
                exito, detalle = formulario.obtener_resultado()

                if exito:
                    break
                else:
                    logger.warning(f"ERP rechazó fila {num_fila}: {detalle}")
                    break

            except Exception as exc:
                detalle = str(exc)
                logger.warning(f"[Paso 2] Intento {intento}/{MAX_REINTENTOS} fallido fila {num_fila}: {exc}")
                if intento < MAX_REINTENTOS:
                    _recuperar_estado(driver)
                    time.sleep(REINTENTO_ESPERA)
                else:
                    logger.error(f"[Paso 2] Error definitivo fila {num_fila}: {exc}")

        if exito:
            logger.info(f"✔ [Paso 2] Fila {num_fila} guardada")
            estado["exitosos"] += 1
        else:
            logger.error(f"✘ [Paso 2] Fila {num_fila} fallida — {detalle}")
            estado["fallidos"] += 1
            estado["errores"].append({
                "fila":     num_fila,
                "padre":    padre,
                "sublinea": sublinea,
                "familia":  familia,
                "error":    detalle,
            })

        estado["ultimo_indice"] = idx
        _guardar(estado)

    # Reporte de auditoría para Paso 2
    # Guardar exitosos en memoria
    errores_filas = {e["fila"] for e in estado["errores"]}
    codigos_ok = [
        registros[i]["padre"]
        for i in range(len(registros))
        if (i+1) not in errores_filas
    ]
    registrar_exitosos("paso2", codigos_ok)

    _generar_reporte_paso2(registros, estado["errores"])
    _borrar()
    _imprimir_resumen(estado, total)
    return estado


def _recuperar_estado(driver: WebDriver) -> None:
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.common.action_chains import ActionChains
    try:
        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
    except Exception:
        pass


def _generar_reporte_paso2(registros: list[dict], errores: list[dict]) -> None:
    import os
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from datetime import datetime

    os.makedirs("data/output", exist_ok=True)
    errores_idx = {e["fila"]: e["error"] for e in errores}
    total    = len(registros)
    exitosos = total - len(errores)
    ahora    = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

    borde = Border(
        left=Side(style="thin", color="BFBFBF"),
        right=Side(style="thin", color="BFBFBF"),
        top=Side(style="thin", color="BFBFBF"),
        bottom=Side(style="thin", color="BFBFBF"),
    )
    fill_ok  = PatternFill("solid", fgColor="E2EFDA")
    fill_err = PatternFill("solid", fgColor="FCE4D6")
    fill_hdr = PatternFill("solid", fgColor="1F3864")
    fill_res = PatternFill("solid", fgColor="D6E4F0")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Detalle Paso 2"

    # Título
    ws.merge_cells("A1:G1")
    c = ws["A1"]
    c.value     = "REPORTE AUDITORÍA — PASO 2: ESTRUCTURA DE PRODUCTO"
    c.font      = Font(bold=True, size=13, color="FFFFFF")
    c.fill      = fill_hdr
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    # Resumen
    for i, (lbl, val) in enumerate([
        ("Fecha:", ahora), ("Total:", total),
        ("Exitosos:", exitosos), ("Fallidos:", len(errores)),
        ("Tasa éxito:", f"{exitosos/total*100:.1f}%" if total else "0%"),
    ], start=2):
        ws[f"A{i}"] = lbl;  ws[f"A{i}"].font = Font(bold=True)
        ws[f"B{i}"] = val
        for col in "AB":
            ws[f"{col}{i}"].fill = fill_res

    fila_enc = 8
    encabezados = ["#", "Padre", "Sublínea", "Familia", "Estado", "Detalle", "Fecha/Hora"]
    anchos      = [6,   22,      25,          25,        12,       55,        20]
    for col, (t, a) in enumerate(zip(encabezados, anchos), 1):
        c = ws.cell(row=fila_enc, column=col, value=t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center")
        c.border = borde
        ws.column_dimensions[get_column_letter(col)].width = a

    for i, fila in enumerate(registros, start=1):
        fila_xl   = fila_enc + i
        err       = errores_idx.get(i)
        fill      = fill_err if err else fill_ok
        estado    = "ERROR" if err else "OK"
        for col, val in enumerate([
            i, fila["padre"], fila["sublinea"], fila["familia"],
            estado, err or "Guardado correctamente", ahora,
        ], 1):
            c = ws.cell(row=fila_xl, column=col, value=val)
            c.fill   = fill
            c.border = borde
            c.alignment = Alignment(vertical="center", wrap_text=(col == 6))
            if col == 5:
                c.font = Font(bold=True, color="843C0C" if err else "375623")
                c.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = f"A{fila_enc+1}"
    ws.auto_filter.ref = f"A{fila_enc}:G{fila_enc+len(registros)}"
    wb.save(REPORTE_PASO2)
    logger.info(f"Reporte Paso 2 guardado: {REPORTE_PASO2}")


def _imprimir_resumen(estado: dict, total: int) -> None:
    logger.info("=" * 55)
    logger.info("[PASO 2] RESUMEN FINAL")
    logger.info(f"  Total : {total} | ✔ {estado['exitosos']} | ✘ {estado['fallidos']}")
    if estado["errores"]:
        for e in estado["errores"]:
            logger.info(f"  Fila {e['fila']:>4}: {e['padre']} → {e['error'][:50]}")
    logger.info("=" * 55)
