# ============================================================
#  core/procesador_paso5.py
#  Orquesta el Paso 5: asignacion de componentes y MP directas
#  a cada subproducto creado en el Paso 4.
#
#  Flujo por subproducto:
#    1. Buscar Codigo Antiguo
#    2. Tab COMPONENTES → agregar cada pieza
#    3. Tab MATERIA PRIMA → agregar cada MP
#    4. Guardar → Confirmar
#
#  Memoria: data/memoria/procesados.json (clave "paso5")
#  Reporte: data/output/reporte_paso5.xlsx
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
from core.formulario_paso5 import (
    FormularioPaso5,
    MPNoEncontradoError,
    MPCoincidenciaExactaError,
    ComponenteCoincidenciaExactaError,
)
from utils.helpers import sesion_activa
from memoria import ya_procesado, registrar_exitosos
from erp_selectors.erp_selectors_paso2 import URL_PASO2
from utils.pausa import verificar_pausa



logger = logging.getLogger("erp_automation")

CHECKPOINT_PASO5 = "data/progress_paso5.json"
REPORTE_PASO5    = "data/output/reporte_paso5.xlsx"


def _cargar_checkpoint() -> dict:
    if not os.path.exists(CHECKPOINT_PASO5):
        return {"ultimo_indice": -1, "errores": []}
    try:
        with open(CHECKPOINT_PASO5, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"ultimo_indice": -1, "errores": []}


def _guardar_checkpoint(estado: dict) -> None:
    os.makedirs(os.path.dirname(CHECKPOINT_PASO5), exist_ok=True)
    with open(CHECKPOINT_PASO5, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=2)


def _borrar_checkpoint() -> None:
    if os.path.exists(CHECKPOINT_PASO5):
        os.remove(CHECKPOINT_PASO5)


def _recuperar_estado(driver: WebDriver) -> None:
    try:
        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
        time.sleep(1)
    except Exception:
        pass


def procesar_paso5(driver: WebDriver, registros: list[dict]) -> dict:
    formulario = FormularioPaso5(driver)
    estado     = _cargar_checkpoint()
    inicio     = estado["ultimo_indice"] + 1
    total      = len(registros)
    exitosos   = 0

    if inicio > 0:
        logger.info(f"[Paso 5] Reanudando desde fila {inicio + 1}/{total}")

    for idx in range(inicio, total):
        reg      = registros[idx]
        padre    = reg["padre"]
        num_fila = idx + 1
        comps    = reg["componentes"]
        mps      = reg["mp_directas"]

        # ── Freno de mano — pausa manual entre subproductos ─────
        verificar_pausa(f"Antes de procesar subproducto {padre!r} ({num_fila}/{total})")

        # Verificar memoria
        if ya_procesado("paso5", padre):
            logger.info(f"[Paso 5] {padre!r} ya en memoria — omitiendo.")
            exitosos += 1
            estado["ultimo_indice"] = idx
            _guardar_checkpoint(estado)
            continue

        logger.info(
            f"[Paso 5] Fila {num_fila}/{total} — Padre: {padre!r} | "
            f"{len(comps)} componentes | {len(mps)} MP"
        )

        if not sesion_activa(driver, LOGIN_INDICADOR):
            logger.warning("Sesion expirada.")
            input("  Inicia sesion y presiona ENTER: ")
            driver.get(URL_PASO2)
            time.sleep(3)

        exito        = False
        detalle      = ""
        errores_linea = []  # Errores individuales de MP y componentes

        for intento in range(1, MAX_REINTENTOS + 1):
            try:
                # 1. Buscar codigo antiguo
                formulario.buscar_codigo_antiguo(padre)

                # 2. Asignar MP DIRECTAS — primero
                if mps:
                    formulario.click_tab_materia_prima()
                    verificar_pausa(f"Tab MATERIA PRIMA de {padre!r} — puedes intervenir antes de agregar MP")
                    mps_existentes = formulario.leer_mps_existentes()
                    logger.info(
                        f"[P5] MP existentes en ERP para {padre!r}: "
                        f"{list(mps_existentes.keys())}"
                    )
                    for mp_item in mps:
                        codigo_mp  = mp_item["mp"]
                        subarea    = mp_item.get("subarea", mp_item.get("proceso", "ENSAMBLE"))
                        consumo_mp = mp_item["consumo"]
                        cortes_mp  = mp_item["cortes"]
                        try:
                            if codigo_mp in mps_existentes:
                                consumo_actual = mps_existentes[codigo_mp]
                                if _normalizar_para_comparar(consumo_actual) == \
                                   _normalizar_para_comparar(consumo_mp):
                                    logger.info(f"[P5] MP {codigo_mp!r} ya existe mismo consumo — omitiendo.")
                                    continue
                                else:
                                    logger.info(f"[P5] MP {codigo_mp!r} consumo diferente — asignando nueva.")
                            unidad_erp = formulario.agregar_mp(
                                mp=codigo_mp, proceso=subarea,
                                consumo=consumo_mp, cortes=cortes_mp,
                            )
                            if unidad_erp and cortes_mp and \
                               unidad_erp.upper() != cortes_mp.upper():
                                logger.warning(
                                    f"[P5] ALERTA unidad MP {codigo_mp!r}: "
                                    f"ERP='{unidad_erp}' Excel='{cortes_mp}'"
                                )
                                errores_linea.append({
                                    "padre": padre, "tipo": "MP",
                                    "codigo": codigo_mp,
                                    "error": f"ALERTA unidad: ERP='{unidad_erp}' Excel='{cortes_mp}'"
                                })
                        except Exception as exc_mp:
                            logger.error(f"[P5] Error MP {codigo_mp!r}: {exc_mp}")
                            errores_linea.append({
                                "padre": padre, "tipo": "MP",
                                "codigo": codigo_mp,
                                "error": str(exc_mp)[:120]
                            })
                            continue

                # 3. Asignar COMPONENTES — segundo
                if comps:
                    formulario.click_tab_componentes()
                    verificar_pausa(f"Tab COMPONENTES de {padre!r} — puedes intervenir antes de agregar piezas")
                    for comp in comps:
                        codigo = comp["codigo_antiguo"]
                        coef   = comp["coef"]
                        try:
                            _existe_comp = formulario.componente_ya_existe(codigo)
                            existe = _existe_comp if isinstance(_existe_comp, bool) else _existe_comp[0]
                            if existe:
                                logger.info(f"[P5] Componente {codigo!r} ya existe — omitiendo.")
                                continue
                            formulario.agregar_componente(
                                codigo, coef, comp.get("subarea", "SOLDADURA")
                            )
                        except ComponenteCoincidenciaExactaError as exc_comp:
                            logger.error(f"[P5] Componente {codigo!r} sin coincidencia: {exc_comp}")
                            errores_linea.append({
                                "padre": padre, "tipo": "COMPONENTE",
                                "codigo": codigo,
                                "error": f"Sin coincidencia exacta en ERP"
                            })
                            continue
                        except Exception as exc_comp:
                            logger.error(f"[P5] Error componente {codigo!r}: {exc_comp}")
                            errores_linea.append({
                                "padre": padre, "tipo": "COMPONENTE",
                                "codigo": codigo,
                                "error": str(exc_comp)[:120]
                            })
                            continue

                # 4. Limpiar filas vacias antes de guardar
                vacias_comp = 0
                vacias_mp   = 0
                if mps:
                    formulario.click_tab_materia_prima()
                    vacias_mp = formulario.limpiar_filas_vacias_mp()
                    if vacias_mp:
                        logger.warning(f"[P5] {vacias_mp} fila(s) MP vacías eliminadas para {padre!r}")
                if comps:
                    formulario.click_tab_componentes()
                    vacias_comp = formulario.limpiar_filas_vacias_comp()
                    if vacias_comp:
                        logger.warning(f"[P5] {vacias_comp} fila(s) componente vacías eliminadas para {padre!r}")

                # 5. Guardar
                formulario.click_guardar()
                formulario.click_confirmar_si()
                exito, detalle = formulario.obtener_resultado()

                if exito:
                    break
                else:
                    logger.warning(f"[P5] ERP rechazo {padre!r}: {detalle}")
                    break

            except (MPCoincidenciaExactaError, MPNoEncontradoError,
                    ComponenteCoincidenciaExactaError) as exc:
                detalle = str(exc)
                logger.error(f"[P5] Error critico {padre!r}: {exc}")
                break

            except Exception as exc:
                detalle = str(exc)
                logger.warning(
                    f"[P5] Intento {intento}/{MAX_REINTENTOS} "
                    f"fallido {padre!r}: {exc}"
                )
                if intento < MAX_REINTENTOS:
                    _recuperar_estado(driver)
                    time.sleep(REINTENTO_ESPERA)
                else:
                    logger.error(f"[P5] Error definitivo {padre!r}: {exc}")

        if exito:
            logger.info(f"[P5] {padre!r} completado.")
            exitosos += 1
            registrar_exitosos("paso5", [padre])
            advertencias = []
            if vacias_comp or vacias_mp:
                advertencias.append(
                    f"{vacias_comp} comp vacías + {vacias_mp} MP vacías eliminadas"
                )
            if errores_linea:
                advertencias.append(
                    f"{len(errores_linea)} linea(s) con error: "
                    + ", ".join(f"{e['tipo']} {e['codigo']}" for e in errores_linea[:3])
                    + ("..." if len(errores_linea) > 3 else "")
                )
            if advertencias:
                estado["errores"].append({
                    "fila": num_fila, "padre": padre,
                    "error": "ADVERTENCIA: " + " | ".join(advertencias),
                    "errores_linea": errores_linea,
                })
        else:
            logger.error(f"[P5] {padre!r} fallido — {detalle}")
            estado["errores"].append({
                "fila": num_fila, "padre": padre, "error": detalle,
                "errores_linea": errores_linea,
            })

        estado["ultimo_indice"] = idx
        _guardar_checkpoint(estado)

    _generar_reporte_paso5(registros, estado["errores"], exitosos)
    _borrar_checkpoint()
    _imprimir_resumen(exitosos, len(estado["errores"]), total)
    return {"exitosos": exitosos, "fallidos": len(estado["errores"]),
            "errores": estado["errores"]}


# ── Reporte ───────────────────────────────────────────────────

def _generar_reporte_paso5(registros, errores, exitosos) -> None:
    os.makedirs("data/output", exist_ok=True)
    ahora   = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
    total   = len(registros)
    fallidos = len(errores)
    errores_idx = {e["padre"]: e for e in errores}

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
    ws.title = "Detalle Paso 5"

    ws.merge_cells("A1:G1")
    c = ws["A1"]
    c.value     = "REPORTE AUDITORIA — PASO 5: COMPONENTES Y MP DIRECTAS"
    c.font      = Font(bold=True, size=13, color="FFFFFF")
    c.fill      = fill_hdr
    c.alignment = Alignment(horizontal="center", vertical="center")

    for i, (lbl, val) in enumerate([
        ("Fecha:", ahora), ("Total:", total),
        ("Exitosos:", exitosos), ("Fallidos:", fallidos),
        ("Tasa:", f"{exitosos/total*100:.1f}%" if total else "0%"),
    ], start=2):
        ws[f"A{i}"] = lbl; ws[f"A{i}"].font = Font(bold=True)
        ws[f"B{i}"] = val
        for col in "AB":
            ws[f"{col}{i}"].fill = fill_res

    fila_enc    = 8
    encabezados = ["#", "Padre", "Componentes", "MP Directas", "Estado", "Detalle", "Fecha"]
    anchos      = [6,   18,      14,            14,            12,       60,        20]
    for col, (t, a) in enumerate(zip(encabezados, anchos), 1):
        c = ws.cell(row=fila_enc, column=col, value=t)
        c.font      = Font(bold=True, color="FFFFFF")
        c.fill      = fill_hdr
        c.alignment = Alignment(horizontal="center")
        c.border    = borde
        ws.column_dimensions[get_column_letter(col)].width = a

    for i, reg in enumerate(registros, start=1):
        err    = errores_idx.get(reg["padre"])
        fill   = fill_err if err else fill_ok
        estado = "ERROR" if err else "OK"
        fila_xl = fila_enc + i
        for col, val in enumerate([
            i, reg["padre"],
            len(reg["componentes"]), len(reg["mp_directas"]),
            estado,
            err["error"][:80] if err else "Procesado correctamente",
            ahora,
        ], 1):
            c = ws.cell(row=fila_xl, column=col, value=val)
            c.fill   = fill
            c.border = borde
            c.alignment = Alignment(vertical="center", wrap_text=(col == 6))
            if col == 5:
                c.font = Font(bold=True, color="843C0C" if err else "375623")
                c.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = f"A{fila_enc+1}"

    # ── Hoja 2: Detalle de errores por linea ─────────────────
    ws2 = wb.create_sheet("Errores por línea")
    enc2 = ["Padre", "Tipo", "Código", "Error"]
    anc2 = [18, 14, 18, 80]
    for col, (t, a) in enumerate(zip(enc2, anc2), 1):
        c = ws2.cell(row=1, column=col, value=t)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = fill_hdr
        c.alignment = Alignment(horizontal="center")
        c.border = borde
        ws2.column_dimensions[get_column_letter(col)].width = a

    fila2 = 2
    for err in errores:
        for linea in err.get("errores_linea", []):
            fill_l = PatternFill("solid", fgColor="FFF2CC") if "ALERTA" in linea["error"] else fill_err
            for col, val in enumerate([
                err["padre"], linea["tipo"], linea["codigo"], linea["error"]
            ], 1):
                c = ws2.cell(row=fila2, column=col, value=val)
                c.fill = fill_l
                c.border = borde
                c.alignment = Alignment(vertical="center", wrap_text=(col == 4))
            fila2 += 1

    if fila2 == 2:
        ws2.cell(row=2, column=1, value="Sin errores de linea registrados").fill = fill_ok

    ws2.freeze_panes = "A2"

    wb.save(REPORTE_PASO5)
    logger.info(f"Reporte Paso 5 guardado: {REPORTE_PASO5}")


def _imprimir_resumen(exitosos, fallidos, total) -> None:
    logger.info("=" * 55)
    logger.info("[PASO 5] RESUMEN FINAL")
    logger.info(f"  Total: {total} | Exitosos: {exitosos} | Fallidos: {fallidos}")
    logger.info("=" * 55)
