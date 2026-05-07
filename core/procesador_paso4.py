# ============================================================
#  core/procesador_paso4.py
#  Orquesta el Paso 4: creación de ensambles/subproductos.
#
#  El Paso 4 tiene DOS sub-pasos que se ejecutan en secuencia:
#    4A: Crear registro en registro.xhtml
#        (mismo flujo que Paso 1 + tipo de registro dinámico)
#    4B: Configurar estructura en estructuraproducto.xhtml
#        (mismo flujo que Paso 2 + checkbox Despacha)
#
#  Checkpoint independiente: data/progress_paso4.json
#  Reporte:                  data/output/reporte_paso4.xlsx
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
from core.formulario_paso4 import FormularioPaso4A, FormularioPaso4B
from utils.helpers import sesion_activa
from memoria       import filtrar_no_procesados, registrar_exitosos

logger = logging.getLogger("erp_automation")

CHECKPOINT_PASO4 = "data/progress_paso4.json"
REPORTE_PASO4    = "data/output/reporte_paso4.xlsx"


def _cargar_checkpoint() -> dict:
    if not os.path.exists(CHECKPOINT_PASO4):
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}
    try:
        with open(CHECKPOINT_PASO4, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {"ultimo_indice": -1, "exitosos": 0, "fallidos": 0, "errores": []}


def _guardar_checkpoint(estado: dict) -> None:
    os.makedirs(os.path.dirname(CHECKPOINT_PASO4), exist_ok=True)
    with open(CHECKPOINT_PASO4, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=2)


def _borrar_checkpoint() -> None:
    if os.path.exists(CHECKPOINT_PASO4):
        os.remove(CHECKPOINT_PASO4)


def _recuperar_estado(driver: WebDriver) -> None:
    try:
        ActionChains(driver).send_keys(Keys.ESCAPE).perform()
        time.sleep(1)
    except Exception:
        pass


def procesar_paso4(
    driver: WebDriver,
    registros: list[dict],
    formulario_4a: FormularioPaso4A,
    formulario_4b: FormularioPaso4B,
) -> dict:
    """
    Fase 4A: TODOS los registros en registro.xhtml     (igual que Paso 1)
    Fase 4B: TODOS los registros en estructuraproducto (igual que Paso 2)
    main_ensa.py navega a registro.xhtml antes de llamar esta funcion.
    """
    registros, _ = filtrar_no_procesados("paso4", registros, campo_clave="padre")
    if not registros:
        logger.info("[Paso 4] Todos los registros ya estan en memoria.")
        return {"exitosos": 0, "fallidos": 0, "errores": []}

    total   = len(registros)
    errores = []

    # ══════════════════════════════════════════════════════
    #  FASE 4A — Crear todos los registros en registro.xhtml
    # ══════════════════════════════════════════════════════
    logger.info(f"[Paso 4A] Iniciando — {total} registros a crear")
    CHECKPOINT_4A = "data/progress_paso4a.json"
    estado_4a = {"ultimo_indice": -1}
    if os.path.exists(CHECKPOINT_4A):
        try:
            with open(CHECKPOINT_4A) as f:
                estado_4a = json.load(f)
        except Exception:
            pass
    inicio_4a  = estado_4a["ultimo_indice"] + 1
    fallidos_4a = set()

    for idx in range(inicio_4a, total):
        fila        = registros[idx]
        num_fila    = idx + 1
        padre       = fila["padre"]
        descripcion = fila["descripcion"]
        tipo_reg    = fila["tipo_registro"]

        logger.info(f"[4A] Fila {num_fila}/{total} — Padre: {padre!r} | Tipo: {tipo_reg!r}")
        exito_4a = False
        detalle_4a = ""

        for intento in range(1, MAX_REINTENTOS + 1):
            try:
                formulario_4a.click_crear()
                formulario_4a.esperar_formulario()
                formulario_4a.llenar_descripcion(descripcion)
                formulario_4a.seleccionar_tipo_registro(tipo_reg)
                formulario_4a.llenar_codigo_antiguo(padre)
                formulario_4a.click_guardar()
                formulario_4a.confirmar_dialogo_si()
                exito_4a, detalle_4a = formulario_4a.obtener_resultado()
                if exito_4a:
                    break
                else:
                    logger.warning(f"[4A] ERP rechazo fila {num_fila}: {detalle_4a}")
                    break
            except Exception as exc:
                detalle_4a = str(exc)
                logger.warning(f"[4A] Intento {intento}/{MAX_REINTENTOS} fila {num_fila}: {exc}")
                if intento < MAX_REINTENTOS:
                    _recuperar_estado(driver)
                    time.sleep(REINTENTO_ESPERA)
                else:
                    logger.error(f"[4A] Error definitivo fila {num_fila}: {exc}")

        if exito_4a:
            logger.info(f"[4A] Fila {num_fila} creada -- {padre!r}")
        else:
            logger.error(f"[4A] Fila {num_fila} fallida -- {detalle_4a}")
            fallidos_4a.add(idx)
            errores.append({
                "fila": num_fila, "padre": padre, "descripcion": descripcion,
                "sub_paso": "4A", "tipo_error": "ERROR_4A", "error": detalle_4a,
            })

        estado_4a["ultimo_indice"] = idx
        os.makedirs("data", exist_ok=True)
        with open(CHECKPOINT_4A, "w") as f:
            json.dump(estado_4a, f)

    if os.path.exists(CHECKPOINT_4A):
        os.remove(CHECKPOINT_4A)
    logger.info(f"[4A] Completado -- {total - len(fallidos_4a)} creados | {len(fallidos_4a)} fallidos")

    # ======================================================
    #  FASE 4B — Configurar estructura para todos los registros
    # ======================================================
    from core.menu_navegacion import navegar_a_estructura_producto
    logger.info("[Paso 4B] Navegando a Estructura producto...")
    try:
        navegar_a_estructura_producto(driver)
    except Exception as exc:
        logger.error(f"[4B] Error navegando: {exc}")
        input("  --> Navega manualmente a Estructura producto y presiona ENTER: ")

    registros_4b = [registros[i] for i in range(total) if i not in fallidos_4a]
    total_4b     = len(registros_4b)
    logger.info(f"[Paso 4B] Iniciando -- {total_4b} registros a configurar")

    CHECKPOINT_4B = "data/progress_paso4b.json"
    estado_4b = {"ultimo_indice": -1}
    if os.path.exists(CHECKPOINT_4B):
        try:
            with open(CHECKPOINT_4B) as f:
                estado_4b = json.load(f)
        except Exception:
            pass
    inicio_4b = estado_4b["ultimo_indice"] + 1
    exitosos  = 0

    for idx in range(inicio_4b, total_4b):
        fila     = registros_4b[idx]
        num_fila = idx + 1
        padre    = fila["padre"]
        sublinea = fila["sublinea"]
        familia  = fila["familia"]
        despacha = fila["despacha"]

        logger.info(
            f"[4B] Fila {num_fila}/{total_4b} -- "
            f"Padre: {padre!r} | Sublinea: {sublinea!r} | "
            f"Despacha: {'SI' if despacha else 'NO'}"
        )
        exito_4b   = False
        detalle_4b = ""

        for intento in range(1, MAX_REINTENTOS + 1):
            try:
                formulario_4b.buscar_codigo_antiguo(padre)
                formulario_4b.seleccionar_codbar()
                formulario_4b.seleccionar_linea()
                formulario_4b.seleccionar_sublinea(sublinea)
                formulario_4b.abrir_picklist_familia()
                formulario_4b.seleccionar_familia(familia)
                formulario_4b.cerrar_picklist()
                formulario_4b.click_despacha(despacha)
                formulario_4b.click_guardar()
                formulario_4b.click_confirmar_si()
                exito_4b, detalle_4b = formulario_4b.obtener_resultado()
                if exito_4b:
                    break
                else:
                    logger.warning(f"[4B] ERP rechazo fila {num_fila}: {detalle_4b}")
                    break
            except Exception as exc:
                detalle_4b = str(exc)
                logger.warning(f"[4B] Intento {intento}/{MAX_REINTENTOS} fila {num_fila}: {exc}")
                if intento < MAX_REINTENTOS:
                    _recuperar_estado(driver)
                    time.sleep(REINTENTO_ESPERA)
                else:
                    logger.error(f"[4B] Error definitivo fila {num_fila}: {exc}")

        if exito_4b:
            logger.info(f"[4B] Fila {num_fila} configurada -- {padre!r}")
            exitosos += 1
        else:
            logger.error(f"[4B] Fila {num_fila} fallida -- {detalle_4b}")
            errores.append({
                "fila": num_fila, "padre": padre,
                "descripcion": fila["descripcion"],
                "sub_paso": "4B", "tipo_error": "ERROR_4B", "error": detalle_4b,
            })

        estado_4b["ultimo_indice"] = idx
        with open(CHECKPOINT_4B, "w") as f:
            json.dump(estado_4b, f)

    if os.path.exists(CHECKPOINT_4B):
        os.remove(CHECKPOINT_4B)

    # Guardar exitosos en memoria
    errores_padres = {e["padre"] for e in errores}
    codigos_ok = [r["padre"] for r in registros if r["padre"] not in errores_padres]
    registrar_exitosos("paso4", codigos_ok)

    estado_final = {"exitosos": exitosos, "fallidos": len(errores), "errores": errores}
    _generar_reporte_paso4(registros, errores)
    _imprimir_resumen(estado_final, total)
    return estado_final

# ── Reporte Excel ─────────────────────────────────────────────

def _generar_reporte_paso4(registros: list[dict], errores: list[dict]) -> None:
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

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Detalle Paso 4"

    ws.merge_cells("A1:J1")
    c = ws["A1"]
    c.value     = "REPORTE AUDITORÍA — PASO 4: ENSAMBLES / SUBPRODUCTOS"
    c.font      = Font(bold=True, size=13, color="FFFFFF")
    c.fill      = fill_hdr
    c.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 26

    for i, (lbl, val) in enumerate([
        ("Fecha:",      ahora),
        ("Total:",      total),
        ("Exitosos:",   exitosos),
        ("Fallidos:",   len(errores)),
        ("Tasa éxito:", f"{exitosos/total*100:.1f}%" if total else "0%"),
    ], start=2):
        ws[f"A{i}"] = lbl; ws[f"A{i}"].font = Font(bold=True)
        ws[f"B{i}"] = val
        for col in "AB":
            ws[f"{col}{i}"].fill = fill_res

    fila_enc = 8
    encabezados = ["#", "Padre", "Descripción", "Tipo Reg", "Despacha",
                   "Sublínea", "Familia", "Estado", "Sub-paso / Error", "Fecha/Hora"]
    anchos      = [6,   18,      35,         15,       10,
                   20,      18,      12,      50,                20]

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
        fill    = fill_err if err_obj else fill_ok
        estado  = "ERROR" if err_obj else "OK"

        for col, val in enumerate([
            i,
            fila["padre"],
            fila["descripcion"],
            fila["tipo_registro"],
            "SI" if fila["despacha"] else "NO",
            fila["sublinea"],
            fila["familia"],
            estado,
            f"[{err_obj['sub_paso']}] {err_obj['error'][:80]}" if err_obj
            else "Creado y configurado correctamente",
            ahora,
        ], 1):
            c = ws.cell(row=fila_xl, column=col, value=val)
            c.fill   = fill
            c.border = borde
            c.alignment = Alignment(vertical="center", wrap_text=(col == 9))
            if col == 8:
                c.font = Font(bold=True,
                              color="843C0C" if err_obj else "375623")
                c.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = f"A{fila_enc+1}"
    ws.auto_filter.ref = f"A{fila_enc}:J{fila_enc+len(registros)}"
    wb.save(REPORTE_PASO4)
    logger.info(f"Reporte Paso 4 guardado: {REPORTE_PASO4}")


def _imprimir_resumen(estado: dict, total: int) -> None:
    logger.info("=" * 55)
    logger.info("[PASO 4] RESUMEN FINAL")
    logger.info(f"  Total : {total} | ✔ {estado['exitosos']} | ✘ {estado['fallidos']}")
    if estado["errores"]:
        for e in estado["errores"]:
            logger.info(
                f"  Fila {e['fila']:>4}: {e['padre']} [{e['sub_paso']}] "
                f"→ {e['error'][:60]}"
            )
    logger.info("=" * 55)
