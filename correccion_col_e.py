# ============================================================
#  correccion_col_e.py — Col E — Subarea incorrecta de pieza
#                                en tab COMPONENTES del subproducto
#
#  EL ERROR SIEMPRE ES EN EL SUBPRODUCTO, NO EN LA PIEZA.
#
#  Jerarquía:
#    Producto final (3581EC03XO)
#      └── Subproducto (730-246)   ← SE BUSCA AQUÍ
#            └── Pieza (730246101) ← tab COMPONENTES, cambiar Subarea
#                  └── MP (1004)   ← correcta, NO se toca
#
#  DOS ESCENARIOS según el campo "Padre" del reporte:
#
#  ESCENARIO 1 — Padre ES el subproducto (tiene guión: 780-205)
#    El reporte tiene Padre=780-205, MP=6989 (es una MP directa del subprod)
#    → Buscar 780-205 → Tab MATERIA PRIMA → fila MP=6989 → cambiar Subarea
#    (La MP está directamente en el subproducto, no hay pieza intermedia)
#
#  ESCENARIO 2 — Padre es una PIEZA (sin guión: 730246101)
#    El reporte tiene Padre=730246101, Subproducto_ref=730-246
#    → Buscar SUBPRODUCTO (730-246) → Tab COMPONENTES
#    → encontrar la PIEZA (730246101) → cambiar su Subarea
#    (La pieza está mal asignada en la sección del subproducto)
#
#  IMPORTANTE: Con la deduplicación activa, solo llega UNA fila
#  representativa por subproducto. Si hay 8 piezas mal asignadas
#  en 730-246, se corrige la Subarea de las 8 en un solo paso
#  porque TODAS comparten la misma Subarea incorrecta en COMPONENTES.
#  → Se itera sobre TODAS las piezas del subproducto en COMPONENTES.
# ============================================================

import logging
import time
from selenium.common.exceptions import TimeoutException

from erp_base import (
    navegar_estructura_producto,
    SUBAREA_MAP, BASE_COMP, T_ELEMENT, T_DROPDOWN, T_PAGE,
    buscar_padre, activar_tab_mp, activar_tab_componentes,
    encontrar_indice_mp, encontrar_indice_pieza,
    encontrar_dropdown_subarea_mp, encontrar_dropdown_subarea_comp,
    abrir_dropdown_subarea, seleccionar_opcion_dropdown,
    guardar_y_confirmar, verificar_resultado,
    click_safe, esperar_ajax,
)
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

logger = logging.getLogger("erp_automation")

# XPath para todos los inputs de código de pieza en COMPONENTES
_COMP_INPUTS_XPATH = (
    "//input[contains(@id,'idComponentesEp:') "
    "and contains(@id,':codigoPt_input')]"
)


def corregir_subarea_componente(driver, padre, mp, valor_correcto,
                                 timeout=T_PAGE, subproducto_ref=""):
    """
    Corrige la Subarea en Col E del reporte.
    Detecta el escenario y aplica la corrección correcta.

    Args:
        padre:           Col "Padre" — puede ser subproducto (con guión)
                         o pieza (sin guión)
        mp:              Col "MP" — materia prima (contexto en E1,
                         no se usa en E2 donde la pieza es el padre)
        valor_correcto:  Subarea correcta del SIM
        subproducto_ref: Subproducto al que pertenece la pieza (para E2)
    """
    subarea = SUBAREA_MAP.get(valor_correcto.strip().upper(), valor_correcto.strip())

    if "-" in padre:
        # Escenario 1: padre ES el subproducto
        # La MP está directamente en el subproducto (MATERIA PRIMA)
        logger.info(f"[ColE·E1] Subproducto={padre!r} MP={mp!r} → MATERIA PRIMA → {subarea!r}")
        return _escenario_1_materia_prima(driver, padre, mp, subarea, timeout)
    else:
        # Escenario 2: padre es una PIEZA
        # Hay que buscar el SUBPRODUCTO y corregir la Subarea de TODAS
        # sus piezas que tengan la misma Subarea incorrecta
        logger.info(
            f"[ColE·E2] Subproducto={subproducto_ref!r} → COMPONENTES "
            f"→ corregir todas las piezas con Subarea incorrecta → {subarea!r}"
        )
        return _escenario_2_componentes(driver, padre, subproducto_ref,
                                         subarea, timeout)


# ══════════════════════════════════════════════════════════════
#  ESCENARIO 1 — Subproducto → Tab MATERIA PRIMA → MP
# ══════════════════════════════════════════════════════════════

def _escenario_1_materia_prima(driver, subproducto, mp, subarea, timeout):
    """
    Busca el subproducto → Tab MATERIA PRIMA → fila de la MP → cambia Subarea.
    Usado cuando la MP está directamente en el nivel del subproducto.
    """
    try: navegar_estructura_producto(driver, timeout)
    except Exception as e: return False, f"Navegación fallida: {e}"

    try: buscar_padre(driver, subproducto, timeout)
    except Exception as e: return False, f"Búsqueda '{subproducto}' fallida: {e}"

    try: activar_tab_mp(driver, T_ELEMENT)
    except Exception as e: return False, f"Tab MATERIA PRIMA fallido: {e}"

    idx = encontrar_indice_mp(driver, mp)
    if idx is None:
        return False, f"MP '{mp}' no encontrada en MATERIA PRIMA de '{subproducto}'"

    try:
        label_el, label_id = encontrar_dropdown_subarea_mp(driver, idx, T_DROPDOWN)
        val_actual, panel_id = abrir_dropdown_subarea(driver, label_el, label_id)
        logger.debug(f"[ColE·E1] Fila {idx}: {val_actual!r} → {subarea!r}")
    except TimeoutException:
        return False, f"Dropdown Subarea no encontrado fila {idx} de MATERIA PRIMA"

    ok, det = seleccionar_opcion_dropdown(driver, panel_id, subarea,
                                          T_DROPDOWN, por_id=True)
    if not ok: return False, det

    try: guardar_y_confirmar(driver, T_ELEMENT)
    except Exception as e: return False, f"Guardar fallido: {e}"

    return verificar_resultado(driver)


# ══════════════════════════════════════════════════════════════
#  ESCENARIO 2 — Subproducto → Tab COMPONENTES → todas las piezas
# ══════════════════════════════════════════════════════════════

def _escenario_2_componentes(driver, pieza_ref, subproducto_ref,
                               subarea, timeout):
    """
    Busca el SUBPRODUCTO → Tab COMPONENTES → corrige la Subarea de
    TODAS las piezas que tienen la Subarea incorrecta.

    Con la deduplicación activa, esta función se llama UNA SOLA VEZ
    por subproducto y corrige todas sus piezas en un solo guardado.

    pieza_ref:       La pieza representativa del reporte (730246101)
    subproducto_ref: El subproducto al que pertenece (730-246)
    """
    # Derivar subproducto si falta
    if not subproducto_ref or subproducto_ref in ("", "nan"):
        digits = "".join(c for c in pieza_ref if c.isdigit())
        if len(digits) >= 6:
            subproducto_ref = digits[:3] + "-" + digits[3:6]
            logger.warning(f"[ColE·E2] Subproducto derivado de pieza: {subproducto_ref!r}")
        else:
            return False, f"No se pudo determinar subproducto para pieza '{pieza_ref}'"

    try: navegar_estructura_producto(driver, timeout)
    except Exception as e: return False, f"Navegación fallida: {e}"

    # Buscar el SUBPRODUCTO (no la pieza)
    try: buscar_padre(driver, subproducto_ref, timeout)
    except Exception as e: return False, f"Búsqueda subproducto '{subproducto_ref}' fallida: {e}"

    # Ir al tab COMPONENTES
    try: activar_tab_componentes(driver, T_ELEMENT)
    except Exception as e: return False, f"Tab COMPONENTES fallido: {e}"

    # Obtener TODAS las piezas en COMPONENTES
    try:
        time.sleep(2)
        inputs_piezas = driver.find_elements(By.XPATH, _COMP_INPUTS_XPATH)
        total_piezas = len(inputs_piezas)
        logger.info(f"[ColE·E2] {total_piezas} piezas en COMPONENTES de '{subproducto_ref}'")
    except Exception as e:
        return False, f"No se pudo listar piezas en COMPONENTES: {e}"

    if total_piezas == 0:
        return False, f"No hay piezas en COMPONENTES de '{subproducto_ref}'"

    # Corregir Subarea de CADA pieza que tenga la Subarea incorrecta
    corregidas = 0
    omitidas   = 0
    errores    = []

    for idx in range(total_piezas):
        try:
            # Obtener el dropdown Subarea de esta fila
            label_el, label_id = encontrar_dropdown_subarea_comp(
                driver, idx, T_DROPDOWN
            )
            val_actual, panel_id = abrir_dropdown_subarea(
                driver, label_el, label_id
            )

            if val_actual.strip().upper() == subarea.upper():
                omitidas += 1
                logger.debug(f"[ColE·E2] Fila {idx}: ya es '{subarea}' — omitida")
                # Cerrar el panel si quedó abierto
                try:
                    driver.find_element(By.XPATH,
                        f"//div[@id='{panel_id}']"
                    )
                    driver.execute_script(
                        f"PrimeFaces.widgets['{panel_id}']?.hide();"
                    )
                except Exception:
                    pass
                continue

            logger.debug(f"[ColE·E2] Fila {idx}: '{val_actual}' → '{subarea}'")
            ok, det = seleccionar_opcion_dropdown(
                driver, panel_id, subarea, T_DROPDOWN, por_id=True
            )
            if ok:
                corregidas += 1
            else:
                errores.append(f"Fila {idx}: {det}")

        except TimeoutException:
            errores.append(f"Fila {idx}: dropdown Subarea no encontrado")
        except Exception as exc:
            errores.append(f"Fila {idx}: {exc}")

    if corregidas == 0 and omitidas == total_piezas:
        return True, f"Todas las piezas ya tenían Subarea='{subarea}'"

    if corregidas == 0:
        return False, f"No se pudo corregir ninguna pieza. Errores: {errores[:3]}"

    # Guardar una sola vez con todos los cambios
    logger.info(
        f"[ColE·E2] Guardando — {corregidas} piezas corregidas, "
        f"{omitidas} omitidas, {len(errores)} errores"
    )
    try: guardar_y_confirmar(driver, T_ELEMENT)
    except Exception as e: return False, f"Guardar fallido: {e}"

    ok, det = verificar_resultado(driver)
    if ok:
        return True, (
            f"{corregidas} piezas → Subarea='{subarea}' | "
            f"{omitidas} ya correctas | {len(errores)} errores"
        )
    return False, det
