# ============================================================
#  correccion_col_n.py — Col N — Subarea de MP en MATERIA PRIMA de pieza
#
#  Buscar PIEZA (Padre) → Tab MATERIA PRIMA → MP → Subarea
#  Usa XPath dinámico para el dropdown (j_idt varía por sesión)
# ============================================================

import logging
import time
from selenium.common.exceptions import TimeoutException

from erp_base import (
    navegar_estructura_producto,
    SUBAREA_MAP, T_ELEMENT, T_DROPDOWN, T_PAGE,
    buscar_padre, activar_tab_mp, encontrar_indice_mp,
    encontrar_dropdown_subarea_mp, abrir_dropdown_subarea,
    seleccionar_opcion_dropdown,
    guardar_y_confirmar, verificar_resultado,
)

logger = logging.getLogger("erp_automation")


def corregir_subarea_mp(driver, pieza, mp, valor_correcto,
                         timeout=T_PAGE, url_paso2=None):
    subarea = SUBAREA_MAP.get(valor_correcto.strip().upper(), valor_correcto.strip())
    logger.info(f"[ColN] PIEZA={pieza!r} MP={mp!r} → Subarea={subarea!r}")

    try: navegar_estructura_producto(driver, timeout)
    except Exception as e: return False, f"Navegación fallida: {e}"

    try: buscar_padre(driver, pieza, timeout)
    except Exception as e: return False, f"Búsqueda '{pieza}' fallida: {e}"

    try: activar_tab_mp(driver, T_ELEMENT)
    except Exception as e: return False, f"Tab MATERIA PRIMA fallido: {e}"

    idx = encontrar_indice_mp(driver, mp)
    if idx is None:
        return False, f"MP '{mp}' no encontrada en MATERIA PRIMA de '{pieza}'"

    # XPath dinámico — no depende del número j_idt
    try:
        label_el, label_id = encontrar_dropdown_subarea_mp(driver, idx, T_DROPDOWN)
        val_actual, panel_id = abrir_dropdown_subarea(driver, label_el, label_id, T_DROPDOWN)
        logger.debug(f"[ColN] Fila {idx}: {val_actual!r} → {subarea!r} (ID: {label_id})")
    except TimeoutException:
        return False, f"Dropdown Subarea no encontrado en fila {idx}"

    ok, det = seleccionar_opcion_dropdown(driver, panel_id, subarea, T_DROPDOWN, por_id=True)
    if not ok: return False, det

    try: guardar_y_confirmar(driver, T_ELEMENT)
    except Exception as e: return False, f"Guardar fallido: {e}"

    return verificar_resultado(driver)
