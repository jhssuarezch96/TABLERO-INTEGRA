# ============================================================
#  correccion_col_h.py — Col H — Coeficiente Total
#
#  Busca PADRE → Tab MATERIA PRIMA → MP → campo Coef o Longitudes
#  El ID del campo (j_idt323 o j_idt324) varía por sesión/PC.
#  Se usa encontrar_campo_coef() que localiza dinámicamente.
# ============================================================

import logging
import time
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException, StaleElementReferenceException

from erp_base import (
    navegar_estructura_producto,
    T_ELEMENT, T_PAGE,
    buscar_padre, activar_tab_mp, encontrar_indice_mp,
    encontrar_campo_coef, guardar_y_confirmar, verificar_resultado,
    click_safe, esperar_ajax,
)

logger = logging.getLogger("erp_automation")


def corregir_coeficiente(driver, padre: str, mp: str,
                          valor_correcto: float,
                          timeout: int = T_PAGE,
                          url_paso2: str = None) -> tuple[bool, str]:
    """
    Corrige el Coeficiente Total de una MP en tab MATERIA PRIMA.
    Col H del reporte — Est_Coef ERROR.
    El campo coef usa ID dinámico (j_idt323 o j_idt324 según sesión/PC).
    """
    logger.info(f"[ColH] Padre={padre!r} MP={mp!r} Coef={valor_correcto}")

    # 1. Navegar
    try:
        navegar_estructura_producto(driver, timeout)
    except Exception as exc:
        return False, f"Navegación fallida: {exc}"

    # 2. Buscar padre
    try:
        buscar_padre(driver, padre, timeout)
    except Exception as exc:
        return False, f"Búsqueda '{padre}' fallida: {exc}"

    # 3. Tab MATERIA PRIMA
    try:
        activar_tab_mp(driver, T_ELEMENT)
    except Exception as exc:
        return False, f"Tab MATERIA PRIMA fallido: {exc}"

    # 4. Localizar MP
    idx = encontrar_indice_mp(driver, mp)
    if idx is None:
        return False, f"MP '{mp}' no encontrada en MATERIA PRIMA de '{padre}'"

    # 5. Encontrar campo Coef o Longitudes (ID dinámico)
    try:
        campo, tipo = encontrar_campo_coef(driver, idx, T_ELEMENT)
        logger.debug(f"[ColH] Campo tipo='{tipo}' encontrado para fila {idx}")
    except TimeoutException:
        return False, f"Campo Coef/Longitudes no encontrado en fila {idx}"

    # 6. Escribir valor
    valor_str = _fmt(valor_correcto)
    ok, err = _escribir(driver, campo, valor_str)
    if not ok:
        return False, f"No se pudo escribir el coeficiente: {err}"

    logger.debug(f"[ColH] Valor '{valor_str}' escrito en campo {tipo}")

    # 7. Guardar
    try:
        guardar_y_confirmar(driver, T_ELEMENT)
    except Exception as exc:
        return False, f"Guardar fallido: {exc}"

    return verificar_resultado(driver)


def _fmt(valor) -> str:
    try:
        num = float(str(valor).replace(",", "."))
        return f"{num:f}".rstrip("0").rstrip(".")
    except Exception:
        return str(valor).strip()


def _escribir(driver, campo, valor: str) -> tuple[bool, str]:
    for intento in range(3):
        try:
            click_safe(driver, campo)
            time.sleep(0.4)
            campo.clear()
            campo.send_keys(valor)
            campo.send_keys(Keys.TAB)
            time.sleep(1)
            esperar_ajax(driver, 5)
            return True, ""
        except StaleElementReferenceException:
            time.sleep(1.5)
        except Exception as exc:
            return False, str(exc)
    return False, "StaleElement tras 3 intentos"
