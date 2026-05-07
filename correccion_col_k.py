# ============================================================
#  correccion_col_k.py
#  CORRIGE: Col K → Unidad de Medida en Variables de Materiales
#
#  Módulo: Ingeniería → Materiales → Variables de materiales
#  Busca la MP por Código antiguo → navega páginas → edita
#  Campo: umeStrId_label (dropdown Unidad de medida)
# ============================================================

import logging, time
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.keys import Keys
from selenium.common.exceptions import TimeoutException, NoSuchElementException, StaleElementReferenceException

from erp_base import (
    UNIDAD_MAP, VAR_BUSQUEDA_ID, VAR_TABLA_ID,
    VAR_UNIDAD_LABEL, VAR_UNIDAD_PANEL,
    T_PAGE, T_ELEMENT, T_DROPDOWN, T_AJAX,
    navegar_variables_materiales,
    abrir_dropdown, seleccionar_opcion_dropdown,
    click_safe, esperar_ajax, logger
)

logger = logging.getLogger("erp_automation")


def corregir_unidad_medida(driver, mp: str, valor_correcto: str,
                            timeout: int = T_PAGE) -> tuple[bool, str]:
    """
    Corrige la Unidad de Medida de una MP en Variables de Materiales.
    Col K del reporte — Est_UD ERROR o VACÍA.

    Args:
        mp:              Código antiguo de la MP
        valor_correcto:  Unidad correcta (del SIM col H, abreviatura o nombre)
        timeout:         Segundos de espera
    """
    unidad = UNIDAD_MAP.get(valor_correcto.strip().upper(), valor_correcto.strip())
    logger.info(f"[ColK] MP={mp!r} Unidad={unidad!r}")

    # 1. Navegar a Variables de Materiales
    try:
        navegar_variables_materiales(driver, timeout)
    except Exception as exc:
        return False, f"No se pudo navegar a Variables de Materiales: {exc}"

    # 2. Buscar MP
    try:
        campo = WebDriverWait(driver, T_ELEMENT).until(
            EC.element_to_be_clickable((By.ID, VAR_BUSQUEDA_ID))
        )
        click_safe(driver, campo)
        campo.clear()
        time.sleep(0.3)
        campo.send_keys(mp)
        campo.send_keys(Keys.RETURN)
        logger.debug(f"[ColK] Buscando MP: {mp!r}")
        time.sleep(timeout)  # Esperar resultados AJAX
    except TimeoutException:
        return False, f"Campo búsqueda no encontrado (ID: {VAR_BUSQUEDA_ID})"

    # 3. Seleccionar fila exacta (puede haber varias páginas)
    encontrado = _seleccionar_fila_exacta(driver, mp)
    if not encontrado:
        return False, f"MP '{mp}' no encontrada en Variables de Materiales"

    time.sleep(1.5)

    # 4. Clic en Editar
    ok_editar, err = _click_editar(driver)
    if not ok_editar:
        return False, f"No se pudo hacer clic en Editar: {err}"

    # 5. Cambiar Unidad de Medida
    try:
        abrir_dropdown(driver, VAR_UNIDAD_LABEL, T_DROPDOWN)
    except TimeoutException:
        return False, f"Dropdown Unidad de medida no encontrado (ID: {VAR_UNIDAD_LABEL})"

    ok, det = seleccionar_opcion_dropdown(driver, VAR_UNIDAD_PANEL, unidad,
                                          T_DROPDOWN, por_id=True)
    if not ok:
        return False, det

    # 6. Guardar (en Variables no hay BTN_CONFIRMAR)
    ok_g, err_g = _guardar_variables(driver)
    if not ok_g:
        return False, f"No se pudo guardar: {err_g}"

    return True, f"Unidad cambiada a '{unidad}'"


def _seleccionar_fila_exacta(driver, codigo_mp: str) -> bool:
    max_pags = 20
    for _ in range(max_pags):
        try:
            tbody = WebDriverWait(driver, 6).until(
                EC.presence_of_element_located((By.ID, VAR_TABLA_ID))
            )
            filas = tbody.find_elements(By.TAG_NAME, "tr")
            for fila in filas:
                spans = fila.find_elements(By.CLASS_NAME, "preformatted")
                for span in spans:
                    if span.text.strip().upper() == codigo_mp.strip().upper():
                        click_safe(driver, fila)
                        logger.debug(f"[ColK] Fila '{codigo_mp}' seleccionada.")
                        time.sleep(1.5)
                        return True
        except (TimeoutException, StaleElementReferenceException):
            pass

        if not _siguiente_pagina(driver):
            break

    return False


def _siguiente_pagina(driver) -> bool:
    try:
        btn = driver.find_element(
            By.CSS_SELECTOR,
            "a.ui-paginator-next:not(.ui-state-disabled)"
        )
        click_safe(driver, btn)
        time.sleep(2)
        return True
    except NoSuchElementException:
        return False


def _click_editar(driver) -> tuple[bool, str]:
    selectores = [
        (By.XPATH, "//button[.//span[contains(text(),'Editar')]]"),
        (By.XPATH, "//span[contains(@class,'ui-button-text')][text()='Editar']/.."),
        (By.XPATH, "//input[@value='Editar']"),
    ]
    for by, sel in selectores:
        try:
            btn = WebDriverWait(driver, 5).until(EC.element_to_be_clickable((by, sel)))
            click_safe(driver, btn)
            time.sleep(1.5)
            return True, ""
        except TimeoutException:
            continue
    return False, "Botón Editar no encontrado"


def _guardar_variables(driver) -> tuple[bool, str]:
    selectores = [
        (By.XPATH, "//button[.//span[contains(text(),'Guardar')]]"),
        (By.XPATH, "//span[contains(@class,'ui-button-text')][contains(text(),'Guardar')]/.."),
        (By.XPATH, "//input[@value='Guardar']"),
    ]
    for by, sel in selectores:
        try:
            btn = WebDriverWait(driver, 5).until(EC.element_to_be_clickable((by, sel)))
            click_safe(driver, btn)
            time.sleep(2)
            return True, ""
        except TimeoutException:
            continue
    return False, "Botón Guardar no encontrado en Variables de Materiales"
