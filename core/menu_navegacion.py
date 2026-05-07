# ============================================================
#  core/menu_navegacion.py
#  Navegación mediante clicks en el menú del ERP.
# ============================================================

import logging
import time

from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.remote.webdriver import WebDriver

from config.settings import TIMEOUT
from utils.helpers import esperar_pagina_lista

logger = logging.getLogger("erp_automation")

_BTN_HAMBURGUESA      = "menu-button"
_MENU_INGENIERIA      = "menu-form:j_idt117_5"
_MENU_MATERIALES      = "menu-form:j_idt117_5_2"
_MENU_CREAR_REGISTRO  = "menu-form:j_idt117_5_2_0"
_MENU_ESTRUCTURA_PROD = "menu-form:j_idt117_5_4"
_MENU_ESTRUCTURA_ITEM = "menu-form:j_idt117_5_4_0"

ANCLA_PASO1 = "TblRegistroListForm:datalist:createButton"
ANCLA_PASO2 = "TblEstructuraProductoForm:regStrCodAntiguoIni"
ANCLA_PASO3 = "TblEstructuraProductoForm:regStrCodAntiguoIni"


def _cerrar_menu_si_abierto(driver: WebDriver) -> None:
    """Si el menú está abierto lo cierra para empezar desde estado limpio."""
    try:
        WebDriverWait(driver, 3).until(
            EC.visibility_of_element_located((By.ID, _MENU_INGENIERIA))
        )
        # Menú abierto — cerrarlo
        btn = driver.find_element(By.ID, _BTN_HAMBURGUESA)
        driver.execute_script("arguments[0].click();", btn)
        time.sleep(1.0)
        logger.debug("[Menú] Menú cerrado para estado limpio.")
    except Exception:
        pass  # Ya estaba cerrado


def _abrir_menu(driver: WebDriver) -> None:
    wait = WebDriverWait(driver, TIMEOUT)
    try:
        WebDriverWait(driver, 3).until(
            EC.visibility_of_element_located((By.ID, _MENU_INGENIERIA))
        )
        logger.debug("[Menú] Menú lateral ya está abierto.")
        return
    except TimeoutException:
        pass

    try:
        btn = wait.until(EC.element_to_be_clickable((By.ID, _BTN_HAMBURGUESA)))
        driver.execute_script("arguments[0].click();", btn)
        logger.debug("[Menú] Botón hamburguesa clickeado.")
        wait.until(EC.visibility_of_element_located((By.ID, _MENU_INGENIERIA)))
        time.sleep(0.5)
    except TimeoutException:
        raise TimeoutException(
            f"No se pudo abrir el menú lateral (ID: '{_BTN_HAMBURGUESA}')."
        )


def _click_menu(driver: WebDriver, item_id: str, descripcion: str) -> None:
    try:
        elemento = WebDriverWait(driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, item_id))
        )
        try:
            enlace = elemento.find_element(By.TAG_NAME, "a")
            driver.execute_script("arguments[0].click();", enlace)
        except Exception:
            driver.execute_script("arguments[0].click();", elemento)
        logger.debug(f"[Menú] Click: {descripcion} ({item_id})")
    except TimeoutException:
        raise TimeoutException(
            f"No se encontró el ítem de menú '{descripcion}' (ID: {item_id})."
        )


def _hover_menu(driver: WebDriver, item_id: str, descripcion: str) -> None:
    try:
        elemento = WebDriverWait(driver, TIMEOUT).until(
            EC.visibility_of_element_located((By.ID, item_id))
        )
        ActionChains(driver).move_to_element(elemento).perform()
        time.sleep(0.5)
        try:
            enlace = elemento.find_element(By.TAG_NAME, "a")
            driver.execute_script("arguments[0].click();", enlace)
        except Exception:
            driver.execute_script("arguments[0].click();", elemento)
        logger.debug(f"[Menú] Hover+Click: {descripcion} ({item_id})")
        time.sleep(1.0)
    except TimeoutException:
        raise TimeoutException(
            f"No se encontró el submenú '{descripcion}' (ID: {item_id})."
        )

def _expandir_ingenieria(driver: WebDriver) -> None:
    """
    Expande la sección INGENIERIA del menú solo si no está ya expandida.
    Si ya está expandida (el submenú hijo es visible), no hace click
    para evitar colapsarla accidentalmente.
    """
    # Verificar si el submenú hijo ya está visible
    try:
        WebDriverWait(driver, 2).until(
            EC.visibility_of_element_located((By.ID, _MENU_MATERIALES))
        )
        logger.debug("[Menú] INGENIERIA ya expandida.")
        return  # Ya expandida — no tocar
    except TimeoutException:
        pass  # No expandida — hacer click

    _click_menu(driver, _MENU_INGENIERIA, "INGENIERIA")
    logger.debug("[Menú] INGENIERIA expandida.")

def navegar_a_estructura_producto(driver: WebDriver) -> None:
    logger.info("[Menú] → INGENIERIA > Estructura productos > Estructura producto")
    _cerrar_menu_si_abierto(driver)
    _abrir_menu(driver)
    _expandir_ingenieria(driver)
    time.sleep(1.5)
    _hover_menu(driver, _MENU_ESTRUCTURA_PROD, "Estructura productos")
    time.sleep(0.8)
    _click_menu(driver, _MENU_ESTRUCTURA_ITEM, "Estructura producto")
    logger.info("[Menú] Esperando que Estructura producto cargue...")
    esperar_pagina_lista(driver, ancla_id=ANCLA_PASO2, timeout=TIMEOUT + 15)
    logger.info("[Menú] ✔ Estructura producto lista.")


def navegar_a_crear_registro(driver: WebDriver) -> None:
    """
    Navega a Crear registro via menú.
    Siempre cierra el menú primero para garantizar estado limpio.
    """
    logger.info("[Menú] → INGENIERIA > Materiales > Crear registro")
    _cerrar_menu_si_abierto(driver)
    _abrir_menu(driver)
    _expandir_ingenieria(driver)
    time.sleep(1.5)
    _hover_menu(driver, _MENU_MATERIALES, "Materiales")
    time.sleep(0.8)
    _click_menu(driver, _MENU_CREAR_REGISTRO, "Crear registro")
    logger.info("[Menú] Esperando que Crear registro cargue...")
    WebDriverWait(driver, TIMEOUT + 15).until(
        lambda d: d.execute_script("return document.readyState") == "complete"
    )
    WebDriverWait(driver, TIMEOUT + 15).until(
        lambda d: d.execute_script(
            "return (typeof jQuery === 'undefined') || (jQuery.active === 0)"
        )
    )
    time.sleep(2)
    logger.info("[Menú] ✔ Crear registro lista.")
