# ============================================================
#  utils/helpers.py
# ============================================================

import logging
import time
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

logger = logging.getLogger("erp_automation")


def esperar_pagina_lista(driver, ancla_id: str, timeout: int = 30) -> None:
    """
    Espera a que una página PrimeFaces/JSF esté completamente lista
    antes de que el script intente interactuar con ella.

    Hace TRES verificaciones en cadena:
      1. document.readyState == 'complete'   → HTML + CSS + JS descargados
      2. jQuery.active == 0                  → sin peticiones AJAX pendientes
      3. El elemento ancla está clickeable   → el componente clave renderizado

    Args:
        driver:    WebDriver activo
        ancla_id:  ID del primer elemento con el que el paso va a interactuar.
                   Sirve como señal de que PrimeFaces terminó de pintar la página.
        timeout:   segundos máximos de espera (default 30)

    Raises:
        TimeoutException: si la página no queda lista en timeout segundos.
    """
    wait = WebDriverWait(driver, timeout)

    # ── 1. Esperar readyState complete ───────────────────────
    try:
        wait.until(
            lambda d: d.execute_script("return document.readyState") == "complete"
        )
        logger.debug("[Wait] document.readyState = complete")
    except TimeoutException:
        logger.warning("[Wait] document.readyState no llegó a 'complete' — continuando.")

    # ── 2. Esperar que jQuery no tenga AJAX activo ───────────
    #    PrimeFaces usa jQuery internamente para todos sus AJAX.
    #    jQuery.active == 0 significa que no hay peticiones en vuelo.
    try:
        wait.until(
            lambda d: d.execute_script(
                "return (typeof jQuery === 'undefined') || (jQuery.active === 0)"
            )
        )
        logger.debug("[Wait] jQuery.active = 0")
    except TimeoutException:
        logger.warning("[Wait] jQuery.active no llegó a 0 — continuando de todos modos.")

    # ── 3. Esperar que el elemento ancla esté clickeable ─────
    #    Es la verificación más importante: confirma que PrimeFaces
    #    terminó de renderizar el componente con el que vamos a
    #    interactuar primero en ese paso.
    try:
        WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((By.ID, ancla_id))
        )
        logger.debug(f"[Wait] Página lista — ancla '{ancla_id}' clickeable.")
    except TimeoutException:
        logger.error(
            f"[Wait] Timeout ({timeout}s) esperando '{ancla_id}'.\n"
            f"  → La página tardó demasiado o el ID del ancla es incorrecto.\n"
            f"  → Considera aumentar TIMEOUT en el .env."
        )
        raise


def esperar_elemento(driver, by, valor, timeout=20):
    try:
        return WebDriverWait(driver, timeout).until(
            EC.visibility_of_element_located((by, valor))
        )
    except TimeoutException:
        logger.error(f"Timeout esperando elemento visible: {valor}")
        raise


def esperar_clickeable(driver, by, valor, timeout=20):
    try:
        return WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((by, valor))
        )
    except TimeoutException:
        logger.error(f"Timeout esperando elemento clickeable: {valor}")
        raise


def esperar_cualquiera(driver, locators: list, timeout=10):
    """
    Espera a que aparezca CUALQUIERA de los elementos de la lista.
    Retorna (índice, elemento) del primero que aparezca.
    Útil para detectar éxito O error del ERP simultáneamente.
    """
    fin = time.time() + timeout
    while time.time() < fin:
        for i, (by, valor) in enumerate(locators):
            try:
                elementos = driver.find_elements(by, valor)
                if elementos and elementos[0].is_displayed():
                    return i, elementos[0]
            except Exception:
                pass
        time.sleep(0.3)
    return None, None


def limpiar_y_escribir(driver, elemento, texto: str):
    driver.execute_script("arguments[0].scrollIntoView(true);", elemento)
    elemento.clear()
    elemento.send_keys(str(texto))


def scroll_a_elemento(driver, elemento):
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elemento)


def elemento_presente(driver, by, valor, timeout=5) -> bool:
    try:
        WebDriverWait(driver, timeout).until(
            EC.presence_of_element_located((by, valor))
        )
        return True
    except TimeoutException:
        return False


def sesion_activa(driver, login_indicador: str) -> bool:
    """
    Devuelve False si la URL actual contiene el indicador de login,
    lo que significa que la sesión expiró.
    """
    return login_indicador.lower() not in driver.current_url.lower()
