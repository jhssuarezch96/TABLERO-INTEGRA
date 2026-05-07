# ============================================================
#  core/login.py
#  Login automático al ERP usando credenciales del .env.
#
#  Selectores (PrimeFaces JSF):
#    Usuario:  #frmContent:txt_usuario
#    Password: #frmContent:txt_password
#    Botón:    #frmContent:btn_ingresar
#
#  Flujo:
#    1. Navegar a URL_LOGIN
#    2. Esperar que el formulario esté listo
#    3. Ingresar usuario y contraseña
#    4. Click en "Ingresar"
#    5. Detectar resultado: éxito (redirige fuera de /login)
#       o error (mensaje de credenciales inválidas)
# ============================================================

import logging
import time

from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException
from selenium.webdriver.remote.webdriver import WebDriver

from config.settings import ERP_USUARIO, ERP_PASSWORD, URL_LOGIN, TIMEOUT

logger = logging.getLogger("erp_automation")

# ── Selectores del formulario de login ───────────────────────
USUARIO_ID  = "frmContent:txt_usuario"
PASSWORD_ID = "frmContent:txt_password"
BTN_ID      = "frmContent:btn_ingresar"
MSG_ERROR_XPATH = (
    "//*[contains(@class,'ui-messages-error') "
    "or contains(@class,'ui-message-error') "
    "or contains(@id,'messages')]"
    "[normalize-space(.) != '']"
)


class LoginFallidoError(Exception):
    """El ERP rechazó las credenciales o no se pudo completar el login."""


def hacer_login(driver: WebDriver, url_destino: str = None) -> None:
    """
    Navega a URL_LOGIN, completa el formulario con las credenciales
    del .env y verifica que el login sea exitoso.

    Args:
        url_destino: si se indica, navega a esa URL tras el login.
                     Si no, el ERP redirige a su página principal.

    Raises:
        LoginFallidoError: si el ERP muestra error de credenciales
                           o si no redirige fuera de la página de login.
    """
    logger.info(f"[Login] Navegando a: {URL_LOGIN}")
    driver.get(URL_LOGIN)

    wait = WebDriverWait(driver, TIMEOUT)

    # ── Esperar que el campo usuario esté listo ───────────────
    try:
        campo_usuario = wait.until(
            EC.element_to_be_clickable((By.ID, USUARIO_ID))
        )
    except TimeoutException:
        raise LoginFallidoError(
            f"Timeout esperando el formulario de login en: {URL_LOGIN}\n"
            f"  Verificar que la URL sea correcta en el .env (URL_LOGIN)."
        )

    # ── Ingresar credenciales ─────────────────────────────────
    campo_usuario.clear()
    campo_usuario.send_keys(ERP_USUARIO)
    logger.debug(f"[Login] Usuario ingresado: {ERP_USUARIO!r}")

    try:
        campo_pass = wait.until(
            EC.element_to_be_clickable((By.ID, PASSWORD_ID))
        )
    except TimeoutException:
        raise LoginFallidoError(
            f"No se encontró el campo contraseña (ID: '{PASSWORD_ID}'). "
            f"Verificar el selector en core/login.py → PASSWORD_ID."
        )

    campo_pass.clear()
    campo_pass.send_keys(ERP_PASSWORD)
    logger.debug("[Login] Contraseña ingresada.")

    # ── Click en Ingresar ─────────────────────────────────────
    try:
        btn = wait.until(EC.element_to_be_clickable((By.ID, BTN_ID)))
    except TimeoutException:
        raise LoginFallidoError(
            f"No se encontró el botón Ingresar (ID: '{BTN_ID}'). "
            f"Verificar el selector en core/login.py → BTN_ID."
        )

    driver.execute_script("arguments[0].click();", btn)
    logger.debug("[Login] Botón 'Ingresar' clickeado.")

    # ── Verificar resultado ───────────────────────────────────
    time.sleep(2)  # Dar tiempo al AJAX del login

    # Opción A: el ERP redirigió fuera de la página de login → éxito
    if "login" not in driver.current_url.lower():
        logger.info(f"[Login] ✔ Login exitoso — URL actual: {driver.current_url}")
        if url_destino:
            logger.info(f"[Login] Navegando a destino: {url_destino}")
            driver.get(url_destino)
            time.sleep(2)
        return

    # Opción B: seguimos en login, buscar mensaje de error del ERP
    try:
        msg_elem = WebDriverWait(driver, 4).until(
            EC.visibility_of_element_located((By.XPATH, MSG_ERROR_XPATH))
        )
        msg_texto = msg_elem.text.strip()
        raise LoginFallidoError(
            f"El ERP rechazó las credenciales: '{msg_texto}'\n"
            f"  Verificar ERP_USUARIO y ERP_PASSWORD en el archivo .env."
        )
    except TimeoutException:
        pass

    # Opción C: sin mensaje pero seguimos en login → fallo silencioso
    raise LoginFallidoError(
        "No se pudo confirmar el login. El navegador sigue en la página de login.\n"
        "  Posibles causas: credenciales incorrectas, sesión bloqueada, "
        "o el ERP tardó más de lo esperado."
    )
