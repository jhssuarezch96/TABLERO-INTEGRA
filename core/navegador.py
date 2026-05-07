# ============================================================
#  core/navegador.py
#  Inicialización y gestión del WebDriver de Chrome.
# ============================================================

import logging
from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager

from config.settings import HEADLESS

logger = logging.getLogger("erp_automation")


def crear_driver() -> webdriver.Chrome:
    """
    Crea y devuelve un WebDriver de Chrome con opciones óptimas
    para entornos corporativos / intranet.
    """
    opciones = Options()

    if HEADLESS:
        opciones.add_argument("--headless=new")

    # Opciones de estabilidad
    opciones.add_argument("--no-sandbox")
    # Desactivar popup "¿Guardar contraseña?" de Chrome
    # Este popup aparece tras el login y puede bloquear elementos del menú
    opciones.add_experimental_option("prefs", {
        "credentials_enable_service": False,
        "profile.password_manager_enabled": False,
        "profile.password_manager_leak_detection": False,
    })
    opciones.add_argument("--disable-dev-shm-usage")
    opciones.add_argument("--disable-gpu")
    opciones.add_argument("--disable-extensions")
    opciones.add_argument("--disable-popup-blocking")
    opciones.add_argument("--start-maximized")

    # Evitar detección como bot
    opciones.add_argument("--disable-blink-features=AutomationControlled")
    opciones.add_experimental_option("excludeSwitches", ["enable-automation"])
    opciones.add_experimental_option("useAutomationExtension", False)

    service = Service(ChromeDriverManager().install())
    driver  = webdriver.Chrome(service=service, options=opciones)

    # Ocultar el flag navigator.webdriver
    driver.execute_cdp_cmd(
        "Page.addScriptToEvaluateOnNewDocument",
        {"source": "Object.defineProperty(navigator,'webdriver',{get:()=>undefined})"},
    )

    logger.info("Navegador Chrome iniciado correctamente.")
    return driver


def cerrar_driver(driver) -> None:
    try:
        from selenium.webdriver.common.by import By
        from selenium.webdriver.support.ui import WebDriverWait
        from selenium.webdriver.support import expected_conditions as EC
        import logging
        logger = logging.getLogger("erp_automation")
        logger.info("[Navegador] Cerrando sesión ERP...")
        btn = WebDriverWait(driver, 8).until(
            EC.element_to_be_clickable((By.ID, "stackform:btn_cerrar_sesion"))
        )
        driver.execute_script("arguments[0].click();", btn)
        import time; time.sleep(2)
        logger.info("[Navegador] Sesión cerrada correctamente.")
    except Exception as exc:
        logging.getLogger("erp_automation").warning(
            f"[Navegador] No se pudo cerrar sesión: {exc}"
        )
    finally:
        try:
            driver.quit()
            logging.getLogger("erp_automation").info(
                "Navegador Chrome cerrado correctamente."
            )
        except Exception:
            pass
