# ============================================================
#  core/formulario.py
# ============================================================

import logging
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

from config.settings import TIMEOUT
from erp_selectors.erp_selectors import (
    DESCRIPCION_ID, COD_ANTIGUO_ID,
    TIPO_REGISTRO_TRIGGER_ID, TIPO_REGISTRO_OPCION_XPATH, TIPO_REGISTRO_OPCION_ID_XPATH,
    BTN_CREAR_XPATH, BTN_GUARDAR_XPATH, FORM_CONTAINER_ID,
    BTN_CONFIRMAR_SI_XPATH, BTN_CONFIRMAR_SI_XPATH2, BTN_CONFIRMAR_SI_XPATH3,
    MSG_EXITO_XPATH, MSG_ERROR_XPATH, MSG_ERROR_XPATH2,
    MSG_DUPLICADO_XPATH, BTN_CANCELAR_ID, BTN_CANCELAR_SI_ID,
)
from utils.helpers import (
    esperar_elemento, esperar_clickeable, esperar_cualquiera,
    limpiar_y_escribir, scroll_a_elemento,
)

logger = logging.getLogger("erp_automation")


class FormularioERP:

    def __init__(self, driver):
        self.driver = driver
        self.wait   = WebDriverWait(driver, TIMEOUT)

    # ── 1. Abrir formulario ──────────────────────────────────
    def click_crear(self) -> None:
        btn = esperar_clickeable(self.driver, By.XPATH, BTN_CREAR_XPATH, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        btn.click()
        logger.debug("Botón Crear clickeado.")

    # ── 2. Esperar formulario ────────────────────────────────
    def esperar_formulario(self) -> None:
        self.wait.until(EC.visibility_of_element_located((By.ID, FORM_CONTAINER_ID)))
        logger.debug("Formulario visible.")

    # ── 3. Descripción ───────────────────────────────────────
    def llenar_descripcion(self, texto: str) -> None:
        campo = esperar_elemento(self.driver, By.ID, DESCRIPCION_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        limpiar_y_escribir(self.driver, campo, texto)
        campo.send_keys(Keys.TAB)
        logger.debug(f"Descripción: {texto!r}")

    # ── 4. Dropdown Tipo Registro ────────────────────────────
    def seleccionar_tipo_registro(self) -> None:
        trigger = esperar_clickeable(self.driver, By.ID, TIPO_REGISTRO_TRIGGER_ID, TIMEOUT)
        scroll_a_elemento(self.driver, trigger)
        trigger.click()

        try:
            opcion = esperar_clickeable(self.driver, By.XPATH, TIPO_REGISTRO_OPCION_XPATH, TIMEOUT)
        except TimeoutException:
            logger.warning("Selector data-label falló, usando ID del <li>…")
            opcion = esperar_clickeable(self.driver, By.XPATH, TIPO_REGISTRO_OPCION_ID_XPATH, TIMEOUT)

        opcion.click()
        logger.debug("Tipo Registro: PRODUCTO EN PROCESO")

    # ── 5. Código Antiguo ────────────────────────────────────
    def llenar_codigo_antiguo(self, codigo: str) -> None:
        campo = esperar_elemento(self.driver, By.ID, COD_ANTIGUO_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        limpiar_y_escribir(self.driver, campo, codigo)
        campo.send_keys(Keys.TAB)
        logger.debug(f"Código Antiguo: {codigo!r}")

    # ── 6. Guardar ───────────────────────────────────────────
    def click_guardar(self) -> None:
        btn = esperar_clickeable(self.driver, By.XPATH, BTN_GUARDAR_XPATH, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        btn.click()
        logger.debug("Botón Guardar clickeado.")

    # ── 7. Confirmar diálogo "¿Desea guardar?" (NUEVO) ───────
    def confirmar_dialogo_si(self) -> None:
        """
        Detecta el diálogo de confirmación PrimeFaces y hace clic en 'Si'.
        Prueba tres selectores en cascada por robustez.
        Si el diálogo no aparece en 5 s, continúa sin error
        (puede que el ERP no siempre lo muestre).
        """
        logger.debug("Esperando diálogo de confirmación…")

        xpaths = [
            BTN_CONFIRMAR_SI_XPATH,
            BTN_CONFIRMAR_SI_XPATH2,
            BTN_CONFIRMAR_SI_XPATH3,
        ]

        for xpath in xpaths:
            try:
                btn = WebDriverWait(self.driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, xpath))
                )
                scroll_a_elemento(self.driver, btn)
                btn.click()
                logger.debug(f"Diálogo confirmado con selector: {xpath}")
                return
            except TimeoutException:
                continue

        # Si ningún selector encontró el botón, el diálogo no apareció
        logger.debug("Diálogo de confirmación no detectado — se omite este paso.")

    # ── 8. Obtener resultado ─────────────────────────────────
    def obtener_resultado(self) -> tuple[bool, str]:
        """
        Espera respuesta del ERP tras confirmar. Estrategia multi-señal.
        """
        locators = [
            (By.XPATH, MSG_EXITO_XPATH),
            (By.XPATH, MSG_ERROR_XPATH),
            (By.XPATH, MSG_ERROR_XPATH2),
            (By.XPATH, MSG_DUPLICADO_XPATH),
        ]

        idx, elemento = esperar_cualquiera(self.driver, locators, timeout=15)

        if idx == 0:
            return True, "Registro guardado correctamente"

        if idx == 3:
            # Código duplicado — cancelar formulario y avanzar
            logger.warning("[P1] Código duplicado detectado — cancelando y avanzando.")
            self._cancelar_duplicado()
            return True, "Registro ya existía — omitido correctamente"

        if idx in (1, 2):
            try:
                mensaje_erp = elemento.text.strip()
            except Exception:
                mensaje_erp = "Error del ERP (sin texto recuperable)"
            return False, f"ERP reportó error: {mensaje_erp}"

        # Fallback: formulario desaparece
        try:
            WebDriverWait(self.driver, 8).until(
                EC.invisibility_of_element_located((By.ID, FORM_CONTAINER_ID))
            )
            return True, "Registro guardado (formulario cerrado)"
        except TimeoutException:
            pass

        # Fallback: botón Crear activo de nuevo
        try:
            WebDriverWait(self.driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, BTN_CREAR_XPATH))
            )
            return True, "Registro guardado (botón Crear disponible)"
        except TimeoutException:
            pass

        return False, "Timeout: no se pudo confirmar el guardado"

    def _cancelar_duplicado(self) -> None:
        """Cancela el formulario cuando el código ya existe en el ERP."""
        import time
        try:
            btn = WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((By.ID, BTN_CANCELAR_ID))
            )
            self.driver.execute_script("arguments[0].click();", btn)
            time.sleep(1)
            btn_si = WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((By.ID, BTN_CANCELAR_SI_ID))
            )
            self.driver.execute_script("arguments[0].click();", btn_si)
            time.sleep(2)
            logger.debug("[P1] Cancelación de duplicado completada.")
        except Exception as exc:
            logger.warning(f"[P1] Error al cancelar duplicado: {exc}")
