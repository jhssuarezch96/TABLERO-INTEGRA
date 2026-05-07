# ============================================================
#  core/formulario_paso2.py
#  Interacción con la página de Estructura de Producto.
#  Flujo por fila:
#    1. Escribir Código Antiguo → ENTER para disparar búsqueda
#    2. Dropdown Code128
#    3. Dropdown Línea (MÉDICO, fijo)
#    4. Dropdown Sublínea (varía por fila)
#    5. Abrir picklist Familia → doble clic en ítem → Cerrar
#    6. Guardar
# ============================================================

import logging
import time

from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
from selenium.common.exceptions import TimeoutException

from config.settings import TIMEOUT
from erp_selectors.erp_selectors_paso2 import (
    COD_ANTIGUO_INPUT_ID,
    CODBAR_TRIGGER_ID, CODBAR_OPCION_XPATH, CODBAR_OPCION_ID_XPATH,
    LINEA_TRIGGER_ID, LINEA_OPCION_XPATH, LINEA_OPCION_ID_XPATH,
    SUBLINEA_TRIGGER_ID,
    BTN_FAMILIA_ID,
    PICKLIST_SOURCE_XPATH,
    BTN_CERRAR_XPATH, BTN_CERRAR_XPATH2,
    BTN_GUARDAR_XPATH, BTN_GUARDAR_XPATH2,
    MSG_EXITO_XPATH, MSG_ERROR_XPATH, MSG_ERROR_XPATH2,
)
from utils.helpers import (
    esperar_elemento, esperar_clickeable,
    esperar_cualquiera, scroll_a_elemento, limpiar_y_escribir,
    esperar_pagina_lista,
)

logger = logging.getLogger("erp_automation")


class FormularioPaso2:

    def __init__(self, driver):
        self.driver = driver
        self.wait   = WebDriverWait(driver, TIMEOUT)

    # ── 1. Código Antiguo ────────────────────────────────────
    def buscar_codigo_antiguo(self, codigo: str) -> None:
        """Escribe el código y presiona ENTER para disparar la búsqueda."""
        campo = esperar_elemento(self.driver, By.ID, COD_ANTIGUO_INPUT_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        limpiar_y_escribir(self.driver, campo, codigo)
        campo.send_keys(Keys.ENTER)
        logger.debug(f"Código Antiguo escrito y ENTER enviado: {codigo!r}")

        # Esperar que el DOM se estabilice completamente tras el AJAX
        WebDriverWait(self.driver, TIMEOUT).until(
            lambda d: d.execute_script(
                "return (typeof jQuery === 'undefined') || (jQuery.active === 0)"
            )
        )
        time.sleep(3)
        # Re-localizar el campo para evitar StaleElementReference
        WebDriverWait(self.driver, TIMEOUT).until(
            EC.presence_of_element_located((By.ID, COD_ANTIGUO_INPUT_ID))
        )

    def ya_configurado(self) -> bool:
        """
        Verifica si el registro ya tiene Code128 asignado.
        Si ya tiene valor, la fila fue configurada en corrida anterior.
        """
        try:
            label = self.driver.find_element(
                By.ID, "TblEstructuraProductoForm:tcbStrId_label"
            )
            valor = label.text.strip()
            ya = valor not in ("", "Seleccione...", "SELECCIONE...")
            if ya:
                logger.debug(f"[P2] Ya configurado — Code128: '{valor}'")
            return ya
        except Exception:
            return False
            
    def seleccionar_codbar(self) -> None:
        # Abrir el panel del dropdown
        trigger = esperar_clickeable(self.driver, By.ID, CODBAR_TRIGGER_ID, TIMEOUT)
        scroll_a_elemento(self.driver, trigger)
        trigger.click()

        # Esperar que el panel esté completamente visible antes de interactuar
        time.sleep(1)

        # Buscar la opción
        try:
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, CODBAR_OPCION_XPATH))
            )
        except TimeoutException:
            logger.warning("data-label Code128 no encontrado, usando ID del <li>")
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, CODBAR_OPCION_ID_XPATH))
            )

        # Usar JavaScript para garantizar el click en PrimeFaces
        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(2)   # esperar que el dropdown cierre antes del siguiente
        logger.debug("Code128 seleccionado.")

    # ── 3. Dropdown Línea (fijo: MÉDICO) ─────────────────────
    def seleccionar_linea(self) -> None:
        trigger = esperar_clickeable(self.driver, By.ID, LINEA_TRIGGER_ID, TIMEOUT)
        scroll_a_elemento(self.driver, trigger)
        trigger.click()
        time.sleep(1)

        # Usar ID exacto del <li> directamente — más rápido y confiable
        opcion = WebDriverWait(self.driver, TIMEOUT).until(
            EC.visibility_of_element_located((By.ID, "TblEstructuraProductoForm:lisNumId_1"))
        )
        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(2)
        logger.debug("Línea MÉDICO seleccionada.")

    # ── 4. Dropdown Sublínea (dinámico por fila) ─────────────
    def seleccionar_sublinea(self, sublinea: str) -> None:
        trigger = esperar_clickeable(self.driver, By.ID, SUBLINEA_TRIGGER_ID, TIMEOUT)
        scroll_a_elemento(self.driver, trigger)
        trigger.click()
        time.sleep(1)

        xpath = f"//li[normalize-space(@data-label)='{sublinea}']"
        try:
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, xpath))
            )
        except TimeoutException:
            xpath_txt = f"//ul[contains(@id,'sllNumId_items')]//li[normalize-space()='{sublinea}']"
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, xpath_txt))
            )

        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(2)   # esperar que el dropdown cierre antes del siguiente
        logger.debug(f"Sublínea seleccionada: {sublinea!r}")

    # ── 5a. Abrir Picklist Familia ────────────────────────────
    def abrir_picklist_familia(self) -> None:
        btn = esperar_clickeable(self.driver, By.ID, BTN_FAMILIA_ID, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        btn.click()
        logger.debug("Picklist Familia abierto.")

        # Esperar que el panel del picklist esté visible
        self.wait.until(
            EC.visibility_of_element_located(
                (By.XPATH, "//div[contains(@class,'ui-picklist') and contains(@class,'ui-widget')]")
            )
        )

    # ── 5b. Seleccionar ítem en Picklist ─────────────────────
    def seleccionar_familia(self, familia: str) -> None:
        """
        Busca el ítem en la columna SOURCE del picklist y hace doble clic
        para moverlo a SELECTED. Si la familia ya está en SELECTED, cierra
        el picklist sin hacer nada (registro ya configurado).
        """
        # Verificar si la familia ya está en la columna SELECTED
        xpath_ya_seleccionada = (
            f"//ul[contains(@class,'ui-picklist-target')]"
            f"//li[@data-item-label='{familia}' or normalize-space()='{familia}']"
        )
        try:
            WebDriverWait(self.driver, 4).until(
                EC.visibility_of_element_located((By.XPATH, xpath_ya_seleccionada))
            )
            logger.debug(f"Familia '{familia}' ya estaba seleccionada — cerrando picklist.")
            return  # Ya asignada, cerrar picklist sin tocar nada
        except TimeoutException:
            pass  # No está seleccionada — continuar a seleccionarla

        # XPath dinámico: busca en la lista source por data-item-label o texto
        xpath_item = (
            f"//ul[contains(@class,'ui-picklist-source')]"
            f"//li[@data-item-label='{familia}' or normalize-space()='{familia}']"
        )

        try:
            item = esperar_clickeable(self.driver, By.XPATH, xpath_item, TIMEOUT)
        except TimeoutException:
            raise ValueError(
                f"Familia '{familia}' no encontrada en el picklist. "
                f"Verificar que el valor en el Excel coincida exactamente con el ERP."
            )

        scroll_a_elemento(self.driver, item)

        # Doble clic para mover de SOURCE → SELECTED
        ActionChains(self.driver).double_click(item).perform()
        logger.debug(f"Familia seleccionada en picklist: {familia!r}")

        # Breve pausa para que el AJAX del picklist complete el movimiento
        time.sleep(3)

    # ── 5c. Cerrar Picklist ───────────────────────────────────
    def cerrar_picklist(self) -> None:
        xpath_cerrar = (
            "//form[@id='pickListForm']//button[contains(.,'Cerrar')] | "
            "//button[contains(@id,'pickListForm') and contains(.,'Cerrar')]"
        )
        btn = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.XPATH, xpath_cerrar))
        )
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("Picklist cerrado.")

        try:
            WebDriverWait(self.driver, 8).until(
                EC.invisibility_of_element_located(
                    (By.XPATH, "//form[@id='pickListForm']")
                )
            )
        except TimeoutException:
            logger.warning("El panel del picklist no desapareció tras cerrar.")

    # ── 6. Guardar ────────────────────────────────────────────
    def click_guardar(self) -> None:
        try:
            btn = esperar_clickeable(self.driver, By.XPATH, BTN_GUARDAR_XPATH, TIMEOUT)
        except TimeoutException:
            btn = esperar_clickeable(self.driver, By.XPATH, BTN_GUARDAR_XPATH2, TIMEOUT)

        scroll_a_elemento(self.driver, btn)
        btn.click()
        logger.debug("Guardar clickeado.")
    
    # ── 6b. Confirmar "¿Está seguro de guardar?" ─────────────
    def click_confirmar_si(self) -> None:
        btn = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, "TblEstructuraProductoForm:yesBut"))
        )
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("Confirmación 'Sí' clickeada.")

    # ── 7. Confirmar resultado ────────────────────────────────
    def obtener_resultado(self) -> tuple[bool, str]:
        """
        Igual que en Paso 1: espera señal de éxito o error del ERP.
        """
        locators = [
            (By.XPATH, MSG_EXITO_XPATH),
            (By.XPATH, MSG_ERROR_XPATH),
            (By.XPATH, MSG_ERROR_XPATH2),
        ]
        idx, elemento = esperar_cualquiera(self.driver, locators, timeout=20)

        if idx == 0:
            return True, "Registro guardado correctamente"

        if idx in (1, 2):
            try:
                msg = elemento.text.strip()
            except Exception:
                msg = "Error del ERP (sin texto)"
            return False, f"ERP reportó error: {msg}"

        # Fallback: si el campo Código Antiguo quedó vacío = ERP reinició el form
        try:
            campo = self.driver.find_element(By.ID, COD_ANTIGUO_INPUT_ID)
            if campo.get_attribute("value") in ("", None):
                return True, "Registro guardado (formulario reiniciado)"
        except Exception:
            pass

        return False, "Timeout: no se pudo confirmar el guardado"
