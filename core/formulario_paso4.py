# ============================================================
#  core/formulario_paso4.py
#  Interacción con el ERP para el Paso 4 (Ensambles/Subproductos).
#
#  Sub-paso 4A — registro.xhtml (igual que Paso 1 + tipo dinámico):
#    1. Click Crear
#    2. Llenar Descripción
#    3. Seleccionar Tipo de Registro (dinámico: MP | PP | PT)
#    4. Llenar Código Antiguo (Padre)
#    5. Guardar → Confirmar → Verificar resultado
#
#  Sub-paso 4B — estructuraproducto.xhtml (igual que Paso 2 + Despacha):
#    1. Buscar Código Antiguo
#    2. Seleccionar Code128
#    3. Seleccionar Línea (MÉDICO, fijo)
#    4. Seleccionar Sublínea (dinámico)
#    5. Abrir picklist Familia → seleccionar → cerrar
#    6. Click Despacha si Excel dice "SI"
#    7. Guardar → Confirmar → Verificar resultado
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
from erp_selectors.erp_selectors import (
    DESCRIPCION_ID, COD_ANTIGUO_ID,
    TIPO_REGISTRO_TRIGGER_ID,
    BTN_CREAR_XPATH, BTN_GUARDAR_XPATH, FORM_CONTAINER_ID,
    BTN_CONFIRMAR_SI_XPATH, BTN_CONFIRMAR_SI_XPATH2, BTN_CONFIRMAR_SI_XPATH3,
    MSG_EXITO_XPATH, MSG_ERROR_XPATH, MSG_ERROR_XPATH2,
    MSG_DUPLICADO_XPATH, BTN_CANCELAR_ID, BTN_CANCELAR_SI_ID,
)
from erp_selectors.erp_selectors_paso2 import (
    COD_ANTIGUO_INPUT_ID,
    CODBAR_TRIGGER_ID, CODBAR_OPCION_XPATH, CODBAR_OPCION_ID_XPATH,
    LINEA_TRIGGER_ID,
    SUBLINEA_TRIGGER_ID,
    BTN_FAMILIA_ID,
    BTN_GUARDAR_XPATH  as BTN_GUARDAR_XPATH_P2,
    BTN_GUARDAR_XPATH2 as BTN_GUARDAR_XPATH2_P2,
    MSG_EXITO_XPATH    as MSG_EXITO_XPATH_P2,
    MSG_ERROR_XPATH    as MSG_ERROR_XPATH_P2,
    MSG_ERROR_XPATH2   as MSG_ERROR_XPATH2_P2,
)
from erp_selectors.erp_selectors_paso4 import (
    TIPO_OPCION_XPATH, TIPO_ID_MAP,
    DESPACHA_CHECKBOX_ID,
)
from utils.helpers import (
    esperar_elemento, esperar_clickeable,
    esperar_cualquiera, scroll_a_elemento, limpiar_y_escribir,
)

logger = logging.getLogger("erp_automation")


# ══════════════════════════════════════════════════════════════
#  SUB-PASO 4A — Crear registro (registro.xhtml)
# ══════════════════════════════════════════════════════════════

class FormularioPaso4A:
    """
    Maneja la creación del registro en registro.xhtml.
    Igual que FormularioERP del Paso 1, pero con tipo de registro dinámico.
    """

    def __init__(self, driver):
        self.driver = driver
        self.wait   = WebDriverWait(driver, TIMEOUT)

    def click_crear(self) -> None:
        # Usar ID directo — más confiable que XPath con texto
        btn = esperar_clickeable(
            self.driver, By.ID,
            "TblRegistroListForm:datalist:createButton",
            TIMEOUT
        )
        scroll_a_elemento(self.driver, btn)
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[P4A] Botón Crear clickeado.")
        time.sleep(2)

    def esperar_formulario(self) -> None:
        self.wait.until(EC.visibility_of_element_located((By.ID, FORM_CONTAINER_ID)))
        logger.debug("[P4A] Formulario visible.")

    def llenar_descripcion(self, texto: str) -> None:
        campo = esperar_elemento(self.driver, By.ID, DESCRIPCION_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        limpiar_y_escribir(self.driver, campo, texto)
        campo.send_keys(Keys.TAB)
        logger.debug(f"[P4A] Descripción: {texto!r}")

    def seleccionar_tipo_registro(self, tipo: str) -> None:
        """
        Selecciona el tipo de registro dinámicamente según el valor del Excel.
        tipo puede ser: 'MATERIA PRIMA', 'PRODUCTO EN PROCESO', 'PRODUCTO TERMINADO'
        """
        trigger = esperar_clickeable(self.driver, By.ID, TIPO_REGISTRO_TRIGGER_ID, TIMEOUT)
        scroll_a_elemento(self.driver, trigger)
        trigger.click()
        time.sleep(0.5)

        # Intentar por data-label primero
        xpath_opcion = TIPO_OPCION_XPATH.format(tipo=tipo)
        try:
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, xpath_opcion))
            )
            self.driver.execute_script("arguments[0].click();", opcion)
            logger.debug(f"[P4A] Tipo registro seleccionado: {tipo!r}")
        except TimeoutException:
            # Fallback por ID fijo
            id_fallback = TIPO_ID_MAP.get(tipo)
            if id_fallback:
                opcion = WebDriverWait(self.driver, TIMEOUT).until(
                    EC.visibility_of_element_located((By.ID, id_fallback))
                )
                self.driver.execute_script("arguments[0].click();", opcion)
                logger.debug(f"[P4A] Tipo registro por ID fallback: {tipo!r}")
            else:
                raise ValueError(
                    f"[P4A] Tipo registro '{tipo}' no encontrado en el ERP ni en el mapa de IDs."
                )
        time.sleep(1)

    def llenar_codigo_antiguo(self, codigo: str) -> None:
        campo = esperar_elemento(self.driver, By.ID, COD_ANTIGUO_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        limpiar_y_escribir(self.driver, campo, codigo)
        campo.send_keys(Keys.TAB)
        logger.debug(f"[P4A] Código Antiguo: {codigo!r}")

    def click_guardar(self) -> None:
        btn = esperar_clickeable(self.driver, By.XPATH, BTN_GUARDAR_XPATH, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        btn.click()
        logger.debug("[P4A] Guardar clickeado.")

    def confirmar_dialogo_si(self) -> None:
        for xpath in [BTN_CONFIRMAR_SI_XPATH, BTN_CONFIRMAR_SI_XPATH2, BTN_CONFIRMAR_SI_XPATH3]:
            try:
                btn = WebDriverWait(self.driver, 5).until(
                    EC.element_to_be_clickable((By.XPATH, xpath))
                )
                scroll_a_elemento(self.driver, btn)
                btn.click()
                logger.debug("[P4A] Confirmación 'Sí' clickeada.")
                return
            except TimeoutException:
                continue
        logger.debug("[P4A] Diálogo de confirmación no apareció — continuando.")

    def obtener_resultado(self) -> tuple[bool, str]:
        locators = [
            (By.XPATH, MSG_EXITO_XPATH),
            (By.XPATH, MSG_ERROR_XPATH),
            (By.XPATH, MSG_ERROR_XPATH2),
            (By.XPATH, MSG_DUPLICADO_XPATH),
        ]
        idx, elemento = esperar_cualquiera(self.driver, locators, timeout=15)

        if idx == 0:
            return True, "Registro creado correctamente"

        if idx == 3:
            logger.warning("[P4A] Código duplicado — cancelando y avanzando.")
            self._cancelar_duplicado()
            return True, "Registro ya existía — omitido correctamente"

        if idx in (1, 2):
            try:
                msg = elemento.text.strip()
            except Exception:
                msg = "Error del ERP"
            return False, f"ERP reportó error: {msg}"

        # Fallback
        try:
            WebDriverWait(self.driver, 8).until(
                EC.invisibility_of_element_located((By.ID, FORM_CONTAINER_ID))
            )
            return True, "Registro guardado (formulario cerrado)"
        except TimeoutException:
            pass

        try:
            WebDriverWait(self.driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, BTN_CREAR_XPATH))
            )
            return True, "Registro guardado (botón Crear disponible)"
        except TimeoutException:
            pass

        return False, "Timeout: no se pudo confirmar el guardado"

    def _cancelar_duplicado(self) -> None:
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
            logger.debug("[P4A] Cancelación de duplicado completada.")
        except Exception as exc:
            logger.warning(f"[P4A] Error al cancelar duplicado: {exc}")


# ══════════════════════════════════════════════════════════════
#  SUB-PASO 4B — Estructura de producto (estructuraproducto.xhtml)
# ══════════════════════════════════════════════════════════════

class FormularioPaso4B:
    """
    Maneja la configuración en estructuraproducto.xhtml.
    Igual que FormularioPaso2, pero con campo Despacha adicional.
    """

    def __init__(self, driver):
        self.driver = driver
        self.wait   = WebDriverWait(driver, TIMEOUT)

    def buscar_codigo_antiguo(self, codigo: str) -> None:
        campo = esperar_elemento(self.driver, By.ID, COD_ANTIGUO_INPUT_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        limpiar_y_escribir(self.driver, campo, codigo)
        campo.send_keys(Keys.ENTER)
        logger.debug(f"[P4B] Código Antiguo: {codigo!r}")
        WebDriverWait(self.driver, TIMEOUT).until(
            lambda d: d.execute_script(
                "return (typeof jQuery === 'undefined') || (jQuery.active === 0)"
            )
        )
        time.sleep(4)

    def seleccionar_codbar(self) -> None:
        trigger = esperar_clickeable(self.driver, By.ID, CODBAR_TRIGGER_ID, TIMEOUT)
        scroll_a_elemento(self.driver, trigger)
        trigger.click()
        time.sleep(1)
        try:
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, CODBAR_OPCION_XPATH))
            )
        except TimeoutException:
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, CODBAR_OPCION_ID_XPATH))
            )
        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(2)
        logger.debug("[P4B] Code128 seleccionado.")

    def seleccionar_linea(self) -> None:
        trigger = esperar_clickeable(self.driver, By.ID, LINEA_TRIGGER_ID, TIMEOUT)
        scroll_a_elemento(self.driver, trigger)
        trigger.click()
        time.sleep(1)
        opcion = WebDriverWait(self.driver, TIMEOUT).until(
            EC.visibility_of_element_located((By.ID, "TblEstructuraProductoForm:lisNumId_1"))
        )
        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(2)
        logger.debug("[P4B] Línea MÉDICO seleccionada.")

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
        time.sleep(2)
        logger.debug(f"[P4B] Sublínea: {sublinea!r}")

    def abrir_picklist_familia(self) -> None:
        btn = esperar_clickeable(self.driver, By.ID, BTN_FAMILIA_ID, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        btn.click()
        self.wait.until(
            EC.visibility_of_element_located(
                (By.XPATH, "//div[contains(@class,'ui-picklist') and contains(@class,'ui-widget')]")
            )
        )
        logger.debug("[P4B] Picklist Familia abierto.")

    def seleccionar_familia(self, familia: str) -> None:
        # Verificar si ya está seleccionada
        xpath_ya = (
            f"//ul[contains(@class,'ui-picklist-target')]"
            f"//li[@data-item-label='{familia}' or normalize-space()='{familia}']"
        )
        try:
            WebDriverWait(self.driver, 4).until(
                EC.visibility_of_element_located((By.XPATH, xpath_ya))
            )
            logger.debug(f"[P4B] Familia '{familia}' ya seleccionada.")
            return
        except TimeoutException:
            pass

        xpath_item = (
            f"//ul[contains(@class,'ui-picklist-source')]"
            f"//li[@data-item-label='{familia}' or normalize-space()='{familia}']"
        )
        try:
            item = esperar_clickeable(self.driver, By.XPATH, xpath_item, TIMEOUT)
        except TimeoutException:
            raise ValueError(
                f"[P4B] Familia '{familia}' no encontrada en el picklist."
            )
        scroll_a_elemento(self.driver, item)
        ActionChains(self.driver).double_click(item).perform()
        time.sleep(2)
        logger.debug(f"[P4B] Familia seleccionada: {familia!r}")

    def cerrar_picklist(self) -> None:
        btn = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, "pickListForm:j_idt1545"))
        )
        self.driver.execute_script("arguments[0].click();", btn)
        try:
            WebDriverWait(self.driver, 8).until(
                EC.invisibility_of_element_located(
                    (By.XPATH, "//div[contains(@class,'ui-picklist')]")
                )
            )
        except TimeoutException:
            logger.warning("[P4B] Picklist no desapareció tras cerrar.")
        logger.debug("[P4B] Picklist cerrado.")

    def click_despacha(self, despacha_si: bool) -> None:
        """
        Hace click en el checkbox Despacha SOLO si el Excel dice 'SI'.
        Por defecto el ERP lo tiene en 'NO' — si es NO no hacer nada.
        """
        if not despacha_si:
            logger.debug("[P4B] Despacha = NO — no se toca el checkbox.")
            return

        try:
            checkbox = WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((By.ID, DESPACHA_CHECKBOX_ID))
            )
            scroll_a_elemento(self.driver, checkbox)
            self.driver.execute_script("arguments[0].click();", checkbox)
            time.sleep(1)
            logger.debug("[P4B] Despacha clickeado → SI.")
        except TimeoutException:
            logger.warning("[P4B] No se encontró el checkbox Despacha — continuando.")

    def click_guardar(self) -> None:
        try:
            btn = esperar_clickeable(self.driver, By.XPATH, BTN_GUARDAR_XPATH_P2, TIMEOUT)
        except TimeoutException:
            btn = esperar_clickeable(self.driver, By.XPATH, BTN_GUARDAR_XPATH2_P2, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        btn.click()
        logger.debug("[P4B] Guardar clickeado.")

    def click_confirmar_si(self) -> None:
        btn = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, "TblEstructuraProductoForm:yesBut"))
        )
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[P4B] Confirmación 'Sí' clickeada.")

    def obtener_resultado(self) -> tuple[bool, str]:
        locators = [
            (By.XPATH, MSG_EXITO_XPATH_P2),
            (By.XPATH, MSG_ERROR_XPATH_P2),
            (By.XPATH, MSG_ERROR_XPATH2_P2),
        ]
        idx, elemento = esperar_cualquiera(self.driver, locators, timeout=20)

        if idx == 0:
            return True, "Estructura guardada correctamente"

        if idx in (1, 2):
            try:
                msg = elemento.text.strip()
            except Exception:
                msg = "Error del ERP"
            return False, f"ERP reportó error: {msg}"

        try:
            campo = self.driver.find_element(By.ID, COD_ANTIGUO_INPUT_ID)
            if campo.get_attribute("value") in ("", None):
                return True, "Registro guardado (formulario reiniciado)"
        except Exception:
            pass

        return False, "Timeout: no se pudo confirmar el guardado"
