# ============================================================
#  core/formulario_paso3.py
#  Interacción con el tab "MATERIA PRIMA" en la página de
#  Estructura de Producto (misma URL que el Paso 2).
#
#  Flujo por fila:
#    1. Buscar Código Antiguo (Padre) + ENTER → esperar carga AJAX
#    2. Click en tab "MATERIA PRIMA"
#    3. Click en botón "+"  → se crea fila vacía en la tabla
#    4. Seleccionar Subarea  (dropdown)  — error si vacío/"NO ENCONTRADO"
#    5. Escribir código MP en autocomplete
#    6. Validar que la sugerencia seleccionada coincida EXACTAMENTE
#       con el código del Excel (parte posterior a "XXXXXXXXXX - ")
#    7. ENTER para confirmar la sugerencia
#    8. Escribir "0" en Porcentaje de desperdicio
#    9. Escribir valor Consumo en campo Coef
#   10. Guardar → Confirmar "Sí"
#   11. Verificar mensaje de éxito/error del ERP
# ============================================================

import logging
import time
import re

from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
from selenium.common.exceptions import TimeoutException, NoSuchElementException

from config.settings import TIMEOUT
from erp_selectors.erp_selectors_paso3 import (
    TAB_MATERIA_PRIMA_XPATH,
    BTN_AGREGAR_MP_ID,
    SUBAREA_LABEL_ID, SUBAREA_PANEL_XPATH, SUBAREA_OPCION_XPATH,
    AUTOCOMPLETE_MP_INPUT_ID, AUTOCOMPLETE_PANEL_XPATH, AUTOCOMPLETE_ITEMS_XPATH,
    DESPERDICIO_INPUT_ID, COEF_INPUT_ID,
    UNIDAD_MEDIDA_ID, LONGITUD_INPUT_ID,
    BTN_GUARDAR_ID, BTN_CONFIRMAR_ID,
    MSG_EXITO_XPATH, MSG_ERROR_XPATH, MSG_ERROR_XPATH2,
    COD_ANTIGUO_INPUT_ID,
)
from utils.helpers import (
    esperar_elemento, esperar_clickeable,
    esperar_cualquiera, scroll_a_elemento, limpiar_y_escribir,
    esperar_pagina_lista,
)

logger = logging.getLogger("erp_automation")

# ── Patrón para extraer el código de la sugerencia del ERP ──
# Formato ERP: "1000005256 - 1526"  →  captura "1526"
_PATRON_MP = re.compile(r"^\d+\s*-\s*(.+)$")


def _extraer_codigo_erp(texto_sugerencia: str) -> str:
    """
    Extrae la parte posterior al ' - ' en el texto del autocomplete.
    Ej: '1000005256 - 1526'  →  '1526'
    Ej: '1000005256 - ET600ABC'  →  'ET600ABC'
    Si no coincide el patrón, devuelve el texto original sin espacios.
    """
    m = _PATRON_MP.match(texto_sugerencia.strip())
    if m:
        return m.group(1).strip()
    return texto_sugerencia.strip()


class FormularioPaso3:

    def __init__(self, driver):
        self.driver = driver
        self.wait   = WebDriverWait(driver, TIMEOUT)

    # ── 1. Buscar Código Antiguo ─────────────────────────────
    def buscar_codigo_antiguo(self, codigo: str) -> None:
        campo = esperar_elemento(self.driver, By.ID, COD_ANTIGUO_INPUT_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        # Limpiar completamente antes de escribir — especialmente importante
        # cuando venimos del Paso 2 donde el campo tiene el último código buscado
        self.driver.execute_script("arguments[0].value = '';", campo)
        campo.clear()
        time.sleep(0.3)
        campo.send_keys(codigo)
        time.sleep(0.3)
        campo.send_keys(Keys.ENTER)
        logger.debug(f"[P3] Código Antiguo enviado: {codigo!r}")

        # Esperar que el AJAX finalice y los tabs de la página queden listos.
        # Se bloquea hasta que jQuery.active==0 Y el campo ancla sea clickeable.
        esperar_pagina_lista(self.driver, ancla_id=COD_ANTIGUO_INPUT_ID, timeout=TIMEOUT)

    # ── 2. Click en tab "MATERIA PRIMA" ─────────────────────
    def click_tab_materia_prima(self) -> None:
        # Activar tab por data-index="1" — más confiable que href o XPath
        # COMPONENTES = data-index="0", MATERIA PRIMA = data-index="1"
        try:
            tab = WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((
                    By.XPATH,
                    "//li[contains(@class,'ui-tabs-header') and @data-index='1']"
                ))
            )
            scroll_a_elemento(self.driver, tab)
            # Click en el <a> hijo — PrimeFaces activa el tab por el <a>
            enlace = tab.find_element(By.TAG_NAME, "a")
            self.driver.execute_script("arguments[0].click();", enlace)
            logger.debug("[P3] Tab MATERIA PRIMA (data-index=1) clickeado.")
        except TimeoutException:
            raise TimeoutException("No se encontró el tab MATERIA PRIMA (data-index=1).")

        # Confirmar que el tab quedó activo esperando el botón '+'
        try:
            WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.ID, BTN_AGREGAR_MP_ID))
            )
            logger.debug("[P3] Tab MATERIA PRIMA activo — botón '+' visible.")
        except TimeoutException:
            logger.warning("[P3] Botón '+' no visible — forzando con PrimeFaces API.")
            self.driver.execute_script(
                "PrimeFaces.widgets['tabEstructuraProductoIngWg'].select(1);"
            )
            time.sleep(2)
        time.sleep(1)

    # ── 2b. Verificar si MP ya existe en la tabla ───────────
    def mp_ya_existe(self, codigo_mp: str) -> bool:
        """
        Verifica si el código MP ya está asignado en la tabla de Materia Prima.
        Espera brevemente a que el contenido del tab cargue antes de verificar.
        """
        try:
            time.sleep(2)  # Dar tiempo al tab de cargar su contenido
            spans = self.driver.find_elements(
                By.XPATH,
                "//span[contains(@id,'idMateriaPrimaEp:') and "
                "contains(@id,':regStrCodAntiguo')]"
            )
            codigos_existentes = [s.text.strip() for s in spans if s.text.strip()]
            logger.debug(f"[P3] MPs existentes en tabla: {codigos_existentes}")
            if codigo_mp.strip() in codigos_existentes:
                logger.info(f"[P3] MP '{codigo_mp}' ya existe — omitiendo fila.")
                return True
            return False
        except Exception as exc:
            logger.warning(f"[P3] No se pudo verificar MP existente: {exc}")
            return False

    # ── 3. Click en botón "+" ────────────────────────────────
    def click_agregar_fila(self) -> None:
        btn = esperar_clickeable(self.driver, By.ID, BTN_AGREGAR_MP_ID, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[P3] Botón '+' clickeado — nueva fila creada.")
        time.sleep(2)

    # ── 4. Seleccionar Subarea ───────────────────────────────
    def seleccionar_subarea(self, subarea: str) -> None:
        """
        Abre el dropdown Subarea y selecciona el valor exacto.
        Lanza SubareaNoDefinidaError si subarea está vacía.
        """
        if not subarea or subarea.strip() == "":
            raise SubareaNoDefinidaError(
                "Subarea no definida en el Excel (vacía o 'NO ENCONTRADO'). "
                "Verificar columna R del archivo datos_piezas.xlsx."
            )

        # Abrir el dropdown haciendo click en el label
        label = esperar_clickeable(self.driver, By.ID, SUBAREA_LABEL_ID, TIMEOUT)
        scroll_a_elemento(self.driver, label)
        self.driver.execute_script("arguments[0].click();", label)
        time.sleep(1)

        # Esperar panel visible
        WebDriverWait(self.driver, TIMEOUT).until(
            EC.visibility_of_element_located((By.XPATH, SUBAREA_PANEL_XPATH))
        )

        # Buscar la opción exacta
        xpath_opcion = SUBAREA_OPCION_XPATH.format(subarea=subarea)
        try:
            opcion = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, xpath_opcion))
            )
        except TimeoutException:
            raise ValueError(
                f"Subarea '{subarea}' no encontrada en el dropdown del ERP. "
                f"Verificar que el valor coincida exactamente con las opciones disponibles."
            )

        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(1.5)
        logger.debug(f"[P3] Subarea seleccionada: {subarea!r}")

    # ── 5-6-7. Escribir MP y validar coincidencia exacta ────
    def escribir_y_validar_mp(self, codigo_mp: str) -> None:
        """
        Escribe el código MP en el autocomplete, espera las sugerencias
        y selecciona SOLO si la parte posterior al ' - ' coincide
        EXACTAMENTE con codigo_mp.

        RIESGO CRÍTICO: una coincidencia incorrecta asignaría
        una materia prima equivocada. La validación es estricta.
        """
        campo = esperar_elemento(
            self.driver, By.ID, AUTOCOMPLETE_MP_INPUT_ID, TIMEOUT
        )
        scroll_a_elemento(self.driver, campo)
        campo.clear()
        campo.send_keys(codigo_mp)
        logger.debug(f"[P3] Código MP escrito en autocomplete: {codigo_mp!r}")

        # Esperar que el panel de sugerencias aparezca
        try:
            WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, AUTOCOMPLETE_PANEL_XPATH))
            )
        except TimeoutException:
            raise MPNoEncontradoError(
                f"El autocomplete no mostró sugerencias para MP '{codigo_mp}'. "
                f"Verificar que el código existe en el ERP."
            )

        time.sleep(1)  # Dejar que todas las sugerencias carguen

        # Obtener todas las sugerencias visibles
        items = self.driver.find_elements(By.XPATH, AUTOCOMPLETE_ITEMS_XPATH)
        if not items:
            raise MPNoEncontradoError(
                f"No se encontraron ítems en el autocomplete para MP '{codigo_mp}'."
            )

        # Buscar coincidencia EXACTA
        item_seleccionado = None
        textos_vistos = []
        for item in items:
            # Leer texto desde .text Y desde data-item-label como fallback
            texto = item.text.strip()
            if not texto:
                texto = item.get_attribute("data-item-label") or ""
                texto = texto.strip()
            textos_vistos.append(texto)
            codigo_erp = _extraer_codigo_erp(texto)

            logger.debug(f"[P3] Sugerencia: '{texto}' → código extraído: '{codigo_erp}' | buscando: '{codigo_mp}'")

            # Comparación EXACTA — debe ser idéntico, no solo contenido
            if codigo_erp == codigo_mp:
                item_seleccionado = item
                logger.debug(f"[P3] ✔ Coincidencia exacta: '{texto}'")
                break

        if item_seleccionado is None:
            raise MPCoincidenciaExactaError(
                f"MP '{codigo_mp}' — No se encontró coincidencia EXACTA en las sugerencias.\n"
                f"  Sugerencias recibidas: {textos_vistos}\n"
                f"  Se requiere que la parte posterior al ' - ' sea exactamente '{codigo_mp}'.\n"
                f"  NO se seleccionó ningún ítem para evitar asignar MP incorrecta."
            )

        # Click para seleccionar el ítem validado
        self.driver.execute_script("arguments[0].click();", item_seleccionado)
        time.sleep(2)
        logger.debug(f"[P3] MP seleccionada: {item_seleccionado.text.strip()!r}")

    # ── 8-9. Leer unidad de medida y escribir consumo ────────
    def leer_unidad_medida_erp(self) -> str:
        """
        Lee la celda Unidad medida de la fila 0 después de seleccionar la MP.
        Usa el ID exacto del span: umeStrId
        Devuelve cadena vacía si no puede leerla.
        """
        try:
            elemento = WebDriverWait(self.driver, 8).until(
                EC.visibility_of_element_located((By.ID, UNIDAD_MEDIDA_ID))
            )
            return elemento.text.strip()
        except TimeoutException:
            logger.warning(
                "[P3] No se pudo leer Unidad de medida del ERP — "
                "se omite la validación de unidad para esta fila."
            )
            return ""

    def escribir_consumo_segun_unidad(self, consumo: str, unidad_excel: str) -> None:
        """
        Recibe la unidad del Excel (columna H Cortes) y decide:
          - "M"  → escribe consumo en Longitudes (sin desperdicio ni coef)
          - otro → escribe 0 en Desperdicio y consumo en Coef
        """
        if unidad_excel.strip().upper() == "M":
            logger.debug("[P3] Unidad M → escribiendo en Longitudes.")
            self._escribir_longitud(consumo)
        else:
            logger.debug(f"[P3] Unidad '{unidad_excel}' → Desperdicio=0 y Coef.")
            self._escribir_desperdicio_cero()
            self._escribir_coef(consumo)

    def _escribir_longitud(self, consumo: str) -> None:
        """Escribe el consumo en el campo Longitudes (unidad M)."""
        from selenium.common.exceptions import StaleElementReferenceException
        for intento in range(3):
            try:
                campo = esperar_clickeable(self.driver, By.ID, LONGITUD_INPUT_ID, TIMEOUT)
                scroll_a_elemento(self.driver, campo)
                self.driver.execute_script("arguments[0].click();", campo)
                time.sleep(0.3)
                campo.clear()
                campo.send_keys(consumo)
                campo.send_keys(Keys.TAB)
                time.sleep(1)
                logger.debug(f"[P3] Longitud = {consumo!r} ingresado.")
                return
            except StaleElementReferenceException:
                logger.warning(f"[P3] StaleElement en Longitud, reintento {intento+1}/3")
                time.sleep(1.5)
        raise RuntimeError("No se pudo escribir en Longitudes tras 3 intentos (StaleElement).")

    def _escribir_desperdicio_cero(self) -> None:
        """Escribe 0 en Porcentaje de desperdicio (solo cuando unidad ≠ M)."""
        campo = esperar_clickeable(self.driver, By.ID, DESPERDICIO_INPUT_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        self.driver.execute_script("arguments[0].click();", campo)
        time.sleep(0.3)
        campo.clear()
        campo.send_keys("0")
        campo.send_keys(Keys.TAB)
        time.sleep(1)
        logger.debug("[P3] Desperdicio = 0 ingresado.")

    def _escribir_coef(self, consumo: str) -> None:
        """Escribe el consumo en el campo Coef (solo cuando unidad ≠ M)."""
        campo = esperar_clickeable(self.driver, By.ID, COEF_INPUT_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        self.driver.execute_script("arguments[0].click();", campo)
        time.sleep(0.3)
        campo.clear()
        campo.send_keys(consumo)
        campo.send_keys(Keys.TAB)
        time.sleep(1)
        logger.debug(f"[P3] Coef = {consumo!r} ingresado.")

    # ── 10. Guardar ──────────────────────────────────────────
    def click_guardar(self) -> None:
        btn = esperar_clickeable(self.driver, By.ID, BTN_GUARDAR_ID, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[P3] Guardar clickeado.")

    # ── 11. Confirmar "Sí" ───────────────────────────────────
    def click_confirmar_si(self) -> None:
        btn = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, BTN_CONFIRMAR_ID))
        )
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[P3] Confirmación 'Sí' clickeada.")

    # ── 12. Obtener resultado del ERP ────────────────────────
    def obtener_resultado(self) -> tuple[bool, str]:
        locators = [
            (By.XPATH, MSG_EXITO_XPATH),
            (By.XPATH, MSG_ERROR_XPATH),
            (By.XPATH, MSG_ERROR_XPATH2),
        ]
        idx, elemento = esperar_cualquiera(self.driver, locators, timeout=20)

        if idx == 0:
            return True, "Materia Prima guardada correctamente"

        if idx in (1, 2):
            try:
                msg = elemento.text.strip()
            except Exception:
                msg = "Error del ERP (sin texto)"
            return False, f"ERP reportó error: {msg}"

        # Fallback: si el campo quedó vacío = ERP reinició el formulario (éxito)
        try:
            campo = self.driver.find_element(By.ID, COD_ANTIGUO_INPUT_ID)
            if campo.get_attribute("value") in ("", None):
                return True, "Registro guardado (formulario reiniciado)"
        except Exception:
            pass

        return False, "Timeout: no se pudo confirmar el guardado"


# ── Excepciones específicas del Paso 3 ──────────────────────

class SubareaNoDefinidaError(Exception):
    """Subarea vacía o marcada como 'NO ENCONTRADO' en el Excel."""


class MPNoEncontradoError(Exception):
    """El autocomplete del ERP no devolvió sugerencias para el código MP."""


class MPCoincidenciaExactaError(Exception):
    """Ninguna sugerencia del autocomplete coincide EXACTAMENTE con el código MP del Excel."""


class UnidadMedidaNoCoincideError(Exception):
    """La unidad de medida del ERP no coincide con la columna Cortes del Excel."""
