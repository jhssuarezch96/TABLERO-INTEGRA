# ============================================================
#  core/formulario_corrector.py
#  Corrige Sección y Unidad de Medida en MPs ya existentes.
#
#  Se apoya en la misma arquitectura del Paso 3:
#    - Misma URL (URL_PASO2)
#    - Mismos helpers (esperar_elemento, scroll_a_elemento, etc.)
#    - Mismo tab MATERIA PRIMA (data-index=1)
#    - Mismo COD_ANTIGUO_INPUT_ID para buscar el Padre
#    - Mismo BTN_GUARDAR_ID / BTN_CONFIRMAR_ID para guardar
#
#  Flujo CORRECCIÓN SECCIÓN (por fila):
#    buscar_codigo_antiguo(padre)
#    → click_tab_materia_prima()
#    → encontrar_fila_mp(mp)          → obtiene índice N de la fila
#    → click_editar_fila(N)           → activa modo edición en esa fila
#    → cambiar_seccion_fila(N, valor) → selecciona el dropdown de Sección
#    → click_guardar() → click_confirmar_si()
#    → obtener_resultado()
#
#  Flujo CORRECCIÓN UNIDAD DE MEDIDA (por MP):
#    _abrir_variables_materiales()
#    → buscar_mp_variables(mp)        → navega páginas hasta exacto
#    → click_editar()
#    → cambiar_unidad(valor)          → dropdown umeStrId_label
#    → click_guardar_variables()
# ============================================================

import logging
import time
import re

from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.common.action_chains import ActionChains
from selenium.common.exceptions import (
    TimeoutException, NoSuchElementException, StaleElementReferenceException
)


TIMEOUT = 10

logger = logging.getLogger("erp_automation")

# ── Selectores inline ─────────────────────────────────────────
COD_ANTIGUO_INPUT_ID = "TblEstructuraProductoForm:BuscadorEstructuraProductoForm:strCodAntiguo"
BTN_GUARDAR_ID       = "TblEstructuraProductoForm:tabEstructuraProducto:j_idt_guardar"
BTN_CONFIRMAR_ID     = "TblEstructuraProductoForm:j_idt_confirmar_si"
MSG_EXITO_XPATH      = "//*[contains(@class,'ui-messages-info') or contains(@class,'ui-growl-message-info')]"
MSG_ERROR_XPATH      = "//*[contains(@class,'ui-messages-error')]"
MSG_ERROR_XPATH2     = "//*[contains(@class,'ui-growl-message-error')]"

def esperar_elemento(driver, by, selector, timeout=TIMEOUT):
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    return WebDriverWait(driver, timeout).until(EC.presence_of_element_located((by, selector)))

def esperar_clickeable(driver, by, selector, timeout=TIMEOUT):
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC
    return WebDriverWait(driver, timeout).until(EC.element_to_be_clickable((by, selector)))

def scroll_a_elemento(driver, elemento):
    try: driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elemento)
    except Exception: pass

def esperar_cualquiera(driver, locators, timeout=20):
    import time
    deadline = time.time() + timeout
    while time.time() < deadline:
        for idx, (by, sel) in enumerate(locators):
            try:
                el = driver.find_element(by, sel)
                if el.is_displayed(): return idx, el
            except Exception: pass
        time.sleep(0.5)
    return -1, None

def esperar_pagina_lista(driver, ancla_id=None, timeout=TIMEOUT):
    import time
    try:
        from selenium.webdriver.support.ui import WebDriverWait
        WebDriverWait(driver, timeout).until(lambda d: d.execute_script("return jQuery.active==0")==True)
    except Exception: time.sleep(2)



# ══════════════════════════════════════════════════════════════
#  SELECTORES ESPECÍFICOS DEL CORRECTOR
#  Nota: el índice {N} en los IDs corresponde a la posición
#  de la fila MP en la tabla (0-based), obtenido dinámicamente.
# ══════════════════════════════════════════════════════════════

# Tab Materia Prima — igual que Paso 3
_TAB_MP_XPATH = "//li[contains(@class,'ui-tabs-header') and @data-index='1']"

# Spans con código antiguo de cada MP en la tabla (tab Materia Prima)
# Formato ID: ...idMateriaPrimaEp:N:regStrCodAntiguo
_MP_COD_SPANS_XPATH = (
    "//span[contains(@id,'idMateriaPrimaEp:') "
    "and contains(@id,':regStrCodAntiguo')]"
)

# ── Dropdown Sección — SIEMPRE en modo edición (no hay botón Editar) ─────
#
# IMPORTANTE: el segmento j_idt298 (o j_idt218) es generado por PrimeFaces
# y puede cambiar entre sesiones/reinicios del servidor.
# Por eso NO usamos el ID completo sino un XPath que localiza el label
# dentro de la fila N de la tabla idMateriaPrimaEp.
#
# Patrón XPath:
#   Busca el <label> con class ui-selectonemenu-label que esté dentro
#   de la fila cuyo span de código antiguo contiene idMateriaPrimaEp:{N}
#
# Selector label (para abrir el dropdown):
_SECCION_LABEL_XPATH = (
    "//label[contains(@id,'idMateriaPrimaEp:{N}:') "
    "and contains(@id,'_label') "
    "and contains(@class,'ui-selectonemenu-label')]"
)
# Selector panel (para esperar las opciones):
_SECCION_PANEL_XPATH = (
    "//div[contains(@id,'idMateriaPrimaEp:{N}:') "
    "and contains(@id,'_panel') "
    "and contains(@class,'ui-selectonemenu-panel')]"
)

# ── Variables de Materiales ────────────────────────────────
# Campo búsqueda por código antiguo
_VAR_BUSQUEDA_ID = (
    "TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:"
    "rccStrCodAntiguo"
)
# Tabla de resultados
_VAR_TABLA_TBODY_ID = (
    "TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:"
    "listaRegistroCentroCostos_data"
)
# Dropdown Unidad de medida en edición
_VAR_UNIDAD_LABEL_ID = (
    "TblRegistroCentroCostoForm:tabRegistro:umeStrId_label"
)
_VAR_UNIDAD_PANEL_ID = (
    "TblRegistroCentroCostoForm:tabRegistro:umeStrId_panel"
)

# IDs de menú para navegar a Variables de Materiales
# Ajusta si en tu instancia de Integra los IDs difieren
_MENU_INGENIERIA      = "menu-form:j_idt117_5"
_MENU_MATERIALES      = "menu-form:j_idt117_5_2"
_MENU_VARIABLES_MAT   = "menu-form:j_idt117_5_2_2"


# ══════════════════════════════════════════════════════════════
#  FORMULARIO CORRECTOR
# ══════════════════════════════════════════════════════════════

class FormularioCorrector:
    """
    Gestiona las correcciones de Sección y Unidad de Medida
    sobre MPs ya existentes en Integra.
    """

    def __init__(self, driver):
        self.driver = driver
        self.wait   = WebDriverWait(driver, TIMEOUT)

    # ──────────────────────────────────────────────────────────
    #  SECCIÓN 1 — CORRECCIÓN DE SECCIÓN (Proceso)
    # ──────────────────────────────────────────────────────────

    def buscar_padre(self, padre: str) -> None:
        """
        Busca el Padre por Código Antiguo y espera que el AJAX finalice.
        Idéntico a FormularioPaso3.buscar_codigo_antiguo().
        """
        campo = esperar_elemento(self.driver, By.ID, COD_ANTIGUO_INPUT_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        self.driver.execute_script("arguments[0].value = '';", campo)
        campo.clear()
        time.sleep(0.3)
        campo.send_keys(padre)
        time.sleep(0.3)
        campo.send_keys(Keys.ENTER)
        logger.debug(f"[Corrector] Padre buscado: {padre!r}")
        esperar_pagina_lista(self.driver, ancla_id=COD_ANTIGUO_INPUT_ID, timeout=TIMEOUT)

    def activar_tab_materia_prima(self) -> None:
        """
        Activa el tab MATERIA PRIMA (data-index=1).
        Idéntico a FormularioPaso3.click_tab_materia_prima().
        """
        try:
            tab = WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((By.XPATH, _TAB_MP_XPATH))
            )
            scroll_a_elemento(self.driver, tab)
            enlace = tab.find_element(By.TAG_NAME, "a")
            self.driver.execute_script("arguments[0].click();", enlace)
            logger.debug("[Corrector] Tab MATERIA PRIMA activado.")
        except TimeoutException:
            # Fallback vía PrimeFaces API
            self.driver.execute_script(
                "PrimeFaces.widgets['tabEstructuraProductoIngWg'].select(1);"
            )
            logger.warning("[Corrector] Tab activado por PrimeFaces API (fallback).")
        time.sleep(1.5)

    def encontrar_indice_fila_mp(self, codigo_mp: str) -> int:
        """
        Recorre los spans de código antiguo en la tabla de Materia Prima
        y retorna el índice 0-based de la fila que contiene codigo_mp.

        Lanza MPNoEncontradaError si no existe.
        """
        time.sleep(1.5)  # Dar tiempo al tab de cargar
        spans = self.driver.find_elements(By.XPATH, _MP_COD_SPANS_XPATH)
        codigos = [s.text.strip() for s in spans]
        logger.debug(f"[Corrector] MPs en tabla: {codigos}")

        for idx, codigo in enumerate(codigos):
            if codigo.strip().upper() == codigo_mp.strip().upper():
                logger.debug(f"[Corrector] MP '{codigo_mp}' encontrada en fila {idx}.")
                return idx

        raise MPNoEncontradaError(
            f"MP '{codigo_mp}' no encontrada en la tabla de Materia Prima "
            f"del Padre buscado. Códigos en tabla: {codigos}"
        )

    # click_editar_fila eliminado:
    # Las filas de Materia Prima siempre están en modo edición.
    # No existe botón "Editar" — el dropdown de Sección es directamente
    # interactivo. Se accede directo con cambiar_seccion().

    def cambiar_seccion(self, indice_fila: int, seccion_correcta: str) -> None:
        """
        Abre el dropdown de Sección de la fila N y selecciona el valor correcto.

        Las filas SIEMPRE están en modo edición — no hay botón Editar.
        El dropdown es accesible directamente.

        El segmento j_idt298 del ID es generado por PrimeFaces y puede
        cambiar entre sesiones. Por eso se localiza por XPath estructural:
          - Busca el <label> con ui-selectonemenu-label dentro del contexto
            de idMateriaPrimaEp:{N}
        """
        label_xpath = _SECCION_LABEL_XPATH.format(N=indice_fila)
        panel_xpath = _SECCION_PANEL_XPATH.format(N=indice_fila)

        # Abrir dropdown — click en el label visible
        label = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.XPATH, label_xpath))
        )
        scroll_a_elemento(self.driver, label)
        self.driver.execute_script("arguments[0].click();", label)
        logger.debug(
            f"[Corrector] Dropdown Sección fila {indice_fila} abierto. "
            f"Valor actual: {label.text.strip()!r}"
        )
        time.sleep(0.8)

        # Esperar panel de opciones
        try:
            panel = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.XPATH, panel_xpath))
            )
        except TimeoutException:
            # Fallback — cualquier panel PrimeFaces visible
            panel = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((
                    By.CSS_SELECTOR,
                    ".ui-selectonemenu-panel:not([style*='display: none'])"
                ))
            )
            logger.warning("[Corrector] Panel de Sección localizado por fallback CSS.")

        # Buscar y seleccionar la opción exacta
        opciones = panel.find_elements(By.CSS_SELECTOR, "li.ui-selectonemenu-item")
        textos_disponibles = []

        for opcion in opciones:
            texto = opcion.text.strip()
            textos_disponibles.append(texto)
            if texto.upper() == seccion_correcta.upper():
                self.driver.execute_script("arguments[0].click();", opcion)
                logger.debug(f"[Corrector] Sección seleccionada: '{texto}'.")
                time.sleep(0.5)
                return

        raise SeccionNoEncontradaError(
            f"Sección '{seccion_correcta}' no encontrada en el dropdown.\n"
            f"  Opciones disponibles: {textos_disponibles[:15]}"
        )

    # ──────────────────────────────────────────────────────────
    #  SECCIÓN 2 — CORRECCIÓN DE UNIDAD DE MEDIDA
    #  (Módulo Variables de Materiales — ruta distinta al BOM)
    # ──────────────────────────────────────────────────────────

    def abrir_variables_materiales(self) -> None:
        """
        Navega al módulo Variables de Materiales via menú de Integra.
        Ruta: Ingeniería → Materiales → Variables de materiales
        """
        for menu_id in [_MENU_INGENIERIA, _MENU_MATERIALES, _MENU_VARIABLES_MAT]:
            try:
                item = WebDriverWait(self.driver, TIMEOUT).until(
                    EC.presence_of_element_located((By.ID, menu_id))
                )
                self.driver.execute_script("arguments[0].click();", item)
                time.sleep(0.8)
            except TimeoutException:
                # Fallback: clic en el enlace hijo
                self.driver.execute_script(
                    f"var el=document.getElementById('{menu_id}');"
                    f"if(el){{var a=el.querySelector('a');if(a)a.click();}}"
                )
                time.sleep(0.8)
        time.sleep(1.5)
        logger.debug("[Corrector] Módulo Variables de Materiales abierto.")

    def buscar_mp_en_variables(self, codigo_mp: str) -> bool:
        """
        Busca la MP por código antiguo en Variables de Materiales.
        Navega las páginas de resultados hasta encontrar coincidencia EXACTA.
        Retorna True si la encontró y la seleccionó, False si no existe.
        """
        # Escribir en campo de búsqueda
        campo = esperar_elemento(self.driver, By.ID, _VAR_BUSQUEDA_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        campo.clear()
        time.sleep(0.2)
        campo.send_keys(codigo_mp)
        # onblur dispara la búsqueda — también funciona con ENTER
        campo.send_keys(Keys.RETURN)
        time.sleep(TIMEOUT)  # Esperar resultados

        max_paginas = 20
        for pagina in range(max_paginas):
            if self._seleccionar_fila_exacta_variables(codigo_mp):
                return True
            if not self._ir_pagina_siguiente():
                break

        logger.warning(f"[Corrector] MP '{codigo_mp}' no encontrada en Variables de Materiales.")
        return False

    def _seleccionar_fila_exacta_variables(self, codigo_mp: str) -> bool:
        """
        Busca en la tabla visible de Variables de Materiales la fila cuyo
        'Código antiguo' coincida EXACTAMENTE con codigo_mp y la selecciona.
        """
        try:
            tbody = WebDriverWait(self.driver, 5).until(
                EC.presence_of_element_located((By.ID, _VAR_TABLA_TBODY_ID))
            )
            filas = tbody.find_elements(By.TAG_NAME, "tr")
            for fila in filas:
                # Buscar el span con class preformatted que contiene el código antiguo
                # (columna 'Código antiguo' — 5ª columna en la tabla)
                spans = fila.find_elements(By.CLASS_NAME, "preformatted")
                for span in spans:
                    if span.text.strip().upper() == codigo_mp.strip().upper():
                        self.driver.execute_script("arguments[0].click();", fila)
                        logger.debug(f"[Corrector] Fila de MP '{codigo_mp}' seleccionada.")
                        time.sleep(1)
                        return True
        except (TimeoutException, StaleElementReferenceException):
            pass
        return False

    def _ir_pagina_siguiente(self) -> bool:
        """Navega a la siguiente página del paginador. Retorna False si no hay más."""
        try:
            btn = self.driver.find_element(
                By.CSS_SELECTOR,
                "a.ui-paginator-next:not(.ui-state-disabled), "
                "span.ui-paginator-next:not(.ui-state-disabled)"
            )
            clases = btn.get_attribute("class") or ""
            if "ui-state-disabled" in clases:
                return False
            self.driver.execute_script("arguments[0].click();", btn)
            time.sleep(1.5)
            return True
        except NoSuchElementException:
            return False

    def click_editar_variables(self) -> None:
        """Hace clic en el botón Editar del registro abierto en Variables de Materiales."""
        selectores = [
            (By.XPATH, "//button[.//span[contains(text(),'Editar')]]"),
            (By.XPATH, "//span[@class='ui-button-text ui-c'][text()='Editar']/.."),
        ]
        for by, sel in selectores:
            try:
                btn = WebDriverWait(self.driver, 5).until(
                    EC.element_to_be_clickable((by, sel))
                )
                self.driver.execute_script("arguments[0].click();", btn)
                logger.debug("[Corrector] Botón Editar (Variables) clickeado.")
                time.sleep(1)
                return
            except TimeoutException:
                continue
        raise RuntimeError("No se encontró el botón Editar en Variables de Materiales.")

    def cambiar_unidad_medida(self, unidad_correcta: str) -> None:
        """
        Cambia el dropdown de Unidad de Medida al valor correcto.
        Campo: TblRegistroCentroCostoForm:tabRegistro:umeStrId_label
        """
        label = esperar_clickeable(self.driver, By.ID, _VAR_UNIDAD_LABEL_ID, TIMEOUT)
        scroll_a_elemento(self.driver, label)
        self.driver.execute_script("arguments[0].click();", label)
        logger.debug("[Corrector] Dropdown Unidad de medida abierto.")
        time.sleep(0.8)

        # Esperar panel
        try:
            panel = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.ID, _VAR_UNIDAD_PANEL_ID))
            )
        except TimeoutException:
            panel = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((
                    By.CSS_SELECTOR,
                    ".ui-selectonemenu-panel:not([style*='display: none'])"
                ))
            )

        opciones = panel.find_elements(By.CSS_SELECTOR, "li.ui-selectonemenu-item")
        textos_disponibles = []

        for opcion in opciones:
            texto = opcion.text.strip()
            textos_disponibles.append(texto)
            if texto.upper() == unidad_correcta.upper():
                self.driver.execute_script("arguments[0].click();", opcion)
                logger.debug(f"[Corrector] Unidad seleccionada: '{texto}'.")
                time.sleep(0.5)
                return

        raise UnidadNoEncontradaError(
            f"Unidad '{unidad_correcta}' no encontrada en el dropdown.\n"
            f"  Opciones disponibles: {textos_disponibles[:15]}"
        )

    def click_guardar_variables(self) -> None:
        """Guardar en el módulo Variables de Materiales."""
        selectores = [
            (By.XPATH, "//button[.//span[contains(text(),'Guardar')]]"),
            (By.XPATH, "//span[@class='ui-button-text ui-c'][contains(text(),'Guardar')]/.."),
            (By.XPATH, "//input[@value='Guardar']"),
        ]
        for by, sel in selectores:
            try:
                btn = WebDriverWait(self.driver, 5).until(
                    EC.element_to_be_clickable((by, sel))
                )
                self.driver.execute_script("arguments[0].click();", btn)
                logger.debug("[Corrector] Guardar (Variables) clickeado.")
                time.sleep(1.5)
                return
            except TimeoutException:
                continue
        raise RuntimeError("No se encontró el botón Guardar en Variables de Materiales.")

    # ──────────────────────────────────────────────────────────
    #  GUARDADO Y RESULTADO — BOM (Sección)
    # ──────────────────────────────────────────────────────────

    def click_guardar_bom(self) -> None:
        """Guardar en la pantalla de Estructura de Producto (BOM)."""
        btn = esperar_clickeable(self.driver, By.ID, BTN_GUARDAR_ID, TIMEOUT)
        scroll_a_elemento(self.driver, btn)
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[Corrector] Guardar BOM clickeado.")

    def click_confirmar_si(self) -> None:
        btn = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, BTN_CONFIRMAR_ID))
        )
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[Corrector] Confirmación 'Sí' clickeada.")

    def obtener_resultado_bom(self) -> tuple[bool, str]:
        """Mismo patrón que FormularioPaso3.obtener_resultado()."""
        locators = [
            (By.XPATH, MSG_EXITO_XPATH),
            (By.XPATH, MSG_ERROR_XPATH),
            (By.XPATH, MSG_ERROR_XPATH2),
        ]
        idx, elemento = esperar_cualquiera(self.driver, locators, timeout=20)

        if idx == 0:
            return True, "Sección guardada correctamente"
        if idx in (1, 2):
            try:
                msg = elemento.text.strip()
            except Exception:
                msg = "Error del ERP (sin texto)"
            return False, f"ERP rechazó el cambio: {msg}"

        return False, "Timeout: no se pudo confirmar el guardado"


# ══════════════════════════════════════════════════════════════
#  EXCEPCIONES ESPECÍFICAS DEL CORRECTOR
# ══════════════════════════════════════════════════════════════

class MPNoEncontradaError(Exception):
    """La MP no está en la tabla de Materia Prima del Padre indicado."""

class SeccionNoEncontradaError(Exception):
    """El valor de Sección no existe en el dropdown del ERP."""

class UnidadNoEncontradaError(Exception):
    """El valor de Unidad de Medida no existe en el dropdown del ERP."""
