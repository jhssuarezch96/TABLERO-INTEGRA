# ============================================================
#  core/formulario_paso5.py
#  Interaccion con estructuraproducto.xhtml para el Paso 5.
#
#  Por cada subproducto:
#    1. Buscar Codigo Antiguo + ENTER
#    2. Tab COMPONENTES → por cada pieza:
#       a. Click "+"
#       b. Subarea = Soldadura (siempre)
#       c. Escribir codigo en autocomplete → TAB
#       d. Escribir Coef
#    3. Tab MATERIA PRIMA → por cada MP:
#       a. Click "+"
#       b. Seleccionar Subarea segun Proceso
#       c. Escribir codigo MP → validar coincidencia exacta
#       d. TAB (desperdicio = 0 por defecto)
#       e. Escribir Consumo en Coef o Longitudes segun unidad
#    4. Guardar → Confirmar → Verificar
# ============================================================

import logging
import re
import time

from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

from config.settings import TIMEOUT
from erp_selectors.erp_selectors_paso3 import (
    BTN_AGREGAR_MP_ID,
    SUBAREA_LABEL_ID       as MP_SUBAREA_LABEL_ID,
    SUBAREA_PANEL_XPATH    as MP_SUBAREA_PANEL_XPATH,
    SUBAREA_OPCION_XPATH   as MP_SUBAREA_OPCION_XPATH,
    AUTOCOMPLETE_MP_INPUT_ID,
    AUTOCOMPLETE_PANEL_XPATH,
    AUTOCOMPLETE_ITEMS_XPATH,
    DESPERDICIO_INPUT_ID,
    COEF_INPUT_ID          as MP_COEF_INPUT_ID,
    UNIDAD_MEDIDA_ID,
    LONGITUD_INPUT_ID,
    BTN_GUARDAR_ID,
    BTN_CONFIRMAR_ID,
    MSG_EXITO_XPATH,
    MSG_ERROR_XPATH,
    MSG_ERROR_XPATH2,
    COD_ANTIGUO_INPUT_ID,
)
from utils.helpers import (
    esperar_elemento, esperar_clickeable,
    esperar_cualquiera, scroll_a_elemento,
    esperar_pagina_lista,
)
from core.excel_reader_paso5 import PROCESO_SUBAREA_MAP

logger = logging.getLogger("erp_automation")

# ── Selectores COMPONENTES ────────────────────────────────────
BTN_AGREGAR_COMP_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:btn_agregar"
)
COMP_SUBAREA_LABEL_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:0:j_idt217_label"
)
COMP_SUBAREA_PANEL_XPATH = (
    "//div[contains(@id,'idComponentesEp:0:j_idt217_panel')]"
)
COMP_SUBAREA_OPCION_XPATH = (
    "//div[contains(@id,'idComponentesEp:0:j_idt217_panel')]"
    "//li[normalize-space(.)='{subarea}']"
)
COMP_CODIGO_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:0:codigoPt_input"
)
COMP_COEF_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:0:j_idt233_input"
)

_PATRON_MP = re.compile(r"^\d+\s*-\s*(.+)$")


def _extraer_codigo_erp(texto: str) -> str:
    m = _PATRON_MP.match(texto.strip())
    return m.group(1).strip() if m else texto.strip()


class FormularioPaso5:

    def __init__(self, driver):
        self.driver = driver
        self.wait   = WebDriverWait(driver, TIMEOUT)

    # ── Buscar Codigo Antiguo ────────────────────────────────
    def buscar_codigo_antiguo(self, codigo: str) -> None:
        campo = esperar_elemento(self.driver, By.ID, COD_ANTIGUO_INPUT_ID, TIMEOUT)
        scroll_a_elemento(self.driver, campo)
        self.driver.execute_script("arguments[0].value = '';", campo)
        campo.clear()
        time.sleep(0.3)
        campo.send_keys(codigo)
        time.sleep(0.3)
        campo.send_keys(Keys.ENTER)
        logger.debug(f"[P5] Codigo Antiguo: {codigo!r}")
        WebDriverWait(self.driver, TIMEOUT).until(
            lambda d: d.execute_script(
                "return (typeof jQuery === 'undefined') || (jQuery.active === 0)"
            )
        )

        # Forzar tab COMPONENTES al inicio — el ERP recuerda el tab anterior
        try:
            enlace = WebDriverWait(self.driver, 5).until(
                EC.element_to_be_clickable((
                    By.XPATH,
                    "//a[@href='#TblEstructuraProductoForm:tabEstructuraProducto"
                    ":tabEstructuraProductoIng:idTabIngComponentes']"
                ))
            )
            self.driver.execute_script("arguments[0].click();", enlace)
            time.sleep(1)
        except Exception:
            pass

        time.sleep(4)

    # ════════════════════════════════════════════════════════
    #  TAB COMPONENTES
    # ════════════════════════════════════════════════════════

    def click_tab_componentes(self) -> None:
        enlace = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((
                By.XPATH,
                "//a[@href='#TblEstructuraProductoForm:tabEstructuraProducto"
                ":tabEstructuraProductoIng:idTabIngComponentes']"
            ))
        )
        self.driver.execute_script("arguments[0].click();", enlace)
        time.sleep(2)
        # Verificar que el tab quedó activo — el botón "+" debe ser clickeable
        try:
            WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((By.ID, BTN_AGREGAR_COMP_ID))
            )
        except Exception:
            logger.warning("[P5] Tab COMPONENTES no activado — reintentando.")
            self.driver.execute_script(
                "PrimeFaces.widgets['tabEstructuraProductoIngWg'].select(0);"
            )
            time.sleep(2)
            
        time.sleep(1)
        logger.debug("[P5] Tab COMPONENTES activo.")

    def agregar_componente(self, codigo_antiguo: str, coef: str, subarea: str = "SOLDADURA") -> None:
        # Contar filas ANTES del click para saber el índice de la nueva
        idx_antes = len(self.driver.find_elements(
            By.XPATH,
            "//input[contains(@id,'idComponentesEp:') and "
            "contains(@id,':codigoPt_input')]"
        ))

        # Click "+"
        btn = esperar_clickeable(self.driver, By.ID, BTN_AGREGAR_COMP_ID, TIMEOUT)
        self.driver.execute_script("arguments[0].click();", btn)

        # Esperar que aparezca la nueva fila
        nuevo_id = (
            "TblEstructuraProductoForm:tabEstructuraProducto"
            f":tabEstructuraProductoIng:idComponentesEp:{idx_antes}:codigoPt_input"
        )
        WebDriverWait(self.driver, TIMEOUT).until(
            EC.presence_of_element_located((By.ID, nuevo_id))
        )
        time.sleep(1)
        idx = idx_antes
        logger.info(f"[P5] Nueva fila componente — índice: {idx}")
        
        base = (
            "TblEstructuraProductoForm:tabEstructuraProducto"
            f":tabEstructuraProductoIng:idComponentesEp:{idx}:"
        )

        # Subarea — XPath dinámico (j_idt varía por sesión)
        # Busca el SEGUNDO label selectonemenu en la fila (1=Área, 2=Subarea)
        labels_comp = WebDriverWait(self.driver, TIMEOUT).until(
            lambda d: d.find_elements(
                By.XPATH,
                f"//label[contains(@id,'idComponentesEp:{idx}:') "
                f"and contains(@class,'ui-selectonemenu-label')]"
            )
        )
        label = labels_comp[1] if len(labels_comp) >= 2 else labels_comp[0]
        label_id = label.get_attribute("id")
        scroll_a_elemento(self.driver, label)
        self.driver.execute_script("arguments[0].click();", label)
        time.sleep(1)
        # Panel: sustituir _label por _panel en el ID real de esta sesión
        panel_id = label_id.replace("_label", "_panel")
        panel = WebDriverWait(self.driver, TIMEOUT).until(
            EC.visibility_of_element_located((By.ID, panel_id))
        )
        opcion_xpath = f".//li[normalize-space(.)='{subarea}']"
        opcion = panel.find_element(By.XPATH, opcion_xpath)
        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(1)

        # Escribir codigo y seleccionar coincidencia EXACTA
        codigo_id = base + "codigoPt_input"
        campo = esperar_elemento(self.driver, By.ID, codigo_id, TIMEOUT)
        campo.clear()
        campo.send_keys(codigo_antiguo)
        time.sleep(2)

        try:
            WebDriverWait(self.driver, 8).until(
                EC.visibility_of_element_located((
                    By.XPATH,
                    "//ul[contains(@id,'codigoPt_panel') or "
                    "contains(@class,'ui-autocomplete-items')]"
                ))
            )
            time.sleep(1)
            items = self.driver.find_elements(
                By.XPATH,
                "//ul[contains(@id,'codigoPt_panel') or "
                "contains(@class,'ui-autocomplete-items')]"
                "//li[contains(@class,'ui-autocomplete-item')]"
            )
            item_sel = None
            textos_vistos = []
            for item in items:
                texto = item.text.strip() or item.get_attribute("data-item-label") or ""
                textos_vistos.append(texto)
                parte = texto.split(" - ")[-1].strip() if " - " in texto else texto.strip()
                if parte == codigo_antiguo.strip():
                    item_sel = item
                    logger.debug(f"[P5] Componente exacto: '{texto}'")
                    break

            if item_sel:
                self.driver.execute_script("arguments[0].click();", item_sel)
                time.sleep(1)
            else:
                logger.warning(
                    f"[P5] Sin coincidencia exacta '{codigo_antiguo}'. "
                    f"Sugerencias: {textos_vistos}"
                )
                campo.send_keys(Keys.ESCAPE)
                time.sleep(0.5)
                # Eliminar fila vacia antes de lanzar error
                self._eliminar_ultima_fila_comp(idx)
                raise ComponenteCoincidenciaExactaError(
                    f"Componente '{codigo_antiguo}' sin coincidencia exacta. "
                    f"Sugerencias: {textos_vistos}"
                )
        except ComponenteCoincidenciaExactaError:
            raise
        except Exception as exc:
            logger.warning(f"[P5] Error autocomplete componente: {exc}")
            campo.send_keys(Keys.TAB)
            time.sleep(1)

        # Escribir Coef — ID dinámico (j_idt233 o j_idt234 según sesión/PC)
        # Localizar por XPath: input aria-required en la fila idx de COMPONENTES
        # excluyendo codigoPt (autocomplete) e hinput (hidden)
        xpath_coef = (
            f"//input[contains(@id,'idComponentesEp:{idx}:') "
            f"and contains(@id,'_input') "
            f"and @aria-required='true' "
            f"and not(contains(@id,'codigoPt')) "
            f"and not(contains(@id,'hinput')) "
            f"and @type='text']"
        )
        campos_coef = self.driver.find_elements(By.XPATH, xpath_coef)
        if not campos_coef:
            # Fallback: intentar con el ID hardcoded original
            coef_id = base + "j_idt233_input"
            try:
                campos_coef = [esperar_clickeable(self.driver, By.ID, coef_id, 5)]
            except Exception:
                logger.error(f"[P5] Campo Coef no encontrado para fila {idx}")
                raise RuntimeError(f"Campo Coef no encontrado en COMPONENTES fila {idx}")

        campo_coef = campos_coef[0]
        coef_id_real = campo_coef.get_attribute("id")
        logger.debug(f"[P5] Campo Coef dinámico: {coef_id_real!r}")

        self.driver.execute_script("arguments[0].click();", campo_coef)
        campo_coef.clear()
        campo_coef.send_keys(coef)
        time.sleep(0.5)
        self.driver.execute_script(
            "arguments[0].dispatchEvent(new Event('change', {bubbles: true}));"
            "arguments[0].dispatchEvent(new Event('blur',   {bubbles: true}));",
            campo_coef
        )
        time.sleep(1)
        logger.debug(f"[P5] Componente {codigo_antiguo!r} subarea={subarea!r} coef={coef!r} idx={idx}")
        
    def _ultimo_indice_componente(self) -> int:
        """Retorna el índice de la última fila en la tabla de componentes."""
        try:
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idComponentesEp:') and "
                "contains(@id,':codigoPt_input')]"
            )
            return max(0, len(inputs) - 1)
        except Exception:
            return 0

    def _ultimo_indice_mp(self) -> int:
        """Retorna el índice de la última fila en la tabla de Materia Prima."""
        try:
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idMateriaPrimaEp:') and "
                "contains(@id,':codigoMp_input')]"
            )
            return max(0, len(inputs) - 1)
        except Exception:
            return 0

    def _escribir_campo(self, campo_id: str, valor: str) -> None:
        """Escribe un valor en un campo por ID con retry anti-stale."""
        from selenium.common.exceptions import StaleElementReferenceException
        for _ in range(3):
            try:
                campo = esperar_clickeable(self.driver, By.ID, campo_id, TIMEOUT)
                self.driver.execute_script("arguments[0].click();", campo)
                time.sleep(0.3)
                campo.clear()
                campo.send_keys(valor)
                campo.send_keys(Keys.TAB)
                time.sleep(1)
                return
            except StaleElementReferenceException:
                time.sleep(1.5)   

    # ════════════════════════════════════════════════════════
    #  TAB MATERIA PRIMA
    # ════════════════════════════════════════════════════════

    def click_tab_materia_prima(self) -> None:
        enlace = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((
                By.XPATH,
                "//a[@href='#TblEstructuraProductoForm:tabEstructuraProducto"
                ":tabEstructuraProductoIng:idTabIngMateriaPrima']"
            ))
        )
        self.driver.execute_script("arguments[0].click();", enlace)
        WebDriverWait(self.driver, TIMEOUT).until(
            EC.visibility_of_element_located((By.ID, BTN_AGREGAR_MP_ID))
        )
        time.sleep(3)
        logger.debug("[P5] Tab MATERIA PRIMA activo.")

    def agregar_mp(self, mp: str, proceso: str, consumo: str, cortes: str) -> str:
        subarea = PROCESO_SUBAREA_MAP.get(proceso.upper(), proceso)

        # Contar filas ANTES del click para saber el indice de la nueva
        idx_antes_mp = len(self.driver.find_elements(
            By.XPATH,
            "//input[contains(@id,'idMateriaPrimaEp:') and "
            "contains(@id,':codigoMp_input')]"
        ))

        # Click "+"
        btn = esperar_clickeable(self.driver, By.ID, BTN_AGREGAR_MP_ID, TIMEOUT)
        self.driver.execute_script("arguments[0].click();", btn)

        # Esperar que aparezca la nueva fila con indice correcto
        nuevo_mp_id = (
            "TblEstructuraProductoForm:tabEstructuraProducto"
            f":tabEstructuraProductoIng:idMateriaPrimaEp:{idx_antes_mp}:codigoMp_input"
        )
        WebDriverWait(self.driver, TIMEOUT).until(
            EC.presence_of_element_located((By.ID, nuevo_mp_id))
        )
        time.sleep(1)
        idx_mp = idx_antes_mp
        logger.info(f"[P5] Nueva fila MP — indice: {idx_mp}")

        base_mp = (
            "TblEstructuraProductoForm:tabEstructuraProducto"
            f":tabEstructuraProductoIng:idMateriaPrimaEp:{idx_mp}:"
        )

        # Subarea — XPath dinámico (j_idt varía por sesión)
        # Busca el SEGUNDO label selectonemenu en la fila (1=Área, 2=Subarea)
        labels_mp = WebDriverWait(self.driver, TIMEOUT).until(
            lambda d: d.find_elements(
                By.XPATH,
                f"//label[contains(@id,'idMateriaPrimaEp:{idx_mp}:') "
                f"and contains(@class,'ui-selectonemenu-label')]"
            )
        )
        label = labels_mp[1] if len(labels_mp) >= 2 else labels_mp[0]
        label_mp_id = label.get_attribute("id")
        scroll_a_elemento(self.driver, label)
        self.driver.execute_script("arguments[0].click();", label)
        time.sleep(1)
        # Panel: sustituir _label por _panel en el ID real de esta sesión
        panel_id = label_mp_id.replace("_label", "_panel")
        try:
            panel = WebDriverWait(self.driver, TIMEOUT).until(
                EC.visibility_of_element_located((By.ID, panel_id))
            )
        except TimeoutException:
            raise ValueError(f"[P5] Panel Subarea no apareció (ID: {panel_id})")
        opcion_mp_xpath = f".//li[normalize-space(.)='{subarea}']"
        try:
            opcion = panel.find_element(By.XPATH, opcion_mp_xpath)
        except Exception:
            opciones = [o.text.strip() for o in panel.find_elements(By.CSS_SELECTOR, "li")]
            raise ValueError(f"[P5] Subarea '{subarea}' no encontrada. Opciones: {opciones}")
        self.driver.execute_script("arguments[0].click();", opcion)
        time.sleep(1.5)

        # Escribir codigo MP con indice dinamico y validar coincidencia exacta
        mp_input_id = base_mp + "codigoMp_input"
        campo = esperar_elemento(self.driver, By.ID, mp_input_id, TIMEOUT)
        campo.clear()
        campo.send_keys(mp)
        logger.debug(f"[P5] Codigo MP escrito: {mp!r}")

        # Mismo patron que componentes — esperar panel por nombre de campo
        panel_mp_xpath = (
            "//ul[contains(@id,'codigoMp_panel') "
            "or contains(@class,'ui-autocomplete-items')]"
        )
        items_mp_xpath = (
            "//ul[contains(@id,'codigoMp_panel') "
            "or contains(@class,'ui-autocomplete-items')]"
            "//li[contains(@class,'ui-autocomplete-item')]"
        )

        try:
            WebDriverWait(self.driver, 8).until(
                EC.visibility_of_element_located((By.XPATH, panel_mp_xpath))
            )
        except TimeoutException:
            logger.warning(f"[P5] Panel MP no apareció para '{mp}' — eliminando fila.")
            self._eliminar_ultima_fila_mp(idx_mp)
            raise MPNoEncontradoError(f"MP '{mp}' no encontrada — panel no apareció en 8s.")

        # Esperar que haya al menos un item cargado
        WebDriverWait(self.driver, 8).until(
            lambda d: len(d.find_elements(By.XPATH, items_mp_xpath)) > 0
        )
        time.sleep(0.5)

        items = self.driver.find_elements(By.XPATH, items_mp_xpath)
        item_sel = None
        textos_vistos = []
        for item in items:
            texto = item.text.strip()
            if not texto:
                texto = item.get_attribute("data-item-label") or ""
                texto = texto.strip()
            textos_vistos.append(texto)
            codigo_erp = _extraer_codigo_erp(texto)
            logger.debug(f"[P5] Sugerencia MP: '{texto}' → '{codigo_erp}' | buscando: '{mp}'")
            if codigo_erp == mp:
                item_sel = item
                break

        if item_sel is None:
            logger.warning(f"[P5] MP '{mp}' sin coincidencia exacta. Sugerencias: {textos_vistos}")
            campo.send_keys(Keys.ESCAPE)
            time.sleep(0.5)
            self._eliminar_ultima_fila_mp(idx_mp)
            raise MPCoincidenciaExactaError(
                f"MP '{mp}' sin coincidencia exacta. "
                f"Sugerencias vistas: {textos_vistos}"
            )

        # Click directo — igual que componentes, sin JS
        scroll_a_elemento(self.driver, item_sel)
        item_sel.click()
        time.sleep(2)
        logger.debug(f"[P5] MP seleccionada: {item_sel.text.strip()!r}")

        # Desperdicio con indice dinamico
        desp_id = base_mp + "j_idt320_input"
        try:
            desp = esperar_clickeable(self.driver, By.ID, desp_id, 5)
            self.driver.execute_script("arguments[0].click();", desp)
            desp.send_keys(Keys.TAB)
            time.sleep(0.5)
        except Exception:
            pass

        # Decidir campo: Longitudes o Coef — con indice dinamico
        unidad_erp = ""
        try:
            elem = WebDriverWait(self.driver, 5).until(
                EC.visibility_of_element_located((By.ID, base_mp + "umeStrId"))
            )
            unidad_erp = elem.text.strip()
        except Exception:
            pass

        # Detectar qué campo usar — XPath dinámico (j_idt varía por sesión/PC)
        xpath_long = (
            f"//input[contains(@id,'idMateriaPrimaEp:{idx_mp}:') "
            f"and contains(@id,'LongitudDes_input')]"
        )
        xpath_coef = (
            f"//input[contains(@id,'idMateriaPrimaEp:{idx_mp}:') "
            f"and contains(@id,'_input') "
            f"and @aria-required='true' "
            f"and not(contains(@id,'codigoMp')) "
            f"and not(contains(@id,'Longitud'))]"
        )
        escrito = False
        # Intentar Longitudes primero
        try:
            campos_l = self.driver.find_elements(By.XPATH, xpath_long)
            if campos_l and campos_l[0].is_displayed() and not campos_l[0].get_attribute("readonly"):
                self.driver.execute_script("arguments[0].click();", campos_l[0])
                campos_l[0].clear()
                campos_l[0].send_keys(consumo)
                campos_l[0].send_keys(Keys.TAB)
                time.sleep(1)
                logger.debug("[P5] Consumo en Longitudes (dinámico)")
                escrito = True
        except Exception:
            pass
        # Si no, usar campo Coef dinámico
        if not escrito:
            try:
                campos_c = self.driver.find_elements(By.XPATH, xpath_coef)
                if campos_c:
                    logger.debug(f"[P5] Campo coef: {campos_c[0].get_attribute('id')!r}")
                    self.driver.execute_script("arguments[0].click();", campos_c[0])
                    campos_c[0].clear()
                    campos_c[0].send_keys(consumo)
                    campos_c[0].send_keys(Keys.TAB)
                    time.sleep(1)
                    logger.debug("[P5] Consumo en Coef (dinámico)")
                else:
                    logger.warning(f"[P5] No se encontró campo coef fila {idx_mp}")
            except Exception as exc:
                logger.error(f"[P5] Error escribiendo coef: {exc}")

        logger.debug(f"[P5] MP {mp!r} consumo={consumo!r} unidad_erp={unidad_erp!r} idx={idx_mp}")
        return unidad_erp

    def _leer_unidad_medida(self) -> str:
        for _ in range(5):
            try:
                elem = WebDriverWait(self.driver, 5).until(
                    EC.visibility_of_element_located((By.ID, UNIDAD_MEDIDA_ID))
                )
                val = elem.text.strip()
                if val:
                    return val
                time.sleep(1.5)
            except TimeoutException:
                time.sleep(1.5)
        return ""

    def _escribir_longitud(self, consumo: str) -> None:
        from selenium.common.exceptions import StaleElementReferenceException
        for _ in range(3):
            try:
                campo = esperar_clickeable(self.driver, By.ID, LONGITUD_INPUT_ID, TIMEOUT)
                self.driver.execute_script("arguments[0].click();", campo)
                time.sleep(0.3)
                campo.clear()
                campo.send_keys(consumo)
                campo.send_keys(Keys.TAB)
                time.sleep(1)
                return
            except StaleElementReferenceException:
                time.sleep(1.5)

    def _escribir_coef_mp(self, consumo: str) -> None:
        campo = esperar_clickeable(self.driver, By.ID, MP_COEF_INPUT_ID, TIMEOUT)
        self.driver.execute_script("arguments[0].click();", campo)
        time.sleep(0.3)
        campo.clear()
        campo.send_keys(consumo)
        campo.send_keys(Keys.TAB)
        time.sleep(1)

    def _eliminar_ultima_fila_mp(self, idx: int) -> None:
        """Elimina la fila MP con indice dado — usada cuando falla la asignacion."""
        try:
            btn_id = (
                "TblEstructuraProductoForm:tabEstructuraProducto"
                f":tabEstructuraProductoIng:idMateriaPrimaEp:{idx}:eliminarMtPrima"
            )
            btn = WebDriverWait(self.driver, 8).until(
                EC.element_to_be_clickable((By.ID, btn_id))
            )
            self.driver.execute_script("arguments[0].click();", btn)
            time.sleep(2)
            logger.warning(f"[P5] Fila MP {idx} eliminada por asignacion fallida.")
        except Exception as exc:
            logger.error(f"[P5] No se pudo eliminar fila MP {idx}: {exc}")

    def _eliminar_ultima_fila_comp(self, idx: int) -> None:
        """Elimina la fila Componente con indice dado — usada cuando falla la asignacion."""
        try:
            btn_id = (
                "TblEstructuraProductoForm:tabEstructuraProducto"
                f":tabEstructuraProductoIng:idComponentesEp:{idx}:eliminarComponente"
            )
            btn = WebDriverWait(self.driver, 8).until(
                EC.element_to_be_clickable((By.ID, btn_id))
            )
            self.driver.execute_script("arguments[0].click();", btn)
            time.sleep(2)
            logger.warning(f"[P5] Fila Componente {idx} eliminada por asignacion fallida.")
        except Exception as exc:
            logger.error(f"[P5] No se pudo eliminar fila Componente {idx}: {exc}")

    def componente_ya_existe(self, codigo_antiguo: str) -> bool:
        """Verifica si un componente ya existe en la tabla de componentes."""
        try:
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idComponentesEp:') and "
                "contains(@id,':codigoPt_input')]"
            )
            for inp in inputs:
                val = inp.get_attribute("value") or ""
                parte = val.split(" - ")[-1].strip() if " - " in val else val.strip()
                if parte == codigo_antiguo.strip() or codigo_antiguo.strip() in val:
                    return True
            return False
        except Exception:
            return False

    def leer_mps_existentes(self) -> dict:
        """
        Lee TODAS las MP existentes del tab MATERIA PRIMA activo.
        Retorna dict {codigo_mp: consumo_actual}.
        """
        resultado = {}
        try:
            time.sleep(1.5)
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idMateriaPrimaEp:') and "
                "contains(@id,':codigoMp_input')]"
            )
            logger.debug(f"[P5] leer_mps_existentes — {len(inputs)} filas MP en DOM")
            for i, inp in enumerate(inputs):
                try:
                    val = inp.get_attribute("value") or ""
                except Exception:
                    continue
                if not val.strip():
                    continue
                codigo = val.split(" - ")[-1].strip() if " - " in val else val.strip()
                base = (
                    "TblEstructuraProductoForm:tabEstructuraProducto"
                    f":tabEstructuraProductoIng:idMateriaPrimaEp:{i}:"
                )
                consumo = ""
                # Campo coef: ID dinámico (j_idt323 o j_idt324 según sesión)
                for sufijo in ["j_idt323_input", "j_idt324_input", "mepNumLongitudDes_input"]:
                    try:
                        elem = self.driver.find_element(By.ID, base + sufijo)
                        v = elem.get_attribute("value") or ""
                        if v and v not in ("0", ""):
                            consumo = v
                            break
                    except Exception:
                        pass
                resultado[codigo] = consumo
            logger.info(f"[P5] MP existentes en ERP: {list(resultado.keys())}")
        except Exception as exc:
            logger.warning(f"[P5] Error leyendo MP existentes: {exc}")
        return resultado

    def mp_ya_existe(self, codigo_mp: str) -> tuple[bool, str]:
        try:
            time.sleep(1)
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idMateriaPrimaEp:') and "
                "contains(@id,':codigoMp_input')]"
            )
            for i, inp in enumerate(inputs):
                val = inp.get_attribute("value") or ""
                codigo_limpio = val.split(" - ")[-1].strip() if " - " in val else val.strip()
                if codigo_limpio == codigo_mp.strip():
                    base = (
                        "TblEstructuraProductoForm:tabEstructuraProducto"
                        f":tabEstructuraProductoIng:idMateriaPrimaEp:{i}:"
                    )
                    consumo_actual = ""
                    # Campo coef: ID dinámico (j_idt323 o j_idt324 según sesión)
                    for sufijo in ["j_idt323_input", "j_idt324_input", "mepNumLongitudDes_input"]:
                        try:
                            elem = self.driver.find_element(By.ID, base + sufijo)
                            v = elem.get_attribute("value") or ""
                            if v and v != "0":
                                consumo_actual = v
                                break
                        except Exception:
                            pass
                    return True, consumo_actual
            return False, ""
        except Exception:
            return False, ""

    # ── Guardar ──────────────────────────────────────────────
    def limpiar_filas_vacias_mp(self) -> int:
        """Elimina filas de MP sin codigo antes de guardar. Retorna cantidad eliminada."""
        eliminadas = 0
        try:
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idMateriaPrimaEp:') and "
                "contains(@id,':codigoMp_input')]"
            )
            indices_vacios = [
                i for i, inp in enumerate(inputs)
                if not (inp.get_attribute("value") or "").strip()
            ]
            for idx in sorted(indices_vacios, reverse=True):
                btn_id = (
                    "TblEstructuraProductoForm:tabEstructuraProducto"
                    f":tabEstructuraProductoIng:idMateriaPrimaEp:{idx}:eliminarMtPrima"
                )
                try:
                    btn = WebDriverWait(self.driver, 5).until(
                        EC.element_to_be_clickable((By.ID, btn_id))
                    )
                    self.driver.execute_script("arguments[0].click();", btn)
                    time.sleep(1.5)
                    eliminadas += 1
                    logger.warning(f"[P5] Fila MP vacia {idx} eliminada.")
                except Exception as e:
                    logger.error(f"[P5] No se pudo eliminar fila MP {idx}: {e}")
        except Exception as e:
            logger.error(f"[P5] Error limpiar_filas_vacias_mp: {e}")
        return eliminadas

    def limpiar_filas_vacias_comp(self) -> int:
        """Elimina filas de COMPONENTES sin codigo antes de guardar. Retorna cantidad eliminada."""
        eliminadas = 0
        try:
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idComponentesEp:') and "
                "contains(@id,':codigoPt_input')]"
            )
            indices_vacios = [
                i for i, inp in enumerate(inputs)
                if not (inp.get_attribute("value") or "").strip()
            ]
            for idx in sorted(indices_vacios, reverse=True):
                btn_id = (
                    "TblEstructuraProductoForm:tabEstructuraProducto"
                    f":tabEstructuraProductoIng:idComponentesEp:{idx}:eliminarComponente"
                )
                try:
                    btn = WebDriverWait(self.driver, 5).until(
                        EC.element_to_be_clickable((By.ID, btn_id))
                    )
                    self.driver.execute_script("arguments[0].click();", btn)
                    time.sleep(1.5)
                    eliminadas += 1
                    logger.warning(f"[P5] Fila Componente vacia {idx} eliminada.")
                except Exception as e:
                    logger.error(f"[P5] No se pudo eliminar fila Comp {idx}: {e}")
        except Exception as e:
            logger.error(f"[P5] Error limpiar_filas_vacias_comp: {e}")
        return eliminadas

    def click_guardar(self) -> None:
        btn = esperar_clickeable(self.driver, By.ID, BTN_GUARDAR_ID, TIMEOUT)
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[P5] Guardar clickeado.")

    def click_confirmar_si(self) -> None:
        btn = WebDriverWait(self.driver, TIMEOUT).until(
            EC.element_to_be_clickable((By.ID, BTN_CONFIRMAR_ID))
        )
        self.driver.execute_script("arguments[0].click();", btn)
        logger.debug("[P5] Confirmacion Si clickeada.")

    def obtener_resultado(self) -> tuple[bool, str]:
        locators = [
            (By.XPATH, MSG_EXITO_XPATH),
            (By.XPATH, MSG_ERROR_XPATH),
            (By.XPATH, MSG_ERROR_XPATH2),
        ]
        idx, elemento = esperar_cualquiera(self.driver, locators, timeout=20)
        if idx == 0:
            return True, "Guardado correctamente"
        if idx in (1, 2):
            try:
                msg = elemento.text.strip()
            except Exception:
                msg = "Error del ERP"
            return False, f"ERP error: {msg}"
        try:
            campo = self.driver.find_element(By.ID, COD_ANTIGUO_INPUT_ID)
            if campo.get_attribute("value") in ("", None):
                return True, "Guardado (formulario reiniciado)"
        except Exception:
            pass
        return False, "Timeout: no se pudo confirmar"

class ComponenteCoincidenciaExactaError(Exception):
    pass

class MPNoEncontradoError(Exception):
    pass

class MPCoincidenciaExactaError(Exception):
    pass
