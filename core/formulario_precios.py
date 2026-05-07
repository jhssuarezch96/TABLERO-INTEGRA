# ============================================================
#  formulario_precios.py
#  Sube precios al tab COMERCIAL de Estructura de Producto.
#
#  MAPA DEFINITIVO confirmado del HTML real (fila idx=1):
#
#  TODOS los campos tienen display:none — requieren click
#  en la celda (ui-cell-editor-output) para activar el editor.
#
#  Campos por sufijo (sustituir N por índice de fila):
#  ┌─────────────────────────────────────────────────────────┐
#  │ Sección              │ Sufijo input       │ Col Excel   │
#  ├──────────────────────┼────────────────────┼─────────────┤
#  │ Canal Dist Pesos Val │ cprNumValor_input  │ V  (idx 21) │
#  │ Canal Dist USD Val   │ j_idt719_input     │ Z  (idx 25) │
#  │ Canal Dist USD Desc  │ j_idt729_input     │ AA (idx 26) │
#  │ Canal Dist EUR Val   │ j_idt734_input     │ AB (idx 27) │
#  │ Canal Dist EUR Desc  │ j_idt744_input     │ AC (idx 28) │
#  │ CF USD Valor         │ j_idt749_input     │ X  (idx 23) │
#  │ CF USD Desc          │ j_idt759_input     │ Y  (idx 24) │
#  │ CF Pesos Valor       │ j_idt764_input     │ T  (idx 19) │
#  │ CF Pesos Desc        │ j_idt774_input     │ U  (idx 20) │
#  │ Empleado Valor       │ j_idt779_input     │ V  (idx 21) │
#  └──────────────────────┴────────────────────┴─────────────┘
#
#  NO SE TOCAN:
#  - Canal Dist Pesos Descuento (cprNumPorcDesc_input)
#  - Empleado Descuento (j_idt789_input)
#  - Rango por unidades (fechas, mínimo, máximo)
#
#  ACTIVACIÓN: los inputs tienen display:none.
#  Hay que hacer click en el div contenedor (ui-cell-editor)
#  para que el ERP muestre el input. Luego click en el input,
#  limpiar y escribir.
# ============================================================

import logging
import time

from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import TimeoutException

logger = logging.getLogger("erp_automation")

# ── Selectores globales ───────────────────────────────────────
_COD_ANTIGUO_ID   = "TblEstructuraProductoForm:regStrCodAntiguoIni"
_TAB_COM_XPATH    = "//li[contains(@class,'ui-tabs-header') and @data-index='2']"
_BTN_AGREGAR_ID   = "TblEstructuraProductoForm:tabEstructuraProducto:idComercialEp:j_idt804"
_BTN_NO_ID        = "cambioPorcAvanceForm:j_idt1558"
_BTN_GUARDAR_ID   = "TblEstructuraProductoForm:btn_guardar"
_BTN_CONFIRMAR_ID = "TblEstructuraProductoForm:yesBut"
_MSG_EXITO_XPATH  = "//*[contains(@class,'ui-growl-message') and (contains(.,'exitosamente') or contains(.,'satisfactoriamente') or contains(.,'guardado'))]"
_MSG_ERROR_XPATH  = "//*[contains(@class,'ui-growl-message-error')]"

TIMEOUT      = 15
TIMEOUT_SAVE = 20

# ── Sufijos de campos (se construye: BASE + sufijo) ───────────
# BASE = "TblEstructuraProductoForm:tabEstructuraProducto:idComercialEp:{N}:"
_CAMPOS = [
    # (sufijo_input,         col_registro,      label)
    ("cprNumValor_input",   "cop_dist_valor",  "Canal Dist Pesos Valor"),   # V
    ("j_idt719_input",      "usd_dist_valor",  "Canal Dist USD Valor"),     # Z
    ("j_idt729_input",      "usd_dist_desc",   "Canal Dist USD Desc"),      # AA
    ("j_idt734_input",      "eur_dist_valor",  "Canal Dist EUR Valor"),     # AB
    ("j_idt744_input",      "eur_dist_desc",   "Canal Dist EUR Desc"),      # AC
    ("j_idt749_input",      "usd_cf_valor",    "CF USD Valor"),             # X
    ("j_idt759_input",      "usd_cf_desc",     "CF USD Desc"),              # Y
    ("j_idt764_input",      "cop_cf_valor",    "CF Pesos Valor"),           # T
    ("j_idt774_input",      "cop_cf_desc",     "CF Pesos Desc"),            # U
    ("j_idt779_input",      "cop_dist_valor",  "Empleado Valor"),           # V (mismo)
]


class FormularioPrecios:

    def __init__(self, driver):
        self.driver = driver

    # ══════════════════════════════════════════════════════════
    #  MÉTODO PRINCIPAL
    # ══════════════════════════════════════════════════════════

    def subir_precio(self, registro: dict) -> tuple[bool, str]:
        """Sube un registro de precios completo al ERP."""
        codigo = registro["codigo"]
        logger.info(f"[Precios] ── {codigo!r}")

        ok, err = self._buscar_codigo(codigo)
        if not ok: return False, err

        ok, err = self._activar_tab_comercial()
        if not ok: return False, err

        ok, err = self._click_agregar()
        if not ok: return False, err

        self._responder_no()

        idx = self._indice_nueva_fila()
        if idx is None:
            return False, "No se encontró la nueva fila"
        logger.debug(f"[Precios] Nueva fila índice: {idx}")

        base = (
            f"TblEstructuraProductoForm:tabEstructuraProducto"
            f":idComercialEp:{idx}:"
        )

        # Llenar cada campo
        for sufijo, clave_reg, label in _CAMPOS:
            valor = registro.get(clave_reg, "0")
            if valor and valor != "0":
                self._activar_y_escribir(base, sufijo, valor, label)

        return self._guardar_y_verificar()

    # ══════════════════════════════════════════════════════════
    #  PASOS
    # ══════════════════════════════════════════════════════════

    def _buscar_codigo(self, codigo):
        try:
            wait = WebDriverWait(self.driver, TIMEOUT)
            campo = wait.until(
                EC.element_to_be_clickable((By.ID, _COD_ANTIGUO_ID))
            )
            self.driver.execute_script("arguments[0].value='';", campo)
            campo.clear()
            time.sleep(0.3)
            campo.send_keys(codigo)
            campo.send_keys(Keys.ENTER)
            _esperar_pagina(self.driver, TIMEOUT)
            time.sleep(2)
            return True, ""
        except Exception as e:
            return False, f"Error buscando '{codigo}': {e}"

    def _activar_tab_comercial(self):
        try:
            tab = WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((By.XPATH, _TAB_COM_XPATH))
            )
            self.driver.execute_script(
                "arguments[0].click();",
                tab.find_element(By.TAG_NAME, "a")
            )
            time.sleep(2)
            return True, ""
        except Exception as e:
            return False, f"Tab COMERCIAL no encontrado: {e}"

    def _click_agregar(self):
        try:
            btn = WebDriverWait(self.driver, TIMEOUT).until(
                EC.element_to_be_clickable((By.ID, _BTN_AGREGAR_ID))
            )
            self.driver.execute_script("arguments[0].click();", btn)
            time.sleep(2.5)
            return True, ""
        except Exception as e:
            return False, f"Botón '+' no encontrado: {e}"

    def _responder_no(self):
        try:
            btn = WebDriverWait(self.driver, 5).until(
                EC.element_to_be_clickable((By.ID, _BTN_NO_ID))
            )
            self.driver.execute_script("arguments[0].click();", btn)
            time.sleep(2)
        except TimeoutException:
            pass

    def _indice_nueva_fila(self):
        """Detecta el índice de la fila nueva buscando la última con estado 'Activo'."""
        try:
            time.sleep(1.5)
            # La nueva fila tiene botón eliminar habilitado (no disabled)
            # y estado 'Activo'
            # Buscar por el último cprNumValor_input
            inputs = self.driver.find_elements(
                By.XPATH,
                "//input[contains(@id,'idComercialEp:') "
                "and contains(@id,':cprNumValor_input')]"
            )
            if not inputs:
                return None
            # Extraer índice del último
            ultimo_id = inputs[-1].get_attribute("id") or ""
            partes = ultimo_id.split(":")
            for i, p in enumerate(partes):
                if p == "idComercialEp" and i + 1 < len(partes):
                    try:
                        return int(partes[i + 1])
                    except ValueError:
                        pass
            return len(inputs) - 1
        except Exception as exc:
            logger.warning(f"[Precios] Error índice: {exc}")
            return 0

    def _activar_y_escribir(self, base: str, sufijo: str, valor: str, label: str):
        """
        Activa el editor de la celda PrimeFaces y escribe el valor.

        Los inputs están ocultos (display:none). Para activarlos
        hay que hacer click en el div contenedor (ui-cell-editor).
        El ERP muestra el input al recibir el click.
        """
        input_id = base + sufijo
        # El contenedor es el padre del input — identificado por el span padre
        # que contiene el input_id sin el sufijo "_input"
        span_id = input_id.replace("_input", "")

        try:
            # Paso 1: hacer click en el span/contenedor para activar el editor
            try:
                contenedor = self.driver.find_element(By.ID, span_id)
                self.driver.execute_script(
                    "arguments[0].scrollIntoView({block:'center'});", contenedor
                )
                self.driver.execute_script("arguments[0].click();", contenedor)
                time.sleep(0.5)
            except Exception:
                pass

            # Paso 2: esperar que el input sea clickeable
            campo = WebDriverWait(self.driver, 8).until(
                EC.element_to_be_clickable((By.ID, input_id))
            )

            # Paso 3: click en el input para asegurar foco
            self.driver.execute_script("arguments[0].click();", campo)
            time.sleep(0.3)

            # Paso 4: limpiar y escribir (sin TAB — usamos JS para confirmar)
            self.driver.execute_script("arguments[0].value = '';", campo)
            campo.send_keys(valor)
            time.sleep(0.3)

            # Paso 5: disparar evento change para que PrimeFaces procese el valor
            self.driver.execute_script(
                "arguments[0].dispatchEvent(new Event('change', {bubbles:true}));",
                campo
            )
            time.sleep(0.8)

            logger.debug(f"[Precios] ✔ {label} = {valor!r}")

        except TimeoutException:
            logger.warning(f"[Precios] Campo no encontrado: {label} (ID: {input_id})")
        except Exception as exc:
            logger.warning(f"[Precios] Error en {label}: {exc}")

    def _guardar_y_verificar(self):
        # Guardar
        for sel in [(By.ID, _BTN_GUARDAR_ID),
                    (By.XPATH, "//button[contains(@id,'btn_guardar')]")]:
            try:
                btn = WebDriverWait(self.driver, 10).until(
                    EC.element_to_be_clickable(sel))
                self.driver.execute_script("arguments[0].click();", btn)
                logger.debug("[Precios] Guardar clickeado.")
                break
            except TimeoutException:
                continue
        else:
            return False, "Botón Guardar no encontrado"

        time.sleep(2)

        # Confirmar Sí
        for sel in [
            (By.ID, _BTN_CONFIRMAR_ID),
            (By.XPATH, "//button[contains(@class,'ui-confirmdialog-yes')]"),
            (By.XPATH, "//button[.//span[text()='Si' or text()='Sí']]"),
        ]:
            try:
                btn = WebDriverWait(self.driver, 8).until(
                    EC.element_to_be_clickable(sel))
                self.driver.execute_script("arguments[0].click();", btn)
                logger.debug("[Precios] Confirmación Sí.")
                time.sleep(2)
                break
            except TimeoutException:
                continue

        # Verificar growl
        fin = time.time() + TIMEOUT_SAVE
        while time.time() < fin:
            try:
                el = self.driver.find_element(By.XPATH, _MSG_EXITO_XPATH)
                if el.is_displayed():
                    return True, el.text.strip() or "Guardado"
            except Exception:
                pass
            try:
                el = self.driver.find_element(By.XPATH, _MSG_ERROR_XPATH)
                if el.is_displayed() and el.text.strip():
                    return False, f"ERP: {el.text.strip()}"
            except Exception:
                pass
            time.sleep(0.5)

        # Fallback
        try:
            if not self.driver.find_element(
                    By.ID, _COD_ANTIGUO_ID).get_attribute("value"):
                return True, "Guardado (formulario reiniciado)"
        except Exception:
            pass
        return False, f"Sin confirmación tras {TIMEOUT_SAVE}s"


def _esperar_pagina(driver, timeout):
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: d.execute_script("return document.readyState") == "complete"
        )
        WebDriverWait(driver, timeout).until(
            lambda d: d.execute_script(
                "return (typeof jQuery==='undefined')||(jQuery.active===0)"
            )
        )
    except Exception:
        time.sleep(3)
