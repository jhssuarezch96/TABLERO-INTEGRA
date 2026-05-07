# ============================================================
#  erp_base.py
#  Módulo base compartido por todos los scripts de corrección.
#  Centraliza: tiempos, selectores, login, navegación, helpers.
#
#  TIEMPOS REALES (ajustados para la red interna):
#    LOGIN_WAIT   = 8s  — página de login puede tardar en red interna
#    PAGE_WAIT    = 15s — páginas JSF/PrimeFaces son lentas
#    AJAX_WAIT    = 10s — AJAX del ERP puede tardar 5-8s
#    SAVE_WAIT    = 12s — guardado + growl puede tardar
#    DROPDOWN_WAIT= 8s  — panel dropdown de opciones
# ============================================================

import logging
import time
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException, StaleElementReferenceException, NoSuchElementException
)

logger = logging.getLogger("erp_automation")

# ── Tiempos (segundos) ────────────────────────────────────────
T_LOGIN    = 8    # espera campo usuario en login
T_PAGE     = 15   # espera página completa cargue
T_AJAX     = 10   # espera jQuery.active == 0
T_ELEMENT  = 10   # espera elemento clickeable
T_DROPDOWN = 8    # espera panel dropdown
T_SAVE     = 15   # espera growl tras guardar
T_TAB      = 3    # pausa tras activar tab
T_SEARCH   = 5    # pausa tras buscar código

# ── Selectores base ───────────────────────────────────────────
# Campo búsqueda Código Antiguo (compartido Paso2/3/5)
COD_ANTIGUO_ID    = "TblEstructuraProductoForm:regStrCodAntiguoIni"
BTN_GUARDAR_ID    = "TblEstructuraProductoForm:btn_guardar"
BTN_CONFIRMAR_ID  = "TblEstructuraProductoForm:yesBut"

# Selectores growl resultado
MSG_EXITO_XPATHS = [
    "//*[contains(@class,'ui-growl-message') and contains(.,'exitosamente')]",
    "//*[contains(@class,'ui-growl-message') and contains(.,'satisfactoriamente')]",
    "//*[contains(@class,'ui-growl-message') and contains(.,'guardado')]",
]
MSG_ERROR_XPATHS = [
    "//*[contains(@class,'ui-growl-message-error')]",
    "//*[contains(@class,'ui-messages-error') and normalize-space()!='']",
    "//*[contains(@class,'ui-message-error') and normalize-space()!='']",
]

# Tab MATERIA PRIMA (data-index=1, con href idTabIngMateriaPrima)
TAB_MP_XPATH = (
    "//li[contains(@class,'ui-tabs-header') and @data-index='1']"
    "[.//a[contains(@href,'idTabIngMateriaPrima')]]"
)
# Fallback sin verificar href
TAB_MP_XPATH2 = "//li[contains(@class,'ui-tabs-header') and @data-index='1']"

# Tab COMPONENTES (data-index=0, con href idTabIngComponentes)
TAB_COMP_XPATH = (
    "//li[contains(@class,'ui-tabs-header') and @data-index='0']"
    "[.//a[contains(@href,'idTabIngComponentes')]]"
)
TAB_COMP_XPATH2 = "//li[contains(@class,'ui-tabs-header') and @data-index='0']"

# Botón + Materia Prima
BTN_AGREGAR_MP_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:j_idt356"
)

# Spans código antiguo de MPs en la tabla
MP_SPANS_XPATH = (
    "//span[contains(@id,'idMateriaPrimaEp:') "
    "and contains(@id,':regStrCodAntiguo')]"
)

# Inputs código de pieza en COMPONENTES
COMP_INPUTS_XPATH = (
    "//input[contains(@id,'idComponentesEp:') "
    "and contains(@id,':codigoPt_input')]"
)

# Prefijos base (sustituir {N} con índice de fila)
BASE_MP   = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:{N}:"
)
BASE_COMP = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:{N}:"
)

# Selectores Variables de Materiales
VAR_BUSQUEDA_ID  = (
    "TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:"
    "rccStrCodAntiguo"
)
VAR_TABLA_ID     = (
    "TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:"
    "listaRegistroCentroCostos_data"
)
VAR_UNIDAD_LABEL = "TblRegistroCentroCostoForm:tabRegistro:umeStrId_label"
VAR_UNIDAD_PANEL = "TblRegistroCentroCostoForm:tabRegistro:umeStrId_panel"

# Menú hamburguesa y Variables de Materiales
MENU_BTN    = "menu-button"
BTN_CERRAR_SESION = "stackform:btn_cerrar_sesion"
MENU_ING    = "menu-form:j_idt117_5"
MENU_MAT    = "menu-form:j_idt117_5_2"
MENU_VARS   = "menu-form:j_idt117_5_2_2"
# MENU_STRUCT y MENU_STRUCT_ITEM definidos en navegar_estructura_producto()

# Homologación SIM → Subarea Integra (valores EXACTOS del dropdown)
SUBAREA_MAP = {
    # Ensamble
    "ENSA": "ENSAMBLE", "ENSAM": "ENSAMBLE", "ENSAMBLE": "ENSAMBLE",
    "ENSAMB": "ENSAMBLE",
    # Troquelado Cerrajería
    "SOLD":  "TROQUELADO, CERRAJERIA",
    "SOLDA": "TROQUELADO, CERRAJERIA",
    "SOLDADURA": "TROQUELADO, CERRAJERIA",
    "CERR":  "TROQUELADO, CERRAJERIA",
    "TROQUE": "TROQUELADO, CERRAJERIA",
    "TROQUELADO, CERRAJERIA": "TROQUELADO, CERRAJERIA",
    "LASE":  "TROQUELADO, CERRAJERIA",
    "LASER": "TROQUELADO, CERRAJERIA",
    "CORTE LASER": "TROQUELADO, CERRAJERIA",
    "MECA":  "TROQUELADO, CERRAJERIA",
    "MECAN": "TROQUELADO, CERRAJERIA",
    "MECANIZADO": "TROQUELADO, CERRAJERIA",
    # Pintura
    "PINT": "PINTURA", "PINTU": "PINTURA", "PINTURA": "PINTURA",
    # Despachos / Empaque
    "EMPQ": "DESPACHOS", "EMPA": "DESPACHOS", "EMPAQUE": "DESPACHOS",
    "DESPACHOS": "DESPACHOS",
    # Carpintería
    "CARP": "CARPINTERIA", "CARPINTERIA": "CARPINTERIA",
    # Almacén
    "ALMA": "ALMACEN", "ALMACEN": "ALMACEN",
    # Diseño
    "DSGR": "ENSAMBLE", "DISENO GRAFICO": "ENSAMBLE",
}

# Homologación unidades SIM → Integra
UNIDAD_MAP = {
    "KG":  "KILOGRAMO", "KILO": "KILOGRAMO", "KILOGRAMO": "KILOGRAMO",
    "UND": "UNIDAD",    "UNID": "UNIDAD",    "UNIDAD": "UNIDAD",
    "M":   "METRO",     "MT":   "METRO",     "METRO": "METRO",
    "JGO": "JUEGO",     "JUEGO": "JUEGO",
    "PAR": "PAR",
    "M2":  "METRO CUADRADO", "METRO CUADRADO": "METRO CUADRADO",
    "LT":  "LITRO",     "LITRO": "LITRO",
    "GL":  "GALON",     "GALON": "GALON",
}


# ═══════════════════════════════════════════════════════════════
#  HELPERS COMUNES
# ═══════════════════════════════════════════════════════════════

def esperar_ajax(driver, timeout=T_AJAX):
    """Espera que jQuery.active sea 0 (sin peticiones AJAX en vuelo)."""
    try:
        WebDriverWait(driver, timeout).until(
            lambda d: d.execute_script(
                "return (typeof jQuery==='undefined')||(jQuery.active===0)"
            )
        )
    except Exception:
        time.sleep(3)


def esperar_pagina(driver, ancla_id=None, timeout=T_PAGE):
    """
    Espera 3 condiciones en cadena:
      1. document.readyState == 'complete'
      2. jQuery.active == 0
      3. Elemento ancla clickeable (si se indica)
    """
    wait = WebDriverWait(driver, timeout)
    # 1
    try:
        wait.until(lambda d: d.execute_script("return document.readyState") == "complete")
    except Exception:
        time.sleep(3)
    # 2
    esperar_ajax(driver, timeout)
    # 3
    if ancla_id:
        try:
            wait.until(EC.element_to_be_clickable((By.ID, ancla_id)))
        except TimeoutException:
            logger.warning(f"[Wait] Ancla '{ancla_id}' no clickeable tras {timeout}s — continuando.")


def click_safe(driver, elemento):
    """Click via JavaScript — más robusto que .click() directo."""
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", elemento)
    driver.execute_script("arguments[0].click();", elemento)


def buscar_padre(driver, codigo, timeout=T_PAGE):
    """Escribe el código en el campo de búsqueda y espera que la página cargue."""
    wait = WebDriverWait(driver, timeout)
    campo = wait.until(EC.element_to_be_clickable((By.ID, COD_ANTIGUO_ID)))
    driver.execute_script("arguments[0].value='';", campo)
    campo.clear()
    time.sleep(0.4)
    campo.send_keys(codigo)
    time.sleep(0.4)
    campo.send_keys(Keys.ENTER)
    logger.debug(f"[Base] Código buscado: {codigo!r}")
    esperar_pagina(driver, ancla_id=COD_ANTIGUO_ID, timeout=timeout)
    time.sleep(T_SEARCH)


def activar_tab_mp(driver, timeout=T_ELEMENT):
    """Activa el tab MATERIA PRIMA (data-index=1)."""
    wait = WebDriverWait(driver, timeout)
    tab = None
    for xpath in [TAB_MP_XPATH, TAB_MP_XPATH2]:
        try:
            tab = wait.until(EC.element_to_be_clickable((By.XPATH, xpath)))
            break
        except TimeoutException:
            continue
    if not tab:
        raise TimeoutException("Tab MATERIA PRIMA no encontrado (data-index=1)")

    try:
        enlace = tab.find_element(By.TAG_NAME, "a")
        click_safe(driver, enlace)
    except Exception:
        click_safe(driver, tab)

    # Confirmar que el tab quedó activo esperando el botón +
    try:
        WebDriverWait(driver, timeout).until(
            EC.visibility_of_element_located((By.ID, BTN_AGREGAR_MP_ID))
        )
    except TimeoutException:
        # Fallback PrimeFaces API
        try:
            driver.execute_script(
                "PrimeFaces.widgets['tabEstructuraProductoIngWg'].select(1);"
            )
        except Exception:
            pass
    time.sleep(T_TAB)
    logger.debug("[Base] Tab MATERIA PRIMA activo.")


def activar_tab_componentes(driver, timeout=T_ELEMENT):
    """Activa el tab COMPONENTES (data-index=0)."""
    wait = WebDriverWait(driver, timeout)
    tab = None
    for xpath in [TAB_COMP_XPATH, TAB_COMP_XPATH2]:
        try:
            tab = wait.until(EC.element_to_be_clickable((By.XPATH, xpath)))
            break
        except TimeoutException:
            continue
    if not tab:
        raise TimeoutException("Tab COMPONENTES no encontrado (data-index=0)")

    try:
        enlace = tab.find_element(By.TAG_NAME, "a")
        click_safe(driver, enlace)
    except Exception:
        click_safe(driver, tab)
    time.sleep(T_TAB)
    logger.debug("[Base] Tab COMPONENTES activo.")


def encontrar_indice_mp(driver, codigo_mp):
    """Retorna el índice 0-based de la MP en la tabla MATERIA PRIMA."""
    time.sleep(2)
    try:
        spans = driver.find_elements(By.XPATH, MP_SPANS_XPATH)
        logger.debug(f"[Base] MPs en tabla: {[s.text.strip() for s in spans]}")
        for i, s in enumerate(spans):
            if s.text.strip().upper() == codigo_mp.strip().upper():
                return i
    except Exception as exc:
        logger.warning(f"[Base] Error buscando MP: {exc}")
    return None


def encontrar_indice_pieza(driver, codigo_pieza):
    """
    Retorna el índice 0-based de la pieza en COMPONENTES.
    El input tiene formato: "3000009015 - 740560101" → extrae parte tras " - "
    """
    time.sleep(2)
    try:
        inputs = driver.find_elements(By.XPATH, COMP_INPUTS_XPATH)
        logger.debug(f"[Base] {len(inputs)} componentes en tabla")
        for i, inp in enumerate(inputs):
            val = inp.get_attribute("value") or ""
            parte = val.split(" - ")[-1].strip() if " - " in val else val.strip()
            logger.debug(f"[Base] Comp fila {i}: '{val}' → '{parte}'")
            if parte.upper() == codigo_pieza.strip().upper():
                return i
    except Exception as exc:
        logger.warning(f"[Base] Error buscando pieza: {exc}")
    return None


def abrir_dropdown(driver, label_id, timeout=T_DROPDOWN):
    """Abre un dropdown PrimeFaces clickeando su label."""
    wait = WebDriverWait(driver, timeout)
    lbl = wait.until(EC.element_to_be_clickable((By.ID, label_id)))
    valor_actual = lbl.text.strip()
    click_safe(driver, lbl)
    time.sleep(1)
    return valor_actual


def seleccionar_opcion_dropdown(driver, panel_id_or_xpath, valor,
                                 timeout=T_DROPDOWN, por_id=True):
    """
    Espera el panel y selecciona la opción cuyo texto coincida exactamente.
    Intenta por ID primero, luego fallback CSS.
    """
    panel = None
    if por_id:
        try:
            panel = WebDriverWait(driver, timeout).until(
                EC.visibility_of_element_located((By.ID, panel_id_or_xpath))
            )
        except TimeoutException:
            pass

    if panel is None:
        # Fallback: cualquier panel PrimeFaces visible
        for sel_css in [
            ".ui-selectonemenu-panel:not([style*='display: none'])",
            ".ui-selectonemenu-panel[style*='display: block']",
        ]:
            try:
                panel = WebDriverWait(driver, 5).until(
                    EC.visibility_of_element_located((By.CSS_SELECTOR, sel_css))
                )
                if panel:
                    logger.warning(f"[Base] Panel encontrado por CSS fallback.")
                    break
            except TimeoutException:
                continue

    if panel is None:
        raise TimeoutException(f"Panel dropdown no apareció para valor '{valor}'")

    opciones = panel.find_elements(By.CSS_SELECTOR, "li.ui-selectonemenu-item")
    textos = []
    for op in opciones:
        texto = op.text.strip()
        textos.append(texto)
        if texto.upper() == valor.upper():
            click_safe(driver, op)
            time.sleep(0.8)
            logger.debug(f"[Base] Seleccionado: '{texto}'")
            return True, f"→ '{texto}'"

    return False, f"'{valor}' no encontrado. Opciones: {textos}"


def guardar_y_confirmar(driver, timeout=T_ELEMENT):
    """
    Hace clic en Guardar y luego en Confirmar Sí.
    Intenta múltiples selectores para máxima robustez.
    """
    # ── GUARDAR ──────────────────────────────────────────────
    guardado = False
    selectores_guardar = [
        (By.ID, BTN_GUARDAR_ID),
        (By.XPATH, "//button[contains(@id,'btn_guardar')]"),
        (By.XPATH, "//button[.//span[contains(text(),'Guardar')]]"),
        (By.XPATH, "//span[contains(@class,'ui-button-text')][contains(text(),'Guardar')]/.."),
    ]
    for by, sel in selectores_guardar:
        try:
            btn = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((by, sel))
            )
            click_safe(driver, btn)
            logger.info("[Base] ✔ Guardar clickeado.")
            guardado = True
            break
        except TimeoutException:
            continue

    if not guardado:
        # Último intento: JavaScript directo
        try:
            driver.execute_script(
                "var btns = document.querySelectorAll('button[id*=btn_guardar], "
                "button span.ui-button-text');"
                "for(var b of btns){if(b.textContent.includes('Guardar')){b.click();break;}}"
            )
            logger.info("[Base] ✔ Guardar clickeado (vía JS).")
            guardado = True
        except Exception:
            raise RuntimeError(f"Botón Guardar no encontrado con ningún selector")

    time.sleep(2)  # Esperar diálogo de confirmación

    # ── CONFIRMAR SÍ ─────────────────────────────────────────
    selectores_confirmar = [
        (By.ID, BTN_CONFIRMAR_ID),
        (By.XPATH, "//button[contains(@id,'yesBut')]"),
        (By.XPATH, "//button[.//span[text()='Sí' or text()='Si' or text()='Yes']]"),
        (By.XPATH, "//button[contains(@class,'ui-confirmdialog-yes')]"),
    ]
    for by, sel in selectores_confirmar:
        try:
            btn = WebDriverWait(driver, 8).until(
                EC.element_to_be_clickable((by, sel))
            )
            click_safe(driver, btn)
            logger.info("[Base] ✔ Confirmación Sí clickeada.")
            time.sleep(2)
            return
        except TimeoutException:
            continue

    # No apareció diálogo de confirmación — puede ser normal
    logger.debug("[Base] Sin diálogo de confirmación — continuando.")


def verificar_resultado(driver, timeout=T_SAVE):
    """
    Espera el growl de resultado del ERP.
    Retorna (True, mensaje) o (False, mensaje).
    """
    fin = time.time() + timeout
    while time.time() < fin:
        # Éxito
        for xpath in MSG_EXITO_XPATHS:
            try:
                el = driver.find_element(By.XPATH, xpath)
                if el.is_displayed():
                    return True, el.text.strip() or "Guardado exitosamente"
            except Exception:
                pass
        # Error
        for xpath in MSG_ERROR_XPATHS:
            try:
                el = driver.find_element(By.XPATH, xpath)
                if el.is_displayed() and el.text.strip():
                    return False, f"ERP error: {el.text.strip()}"
            except Exception:
                pass
        time.sleep(0.5)

    # Fallback: si el campo se limpió = formulario reiniciado = éxito
    try:
        campo = driver.find_element(By.ID, COD_ANTIGUO_ID)
        if not campo.get_attribute("value"):
            return True, "Guardado (formulario reiniciado)"
    except Exception:
        pass

    return False, f"Sin confirmación del ERP tras {timeout}s"


# ══════════════════════════════════════════════════════════════
#  NAVEGACIÓN POR MENÚ — Extraída de menu_navegacion.py del proyecto
#  El ERP NO acepta URLs directas — todo debe ir por el menú.
# ══════════════════════════════════════════════════════════════

def _cerrar_menu_si_abierto(driver, timeout=3):
    """Cierra el menú si está abierto para garantizar estado limpio."""
    try:
        WebDriverWait(driver, timeout).until(
            EC.visibility_of_element_located((By.ID, MENU_ING))
        )
        btn = driver.find_element(By.ID, MENU_BTN)
        driver.execute_script("arguments[0].click();", btn)
        time.sleep(1.0)
        logger.debug("[Menú] Menú cerrado.")
    except Exception:
        pass  # Ya estaba cerrado


def _abrir_menu(driver, timeout=T_PAGE):
    """Abre el menú hamburguesa y espera que Ingeniería sea visible."""
    wait = WebDriverWait(driver, timeout)
    # Si ya está abierto, no hacer nada
    try:
        WebDriverWait(driver, 3).until(
            EC.visibility_of_element_located((By.ID, MENU_ING))
        )
        logger.debug("[Menú] Ya estaba abierto.")
        return
    except TimeoutException:
        pass

    try:
        btn = wait.until(EC.element_to_be_clickable((By.ID, MENU_BTN)))
        driver.execute_script("arguments[0].click();", btn)
        wait.until(EC.visibility_of_element_located((By.ID, MENU_ING)))
        time.sleep(0.5)
        logger.debug("[Menú] Abierto.")
    except TimeoutException:
        raise RuntimeError(f"Botón hamburguesa no encontrado (ID: {MENU_BTN})")


def _click_menu(driver, item_id, descripcion, timeout=T_ELEMENT):
    """Click en un ítem de menú por su ID."""
    try:
        elem = WebDriverWait(driver, timeout).until(
            EC.element_to_be_clickable((By.ID, item_id))
        )
        try:
            enlace = elem.find_element(By.TAG_NAME, "a")
            driver.execute_script("arguments[0].click();", enlace)
        except Exception:
            driver.execute_script("arguments[0].click();", elem)
        logger.debug(f"[Menú] Click: {descripcion} ({item_id})")
    except TimeoutException:
        raise RuntimeError(f"Ítem de menú no encontrado: {descripcion!r} (ID: {item_id})")


def _hover_click_menu(driver, item_id, descripcion, timeout=T_ELEMENT):
    """Hover + click en un submenú (necesario para submenús que se despliegan)."""
    from selenium.webdriver.common.action_chains import ActionChains
    try:
        elem = WebDriverWait(driver, timeout).until(
            EC.visibility_of_element_located((By.ID, item_id))
        )
        ActionChains(driver).move_to_element(elem).perform()
        time.sleep(0.5)
        try:
            enlace = elem.find_element(By.TAG_NAME, "a")
            driver.execute_script("arguments[0].click();", enlace)
        except Exception:
            driver.execute_script("arguments[0].click();", elem)
        logger.debug(f"[Menú] Hover+Click: {descripcion} ({item_id})")
        time.sleep(1.0)
    except TimeoutException:
        raise RuntimeError(f"Submenú no encontrado: {descripcion!r} (ID: {item_id})")


def _expandir_ingenieria(driver):
    """Expande INGENIERIA solo si no está ya expandida."""
    try:
        WebDriverWait(driver, 2).until(
            EC.visibility_of_element_located((By.ID, MENU_MAT))
        )
        logger.debug("[Menú] INGENIERIA ya expandida.")
        return
    except TimeoutException:
        pass
    _click_menu(driver, MENU_ING, "INGENIERIA")
    time.sleep(0.8)
    logger.debug("[Menú] INGENIERIA expandida.")


# IDs menú Estructura Producto — iguales en todos los perfiles
MENU_STRUCT      = "menu-form:j_idt117_5_0"    # Estructura productos
MENU_STRUCT_ITEM = "menu-form:j_idt117_5_0_0"  # Estructura producto

def navegar_estructura_producto(driver, timeout=T_PAGE):
    """
    Navega a Ingeniería → Estructura productos → Estructura producto.
    Compatible con dos tipos de menú:
      A) Menú hamburguesa (perfil Ingeniería): menu-button → expandir → click
      B) Menú lateral ya abierto (perfil Comercial): click directo en ítem
    Ancla de confirmación: TblEstructuraProductoForm:regStrCodAntiguoIni
    """
    logger.info("[Menú] Navegando → Estructura producto")

    # Detectar si ya estamos en la página correcta
    try:
        WebDriverWait(driver, 3).until(
            EC.presence_of_element_located((By.ID, COD_ANTIGUO_ID))
        )
        logger.info("[Menú] ✔ Ya en Estructura producto.")
        return
    except TimeoutException:
        pass

    # Intentar click directo en el ítem (menú lateral ya visible)
    try:
        item = WebDriverWait(driver, 5).until(
            EC.element_to_be_clickable((By.ID, MENU_STRUCT_ITEM))
        )
        # Verificar que sea visible (menú lateral abierto)
        if item.is_displayed():
            try:
                enlace = item.find_element(By.TAG_NAME, "a")
                driver.execute_script("arguments[0].click();", enlace)
            except Exception:
                driver.execute_script("arguments[0].click();", item)
            logger.info("[Menú] Click directo en Estructura producto (menú lateral).")
            esperar_pagina(driver, ancla_id=COD_ANTIGUO_ID, timeout=timeout + 15)
            logger.info("[Menú] ✔ Estructura producto lista.")
            return
    except TimeoutException:
        pass

    # Fallback: flujo hamburguesa (perfil ingeniería)
    logger.info("[Menú] Usando flujo hamburguesa…")
    _cerrar_menu_si_abierto(driver)
    _abrir_menu(driver, timeout)
    _expandir_ingenieria(driver)
    time.sleep(1.5)

    # Expandir "Estructura productos" si no está expandido
    try:
        WebDriverWait(driver, 3).until(
            EC.visibility_of_element_located((By.ID, MENU_STRUCT_ITEM))
        )
    except TimeoutException:
        _hover_click_menu(driver, MENU_STRUCT, "Estructura productos", timeout)
        time.sleep(0.8)

    _click_menu(driver, MENU_STRUCT_ITEM, "Estructura producto", timeout)
    logger.info("[Menú] Esperando que Estructura producto cargue…")
    esperar_pagina(driver, ancla_id=COD_ANTIGUO_ID, timeout=timeout + 15)
    logger.info("[Menú] ✔ Estructura producto lista.")


def navegar_variables_materiales(driver, timeout=T_PAGE):
    """
    Navega a Ingeniería → Materiales → Variables de materiales.
    Ruta: menu-button → j_idt117_5 → j_idt117_5_2 → j_idt117_5_2_2
    Ancla de confirmación: campo búsqueda rccStrCodAntiguo
    """
    logger.info("[Menú] Navegando → Variables de materiales")
    _cerrar_menu_si_abierto(driver)
    _abrir_menu(driver, timeout)
    _expandir_ingenieria(driver)
    time.sleep(1.5)
    _hover_click_menu(driver, MENU_MAT,  "Materiales",             timeout)
    time.sleep(0.8)
    _click_menu(driver,       MENU_VARS, "Variables de materiales", timeout)
    logger.info("[Menú] Esperando que Variables de materiales cargue…")
    esperar_pagina(driver, ancla_id=VAR_BUSQUEDA_ID, timeout=timeout + 15)
    logger.info("[Menú] ✔ Variables de materiales lista.")




# ══════════════════════════════════════════════════════════════
#  DROPDOWN SUBAREA — XPath dinámico (j_idt varía por sesión)
#
#  Los IDs como j_idt297, j_idt298, j_idt217, j_idt218 son
#  generados por PrimeFaces y CAMBIAN entre sesiones/reinicios.
#  NO se pueden hardcodear.
#
#  Solución: localizar el <label> con class ui-selectonemenu-label
#  dentro del contexto de la fila N, y filtrar por el que NO sea
#  el dropdown de Área (que es el primero de la fila).
# ══════════════════════════════════════════════════════════════

def encontrar_dropdown_subarea_mp(driver, idx_fila: int, timeout=T_DROPDOWN):
    """
    Encuentra el dropdown Subarea en la fila N del tab MATERIA PRIMA.
    
    En cada fila hay DOS dropdowns (Área y Subarea).
    Subarea es el SEGUNDO <label> con class ui-selectonemenu-label
    dentro del contexto idMateriaPrimaEp:{N}
    
    Returns: (label_element, label_id) o lanza TimeoutException
    """
    # XPath: todos los labels selectonemenu dentro de la fila N de MP
    xpath = (
        f"//label[contains(@id,'idMateriaPrimaEp:{idx_fila}:') "
        f"and contains(@class,'ui-selectonemenu-label')]"
    )
    
    labels = WebDriverWait(driver, timeout).until(
        lambda d: d.find_elements(By.XPATH, xpath)
    )
    
    if not labels:
        raise TimeoutException(
            f"No se encontraron dropdowns en fila {idx_fila} de MATERIA PRIMA"
        )
    
    # Subarea es el SEGUNDO dropdown de la fila (index 1)
    # El primero (index 0) es Área
    if len(labels) >= 2:
        subarea_label = labels[1]
    else:
        # Solo hay uno — asumimos que es Subarea
        subarea_label = labels[0]
    
    label_id = subarea_label.get_attribute("id")
    logger.debug(
        f"[Dropdown] MP fila {idx_fila}: Subarea label ID = {label_id!r} "
        f"valor = {subarea_label.text.strip()!r}"
    )
    return subarea_label, label_id


def encontrar_dropdown_subarea_comp(driver, idx_fila: int, timeout=T_DROPDOWN):
    """
    Encuentra el dropdown Subarea en la fila N del tab COMPONENTES.
    
    Misma lógica: Subarea es el SEGUNDO dropdown de la fila.
    
    Returns: (label_element, label_id) o lanza TimeoutException
    """
    xpath = (
        f"//label[contains(@id,'idComponentesEp:{idx_fila}:') "
        f"and contains(@class,'ui-selectonemenu-label')]"
    )
    
    labels = WebDriverWait(driver, timeout).until(
        lambda d: d.find_elements(By.XPATH, xpath)
    )
    
    if not labels:
        raise TimeoutException(
            f"No se encontraron dropdowns en fila {idx_fila} de COMPONENTES"
        )
    
    if len(labels) >= 2:
        subarea_label = labels[1]
    else:
        subarea_label = labels[0]
    
    label_id = subarea_label.get_attribute("id")
    logger.debug(
        f"[Dropdown] COMP fila {idx_fila}: Subarea label ID = {label_id!r} "
        f"valor = {subarea_label.text.strip()!r}"
    )
    return subarea_label, label_id


def abrir_dropdown_subarea(driver, label_element, label_id, timeout=T_DROPDOWN):
    """
    Abre un dropdown PrimeFaces dado su label element e ID.
    Retorna el valor actual del dropdown.
    """
    valor_actual = label_element.text.strip()
    click_safe(driver, label_element)
    time.sleep(1)
    
    # Derivar panel ID del label ID: reemplazar _label por _panel
    panel_id = label_id.replace("_label", "_panel")
    
    return valor_actual, panel_id



def encontrar_campo_coef(driver, idx_fila: int, timeout=T_ELEMENT):
    """
    Encuentra el campo de Coeficiente o Longitudes en la fila N de MATERIA PRIMA.
    
    El ID contiene j_idt323 o j_idt324 según la sesión — NO es estable.
    
    Estrategia: buscar todos los inputs numéricos de la fila N que NO sean
    el campo de código MP (codigoMp_input) ni desperdicio.
    El campo de coef/longitudes es el input con aria-required="true"
    que acepta valores numéricos.
    
    Returns: (campo_element, tipo) donde tipo es "coef" o "longitudes"
    """
    # Primero verificar si la unidad es METRO — usa campo Longitudes
    unidad = ""
    try:
        unidad_id = BASE_MP.replace("{N}", str(idx_fila)) + "umeStrId"
        el = WebDriverWait(driver, 5).until(
            EC.visibility_of_element_located((By.ID, unidad_id))
        )
        unidad = el.text.strip().upper()
    except Exception:
        pass

    # XPath: inputs numéricos en la fila N (excluir codigoMp_input y j_idt_desperdicio)
    # El campo coef/longitud tiene aria-required="true" y type="text"
    xpath_coef = (
        f"//input[contains(@id,'idMateriaPrimaEp:{idx_fila}:') "
        f"and contains(@id,'_input') "
        f"and @aria-required='true' "
        f"and not(contains(@id,'codigoMp')) "
        f"and not(contains(@id,'Longitud')) "
        f"and @type='text']"
    )
    xpath_long = (
        f"//input[contains(@id,'idMateriaPrimaEp:{idx_fila}:') "
        f"and contains(@id,'LongitudDes_input')]"
    )

    # Si es METRO → intentar campo Longitudes primero
    if unidad in ("METRO", "M"):
        try:
            campo = WebDriverWait(driver, 5).until(
                EC.element_to_be_clickable((By.XPATH, xpath_long))
            )
            logger.debug(f"[Base] Campo Longitudes encontrado fila {idx_fila}")
            return campo, "longitudes"
        except TimeoutException:
            pass

    # Intentar campo Coef (aria-required=true, input numérico)
    try:
        campos = driver.find_elements(By.XPATH, xpath_coef)
        if campos:
            logger.debug(
                f"[Base] Campo Coef encontrado fila {idx_fila}: "
                f"{campos[0].get_attribute('id')!r}"
            )
            return campos[0], "coef"
    except Exception:
        pass

    # Fallback: cualquier input numérico de la fila que no sea código
    xpath_any = (
        f"//input[contains(@id,'idMateriaPrimaEp:{idx_fila}:') "
        f"and contains(@id,'_input') "
        f"and not(contains(@id,'codigoMp'))]"
    )
    try:
        campos = driver.find_elements(By.XPATH, xpath_any)
        # Filtrar: tomar el que tenga ID más largo (suele ser el coef)
        if campos:
            campo = sorted(campos, key=lambda c: len(c.get_attribute("id") or ""))[-1]
            logger.debug(
                f"[Base] Campo coef por fallback fila {idx_fila}: "
                f"{campo.get_attribute('id')!r}"
            )
            return campo, "coef"
    except Exception:
        pass

    raise TimeoutException(
        f"No se encontró campo Coef/Longitudes en fila {idx_fila} de MATERIA PRIMA"
    )

# ══════════════════════════════════════════════════════════════
#  CIERRE DE SESIÓN LIMPIO
#  SIEMPRE usar esto antes de cerrar el navegador.
#  Si se cierra Chrome sin cerrar sesión, Integra bloquea
#  la cuenta durante 10 minutos.
# ══════════════════════════════════════════════════════════════

def cerrar_sesion(driver, timeout=T_ELEMENT):
    """
    Cierra sesión en Integra ANTES de cerrar Chrome.
    Hace clic en el botón de cerrar sesión [stackform:btn_cerrar_sesion].
    Si falla por cualquier razón, lo logea pero no lanza excepción.
    """
    try:
        logger.info("[Sesión] Cerrando sesión en Integra…")

        # Intentar click directo por ID
        try:
            btn = WebDriverWait(driver, timeout).until(
                EC.element_to_be_clickable((By.ID, BTN_CERRAR_SESION))
            )
            click_safe(driver, btn)
            time.sleep(2)
            logger.info("[Sesión] ✔ Sesión cerrada correctamente.")
            return True
        except TimeoutException:
            pass

        # Fallback: ejecutar el onclick via JavaScript
        try:
            driver.execute_script(
                "PrimeFaces.ab({s:'stackform:btn_cerrar_sesion',"
                "f:'stackform'});"
            )
            time.sleep(2)
            logger.info("[Sesión] ✔ Sesión cerrada (vía JS).")
            return True
        except Exception:
            pass

        # Fallback final: buscar cualquier botón de sign-out
        try:
            btn = driver.find_element(
                By.XPATH,
                "//button[contains(@id,'cerrar_sesion') or "
                ".//span[contains(@class,'fa-sign-out')]]"
            )
            click_safe(driver, btn)
            time.sleep(2)
            logger.info("[Sesión] ✔ Sesión cerrada (fallback XPath).")
            return True
        except Exception:
            pass

        logger.warning("[Sesión] ⚠ No se pudo cerrar sesión — botón no encontrado.")
        return False

    except Exception as exc:
        logger.warning(f"[Sesión] ⚠ Error cerrando sesión: {exc}")
        return False


def cerrar_driver_limpio(driver):
    """
    Cierra sesión en Integra y luego cierra Chrome.
    SIEMPRE usar esta función en vez de driver.quit() directo.
    """
    if driver is None:
        return
    try:
        cerrar_sesion(driver)
    except Exception:
        pass
    try:
        driver.quit()
        logger.info("[Driver] Chrome cerrado.")
    except Exception:
        pass
