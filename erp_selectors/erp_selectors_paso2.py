# ============================================================
#  erp_selectors/erp_selectors_paso2.py
#  Selectores exclusivos de la página de Estructura de Producto
# ============================================================

URL_PASO2 = "http://192.168.5.26:8080/PRO83/faces/Interno/Vista/Ing/estructuraproducto.xhtml"

# ── Campo Código Antiguo ─────────────────────────────────────
COD_ANTIGUO_INPUT_ID = "TblEstructuraProductoForm:regStrCodAntiguoIni"

# ── Dropdown Code128 ─────────────────────────────────────────
CODBAR_TRIGGER_ID      = "TblEstructuraProductoForm:tcbStrId"
CODBAR_OPCION_XPATH    = "//li[@data-label='Code128']"
CODBAR_OPCION_ID_XPATH = "//*[@id='TblEstructuraProductoForm:tcbStrId_2']"

# ── Dropdown Línea (valor fijo: MÉDICO / value=13) ───────────
LINEA_TRIGGER_ID      = "TblEstructuraProductoForm:lisNumId"
LINEA_OPCION_XPATH    = "//li[@data-label='MEDICAL' or @data-label='MÉDICO']"
LINEA_OPCION_ID_XPATH = "//*[@id='TblEstructuraProductoForm:lisNumId_1']"

# ── Dropdown Sublínea (varía por fila del Excel) ─────────────
SUBLINEA_TRIGGER_ID = "TblEstructuraProductoForm:sllNumId"
# El XPath de la opción se construye dinámicamente con el valor del Excel:
# f"//li[normalize-space(@data-label)='{sublinea}']"

# ── Botón Familia (abre picklist) ────────────────────────────
BTN_FAMILIA_ID = "TblEstructuraProductoForm:familiasBtn"

# ── Picklist Familia ─────────────────────────────────────────
# Panel del picklist (para esperar que esté visible)
PICKLIST_PANEL_XPATH   = "//*[contains(@class,'ui-picklist')]"
# Lista SOURCE (columna izquierda — disponibles)
PICKLIST_SOURCE_XPATH  = "//ul[contains(@class,'ui-picklist-source')]"
# Ítem en la lista source (se construye dinámicamente con el valor del Excel):
# f"//ul[contains(@class,'ui-picklist-source')]//li[@data-item-label='{familia}']"

# ── Botón Cerrar picklist ────────────────────────────────────
BTN_CERRAR_XPATH  = "//span[contains(@class,'ui-button-text') and normalize-space()='Cerrar']"
BTN_CERRAR_XPATH2 = "//button[.//span[normalize-space()='Cerrar']]"

# ── Botón Guardar ────────────────────────────────────────────
BTN_GUARDAR_XPATH  = "//span[contains(@class,'ui-button-text') and normalize-space()='Guardar']"
BTN_GUARDAR_XPATH2 = "//button[.//span[normalize-space()='Guardar']]"

# ── Mensajes de confirmación del ERP ────────────────────────
MSG_EXITO_XPATH = "//*[contains(@class,'ui-growl-message') and (contains(.,'exitosamente') or contains(.,'satisfactoriamente'))]"
MSG_ERROR_XPATH = "//*[contains(@class,'ui-growl-message-error')]"
MSG_ERROR_XPATH2= "//*[contains(@class,'ui-messages-error') or contains(@class,'ui-message-error')]"
