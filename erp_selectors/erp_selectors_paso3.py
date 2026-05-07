# ============================================================
#  erp_selectors/erp_selectors_paso3.py
#  Selectores exclusivos del Paso 3: tab "MATERIA PRIMA"
#  en la página de Estructura de Producto.
#
#  NOTA: Los IDs j_idt* son dinamicos y pueden cambiar entre
#  versiones del servidor o PCs. Actualizar aqui si es necesario.
#  PC original:  j_idt356, j_idt297, j_idt320, j_idt323
#  PC nueva:     j_idt357, j_idt298, j_idt321, j_idt324
#  Para identificar el ID correcto: inspeccionar el HTML del ERP
#  y buscar el elemento correspondiente.
# ============================================================

# ── Tab MATERIA PRIMA ────────────────────────────────────────
TAB_MATERIA_PRIMA_XPATH = (
    "//li[contains(@class,'ui-tabs-header')]"
    "[.//a[contains(@href,'idTabIngMateriaPrima')]]"
)

# ── Botón "+" para agregar nueva fila de Materia Prima ───────
BTN_AGREGAR_MP_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:j_idt357"
)

# ── Dropdown "Subarea" ───────────────────────────────────────
SUBAREA_LABEL_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:0:j_idt298_label"
)
SUBAREA_PANEL_XPATH = (
    "//div[contains(@id,'idMateriaPrimaEp:0:j_idt298_panel')]"
    "[contains(@class,'ui-selectonemenu-panel')]"
)
SUBAREA_OPCION_XPATH = (
    "//div[contains(@id,'idMateriaPrimaEp:0:j_idt298_panel')]"
    "//li[normalize-space(@data-label)='{subarea}' "
    "or normalize-space(.)='{subarea}']"
)

# ── Autocomplete "Código de MP" ──────────────────────────────
AUTOCOMPLETE_MP_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:0:codigoMp_input"
)
AUTOCOMPLETE_PANEL_XPATH = (
    "//ul[contains(@id,'codigoMp_panel') "
    "or contains(@class,'ui-autocomplete-items')]"
)
AUTOCOMPLETE_ITEMS_XPATH = (
    "//ul[contains(@id,'codigoMp_panel') "
    "or contains(@class,'ui-autocomplete-items')]"
    "//li[contains(@class,'ui-autocomplete-item')]"
)

# ── Campo "Porcentaje de desperdicio" ────────────────────────
DESPERDICIO_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:0:j_idt321_input"
)

# ── Campo "Coef" ─────────────────────────────────────────────
COEF_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:0:j_idt324_input"
)

# ── Botón Guardar ─────────────────────────────────────────────
BTN_GUARDAR_ID   = "TblEstructuraProductoForm:btn_guardar"
BTN_CONFIRMAR_ID = "TblEstructuraProductoForm:yesBut"

# ── Mensajes growl del ERP ───────────────────────────────────
MSG_EXITO_XPATH  = "//*[contains(@class,'ui-growl-message') and (contains(.,'exitosamente') or contains(.,'satisfactoriamente'))]"
MSG_ERROR_XPATH  = "//*[contains(@class,'ui-growl-message-error')]"
MSG_ERROR_XPATH2 = "//*[contains(@class,'ui-messages-error') or contains(@class,'ui-message-error')]"

# ── Campo Código Antiguo ──────────────────────────────────────
COD_ANTIGUO_INPUT_ID = "TblEstructuraProductoForm:regStrCodAntiguoIni"

# ── Unidad de medida ──────────────────────────────────────────
UNIDAD_MEDIDA_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:0:umeStrId"
)

# ── Campo Longitudes ──────────────────────────────────────────
LONGITUD_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idMateriaPrimaEp:0:mepNumLongitudDes_input"
)
