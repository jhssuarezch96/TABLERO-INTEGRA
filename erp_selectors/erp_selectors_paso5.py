# ============================================================
#  erp_selectors/erp_selectors_paso5.py
#  Selectores para el Paso 5: asignación de componentes y MP
#  en la página estructuraproducto.xhtml
# ============================================================

# ── Tab COMPONENTES ──────────────────────────────────────────
TAB_COMPONENTES_XPATH = (
    "//li[contains(@class,'ui-tabs-header') and @data-index='0']"
    "[.//a[contains(@href,'idTabIngComponentes')]]"
)

# ── Botón "+" COMPONENTES ────────────────────────────────────
BTN_AGREGAR_COMP_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:btn_agregar"
)

# ── Dropdown Subarea COMPONENTES (índice fila 0) ─────────────
COMP_SUBAREA_LABEL_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:0:j_idt217_label"
)
COMP_SUBAREA_PANEL_XPATH = (
    "//div[contains(@id,'idComponentesEp:0:j_idt217_panel')]"
    "[contains(@class,'ui-selectonemenu-panel')]"
)
COMP_SUBAREA_OPCION_XPATH = (
    "//div[contains(@id,'idComponentesEp:0:j_idt217_panel')]"
    "//li[normalize-space(@data-label)='{subarea}' "
    "or normalize-space(.)='{subarea}']"
)

# ── Autocomplete código pieza COMPONENTES (índice fila 0) ────
COMP_CODIGO_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:0:codigoPt_input"
)
COMP_AUTOCOMPLETE_PANEL_XPATH = (
    "//ul[contains(@id,'codigoPt_panel') "
    "or contains(@class,'ui-autocomplete-items')]"
)
COMP_AUTOCOMPLETE_ITEMS_XPATH = (
    "//ul[contains(@id,'codigoPt_panel') "
    "or contains(@class,'ui-autocomplete-items')]"
    "//li[contains(@class,'ui-autocomplete-item')]"
)

# ── Campo Coef COMPONENTES (índice fila 0) ───────────────────
COMP_COEF_INPUT_ID = (
    "TblEstructuraProductoForm:tabEstructuraProducto"
    ":tabEstructuraProductoIng:idComponentesEp:0:j_idt233_input"
)

# ── Tab MATERIA PRIMA (ya conocido del Paso 3) ───────────────
TAB_MATERIA_PRIMA_XPATH = (
    "//li[contains(@class,'ui-tabs-header') and @data-index='1']"
    "[.//a[contains(@href,'idTabIngMateriaPrima')]]"
)

# ── Selectores MP — reutilizados del Paso 3 ──────────────────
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

# ── Mapa Transforma → Subarea ERP ────────────────────────────
# Columna K "Transforma" del Excel → nombre exacto en el dropdown
TRANSFORMA_SUBAREA_MAP = {
    "SOLD": "Soldadura",
    "ENSA": "Ensamble",
    "PINT": "Pintura",
    "EMPQ": "Empaque",
    "DSGR": "Diseño grafico",
}
