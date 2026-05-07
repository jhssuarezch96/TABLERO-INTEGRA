# ============================================================
#  erp_selectors/erp_selectors_paso4.py
#  Selectores adicionales para el Paso 4.
#
#  El Paso 4 reutiliza selectores de:
#    - erp_selectors.py       (Paso 1: Tipo registro, Guardar, etc.)
#    - erp_selectors_paso2.py (Paso 2: Sublínea, Familia, Guardar)
#
#  Este archivo agrega SOLO lo nuevo:
#    - Tipo registro dinámico (cualquier opción, no solo PP)
#    - Checkbox Despacha
# ============================================================

# ── Tipo de Registro — selector dinámico ─────────────────────
# El trigger es el mismo de erp_selectors.py
# La opción se construye dinámicamente con el valor del Excel:
# TIPO_OPCION_XPATH.format(tipo=valor)
TIPO_OPCION_XPATH = "//li[@data-label='{tipo}']"

# IDs fijos por posición para fallback (PP=2, PT=3, MP=1)
TIPO_OPCION_MP_ID = "TblRegistroCreateForm:tirStrAbrev_1"
TIPO_OPCION_PP_ID = "TblRegistroCreateForm:tirStrAbrev_2"
TIPO_OPCION_PT_ID = "TblRegistroCreateForm:tirStrAbrev_3"

TIPO_ID_MAP = {
    "MATERIA PRIMA":       TIPO_OPCION_MP_ID,
    "PRODUCTO EN PROCESO": TIPO_OPCION_PP_ID,
    "PRODUCTO TERMINADO":  TIPO_OPCION_PT_ID,
}

# ── Checkbox Despacha ─────────────────────────────────────────
# El checkbox cambia de NO a SI con un click.
# Por defecto el ERP lo deja en NO — solo clickear si el Excel dice SI.
DESPACHA_CHECKBOX_ID = "TblEstructuraProductoForm:j_idt167_input"

# Label visible del checkbox (para verificar estado actual)
DESPACHA_LABEL_XPATH = (
    "//label[@for='TblEstructuraProductoForm:j_idt167_input' "
    "or contains(@id,'j_idt167')]"
)
