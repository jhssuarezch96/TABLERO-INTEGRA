# ============================================================
#  erp_selectors/erp_selectors.py
#  Único lugar donde viven los selectores del ERP.
# ============================================================

# ── Campos del formulario ────────────────────────────────────
DESCRIPCION_ID = "TblRegistroCreateForm:regStrDescripcion"
COD_ANTIGUO_ID = "TblRegistroCreateForm:regStrCodAntiguo"

# ── Dropdown "Tipo Registro" (PrimeFaces, NO es <select>) ────
TIPO_REGISTRO_TRIGGER_ID    = "TblRegistroCreateForm:tirStrAbrev"
TIPO_REGISTRO_OPCION_XPATH  = "//li[@data-label='PRODUCTO EN PROCESO']"
TIPO_REGISTRO_OPCION_ID_XPATH = "//*[@id='TblRegistroCreateForm:tirStrAbrev_2']"

# ── Botones ──────────────────────────────────────────────────
BTN_CREAR_XPATH   = "//button[contains(., 'Crear')]"
BTN_GUARDAR_XPATH = "//button[contains(., 'Guardar')]"

# ── Formulario ───────────────────────────────────────────────
FORM_CONTAINER_ID = "TblRegistroCreateForm"

# ── Mensajes del ERP tras guardar ───────────────────────────
# Ajustar según lo que muestre el ERP real (toast, growl, div de error)
MSG_EXITO_XPATH  = "//*[contains(@class,'ui-growl-message') and contains(.,'exitosamente')]"
MSG_ERROR_XPATH  = "//*[contains(@class,'ui-growl-message') and contains(@class,'ui-growl-message-error')]"
MSG_ERROR_XPATH2 = "//*[contains(@class,'ui-messages-error') or contains(@class,'ui-message-error')]"

# ── Diálogo de confirmación ("¿Desea guardar?") ─────────────
# PrimeFaces p:confirmDialog — múltiples selectores por robustez
BTN_CONFIRMAR_SI_XPATH  = "//button[contains(., 'Si') or contains(., 'Sí') or contains(., 'SI')]"
BTN_CONFIRMAR_SI_XPATH2 = "//*[contains(@class,'ui-confirmdialog-yes')]"
BTN_CONFIRMAR_SI_XPATH3 = "//div[contains(@class,'ui-dialog')]//button[contains(.,'Si') or contains(.,'Sí')]"

# ── Manejo de registro duplicado (Paso 1) ────────────────────
MSG_DUPLICADO_XPATH = (
    "//*[contains(@class,'ui-growl-message') and "
    "contains(.,'Ya existe Código antiguo')]"
)
BTN_CANCELAR_ID    = "TblRegistroCreateForm:btn_salir"
BTN_CANCELAR_SI_ID = "TblRegistroListForm:yesBut"
