# MAPA COMPLETO — RUTAS, BOTONES Y CORRECCIONES
## Bot Integra + Comparador ERP

---

## 1. INFRAESTRUCTURA EXISTENTE

### Archivos del proyecto
```
COMPARADOR EP\
  ├── .env                          ← Credenciales y URLs
  ├── lanzador.py                   ← GUI comparador + botón corrección
  ├── formulario_corrector.py       ← Selenium: interacción con Integra
  ├── procesador_corrector.py       ← Orquestador de correcciones
  ├── erp_comparador.py             ← Comparador standalone anterior
  └── requirements.txt

Bot Integra\
  ├── config/settings.py            ← Lee .env
  ├── core/
  │   ├── navegador.py              ← crear_driver(), cerrar_driver()
  │   ├── login.py                  ← hacer_login()
  │   ├── menu_navegacion.py        ← navegar_a_*()
  │   ├── formulario_paso3.py       ← Tab Materia Prima (agregar MP)
  │   ├── formulario_paso4.py       ← Crear registro + Estructura
  │   ├── formulario_paso5.py       ← Componentes + MP avanzado
  │   └── procesador_corrector.py   ← Corrector (copia en raíz)
  ├── erp_selectors/
  │   ├── erp_selectors.py          ← Paso 1: Crear registro
  │   ├── erp_selectors_paso2.py    ← Paso 2: Estructura producto
  │   ├── erp_selectors_paso3.py    ← Paso 3: Materia Prima
  │   ├── erp_selectors_paso4.py    ← Paso 4: Tipo dinámico + Despacha
  │   └── erp_selectors_paso5.py    ← Paso 5: Componentes
  └── utils/helpers.py              ← esperar_elemento, scroll, etc.
```

---

## 2. RUTAS DEL ERP Y SUS IDs DE MENÚ

| Módulo | Ruta en Integra | IDs de menú |
|--------|----------------|-------------|
| Crear registro | Ingeniería → Materiales → Crear registro | `j_idt117_5` → `j_idt117_5_2` → `j_idt117_5_2_0` |
| Estructura de Producto | Ingeniería → Estructura productos → Estructura producto | `j_idt117_5` → `j_idt117_5_4` → `j_idt117_5_4_0` |
| Variables de Materiales | Ingeniería → Materiales → Variables de materiales | `j_idt117_5` → `j_idt117_5_2` → `j_idt117_5_2_2` |

### URLs directas
```
URL_LOGIN  = http://192.168.5.26:8080/PRO83/
URL_PASO1  = http://192.168.5.26:8080/PRO83/faces/Interno/Vista/Ing/registro.xhtml
URL_PASO2  = http://192.168.5.26:8080/PRO83/faces/Interno/Vista/Ing/estructuraproducto.xhtml
```

---

## 3. SELECTORES CLAVE POR MÓDULO

### Módulo: Estructura de Producto (Paso 2/3/5)
```
Campo búsqueda Padre:   TblEstructuraProductoForm:regStrCodAntiguoIni
Tab Materia Prima:      data-index="1" → href idTabIngMateriaPrima
Tab Componentes:        data-index="0" → href idTabIngComponentes
Botón + MP:             TblEstructuraProductoForm:...idMateriaPrimaEp:j_idt356
Botón + Componente:     TblEstructuraProductoForm:...idComponentesEp:btn_agregar
Botón Guardar:          TblEstructuraProductoForm:btn_guardar
Botón Confirmar Sí:     TblEstructuraProductoForm:yesBut

Por fila N (dinámico):
  MP código antiguo:    ...idMateriaPrimaEp:N:regStrCodAntiguo  (span)
  MP autocomplete:      ...idMateriaPrimaEp:N:codigoMp_input
  MP Subarea label:     ...idMateriaPrimaEp:N:j_idt297_label
  MP Subarea panel:     ...idMateriaPrimaEp:N:j_idt297_panel
  MP Sección label:     ...idMateriaPrimaEp:N:j_idt298_label  ← VARIABLE por sesión
  MP Coef:              ...idMateriaPrimaEp:N:j_idt323_input
  MP Longitudes:        ...idMateriaPrimaEp:N:mepNumLongitudDes_input
  MP Unidad medida:     ...idMateriaPrimaEp:N:umeStrId
  Comp código:          ...idComponentesEp:N:codigoPt_input
  Comp Subarea label:   ...idComponentesEp:N:j_idt217_label
  Comp Coef:            ...idComponentesEp:N:j_idt233_input
```

### Módulo: Variables de Materiales (Unidad de medida)
```
Campo búsqueda MP:      TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:rccStrCodAntiguo
Tabla resultados:       TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:listaRegistroCentroCostos_data
Unidad medida label:    TblRegistroCentroCostoForm:tabRegistro:umeStrId_label
Unidad medida panel:    TblRegistroCentroCostoForm:tabRegistro:umeStrId_panel
Grupo MP label:         TblRegistroCentroCostoForm:tabRegistro:gmpNumId_label
```

### Login
```
Campo usuario:          frmContent:txt_usuario
Campo password:         frmContent:txt_password
Botón ingresar:         frmContent:btn_ingresar
Botón cerrar sesión:    stackform:btn_cerrar_sesion
Menú hamburguesa:       menu-button
```

---

## 4. MAPA ERROR → CORRECCIÓN → MÓDULO → PASO A PASO

### ERROR 1 — Est. UD = ERROR o VACÍA
**Módulo:** Variables de Materiales
**Paso a paso:**
```
1. Navegar → Ingeniería → Materiales → Variables de materiales
2. Buscar MP por Código antiguo [rccStrCodAntiguo] + Enter
3. Navegar páginas hasta encontrar coincidencia EXACTA en col "Código antiguo"
4. Clic en la fila → se abre el registro
5. Clic en "Editar"
6. Cambiar dropdown Unidad medida [umeStrId_label]
   - KG/Kg  → KILOGRAMO
   - UND    → UNIDAD
   - M      → METRO
   - JGO    → JUEGO
   - PAR    → PAR
7. Guardar
```
**Estado corrector:** ✅ IMPLEMENTADO en `formulario_corrector.py`

---

### ERROR 2 — Est. Proceso = ERROR (Sección incorrecta)
**Módulo:** Estructura de Producto → Tab Materia Prima
**Paso a paso:**
```
1. Navegar a URL_PASO2 directamente
2. Buscar Padre por Código antiguo [regStrCodAntiguoIni] + Enter
3. Clic en tab MATERIA PRIMA (data-index=1)
4. En la tabla, encontrar la fila cuyo span ...regStrCodAntiguo == código MP
5. La fila siempre está en modo edición (NO hay botón Editar)
6. Localizar dropdown Sección de esa fila N:
   XPath: //label[contains(@id,'idMateriaPrimaEp:N:') and contains(@id,'_label') and contains(@class,'ui-selectonemenu-label')]
   ⚠ El segmento j_idt298 varía por sesión — usar XPath, no ID completo
7. Clic en el dropdown → seleccionar valor correcto del SIM
8. Clic en Guardar [btn_guardar] → Confirmar Sí [yesBut]
9. Verificar growl de éxito
```
**Estado corrector:** ✅ IMPLEMENTADO en `formulario_corrector.py`

---

### ERROR 3 — Est. Coef = ERROR
**Módulo:** Estructura de Producto → Tab Materia Prima
**Paso a paso:**
```
1. Navegar a URL_PASO2
2. Buscar Padre [regStrCodAntiguoIni] + Enter
3. Clic en tab MATERIA PRIMA (data-index=1)
4. Encontrar fila N de la MP
5. La fila siempre está en modo edición
6. Localizar campo Coef de la fila N:
   ID: ...idMateriaPrimaEp:N:j_idt323_input
   (si unidad = M → campo Longitudes: ...idMateriaPrimaEp:N:mepNumLongitudDes_input)
7. Limpiar campo y escribir valor correcto del SIM (col J)
8. Tab para confirmar
9. Guardar [btn_guardar] → Confirmar Sí [yesBut]
```
**Estado corrector:** ⏳ PENDIENTE — selectors ya mapeados en erp_selectors_paso3.py

---

### ERROR 4 — Est. Trans = ERROR (Transforma/Sección siguiente)
**Módulo:** Estructura de Producto → Tab Materia Prima
**Paso a paso:**
```
(Mismo módulo que Sección — mismo tab, misma fila)
1-4. Igual que Error 2
5. La fila siempre está en modo edición
6. Localizar dropdown Subarea/Transforma de la fila N:
   XPath: //label[contains(@id,'idMateriaPrimaEp:N:j_idt297_label')]
   (j_idt297 = Subarea, j_idt298 = Sección — son campos distintos)
7. Seleccionar valor correcto del SIM (col F)
8. Guardar → Confirmar Sí
```
**Estado corrector:** ⏳ PENDIENTE — necesita confirmar si Transforma == Subarea o es campo separado

---

### ERROR 5 — Est. MP = FALTA EN INTEGRA
**Módulo:** Estructura de Producto → Tab Materia Prima → Agregar nueva fila
**Paso a paso:**
```
1. Navegar a URL_PASO2
2. Buscar Padre [regStrCodAntiguoIni] + Enter
3. Clic en tab MATERIA PRIMA (data-index=1)
4. Clic en botón "+" [BTN_AGREGAR_MP_ID]
5. Seleccionar Subarea → valor del SIM col K (homologado)
6. Escribir código MP en autocomplete [codigoMp_input]
7. Validar coincidencia EXACTA en sugerencias (parte posterior a " - ")
8. Clic para seleccionar
9. Si unidad ≠ M: escribir 0 en Desperdicio, valor SIM col J en Coef
   Si unidad = M: escribir valor SIM col J en Longitudes
10. Guardar [btn_guardar] → Confirmar Sí [yesBut]
```
**Estado corrector:** ⏳ PENDIENTE — lógica ya existe en formulario_paso3.py, necesita adaptarse

---

## 5. COMANDOS DISPONIBLES (comads.txt)

```bash
# Ejecución normal
python main.py              # Pasos 1+2+3 completos
python main.py --paso 1     # Solo Paso 1: Crear registros
python main.py --paso 2     # Solo Paso 2: Estructura producto
python main.py --paso 3     # Solo Paso 3: Materia Prima
python main_ensa.py         # Pasos 4+5: Ensambles y componentes
python main_ensa.py --paso 5 # Solo Paso 5

# Reprocesar errores
python reprocesar_errores.py --paso 2
python reprocesar_errores.py --paso 3
python reprocesar_errores.py --paso 2 3

# Auditoría
python auditoria.py
python auditoria.py --paso 4
python auditoria.py --paso 5 --producto 730238

# Memoria
python memoria.py --eliminar-rango 7302701101 E-SP425 --paso paso2
```

---

## 6. MÓDULO DE MANDO — DISEÑO PROPUESTO

### Botones y acciones del lanzador unificado

```
┌─────────────────────────────────────────────────┐
│           MÓDULO DE MANDO — INTEGRA ERP         │
├─────────────────────────────────────────────────┤
│  COMPARADOR                                     │
│  [📁 Seleccionar carpeta]                       │
│  [▶ ANALIZAR]  →  genera reporte_errores.xlsx   │
├─────────────────────────────────────────────────┤
│  CORRECCIONES AUTOMÁTICAS (requieren Chrome)    │
│  [🔧 Corregir Sección]     ← Error Proceso      │
│  [🔧 Corregir Unidad]      ← Error UD           │
│  [🔧 Corregir Coeficiente] ← Error Coef   ⏳   │
│  [🔧 Corregir Transforma]  ← Error Trans  ⏳   │
│  [➕ Agregar MPs faltantes] ← Falta en Integra ⏳│
├─────────────────────────────────────────────────┤
│  AUTOMATIZACIÓN BOT INTEGRA                     │
│  [▶ Paso 1] Crear registros                     │
│  [▶ Paso 2] Estructura de producto              │
│  [▶ Paso 3] Materia Prima                       │
│  [▶ Paso 4] Ensambles (main_ensa)               │
│  [▶ Paso 5] Componentes (main_ensa)             │
└─────────────────────────────────────────────────┘
```

### Estado actual de implementación
| Botón | Estado | Módulo |
|-------|--------|--------|
| Analizar | ✅ Funcionando | lanzador.py |
| Corregir Sección | ✅ Implementado | formulario_corrector.py |
| Corregir Unidad | ✅ Implementado | formulario_corrector.py |
| Corregir Coeficiente | ⏳ Pendiente | erp_selectors_paso3 mapeado |
| Corregir Transforma | ⏳ Pendiente | necesita confirmar campo |
| Agregar MPs faltantes | ⏳ Pendiente | formulario_paso3 adaptable |
| Pasos 1-5 Bot | ⏳ Conectar | main.py / main_ensa.py |
