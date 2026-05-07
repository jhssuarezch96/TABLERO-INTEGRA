# MANUAL DE CORRECCIONES ERP
## SIM → Integra (Nuevo ERP)
### Documento de referencia para automatización

---

## HOMOLOGACIÓN DE COLUMNAS

| Campo | Col SIM | Col Integra | Descripción |
|-------|---------|-------------|-------------|
| Padre (referencia principal) | C | D | Código del producto padre — clave de búsqueda |
| Código MP | D | F | Código de materia prima |
| Proceso Pieza | K | L | Proceso asignado a la pieza |
| Proceso Subproducto | F | K | Proceso del subproducto |
| Unidad de piezas | H | N | Unidad de medida |
| Número de piezas | G | O | Cantidad de piezas |
| Coeficiente Total | J | Q | Coeficiente de consumo total |

---

## REGLA FUNDAMENTAL

**El SIM es la fuente de verdad. No se modifica nunca.**
**Integra debe replicar exactamente los valores del SIM.**
**Todas las correcciones se hacen en Integra.**

---

## RUTA DE NAVEGACIÓN EN INTEGRA

```
1. Abrir menú desplegable principal
2. Ingeniería
3. Materiales
4. Configuración de Materiales → Variables de materiales
   [menu-form:j_idt117_5_2_2]
5. Campo de búsqueda por Código Antiguo:
   [TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:rccStrCodAntiguo]
6. Buscar con Enter → aparece listado de resultados
7. Seleccionar fila donde "Código antiguo" coincida EXACTAMENTE con el código del SIM
   [listaRegistroCentroCostos_data → columna "Código antiguo"]
   ⚠ Puede haber múltiples páginas — navegar hasta encontrar coincidencia exacta
8. Se abre módulo de configuración
9. Clic en botón "Editar"
   [ui-button-text: "Editar"]
10. Modificar los campos necesarios (ver errores abajo)
11. Guardar
```

---

## CLASIFICADOR DE GRUPOS (Error: Grupo mal asignado)

### Reglas de clasificación por descripción de MP:

| Prioridad | Si la descripción contiene... | Asignar grupo |
|-----------|-------------------------------|---------------|
| 1 | lamina, lámina, chapa, platina, cold rolled, hot rolled, plancha | **1 - LAMINAS** |
| 2 | tubo, tubería, tuberia | **2 - TUBOS** |
| 3 | tela, vinilo, forro, espuma, foam, cuero, tela bondeada, tela sin bondear | **112 - TAPICERIA** |
| 4 | cualquier otra descripción | **104 - COMPLEMENTOS DE ENSAMBLE** |

### Lista completa de grupos disponibles en Integra:
```
1-LAMINAS  2-TUBOS  3-ACEROS  4-HIERRO  5-ACERO FUNDIDO  6-PLATINAS
7-ALUMINIO  8-ANGULOS  9-ALAMBRES  10-TORNILLOS  11-TUERCAS  12-ARANDELAS
13-GUAZAS  14-CHAVETAS  15-RODAMIENTOS  16-BALINERAS  17-CONOS  18-CUNAS
19-TOPES  20-BUJES  21-BANDA  22-ABRAZADERAS  23-MANGUERAS  24-PERNO
25-PINES  26-BRONCE  27-ANILLOS  28-BALINES  29-RETENES  30-SELLOS
31-REMACHES  32-ELECTRICOS  33-TELAS BONDEADAS  34-TELAS SIN BONDEAR
35-VINILOS SIN BONDEO  36-VINILOS BONDEADOS  37-CUEROS  38-VIVOS
39-TAPETES  40-LONAS  41-PERFILES  42-HILOS  43-CREMALLERAS  44-STICKER
45-MARQUILLAS  46-GASES  47-LUBRICANTES  48-ACEITES  49-GRASAS  50-FILTROS
52-COMBUSTIBLES  53-PEGANTE  54-SELLANTE  55-PINTURAS  56-POLIURETANO
57-PIEZAS PLASTICAS  58-PLASTICOS  59-CAUCHOS  60-POLIMERO  61-QUIMICOS
62-RESORTES  63-TINTAS  64-MINERAL  65-PAPEL  66-MADERA  67-GRAPAS
68-VIDRIOS  69-CAFETERIA  70-PAPELERIA  71-ACDR  72-ASEO  73-SSP
74-MECANIMOS  75-EJES  76-CKD  77-VELCRO  78-COBRE  79-REPUESTO
80-HERRAMIENTAS  81-ELEMENTOS PARA TAPICERIA  82-ARMADURA  83-LIENZO
84-TEXTILES  86-INSUMOS  87-CARTON  88-EPP  89-DOTACION  90-SUMINISTROS
91-FORROS  92-HERRAMENTALES  93-ABRASIVOS  94-ESPUMAS  95-ABOLLONADOS
96-CONCORDE INTERNATIONAL  97-MAZDA  98-DOMETAL  99-ESPUMLATEX  100-CORDON
101-MANTENIMIENTO  102-MATERIAL EN CONTROL ADUANERO  103-SERVICIO-TERCEROS
104-COMPLEMENTOS DE ENSAMBLE  105-ACRILICOS  106-COLCHONES  107-SENALIZACION
108-FORMICA  109-WASA  110-GUIAS - MANUALES  111-RODOS - RUEDAS  112-TAPICERIA
113-PRODUCTO TERMINADO  114-HIDRAULICOS  115-TAPONES  116-PRODUCTO EN PROCESO
117-DISOLVENTES  118-PEDALES  119-BANDEJAS  120-ADHESIVO
```

---

## CLASIFICADOR DE UNIDADES DE MEDIDA

| Valor en SIM (col H) | Seleccionar en Integra |
|----------------------|------------------------|
| M, m, Metro | METROS |
| KG, Kg, kg, kilogramo | KILOGRAMO |
| UND, und, Und, unidad | UNIDAD |

Campo en Integra: `[TblRegistroCentroCostoForm:tabRegistro:umeStrId_label]`

---

## CATÁLOGO DE ERRORES Y PASO A PASO DE CORRECCIÓN

---

### ERROR 1 — Grupo de MP mal asignado
**Frecuencia:** Alta | **Complejidad:** Baja | **Se puede automatizar:** SÍ

**Cuándo ocurre:** La MP tiene un grupo incorrecto en Integra
(ej: un TUBO clasificado como EPP, una LAMINA en COMPLEMENTOS)

**Paso a paso en Integra:**
```
1. Ruta: Ingeniería → Materiales → Configuración de Materiales → Variables de materiales
2. Buscar código antiguo de la MP en el campo de búsqueda
   [rccStrCodAntiguo] + Enter
3. En el listado de resultados, identificar la fila con código antiguo exacto
   ⚠ Navegar páginas si hay múltiples resultados
4. Clic sobre la fila para abrir el módulo
5. Clic en "Editar"
6. Localizar el campo "Código Grupo"
   [TblRegistroCentroCostoForm:tabRegistro:gmpNumId_label]
7. Aplicar regla de clasificación:
   - Descripción contiene LAMINA/LÁMINA/CHAPA/PLATINA → seleccionar "1 - LAMINAS"
   - Descripción contiene TUBO/TUBERIA → seleccionar "2 - TUBOS"
   - Descripción contiene TELA/VINILO/FORRO/ESPUMA/FOAM/CUERO → seleccionar "112 - TAPICERIA"
   - Cualquier otra → seleccionar "104 - COMPLEMENTOS DE ENSAMBLE"
8. Guardar
```

**Datos que el script necesita del Excel:**
- Código antiguo MP (col D SIM)
- Descripción MP (para aplicar regla)
- Grupo actual en Integra (para detectar si está mal)

---

### ERROR 2 — Unidad de medida incorrecta o vacía
**Frecuencia:** Alta (56 casos) | **Complejidad:** Baja | **Se puede automatizar:** SÍ

**Cuándo ocurre:**
- La UD en Integra no coincide con col H del SIM
- La UD en Integra está vacía

**Paso a paso en Integra:**
```
1. Ruta: Ingeniería → Materiales → Configuración de Materiales → Variables de materiales
2. Buscar código antiguo de la MP [rccStrCodAntiguo] + Enter
3. Navegar páginas hasta encontrar coincidencia exacta en "Código antiguo"
4. Clic sobre la fila → se abre módulo
5. Clic en "Editar"
6. Localizar campo "Unidad de medida"
   [TblRegistroCentroCostoForm:tabRegistro:umeStrId_label]
7. Seleccionar según valor del SIM col H:
   - M  → METROS
   - KG → KILOGRAMO
   - UND → UNIDAD
8. Guardar
⚠ Este campo puede afectar el coeficiente — verificar col J del SIM tras el cambio
```

**Datos que el script necesita del Excel:**
- Código antiguo MP (col D SIM)
- Unidad correcta (col H SIM)
- Unidad actual en Integra (para detectar diferencia)

---

### ERROR 3 — Coeficiente incorrecto
**Frecuencia:** Potencial | **Complejidad:** Media | **Se puede automatizar:** SÍ (pendiente ruta BOM)

**Cuándo ocurre:**
- Col J del SIM (Consumo Total) ≠ Col Q de Integra
- Diferencia superior a ±0.0001

**⚠ PENDIENTE:** Necesita ruta de navegación al BOM en Integra para editar el coeficiente
¿Es la misma ruta de Variables de materiales o hay una ruta diferente al BOM del producto?

---

### ERROR 4 — Proceso incorrecto (Sección mal puesta)
**Frecuencia:** Alta (400 casos) | **Complejidad:** Media | **Se puede automatizar:** SÍ (pendiente ruta BOM)

**Cuándo ocurre:**
- Col K del SIM (Proceso Pieza) ≠ Col L de Integra
- Col F del SIM (Proceso Subproducto) ≠ Col K de Integra

**⚠ PENDIENTE:** Necesita ruta de navegación al BOM del producto en Integra
¿La sección se edita desde el BOM del padre o desde la configuración de la MP?

---

### ERROR 5 — MP falta en Integra (no está en el BOM)
**Frecuencia:** 13 casos | **Complejidad:** Alta | **Se puede automatizar:** SÍ (pendiente ruta BOM)

**Cuándo ocurre:**
- Una MP existe en el SIM con su padre, pero no se creó en el BOM de Integra

**⚠ PENDIENTE:** Necesita ruta completa para agregar una MP al BOM de un padre en Integra

---

### ERROR 6 — Sección siguiente (Transforma) incorrecta
**Frecuencia:** 153 casos | **Complejidad:** Media | **Se puede automatizar:** SÍ (pendiente ruta BOM)

**⚠ PENDIENTE:** Necesita ruta de navegación

---

## NOTAS PARA EL SCRIPT DE AUTOMATIZACIÓN

### Lo que ya podemos automatizar HOY (Errores 1 y 2):
- Selenium/Playwright puede navegar a la ruta de Variables de materiales
- Buscar por código antiguo
- Leer el resultado y seleccionar la fila exacta
- Clic en Editar
- Cambiar Grupo según regla de descripción
- Cambiar Unidad de medida según SIM col H
- Guardar

### Lo que necesitamos antes de automatizar Errores 3, 4, 5, 6:
- Ruta de navegación al BOM (estructura de producto) en Integra
- IDs HTML de los campos del BOM
- Proceso para agregar una nueva MP al BOM
- Proceso para editar proceso/coeficiente de una MP existente en el BOM

---

## ESTADO ACTUAL DEL COMPARADOR (v4.0)

| Dimensión | Correctos | Errores | % correcto |
|-----------|-----------|---------|-----------|
| Existencia MP | 406/419 | 13 | 96.9% |
| Proceso | 6/406 | 400 | 1.5% |
| Coeficiente | 406/406 | 0 | 100% ✅ |
| Unidad medida | 350/406 | 56 | 86.2% |
| Sección siguiente | 253/406 | 153 | 62.3% |
| **Global** | **4/419** | **415** | **0.95%** |

*Fuente: análisis con sim_44EU31C.xlsx y reporteProductoMubi.xlsx*
