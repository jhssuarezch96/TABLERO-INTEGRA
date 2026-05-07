
# Automatización ERP — PrimeFaces / JSF

Automatiza el ingreso masivo de datos desde Excel hacia un ERP web basado
en PrimeFaces (JSF) usando Selenium WebDriver.

---

## Estructura del proyecto

```
automatizacion_erp/
├── main.py                  ← Punto de entrada
├── requirements.txt
├── config/
│   └── settings.py          ← URL, rutas, timeouts
├── core/
│   ├── navegador.py         ← Gestión del WebDriver
│   ├── excel_reader.py      ← Lectura y validación del Excel
│   ├── procesador.py        ← Orquestador fila a fila
│   └── formulario.py        ← Interacción con el formulario ERP
├── selectors/
│   └── erp_selectors.py     ← Todos los selectores CSS/XPath
├── utils/
│   ├── logger.py            ← Logger consola + archivo
│   └── helpers.py           ← Funciones auxiliares de Selenium
└── data/
    └── input/
        └── datos.xlsx       ← Archivo de entrada (colocar aquí)
```

---

## Requisitos previos

- Python 3.10+
- Google Chrome instalado
- ChromeDriver compatible (se descarga automáticamente con webdriver-manager)

---

## Instalación

```bash
# 1. Crear entorno virtual
python -m venv venv

# Windows
venv\Scripts\activate

# Linux / macOS
source venv/bin/activate

# 2. Instalar dependencias
pip install -r requirements.txt
```

---

## Configuración

Editar `config/settings.py` si es necesario:

```python
URL_ERP    = "http://192.168.5.26:8080/PRO83/faces/Interno/Vista/Ing/registro.xhtml"
EXCEL_PATH = "data/input/datos.xlsx"
TIMEOUT    = 20        # segundos máximos de espera por elemento
HEADLESS   = False     # True = navegador invisible
```

---

## Formato del Excel

El archivo `datos.xlsx` debe contener exactamente estas columnas
(con los mismos nombres):

| Descripción       | Padre     |
|-------------------|-----------|
| TORNILLO M6 x 20  | MP-001    |
| RESORTE ESPIRAL   | MP-002    |

- Las filas con celdas vacías en ambas columnas se ignoran automáticamente.
- La columna `Padre` se ingresa en el campo "Código Antiguo" del ERP.

---

## Ejecución

```bash
python main.py
```

1. Se abre Chrome y navega al ERP.
2. El script pausa y espera que el usuario inicie sesión manualmente.
3. Presionar **ENTER** en la consola para comenzar el procesamiento.
4. El script ingresa cada fila del Excel siguiendo el flujo:
   Crear → Descripción → Tipo Registro → Código Antiguo → Guardar.

---

## Logs

Los logs se guardan en la carpeta `logs/` con timestamp:

```
logs/erp_20240315_142305.log
```

---

## Ajustar selectores

Si el ERP cambia sus IDs o XPaths, editar únicamente:

```
selectors/erp_selectors.py
```

Sin necesidad de tocar la lógica de negocio.

---

## Solución de problemas

| Síntoma                              | Solución                                                     |
|--------------------------------------|--------------------------------------------------------------|
| `TimeoutException` en campo          | Aumentar `TIMEOUT` en settings.py o verificar el ID del campo |
| Dropdown no abre                     | Verificar `TIPO_REGISTRO_TRIGGER_ID` en erp_selectors.py     |
| Opción dropdown no encontrada        | Verificar el `data-label` exacto en el XPath                 |
| Formulario no se cierra tras guardar | Ajustar `esperar_confirmacion()` en formulario.py            |


#Eliminar check pint - empezar desde el principio -- Remove-Item "data\progress_paso2.json" -ErrorAction SilentlyContinue