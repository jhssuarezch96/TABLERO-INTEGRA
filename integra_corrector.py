"""
╔══════════════════════════════════════════════════════════════════════════════╗
║   CORRECTOR AUTOMÁTICO INTEGRA — Sección y Unidad de Medida                ║
║   Versión 1.0  |  Selenium WebDriver  |  Solo corrige EP, nunca SIM        ║
╚══════════════════════════════════════════════════════════════════════════════╝

Instalar dependencias:
    pip install selenium pandas openpyxl

Instalar ChromeDriver (debe coincidir con tu versión de Chrome):
    https://chromedriver.chromium.org/downloads
    O con webdriver-manager:
    pip install webdriver-manager

Uso:
    python integra_corrector.py

El script:
  1. Lee los archivos SIM e Integra para calcular las correcciones necesarias
  2. Muestra el plan de correcciones y pide confirmación antes de ejecutar
  3. Abre Chrome, navega a Integra y ejecuta cada corrección
  4. Genera un log detallado con el resultado de cada operación
  5. Exporta un Excel de auditoría con éxitos y fallos

CORRECCIONES QUE EJECUTA:
  A) SECCIÓN (Proceso) — Módulo: Estructura de Producto
     Ruta: Ingeniería → Estructura de Producto → buscar Padre → editar MP → cambiar Sección
  B) UNIDAD DE MEDIDA — Módulo: Variables de Materiales
     Ruta: Ingeniería → Materiales → Configuración → Variables de materiales → buscar MP → editar → cambiar UD
"""

import os
import sys
import time
import logging
import traceback
from datetime import datetime
from dataclasses import dataclass, field
from typing import Literal

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# ── Selenium ──────────────────────────────────────────────────────────────────
try:
    from selenium import webdriver
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    from selenium.webdriver.support.ui import WebDriverWait, Select
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.chrome.options import Options
    from selenium.common.exceptions import (
        TimeoutException, NoSuchElementException,
        StaleElementReferenceException, ElementNotInteractableException
    )
except ImportError:
    print("ERROR: Instala selenium primero:  pip install selenium")
    sys.exit(1)


# ═══════════════════════════════════════════════════════════════════════════════
#  CONFIGURACIÓN — edita estos valores antes de ejecutar
# ═══════════════════════════════════════════════════════════════════════════════

INTEGRA_URL    = "http://TU_URL_INTEGRA_AQUI"   # ← URL base de Integra
USUARIO        = "TU_USUARIO"                    # ← usuario Integra
CONTRASENA     = "TU_CONTRASEÑA"                 # ← contraseña Integra

# Rutas de los archivos Excel
SIM_FILE       = "3263C_sim.xlsx"                # ← ruta al archivo SIM
INTEGRA_FILE   = "3263C_INT.xlsx"                # ← ruta al archivo Integra exportado

# Tiempos de espera (segundos)
TIMEOUT_CORTO  = 8    # espera elementos normales
TIMEOUT_LARGO  = 15   # espera después de navegación / búsqueda
PAUSA_ACCION   = 0.6  # pausa entre acciones (evita saturar el servidor)
PAUSA_GUARDAR  = 1.5  # pausa después de guardar

# Modo prueba: True = solo simula, no hace cambios reales
MODO_SIMULACION = True   # ← cambia a False cuando estés listo para ejecutar real


# ═══════════════════════════════════════════════════════════════════════════════
#  MAPAS DE DATOS
# ═══════════════════════════════════════════════════════════════════════════════

PROC_HOM = {
    "ENSA": "ENSAMBLE",    "ENSAM": "ENSAMBLE",
    "SOLD": "SOLDADURA",   "SOLDA": "SOLDADURA",
    "EMPQ": "EMPAQUE",
    "CERR": "TROQUELADO, CERRAJERIA",
    "TROQUE": "TROQUELADO, CERRAJERIA",
    "LASE": "CORTE LASER", "LASER": "CORTE LASER",
    "MECA": "MECANIZADO",  "MECAN": "MECANIZADO",
    "PINT": "PINTURA",
    "DSGR": "DISENO GRAFICO",
}

UD_MAP = {
    "KG":  "KILOGRAMO",
    "UND": "UNIDAD",
    "M":   "METRO",
    "JGO": "JUEGO",
    "PAR": "JUEGO",
    "M2":  "METRO CUADRADO",
}


# ═══════════════════════════════════════════════════════════════════════════════
#  MODELO DE DATOS
# ═══════════════════════════════════════════════════════════════════════════════

@dataclass
class Correccion:
    tipo:          Literal["SECCION", "UNIDAD"]
    padre:         str          # Código antiguo del padre (para SECCION)
    mp:            str          # Código antiguo de la MP
    valor_actual:  str          # Lo que tiene Integra hoy
    valor_correcto: str         # Lo que debe quedar
    estado:        str = "PENDIENTE"   # PENDIENTE / OK / FALLO / SIMULADO
    detalle:       str = ""            # Mensaje de resultado
    intentos:      int = 0


# ═══════════════════════════════════════════════════════════════════════════════
#  LOGGING
# ═══════════════════════════════════════════════════════════════════════════════

LOG_FILE = f"integra_corrector_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-8s  %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ]
)
log = logging.getLogger("integra")


# ═══════════════════════════════════════════════════════════════════════════════
#  CÁLCULO DE CORRECCIONES desde los Excels
# ═══════════════════════════════════════════════════════════════════════════════

def _norm(v) -> str:
    if v is None or (isinstance(v, float) and v != v): return ""
    return str(v).strip().upper()

def calcular_correcciones(sim_path: str, int_path: str) -> list[Correccion]:
    """
    Lee ambos archivos Excel y devuelve la lista de correcciones necesarias.
    Reutiliza la misma lógica de parseo del comparador principal.
    """
    # ── Parsear SIM ────────────────────────────────────────────────────────────
    df_sim = pd.read_excel(sim_path, header=None, dtype=str)
    sim_recs = []
    padre_act = pieza_act = None

    for _, row in df_sim.iloc[6:].iterrows():
        nivel     = _norm(row.get(0))
        padre_col = _norm(row.get(2))
        mp        = _norm(row.get(3))
        proc      = _norm(row.get(5))
        ud        = _norm(row.get(7))

        if nivel == "1":  padre_act = padre_col; pieza_act = None
        elif nivel in ("2", "3"): pieza_act = padre_col

        padre_key = pieza_act if pieza_act else padre_act
        if mp and padre_key:
            sim_recs.append({
                "Padre": padre_key, "MP": mp,
                "Proceso_s": PROC_HOM.get(proc, proc),
                "UD_s":      UD_MAP.get(ud, ud),
            })

    df_s = pd.DataFrame(sim_recs).drop_duplicates(["Padre", "MP"], keep="first")

    # ── Parsear Integra ────────────────────────────────────────────────────────
    df_int = pd.read_excel(int_path, header=None, dtype=str)
    int_recs = []
    padre_cur = None

    for _, row in df_int.iloc[5:].iterrows():
        nivel   = _norm(row.get(0))
        cod_ap  = _norm(row.get(3))   # Código antiguo padre
        cod_ant = _norm(row.get(5))   # Código antiguo MP
        proc_e  = _norm(row.get(10))  # Proceso
        ud_e    = _norm(row.get(13))  # Unidad medida

        if nivel and nivel != "NAN" and cod_ap:
            padre_cur = cod_ap
        if cod_ant and padre_cur:
            int_recs.append({
                "Padre": padre_cur, "MP": cod_ant,
                "Proceso_e": proc_e, "UD_e": ud_e,
            })

    df_i = pd.DataFrame(int_recs).drop_duplicates(["Padre", "MP"], keep="first")

    # ── Merge y detectar diferencias ──────────────────────────────────────────
    mg = pd.merge(df_s, df_i, on=["Padre", "MP"], how="left")
    mg["Proceso_e"] = mg["Proceso_e"].fillna("")
    mg["UD_e"]      = mg["UD_e"].fillna("")

    correcciones = []

    # Error SECCIÓN
    mask_proc = (mg["_e"] if "_e" in mg.columns else mg["Proceso_e"].notna()) | True
    for _, r in mg[mg["Proceso_e"].notna()].iterrows():
        if r["Proceso_e"] and r["Proceso_s"] != r["Proceso_e"]:
            correcciones.append(Correccion(
                tipo="SECCION",
                padre=r["Padre"],
                mp=r["MP"],
                valor_actual=r["Proceso_e"],
                valor_correcto=r["Proceso_s"],
            ))

    # Error UNIDAD
    for _, r in mg[mg["UD_e"].notna()].iterrows():
        if r["UD_e"] and r["UD_s"] != r["UD_e"]:
            correcciones.append(Correccion(
                tipo="UNIDAD",
                padre=r["Padre"],
                mp=r["MP"],
                valor_actual=r["UD_e"],
                valor_correcto=r["UD_s"],
            ))

    return correcciones


# ═══════════════════════════════════════════════════════════════════════════════
#  MOTOR SELENIUM — acciones base
# ═══════════════════════════════════════════════════════════════════════════════

class IntegraBot:

    def __init__(self, url: str, usuario: str, contrasena: str,
                 simulacion: bool = True):
        self.url        = url.rstrip("/")
        self.usuario    = usuario
        self.contrasena = contrasena
        self.simulacion = simulacion
        self.driver     = None
        self.wait_s     = None  # WebDriverWait corto
        self.wait_l     = None  # WebDriverWait largo

    # ── Inicializar navegador ──────────────────────────────────────────────────
    def iniciar(self):
        opts = Options()
        opts.add_argument("--start-maximized")
        opts.add_argument("--disable-notifications")
        # opts.add_argument("--headless")  # descomentar para sin ventana
        self.driver  = webdriver.Chrome(options=opts)
        self.wait_s  = WebDriverWait(self.driver, TIMEOUT_CORTO)
        self.wait_l  = WebDriverWait(self.driver, TIMEOUT_LARGO)
        log.info("Navegador Chrome iniciado.")

    def cerrar(self):
        if self.driver:
            self.driver.quit()
            log.info("Navegador cerrado.")

    # ── Login ──────────────────────────────────────────────────────────────────
    def login(self):
        log.info(f"Navegando a {self.url}")
        self.driver.get(self.url)
        time.sleep(2)

        # Buscar campos de login (ajusta los selectores si difieren)
        try:
            campo_user = self.wait_l.until(
                EC.presence_of_element_located((By.XPATH,
                    "//input[@type='text' or @name='usuario' or contains(@id,'user')]"))
            )
            campo_user.clear()
            campo_user.send_keys(self.usuario)

            campo_pass = self.driver.find_element(By.XPATH,
                "//input[@type='password']")
            campo_pass.clear()
            campo_pass.send_keys(self.contrasena)
            campo_pass.send_keys(Keys.RETURN)

            time.sleep(3)
            log.info("Login ejecutado.")
        except Exception as e:
            raise RuntimeError(f"No se pudo hacer login: {e}")

    # ── Utilidades de espera ──────────────────────────────────────────────────
    def _esperar_elemento(self, by, selector, timeout=None):
        wt = WebDriverWait(self.driver, timeout or TIMEOUT_CORTO)
        return wt.until(EC.presence_of_element_located((by, selector)))

    def _esperar_clickable(self, by, selector, timeout=None):
        wt = WebDriverWait(self.driver, timeout or TIMEOUT_CORTO)
        return wt.until(EC.element_to_be_clickable((by, selector)))

    def _click_safe(self, elemento):
        """Click con reintento si el elemento se vuelve stale."""
        try:
            elemento.click()
        except StaleElementReferenceException:
            time.sleep(0.5)
            elemento.click()

    def _seleccionar_dropdown_pf(self, label_id: str, texto_opcion: str):
        """
        Selecciona una opción en un dropdown PrimeFaces.
        label_id: el id del <label> visible (ej: 'Form:tab:j_idt218_label')
        texto_opcion: texto exacto de la opción a seleccionar
        """
        # Clic en el label para abrir el panel
        label = self.wait_s.until(EC.element_to_be_clickable((By.ID, label_id)))
        label.click()
        time.sleep(PAUSA_ACCION)

        # El panel tiene id = label_id sin '_label' + '_panel'
        panel_id = label_id.replace("_label", "_panel")
        try:
            panel = self.wait_s.until(
                EC.visibility_of_element_located((By.ID, panel_id)))
        except TimeoutException:
            # Fallback: buscar cualquier panel de opciones visible
            panel = self.wait_s.until(
                EC.visibility_of_element_located(
                    (By.CSS_SELECTOR, ".ui-selectonemenu-panel:not([style*='display: none'])")))

        # Buscar y clicar la opción
        opciones = panel.find_elements(By.CSS_SELECTOR, "li.ui-selectonemenu-item")
        for op in opciones:
            if op.text.strip().upper() == texto_opcion.upper():
                self._click_safe(op)
                time.sleep(PAUSA_ACCION)
                return True

        # Segundo intento: búsqueda parcial
        for op in opciones:
            if texto_opcion.upper() in op.text.strip().upper():
                self._click_safe(op)
                time.sleep(PAUSA_ACCION)
                log.warning(f"  Coincidencia parcial: '{op.text.strip()}' para '{texto_opcion}'")
                return True

        raise ValueError(
            f"Opción '{texto_opcion}' no encontrada en dropdown '{label_id}'.\n"
            f"Opciones disponibles: {[o.text for o in opciones[:10]]}"
        )

    # ── Navegar al menú ───────────────────────────────────────────────────────
    def _navegar_menu(self, menu_id: str):
        """
        Hace clic en un ítem de menú PrimeFaces usando su ID.
        El onclick del menú usa un submit con parámetros — lo ejecutamos via JS.
        """
        try:
            item = self.wait_l.until(EC.presence_of_element_located((By.ID, menu_id)))
            self.driver.execute_script("arguments[0].click();", item)
            time.sleep(2)
        except Exception:
            # Alternativa: ejecutar el onclick directamente
            self.driver.execute_script(
                f"document.getElementById('{menu_id}').querySelector('a').click();"
            )
            time.sleep(2)

    def _abrir_estructura_producto(self):
        """Navega a Ingeniería → Estructura de Producto."""
        # Abrir menú Ingeniería (ajusta el id según tu instancia)
        self._navegar_menu("menu-form:j_idt117_5")   # Ingeniería
        time.sleep(0.8)
        self._navegar_menu("menu-form:j_idt117_5_1") # Estructura de Producto
        time.sleep(1.5)
        log.info("  → Módulo Estructura de Producto abierto.")

    def _abrir_variables_materiales(self):
        """Navega a Ingeniería → Materiales → Config → Variables de materiales."""
        self._navegar_menu("menu-form:j_idt117_5")     # Ingeniería
        time.sleep(0.8)
        self._navegar_menu("menu-form:j_idt117_5_2")   # Materiales
        time.sleep(0.8)
        self._navegar_menu("menu-form:j_idt117_5_2_2") # Variables de materiales
        time.sleep(1.5)
        log.info("  → Módulo Variables de materiales abierto.")


    # ══════════════════════════════════════════════════════════════════════════
    #  CORRECCIÓN A — SECCIÓN (Proceso) en Estructura de Producto
    # ══════════════════════════════════════════════════════════════════════════

    def corregir_seccion(self, c: Correccion) -> bool:
        """
        Flujo:
          1. Abrir Estructura de Producto
          2. Buscar el Padre por Código antiguo
          3. Localizar la fila de la MP en la tabla
          4. Clic en Editar fila
          5. Cambiar dropdown de Sección al valor correcto (SIM)
          6. Guardar
        """
        log.info(f"  [SECCIÓN] Padre={c.padre} | MP={c.mp} | "
                 f"{c.valor_actual} → {c.valor_correcto}")

        if self.simulacion:
            c.estado = "SIMULADO"
            c.detalle = f"SIMULACIÓN: cambiaría Sección '{c.valor_actual}' → '{c.valor_correcto}'"
            log.info(f"    ⚙ {c.detalle}")
            return True

        try:
            self._abrir_estructura_producto()

            # ── Buscar el padre ──────────────────────────────────────────────
            campo_busqueda = self.wait_l.until(EC.presence_of_element_located((
                By.XPATH,
                "//input[contains(@id,'rccStrCodAntiguo') or contains(@id,'codAntiguo') "
                "or contains(@id,'busqueda') or contains(@id,'Busqueda')]"
            )))
            campo_busqueda.clear()
            campo_busqueda.send_keys(c.padre)
            campo_busqueda.send_keys(Keys.RETURN)
            time.sleep(TIMEOUT_CORTO)

            # ── Seleccionar fila exacta del padre en resultados ────────────
            if not self._seleccionar_fila_exacta(c.padre):
                raise RuntimeError(f"Padre '{c.padre}' no encontrado en resultados.")

            time.sleep(1.5)

            # ── Localizar la MP en la tabla de estructura ─────────────────
            # Buscar en las filas de la tabla el código antiguo de la MP
            fila_mp = self._encontrar_fila_mp_estructura(c.mp)
            if fila_mp is None:
                raise RuntimeError(f"MP '{c.mp}' no encontrada en estructura de '{c.padre}'.")

            # ── Editar la fila ────────────────────────────────────────────
            # Clic en el botón de editar de esa fila
            btn_editar = fila_mp.find_element(By.XPATH,
                ".//button[contains(@id,'editar') or contains(@class,'edit') "
                "or .//span[contains(text(),'Editar')]]")
            self._click_safe(btn_editar)
            time.sleep(1)

            # ── Cambiar dropdown Sección ───────────────────────────────────
            # El label del dropdown de sección (confirmado del HTML del sistema)
            # id patrón: TblEstructuraProductoForm:tabEstructuraProducto:
            #            tabEstructuraProductoIng:idComponentesEp:N:j_idt218_label
            label_seccion = self.wait_s.until(EC.presence_of_element_located((
                By.XPATH,
                "//label[contains(@id,'j_idt218_label') and "
                "contains(@class,'ui-selectonemenu-label')]"
            )))
            label_id = label_seccion.get_attribute("id")
            self._seleccionar_dropdown_pf(label_id, c.valor_correcto)

            # ── Guardar ───────────────────────────────────────────────────
            self._guardar_formulario()
            time.sleep(PAUSA_GUARDAR)

            c.estado  = "OK"
            c.detalle = f"Sección cambiada: '{c.valor_actual}' → '{c.valor_correcto}'"
            log.info(f"    ✅ {c.detalle}")
            return True

        except Exception as e:
            c.estado  = "FALLO"
            c.detalle = str(e)
            log.error(f"    ❌ Fallo en SECCIÓN Padre={c.padre} MP={c.mp}: {e}")
            self._screenshot(f"fallo_seccion_{c.padre}_{c.mp}")
            return False


    # ══════════════════════════════════════════════════════════════════════════
    #  CORRECCIÓN B — UNIDAD DE MEDIDA en Variables de Materiales
    # ══════════════════════════════════════════════════════════════════════════

    def corregir_unidad(self, c: Correccion) -> bool:
        """
        Flujo (mismo paso a paso que Variables de materiales):
          1. Navegar a Variables de materiales
          2. Buscar MP por Código antiguo → Enter
          3. Navegar páginas hasta encontrar coincidencia exacta
          4. Clic en la fila → se abre módulo
          5. Clic en Editar
          6. Cambiar dropdown Unidad de medida [umeStrId_label]
          7. Guardar
        """
        log.info(f"  [UNIDAD] MP={c.mp} | "
                 f"{c.valor_actual} → {c.valor_correcto}")

        if self.simulacion:
            c.estado = "SIMULADO"
            c.detalle = f"SIMULACIÓN: cambiaría UD '{c.valor_actual}' → '{c.valor_correcto}'"
            log.info(f"    ⚙ {c.detalle}")
            return True

        try:
            self._abrir_variables_materiales()

            # ── Paso 5: buscar por código antiguo ─────────────────────────
            campo = self.wait_l.until(EC.presence_of_element_located((
                By.ID,
                "TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:"
                "rccStrCodAntiguo"
            )))
            campo.clear()
            campo.send_keys(c.mp)
            campo.send_keys(Keys.RETURN)
            time.sleep(TIMEOUT_CORTO)

            # ── Paso 7-8: navegar páginas y seleccionar fila exacta ───────
            if not self._seleccionar_fila_exacta_variables(c.mp):
                raise RuntimeError(f"MP '{c.mp}' no encontrada en Variables de materiales.")

            time.sleep(1)

            # ── Paso 9: clic en Editar ────────────────────────────────────
            btn_editar = self.wait_s.until(EC.element_to_be_clickable((
                By.XPATH,
                "//button[.//span[contains(text(),'Editar')]] | "
                "//span[@class='ui-button-text ui-c'][text()='Editar']/.."
            )))
            self._click_safe(btn_editar)
            time.sleep(1)

            # ── Paso 10: cambiar Unidad de medida [umeStrId_label] ────────
            label_id = "TblRegistroCentroCostoForm:tabRegistro:umeStrId_label"
            self._seleccionar_dropdown_pf(label_id, c.valor_correcto)

            # ── Guardar ───────────────────────────────────────────────────
            self._guardar_formulario()
            time.sleep(PAUSA_GUARDAR)

            c.estado  = "OK"
            c.detalle = f"Unidad cambiada: '{c.valor_actual}' → '{c.valor_correcto}'"
            log.info(f"    ✅ {c.detalle}")
            return True

        except Exception as e:
            c.estado  = "FALLO"
            c.detalle = str(e)
            log.error(f"    ❌ Fallo en UNIDAD MP={c.mp}: {e}")
            self._screenshot(f"fallo_unidad_{c.mp}")
            return False


    # ══════════════════════════════════════════════════════════════════════════
    #  UTILIDADES INTERNAS
    # ══════════════════════════════════════════════════════════════════════════

    def _seleccionar_fila_exacta(self, codigo_antiguo: str) -> bool:
        """
        Navega la tabla de resultados buscando la fila con código_antiguo exacto.
        Maneja paginación automáticamente.
        """
        max_paginas = 20
        for pagina in range(max_paginas):
            # Buscar en la tabla visible
            try:
                tabla = self.wait_s.until(EC.presence_of_element_located((
                    By.CSS_SELECTOR, "tbody.ui-datatable-data"
                )))
                filas = tabla.find_elements(By.TAG_NAME, "tr")
                for fila in filas:
                    celdas = fila.find_elements(By.TAG_NAME, "td")
                    for celda in celdas:
                        spans = celda.find_elements(By.CLASS_NAME, "preformatted")
                        for span in spans:
                            if span.text.strip().upper() == codigo_antiguo.upper():
                                self._click_safe(fila)
                                return True
            except TimeoutException:
                pass

            # Intentar pasar a la siguiente página
            if not self._siguiente_pagina():
                break

        return False

    def _seleccionar_fila_exacta_variables(self, codigo_antiguo: str) -> bool:
        """Igual que _seleccionar_fila_exacta pero para la tabla de Variables de materiales."""
        max_paginas = 20
        for _ in range(max_paginas):
            try:
                tbody_id = ("TblRegistroCentroCostoForm:BuscadorRegistroCentroCostoForm:"
                            "listaRegistroCentroCostos_data")
                tabla = self.wait_s.until(
                    EC.presence_of_element_located((By.ID, tbody_id)))
                filas = tabla.find_elements(By.TAG_NAME, "tr")
                for fila in filas:
                    celdas = fila.find_elements(By.TAG_NAME, "td")
                    for celda in celdas:
                        spans = celda.find_elements(By.CLASS_NAME, "preformatted")
                        for span in spans:
                            if span.text.strip().upper() == codigo_antiguo.upper():
                                self._click_safe(fila)
                                return True
            except TimeoutException:
                pass

            if not self._siguiente_pagina():
                break
        return False

    def _encontrar_fila_mp_estructura(self, codigo_mp: str):
        """Busca la fila de la MP en la tabla de componentes de la estructura."""
        try:
            # La tabla de componentes suele estar identificada por un id que contiene 'Componentes'
            tabla = self.wait_l.until(EC.presence_of_element_located((
                By.XPATH,
                "//tbody[contains(@id,'idComponentesEp') or "
                "contains(@id,'componentes') or contains(@id,'Componentes')]"
            )))
            filas = tabla.find_elements(By.TAG_NAME, "tr")
            for fila in filas:
                texto_fila = fila.text.upper()
                if codigo_mp.upper() in texto_fila:
                    return fila
        except TimeoutException:
            pass
        return None

    def _siguiente_pagina(self) -> bool:
        """Intenta navegar a la siguiente página de paginación. Retorna False si no hay más."""
        try:
            btn_next = self.driver.find_element(By.CSS_SELECTOR,
                "a.ui-paginator-next:not(.ui-state-disabled), "
                "span.ui-paginator-next:not(.ui-state-disabled)")
            if "ui-state-disabled" in btn_next.get_attribute("class"):
                return False
            self._click_safe(btn_next)
            time.sleep(1.5)
            return True
        except NoSuchElementException:
            return False

    def _guardar_formulario(self):
        """Busca y hace clic en el botón Guardar del formulario activo."""
        selectores_guardar = [
            "//button[.//span[contains(text(),'Guardar')]]",
            "//button[.//span[text()='Guardar']]",
            "//input[@value='Guardar']",
            "//span[@class='ui-button-text ui-c'][contains(text(),'Guardar')]/..",
        ]
        for sel in selectores_guardar:
            try:
                btn = self.wait_s.until(EC.element_to_be_clickable((By.XPATH, sel)))
                self._click_safe(btn)
                time.sleep(PAUSA_GUARDAR)
                return
            except (TimeoutException, NoSuchElementException):
                continue
        raise RuntimeError("No se encontró el botón Guardar.")

    def _screenshot(self, nombre: str):
        """Guarda captura de pantalla para debugging."""
        try:
            ruta = f"screenshot_{nombre}_{datetime.now().strftime('%H%M%S')}.png"
            self.driver.save_screenshot(ruta)
            log.info(f"    📸 Screenshot guardado: {ruta}")
        except Exception:
            pass


# ═══════════════════════════════════════════════════════════════════════════════
#  EXPORTAR LOG DE AUDITORÍA
# ═══════════════════════════════════════════════════════════════════════════════

def exportar_auditoria(correcciones: list[Correccion], ruta: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "Auditoría"

    # Colores
    C_OK   = PatternFill("solid", start_color="C6EFCE", fgColor="C6EFCE")
    C_FAIL = PatternFill("solid", start_color="FFC7CE", fgColor="FFC7CE")
    C_SIM  = PatternFill("solid", start_color="D9E1F2", fgColor="D9E1F2")
    C_HDR  = PatternFill("solid", start_color="2F4F8F", fgColor="2F4F8F")
    F_W    = Font(bold=True, color="FFFFFF", name="Calibri", size=10)
    F_N    = Font(name="Calibri", size=10)

    hdrs  = ["#", "Tipo", "Padre", "MP", "Valor actual (Integra)",
             "Valor correcto (SIM)", "Estado", "Detalle"]
    anchos = [5, 12, 18, 14, 26, 26, 12, 50]

    for ci, (h, w) in enumerate(zip(hdrs, anchos), 1):
        c = ws.cell(row=1, column=ci, value=h)
        c.font = F_W; c.fill = C_HDR
        c.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[get_column_letter(ci)].width = w
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = "A2"

    for i, co in enumerate(correcciones, 1):
        er = i + 1
        bg = {"OK": C_OK, "FALLO": C_FAIL, "SIMULADO": C_SIM}.get(co.estado, C_SIM)
        for ci, val in enumerate([i, co.tipo, co.padre, co.mp,
                                   co.valor_actual, co.valor_correcto,
                                   co.estado, co.detalle], 1):
            c = ws.cell(row=er, column=ci, value=val)
            c.font = F_N; c.fill = bg
            c.alignment = Alignment(vertical="center",
                                     horizontal="center" if ci in (1, 2, 7) else "left")

    # Resumen
    total   = len(correcciones)
    ok      = sum(1 for c in correcciones if c.estado == "OK")
    fallos  = sum(1 for c in correcciones if c.estado == "FALLO")
    sim     = sum(1 for c in correcciones if c.estado == "SIMULADO")

    ws2 = wb.create_sheet("Resumen")
    ws2.column_dimensions["A"].width = 35
    ws2.column_dimensions["B"].width = 14
    for r, (lbl, val) in enumerate([
        ("Total correcciones planificadas", total),
        ("Ejecutadas con éxito",            ok),
        ("Fallidas",                        fallos),
        ("Simuladas (sin cambio real)",     sim),
        ("Fecha ejecución", datetime.now().strftime("%Y-%m-%d %H:%M")),
    ], 2):
        ws2.cell(row=r, column=1, value=lbl).font = Font(bold=True, name="Calibri")
        ws2.cell(row=r, column=2, value=val).alignment = Alignment(horizontal="center")

    wb.save(ruta)
    log.info(f"Auditoría guardada en: {ruta}")


# ═══════════════════════════════════════════════════════════════════════════════
#  PUNTO DE ENTRADA PRINCIPAL
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    print()
    print("╔══════════════════════════════════════════════════════════╗")
    print("║   CORRECTOR AUTOMÁTICO INTEGRA — v1.0                   ║")
    print(f"║   Modo: {'SIMULACIÓN (sin cambios reales)' if MODO_SIMULACION else '⚠  PRODUCCIÓN (cambios REALES)':40}║")
    print("╚══════════════════════════════════════════════════════════╝")
    print()

    # ── 1. Calcular correcciones desde los Excels ──────────────────────────────
    log.info("Leyendo archivos Excel y calculando correcciones…")

    if not os.path.isfile(SIM_FILE):
        log.error(f"No se encuentra el archivo SIM: {SIM_FILE}")
        sys.exit(1)
    if not os.path.isfile(INTEGRA_FILE):
        log.error(f"No se encuentra el archivo Integra: {INTEGRA_FILE}")
        sys.exit(1)

    correcciones = calcular_correcciones(SIM_FILE, INTEGRA_FILE)

    secciones = [c for c in correcciones if c.tipo == "SECCION"]
    unidades  = [c for c in correcciones if c.tipo == "UNIDAD"]

    print(f"  Correcciones de SECCIÓN detectadas : {len(secciones)}")
    print(f"  Correcciones de UNIDAD detectadas  : {len(unidades)}")
    print()

    # Mostrar resumen de lo que se va a hacer
    print("── PLAN DE CORRECCIÓN ──────────────────────────────────────")
    if unidades:
        print(f"\n  UNIDADES ({len(unidades)}):")
        for c in unidades:
            print(f"    MP={c.mp:<12}  {c.valor_actual:<15} → {c.valor_correcto}")
    if secciones:
        print(f"\n  SECCIONES ({len(secciones)}) — primeras 10:")
        for c in secciones[:10]:
            print(f"    Padre={c.padre:<14} MP={c.mp:<8} "
                  f"{c.valor_actual:<30} → {c.valor_correcto}")
        if len(secciones) > 10:
            print(f"    ... y {len(secciones)-10} más")
    print()

    # ── 2. Confirmación del usuario ────────────────────────────────────────────
    if MODO_SIMULACION:
        print("  ⚙  MODO SIMULACIÓN activado — no se harán cambios reales en Integra.")
        confirmar = "s"
    else:
        print("  ⚠  MODO PRODUCCIÓN — esto hará cambios REALES en Integra.")
        confirmar = input("  ¿Deseas continuar? (s/N): ").strip().lower()

    if confirmar != "s":
        print("  Operación cancelada.")
        sys.exit(0)

    print()

    # ── 3. Ejecutar correcciones ───────────────────────────────────────────────
    bot = IntegraBot(INTEGRA_URL, USUARIO, CONTRASENA, simulacion=MODO_SIMULACION)

    try:
        if not MODO_SIMULACION:
            bot.iniciar()
            bot.login()
        else:
            log.info("Modo simulación: omitiendo login y navegación real.")

        total = len(correcciones)

        # Primero unidades (son pocas y más simples)
        log.info(f"\n{'='*55}")
        log.info(f"FASE 1 — UNIDADES DE MEDIDA ({len(unidades)} correcciones)")
        log.info(f"{'='*55}")

        for i, c in enumerate(unidades, 1):
            log.info(f"[{i}/{len(unidades)}] Corrigiendo unidad…")
            c.intentos += 1
            bot.corregir_unidad(c)

        # Luego secciones
        log.info(f"\n{'='*55}")
        log.info(f"FASE 2 — SECCIONES ({len(secciones)} correcciones)")
        log.info(f"{'='*55}")

        for i, c in enumerate(secciones, 1):
            log.info(f"[{i}/{len(secciones)}] Corrigiendo sección…")
            c.intentos += 1
            bot.corregir_seccion(c)

            # Pausa preventiva cada 20 operaciones para no sobrecargar el servidor
            if i % 20 == 0:
                log.info(f"  ⏸ Pausa de 5s cada 20 operaciones…")
                time.sleep(5)

    except KeyboardInterrupt:
        log.warning("Ejecución interrumpida por el usuario.")
    except Exception as e:
        log.error(f"Error inesperado: {e}")
        log.error(traceback.format_exc())
    finally:
        if not MODO_SIMULACION:
            bot.cerrar()

    # ── 4. Resultados y auditoría ──────────────────────────────────────────────
    ok     = sum(1 for c in correcciones if c.estado == "OK")
    fallos = sum(1 for c in correcciones if c.estado == "FALLO")
    sims   = sum(1 for c in correcciones if c.estado == "SIMULADO")

    print()
    print("══════════════════════════════════════════════════════════")
    print(f"  RESULTADOS FINALES")
    print(f"  Total procesados : {len(correcciones)}")
    print(f"  ✅ Exitosos       : {ok}")
    print(f"  ❌ Fallidos       : {fallos}")
    print(f"  ⚙  Simulados      : {sims}")
    print("══════════════════════════════════════════════════════════")

    if fallos:
        print("\n  ── CORRECCIONES FALLIDAS ──")
        for c in correcciones:
            if c.estado == "FALLO":
                print(f"  {c.tipo:<10} Padre={c.padre:<14} MP={c.mp:<8} → {c.detalle}")

    # Exportar auditoría
    audit_file = f"auditoria_integra_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
    exportar_auditoria(correcciones, audit_file)
    print(f"\n  📋 Auditoría guardada en: {audit_file}")
    print(f"  📄 Log guardado en:       {LOG_FILE}")
    print()


if __name__ == "__main__":
    main()
