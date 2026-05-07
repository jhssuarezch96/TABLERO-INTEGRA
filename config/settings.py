# ============================================================
#  config/settings.py
#  Lee configuración desde variables de entorno (.env).
#  Instalar: pip install python-dotenv
# ============================================================

import os
from pathlib import Path
from dotenv import load_dotenv

# Cargar .env desde la raíz del proyecto
_BASE = Path(__file__).resolve().parent.parent
load_dotenv(_BASE / ".env")

def _require(key: str) -> str:
    val = os.getenv(key, "").strip()
    if not val:
        raise EnvironmentError(
            f"Variable de entorno '{key}' no definida.\n"
            f"  → Copia '.env.example' como '.env' y completa los valores."
        )
    return val

def _bool(key: str, default: bool = False) -> bool:
    return os.getenv(key, str(default)).strip().lower() in ("true", "1", "yes")

def _int(key: str, default: int = 20) -> int:
    try:
        return int(os.getenv(key, str(default)))
    except ValueError:
        return default

# ── Credenciales ─────────────────────────────────────────────
ERP_USUARIO  = _require("ERP_USUARIO")
ERP_PASSWORD = _require("ERP_PASSWORD")

# ── URLs ─────────────────────────────────────────────────────
URL_LOGIN = os.getenv(
    "URL_LOGIN",
    "http://192.168.5.26:8080/PRO83/faces/login.xhtml"
)
URL_ERP   = os.getenv(
    "URL_PASO1",
    "http://192.168.5.26:8080/PRO83/faces/Interno/Vista/Ing/registro.xhtml"
)

# ── Excel unificado ──────────────────────────────────────────
EXCEL_PATH = os.getenv("EXCEL_PATH", "data/input/datos_piezas.xlsx")

# ── Columnas del Excel (igual para los 3 pasos) ──────────────
COL_DESCRIPCION = "Descripción"   # Paso 1 — col E
COL_COD_ANTIGUO = "Padre"         # Paso 1 — col C  (mismo que Paso 2/3)

# ── Comportamiento ───────────────────────────────────────────
HEADLESS         = _bool("HEADLESS", False)
TIMEOUT          = _int("TIMEOUT", 20)
MAX_REINTENTOS   = 3
REINTENTO_ESPERA = 3

# ── Paths internos ───────────────────────────────────────────
CHECKPOINT_PATH = "data/progress.json"
REPORTE_PATH    = "data/output/reporte_resultado.xlsx"
LOGIN_INDICADOR = "login"
PAUSA_HABILITADA = True  # Permite pausar con Ctrl+P